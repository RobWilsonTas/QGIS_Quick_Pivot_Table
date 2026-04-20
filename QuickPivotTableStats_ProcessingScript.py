import pandas as pd
from qgis.core import (QgsProcessingAlgorithm, QgsProcessingParameterFeatureSource, QgsProcessingFeatureSourceDefinition, QgsVectorLayer, QgsProject, QgsField, QgsProcessing,
    QgsProcessingParameterField, QgsProcessingUtils, QgsProject, QgsFeature, QgsWkbTypes, QgsProcessingException)
from PyQt5.QtCore import QVariant
from qgis.PyQt.QtCore import NULL
import processing, subprocess, os
from datetime import datetime
from openpyxl import load_workbook

class QuickPivotStats(QgsProcessingAlgorithm):

    # Input lookup
    INPUT_STATS_LAYER = 'INPUT_STATS_LAYER'
    INPUT_CLIP_LAYER = 'INPUT_CLIP_LAYER'
    
    def initAlgorithm(self, config=None):
        
        #Layer to get stats from
        self.addParameter(QgsProcessingParameterFeatureSource(
            self.INPUT_STATS_LAYER, 'Stats layer (i.e the layer which contains the stats you want to calculate)', types=[QgsProcessing.TypeVectorAnyGeometry], optional=False))
        
        #First field the user summarises stats on
        self.addParameter(QgsProcessingParameterField(
            'STATS_FIELD', 'Column for summing values (leave blank to calculate area)', parentLayerParameterName=self.INPUT_STATS_LAYER, type=QgsProcessingParameterField.Numeric, optional=True))
        
        #First field the user summarises stats on
        self.addParameter(QgsProcessingParameterField(
            'PIVOT_FIELD_1', 'First column for pivot', parentLayerParameterName=self.INPUT_STATS_LAYER, type=QgsProcessingParameterField.Any, optional=False))

        #Optional second the user summarises stats on
        self.addParameter(QgsProcessingParameterField(
            'PIVOT_FIELD_2', 'Second column for pivot', parentLayerParameterName=self.INPUT_STATS_LAYER, type=QgsProcessingParameterField.Any, optional=True))
            
        #Optional clip layer for stats
        self.addParameter(QgsProcessingParameterFeatureSource(
            self.INPUT_CLIP_LAYER, 'Clip layer (i.e the layer for choosing where you want to calculate your stats)', types=[QgsProcessing.TypeVectorAnyGeometry], optional=True))

    def processAlgorithm(self, parameters, context, feedback):
        
        #Bring in the stats source such that only selected features are brought in
        inputStatsSource = self.parameterAsSource(parameters, self.INPUT_STATS_LAYER, context)
        statsFields = [QgsField(f.name(), QVariant.String, f.typeName(), 0) if f.typeName()=='String' else QgsField(f.name(), f.type(), f.typeName(), f.length()) for f in inputStatsSource.fields()]
        geometryType = inputStatsSource.wkbType()
        statsLayer = QgsVectorLayer("{}?crs={}".format(QgsWkbTypes.displayString(geometryType), inputStatsSource.sourceCrs().authid()), "stats_layer", "memory")
        statsLayer.dataProvider().addAttributes(statsFields)
        statsLayer.updateFields()
        statsLayer.dataProvider().addFeatures([QgsFeature(f) for f in inputStatsSource.getFeatures()])

        #Bring in the clip source such that only selected features are brought in
        inputClipSource = self.parameterAsSource(parameters, self.INPUT_CLIP_LAYER, context)
        if inputClipSource:
            clipFields = [QgsField(f.name(), QVariant.String, f.typeName(), 0) if f.typeName()=='String' else QgsField(f.name(), f.type(), f.typeName(), f.length()) for f in inputClipSource.fields()]
            clipLayer = QgsVectorLayer("Polygon?crs=" + inputClipSource.sourceCrs().authid(), "clip_layer", "memory")
            clipLayer.dataProvider().addAttributes(clipFields)
            clipLayer.updateFields()
            clipLayer.dataProvider().addFeatures([QgsFeature(f) for f in inputClipSource.getFeatures()])

        #Bring in the fields to do the summary on
        statsField = self.parameterAsString(parameters, 'STATS_FIELD', context)
        pivotFields = [self.parameterAsString(parameters, 'PIVOT_FIELD_1', context)]
        secondField = self.parameterAsString(parameters, 'PIVOT_FIELD_2', context)
        if secondField.strip() != '':
            pivotFields.append(secondField)

        """
        ##########################################################################################
        """

        #Fix up any dodgy geometry
        statsLayer = processing.run("native:fixgeometries", {'INPUT':statsLayer,'METHOD':1,'OUTPUT':'TEMPORARY_OUTPUT'})['OUTPUT']
        
        #If we're clipping, then do the clip
        if inputClipSource:
            clipLayer = processing.run("native:fixgeometries", {'INPUT':clipLayer,'METHOD':1,'OUTPUT':'TEMPORARY_OUTPUT'})['OUTPUT']

            # Clip vegetation to just the selected conservation areas
            statsLayer = processing.run("native:clip", {'INPUT': statsLayer, 'OVERLAY': clipLayer, 'OUTPUT': 'memory:'})['OUTPUT']
        
        #Prep the pivot fields definition for the aggregate
        aggregatesList = [{'aggregate':'first_value','delimiter':',','input':'"' + f + '"',
                           'length':statsLayer.fields().field(f).length(),'name':f,'precision':0,'sub_type':0,
                           'type':10,'type_name':'text'} for f in pivotFields]
        
        #If there is a stats field to calc on then add this in too
        if statsField:
            aggregatesList.append({'aggregate':'sum','delimiter':',','input':'"' + statsField + '"','length':0,
                'name':statsField,'precision':0,'sub_type':0,'type':6,'type_name':'double'})
            
            #Let the user know if their stats field has nulls
            nullCount = sum(1 for f in statsLayer.getFeatures() if f[statsField] == NULL)
            if nullCount > 0:
                feedback.pushWarning(str(nullCount) + ' null values found in the field ' + statsField)
            
        
        #Run the aggregation
        aggregatedStatsLayer = processing.run("native:aggregate",{'INPUT': statsLayer,'GROUP_BY': ' + '.join(['"' + f + '"' for f in pivotFields]),
            'AGGREGATES': aggregatesList,'OUTPUT':'TEMPORARY_OUTPUT'})['OUTPUT']

        #If the user wants to get stats on a field then this will be used
        if statsField:
            fieldForValues = statsField
            
        #Otherwise we calculate area in m²
        else:
            #It has to be a polygon or multipolygon
            if inputStatsSource.wkbType() not in [3,6]:
                raise QgsProcessingException("Cannot calculate area if layer is not a polygon layer")
            
            aggregatedStatsLayer = processing.run("native:fieldcalculator", {'INPUT': aggregatedStatsLayer, 'FIELD_NAME': 'AreaM2',
                'FIELD_TYPE': 0, 'FIELD_LENGTH': 20, 'FIELD_PRECISION': 2, 'FORMULA': '$area', 'OUTPUT': 'memory:'})['OUTPUT']
            fieldForValues = 'AreaM2'
        
        #Prompt the user to check visually if all seems legit
        aggregatedStatsLayer.setName('Visually check this stats layer')
        QgsProject.instance().addMapLayer(aggregatedStatsLayer)

        #Build the pivot table as a dictionary
        pivotDictionary = {}
        for feature in aggregatedStatsLayer.getFeatures():
            firstPivotValue = feature[pivotFields[0]]

            #If the user has supplied 2 pivot fields then the output will be a 2d pivot table
            if len(pivotFields) > 1:  
                secondPivotValue = feature[pivotFields[1]]
                pivotDictionary.setdefault(firstPivotValue, {}).setdefault(secondPivotValue, 0)
                pivotDictionary[firstPivotValue][secondPivotValue] += feature[fieldForValues]
            
            #Otherwise it's basically just 1D
            else: 
                pivotDictionary.setdefault(firstPivotValue, 0)
                pivotDictionary[firstPivotValue] += feature[fieldForValues]

        #Convert pivot to a pandas DataFrame, which can go into excel
        if len(pivotFields) > 1:
            pivotTable = pd.DataFrame.from_dict(pivotDictionary, orient='index').fillna(0)
        else:
            pivotTable = pd.DataFrame(list(pivotDictionary.items()), columns=[pivotFields[0], fieldForValues])

        #Save to Excel
        excelPath = os.path.join(QgsProcessingUtils.tempFolder(), 'Pivot' + datetime.now().strftime('%Y%m%d%H%M') + '.xlsx')
        pivotTable.to_excel(excelPath, index=True, sheet_name='Pivot')

        #Load up the spreadsheet and add in some blank rows
        excelWorkbook = load_workbook(excelPath)
        excelSheet = excelWorkbook['Pivot']
        excelSheet.insert_rows(1)
        excelSheet.insert_rows(1)
        
        #Fill the first row with info about how these stats were generated
        inputStatsLayer = self.parameterAsVectorLayer(parameters, self.INPUT_STATS_LAYER, context)
        excelSheet['A1'] = 'These statistics were generated on ' + datetime.now().strftime('%d/%m/%Y at %H:%M') + ' based on the fields ' + str(pivotFields) + ' from the layer ' + inputStatsLayer.source()
        excelWorkbook.save(excelPath)

        #Boot up the spreadsheet in excel
        subprocess.run(['cmd', '/c', 'start', '', excelPath])
        
        #Return nothing because you have to return something
        return {}
        
    """
    ###############################################################
    Final definitions of names etc
    """

    def name(self):
        return 'quick_pivot_stats'

    def displayName(self):
        return 'Quick Pivot Stats'

    def group(self):
        return 'NB Custom Scripts'

    def groupId(self):
        return 'nbcustomscripts'

    def createInstance(self):
        return QuickPivotStats()