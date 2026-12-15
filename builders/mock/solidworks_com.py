"""Recording COM double for the *specific* public API used by our emitter.

This checks dispatch signatures, selection marks, units and save ordering. It is
not a geometric kernel and cannot certify a feature's validity in SolidWorks.
"""
import copy
import math
import pathlib
import sys
import time
import types
try:
    from builders.mock.solidworks_signatures import METHODS, PROPERTIES, VOID_METHODS, validate_call
except ModuleNotFoundError:
    # coverage.py loads mocks by file path when generate.py is run directly.
    import importlib.util
    _spec = importlib.util.spec_from_file_location('solidworks_signatures', pathlib.Path(__file__).with_name('solidworks_signatures.py'))
    _signatures = importlib.util.module_from_spec(_spec)
    _spec.loader.exec_module(_signatures)
    METHODS, PROPERTIES = _signatures.METHODS, _signatures.PROPERTIES
    VOID_METHODS, validate_call = _signatures.VOID_METHODS, _signatures.validate_call


# Independent documented API values, deliberately NOT imported from the emitter.
# https://help.solidworks.com/2023/english/api/swconst/SolidWorks.Interop.swconst~SolidWorks.Interop.swconst.<enum>.html
# The template-locations VBA example explicitly gives 6, 8, 9, 10.
ENUMS = {
    # swUserPreferenceStringValue_e values cross-checked 2026-11-20 against an independent swconst listing
    # (Planet-Source-Code/bubba-1947-solidworks-viewer-plotter, swConst.bas lines 1264-1269): swFileLocationsBlocks 5,
    # swFileLocationsDocumentTemplates 6, swDefaultTemplatePart 8, swDefaultTemplateAssembly 9, swDefaultTemplateDrawing 10.
    'swUserPreferenceStringValue_e': {'swFileLocationsDocumentTemplates': 6,
        'swDefaultTemplatePart': 8, 'swDefaultTemplateAssembly': 9, 'swDefaultTemplateDrawing': 10},
    # Independent swConst.bas listing, Planet-Source-Code/bubba-1947-solidworks-viewer-plotter
    # (__1-28361): swInputDimValOnCreate = 10, user's source line 132.
    # https://github.com/Planet-Source-Code/bubba-1947-solidworks-viewer-plotter__1-28361/blob/master/swConst.bas
    # Additional values from independent SolidWorks.Interop.swconst 32.1.0 metadata:
    # https://www.nuget.org/packages/SolidWorks.Interop.swconst/32.1.0
    # swWarnSaveUpdateErrors=329; swRebuildErrorAction=306.
    'swUserPreferenceToggle_e': {'swInputDimValOnCreate': 10, 'swShowErrorsEveryRebuild': 77, 'swWarnSaveUpdateErrors': 329},
    # Round 7: swDxfVersion = 0 (swconst 25.5.0 and 32.1.0).
    'swUserPreferenceIntegerValue_e': {'swStepAP': 78, 'swRebuildErrorAction': 306, 'swDxfVersion': 0,
                                       # The drawings package (swconst 32.1.0): the document's dimensioning standard, its linear units, the sheet's projection type.
                                       'swDetailingDimensionStandard': 13, 'swUnitsLinear': 47, 'swDrawingProjectionType': 79},
    'swUserPreferenceOption_e': {'swDetailingNoOptionSpecified': 0},
    # swCreateSectionViewAtOptions_e (swconst 32.1.0), flags.
    'swCreateSectionViewAtOptions_e': {'swCreateSectionView_NotAligned': 1, 'swCreateSectionView_OffsetSection': 2, 'swCreateSectionView_ChangeDirection': 4,
                                       'swCreateSectionView_ScaleWithModel': 8, 'swCreateSectionView_Partial': 16, 'swCreateSectionView_DisplaySurfaceCut': 32,
                                       'swCreateSectionView_ExcludeFasteners': 64, 'swCreateSectionView_CutSurfaceBodies': 128},
    # swDxfFormat_e as of SolidWorks 2017 (swDxfFormat_R2018 = 8 exists only from 2024, so it is not allowed here).
    'swDxfFormat_e': {'swDxfFormat_R12': 0, 'swDxfFormat_R13': 1, 'swDxfFormat_R14': 2, 'swDxfFormat_R2000': 3,
                      'swDxfFormat_R2004': 4, 'swDxfFormat_R2007': 5, 'swDxfFormat_R2010': 6, 'swDxfFormat_R2013': 7},
    'swViewEntityType_e': {'swViewEntityType_Edge': 1, 'swViewEntityType_Vertex': 2, 'swViewEntityType_Face': 3,
                           'swViewEntityType_SilhouetteEdge': 4},
    # IView.InsertBomTable4 (the drawings package, D19a): from the swconst interop as remembered; not readable in this lane, so listed as unverified in the audit.
    'swBOMConfigurationAnchorType_e': {'swBOMConfigurationAnchor_TopLeft': 1, 'swBOMConfigurationAnchor_TopRight': 2,
                                       'swBOMConfigurationAnchor_BottomLeft': 3, 'swBOMConfigurationAnchor_BottomRight': 4},
    'swBomType_e': {'swBomType_PartsOnly': 1, 'swBomType_TopLevelOnly': 2, 'swBomType_Indented': 3},
    'swNumberingType_e': {'swNumberingType_None': 0, 'swNumberingType_Detailed': 1, 'swNumberingType_Flat': 2},
    'swDocumentTypes_e': {'swDocPART': 1, 'swDocASSEMBLY': 2, 'swDocDRAWING': 3},
    'swBodyType_e': {'swSolidBody': 0},
    'swDwgPaperSizes_e': {'swDwgPaperAsize': 0, 'swDwgPaperAsizeVertical': 1, 'swDwgPaperBsize': 2, 'swDwgPaperCsize': 3, 'swDwgPaperDsize': 4,
                          'swDwgPaperEsize': 5, 'swDwgPaperA4size': 6, 'swDwgPaperA4sizeVertical': 7, 'swDwgPaperA3size': 8, 'swDwgPaperA2size': 9,
                          'swDwgPaperA1size': 10, 'swDwgPaperA0size': 11, 'swDwgPapersUserDefined': 12},
    'swSaveAsVersion_e': {'swSaveAsCurrentVersion': 0},
    'swSaveAsOptions_e': {'swSaveAsOptions_Silent': 1},
    'swOpenDocOptions_e': {'swOpenDocOptions_Silent': 1, 'swOpenDocOptions_ReadOnly': 2},
    'swRebuildOnActivation_e': {'swUserDecision': 0, 'swDontRebuildActiveDoc': 1, 'swRebuildActiveDoc': 2},
    'swAddComponentConfigOptions_e': {'swAddComponentConfigOptions_CurrentSelectedConfig': 0},
    # swComponentFullyResolved = 2 (swComponentResolved is 3); per the 2024 enum page.
    'swComponentSuppressionState_e': {'swComponentSuppressed': 0, 'swComponentFullyResolved': 2, 'swComponentResolved': 3},
    'swComponentVisibilityState_e': {'swComponentHidden': 0, 'swComponentVisible': 1},
    'swSelectType_e': {'swSelFACES': 2},
    'swSelectOption_e': {'swSelectOptionDefault': 0, 'swSelectOptionExtensive': 1},
    # Round 9: all six values (swconst 32.1.0): Parallel 1, Perpendicular 2, Coincident 4, Distance 8, Angle 16, Tangent 32.
    'swRefPlaneReferenceConstraints_e': {'swRefPlaneReferenceConstraint_Parallel': 1, 'swRefPlaneReferenceConstraint_Perpendicular': 2,
        'swRefPlaneReferenceConstraint_Coincident': 4, 'swRefPlaneReferenceConstraint_Distance': 8,
        'swRefPlaneReferenceConstraint_Angle': 16, 'swRefPlaneReferenceConstraint_Tangent': 32,
        # Round 10: OptionOriginOnCurve 512 (swconst 32.1.0), combined with Perpendicular.
        'swRefPlaneReferenceConstraint_OptionOriginOnCurve': 512},
    # Round 9: swHelixDefinedBy_e, SolidWorks 2024 interop (swconst 32.1.0). The members are PitchAndRevolution 0,
    # HeightAndRevolution 1, HeightAndPitch 2, Spiral 3.
    # Round 11: swVariablePitchHelixRegionParameter_e (swconst 32.1.0).
    'swVariablePitchHelixRegionParameter_e': {'swVariablePitchHelixRegionParameter_Revolution': 0, 'swVariablePitchHelixRegionParameter_Pitch': 1,
                                              'swVariablePitchHelixRegionParameter_Height': 2, 'swVariablePitchHelixRegionParameter_Diameter': 3},
    'swHelixDefinedBy_e': {'swHelixDefinedBy_PitchAndRevolution': 0, 'swHelixDefinedBy_HeightAndRevolution': 1,
                           'swHelixDefinedBy_HeightAndPitch': 2, 'swHelixDefinedBy_Spiral': 3},
    'swEndConditions_e': {'swEndCondBlind': 0, 'swEndCondThroughAll': 1, 'swEndCondUpToSurface': 4, 'swEndCondMidPlane': 6},
    'swStartConditions_e': {'swStartSketchPlane': 0},
    'swFeatureFilletOptions_e': {'swFeatureFilletPropagate': 1, 'swFeatureFilletUniformRadius': 2,
        'swFeatureFilletVarRadiusType': 4, 'swFeatureFilletCornerType': 32,
        'swFeatureFilletAttachEdges': 64, 'swFeatureFilletKeepFeatures': 128},
    'swFeatureFilletType_e': {'swFeatureFilletType_Simple': 0, 'swFeatureFilletType_VariableRadius': 1},
    'swFilletOverFlowType_e': {'swFilletOverFlowType_Default': 0},
    'swFeatureFilletProfileType_e': {'swFeatureFilletCircular': 0},
    'swChamferType_e': {'swChamferAngleDistance': 1, 'swChamferDistanceDistance': 2, 'swChamferVertex': 3, 'swChamferEqualDistance': 4},
    'swWrapSketchType_e': {'swWrapSketchType_Emboss': 0, 'swWrapSketchType_Engrave': 1, 'swWrapSketchType_Scribe': 2},
    'swWrapMethods_e': {'swWrapMethods_Analytical': 0, 'swWrapMethods_SplineSurface': 1},
    # W05: swInsertPartOptions_e, every member of the documented bitmask (the transfer choices of the Insert Part panel and BreakLink).
    'swInsertPartOptions_e': {'swInsertPartImportSolids': 1, 'swInsertPartImportSurfaces': 2, 'swInsertPartImportAxes': 4, 'swInsertPartImportPlanes': 8,
                              'swInsertPartImportCosmeticThreads': 16, 'swInsertPartImportAbsorbedSketchs': 32, 'swInsertPartImportUnabsorbedSketchs': 64,
                              'swInsertPartImportCustomProperties': 128, 'swInsertPartImportCoordinateSystem': 256, 'swInsertPartBreakLink': 512,
                              'swInsertPartImportModelDimensions': 1024, 'swInsertPartImportCutListProperties': 2048, 'swInsertPartImportHoleWzdData': 4096,
                              'swInsertPartImportSMInfo': 8192, 'swInsertPartImportIndProps': 16384, 'swInsertPartImportCustomToFileProperties': 32768,
                              'swInsertPartImportCustomToCutlistProperties': 65536, 'swInsertPartImportDimXpertAnnotations': 131072,
                              'swInsertPartDontZoomAll': 262144, 'swInsertPartImportMaterial': 524288,
                              'swInsertPartImportPropagateVisualPropertiesFromOriginalPart': 1048576, 'swInsertPartImportPoints': 2097152,
                              'swInsertPartImportPartMaterial': 4194304, 'swInsertPartImportGraphicBodies': 8388608},
    'swFeatureChamferOption_e': {'swFeatureChamferFlipDirection': 1, 'swFeatureChamferTangentPropagation': 4},
    'swWzdGeneralHoleTypes_e': {'swWzdCounterBore': 0, 'swWzdCounterSink': 1, 'swWzdHole': 2},
    'swWzdHoleStandards_e': {'swStandardISO': 8},
    'swWzdHoleStandardFastenerTypes_e': {'swStandardISOSocketHeadCap': 139,
        'swStandardISOSocketCTSKFlatHead': 140, 'swStandardISOScrewClearances': 144},
    # Round 6: swMateTANGENT = 4 (swconst 25.5.0 and 32.1.0). swDisplayStateOpts_e and
    # swConfigurationOptions2_e (a flag set) are read from the same assemblies.
    'swMateType_e': {'swMateCOINCIDENT': 0, 'swMateCONCENTRIC': 1, 'swMateTANGENT': 4, 'swMateDISTANCE': 5, 'swMateANGLE': 6},
    'swDisplayStateOpts_e': {'swThisDisplayState': 1, 'swAllDisplayState': 2, 'swSpecifyDisplayState': 3},
    'swConfigurationOptions2_e': {'swConfigOption_UseAlternateName': 1, 'swConfigOption_DontShowPartsInBOM': 2,
                                  'swConfigOption_SuppressByDefault': 4, 'swConfigOption_HideByDefault': 8,
                                  'swConfigOption_MinFeatureManager': 16, 'swConfigOption_InheritProperties': 32,
                                  'swConfigOption_LinkToParent': 64, 'swConfigOption_DontActivate': 128,
                                  'swConfigOption_DoDisolveInBOM': 256, 'swConfigOption_UseDescriptionInBOM': 512},
    # Round 19 (swconst 25.5.0 and 32.1.0, identical): IFeature.SetSuppression2's first argument.
    'swFeatureSuppressionAction_e': {'swSuppressFeature': 0, 'swUnSuppressFeature': 1, 'swUnSuppressDependent': 2},
    # Round 19b (A20 to A26): swComponentSolvingOption_e (swconst 25.5.0 and 32.1.0); swSetValueInConfiguration_e and swMirrorComponentNameModifier_e
    # are the API Help's values (the interop dumps of this lane could not read enum values).
    'swComponentSolvingOption_e': {'swComponentRigidSolving': 0, 'swComponentFlexibleSolving': 1},
    'swSetValueInConfiguration_e': {'swSetValue_UseCurrentSetting': 0, 'swSetValue_InThisConfiguration': 1,
                                    'swSetValue_InAllConfigurations': 2, 'swSetValue_InSpecificConfigurations': 3},
    'swMirrorComponentNameModifier_e': {'swMirrorNamePrefix': 0, 'swMirrorNameSuffix': 1, 'swMirrorNameCustom': 2},
    'swMateAlign_e': {'swMateAlignALIGNED': 0, 'swMateAlignANTI_ALIGNED': 1, 'swMateAlignCLOSEST': 2},
    # Round 22: IDragOperator.TransformType (0 translation, 1 axial rotation, 2 general) and DragMode (0 minimum move, 1 maximum move, 2 relaxation,
    # 3 no propagation), as the API Help pages of the two properties and the IDragOperator.Drag example give them (help.solidworks.com 2019 to 2023). The
    # help pages name no enum type for them, so the two group names here are this table's own.
    'swDragOperatorTransformType': {'swDragTransformTranslation': 0},
    'swDragOperatorDragMode': {'swDragModeMinimumMove': 0},
    'swMateWidthOptions_e': {'swMateWidth_Centered': 0},
    'swSummInfoField_e': {'swSumInfoAuthor': 2, 'swSumInfoKeywords': 3, 'swSumInfoComment': 4, 'swSumInfoSavedBy': 5},
    'swCustomInfoType_e': {'swCustomInfoText': 30},
    'swCustomPropertyAddOption_e': {'swCustomPropertyReplaceValue': 2},
    'swTangencyType_e': {'swTangencyNone': 0},
    'swTwistControlType_e': {'swTwistControlFollowPath': 0},
    'swGuideCurveInfluence_e': {'swGuideCurveInfluenceNextGuide': 0},
    # PathAlign values are documented inline on InsertProtrusionSwept3.
    'SweepPathAlign': {'None': 0, 'DirectionVector': 2, 'AllFaces': 3},
    'swThinWallType_e': {'swThinWallOneDirection': 0},
    # Round 4 (sheet metal). Values read from SolidWorks.Interop.swconst 25.5.0 and
    # 32.1.0 assembly metadata (identical); names from the 2024 swconst enum pages.
    'swFeatureNameID_e': {'swFmFillet': 1, 'swFmVarFillet': 23, 'swFmSweep': 17, 'swFmSheetMetal': 30, 'swFmBaseFlange': 34, 'swFmEdgeFlange': 37,
                          'swFmFlatPattern': 38, 'swFmBreakCorner': 70, 'swFmCornerRelief': 120,
                          # Round 19b: swFmLocalLPattern 108, swFmLocalCirPattern 109 (2024 interop only).
                          'swFmLocalLPattern': 108, 'swFmLocalCirPattern': 109},
    # Round 5: read from the swconst 32.1.0 interop (ICornerReliefFeatureData is 2022+).
    'swCornerReliefType_e': {'swCornerCircularRelief': 0, 'swCornerSquareRelief': 1, 'swCornerBendWaistRelief': 2,
                             'swCornerTearRelief': 3, 'swCornerConstantWidthRelief': 4, 'swCornerObroundRelief': 5,
                             'swCornerMixed': 6, 'swCornerFullRoundRelief': 7, 'swCornerSuitCaseRelief': 8,
                             'swCornerRectangularRelief': 9},
    'swCornerReliefBendType_e': {'swCornerReliefBendType_TwoBend': 0, 'swCornerReliefBendType_ThreeBend': 1},
    'swCornerReliefError_e': {'swCornerReliefError_None': 0, 'swCornerReliefError_InvalidFaces': 1,
                              'swCornerReliefError_InvalidBody': 2, 'swCornerReliefError_InvalidCornerType': 3,
                              'swCornerReliefError_InvalidReliefType': 4, 'swCornerReliefError_IndexNotAvailable': 5,
                              'swCornerReliefError_GenericFailure': 6},
    'swBendAllowanceTypes_e': {'swBendAllowanceBendTable': 1, 'swBendAllowanceKFactor': 2,
                               'swBendAllowanceDirect': 3, 'swBendAllowanceDeduction': 4},
    'swSheetMetalReliefTypes_e': {'swSheetMetalReliefRectangular': 1, 'swSheetMetalReliefTear': 2,
                                  'swSheetMetalReliefObround': 3, 'swSheetMetalReliefNone': 4},
    'swReliefTearTypes_e': {'swReliefTearTypeRip': 1, 'swReliefTearTypeExtend': 2},
    'swFlangePositionTypes_e': {'swFlangePositionTypeMaterialInside': 1, 'swFlangePositionTypeMaterialOutside': 2,
                                'swFlangePositionTypeBendOutside': 3, 'swFlangePositionTypeBendCenterLine': 4,
                                'swFlangePositionTypeBendSharp': 5, 'swFlangePositionTypeBendTangent': 6},
    'swFlangeDimTypes_e': {'swFlangeDimTypeOuterVirtualSharp': 1, 'swFlangeDimTypeInnerVirtualSharp': 2,
                           'swFlangeDimTypeBendTangentArc': 3},
    'swFlangeOffsetTypes_e': {'swFlangeOffsetBlind': 1, 'swFlangeOffsetUpToVertex': 2},
    # Round 8: read from swconst 25.5.0 and 32.1.0 (identical). The earlier values (position 1/2, break corner 1/2)
    # were off by one, which built outside hems and chamfered corners in the field.
    'swHemTypes_e': {'swHemTypeOpen': 0, 'swHemTypeClosed': 1, 'swHemTypeTearDrop': 2, 'swHemTypeRolled': 3, 'swHemTypeDouble': 4},
    'swHemPositionTypes_e': {'swHemPositionTypeInside': 0, 'swHemPositionTypeOutside': 1},
    'swBreakCornerTypes_e': {'swBreakCornerTypeFillet': 0, 'swBreakCornerTypeChamfer': 1},
    'swInConfigurationOpts_e': {'swThisConfiguration': 1, 'swAllConfiguration': 2},
    'swDeleteSelectionOptions_e': {'swDelete_Children': 1, 'swDelete_Absorbed': 2},
    # IComponent2.SetSuppression2's return value; success is swSuppressionChangeOk.
    'swSuppressionError_e': {'swSuppressionBadComponent': 0, 'swSuppressionBadState': 1,
                             'swSuppressionChangeOk': 2, 'swSuppressionChangeFailed': 3},
    # IAssemblyDoc.AddMate5's Errors; success is swAddMateError_NoError (read from the
    # SolidWorks 2017 and 2024 swconst interop assemblies; round 4 failed every mate on 1).
    'swAddMateError_e': {'swAddMateError_ErrorUknown': 0, 'swAddMateError_NoError': 1,
                         'swAddMateError_IncorrectMateType': 2, 'swAddMateError_IncorrectAlignment': 3,
                         'swAddMateError_IncorrectSelections': 4, 'swAddMateError_OverDefinedAssembly': 5,
                         'swAddMateError_IncorrectGearRatios': 6},
}
BITMASKS = {'swOpenDocOptions_e', 'swCreateSectionViewAtOptions_e', 'swFeatureFilletOptions_e', 'swFeatureChamferOption_e', 'swRefPlaneReferenceConstraints_e',
            'swDeleteSelectionOptions_e', 'swConfigurationOptions2_e', 'swInsertPartOptions_e'}


def validate_enum(group, value):
    values = ENUMS[group].values()
    if group in BITMASKS:
        mask = 0
        for flag in values:
            mask |= flag
        valid = type(value) is int and value >= 0 and value & ~mask == 0
    else:
        valid = type(value) is int and value in values
    if not valid:
        raise ValueError('unknown %s value: %r' % (group, value))


# Zero-based argument positions. Selection marks are caller-defined integers,
# not swSelectType_e; counts, indices, distances and booleans are not enums.
ENUM_ARGUMENTS = {
    'GetUserPreferenceToggle': {0: 'swUserPreferenceToggle_e'},
    'SetUserPreferenceToggle': {0: 'swUserPreferenceToggle_e'},
    'GetUserPreferenceStringValue': {0: 'swUserPreferenceStringValue_e'},
    'GetUserPreferenceIntegerValue': {0: 'swUserPreferenceIntegerValue_e'},
    'SetUserPreferenceIntegerValue': {0: 'swUserPreferenceIntegerValue_e'},
    'NewDocument': {1: 'swDwgPaperSizes_e'},
    'OpenDoc6': {1: 'swDocumentTypes_e', 2: 'swOpenDocOptions_e'},
    'GetUserPreferenceInteger': {0: 'swUserPreferenceIntegerValue_e', 1: 'swUserPreferenceOption_e'},
    'SetUserPreferenceInteger': {0: 'swUserPreferenceIntegerValue_e', 1: 'swUserPreferenceOption_e'},
    'SetProperties2': {0: 'swDwgPaperSizes_e'},
    'CreateSectionViewAt5': {4: 'swCreateSectionViewAtOptions_e'},
    'ActivateDoc3': {2: 'swRebuildOnActivation_e'},
    'SaveAs': {1: 'swSaveAsVersion_e', 2: 'swSaveAsOptions_e'},
    'AddComponent5': {1: 'swAddComponentConfigOptions_e'},
    'SetSuppression2': {1: 'swComponentSuppressionState_e'},
    'GetVisibleEntities2': {1: 'swViewEntityType_e'},
    'InsertBomTable4': {3: 'swBOMConfigurationAnchorType_e', 4: 'swBomType_e', 8: 'swNumberingType_e'},
    'Visible': {1: 'swComponentVisibilityState_e'},
    'AddMate5': {0: 'swMateType_e', 1: 'swMateAlign_e', 13: 'swMateWidthOptions_e'},
    'FeatureSetSuppression2': {1: 'swFeatureSuppressionAction_e', 2: 'swInConfigurationOpts_e'},
    'GetBodies2': {0: 'swBodyType_e'},
    'SelectByRay': {7: 'swSelectType_e', 10: 'swSelectOption_e'},
    'SetRegionParameterAtIndex': {1: 'swVariablePitchHelixRegionParameter_e'},
    'InsertHelix': {4: 'swHelixDefinedBy_e'}, 'InsertVariablePitchHelix': {2: 'swHelixDefinedBy_e'},
    'InsertRefPlane': {0: 'swRefPlaneReferenceConstraints_e',
        2: 'swRefPlaneReferenceConstraints_e', 4: 'swRefPlaneReferenceConstraints_e'},
    'FeatureExtrusion3': {3: 'swEndConditions_e', 4: 'swEndConditions_e', 20: 'swStartConditions_e'},
    'FeatureCut4': {3: 'swEndConditions_e', 4: 'swEndConditions_e', 23: 'swStartConditions_e'},
    'FeatureRevolve2': {6: 'swEndConditions_e', 7: 'swEndConditions_e', 14: 'swThinWallType_e'},
    'FeatureFillet': {0: 'swFeatureFilletOptions_e', 2: 'swFeatureFilletType_e', 3: 'swFilletOverFlowType_e'},
    'FeatureFillet3': {0: 'swFeatureFilletOptions_e', 4: 'swFeatureFilletType_e',
        5: 'swFilletOverFlowType_e', 6: 'swFeatureFilletProfileType_e'},
    'HoleWizard5': {0: 'swWzdGeneralHoleTypes_e', 1: 'swWzdHoleStandards_e',
        2: 'swWzdHoleStandardFastenerTypes_e', 4: 'swEndConditions_e'},
    'InsertFeatureChamfer': {0: 'swFeatureChamferOption_e', 1: 'swChamferType_e'},
    'InsertWrapFeature2': {0: 'swWrapSketchType_e', 3: 'swWrapMethods_e'},
    'InsertPart3': {1: 'swInsertPartOptions_e'},
    'InsertProtrusionBlend2': {4: 'swTangencyType_e', 5: 'swTangencyType_e', 13: 'swThinWallType_e', 17: 'swGuideCurveInfluence_e'},
    'InsertProtrusionSwept3': {2: 'swTwistControlType_e', 5: 'swTangencyType_e',
        6: 'swTangencyType_e', 10: 'swThinWallType_e', 11: 'SweepPathAlign'},
    'InsertProtrusionSwept4': {2: 'swTwistControlType_e', 5: 'swTangencyType_e',
        6: 'swTangencyType_e', 10: 'swThinWallType_e', 11: 'SweepPathAlign'},
    'SummaryInfo': {0: 'swSummInfoField_e'},
    'Add3': {2: 'swCustomInfoType_e', 4: 'swCustomPropertyAddOption_e'},
    'InsertSheetMetalBaseFlange2': {6: 'swEndConditions_e', 7: 'swEndConditions_e',
                                    11: 'swSheetMetalReliefTypes_e'},
    'InsertSheetMetalBaseFlange': {6: 'swEndConditions_e', 7: 'swEndConditions_e', 11: 'swSheetMetalReliefTypes_e'},
    'CreateDefinition': {0: 'swFeatureNameID_e'},
    'InsertSheetMetalHem2': {0: 'swHemTypes_e', 1: 'swHemPositionTypes_e', 10: 'swSheetMetalReliefTypes_e',
                             11: 'swReliefTearTypes_e'},
    'InsertSheetMetalBreakCorner': {0: 'swBreakCornerTypes_e'},
    'IsSuppressed2': {0: 'swInConfigurationOpts_e'},
    'DeleteSelection2': {0: 'swDeleteSelectionOptions_e'},
    # Round 6. record() receives the component name first for the IComponent2 members.
    'AddConfiguration': {3: 'swConfigurationOptions2_e'},
    'SetVisibility': {1: 'swComponentVisibilityState_e', 2: 'swDisplayStateOpts_e'},
    # Round 19b.
    'SetSystemValue3': {1: 'swSetValueInConfiguration_e'},
    'CompConfigProperties5': {0: 'swComponentSuppressionState_e', 1: 'swComponentSolvingOption_e', 2: 'swComponentVisibilityState_e'},
    'MirrorComponents3': {7: 'swMirrorComponentNameModifier_e'},
}
# Enumerated property puts, validated at the put.
PROPERTY_ENUMS = {('ICustomBendAllowance', 'Type'): 'swBendAllowanceTypes_e',
                  ('ISheetMetalFeatureData', 'BendAllowanceType'): 'swBendAllowanceTypes_e',
                  ('ISMCornerReliefData', 'ReliefType'): 'swCornerReliefType_e',
                  ('IEdgeFlangeFeatureData', 'OffsetDimType'): 'swFlangeDimTypes_e',
                  ('IEdgeFlangeFeatureData', 'PositionType'): 'swFlangePositionTypes_e',
                  ('IEdgeFlangeFeatureData', 'OffsetType'): 'swFlangeOffsetTypes_e',
                  ('IEdgeFlangeFeatureData', 'AutoReliefType'): 'swSheetMetalReliefTypes_e'}


class EmptyVariant:
    """pythoncom.Empty: a VT_EMPTY argument (VBA's unassigned Variant). Behaves as an empty sequence where a mock reads it as one."""
    def __len__(self):
        return 0

    def __iter__(self):
        return iter(())

    def __bool__(self):
        return False

    def __repr__(self):
        return 'Empty'


EMPTY_VARIANT = EmptyVariant()


class RefPlaneObject:
    """The IRefPlane of a reference plane feature (IFeature.GetSpecificFeature2), not the IFeature."""
    def __init__(self, feature):
        self.feature = feature


class Variant:
    def __init__(self, kind, value):
        self.kind, self.value = kind, value


class Clock:
    """A stand-in for the twin's `time` module (scope['time'] = Clock()) whose perf_counter() moves only when a test moves it: clock.now += 130 is a
    recipe that took 130 s. Everything else (strftime, ...) is the real time module's."""

    def __init__(self):
        self.now = 1000.0

    def perf_counter(self):
        return self.now

    def __getattr__(self, name):
        return getattr(time, name)


class MockDesktop:
    """The Windows Desktop as the COM objects the builder asks (2026.12.02.1). `folder` is where it is (a real directory of the test, or None for a
    computer that has no Desktop); `special_folders_empty`: WScript.Shell SpecialFolders('Desktop') answers '' so Shell.Application's Desktop
    namespace (`namespace_path`, default the same folder) is asked; `writable`: False makes Scripting.FileSystemObject.CopyFile refuse (permission
    denied); `partial_copy`: CopyFile writes only part of the file. `asked` lists what the builder asked, in order."""

    def __init__(self, folder=None):
        self.folder = folder
        self.special_folders_empty = False
        self.namespace_path = None
        self.writable = True
        self.partial_copy = False
        self.asked, self.copies = [], []

    def where(self):
        return str(self.folder) if self.folder is not None else ''

    def path_via_namespace(self):
        return str(self.namespace_path) if self.namespace_path is not None else self.where()


class _DesktopShell:
    def __init__(self, desktop):
        self.desktop = desktop

    def SpecialFolders(self, name):
        self.desktop.asked.append('WScript.Shell.SpecialFolders(%s)' % name)
        return '' if self.desktop.special_folders_empty else self.desktop.where()


class _DesktopNamespace:
    def __init__(self, desktop):
        self.desktop = desktop

    @property
    def Self(self):
        return types.SimpleNamespace(Path=self.desktop.path_via_namespace())


class _DesktopShellApplication:
    def __init__(self, desktop):
        self.desktop = desktop

    def Namespace(self, number):
        self.desktop.asked.append('Shell.Application.Namespace(%s)' % number)
        if number != 0:
            raise ValueError('only the Desktop namespace (0) is modelled')
        return _DesktopNamespace(self.desktop)


class _DesktopFileSystem:
    def __init__(self, desktop):
        self.desktop = desktop

    def CopyFile(self, source, destination, overwrite=True):
        self.desktop.asked.append('FileSystemObject.CopyFile')
        if not self.desktop.writable:
            raise PermissionError(13, 'Permission denied')
        data = pathlib.Path(source).read_bytes()
        if self.desktop.partial_copy:
            data = data[:max(1, len(data) // 2)]
        pathlib.Path(destination).write_bytes(data)
        self.desktop.copies.append((str(source), str(destination)))


desktop = MockDesktop()


def install_pywin32():
    """No pywin32 import is needed on the test host. A fresh MockDesktop (no Desktop folder at all) is installed as `desktop`; a test sets
    desktop.folder (and the knobs) before the run."""
    global desktop
    desktop = MockDesktop()
    answers = {'WScript.Shell': lambda: _DesktopShell(desktop), 'Shell.Application': lambda: _DesktopShellApplication(desktop),
               'Scripting.FileSystemObject': lambda: _DesktopFileSystem(desktop)}

    def dispatch(obj):
        return answers[obj]() if isinstance(obj, str) and obj in answers else obj
    pythoncom = types.ModuleType('pythoncom')
    pythoncom.VT_BYREF, pythoncom.VT_I4 = 16384, 3
    pythoncom.IID_IDispatch = 'IDispatch'
    pythoncom.VT_ARRAY, pythoncom.VT_R8 = 8192, 5
    pythoncom.VT_DISPATCH = 9
    pythoncom.VT_VARIANT = 12
    pythoncom.VT_I2 = 2
    pythoncom.VT_BSTR = 8
    pythoncom.VT_BOOL = 11
    pythoncom.Empty = EMPTY_VARIANT
    client = types.ModuleType('win32com.client')
    client.VARIANT = Variant
    client.Dispatch = dispatch
    parent = types.ModuleType('win32com')
    parent.client = client
    dynamic = types.ModuleType('win32com.client.dynamic')
    dynamic.Dispatch = dispatch
    client.dynamic = dynamic
    modules = {'pythoncom': pythoncom, 'win32com': parent, 'win32com.client': client, 'win32com.client.dynamic': dynamic}
    return modules


class TypeAttributes(tuple):
    typekind = 4

    def __new__(cls, iid):
        return super().__new__(cls, (iid,))


class TypeInfo:
    def __init__(self, owner, name=None):
        self.owner, self.name = owner, name

    def GetContainingTypeLib(self):
        return TypeLibrary(self.owner), 0

    def GetTypeAttr(self):
        return TypeAttributes(self.name)


class TypeLibrary:
    names = ('IModelDoc2', 'IPartDoc', 'IAssemblyDoc', 'IEntity', 'ISketchLine', 'IDrawingDoc', 'ITableAnnotation')

    def __init__(self, owner):
        self.owner = owner

    def GetTypeInfoCount(self):
        return len(self.names)

    def GetDocumentation(self, index):
        return (self.names[index], '', 0, '')

    def GetTypeInfo(self, index):
        return TypeInfo(self.owner, self.names[index])


class InterfaceDispatch:
    def __init__(self, owner):
        self.owner = owner

    def GetTypeInfo(self):
        return TypeInfo(self.owner)

    def QueryInterface(self, iid, use_iid):
        owner = self.owner
        available = _interfaces(owner)
        if isinstance(owner, (Face, Edge, Vertex)):
            available = available + ('IEntity',)
        if isinstance(owner, BomTableAnnotation):
            # IView.InsertBomTable4 answers a BomTableAnnotation (IBomTableAnnotation); the rows are ITableAnnotation's, so they are reached by asking for it.
            if iid != 'ITableAnnotation' or use_iid != 'IDispatch':
                raise AssertionError('interface not implemented: ' + iid)
            owner.app.interface_queries.append(iid)
            return TableAnnotation(owner)
        if isinstance(owner, DrawingDocument):
            available = ('IModelDoc2', 'IDrawingDoc')
        elif isinstance(owner, Document):
            available = ('IModelDoc2', 'IPartDoc', 'IAssemblyDoc')
        if iid not in available or use_iid != 'IDispatch':
            raise AssertionError('interface not implemented: ' + iid)
        view = object.__new__(type(owner))
        view.__dict__.update(owner.__dict__)
        view.__dict__['_interface_override'] = (iid,)
        owner.app.interface_queries.append(iid)
        return view


class Feature:
    @property
    def _oleobj_(self):
        return InterfaceDispatch(self)

    @property
    def MaterialPropertyValues(self):
        return self.material

    @MaterialPropertyValues.setter
    def MaterialPropertyValues(self, values):
        self.material = values.value if isinstance(values, Variant) else values
        self.app.record('MaterialPropertyValues', tuple(self.material))

    def __init__(self, app, kind, next_feature=None):
        self.app, self.kind, self.next = app, kind, next_feature
        self._construction_geometry = False
        # Round 9: IFeature.Name; unique per feature, like the tree's "Helix/Spiral1".
        app.feature_serial = getattr(app, 'feature_serial', 0) + 1
        self.Name = '%s%d' % (kind, app.feature_serial)

    @property
    def ConstructionGeometry(self):
        return self._construction_geometry

    @ConstructionGeometry.setter
    def ConstructionGeometry(self, value):
        self._construction_geometry = value
        if value:  # only a construction set is recorded, so every recipe without construction keeps main's call sequence
            self.app.record('ConstructionGeometry', self.kind, value)

    def GetTypeName2(self):
        return self.kind

    def GetSpecificFeature2(self):
        # Round 10: a helix feature's IReferenceCurve (its first edge is the curve the plane is built on).
        # Round 19c: a mate feature (a MateGroup sub-feature) gives its IMate2.
        self.app.record('GetSpecificFeature2', self.kind)
        if self.kind == 'MateFeature' and not self.app.mate_variation_unreadable:
            return MateInfo(self.app, self.mate)
        if self.kind == 'RefPlane' and isinstance(getattr(self, 'plane', None), tuple):
            return RefPlaneObject(self)
        return ReferenceCurve(self.app, self) if self.kind == 'Helix' else None

    def GetFaces(self):
        # A boss's faces retain the identity of their owning solid for cut scope.
        def select_body(append, data):
            self.app.record('Body.Select2', self.Name, append, data.Mark)
            if data.Mark != 8:
                raise AssertionError('Cut scope bodies require selection mark 8')
            if not append:
                self.app.selections = []
            self.app.selections.append((self.scope_body, data.Mark))
            return True
        if not hasattr(self, 'scope_body'):
            self.scope_body = types.SimpleNamespace(Select2=select_body)
        return [types.SimpleNamespace(GetBody=lambda: self.scope_body)]

    def GetNextFeature(self):
        return self.next

    def Select2(self, append, mark):
        self.app.record('Select2', self.kind, append, mark)
        # Round 9 failure injection: Select2 returns False although the feature is selected (the SolidWorks 2026
        # behaviour of Select4), or returns False and selects nothing (so the by-name fallback is needed).
        if self.kind in self.app.select2_nothing_kinds:
            return False
        if not append:
            self.app.selections = []
        self.app.selections = getattr(self.app, 'selections', []) + [(self, mark)]
        self.app.sketch_select_route = 'Select2'
        if hasattr(self, 'plane'):
            self.app.currentdoc.SketchManager.ActiveSketch.__dict__['plane'] = self.plane
        tilted_plane = self.kind == 'RefPlane' and isinstance(getattr(self, 'plane', None), tuple) and self.plane[0] == 'matrix'
        return not (self.app.select2_false_but_selects and (self.kind == 'Helix' or tilted_plane))

    def GetCenterPoint2(self):
        # ISketchArc.GetCenterPoint2: the circle's centre point, which Select4 can select (Pierce relation).
        self.app.record('GetCenterPoint2')
        if '_centre_point' not in self.__dict__:
            object.__setattr__(self, '_centre_point', CentrePoint(self.app, getattr(self, 'center', (0.0, 0.0, 0.0))))
        return self._centre_point

    def Select4(self, append, data):
        self.app.record('Select4', self.kind, append, getattr(data, 'Mark', 0))
        if not append:
            self.app.selections = []
        self.app.selections = getattr(self.app, 'selections', []) + [(self, getattr(data, 'Mark', 0))]
        # Field defect double (revision 34.4.0, round 3): topology Select4
        # returned False although the entity was selected.
        if getattr(self.app, 'select4_false_but_selects', False) and isinstance(self, (Face, Edge, Vertex)):
            return False
        return True

    def GetDefinition(self):
        self.app.record('GetDefinition', self.kind)
        return getattr(self, 'definition', None)

    def ModifyDefinition(self, data, doc, component):
        self.app.record('ModifyDefinition', self.kind, type(data).__name__)
        if getattr(self.app, 'modify_definition_fails', False):
            return False
        if isinstance(data, SimpleFilletFeatureData2) and getattr(self.app, 'fillet_edit_to_variable_fails', False):
            return False
        self.definition = data
        if isinstance(data, MirrorComponentFeatureData):
            values = data.ComponentOrientationsAlignToComponentOrigin
            if getattr(self.app, 'mirror_definition_raises', False):
                raise RuntimeError('Automation error\nThe operation could not be performed.')
            # Round 25: a knob where the definition takes Integer (VT_I2) orientations and refuses the Long array the macro and the twin set.
            if getattr(self.app, 'mirror_definition_needs_integer', False) and getattr(values, 'kind', None) != 8192 | 2:
                return False
            values = tuple(getattr(values, 'value', values) or ())
            # SolidWorks adds an undo entry of its own for a modified feature: the next EditUndo2 takes only that (the mirror stays).
            self.doc.mirror_undo.append([])
            if not data.accessed or self.app.mirror_orientation_works_with not in ('any', 'definition'):
                return True          # accepted, and nothing turns (the field's array form behaved so)
            for component, orientation in zip(self.made, values):
                component.transform = MathTransform(self.app, self.pose(orientation))
            return True
        if isinstance(data, SheetMetalFeatureData):
            data.commit()
        if self.kind == 'SMBaseFlange' and kfactor_route(self.app) == 'baseflange_modify' and getattr(data, 'allowance', None) is not None:
            target = self.sheet_feature.definition
            target.allowance = data.allowance
            target._members = [data.allowance.Type, data.allowance.KFactor]
        if self.kind == 'SMBaseFlange' and kfactor_route(self.app) in ('baseflange_members', 'baseflange_members_modify') and getattr(data, 'k_members', {}).get('OverrideKFactor'):
            target = self.sheet_feature.definition
            target.allowance = CustomBendAllowance(self.app)
            target.allowance.Type, target.allowance.KFactor = 2, data.k_members['KFactor']
            target._members = [target.allowance.Type, target.allowance.KFactor]
        if getattr(self, 'side_mode', None) and hasattr(data, 'settings'):
            self.definition.settings = dict(data.settings)
            base_flange_side(self.app, self)  # the feature regenerates from the modified definition
        return True

    def GetFirstDisplayDimension(self):
        self.app.record('GetFirstDisplayDimension', self.kind)
        return getattr(self, 'first_dimension', None)

    def IsSuppressed2(self, option, names):
        self.app.record('IsSuppressed2', option)
        return (getattr(self, 'suppressed', False),)

    def SetSuppression2(self, state, option, names):
        self.app.record('FeatureSetSuppression2', self.kind, state, option)
        if getattr(self.app, 'feature_suppression_fails', False):
            return False
        self.suppressed = state == 0
        return True

    def GetFirstSubFeature(self):
        self.app.record('GetFirstSubFeature', self.kind)
        subs = getattr(self, 'subfeatures', [])
        return subs[0] if subs else None

    def GetNextSubFeature(self):
        self.app.record('GetNextSubFeature', self.kind)
        return getattr(self, 'next_sub', None)

    def GetStartPoint2(self):
        return self.ends[0]

    def GetEndPoint2(self):
        return self.ends[1]


class MateInfo:
    """IMate2 of a mate: Type, Alignment and the limits (MaximumVariation / MinimumVariation: metres for a distance, radians for an angle)."""
    def __init__(self, app, mate):
        typ, align, flip, distance, upper, lower, angle, angle_upper, angle_lower = mate.arguments
        self.app, self.Type, self.Alignment = app, typ, align
        # Round 20 (field 2026.11.24.3): the variations are RELATIVE to the mate's own value (its distance or angle), not absolute:
        # -20..20 mm asked with the distance 20 mm read back -40..0, 0..45 deg with the angle 45 read -45..0. Set app.mate_variation_absolute
        # for the earlier (wrong) model.
        if self.app.mate_variation_absolute:
            pose = 0.0
        else:
            pose = angle if typ == 6 else (distance if typ == 5 else 0.0)
        self.MaximumVariation, self.MinimumVariation = ((angle_upper, angle_lower) if typ == 6 else (upper, lower))
        self.MaximumVariation -= pose
        self.MinimumVariation -= pose


def _same_entity(a, b):
    keys = ('kind', 'point', 'tangent', 'Normal')
    da, db = getattr(a, '__dict__', {}), getattr(b, '__dict__', {})
    return da.get('kind') in ('Edge', 'Face', 'Vertex') and all(da.get(k) == db.get(k) for k in keys) and da.get('owner') is db.get('owner')


class SketchPoint:
    def __init__(self, app, x, y):
        self.app, self.X, self.Y, self.Z = app, x, y, 0.0


class CustomBendAllowance:
    def __init__(self, app):
        self.app, self.Type, self.KFactor = app, 1, 0.5


def kfactor_route(app):
    """Round 21 (field 2026.11.24.4, SolidWorks 2021, revision 29): where a K-factor can be put on a base flange built without Initialize.
    None on every other revision (the members of the Sheet-Metal data work). With sw2021_sheet_metal the members are IGNORED (ModifyDefinition
    returns True and the Sheet-Metal feature keeps the default 0.5) and app.kfactor_takes names the one place that works:
    'allowance_object' (the default: ISheetMetalFeatureData.SetCustomBendAllowance), 'data' (IBaseFlangeFeatureData.SetCustomBendAllowance
    before CreateFeature), 'baseflange_modify' (the base flange feature's own definition and ModifyDefinition), 'baseflange_members' (round 23: the pre-2022 members
    OverrideKFactor and KFactor of IBaseFlangeFeatureData, put on the data before CreateFeature or on the built flange before its ModifyDefinition),
    'baseflange_members_modify' (the same members, taken only on the built flange's ModifyDefinition) or
    'none'. Round 23 adds app.sw2021_gauge_table (the Sheet-Metal feature has a gauge table in force: every K-factor change reaches ModifyDefinition and is
    dropped, unless the same ModifyDefinition also has the gauge table off with SetUseGaugeTable(False)) and app.sw2021_insert_form ('verified': the
    insert answers Nothing unless it is called in the form the Help examples and the field-verified calls use; 'v1': only the older 16-argument
    InsertSheetMetalBaseFlange builds; None: no insert builds) and app.sw2021_insert_raises ('verified', 'v1' or 'both': that call raises instead of
    answering)."""
    if not getattr(app, 'sw2021_sheet_metal', False):
        return None
    return getattr(app, 'kfactor_takes', 'allowance_object')


class SheetMetalFeatureData:
    def __init__(self, app, thickness, radius, allowance):
        self.app, self.Thickness, self.BendRadius = app, thickness, radius
        # Passing no allowance object gives the document's default (not the recipe's K-factor).
        self.allowance = allowance if allowance is not None else CustomBendAllowance(app)
        self._members = [self.allowance.Type, self.allowance.KFactor]
        self._staged, self._staged_allowance = {}, None
        # Round 23: a gauge table in force (app.sw2021_gauge_table) and the material's sheet-metal parameters; see commit().
        self._gauge, self._staged_gauge = bool(getattr(app, 'sw2021_gauge_table', False)), None
        self.UseMaterialSheetMetalParameters = False

    # Round 21: member writes are staged on the data object and become the feature's values when ModifyDefinition accepts them (a refused
    # ModifyDefinition keeps the old ones); GetCustomBendAllowance reads the feature's committed values.
    @property
    def BendAllowanceType(self):
        return self._staged.get(0, self._members[0])

    @BendAllowanceType.setter
    def BendAllowanceType(self, value):
        self.app.record('SheetMetalMember', 'BendAllowanceType', value)
        if kfactor_route(self.app) is None:
            self._staged[0] = value

    @property
    def KFactor(self):
        return self._staged.get(1, self._members[1])

    @KFactor.setter
    def KFactor(self, value):
        self.app.record('SheetMetalMember', 'KFactor', value)
        if kfactor_route(self.app) is None:
            self._staged[1] = value

    def commit(self):
        gauge = self._gauge if self._staged_gauge is None else self._staged_gauge
        if gauge:
            # Round 23 (SolidWorks 2021): while a gauge table is in force the K-factor is the table's; the change is accepted and dropped.
            self._staged.clear()
            self._staged_allowance = None
        self._gauge, self._staged_gauge = gauge, None
        for index, value in self._staged.items():
            self._members[index] = value
        self._staged.clear()
        if self._staged_allowance is not None:
            self.allowance = self._staged_allowance
            self._members = [self.allowance.Type, self.allowance.KFactor]
            self._staged_allowance = None

    def GetUseGaugeTable(self, use, file):
        """Round 23: ISheetMetalFeatureData.GetUseGaugeTable(ByRef UseGaugeTable, ByRef GaugeTableFile) -> swSheetMetalModifierError_e (0 none)."""
        self.app.record('GetUseGaugeTable')
        use.value = self._gauge
        file.value = 'gauge.xls' if self._gauge else ''
        return 0

    def SetUseGaugeTable(self, use, file):
        self.app.record('SetUseGaugeTable', use)
        self._staged_gauge = use
        return 0

    def GetCustomBendAllowance(self):
        if kfactor_route(self.app) is not None:
            # SolidWorks 2021: a copy; it takes effect only when put back with SetCustomBendAllowance and the feature is modified.
            copy_of = CustomBendAllowance(self.app)
            copy_of.Type, copy_of.KFactor = self.allowance.Type, self.allowance.KFactor
            return copy_of
        self.allowance.Type, self.allowance.KFactor = self._members
        return self.allowance

    def SetCustomBendAllowance(self, allowance):
        if not isinstance(allowance, CustomBendAllowance):
            raise TypeError('SetCustomBendAllowance requires an ICustomBendAllowance')
        self.app.record('SetSheetBendAllowance', allowance.Type, allowance.KFactor)
        if kfactor_route(self.app) in (None, 'allowance_object'):
            self._staged_allowance = allowance

    def AccessSelections(self, doc, component):
        self.app.record('AccessSelections', 'SheetMetal')
        return True

    def ReleaseSelectionAccess(self):
        self.app.record('ReleaseSelectionAccess', 'SheetMetal')


class BaseFlangeFeatureData:
    def __init__(self, app):
        self.app = app
        self.settings = {}
        self.allowance = None
        # Round 23: the members of the releases before 2022 (interop 25.5.0): KFactor with OverrideKFactor, and the gauge-table overrides. They are kept
        # apart from `settings` (what CreateFeature records and the existing tests compare).
        self.k_members = {'OverrideKFactor': False, 'KFactor': 0.5, 'OverrideRadius': False, 'OverrideThickness': False}

    def Initialize(self, use_material, override_allowance, allowance, override_relief, relief_type, use_ratio, ratio, width, depth):
        if getattr(self.app, 'sw2021_sheet_metal', False):
            # SolidWorks 2021 (revision 29, field 2026.11.24.3): the base flange feature data has no Initialize (Err 438).
            raise AttributeError("Object doesn't support this property or method: Initialize")
        self.app.record('InitializeBaseFlange', use_material, override_allowance, relief_type, ratio)
        validate_enum('swSheetMetalReliefTypes_e', relief_type)
        self.allowance = allowance

    def SetCustomBendAllowance(self, allowance):
        if kfactor_route(self.app) not in ('data', 'baseflange_modify'):
            raise AttributeError("Object doesn't support this property or method: SetCustomBendAllowance")
        if not isinstance(allowance, CustomBendAllowance):
            raise TypeError('SetCustomBendAllowance requires an ICustomBendAllowance')
        self.app.record('SetBaseFlangeBendAllowance', allowance.Type, allowance.KFactor)
        self.allowance = allowance

    def GetCustomBendAllowance(self):
        if kfactor_route(self.app) not in ('data', 'baseflange_modify'):
            raise AttributeError("Object doesn't support this property or method: GetCustomBendAllowance")
        self.app.record('GetBaseFlangeBendAllowance')
        return self.allowance

    def AccessSelections(self, doc, component):
        self.app.record('AccessSelections', 'BaseFlange')
        return True

    def ReleaseSelectionAccess(self):
        self.app.record('ReleaseSelectionAccess', 'BaseFlange')


for _name in ('Thickness', 'ReverseThickness', 'BendRadius', 'UseGaugeTable', 'ReverseDirection'):
    def _bf_property(name=_name):
        def put(self, value):
            self.settings[name] = value
        # The two reverse flags read False until set (round 7).
        default = False if name.startswith('Reverse') else None
        return property(lambda self: self.settings.get(name, default), put)
    setattr(BaseFlangeFeatureData, _name, _bf_property())


for _name in ('OverrideKFactor', 'KFactor', 'OverrideRadius', 'OverrideThickness'):
    def _bf_k_property(name=_name):
        def put(self, value):
            self.k_members[name] = value
        return property(lambda self: self.k_members[name], put)
    setattr(BaseFlangeFeatureData, _name, _bf_k_property())


class SimpleFilletFeatureData2:
    def __init__(self, app):
        self.app = app
        self.settings = {}
        self.fillet_type = None
        self.radii = {}
        self.radii_items = []

    def Initialize(self, fillet_type):
        self.app.record('InitializeFillet', fillet_type)
        validate_enum('swFeatureFilletType_e', fillet_type)
        self.fillet_type = fillet_type
        return True

    @property
    def Type(self):
        return self.fillet_type

    def _items(self):
        edges = self.settings.get('Edges')
        edges = edges.value if isinstance(edges, Variant) else (edges or ())
        if self.fillet_type != 1:
            return []
        # A variable-radius fillet has one item per end vertex of each edge.
        return [v for e in edges for v in (e.GetStartVertex(), e.GetEndVertex())]

    @property
    def FilletItemsCount(self):
        # Round 7 field defect (revision 34.4.0): -1 until AccessSelections has been called.
        if getattr(self.app, 'fillet_items_need_access', False) and not getattr(self, 'accessed', False):
            return -1
        return len(self._items())

    def AccessSelections(self, doc, component):
        self.app.record('AccessSelections', 'Fillet')
        if self.app.fillet_access_selections_disconnects:
            # Round 8 field defect (34.4.0, P04d/e): the feature data object is gone.
            raise RuntimeError('Automation error\nThe object invoked has disconnected from its clients. ')
        self.accessed = True
        return True

    def ReleaseSelectionAccess(self):
        self.app.record('ReleaseSelectionAccess', 'Fillet')

    def GetFilletItemAtIndex(self, index):
        self.app.record('GetFilletItemAtIndex', index)
        items = self._items()
        return items[index] if 0 <= index < len(items) else None

    def SetRadius(self, item, radius):
        self.app.record('SetRadius', item.kind, radius)
        self.radii[id(item)] = radius
        self.radii_items.append(item)

    def GetRadius(self, item):
        return self.radii.get(id(item), 0.0)


class VariableFilletFeatureData2:
    """Round 15: CreateDefinition(swFmVarFillet) is IVariableFilletFeatureData2: vertex radii, no Edges setter."""
    def __init__(self, app):
        self.app = app
        self.settings = {}
        self.radii = {}
        self.radii_items = []
        self.edge_count = sum(1 for e, m in getattr(app, 'selections', []) if e.kind == 'Edge' and m == 1)

    @property
    def FilletEdgeCount(self):
        return self.edge_count

    def SetRadius(self, item, radius):
        self.app.record('SetRadius', item.kind, radius)
        self.radii[id(item)] = radius
        self.radii_items.append(item)

    def GetRadius(self, item):
        return self.radii.get(id(item), 0.0)

    @property
    def DefaultRadius(self):
        return self.settings.get('DefaultRadius')

    @DefaultRadius.setter
    def DefaultRadius(self, value):
        self.settings['DefaultRadius'] = value


for _name in ('Edges', 'DefaultRadius', 'IsMultipleRadius'):
    def _sf_property(name=_name):
        def put(self, value):
            self.settings[name] = value
        return property(lambda self: self.settings.get(name), put)
    setattr(SimpleFilletFeatureData2, _name, _sf_property())


class SMCornerReliefData:
    def __init__(self, app, index, relief_type):
        self.app, self.CornerIndex = app, index
        self.settings = dict(ReliefType=relief_type, SlotLength=0.0, SlotWidth=0.0, RatioToThickness=True)


# Round 10 (field, 34.4.0): the corner objects keep only the one slot dimension the relief type uses: round (0) SlotWidth, square (1)
# SlotLength; the other stays 0 and a put to it is dropped; tear (3) keeps neither. app.corner_keeps_both_slot_dimensions = True models
# the earlier assumption that both stick.
_CORNER_KEPT = {0: 'SlotWidth', 1: 'SlotLength'}
for _name in ('ReliefType', 'SlotLength', 'SlotWidth', 'RatioToThickness'):
    def _sc_property(name=_name):
        def put(self, value):
            if name in ('SlotLength', 'SlotWidth') and not getattr(self.app, 'corner_keeps_both_slot_dimensions', False) \
                    and _CORNER_KEPT.get(self.settings['ReliefType']) != name:
                return
            self.settings[name] = value
        return property(lambda self: self.settings.get(name), put)
    setattr(SMCornerReliefData, _name, _sc_property())


class CornerReliefFeatureData:
    def __init__(self, app):
        self.app = app
        self.corners = []
        self.corner_type = None
        self.body_scope = None

    def GetBodyScope(self):
        self.app.record('GetBodyScope')
        return self.body_scope

    def SetBodyScope(self, body):
        self.app.record('SetBodyScope')
        if body is None:
            return 2
        self.body_scope = body
        return 0

    def Initialize(self, corner_type):
        self.app.record('InitializeCornerRelief', corner_type)
        validate_enum('swCornerReliefBendType_e', corner_type)
        self.corner_type = corner_type
        return True

    def CollectAllCorners(self, relief_type, corners):
        self.app.record('CollectAllCorners', relief_type)
        validate_enum('swCornerReliefType_e', relief_type)
        count = getattr(self.app, 'flange_corner_count', 0)
        if getattr(self.app, 'corner_relief_error', 0):
            return self.app.corner_relief_error
        # Round 8 field defect (34.4.0, S03a-f/S05a): InvalidBody (2) until SetBodyScope has named the body;
        # corner_relief_scope_ignored: SetBodyScope is accepted but changes nothing.
        if getattr(self.app, 'corner_relief_needs_body_scope', False) and (self.body_scope is None or self.app.corner_relief_scope_ignored):
            return 2
        self.corners = [SMCornerReliefData(self.app, i, relief_type) for i in range(count)]
        corners.value = tuple(self.corners)
        return 0

    def GetCornerAtIndex(self, index, corner):
        self.app.record('GetCornerAtIndex', index)
        if not 0 <= index < len(self.corners):
            return 5
        corner.value = self.corners[index]
        return 0

    @property
    def CornerCount(self):
        return len(self.corners)


class EquationMgr:
    def __init__(self, app):
        self.app, self.equations = app, []

    def Add2(self, index, equation, solve):
        self.app.record('AddEquation', index, equation, solve)
        if getattr(self.app, 'equation_rejected', None) and self.app.equation_rejected in equation:
            return -1
        self.equations.append(equation)
        # A small evaluator: '"name" = 20mm' defines a global variable (mm); any other
        # '"D1@..." = expression' drives that dimension (metres) unless the double
        # app.equations_not_applied models SolidWorks ignoring the equation.
        import re
        match = re.fullmatch(r'\s*"([^"]+)"\s*=\s*(.+)', equation)
        if not hasattr(self.app, 'global_variables'):
            self.app.global_variables = {}
        name, rhs = match.groups()
        if rhs.endswith('mm') and '@' not in name:
            self.app.global_variables[name] = float(rhs[:-2])
        elif not getattr(self.app, 'equations_not_applied', False):
            expression = re.sub(r'"([^"]+)"', lambda m: repr(self.app.global_variables[m.group(1)]), rhs)
            self.app.dimensions[name].value_m = eval(expression, {'__builtins__': {}}, {}) * 0.001
        return len(self.equations) - 1

    def GetCount(self):
        return len(self.equations)

    def EvaluateAll(self):
        self.app.record('EvaluateAll')
        return len(self.equations)

    def Value(self, index):
        return self.app.equation_value(self.equations[index]) if hasattr(self.app, 'equation_value') else 0.0

    def Equation(self, index):
        return self.equations[index]


class EdgeFlangeFeatureData:
    def __init__(self, app):
        self.app = app
        self.edges, self.sketches = (), ()
        self.settings = {}
        self.allowance = None

    def SetCustomBendAllowance(self, allowance):
        # S02j: the flange's own bend allowance (ICustomBendAllowance, SolidWorks 2017+).
        if not isinstance(allowance, CustomBendAllowance):
            raise TypeError('SetCustomBendAllowance requires an ICustomBendAllowance')
        self.app.record('SetCustomBendAllowance', allowance.Type, allowance.KFactor)
        self.allowance = allowance

    def GetCustomBendAllowance(self):
        self.app.record('GetCustomBendAllowance', 'EdgeFlange')
        return self.allowance if self.allowance is not None else CustomBendAllowance(self.app)

    def AddEdges(self, edges, sketches):
        for array in (edges, sketches):
            if getattr(array, 'kind', None) != 8201:
                raise TypeError('AddEdges requires dispatch arrays')
        self.edges, self.sketches = edges.value, sketches.value
        self.app.record('AddEdges', len(self.edges), len(self.sketches))
        return 0 if len(self.edges) == len(self.sketches) and self.edges else 3


for _name in ('GapDistance', 'BendAngle', 'OffsetType', 'OffsetDistance', 'OffsetDimType', 'PositionType', 'UsePositionOffset',
              'UseDefaultBendAllowance', 'UseDefaultBendRadius', 'BendRadius', 'UseDefaultBendRelief',
              'AutoReliefType', 'UseReliefRatio', 'ReliefRatio', 'ReliefWidth', 'ReliefDepth'):
    def _property(name=_name):
        def put(self, value):
            self.settings[name] = value
        return property(lambda self: self.settings.get(name), put)
    setattr(EdgeFlangeFeatureData, _name, _property())


class LocalLinearPatternFeatureData:
    """ILocalLinearPatternFeatureData (the 2024 interop): the component pattern as feature data."""
    def __init__(self, app):
        self.app = app
        self.SeedComponentArray, self.D1Axis, self.D1Spacing, self.D1TotalInstances = None, None, 0.0, 0


class MirrorComponentFeatureData:
    """IMirrorComponentFeatureData (IFeature.GetDefinition of a MirrorCompFeat): the orientation of the instanced components as an array."""
    def __init__(self, app, feature):
        self.app, self.feature = app, feature
        self.ComponentOrientationsAlignToComponentOrigin = None
        self.accessed = False

    def AccessSelections(self, doc, component):
        self.app.record('AccessSelections', 'MirrorComponent')
        self.accessed = True
        return True

    def ReleaseSelectionAccess(self):
        self.app.record('ReleaseSelectionAccess', 'MirrorComponent')
        self.accessed = False


class SweepFeatureData:
    """ISweepFeatureData as far as the sweep of a helix uses it (Round 13)."""
    def __init__(self, app):
        self.app = app
        for name, value in (('TwistControlType', 0), ('Merge', False), ('FeatureScope', False), ('AutoSelect', False), ('MergeSmoothFaces', False)):
            object.__setattr__(self, name, value)


class ReferenceCurve:
    """IReferenceCurve of a helix: its first segment is an edge whose curve starts where the helix starts."""
    def __init__(self, app, helix):
        self.app, self.helix = app, helix

    def GetFirstSegment(self):
        self.app.record('GetFirstSegment')
        end = tuple(a + b for a, b in zip(self.helix.start, self.helix.end_offset))
        edge = Edge(self.app, self.helix.start, self.helix.tangent, ends=[self.helix.start, end])
        edge.end_point = end
        return edge

    def GetSegmentCount(self):
        self.app.record('GetSegmentCount')
        return 1

    def GetNextSegment(self):
        self.app.record('GetNextSegment')
        return None


class HelixFeatureData:
    """IHelixFeatureData as SolidWorks shows it after a helix is built (metres, radians, revolutions)."""
    def __init__(self, app, **values):
        self.app = app
        values.update(app.helix_readback_overrides)
        for name in ('DefinedBy', 'Height', 'Pitch', 'Revolution', 'StartingAngle', 'ReverseDirection', 'Clockwise',
                     'Taper', 'TaperAngle', 'TaperOutward'):
            setattr(self, name, values[name])
        self.regions = list(values.get('regions', []))
        self._variable = bool(values['VariablePitch'])
        self._count_override = values.get('PitchCount') if 'PitchCount' in values and not self.regions else None

    @property
    def VariablePitch(self):
        return self._variable

    @VariablePitch.setter
    def VariablePitch(self, value):
        # Round 11: switching a constant helix to variable pitch gives it two records, [revolution, pitch, height, diameter] (metres).
        self.app.record('VariablePitch', bool(value))
        self._variable = bool(value)
        if value and not self.regions:
            self.regions = [[0.0, self.Pitch, 0.0, 0.02], [self.Revolution, self.Pitch, self.Height, 0.02]]

    @property
    def PitchCount(self):
        return len(self.regions) if self._variable else 0

    def GetRegionParameterAtIndex(self, index, parameter):
        self.app.record('GetRegionParameterAtIndex', index, parameter)
        record = self.regions[index]
        return float(record[parameter]) if isinstance(record, list) else 0.0

    def SetRegionParameterAtIndex(self, index, parameter, value):
        # swSetHelixRegionParameterStatus_e: Succeeded 0, Failed 1, InvalidInput 2.
        self.app.record('SetRegionParameterAtIndex', index, parameter, value)
        if not (0 <= index < len(self.regions)) or parameter not in (0, 1, 2, 3):
            return 2
        self.regions[index][parameter] = value
        return 0

    def InsertRecord(self, index):
        self.app.record('InsertRecord', index)
        if self.app.helix_insert_record_refused or index > len(self.regions):
            return False
        self.regions.insert(index, [0.0, self.Pitch, 0.0, 0.02])
        return True

    def AddLastRecord(self, values):
        self.app.record('AddLastRecord', tuple(values))
        self.regions.append(list(values))
        return True


class MathTransform:
    def __init__(self, app, values):
        self.app, self.ArrayData = app, values


# IMathTransform.ArrayData is row-vector (rotation 0-8 by rows, translation 9-11, scale 12): world = local * R + t, so array row i is the
# world image of the local axis i (the emitter's matrix_point uses the same convention). Round 19 (A11 and up) composes them.
IDENTITY16 = (1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0)


def compose_transforms(child, parent):
    """A component's transform in its parent assembly (child) followed by the parent's own: the total transform."""
    rotation = [sum(child[3*i + k] * parent[3*k + j] for k in range(3)) for i in range(3) for j in range(3)]
    translation = [sum(child[9 + k] * parent[3*k + j] for k in range(3)) + parent[9 + j] for j in range(3)]
    return tuple(rotation + translation + [child[12] * parent[12], 0.0, 0.0, 0.0])


def invert_transform(values):
    """The inverse of a rigid transform of the ArrayData layout (rotation rows, translation, scale)."""
    rotation = [values[3 * j + i] for i in range(3) for j in range(3)]          # the transpose
    translation = [-sum(values[9 + k] * values[3 * j + k] for k in range(3)) for j in range(3)]
    return tuple(rotation + translation + [1.0 / values[12], 0.0, 0.0, 0.0])


def transform_point(values, point):
    return tuple(sum(point[k] * values[3*k + j] for k in range(3)) + values[9 + j] for j in range(3))


def transform_vector(values, vector):
    return tuple(sum(vector[k] * values[3*k + j] for k in range(3)) for j in range(3))


def _dot(a, b):
    return sum(x * y for x, y in zip(a, b))


def _cross(a, b):
    return (a[1]*b[2] - a[2]*b[1], a[2]*b[0] - a[0]*b[2], a[0]*b[1] - a[1]*b[0])


def _unit(v):
    size = math.sqrt(_dot(v, v))
    return tuple(x / size for x in v) if size else tuple(v)


def rotate_about(values, axis, angle):
    """The transform `values` turned by `angle` (radians) about a world axis through its own origin (Rodrigues; row-vector arrays)."""
    axis = _unit(axis)
    c, s = math.cos(angle), math.sin(angle)
    x, y, z = axis
    q = [[c + x*x*(1-c), x*y*(1-c) - z*s, x*z*(1-c) + y*s],
         [y*x*(1-c) + z*s, c + y*y*(1-c), y*z*(1-c) - x*s],
         [z*x*(1-c) - y*s, z*y*(1-c) + x*s, c + z*z*(1-c)]]            # column convention: v' = Q v
    rotation = [sum(values[3*i + k] * q[j][k] for k in range(3)) for i in range(3) for j in range(3)]   # R_row * Q^T
    return tuple(rotation) + tuple(values[9:])


# Round 19b: the boxes of the box parts and P04a (metres; x, y, z min then max, standing on the origin) for IComponent2.GetBox of a placed one;
# the real GetBox is padded by about 0.44 mm on every side. Other parts keep the fixed pin box the older tests use.
PART_BOXES = {'P01a': (-.01, -.015, 0.0, .01, .015, .010), 'P01b': (-.01, -.015, 0.0, .01, .015, .012), 'P04a': (-.01, -.015, 0.0, .01, .015, .010)}
BOX_PAD = .00044


def part_kind(name):
    return next((k for k in PART_BOXES if k in str(name)), None)


def rotate_vector(vector, axis, angle):
    """A vector turned by `angle` about a world axis through the origin (Rodrigues)."""
    axis = _unit(axis)
    c, s = math.cos(angle), math.sin(angle)
    cross = _cross(axis, vector)
    along = _dot(axis, vector) * (1 - c)
    return tuple(vector[i] * c + cross[i] * s + axis[i] * along for i in range(3))


def matrix_array(rows, t):
    """IMathTransform.ArrayData of the rotation `rows` (world = rows * local) and translation t: the nine numbers are the transpose."""
    return tuple(rows[j][i] for i in range(3) for j in range(3)) + tuple(t) + (1.0, 0.0, 0.0, 0.0)


# SolidWorks' default-plane sketch axes (u, v, normal) in model space, by the
# emitter's names: XY = Front (+Z normal), XZ = Top (+Y normal, sketch y = -Z),
# YZ = Right (+X normal, sketch x = -Z). An offset plane keeps its base's axes.
PLANE_AXES = {
    'XY': ((1, 0, 0), (0, 1, 0), (0, 0, 1)),
    'XZ': ((1, 0, 0), (0, 0, -1), (0, 1, 0)),
    'YZ': ((0, 0, -1), (0, 1, 0), (1, 0, 0)),
}


def model_to_sketch_values(plane):
    """IMathTransform.ArrayData (16 doubles) of a model-to-sketch transform.

    Layout: rotation rows 0-8, translation 9-11, scale 12, unused 13-15, applied
    to a row vector: local = (p x R) * scale + t. Column j of R is sketch axis j."""
    offset = 0
    if isinstance(plane, tuple):
        plane, offset = plane
    axes = PLANE_AXES[plane]
    origin = tuple(offset * n for n in axes[2])
    rotation = [float(axes[j][i]) for i in range(3) for j in range(3)]
    translation = [-float(sum(o * a for o, a in zip(origin, axis))) for axis in axes]
    return tuple(rotation + translation + [1.0, 0.0, 0.0, 0.0])


class SelectData:
    def __init__(self, app):
        self.app, self.Mark, self.View = app, 0, None


class SelectionManager:
    def __init__(self, app):
        self.app = app

    def CreateSelectData(self):
        return SelectData(self.app)

    def GetSelectedObjectCount2(self, mark):
        selections = getattr(self.app, 'selections', [])
        return len([s for s in selections if mark == -1 or s[1] == mark])

    TYPES = {'Edge': 1, 'Face': 2, 'Vertex': 3, 'Sketch': 9, 'Helix': 23}

    def GetSelectedObjectType3(self, index, mark):
        # Round 13: swSelectType_e of the index-th (1-based) selected object: swSelEDGES 1, swSelFACES 2, swSelVERTICES 3, swSelSKETCHES 9,
        # swSelREFCURVES 23, anything else swSelBODYFEATURES 22.
        selections = [s for s in getattr(self.app, 'selections', []) if mark == -1 or s[1] == mark]
        return self.TYPES.get(selections[index - 1][0].kind, 22) if 1 <= index <= len(selections) else 0

    def GetSelectedObjectMark(self, index):
        selections = getattr(self.app, 'selections', [])
        return selections[index - 1][1] if 1 <= index <= len(selections) else 0

    def GetSelectedObjectsComponent4(self, index, mark):
        """Round 23: ISelectionMgr.GetSelectedObjectsComponent4: the component the index-th (1-based) selected object belongs to, as the TOP assembly
        sees it (a SelectedHandle: the one handle IDragOperator.AddComponent accepts when app.drag_operator_refuses_non_selected is set)."""
        self.app.record('GetSelectedObjectsComponent4', index, mark)
        selections = [s for s in getattr(self.app, 'selections', []) if mark == -1 or s[1] == mark]
        if not 1 <= index <= len(selections):
            return None
        entity = selections[index - 1][0]
        owner = entity if isinstance(entity, Component) else getattr(entity, 'owner', None)
        return SelectedHandle.of(owner) if isinstance(owner, Component) else None


class MathPoint:
    def __init__(self, app, coordinates):
        self.app = app
        self.ArrayData = coordinates

    def MultiplyTransform(self, transform):
        m = transform.ArrayData
        p = self.ArrayData
        local = tuple((p[0]*m[j] + p[1]*m[3+j] + p[2]*m[6+j]) * m[12] + m[9+j] for j in range(3))
        # Field defect double: SolidWorks 2026 (revision 34.4.0) returned all
        # zeros for every transformed sketch point.
        if getattr(self.app, 'zero_math_points', False):
            local = (0.0, 0.0, 0.0)
        # Suspected from round 3 (P09 boss at z = 0 on the +Y face, no zero
        # detected): in-plane coordinates zero while the normal one is not.
        if getattr(self.app, 'partial_zero_math_points', False):
            local = (0.0, 0.0, 0.001)
        # a volunteer's revision 31.5.0 W01f: plausible in-plane values but off the sketch plane in z.
        if getattr(self.app, 'z_off_math_points', False):
            local = (local[0], local[1], local[2] - 7.93266968436604e-4)
        return MathPoint(self.app, local)


class MathUtility:
    def __init__(self, app):
        self.app = app

    def CreateTransform(self, values):
        return MathTransform(self.app, values.value)

    def CreatePoint(self, point):
        return MathPoint(self.app, point.value)


class Sketch:
    def __init__(self, app):
        self.app = app
        self.plane = 'XY'
        self.segments = []

    def GetSketchSegments(self):
        self.app.record('GetSketchSegments', len(self.segments))
        return tuple(self.segments) or None

    @property
    def ModelToSketchTransform(self):
        if isinstance(self.plane, tuple) and self.plane[0] == 'matrix':
            return MathTransform(self.app, self.plane[1])
        values = model_to_sketch_values(self.plane)
        # A transform whose matrix is unusable too (the plane-map fallback case).
        if getattr(self.app, 'zero_transform_matrix', False):
            values = (0.0,) * 16
        return MathTransform(self.app, values)



class SketchManager:
    def __init__(self, app):
        self.app = app
        self.ActiveSketch = Sketch(app)
        self.AddToDB = False
        self.pending_circles = []
        self.open_3d = False

    def Insert3DSketch(self, update):
        # Round 23: a 3D sketch is ONE feature, as in SolidWorks: the first call opens it (the feature is in the tree), the second closes it.
        self.app.record('Insert3DSketch', update)
        if not self.open_3d:
            self.app.currentdoc.latest = Feature(self.app, 'Sketch')
        self.open_3d = not self.open_3d

    def InsertSketch(self, update):
        self.app.record('InsertSketch', update)
        sketch = Feature(self.app, 'Sketch')
        # Round 9: the circles (radius, metres) the closed sketch holds; a helix is built from the first one.
        sketch.circles, self.pending_circles = list(self.pending_circles), []
        self.app.currentdoc.latest = sketch

    def note_extent(self, low, high):
        """F10a (a component made in the assembly recipe): the extent of the sketch just drawn on XY (metres), for the saved part's box."""
        doc = self.app.currentdoc
        old = getattr(doc, 'sketch_extent', None)
        doc.sketch_extent = (low, high) if old is None else (tuple(min(a, b) for a, b in zip(old[0], low)), tuple(max(a, b) for a, b in zip(old[1], high)))

    def CreateCornerRectangle(self, x1, y1, z1, x2, y2, z2):
        self.app.record('CreateCornerRectangle', x1, y1, z1, x2, y2, z2)
        self.note_extent((min(x1, x2), min(y1, y2)), (max(x1, x2), max(y1, y2)))
        return [Feature(self.app, 'Line') for _ in range(4)]

    def CreateCircleByRadius(self, x, y, z, radius):
        self.app.record('CreateCircleByRadius', x, y, z, radius)
        self.note_extent((x - radius, y - radius), (x + radius, y + radius))
        self.pending_circles.append(radius)
        circle = Feature(self.app, 'Circle')
        circle.center = (x, y, z)
        return circle

    def CreateLine(self, x1, y1, z1, x2, y2, z2):
        self.app.record('CreateLine', x1, y1, z1, x2, y2, z2)
        line = Feature(self.app, 'Line')
        line.line_ends_m = ((x1, y1, z1), (x2, y2, z2))
        document = self.app.currentdoc
        if isinstance(document, DrawingDocument):
            # A line drawn in the active drawing view (sheet coordinates): it stays selected unless the knob says SolidWorks leaves nothing selected.
            self.app.section_line = line
            shift = 0.001 if self.app.line_points_shifted else 0.0
            line.ends = (SketchPoint(self.app, x1 + shift, y1), SketchPoint(self.app, x2 + shift, y2))
            if not self.app.section_line_unselected:
                self.app.selections = [(line, 0)]
        return line

    def CreateCenterLine(self, x1, y1, z1, x2, y2, z2):
        self.app.record('CreateCenterLine', x1, y1, z1, x2, y2, z2)
        segment = Feature(self.app, 'CenterLine')
        segment.ConstructionGeometry = True
        return segment

    def CreatePoint(self, x, y, z):
        self.app.record('CreatePoint', x, y, z)
        return Feature(self.app, 'Point')

    def Create3PointArc(self, x1, y1, z1, x2, y2, z2, x3, y3, z3):
        self.app.record('Create3PointArc', x1, y1, z1, x2, y2, z2, x3, y3, z3)
        return Feature(self.app, 'Arc')

    def SketchUseEdge3(self, chain, inner):
        self.app.record('SketchUseEdge3', chain, inner)
        edges = [e for e, _ in getattr(self.app, 'selections', []) if e.kind == 'Edge']
        if len(edges) != 1 or not isinstance(self.ActiveSketch.plane, tuple):
            return False
        m = self.ActiveSketch.plane[1]
        def local(p):
            return tuple((p[0]*m[j] + p[1]*m[3+j] + p[2]*m[6+j]) * m[12] + m[9+j] for j in range(3))
        line = Feature(self.app, 'Line')
        line.ends = tuple(SketchPoint(self.app, *local(v.point)[:2]) for v in edges[0].vertices)
        self.ActiveSketch.segments.append(line)
        return True


def base_flange_side(app, feature):
    doc, flags, made = app.currentdoc, feature.definition.settings, feature.created
    flag = lambda source, name: bool(source.get(name, False))
    mode = feature.side_mode
    if mode == 'direction':
        good = flag(flags, 'ReverseDirection')
    elif mode == 'modify_thickness':
        good = flag(flags, 'ReverseThickness') != flag(made, 'ReverseThickness')
    elif mode == 'modify_direction':
        good = (flag(flags, 'ReverseDirection') != flag(made, 'ReverseDirection')
                and flag(flags, 'ReverseThickness') == flag(made, 'ReverseThickness'))
    else:
        good = False
    doc.shift = {} if good else {2: -feature.thickness}


class FeatureManager:
    def __init__(self, app):
        self.app = app

    def feature(self, name, args, count):
        if len(args) != count:
            raise AssertionError('%s requires %d arguments, got %d' % (name, count, len(args)))
        self.app.record(name, *args)
        return Feature(self.app, name)

    def InsertRefPlane(self, constraint1, distance, constraint2, distance2, constraint3, distance3):
        self.app.record('InsertRefPlane', constraint1, distance, constraint2, distance2, constraint3, distance3)
        feature = Feature(self.app, 'RefPlane')
        if (constraint1, constraint2) == (514, 0):
            # Round 10: the curve alone, Perpendicular | OriginOnCurve: the plane is normal to the curve at its start.
            selected = getattr(self.app, 'selections', [])
            helix = next((e for e, m in selected if e.kind == 'Helix' and m == 0), None)
            if helix is None or len(selected) != 1 or (distance, distance2, constraint3, distance3) != (0, 0, 0, 0):
                raise AssertionError('InsertRefPlane perpendicular|OriginOnCurve needs the helix alone selected')
            if self.app.plane_not_created:
                return None
            feature.plane = ('matrix', self._plane_normal_to(helix.start, helix.tangent))
            self.app.currentdoc.latest = feature
            return types.SimpleNamespace()
        if (constraint1, constraint2) == (2, 4):
            # Round 9: a plane perpendicular to the selected curve (mark 0) through the selected point (mark 1).
            selected = getattr(self.app, 'selections', [])
            helix = next((e for e, m in selected if e.kind == 'Helix' and m == 0), None)
            point = next((e for e, m in selected if e.kind in ('Point', 'Vertex') and m == 1 and (hasattr(e, 'coordinates') or hasattr(e, 'point'))), None)
            if point is not None and not hasattr(point, 'coordinates'):
                point.coordinates = point.point  # a vertex selected by object
            if helix is None or point is None or (distance, distance2, constraint3, distance3) != (0, 0, 0, 0):
                raise AssertionError('InsertRefPlane perpendicular/coincident needs the helix at mark 0 and its start point at mark 1')
            if self.app.plane_not_created:
                return None
            start, tangent = helix.start, helix.tangent
            end = tuple(a + b for a, b in zip(start, helix.end_offset))
            if getattr(point, 'far_end', False):
                # Round 11 field (W01a/c/d/e/g): the vertex picked by coordinates at the start was the END vertex of the curve.
                start = end
            elif math.dist(end, point.coordinates) <= 1e-5 and math.dist(start, point.coordinates) > 1e-5:
                start = end  # the end vertex, selected on purpose
            elif math.dist(start, point.coordinates) > 1e-5:
                if not self.app.helix_starts_at_6_oclock:
                    raise AssertionError('the selected point %r is not the helix start %r' % (point.coordinates, start))
                # Field (SolidWorks 2026, W01a-g): a point that is not on the curve. A spiral or a tapered helix gives no plane; a
                # constant helix gives a plane at the far end of the curve (the sketch origin was (0, 20, 10) for the climbing helix).
                if helix.off_curve_makes_no_plane:
                    return None
                start = tuple(a + b for a, b in zip(start, helix.end_offset if helix.end_offset[1] > 0 else (0.0, 0.0, 0.0)))
            feature.plane = ('matrix', self._plane_normal_to(start, tangent))
            self.app.currentdoc.latest = feature
            return types.SimpleNamespace()
        plane = self.app.currentdoc.SketchManager.ActiveSketch.plane
        if isinstance(plane, tuple):
            plane = plane[0]
        feature.plane = (plane, distance)
        self.app.currentdoc.latest = feature
        # InsertRefPlane returns IRefPlane, not IFeature.
        return types.SimpleNamespace()

    @staticmethod
    def _plane_normal_to(start, tangent):
        """model_to_sketch_values of the plane through start whose normal is the tangent (right-handed frame u, v, n)."""
        n = tangent
        u = (n[1], -n[0], 0.0)
        length = math.sqrt(sum(c*c for c in u))
        u = tuple(c/length for c in u)
        v = (n[1]*u[2]-n[2]*u[1], n[2]*u[0]-n[0]*u[2], n[0]*u[1]-n[1]*u[0])
        axes = (u, v, n)
        rotation = [axes[j][i] for i in range(3) for j in range(3)]
        translation = [-sum(o*a for o, a in zip(start, axis)) for axis in axes]
        return tuple(rotation + translation + [1.0, 0.0, 0.0, 0.0])

    def helix_feature(self, defined, height, pitch, revolution, reverse, clockwise, start_angle, taper_angle=0.0, tapered=False,
                      outward=False, radius=0.01, variable=None):
        feature = Feature(self.app, 'Helix')
        rise = (pitch if pitch else 0.0) / (2 * math.pi)
        if defined == 3:
            norm = math.hypot(rise, radius)
            feature.tangent = (rise / norm, 0.0, radius / norm)
        else:
            norm = math.hypot(rise, radius)
            feature.tangent = (0.0, (-1.0 if reverse else 1.0) * rise / norm, (1.0 if clockwise else -1.0) * radius / norm)
        feature.start = (radius * math.cos(start_angle), 0.0, -radius * math.sin(start_angle))
        if self.app.helix_starts_at_6_oclock:
            # Field (SolidWorks 2026, W01): the helix on the Top plane starts at (0, 0, r), not (r, 0, 0): 6 o'clock of the circle.
            if start_angle != 0:
                raise AssertionError('the mock knows the SolidWorks 2026 start only for start angle 0')
            feature.start = (0.0, 0.0, radius)
            sign = -1.0 if clockwise else 1.0
            if defined == 3:
                feature.tangent = (sign * radius / norm, 0.0, rise / norm)
            else:
                feature.tangent = (sign * radius / norm, (-1.0 if reverse else 1.0) * rise / norm, 0.0)
        feature.end_offset = (0.0, (-1.0 if reverse else 1.0) * height, 0.0)
        feature.off_curve_makes_no_plane = defined == 3 or tapered
        feature.definition = HelixFeatureData(
            self.app, DefinedBy=defined, Height=height, Pitch=pitch, Revolution=revolution, StartingAngle=start_angle,
            ReverseDirection=reverse, Clockwise=clockwise, Taper=tapered, TaperAngle=taper_angle, TaperOutward=outward,
            VariablePitch=variable is not None, PitchCount=len(variable) if variable else 0, regions=variable or [])
        self.app.currentdoc.latest = feature
        return feature

    def _helix_circle(self):
        sketches = [e for e, _ in getattr(self.app, 'selections', []) if e.kind == 'Sketch']
        if len(sketches) != 1 or not getattr(sketches[0], 'circles', None):
            raise AssertionError('a helix needs exactly one selected sketch holding the circle')
        return sketches[0].circles[0]

    def InsertVariablePitchHelix(self, reverse, clockwise, defined, start_angle):
        self.app.record('InsertVariablePitchHelix', reverse, clockwise, defined, start_angle)
        pending = getattr(self, 'pending_first', None)
        self.pending_first = None
        self.variable = dict(reverse=reverse, clockwise=clockwise, defined=defined, start=start_angle,
                             radius=self._helix_circle(), regions=[pending] if pending else [], first_before_insert=bool(pending),
                             first_call=bool(pending), rebuilt=False)
        self.app.variable_helix_rebuild_target = self.variable
        return not self.app.variable_helix_refused

    def AddVariablePitchHelixFirstPitchAndDiameter(self, pitch, diameter):
        self.app.record('AddVariablePitchHelixFirstPitchAndDiameter', pitch, diameter)
        if getattr(self, 'variable', None) is None or self.variable.get('done'):
            # Called before InsertVariablePitchHelix: remembered for it.
            self.pending_first = (0.0, diameter, pitch)
            return True
        self.variable['first_call'] = True
        self.variable['regions'].append((0.0, diameter, pitch))
        return True

    def AddVariablePitchHelixSegment(self, height, diameter, pitch):
        self.app.record('AddVariablePitchHelixSegment', height, diameter, pitch)
        self.variable['regions'].append((height, diameter, pitch))
        return True

    def EndVariablePitchHelix(self):
        self.app.record('EndVariablePitchHelix')
        v, regions = self.variable, self.variable['regions']
        v['done'] = True
        # Steady change of pitch between regions: height = sum of mean pitch x revolutions of each region.
        revolutions = regions[-1][0]
        height = sum((a[2] + b[2]) / 2 * (b[0] - a[0]) for a, b in zip(regions, regions[1:]))
        if v['defined'] in (1, 2):
            # HeightAndPitch / HeightAndRevolution: each region's first argument is its cumulative height, so the revolutions follow from the pitches.
            height, revolutions = regions[-1][0], sum((b[0] - a[0]) / ((a[2] + b[2]) / 2) for a, b in zip(regions, regions[1:]))
        required = self.app.variable_helix_needs_defined
        if required is not None and v['defined'] != required:
            # Field (SolidWorks 2026, W01h): the PitchAndRevolution sequence returned True everywhere and made no feature.
            return None
        sequence = self.app.variable_helix_needs_sequence
        actual = ('first-before-insert' if v['first_before_insert'] else 'segments-only' if not v['first_call']
                  else 'height-revolution-rebuild' if v['defined'] == 1 and v['rebuilt'] else 'classic')
        if sequence is not None and actual != sequence:
            return None
        return self.helix_feature(v['defined'], self.app.variable_height_shown if self.app.variable_height_shown is not None else height,
                                  regions[0][2], revolutions, v['reverse'], v['clockwise'], v['start'], radius=v['radius'],
                                  variable=[tuple(r) for r in regions])

    def FeatureExtrusion3(self, *args):
        feature = self.feature('FeatureExtrusion3', args, 23)
        doc, extent = self.app.currentdoc, getattr(self.app.currentdoc, 'sketch_extent', None)
        if extent is not None and getattr(doc, 'local_box', None) is None:
            depth = -args[5] if args[2] else args[5]       # Dir reversed: the body goes down -Z
            doc.local_box = (extent[0][0], extent[0][1], min(0.0, depth), extent[1][0], extent[1][1], max(0.0, depth))
        feature.first_dimension = DisplayDimension(self.app, 'D1@Boss-Extrude1')
        return feature

    def FeatureCut4(self, *args):
        return self.feature('FeatureCut4', args, 27)

    def FeatureRevolve2(self, SingleDir, IsSolid, IsThin, IsCut, ReverseDir,
                        BothDirectionUpToSameEntity, Dir1Type, Dir2Type, Dir1Angle,
                        Dir2Angle, OffsetReverse1, OffsetReverse2, OffsetDistance1,
                        OffsetDistance2, ThinType, ThinThickness1, ThinThickness2,
                        Merge, UseFeatScope, UseAutoSelect):
        args = (SingleDir, IsSolid, IsThin, IsCut, ReverseDir,
                BothDirectionUpToSameEntity, Dir1Type, Dir2Type, Dir1Angle,
                Dir2Angle, OffsetReverse1, OffsetReverse2, OffsetDistance1,
                OffsetDistance2, ThinType, ThinThickness1, ThinThickness2,
                Merge, UseFeatScope, UseAutoSelect)
        selected = getattr(self.app, 'selections', [])
        if not any(entity.kind == 'Sketch' and mark == 0 for entity, mark in selected):
            raise AssertionError('FeatureRevolve2 requires a profile sketch at mark 0')
        if not any((entity.kind == 'RefAxis' or
                    (entity.kind == 'CenterLine' and entity.ConstructionGeometry)) and mark in (4, 16)
                   for entity, mark in selected):
            raise AssertionError('FeatureRevolve2 requires a revolution axis at mark 4 or 16')
        return self.feature('FeatureRevolve2', args, 20)

    def FeatureFillet3(self, options, r1, r2, rho, typ, overflow, conic, radii, distances, rhos, setbacks, points, point_distances, point_rhos):
        values = (options, r1, r2, rho, typ, overflow, conic, radii, distances, rhos, setbacks, points, point_distances, point_rhos)
        feature = self.feature('FeatureFillet3', tuple(v.value if isinstance(v, Variant) else v for v in values), 14)
        if typ == 0:
            feature.fillet_radius = r1 * 1000
            feature.fillet_edges = len(self.app.selections)
            self.app.currentdoc.p04_fillet = feature
            self.app.currentdoc.latest = feature
        # Field defect double (round 3, P04d/e): a variable-radius call with Empty
        # unused arrays returned no feature.
        if getattr(self.app, 'variable_fillet_rejects_empty', False) and typ == 1 and distances is None:
            return None
        return self._variable_fillet_result(feature, options, typ, (distances, rhos, setbacks, points, point_distances, point_rhos))

    @staticmethod
    def _edge_of(entity):
        # The selection holds the IEntity view of an edge; the feature data holds the IEdge itself.
        if '_interface_override' not in entity.__dict__:
            return entity
        edge = object.__new__(type(entity))
        edge.__dict__.update({k: v for k, v in entity.__dict__.items() if k != '_interface_override'})
        return edge

    def FeatureFillet(self, options, r1, typ, overflow, radii, setbacks, points):
        # Round 11: the newer IFeatureManager.FeatureFillet(Options, R1, Ftyp, OverflowType, Radii, SetBackDistances, PointRadiusArray).
        feature = self.feature('FeatureFillet', (options, r1, typ, overflow, radii, setbacks, points), 7)
        unwrap = lambda v: v.value if isinstance(v, Variant) else v
        return self._variable_fillet_result(feature, options, typ, (None, None, unwrap(setbacks), unwrap(points), None, None), legacy=True)

    def variable_fillet_wanted(self, options, arrays, legacy=False):
        """Round 15 failure injection (app.variable_fillet_wants): the one call shape this kernel accepts for a variable radius.
        'help-arrays': FeatureFillet3 with the edge alone at mark 1, VarRadiusType bit 4, and real two-element Dist2/Rho/SetBack arrays;
        'control-point': FeatureFillet3 with the edge at mark 1 and ONE control point at mark 256 with a one-element PointRadiusArray;
        'legacy-control-point': the older FeatureFillet with that selection; 'varfillet-data': no fillet call works (only CreateFeature of
        CreateDefinition(swFmVarFillet) data with the two end vertex radii set)."""
        wants = getattr(self.app, 'variable_fillet_wants', None)
        if wants is None:
            return True
        selected = getattr(self.app, 'selections', [])
        edges = [(e, m) for e, m in selected if e.kind == 'Edge']
        controls = [(e, m) for e, m in selected if e.kind == 'ControlPoint']
        if len(edges) != 1 or edges[0][1] != 1 or len(edges) + len(controls) != len(selected) or not options & 4 or options & 2:
            return False
        sized = lambda a, n: a is not None and len(a) == n
        if wants == 'help-arrays':
            return not legacy and not controls and all(sized(arrays[i], 2) for i in range(3))
        if wants in ('control-point', 'legacy-control-point'):
            return (legacy == (wants == 'legacy-control-point') and len(controls) == 1 and controls[0][1] == 256
                    and sized(arrays[3], 1))
        return False

    def variable_fillet_gate(self, typ):
        """Round 13 failure injection (app.variable_fillet_needs_vertices): a variable-radius fillet is made only when the selection holds ONE edge
        and exactly its two end vertices, each at a mark in app.variable_fillet_vertex_marks (default {1}); the edge alone made no feature in the field."""
        if typ != 1 or not getattr(self.app, 'variable_fillet_needs_vertices', False):
            return True
        selected = getattr(self.app, 'selections', [])
        edges = [e for e, _ in selected if e.kind == 'Edge']
        marks = getattr(self.app, 'variable_fillet_vertex_marks', {1})
        if len(edges) != 1 or any(m != 1 for e, m in selected if e.kind == 'Edge'):
            return False
        wanted = {tuple(v.point) for v in edges[0].vertices}
        return wanted == {tuple(e.point) for e, m in selected if e.kind == 'Vertex' and m in marks} and len(selected) == 3

    def _variable_fillet_result(self, feature, options, typ, arrays=(), legacy=False):
        # Round 11 field defect (34.4.0 / SolidWorks 2026, P04d/e): every variable-radius call returned no feature; with
        # app.variable_fillet_call_needs_no_uniform only the ones without the UniformRadius flag (2) do; with
        # app.variable_fillet_calls_return_nothing none does.
        if typ == 1:
            if not self.variable_fillet_gate(typ):
                return None
            if getattr(self.app, 'variable_fillet_calls_return_nothing', False):
                return None
            if getattr(self.app, 'variable_fillet_call_needs_no_uniform', False) and options & 2:
                return None
            if arrays and not self.variable_fillet_wanted(options, tuple(a.value if isinstance(a, Variant) else a for a in arrays), legacy):
                return None
        elif typ == 0 and options & 2:
            # A constant fillet keeps the edges it was made from in its feature data (IFeature.GetDefinition).
            data = SimpleFilletFeatureData2(self.app)
            data.fillet_type = 0
            data.settings['Edges'] = tuple(self._edge_of(e) for e, mark in getattr(self.app, 'selections', []) if getattr(e, 'kind', '') == 'Edge')
            feature.definition = data
        return feature

    def HoleWizard5(self, *args):
        return self.feature('HoleWizard5', args, 27)

    def FeatureLinearPattern3(self, *args):
        feature = self.feature('FeatureLinearPattern3', args, 10)
        if self.app.selected_component is None:
            return feature              # a pattern of part features
        if self.app.pattern_returns_nothing:
            return None
        count1, spacing1, count2, spacing2 = args[0], args[1], args[2], args[3]
        axes = {m: e for e, m in getattr(self.app, 'selections', []) if e.kind == 'RefAxis'}
        steps = [(i, j) for j in range(count2) for i in range(count1) if (i, j) != (0, 0)]
        directions = [getattr(axes.get(2), 'direction', (1.0, 0.0, 0.0)), getattr(axes.get(4), 'direction', (0.0, 1.0, 0.0))]
        # Round 19c: the flip arguments (Dir1 / Dir2 reverse); app.pattern_reversed makes SolidWorks' own direction the other one.
        for index, flip in enumerate(args[4:6]):
            if bool(flip) != bool(self.app.pattern_reversed):
                directions[index] = tuple(-v for v in directions[index])
        self._pattern_instances([tuple(directions[0][k] * i * spacing1 + directions[1][k] * j * spacing2 for k in range(3)) for i, j in steps], None)
        return feature

    def _pattern_instances(self, shifts, turn):
        """Round 19b: the instances of a component pattern (the seed is the selected component): moved by each shift (metres) or, for a circular
        pattern, turned about the world axis (axis, angles)."""
        doc, seed = self.app.currentdoc, self.app.selected_component
        made = []
        for number, shift in enumerate(shifts):
            values = list(seed.transform.ArrayData)
            if turn is not None:
                axis, angles = turn
                moved = rotate_about(tuple(values), axis, angles[number])
                values = list(moved[:9]) + list(rotate_vector(tuple(values[9:12]), axis, angles[number])) + list(values[12:])
            else:
                for k in range(3):
                    values[9 + k] += shift[k]
            made.append(doc.copy_component(seed, tuple(values)))
        doc.mirror_undo.append(made)    # EditUndo2 takes the pattern's instances away again

    def FeatureCircularPattern4(self, *args):
        return self.feature('FeatureCircularPattern4', args, 7)

    def FeatureCircularPattern5(self, *args):
        feature = self.feature('FeatureCircularPattern5', args, 14)
        seed = self.app.selected_component
        if seed is None or self.app.pattern_returns_nothing:
            return None
        axes = [(e, m) for e, m in getattr(self.app, 'selections', []) if e.kind == 'RefAxis']
        marks = (self.app.selected_component_mark, axes[0][1] if axes else None)
        if marks != ((4, 1) if self.app.pattern_wants_swapped_marks else (1, 2)):
            return None
        count, total = args[0], args[1]
        step = total / count if args[5] else total
        if bool(args[2]) != bool(self.app.pattern_reversed):
            step = -step
        axis = getattr(axes[0][0], 'direction', (0.0, 0.0, 1.0))
        self._pattern_instances([None] * (count - 1), (axis, [step * k for k in range(1, count)]))
        return feature

    def InsertMirrorFeature(self, body, geometry, merge, knit):
        return self.feature('InsertMirrorFeature', (body, geometry, merge, knit), 4)

    def InsertFeatureChamfer(self, options, typ, distance, angle, distance2, vertex1, vertex2, vertex3):
        # Distance runs along the first face unless the Flip bit is set (the default
        # orientation can be inverted with app.chamfer_flip_inverted).
        flipped = bool(options & 1) != bool(getattr(self.app, 'chamfer_flip_inverted', False))
        selected = getattr(self.app, 'selections', [])
        edges = [e for e, _ in selected if e.kind == 'Edge']
        vertices = [e for e, _ in selected if e.kind == 'Vertex']
        if typ == 3 and (len(vertices) != 1 or len(selected) != 1 or not (vertex1 and vertex2 and vertex3)):
            raise AssertionError('a vertex chamfer needs the one vertex selected alone and its three distances')
        if typ != 3 and vertices:
            raise AssertionError('an edge chamfer cannot have a vertex selected')
        self.app.chamfer_model = (distance, angle, flipped, tuple(edges[0].point)) if typ == 1 and edges else None
        return self.feature('InsertFeatureChamfer', (options, typ, distance, angle, distance2, vertex1, vertex2, vertex3), 8)

    def InsertWrapFeature2(self, wrap_type, thickness, reverse, method, extra):
        """W04: the face to wrap onto at mark 1 and the sketch at mark 4 (the marks of a call verified live on SolidWorks 2025)."""
        selected = getattr(self.app, 'selections', [])
        faces = [(e, m) for e, m in selected if e.kind == 'Face']
        sketches = [(e, m) for e, m in selected if e.kind == 'Sketch']
        if len(faces) != 1 or faces[0][1] != 1 or len(sketches) != 1 or sketches[0][1] != 4 or len(selected) != 2:
            raise AssertionError('InsertWrapFeature2 needs one face at mark 1 and one sketch at mark 4')
        if thickness <= 0:
            raise AssertionError('InsertWrapFeature2 needs a positive thickness')
        return self.feature('InsertWrapFeature2', (wrap_type, thickness, reverse, method, extra), 5)

    def InsertProtrusionBlend2(self, *args):
        return self.feature('InsertProtrusionBlend2', args, 18)

    def InsertProtrusionSwept3(self, *args):
        return self._sweep('InsertProtrusionSwept3', args, 17)

    def InsertProtrusionSwept4(self, *args):
        # Round 13: the 20-argument form with CircularProfile (arg 18), CircularProfileDiameter (19) and Direction (20); the path alone is selected.
        if len(args) == 20 and args[17]:
            if not args[18] > 0 or any(entity.kind == 'Sketch' for entity, _mark in getattr(self.app, 'selections', [])):
                raise AssertionError('InsertProtrusionSwept4 with a circular profile needs a diameter and no profile sketch selected')
            if self.app.sweep_circular_nothing:
                self.app.record('InsertProtrusionSwept4', *args)
                return None
        return self._sweep('InsertProtrusionSwept4', args, 20)

    def _sweep(self, name, args, count):
        feature = self.feature(name, args, count)
        self._sweep_end_caps()
        return feature

    def _sweep_end_caps(self):
        """The two planar end faces of a tube swept along the selected helix (or its edge): at the helix start and end (metres)."""
        selected = getattr(self.app, 'selections', [])
        helix = next((e for e, m in selected if e.kind == 'Helix'), None)
        if helix is not None:
            ends = [helix.start, tuple(a + b for a, b in zip(helix.start, helix.end_offset))]
        else:
            edge = next((e for e, m in selected if e.kind == 'Edge'), None)
            ends = [v.point for v in edge.vertices] if edge is not None and hasattr(edge, 'vertices') else []
        self.app.currentdoc.sweep_faces = [Face(self.app, tuple(point)) for point in ends]

    def CreateCustomBendAllowance(self):
        self.app.record('CreateCustomBendAllowance')
        return CustomBendAllowance(self.app)

    def _build_base_flange(self, thickness, radius, allowance, thicken_dir, record, data=None):
        if not any(entity.kind == 'Sketch' and mark == 0 for entity, mark in getattr(self.app, 'selections', [])):
            raise AssertionError('the base flange requires the profile sketch at mark 0')
        feature = Feature(self.app, 'SMBaseFlange')
        doc = self.app.currentdoc
        sheet = Feature(self.app, 'SheetMetal')
        sheet.definition = SheetMetalFeatureData(self.app, thickness, radius, allowance)
        if kfactor_route(self.app) is not None:
            # Round 21: IFeature.GetDefinition of the base flange feature answers its feature data; on route 'baseflange_modify' that definition is
            # where the allowance can be put (ModifyDefinition).
            # Round 23: on route 'baseflange_members_modify' IFeature.GetDefinition answers a fresh definition (the members put on the data before
            # CreateFeature are not in it).
            fresh = data is None or kfactor_route(self.app) == 'baseflange_members_modify'
            feature.definition = BaseFlangeFeatureData(self.app) if fresh else data
            feature.sheet_feature = sheet
        flat = Feature(self.app, 'FlatPattern')
        flat.suppressed = True
        doc.command = [sheet, feature, flat]
        doc.tree.extend(doc.command)
        # Thickness side double: the first ThickenDir value builds on the wrong side.
        doc.shift = {2: -thickness} if getattr(self.app, 'thicken_wrong_first', False) and thicken_dir is False else {}
        mode = getattr(self.app, 'featuredata_side', None)
        if data is not None and mode:
            # Round 7 field defect (revision 34.4.0): the reverse flag set before CreateFeature has no effect.
            # ignore: no flag works; direction: only ReverseDirection; modify_thickness / modify_direction: only a
            # ModifyDefinition toggle of that member after the feature is built.
            feature.created = dict(data.settings)
            feature.definition = copy.copy(data)
            feature.definition.settings = dict(data.settings)
            feature.side_mode = mode
            feature.thickness = thickness
            base_flange_side(self.app, feature)
        return feature

    def InsertSheetMetalBaseFlange2(self, *args):
        allowance = args[9]
        shown = ('KFactor', allowance.Type, allowance.KFactor) if allowance is not None else None
        self.feature('InsertSheetMetalBaseFlange2', args[:9] + (shown,) + args[10:], 19)
        # Round 4 field defect (revision 34.4.0): the call returned Nothing every time.
        calls = getattr(self.app, 'baseflange_calls', 0)
        self.app.baseflange_calls = calls + 1
        if calls < getattr(self.app, 'baseflange_nothing_calls', 0):
            return None
        # SolidWorks 2021 (revision 29, field 2026.11.24.3): a profile selected with IFeature.Select2 gives no base flange;
        # the same sketch selected with SelectByID2 does.
        if getattr(self.app, 'sw2021_sheet_metal', False):
            if getattr(self.app, 'sw2021_insert_raises', None) in ('verified', 'both') and args[8] == 1 and args[10] is False and args[16] is False:
                # Round 23: the verified form raises (a COM error) instead of answering Nothing.
                raise AttributeError("Object doesn't support this property or method: InsertSheetMetalBaseFlange2")
            if getattr(self.app, 'sw2021_insert_form', None) == 'verified':
                # Round 23: only the form of the Help example and of the calls verified in the wild builds: DirToUse 1 (one direction), the default
                # relief off with explicit relief values, Merge off, and UseFeatScope / UseAutoSelect on.
                if args[8] != 1 or args[10] is not False or args[16] is not False or args[17] is not True or args[18] is not True:
                    return None
            elif getattr(self.app, 'sketch_select_route', 'Select2') != 'SelectByID2':
                return None
        return self._build_base_flange(args[0], args[2], allowance, args[1], True)

    def InsertSheetMetalBaseFlange(self, *args):
        """Round 23: the older method, the first sixteen arguments of InsertSheetMetalBaseFlange2 (no Merge, UseFeatScope, UseAutoSelect). Under
        sw2021_sheet_metal it builds only with app.sw2021_insert_form = 'v1', for DirToUse 1 and the default relief off."""
        allowance = args[9]
        shown = ('KFactor', allowance.Type, allowance.KFactor) if allowance is not None else None
        self.feature('InsertSheetMetalBaseFlange', args[:9] + (shown,) + args[10:], 16)
        if getattr(self.app, 'sw2021_insert_raises', None) in ('v1', 'both'):
            raise TypeError('Type mismatch')  # round 23: the 16-argument method has never run on real SolidWorks
        if getattr(self.app, 'sw2021_sheet_metal', False) and (getattr(self.app, 'sw2021_insert_form', None) != 'v1' or args[8] != 1 or args[10] is not False):
            return None
        return self._build_base_flange(args[0], args[2], allowance, args[1], True)

    def CreateDefinition(self, kind):
        self.app.record('CreateDefinition', kind)
        return {37: EdgeFlangeFeatureData, 34: BaseFlangeFeatureData, 1: SimpleFilletFeatureData2, 23: VariableFilletFeatureData2,
                120: CornerReliefFeatureData, 17: SweepFeatureData, 108: LocalLinearPatternFeatureData}.get(kind, lambda app: None)(self.app)

    def CreateFeature(self, data):
        self.app.record('CreateFeature', type(data).__name__, tuple(sorted(getattr(data, 'settings', {}).items(), key=lambda kv: kv[0])))
        if isinstance(data, LocalLinearPatternFeatureData):
            seeds = tuple(getattr(data.SeedComponentArray, 'value', None) or ())
            if self.app.pattern_data_nothing or not seeds or getattr(data.D1Axis, 'kind', '') != 'RefAxis':
                return None
            self.app.selected_component = seeds[0]
            direction = getattr(data.D1Axis, 'direction', (1.0, 0.0, 0.0))
            if self.app.pattern_reversed:
                direction = tuple(-v for v in direction)
            self._pattern_instances([tuple(direction[k] * i * data.D1Spacing for k in range(3)) for i in range(1, data.D1TotalInstances)], None)
            return Feature(self.app, 'LocalLPattern')
        if isinstance(data, SweepFeatureData):
            # Round 13: the feature-data sweep takes the selected profile (mark 1) and path (mark 4).
            marks = sorted(m for _e, m in getattr(self.app, 'selections', []))
            if self.app.sweep_featuredata_nothing or marks != [1, 4]:
                return None
            feature = Feature(self.app, 'Sweep')
            self._sweep_end_caps()
            self.app.currentdoc.latest = feature
            return feature
        if isinstance(data, BaseFlangeFeatureData):
            if getattr(self.app, 'basefeature_nothing', False) or 'Thickness' not in data.settings:
                return None
            # Round 21: on route 'baseflange_modify' an allowance put on the data before CreateFeature is not taken.
            allowance = None if kfactor_route(self.app) == 'baseflange_modify' else data.allowance
            if kfactor_route(self.app) == 'baseflange_members' and data.k_members['OverrideKFactor']:
                allowance = CustomBendAllowance(self.app)
                allowance.Type, allowance.KFactor = 2, data.k_members['KFactor']
            return self._build_base_flange(data.settings['Thickness'], data.settings.get('BendRadius'), allowance,
                                           data.settings.get('ReverseThickness'), False, data)
        if isinstance(data, VariableFilletFeatureData2):
            # Round 15: the edge is the selection (mark 1); the two end vertices carry the radii.
            wants = getattr(self.app, 'variable_fillet_wants', None)
            edges = [e for e, m in getattr(self.app, 'selections', []) if e.kind == 'Edge' and m == 1]
            if getattr(self.app, 'fillet_featuredata_nothing', False) or (wants is not None and wants != 'varfillet-data'):
                return None
            if len(edges) != 1 or sorted(i.kind for i in data.radii_items) != ['Vertex', 'Vertex']:
                return None
            feature = Feature(self.app, 'VarFillet')
            self.app.currentdoc.latest = feature
            return feature
        if isinstance(data, SimpleFilletFeatureData2):
            if getattr(self.app, 'fillet_featuredata_nothing', False) or data.fillet_type != 1:
                return None
            if getattr(self.app, 'variable_fillet_wants', None) is not None:
                return None
            feature = Feature(self.app, 'VarFillet')
            self.app.currentdoc.latest = feature
            return feature
        if isinstance(data, CornerReliefFeatureData):
            if getattr(self.app, 'corner_relief_nothing', False) or not data.corners:
                return None
            feature = Feature(self.app, 'CornerRelief')
            self.app.currentdoc.latest = feature
            return feature
        if isinstance(data, EdgeFlangeFeatureData) and getattr(self.app, 'sw2021_sheet_metal', False):
            # Round 21 (field 2026.11.24.4, SolidWorks 2021): CreateFeature answered Nothing for every edge flange built from the feature data.
            # app.edgeflange_data_nothing is how many such calls answer Nothing (all of them by default).
            calls = getattr(self.app, 'edgeflange_data_calls', 0)
            self.app.edgeflange_data_calls = calls + 1
            if calls < getattr(self.app, 'edgeflange_data_nothing', 10 ** 6):
                return None
        return self._build_edge_flange(data)

    def _build_edge_flange(self, data):
        if not data.edges:
            return None
        feature = Feature(self.app, 'EdgeFlange')
        feature.definition = data  # IFeature.GetDefinition: the flange's bend radius and allowance read back from it
        self.app.flange_corner_count = max(0, len(data.edges) - 1)
        # Round 10 (field, 34.4.0, S03a-f/S05a): a flange on several edges reaches OffsetDistance + one sheet thickness (22 mm for 20),
        # whatever the profile sketch height is; a single edge reaches OffsetDistance. app.multi_edge_flange_exact = True removes it.
        sheet = next((f for f in self.app.currentdoc.tree if f.kind == 'SheetMetal'), None)
        if len(data.edges) > 1 and sheet is not None and not getattr(self.app, 'multi_edge_flange_exact', False):
            reach = data.settings.get('OffsetDistance', 0.0)*1000 + sheet.definition.Thickness*1000
            top = (self.app.geometry() if getattr(self.app, 'geometry', None) else None) or DEFAULT_GEOMETRY
            self.app.currentdoc.grow[2] = self.app.currentdoc.grow.get(2, 0) + reach - top['bbox'][1][2]
        self.app.currentdoc.latest = feature
        return feature

    def InsertSheetMetalEdgeFlange2(self, *args):
        """Round 21: the older IFeatureManager.InsertSheetMetalEdgeFlange2(FlangeEdges, SketchFeats, BooleanOptions, FlangeAngle, FlangeRadius,
        BendPosition, FlangeOffsetDist, ReliefType, FlangeReliefRatio, FlangeReliefWidth, FlangeReliefDepth, FlangeSharpType, CustomBendAllowance)
        (SolidWorks API Help). BooleanOptions is the swInsertEdgeFlangeOptions_e bitmask: UseDefaultRadius 0x1, UseReliefRatio 0x40, UseDefaultRelief 0x80.
        app.edgeflange_legacy_nothing makes it answer Nothing."""
        if len(args) != 13:
            raise AssertionError('InsertSheetMetalEdgeFlange2 requires 13 arguments, got %d' % len(args))
        edges, sketches, options, angle, radius, position, offset, relief_type, ratio, width, depth, sharp, allowance = args
        for array in (edges, sketches):
            if getattr(array, 'kind', None) != 8201:
                raise TypeError('InsertSheetMetalEdgeFlange2 requires dispatch arrays')
        self.app.record('InsertSheetMetalEdgeFlange2', len(edges.value), len(sketches.value), options, angle, radius, position, offset, relief_type,
                        ratio, width, depth, sharp, None if allowance is None else ('KFactor', allowance.Type, allowance.KFactor))
        if getattr(self.app, 'edgeflange_legacy_nothing', False) or len(edges.value) != len(sketches.value) or not edges.value:
            return None
        data = EdgeFlangeFeatureData(self.app)
        data.edges, data.sketches = edges.value, sketches.value
        data.BendAngle, data.OffsetDistance, data.OffsetDimType, data.PositionType = angle, offset, sharp, position
        data.UseDefaultBendRadius, data.BendRadius = bool(options & 0x1), radius
        data.UseDefaultBendAllowance = allowance is None
        data.allowance = allowance
        data.UseDefaultBendRelief, data.UseReliefRatio = bool(options & 0x80), bool(options & 0x40)
        data.AutoReliefType, data.ReliefRatio, data.ReliefWidth, data.ReliefDepth = relief_type, ratio, width, depth
        return self._build_edge_flange(data)

    def InsertSheetMetalHem2(self, *args):
        if not any(entity.kind == 'Edge' for entity, _ in getattr(self.app, 'selections', [])):
            raise AssertionError('InsertSheetMetalHem2 requires a selected edge')
        feature = self.feature('InsertSheetMetalHem2', args, 16)
        feature.kind = 'Hem'
        doc = self.app.currentdoc
        # Hem side model (Round 10, from the field numbers): the hem sits on the +Y or -Y face of the flange. Reverse=False on the edge at
        # the flange's outer face folds toward +Y (field: the +Y extreme rose by thickness + gap for the first candidate of S04a and S04f
        # alike, the recipe direction having no say); Reverse=True, or the edge at the other face, folds toward -Y; both flip it back.
        # The return leg is added material of HEM_ADDED_MM3 centred thickness + gap beyond the flange mid-plane on that side. The whole
        # body's centre of mass moves toward +Y for either side (the hem is far beyond the body's centre), which is the trap a check on
        # the body's own centre falls into. hem_grows_both_ways keeps the +Y extreme rising whichever side the hem took.
        outer = self.app.currentdoc.hem_flange_outer()
        selected = next(entity for entity, _ in reversed(self.app.selections) if entity.kind == 'Edge')
        on_outer = abs(selected.point[1] * 1000 - outer) < 0.01
        side = (1 if on_outer else -1) * (-1 if args[2] else 1)
        if self.app.hem_side_flipped:
            side = -side
        doc.hem = dict(side=side, outer=outer, gap=args[4] * 1000)
        if side > 0 or self.app.hem_grows_both_ways:
            doc.grow = {1: args[4]*1000 + 4}
        # Round 8 field defect (34.4.0): a hem with Position Outside (1), which is what 1 means in swHemPositionTypes_e, grew
        # +Y with both Reverse values (S04a/b/g) and carried 500 mm3 more material (S04f).
        if self.app.hem_outside_defect and args[1] != 0:
            doc.grow = {1: args[4]*1000 + 4}
            doc.volume_extra = getattr(doc, 'volume_extra', 0.0) + 500.0
        doc.latest = feature
        return feature


def step_file_bytes(app, path):
    """A STEP file as SolidWorks writes it: FILE_NAME is the bare file name with empty author and organisation (app.step_header = 'neutral', the
    real 2021/2023/2026 files). 'personal' models a header that carries a path and names (what the guard must rewrite); 'missing' has no
    FILE_NAME in its first 4 KB."""
    name = pathlib.Path(path).name
    mode = getattr(app, 'step_header', 'neutral')
    if mode == 'personal':
        file_name = "FILE_NAME('C:\\Users\\jdoe\\Documents\\%s','2026-11-25T10:00:00',('jdoe'),('Acme Tooling'),'SwSTEP 2.0','SolidWorks 2023','');" % name
    elif mode == 'missing':
        return b'ISO-10303-21;\nHEADER;\n' + b'/* pad */\n' * 600 + b'FILE_NAME(\'%s\',\'t\',(\'\'),(\'\'),\'\',\'\',\'\');\nENDSEC;\n' % name.encode()
    else:
        file_name = "FILE_NAME('%s','2026-11-25T10:00:00',(''),(''),'SwSTEP 2.0','SolidWorks 2023','');" % name
    return ('ISO-10303-21;\nHEADER;\nFILE_DESCRIPTION((\'SwSTEP 2.0\'),\'2;1\');\n' + file_name + '\nFILE_SCHEMA((\'AUTOMOTIVE_DESIGN\'));\nENDSEC;\nDATA;\nENDSEC;\nEND-ISO-10303-21;\n').encode('latin-1')


class Summary(InterfaceDispatch):
    """The summary fields of a document. SolidWorks stamps the saving Windows user into saved-by (5) at every SaveAs, whatever a macro
    wrote there (app.restamp_saved_by, on by default; app.windows_user_name is the name it stamps), and refuses a write to it when
    app.saved_by_read_only is set."""
    SAVED_BY = 5

    def __init__(self, app, owner):
        self.app, self.owner = app, owner
        self.values = {}

    def __setitem__(self, key, value):
        validate_call('IModelDoc2', 'SummaryInfo', (key, value), 'put')
        self.app.dispatch_calls.append(('IModelDoc2', 'SummaryInfo', (key, value), 'put'))
        self.app.record('SummaryInfo', key, value)
        if key == self.SAVED_BY and getattr(self.app, 'saved_by_read_only', False):
            raise RuntimeError('SummaryInfo(swSumInfoSavedBy) is read-only')
        self.values[key] = value

    def __getitem__(self, key):
        return self.values.get(key, '')

    def restamp(self):
        if getattr(self.app, 'restamp_saved_by', True):
            self.values[self.SAVED_BY] = getattr(self.app, 'windows_user_name', 'mock-windows-user')

    def GetIDsOfNames(self, name):
        if name != 'SummaryInfo':
            raise AssertionError(name)
        return 42

    def Invoke(self, dispatch, lcid, flags, result, field, *value):
        if dispatch != 42 or lcid != 0:
            raise AssertionError('unexpected SummaryInfo dispatch')
        if (flags, result) == (4, 0):
            self[field] = value[0]
            return None
        if flags == 2:
            return self[field]
        raise AssertionError('expected indexed DISPATCH_PROPERTYPUT or PROPERTYGET')


class Properties:
    def __init__(self, app, config):
        self.app, self.config = app, config
        # The custom properties of the document that is current (per configuration name), so a value that was set can be read back.
        document = app.currentdoc
        if not hasattr(document, 'custom_properties'):
            document.custom_properties = {}
        self.store = document.custom_properties.setdefault(config, {})

    def Delete2(self, name):
        self.app.record('Delete2', self.config, name)
        self.store.pop(name, None)
        return 0

    def Add3(self, name, typ, value, options):
        self.app.record('Add3', self.config, name, typ, value, options)
        if not self.app.property_error:
            self.store[name] = value
        return self.app.property_error

    def Get5(self, name, use_cached, value, resolved, was_resolved):
        # ICustomPropertyManager.Get5(FieldName, UseCached, ByRef ValOut, ByRef ResolvedValOut, ByRef WasResolved) -> swCustomInfoGetResult_e
        # (cached 0, not present 1, resolved 2). The by-reference arguments are VARIANTs with a .value.
        self.app.record('Get5', self.config, name, use_cached)
        if name not in self.store or self.app.title_property_unreadable:
            value.value = resolved.value = ''
            return 1
        value.value = resolved.value = self.store[name]
        was_resolved.value = False
        return 0


ACCURATE_VOLUME_DELTA_MM3 = 0.00004  # the accurate route reads a hair more than the faceted body sum: visible in the 6-decimal log line, invisible at the 4 decimals of an expect report


class MassProperty2:
    def __init__(self, app):
        self.app = app
        self.AccuracyLevel = 1  # the document default is not the maximum
        self.UseSystemUnits = False
        self.IncludeHiddenBodiesOrComponents = False

    def Recalculate(self):
        self.app.record('MassProperty2.Recalculate', self.AccuracyLevel)
        if getattr(self.app, 'mass_property2', None) == 'recalculate-error':
            raise RuntimeError('Recalculate failed')
        return True

    @property
    def Volume(self):
        self.app.record('MassProperty2.Volume', self.AccuracyLevel, self.UseSystemUnits)
        if getattr(self.app, 'mass_property2', None) == 'zero':
            return 0.0
        volume = sum(body.volume_m3() for body in self.app.bodies) * 1e9
        extra = ACCURATE_VOLUME_DELTA_MM3 if self.AccuracyLevel == 2 else 0.0
        return (volume + extra) * (1e-9 if self.UseSystemUnits else 1.0)


class Extension:
    def __init__(self, app, owner=None):
        self.app = app
        self.owner = owner
        self._oleobj_ = self

    def GetIDsOfNames(self, name):
        if name != 'CustomPropertyManager': raise AssertionError(name)
        return 43

    def Invoke(self, dispatch, lcid, flags, result, config):
        if (dispatch, lcid, flags, result) != (43, 0, 2, True):
            raise AssertionError('expected indexed DISPATCH_PROPERTYGET')
        validate_call('IModelDocExtension', 'CustomPropertyManager', (config,), 'get')
        self.app.dispatch_calls.append(('IModelDocExtension', 'CustomPropertyManager', (config,), 'get'))
        return Properties(self.app, config)

    def GetUserPreferenceInteger(self, preference, option):
        self.app.record('GetUserPreferenceInteger', preference, option)
        return self.app.currentdoc.doc_prefs[preference]

    def SetUserPreferenceInteger(self, preference, option, value):
        self.app.record('SetUserPreferenceInteger', preference, option, value)
        if not self.app.preference_set_ignored:
            self.app.currentdoc.doc_prefs[preference] = value
        return True

    def CreateMassProperty2(self):
        # Round 15: IMassProperty2 for the part. app.mass_property2 = 'error' raises, 'none' returns Nothing, 'zero' reads a zero volume.
        self.app.record('CreateMassProperty2')
        mode = getattr(self.app, 'mass_property2', None)
        if mode == 'error':
            raise RuntimeError('CreateMassProperty2 is not available')
        return None if mode == 'none' else MassProperty2(self.app)

    def SelectByRay(self, x, y, z, dx, dy, dz, radius, typ, append, mark, options):
        self.app.record('SelectByRay', x, y, z, dx, dy, dz, radius, typ, append, mark, options)
        return True

    def MultiSelect2(self, objects, append, data):
        if objects.kind != 8201:
            raise TypeError('MultiSelect2 requires a dispatch array')
        entities = objects.value
        if getattr(self.app, 'select4_fails_for_views', False) and getattr(data, 'View', None) is not None:
            # A drawing-view edge that Select4 cannot pick is not picked by MultiSelect2
            # either: only IView.SelectEntity selects it in that view.
            self.app.record('MultiSelect2', len(entities), append, data.Mark)
            return 0
        if not append:
            self.app.selections = []
        current = getattr(self.app, 'selections', [])
        # SolidWorks never selects an already selected entity twice.
        added = [e for e in entities if not any(_same_entity(e, s) for s, _ in current)]
        self.app.selections = current + [(e, data.Mark) for e in added]
        self.app.record('MultiSelect2', len(entities), append, data.Mark)
        return len(added)

    REFERENCE_PLANES = {'Front Plane': ((0.0, 0.0, 1.0)), 'Top Plane': ((0.0, 1.0, 0.0)), 'Right Plane': ((1.0, 0.0, 0.0))}

    def select_reference(self, name, typ, append, mark):
        """Round 19: Name@Instance@Assembly selects a component's default plane or origin point in the assembly's context."""
        parts = name.split('@')
        if typ == 'PLANE' and parts[0] in self.REFERENCE_PLANES:
            geometry, rest = ('plane', (0.0, 0.0, 0.0), self.REFERENCE_PLANES[parts[0]]), parts[1:]
        elif typ == 'EXTSKETCHPOINT' and parts[0] == 'Point1' and len(parts) > 1 and parts[1] == 'Origin':
            geometry, rest = ('point', (0.0, 0.0, 0.0), None), parts[2:]
        else:
            return None
        owner = None
        if rest:
            doc = self.app.currentdoc
            owner = next((c for c in doc.state.components if c.Name2 == rest[0]), None)
            title = doc.GetTitle().lower()
            if owner is None or (len(rest) > 1 and rest[1].lower() != (title[:-7] if title.endswith('.sldasm') else title)) \
                    or (len(rest) > 1 and self.app.reference_select_rejects_assembly_name):
                return False
        entity = MateRef(self.app, owner, *geometry)
        self.app.selections = (getattr(self.app, 'selections', []) if append else []) + [(entity, mark)]
        return True

    def select_component(self, name, append, mark):
        """Round 23: a component of the assembly (a part inside a subassembly instance too) selected by its path: Name2@Title (Name2 is
        "pair2-1/pin-1"), the @ chain "pin-1@pair2-1@Title" or "pin-1@Title/pair2-1". The Title is the assembly's."""
        doc = self.app.currentdoc
        title = doc.GetTitle().lower()
        title = title[:-7] if title.endswith('.sldasm') else title
        parts = name.split('@')
        if len(parts) == 2 and '/' in parts[1]:
            head, *ancestors = parts[1].split('/')
            path, owner = '/'.join(ancestors + [parts[0]]), head
        elif len(parts) == 2:
            path, owner = parts[0], parts[1]
        elif len(parts) > 2:
            path, owner = '/'.join(reversed(parts[:-1])), parts[-1]
        else:
            return False
        if owner.lower() != title:
            return False
        def walk(component):
            yield component
            for child in component.children:
                yield from walk(child)
        found = next((c for top in doc.state.components for c in walk(top) if c.Name2 == path), None)
        if found is None:
            return False
        self.app.selections = (getattr(self.app, 'selections', []) if append else []) + [(found, mark)]
        return True

    def SelectByID2(self, name, typ, x, y, z, append, mark, callout, option):
        self.app.record('SelectByID2', name, typ, x, y, z, append, mark, option)
        if typ == 'COMPONENT':
            if self.app.component_select_by_path_fails:
                return False        # no component of that path is selected (the selection manager is left empty)
            return self.select_component(name, append, mark) and not self.app.select_by_id2_returns_false
        reference = self.select_reference(name, typ, append, mark)
        if reference is not None:
            return reference and not self.app.select_by_id2_returns_false
        if typ in ('VERTEX', 'POINT', 'EXTSKETCHPOINT', 'DATUMPOINT'):
            # Round 9: a point by its coordinates (the start of a helix). Which types SolidWorks accepts is unknown.
            if typ not in self.app.point_select_types:
                return False
            point = Feature(self.app, 'Point')
            point.coordinates = (x, y, z)
            # Round 11 field defect: a VERTEX picked by coordinates where two vertices stand over each other gives the far one.
            point.far_end = typ == 'VERTEX' and self.app.vertex_by_coordinates_picks_far_end
            self.app.selections = (getattr(self.app, 'selections', []) if append else []) + [(point, mark)]
            return not self.app.select_by_id2_returns_false
        if typ == 'EDGE' and mark == 256:
            # Round 15: a control point reference picked on the selected edge.
            point = Feature(self.app, 'ControlPoint')
            point.coordinates = (x, y, z)
            self.app.selections = (getattr(self.app, 'selections', []) if append else []) + [(point, mark)]
            return not self.app.select_by_id2_returns_false
        if typ == 'SKETCH':
            sketch = next((f for f in self.app.currentdoc.tree if f.kind == 'Sketch' and f.Name == name), None)
            if sketch is None or getattr(self.app, 'sketch_select_by_id2_fails', False):
                return False
            self.app.selections = (getattr(self.app, 'selections', []) if append else []) + [(sketch, mark)]
            self.app.sketch_select_route = 'SelectByID2'
            return True
        if typ == 'REFERENCECURVES':
            helix = next((f for f in self.app.currentdoc.tree if f.kind == 'Helix' and f.Name == name), None)
            if helix is None:
                return False
            self.app.selections = (getattr(self.app, 'selections', []) if append else []) + [(helix, mark)]
            return True
        view = next((v for v in getattr(self.app.currentdoc, 'views', ()) if v.name == name), None)
        if typ != 'DRAWINGVIEW' or view is None:
            return False
        self.app.selected_view = view
        self.app.selections = [] if not append else getattr(self.app, 'selections', [])
        return True

    def DeleteSelection2(self, options):
        self.app.record('DeleteSelection2', options)
        doc = self.app.currentdoc
        view = self.app.selected_view
        if view is not None and isinstance(doc, DrawingDocument) and view in doc.views:
            # A selected drawing view is deleted (the sheet's own view never is).
            if self.app.delete_selection_fails or view is doc.views[0]:
                return False
            doc.views.remove(view)
            for index, item in enumerate(doc.views):
                item.next_view = doc.views[index + 1] if index + 1 < len(doc.views) else None
            self.app.selected_view = None
            self.app.selections = []
            return True
        if any(getattr(e, 'kind', None) in self.app.delete_selection_fails_kinds for e, _ in getattr(self.app, 'selections', [])):
            return False        # Round 23: those features cannot be deleted (nothing is)
        for entity, _ in getattr(self.app, 'selections', []):
            if entity in doc.tree:
                doc.tree.remove(entity)
            if entity.kind == 'MirrorCompFeat':
                # Round 28: deleting the mirror feature takes the components it made with it (children and absorbed).
                made = getattr(entity, 'made', ())
                for component in made:
                    if component in doc.state.components:
                        doc.state.components.remove(component)
                doc.mirror_undo[:] = [m for m in doc.mirror_undo if m is not made]
            if entity.kind == 'Hem':
                doc.grow = {}
            if entity.kind == 'MateFeature':
                doc.delete_mate(entity)
        picked = self.app.selected_component
        if picked is not None and not self.app.selections and picked in doc.state.components:
            doc.state.components.remove(picked)         # Round 28: a selected top-level component is deleted
            self.app.selected_component = None
        self.app.selections = []
        return True


    def SaveAs(self, path, version, options, export, errors, warnings):
        self.app.record('SaveAs', pathlib.Path(path).name, version, options)
        errors.value = self.app.save_error
        if self.owner is not None and getattr(self.owner, 'read_only', False) and pathlib.Path(path).name == self.owner.title:
            # A document opened read-only refuses to be saved over its own file (swFileSaveError: the file is read-only).
            errors.value = 2
            return False
        if str(path).endswith('.dxf'):
            self.app.dxf_version_at_save = self.app.preferences[0]
            if self.app.dxf_missing:
                return True
            pathlib.Path(path).write_text('' if self.app.dxf_empty else 'recording fake DXF file', encoding='utf-8')
            return not bool(errors.value)
        if str(path).endswith('.pdf'):
            if self.app.pdf_missing:
                return True
            pathlib.Path(path).write_text('' if self.app.pdf_empty else 'recording fake PDF file' + self.app.pdf_extra, encoding='utf-8')
            return not bool(errors.value)
        if str(path).endswith('.step'):
            pathlib.Path(path).write_bytes(step_file_bytes(self.app, path))
        else:
            pathlib.Path(path).write_text('recording fake CAD file', encoding='utf-8')
        if self.owner is not None and not errors.value:
            self.owner.state.dirty = False
        stamped = self.owner if self.owner is not None else getattr(self.app, 'currentdoc', None)
        if stamped is not None and not errors.value and hasattr(stamped, 'SummaryInfo'):
            stamped.SummaryInfo.restamp()
        if str(path).endswith('.sldasm') and not errors.value:
            self.app.saved_states[pathlib.Path(path).name] = self.app.currentdoc.state.snapshot()
        if str(path).endswith('.sldprt') and not errors.value:
            box = getattr(self.owner if self.owner is not None else getattr(self.app, 'currentdoc', None), 'local_box', None)
            if box is not None:
                self.app.saved_boxes[pathlib.Path(path).name] = box
        if str(path).endswith('.sldprt') and not errors.value and getattr(self.owner, 'extrusion_dimension', None) is not None:
            # Round 19b: a part document opened from a file keeps its configurations and the extrusion depth of each in what it saves.
            self.app.saved_parts[pathlib.Path(path).name] = self.owner.part_snapshot()
        return not bool(errors.value)


class DimensionValue:
    def __init__(self, app, name='D1@Sketch1'):
        self.app, self.FullName, self.value_m = app, name, 0.0
        if not hasattr(app, 'dimensions'):
            app.dimensions = {}
        app.dimensions[name] = self

    @property
    def SystemValue(self):
        return self.value_m

    @SystemValue.setter
    def SystemValue(self, value):
        self.value_m = value
        self.app.record('DimensionValue', value)


class PartDimension(DimensionValue):
    """Round 19b: the extrusion depth of a part opened from a file, one value per configuration (metres)."""
    def __init__(self, app, name, state, base):
        DimensionValue.__init__(self, app, name)
        self.state, self.base, self.by_config = state, base, {}
        self.last_written = None

    @property
    def SystemValue(self):
        return self.by_config.get(self.state.active, self.base)

    @SystemValue.setter
    def SystemValue(self, value):
        self.app.record('DimensionValue', value)
        self.by_config[self.state.active] = value
        self.last_written = value
        self.state.dirty = True

    def depth_of(self, name):
        """The depth the part's geometry really has in a configuration (metres)."""
        return self.by_config.get(name, self.base)

    def GetSystemValue3(self, which, names):
        self.app.record('GetSystemValue3', which, tuple(getattr(names, 'value', names) or ()))
        return tuple(self.depth_of(n) for n in tuple(getattr(names, 'value', names) or ()))

    def SetSystemValue3(self, value, which, names):
        self.app.record('SetSystemValue3', value, which, tuple(getattr(names, 'value', names) or ()))
        self.state.dirty = True
        self.last_written = value
        if which == 3:
            if self.app.specific_configuration_ignored:
                return 0
            for name in tuple(getattr(names, 'value', names) or ()):
                self.by_config[name] = value
        elif which == 2:
            self.base = value
            self.by_config = {n: value for n in self.state.configs}
        elif self.app.this_configuration_writes_all:
            self.base = value
            self.by_config = {n: value for n in self.state.configs}
        else:
            self.by_config[self.state.active] = value
        return 0


class PartDimensionHandle:
    """Round 20 (field 2026.11.24.3, A26): a handle on a part's depth dimension. With app.stale_dimension_handles a handle fetched before the last
    configuration switch or addition reads the last value written through any handle, whatever the configuration (the field read 0.012 in
    both after the Tall depth was set); a fresh handle reads the depth of the active configuration. With app.stale_handle_writes_ignored a
    stale handle's SetSystemValue3 for this configuration changes nothing."""
    def __init__(self, truth):
        self.truth, self.born = truth, truth.state.serial

    @property
    def stale(self):
        return bool(self.truth.app.stale_dimension_handles) and self.born != self.truth.state.serial

    @property
    def SystemValue(self):
        if self.stale and self.truth.last_written is not None:
            return self.truth.last_written
        return self.truth.SystemValue

    @SystemValue.setter
    def SystemValue(self, value):
        self.truth.SystemValue = value

    def GetSystemValue3(self, which, names):
        if self.stale and self.truth.last_written is not None:
            self.truth.app.record('GetSystemValue3', which, tuple(getattr(names, 'value', names) or ()))
            return tuple(self.truth.last_written for _ in tuple(getattr(names, 'value', names) or ()))
        return self.truth.GetSystemValue3(which, names)

    def SetSystemValue3(self, value, which, names):
        if self.stale and self.truth.app.stale_handle_writes_ignored and which == 1:
            self.truth.app.record('SetSystemValue3', value, which, tuple(getattr(names, 'value', names) or ()))
            return 0
        return self.truth.SetSystemValue3(value, which, names)

    def __getattr__(self, name):
        return getattr(self.truth, name)


class DisplayDimension:
    def __init__(self, app, name='D1@Sketch1'):
        self.app, self.name = app, name

    def GetDimension2(self, index):
        if not hasattr(self, 'dimension'):
            self.dimension = DimensionValue(self.app, self.name)
        if isinstance(self.dimension, PartDimension):
            return PartDimensionHandle(self.dimension)          # a new handle every time, like the real one
        return self.dimension


DEFAULT_DISPLAY_STATE = '<Default>_Display State 1'


class AssemblyState:
    """The configurations, suppression, display states and visibility of one assembly document."""
    def __init__(self):
        self.configs, self.active = ['Default'], 'Default'
        self.suppressed = {}
        self.display_states, self.active_display = [DEFAULT_DISPLAY_STATE], DEFAULT_DISPLAY_STATE
        self.visibility = {}
        self.components = []
        self.rebuilt = False
        # Round 19c: a document that was closed (its components must not be used any more) and one with changes that are not saved.
        self.closed = self.dirty = False
        # Round 20: counts the configuration switches and additions: a dimension handle fetched before one is stale (app.stale_dimension_handles).
        self.serial = 0

    def snapshot(self):
        return dict(configs=list(self.configs), active=self.active, suppressed=dict(self.suppressed),
                    display_states=list(self.display_states), active_display=self.active_display,
                    visibility=dict(self.visibility), components=[c.name for c in self.components],
                    tree=[c.snapshot() for c in self.components])


class Configuration:
    def __init__(self, app, state, name):
        self.app, self.state, self.Name = app, state, name

    def GetDisplayStates(self):
        self.app.record('GetDisplayStates')
        return tuple(self.state.display_states)

    def CreateDisplayState(self, name):
        self.app.record('CreateDisplayState', name)
        if self.app.display_state_create_fails or name in self.state.display_states:
            return False
        self.state.display_states.append(name)
        return True

    def ApplyDisplayState(self, name):
        self.app.record('ApplyDisplayState', name)
        if name not in self.state.display_states:
            return False
        self.state.active_display = name
        return True


class ConfigurationManager:
    def __init__(self, app, state):
        self.app, self.state = app, state

    @property
    def ActiveConfiguration(self):
        return Configuration(self.app, self.state, self.state.active)

    def AddConfiguration(self, name, comment, alternate, options, parent, description):
        self.app.record('AddConfiguration', name, comment, alternate, options, parent, description)
        if self.app.add_configuration_nothing or name in self.state.configs:
            return None
        self.state.configs.append(name)
        self.state.dirty = True
        self.state.serial += 1
        if not self.app.new_configuration_stays_inactive:
            self.state.active = name
        if self.app.stale_components_after_add:
            # Round 7 field defect (revision 34.4.0): component objects fetched before the switch are stale.
            for component in self.state.components:
                component.stale = True
        return Configuration(self.app, self.state, name)


class DanglingComponent:
    """Round 21: a component handle that is not usable: every Name2 read raises what SolidWorks 2021 raised in the field (Err 9)."""
    @property
    def Name2(self):
        raise RuntimeError('Subscript out of range')


class Component:
    kind = 'Component'

    @property
    def MaterialPropertyValues(self):
        return self.material

    @MaterialPropertyValues.setter
    def MaterialPropertyValues(self, values):
        self.material = values.value if isinstance(values, Variant) else values
        self.app.record('MaterialPropertyValues', tuple(self.material))

    def __init__(self, app, name, model, state=None):
        self.app, self.name, self.model = app, name, model
        self.state = state or AssemblyState()
        self.Name2 = name + '-1'
        self.stale = False
        # Round 19: the placement (in the parent assembly), the parent and children of a subassembly's tree, grounding.
        self.transform = MathTransform(app, IDENTITY16)
        self.parent, self.children, self.grounded, self.local_name = None, [], False, self.Name2
        # Round 19b: Solving (0 rigid, 1 flexible), the referenced configuration, the file, virtual, pattern instance and mirrored flags.
        self._solving, self.path, self.virtual, self.pattern_instance, self.mirrored = 0, '', False, False, False
        self._configuration = 'Default'
        # IComponent2.GetBox: a pin standing on the origin (assembly coordinates, metres).
        self.box = (-.0025, -.0025, 0.0, .0025, .0025, .02)
        self.state.components.append(self)

    DEFAULT_BOX = (-.0025, -.0025, 0.0, .0025, .0025, .02)

    def alive(self):
        """Round 19c: every call on a component of a document that was closed raises, as the real COM object does (the document is gone)."""
        if self.state.closed:
            raise RuntimeError('component %s belongs to a closed document' % self.__dict__.get('_name2', self.name))
        return self

    @property
    def Name2(self):
        return self.alive().__dict__['_name2']

    @Name2.setter
    def Name2(self, value):
        self.__dict__['_name2'] = value

    def GetBox(self, include_planes, include_sketches):
        self.alive()
        self.app.record('GetBox', self.name, include_planes, include_sketches)
        kind = part_kind(self.name)
        if kind is None and 'P16a' in str(self.name) and self.box == self.DEFAULT_BOX:
            # Round 20: the pin (a cylinder about its axis, 5 mm across, 20 mm long) has its box where the component really is: the local box
            # carried by the total transform (top assembly), not padded. This is the box the A24 drag is judged by.
            total = self.total()
            low, high = self.DEFAULT_BOX[:3], self.DEFAULT_BOX[3:]
            if getattr(self.app, 'pin_corner_origin', False):
                low, high = (0.0, 0.0, 0.0), (.005, .005, .02)      # Round 21: a part whose origin is at a corner of its box
            corners = [transform_point(total, (x, y, z)) for x in (low[0], high[0]) for y in (low[1], high[1]) for z in (low[2], high[2])]
            return tuple([min(c[i] for c in corners) for i in range(3)] + [max(c[i] for c in corners) for i in range(3)])
        made = getattr(self.model, 'local_box', None)
        if kind is None and made is not None and self.box == self.DEFAULT_BOX:
            # F10a: a part made from a sketch and an extrusion in this run: its own box, moved by the total transform and padded like the real one.
            total = self.total()
            corners = [transform_point(total, (x, y, z)) for x in (made[0], made[3]) for y in (made[1], made[4]) for z in (made[2], made[5])]
            return tuple([min(c[i] for c in corners) - BOX_PAD for i in range(3)] + [max(c[i] for c in corners) + BOX_PAD for i in range(3)])
        if kind is None or self.box != self.DEFAULT_BOX:
            return self.box
        # A box part or P04a: its local box (the depth of the configuration it references), moved by the total transform, padded.
        low, high = list(PART_BOXES[kind][:3]), list(PART_BOXES[kind][3:])
        dimension = getattr(self.model, 'extrusion_dimension', None)
        if dimension is not None:
            high[2] = dimension.by_config.get(self._configuration, dimension.base)
        total = self.total()
        corners = [transform_point(total, (x, y, z)) for x in (low[0], high[0]) for y in (low[1], high[1]) for z in (low[2], high[2])]
        return tuple([min(c[i] for c in corners) - BOX_PAD for i in range(3)] + [max(c[i] for c in corners) + BOX_PAD for i in range(3)])

    @property
    def Solving(self):
        return self._solving

    @Solving.setter
    def Solving(self, value):
        self.app.record('SolvingPut', self.name, value)
        if not self.app.solving_put_ignored:
            self._solving = value

    @property
    def ReferencedConfiguration(self):
        return self.alive()._configuration

    @ReferencedConfiguration.setter
    def ReferencedConfiguration(self, value):
        self.app.record('ReferencedConfigurationPut', self.name, value)
        if not self.app.referenced_configuration_put_ignored:
            self._configuration = value

    @property
    def IsVirtual(self):
        return self.virtual

    def GetPathName(self):
        self.alive()
        self.app.record('GetPathName', self.name)
        return self.path

    def IsPatternInstance(self):
        self.app.record('IsPatternInstance', self.name)
        return self.pattern_instance

    def IsMirrored(self):
        self.app.record('IsMirrored', self.name)
        return self.mirrored

    def _make_virtual(self):
        self.virtual = True
        object.__setattr__(self, 'Name2', '%s^%s-1' % (self.name, self.state.title if hasattr(self.state, 'title') else 'asm'))
        self.path = ''

    def MakeVirtual2(self, also_children):
        self.app.record('MakeVirtual2', self.name, also_children)
        if not self.app.make_virtual2_ignored:
            self._make_virtual()

    def MakeVirtual(self):
        self.app.record('MakeVirtual', self.name)
        if not self.app.make_virtual_ignored and getattr(self.app, 'selected_component', None) is self:
            self._make_virtual()

    def SetTransformAndSolve2(self, transform):
        self.app.record('SetTransformAndSolve2', self.name, tuple(transform.ArrayData))
        if self.parent is None or self.parent._solving != 1:
            return False        # a part of a rigid subassembly is not moved
        if self.app.flexible_solve_ignored:
            return True         # Round 22 (field 2026.11.24.6, SolidWorks 2023): answers True and moves nothing
        if self.app.flexible_stas2_resets_child:
            # Round 23 (field 2026.11.25.1, SolidWorks 2026, A24): answers True and the part, through EVERY handle, then reads the pose it has in its own
            # subassembly ((0,0,10) for the pin): Transform2, GetTotalTransform and the box all agree on it, wherever the instance stands.
            self._world_is_local = True
            return True
        if not self.app.set_transform_ignored:
            # Round 20 (field 2026.11.24.3, A24): the transform of a child of a flexible instance is a WORLD (top assembly) transform: the old
            # model took it as the child's own local one (app.flexible_child_takes_local), which put the pin at the local value in the world.
            if self.app.flexible_child_takes_local:
                self.transform = transform
            else:
                self.transform = MathTransform(self.app, compose_transforms(tuple(transform.ArrayData), invert_transform(self.parent.total())))
            self._moved_by_solve = True
        return True

    def IsSuppressed(self):
        self.alive()
        self.app.record('IsSuppressed', self.name)
        return bool(self.state.suppressed.get((self.state.active, self.Name2)))

    def SetVisibility(self, visibility, option, names):
        self.app.record('SetVisibility', self.name, visibility, option, tuple(names))
        for name in names:
            self.state.visibility[(name, self.Name2)] = visibility

    def Select4(self, append, data, popup):
        self.alive()
        self.app.record('ComponentSelect4', self.name, append, getattr(data, 'Mark', 0), popup)
        self.app.selected_component = self
        self.app.selected_component_mark = getattr(data, 'Mark', 0)
        return True

    def GetModelDoc2(self):
        self.alive()
        self.app.record('GetModelDoc2', self.name)
        return self.model

    def GetCorrespondingEntity(self, entity):
        self.app.record('GetCorrespondingEntity', self.name, entity.kind)
        self.app.entity_owners.append(self.name)
        # The same part face is a different entity in each component: a copy that remembers which one it was mapped into.
        mapped = copy.copy(entity)
        mapped.owner = self
        return mapped

    def snapshot(self):
        """What a saved subassembly keeps of this component (name, placement in its own assembly, grounding, children)."""
        return dict(name=self.name, Name2=self.local_name, transform=tuple(self.transform.ArrayData), grounded=self.grounded,
                    children=[c.snapshot() for c in self.children])

    def build_children(self, tree):
        for node in tree:
            child = Component(self.app, node['name'], None, AssemblyState())
            child.local_name = node['Name2']
            object.__setattr__(child, 'Name2', self.Name2 + '/' + node['Name2'])
            child.transform, child.grounded, child.parent = MathTransform(self.app, node['transform']), node['grounded'], self
            if str(node['name']).startswith('P16a'):
                child.model = pin_model(self.app)
            self.children.append(child)
            child.build_children(node['children'])

    def total(self):
        """The component's transform in the top assembly (its own placement composed with every parent's)."""
        values = tuple(self.transform.ArrayData)
        if getattr(self, '_world_is_local', False):
            return values       # Round 23: reset by SetTransformAndSolve2 to the pose it has in its own subassembly
        return compose_transforms(values, self.parent.total()) if self.parent is not None else values

    def GetTotalTransform(self, include_presentation):
        self.alive()
        self.app.record('GetTotalTransform', self.name, include_presentation)
        if self.app.flexible_total_misreads and getattr(self, '_moved_by_solve', False):
            return MathTransform(self.app, tuple(self.transform.ArrayData))        # the field: the child's LOCAL transform after a drag
        return MathTransform(self.app, self.total())

    def GetChildren(self):
        self.alive()
        self.app.record('GetChildren', self.name)
        if getattr(self.app, 'subassembly_child_handles', False) and not getattr(self, 'top_context', False):
            # Round 21 (field 2026.11.24.4, SolidWorks 2021): the child handles of an instance belong to the subassembly document's own tree.
            return tuple(LocalChildHandle.of(c) for c in self.children) or None
        return tuple(self.children) or None

    @property
    def Transform2(self):
        if self.alive().parent is not None and self.app.child_transform2_world:
            # Round 22 (field 2026.11.24.6, SolidWorks 2023): the Transform2 of a part found through the top assembly reads its WORLD pose.
            return MathTransform(self.app, self.total())
        return self.alive().transform

    @Transform2.setter
    def Transform2(self, value):
        self.app.record('Transform2', self.name, tuple(value.ArrayData))
        if self.parent is not None and self.parent._solving != 1:
            return              # a part of a rigid subassembly cannot be placed on its own
        if self.parent is not None and self.app.flexible_solve_ignored:
            return              # Round 22: the part does not follow it either (the field's Transform2 put and rebuild)
        if getattr(self, '_world_is_local', False):
            return              # Round 23: nor does a part that SetTransformAndSolve2 reset to its subassembly-local pose
        self.transform = value

    @property
    def Visible(self):
        return self.state.visibility.get((self.state.active_display, self.Name2), 1)

    @Visible.setter
    def Visible(self, value):
        self.app.record('Visible', self.name, value)
        if not self.app.visible_put_ignored:
            self.state.visibility[(self.state.active_display, self.Name2)] = value

    def SetSuppression2(self, state):
        self.alive()
        self.app.record('SetSuppression2', self.name, state)
        status = self.app.suppression_status
        if status == 2 and (self.stale or (self.app.suppress_needs_rebuild and not self.state.rebuilt)):
            status = 3  # swSuppressionChangeFailed
        if status == 2:
            self.state.suppressed[(self.state.active, self.Name2)] = state == 0
        return status


def pin_model(app):
    """Round 23: the pin's part document (P16a, a cylinder 5 mm across and 20 mm long about the part's Z axis from its origin): one body with the
    cylindrical face the temporary concentric mate (A24) is made on."""
    model = Document(app)
    model.title = 'P16a.sldprt'
    model.part_bodies = [Body(faces=(Face(app, (0.0025, 0.0, 0.01), (1.0, 0.0, 0.0), cylinder=((0.0, 0.0, 0.0), (0.0, 0.0, 1.0), 0.0025)),))]
    return model


class OneBasedArray(tuple):
    """Round 22 (SolidWorks 2023, A20): a COM array whose lower bound is 1. A VBA read of element 0 is Err 9 "Subscript out of range"; the
    elements are items 1 to N (iteration is unaffected, as For Each is in VBA)."""
    lower_bound = 1

    def __getitem__(self, index):
        if isinstance(index, int) and not 1 <= index <= len(self):
            raise IndexError('Subscript out of range')
        return tuple.__getitem__(self, index - 1) if isinstance(index, int) else tuple.__getitem__(self, index)


class DragOperator:
    """Round 22: IDragOperator (A24 on SolidWorks 2023). AddComponent, BeginDrag, Drag(transform), EndDrag: the transform is a RELATIVE one (the
    drag's step); the parts added are moved by its translation in the top assembly, whatever the solve of their own SetTransformAndSolve2 does.
    app.drag_operator_ignored makes Drag answer True and move nothing; app.drag_operator_collision makes it answer False (a collision)."""
    def __init__(self, app, state):
        self.app, self.state = app, state
        self.components, self.dragging = [], False
        self.CollisionDetectionEnabled, self.DragMode, self.TransformType = True, 0, 2

    def AddComponent(self, component, rigid):
        self.app.record('DragOperatorAddComponent', component.name, rigid)
        # Round 23 (field 2026.11.25.1, SolidWorks 2026, A24): a handle that did not come from the selection manager (GetSelectedObjectsComponent4) is refused.
        if self.app.drag_operator_refuses_non_selected and not isinstance(component, SelectedHandle):
            return False
        if isinstance(component, SelectedHandle):
            component = component.real
        # A handle of the subassembly DOCUMENT's own tree (LocalChildHandle) is not a part of the top assembly: the operator refuses it (False) and drags nothing.
        if isinstance(component, LocalChildHandle):
            return False
        self.components.append(component)
        return True

    def BeginDrag(self):
        self.app.record('DragOperatorBeginDrag', self.DragMode, self.TransformType, self.CollisionDetectionEnabled)
        self.dragging = bool(self.components)
        return self.dragging

    def Drag(self, transform):
        values = tuple(transform.ArrayData)
        self.app.record('DragOperatorDrag', values[9:12])
        if not self.dragging or self.app.drag_operator_collision:
            return False
        if any(c.parent is not None and c.parent._solving != 1 for c in self.components):
            return False        # a part of a RIGID subassembly is not moved (as SetTransformAndSolve2 answers False for it)
        if self.TransformType == 0 and not self.app.drag_operator_ignored:
            for component in self.components:
                total = list(component.total())
                for k in range(3):
                    total[9 + k] += values[9 + k]
                component.transform = MathTransform(self.app, compose_transforms(tuple(total), invert_transform(component.parent.total())) if component.parent is not None else tuple(total))
                component._moved_by_solve = False
        return True

    def EndDrag(self):
        self.app.record('DragOperatorEndDrag')
        self.dragging = False


class SelectedHandle(Component):
    """Round 23: the component ISelectionMgr.GetSelectedObjectsComponent4 answers: the part as the top assembly sees it. It reads and maps entities
    as the real component does; IDragOperator.AddComponent takes the real one from it."""
    @classmethod
    def of(cls, real):
        handle = copy.copy(real)
        handle.__class__ = cls
        handle.real = real
        return handle

    def total(self):
        return self.real.total()

    def GetCorrespondingEntity(self, entity):
        return self.real.GetCorrespondingEntity(entity)

    def GetModelDoc2(self):
        return self.real.GetModelDoc2()

    @property
    def Transform2(self):
        return self.real.Transform2

    def GetTotalTransform(self, include_presentation):
        return self.real.GetTotalTransform(include_presentation)


class LocalChildHandle(Component):
    """Round 21 (field 2026.11.24.4, A24, SolidWorks 2021): a child component taken from the subassembly DOCUMENT's own tree (what GetChildren of an
    instance gave there). It reports the part as the subassembly has it, in the subassembly's own coordinates: its transform, total transform and
    box are the local ones (the instance sits at X=50 in the top assembly; the pin read X=0), and SetTransformAndSolve2 / Transform2 on it answer
    True / return without moving anything in the top assembly. The same part taken through the top assembly (GetComponentByName with the path
    form "pair2-1/pin-1", or the top assembly's component tree) is the real Component."""
    @classmethod
    def of(cls, real):
        handle = copy.copy(real)
        handle.__class__ = cls
        handle.real = real
        handle.parent = None        # a root of its own document: total() is the local transform
        return handle

    def GetChildren(self):
        self.app.record('GetChildren', self.name)
        return tuple(LocalChildHandle.of(c) for c in self.real.children) or None

    def SetTransformAndSolve2(self, transform):
        self.app.record('SetTransformAndSolve2', self.name, tuple(transform.ArrayData))
        return True                 # the subassembly document's own part is moved, not the one in the top assembly

    @property
    def Transform2(self):
        return self.real.transform

    @Transform2.setter
    def Transform2(self, value):
        self.app.record('Transform2', self.name, tuple(value.ArrayData))


class Document:
    def BlankSketch(self):
        selected = self.app.selections
        if len(selected) != 1 or not isinstance(selected[0][0], Feature) or selected[0][0].kind != 'Sketch':
            raise AssertionError('BlankSketch requires exactly one selected sketch feature')
        feature = selected[0][0]
        self.app.record('BlankSketch', feature.Name)
        feature.hidden = True

    @property
    def MaterialPropertyValues(self):
        return self.material

    @MaterialPropertyValues.setter
    def MaterialPropertyValues(self, values):
        self.material = values.value if isinstance(values, Variant) else values
        self.app.record('MaterialPropertyValues', tuple(self.material))

    def hem_flange_outer(self):
        """mm. The flange's outer face along Y: the geometry's +Y extreme before any hem."""
        return (self.app.geometry() or DEFAULT_GEOMETRY)['bbox'][1][1] + self.shift.get(1, 0) * 1000

    def __init__(self, app):
        self.app = app
        self.tree = []
        self.shift, self.grow = {}, {}
        self.command = []
        self.ShowFeatureErrorDialog = True
        self.SketchManager = SketchManager(app)
        self.FeatureManager = FeatureManager(app)
        self.Extension = Extension(app)
        self.state = AssemblyState()
        self.ConfigurationManager = ConfigurationManager(app, self.state)
        self.SummaryInfo = Summary(app, self)
        self._oleobj_ = self.SummaryInfo
        self.SelectionManager = SelectionManager(app)
        # Round 19: the mates of an assembly (the MateGroup feature lists them), the one made last, and what undoes it.
        # (api_interface hands out views that share this dict's values: keep what changes in mutable containers.)
        self.mates, self.mate_log, self.mate_box = [], [], dict(group=None, last=None)
        self.mirror_undo = []
        self.extrusion_dimension = None
        self.part_bodies = None

    def part_snapshot(self):
        dimension = self.extrusion_dimension
        return dict(configs=list(self.state.configs), active=self.state.active, base=dimension.base, by_config=dict(dimension.by_config))

    def open_as_part(self, saved):
        """A part document opened from a file: an Extrusion feature whose depth dimension is kept per configuration."""
        kind = part_kind(self.title)
        base = PART_BOXES[kind][5] if kind else .01
        if saved is not None:
            self.state.configs, self.state.active, base = list(saved['configs']), saved['active'], saved['base']
        dimension = PartDimension(self.app, 'D1@Boss-Extrude1', self.state, base)
        if saved is not None:
            dimension.by_config = dict(saved['by_config'])
        display = DisplayDimension(self.app, 'D1@Boss-Extrude1')
        display.dimension = dimension
        extrusion = Feature(self.app, 'Extrusion')
        extrusion.first_dimension = display
        self.tree.append(extrusion)
        self.extrusion_dimension = dimension
        if kind == 'P04a':
            # Round 19c: the part's rounded corner (radius 2 mm at (10, 15)): a body with its fillet's cylindrical face, axis along Z (metres).
            self.part_bodies = [Body(faces=(Face(self.app, (0.008, 0.013, 0.005), (0.0, 0.0, 1.0), cylinder=((0.008, 0.013, 0.0), (0.0, 0.0, 1.0), 0.002)),))]
            self.part_bodies[0].depth_source = lambda: dimension.depth_of(self.state.active)
        object.__setattr__(self, 'Extension', Extension(self.app, self))

    def AddComponent5(self, path, option, new_config, use_reference, config, x, y, z):
        self.mate_box['assembly'] = True  # round 23 (in the shared dict: an interface view copies attributes): a document that holds components is an assembly (its Mates folder is last in the tree)
        name = pathlib.Path(path).stem
        self.app.record('AddComponent5', name, option, new_config, use_reference, config, x, y, z)
        component = Component(self.app, name, self.app.opened[name], self.state)
        component.path = str(path)
        if not self.app.add_component_ignores_config:
            component._configuration = config or 'Default'
        # The second instance of a file is X-2, the third X-3 (the first, made by the constructor above, is already in the list).
        instance = '%s-%d' % (name, sum(1 for c in self.state.components if c.name == name))
        object.__setattr__(component, 'Name2', instance)
        component.local_name = instance
        if str(path).endswith('.sldasm'):
            component.build_children(getattr(self.app.opened[name], 'saved_tree', None) or [])
        return component

    def copy_component(self, seed, transform):
        """A pattern instance of `seed`: the same file with its whole child tree, placed at `transform`, not grounded."""
        component = Component(self.app, seed.name, seed.model, self.state)
        instance = '%s-%d' % (seed.name, sum(1 for c in self.state.components if c.name == seed.name))
        object.__setattr__(component, 'Name2', instance)
        component.local_name, component.path, component.transform = instance, seed.path, MathTransform(self.app, transform)
        component._configuration, component.pattern_instance, component._solving = seed._configuration, True, seed._solving
        component.build_children(seed.snapshot()['children'])
        return component

    def MirrorComponents3(self, plane, instances, orientations, about_com, to_mirror, derived, names, name_type, modifier, location, import_options,
                          break_links, preserve_z, sync):
        """Round 19b: Mirror Components about a reference plane (a RefPlane feature at a distance from a default plane). An instance of the same
        file is turned by the component orientation (the right one for the plane's normal is shifted by app.mirror_orientation_shift) about its
        centre of mass; a mirrored part is a new part file and document placed at the mirror image of the origin."""
        raw = lambda v: getattr(v, 'value', v)
        size = lambda v: None if raw(v) is None else ('Empty' if raw(v) is EMPTY_VARIANT else len(raw(v)))
        as_object = isinstance(plane, RefPlaneObject)
        self.app.record('MirrorComponents3', 'refplane' if as_object else ('plane' if isinstance(plane, Feature) else repr(plane)), size(instances),
                        size(orientations), about_com, size(to_mirror), derived, size(names), name_type, modifier, pathlib.Path(location).name,
                        import_options, break_links, preserve_z, sync)
        listed = [raw(instances), raw(orientations), raw(to_mirror), raw(names)]
        # Round 20 (field 2026.11.24.3, A20): with app.mirror_only_form set, the call makes a component only in that form of the builder's ladder
        # (0 empty arrays, 1 Nothing, 2 Empty, 3 empty arrays with the plane selected and ImportOptions 0, 4 the plane as IRefPlane); in every
        # other form it answers an EMPTY array and makes nothing, as SolidWorks did.
        if self.app.mirror_only_form is not None:
            selected = any(e is plane for e, _ in getattr(self.app, 'selections', []))
            if as_object:
                form = 4
            elif any(v is EMPTY_VARIANT for v in listed):
                form = 2
            elif any(v is None for v in listed):
                form = 1
            elif selected and import_options == 0 and not about_com:
                form = 3
            else:
                form = 0
            self.app.mirror_forms_seen.append(form)
            if form != self.app.mirror_only_form:
                return ()
        if as_object:
            plane = plane.feature
        if self.app.mirror_returns_nothing_for_empty_arrays and any(v is not None and len(v) == 0 for v in listed):
            return None
        if not isinstance(plane, Feature) or plane.kind != 'RefPlane' or not isinstance(getattr(plane, 'plane', None), tuple):
            return None
        base, offset = plane.plane
        axis = {'YZ': 0, 'XZ': 1, 'XY': 2}[base]
        def mirror_point(point):
            result = list(point)
            result[axis] = 2 * offset - point[axis]
            return result
        made = []
        # The enum value k turns the part by rotations[(k - shift) % 4]; with shift 0 value 0 is the half turn about Y (right for a plane with
        # normal X), 3 the half turn about X (right for normal Y).
        rotations = {0: (-1, 1, -1), 1: (1, 1, 1), 2: (-1, -1, 1), 3: (1, -1, -1)}
        centre = (0.0, 0.0, 0.005)
        works, kind = self.app.mirror_orientation_works_with, getattr(orientations, 'kind', None)
        honored = works == 'any' or (works == 'int_array' and kind == 8192 | 2) or (works == 'variant_array' and kind == 8192 | 12) \
            or (works == 'center_of_mass_off' and not about_com)

        def pose(orientation):
            turn = rotations[(orientation - self.app.mirror_orientation_shift) % 4]
            rows = [[turn[i] if i == j else 0.0 for j in range(3)] for i in range(3)]
            origin = [mirror_point(centre)[i] - sum(rows[i][k] * centre[k] for k in range(3)) for i in range(3)]
            return matrix_array(rows, origin)
        for index, source in enumerate(tuple(raw(instances) or ())):
            asked = tuple(raw(orientations))[index]
            component = self.copy_component(source, pose(asked if honored else self.app.mirror_ignored_orientation))
            component.pattern_instance = False
            made.append(component)
        if made and not tuple(raw(to_mirror) or ()):
            # Round 25: the mirror feature, as the field's tree showed (last feature MirrorCompFeat); its definition turns the instances.
            feature = Feature(self.app, 'MirrorCompFeat')
            feature.made, feature.pose, feature.doc = made, pose, self
            feature.definition = MirrorComponentFeatureData(self.app, feature)
            self.latest = feature
        for index, source in enumerate(tuple(raw(to_mirror) or ())):
            path = pathlib.Path(tuple(raw(names))[index])
            origin = mirror_point(transform_point(source.total(), (0.0, 0.0, 0.0)))
            model = Document(self.app)
            model.title = path.name
            self.app.opened[path.stem] = model
            if not self.app.mirror_part_not_saved:
                path.write_text('recording fake CAD file', encoding='utf-8')
            component = Component(self.app, path.stem, model, self.state)
            instance = '%s-%d' % (path.stem, sum(1 for c in self.state.components if c.name == path.stem))
            object.__setattr__(component, 'Name2', instance)
            component.local_name, component.path, component.mirrored = instance, str(path), True
            # Round 26 (field: SolidWorks frames a new mirrored part with a half turn): with app.mirror_part_half_turn the component carries a half turn
            # about Z (the part is symmetric about Z, so its box does not change) and the part's own geometry is turned the same way, so the corner is where it was in the world and only the frame differs.
            turn = (-1.0, -1.0, 1.0) if getattr(self.app, 'mirror_part_half_turn', False) else (1.0, 1.0, 1.0)
            component.transform = MathTransform(self.app, matrix_array([[turn[0], 0, 0], [0, turn[1], 0], [0, 0, turn[2]]], origin))
            # The new part's own geometry: the source's fillet with the coordinate along the plane normal negated (about the part's origin),
            # or a plain copy of it when the test says the program wrote an unmirrored file.
            source_bodies = getattr(source.model, 'part_bodies', None)
            if source_bodies:
                local = list(source_bodies[0].faces[0].cylinder[0])
                if not self.app.mirror_part_unmirrored:
                    local[axis] = -local[axis]
                local = [v * t for v, t in zip(local, turn)]
                model.part_bodies = [Body(faces=(Face(self.app, tuple(local), (0.0, 0.0, turn[2]), cylinder=(tuple(local), (0.0, 0.0, turn[2]), 0.002)),))]
            made.append(component)
        self.mirror_undo.append(made)
        if getattr(self.app, 'mirror_empty_variant_one_based', False):
            return ()           # Round 22: the components are made, the answer is an empty Variant array (the field's A20)
        if getattr(self.app, 'mirror_dangling_handles', False):
            # Round 21 (field 2026.11.24.4, SolidWorks 2021): a component handle whose Name2 raises Err 9 "Subscript out of range" came back in the
            # answer (and is in the top-level list); a Name2 read on it ended the recipe, with nothing in the log saying which component.
            return (DanglingComponent(),) + tuple(made)
        if self.app.mirror_returns_single_object and len(made) == 1:
            return made[0]
        return tuple(made)

    def CompConfigProperties5(self, suppression, solving, visibility, use_named, name, exclude, envelope):
        self.app.record('CompConfigProperties5', suppression, solving, visibility, use_named, name, exclude, envelope)
        target = getattr(self.app, 'selected_component', None)
        if target is None:
            return False
        if not self.app.compconfig_ignored:
            target._solving = solving
        return True

    def GetDragOperator(self):
        """Round 22: IAssemblyDoc.GetDragOperator. The default model has none (app.drag_operator_available False: the call answers Nothing, so the
        builder's earlier rungs are what the older tests exercise); with the flag set it answers a DragOperator that moves the parts added to it."""
        self.app.record('GetDragOperator')
        if not self.app.drag_operator_available:
            return None
        return DragOperator(self.app, self.state)

    def GetComponentByName(self, name):
        self.app.record('GetComponentByName', name)
        found = next((c for c in self.state.components if c.Name2 == name), None)
        if found is None and '/' in name:
            # Round 21: the path form "pair2-1/pin-1" names a part of a subassembly instance, in the top assembly (app.path_form_unavailable: it answers Nothing).
            if getattr(self.app, 'path_form_unavailable', False):
                return None
            def walk(component):
                yield component
                for child in component.children:
                    yield from walk(child)
            found = next((c for top in self.state.components for c in walk(top) if c.Name2 == name), None)
            return found        # the same component (a handle to the part in the top assembly), not a copy
        if found is None:
            return None
        fresh = copy.copy(found)  # a new object for the same instance, no longer stale
        fresh.stale = False
        if getattr(self.app, 'top_instance_children', False):
            fresh.top_context = True    # Round 21: the instance found by name in the top assembly gives its children in the top assembly's context
        return fresh

    def GetComponents(self, top_level_only):
        self.app.record('GetComponents', top_level_only)
        if top_level_only:
            if getattr(self.app, 'mirror_dangling_handles', False):
                return (DanglingComponent(),) + tuple(self.state.components)
            if getattr(self.app, 'mirror_empty_variant_one_based', False):
                return OneBasedArray(self.state.components)
            return tuple(self.state.components)
        found = []
        def walk(component):
            found.append(component)
            for child in component.children:
                walk(child)
        for component in self.state.components:
            walk(component)
        return tuple(found)

    def FixComponent(self):
        self.app.record('FixComponent')
        if getattr(self.app, 'selected_component', None) is not None:
            self.app.selected_component.grounded = True

    def UnfixComponent(self):
        self.app.record('UnfixComponent')
        if getattr(self.app, 'selected_component', None) is not None:
            self.app.selected_component.grounded = False

    def AddMate5(self, typ, align, flip, distance, upper, lower, numerator, denominator, angle, angle_upper, angle_lower, positioning, rotation, width, errors):
        self.app.record('AddMate5', typ, align, flip, distance, upper, lower, numerator, denominator, angle, angle_upper, angle_lower, positioning, rotation, width)
        errors.value = self.app.mate_error
        # Round 22 (field 2026.11.24.6, SolidWorks 2023, A05a): an edge Coincident mate with Align 1 (anti-aligned) is refused with this error (5 there) and
        # makes no mate; the other alignments are accepted. The same call works on 2026 (the flag is off).
        if self.app.edge_coincident_align1_error and typ == 0 and align == 1 and any(isinstance(e, Edge) for e, _ in getattr(self.app, 'selections', [])):
            self.app.edge_coincident_refusals += 1
            errors.value = self.app.edge_coincident_align1_error
            return None
        # Round 8 field defect (34.4.0, A05b): a distance mate whose DistUpper/DistLower are not 0 came back as
        # swAddMateError_ErrorUknown (0) with no mate.
        if getattr(self.app, 'edge_distance_error', False) and typ == 5 and len(self.app.selections) == 2 and all(isinstance(e, Edge) for e, _ in self.app.selections):
            errors.value = 0
            return None
        if getattr(self.app, 'face_distance_align1_error', False) and typ == 5 and align == 1 and all(isinstance(e, Face) for e, _ in self.app.selections):
            errors.value = 0
            return None
        if self.app.distance_mate_limits_error and typ == 5 and (self.app.distance_mate_limits_error == 'always' or upper or lower):
            errors.value = 0
            return None
        # Round 19 failure injection: a limit mate (Upper != Lower) comes back as error 0, like the A05b distance mate did.
        if self.app.limit_mate_error and ((typ == 5 and upper != lower) or (typ == 6 and angle_upper != angle_lower)):
            errors.value = 0
            return None
        # Round 20 field (A18c): a distance limit mate whose distance is negative came back error 0 with no mate; the same with the distance
        # positive (and Flip toggled) was accepted, and negative limits are accepted. Set app.negative_limit_distance_ok for the earlier model.
        if typ == 5 and upper != lower and distance < 0 and not self.app.negative_limit_distance_ok:
            errors.value = 0
            return None
        if typ == 4 and errors.value == 1 and self.app.entity_owners:
            self.place_tangent(align)
        mate = Feature(self.app, 'Mate')
        mate.arguments = (typ, align, flip, distance, upper, lower, angle, angle_upper, angle_lower)
        moved = None
        if errors.value == 1 and typ in (0, 5, 6):
            moved = self.solve_mate(typ, align, flip, distance, angle)
        if errors.value == 1 and typ == 1:
            moved = self.solve_concentric_axis()
        if errors.value == 1:
            self.add_mate_feature(mate, moved)
        return mate

    def solve_concentric_axis(self):
        """Round 23 (A24): a top-level Concentric mate between the cylindrical face of a child of a FLEXIBLE instance and a top-level reference axis
        parallel to the cylinder's axis moves the child across the axis (its own mate to the block, which holds it in Z, is kept: only the
        movement perpendicular to the axis is made). Returns (component, previous transform) for EditUndo2 / delete_mate, or None."""
        if not self.app.concentric_mate_moves_flexible_child:
            return None
        picked = [e for e, mark in getattr(self.app, 'selections', []) if mark == 1]
        faces = [e for e in picked if isinstance(e, Face) and e.cylinder is not None and getattr(e, 'owner', None) is not None]
        axes = [e for e in picked if getattr(e, 'kind', '') == 'RefAxis' and hasattr(e, 'axis_origin')]
        if len(picked) != 2 or len(faces) != 1 or len(axes) != 1:
            return None
        owner, axis = faces[0].owner, axes[0]
        if owner.parent is None or owner.parent._solving != 1:
            return None
        total = owner.total()
        origin, direction = transform_point(total, faces[0].cylinder[0]), transform_vector(total, faces[0].cylinder[1])
        if abs(_dot(_unit(direction), axis.direction)) < 1 - 1e-9:
            return None
        delta = [t - o for t, o in zip(axis.axis_origin, origin)]
        along = _dot(delta, axis.direction)
        delta = [d - along * a for d, a in zip(delta, axis.direction)]
        previous = owner.transform
        moved = list(total)
        for k in range(3):
            moved[9 + k] += delta[k]
        owner._world_is_local = False
        owner.transform = MathTransform(self.app, compose_transforms(tuple(moved), invert_transform(owner.parent.total())))
        return owner, previous

    def delete_mate(self, entry):
        """Round 23: IModelDocExtension.DeleteSelection2 of a mate: it leaves the Mates folder; the part it moved stays where the mate solved it
        (app.mate_delete_snaps_back puts it back where it was before the mate)."""
        mate = entry.mate
        group = self.mate_box['group']
        if group is None or entry not in group.subfeatures:
            return
        group.subfeatures.remove(entry)
        for index, item in enumerate(group.subfeatures):
            item.next_sub = group.subfeatures[index + 1] if index + 1 < len(group.subfeatures) else None
        if mate in self.mates:
            self.mates.remove(mate)
        for logged in [e for e in self.mate_log if e[0] is mate]:
            self.mate_log.remove(logged)
            if logged[1] is not None and self.app.mate_delete_snaps_back:
                logged[1][0].transform = logged[1][1]
        if self.mate_box['last'] is mate:
            self.mate_box['last'] = None

    def add_mate_feature(self, mate, moved):
        if self.mate_box['group'] is None:
            self.mate_box['group'] = Feature(self.app, 'MateGroup')
            self.mate_box['group'].subfeatures = []
        group = self.mate_box['group']
        entry = Feature(self.app, 'MateFeature')
        entry.mate, entry.next_sub = mate, None
        if group.subfeatures:
            group.subfeatures[-1].next_sub = entry
        group.subfeatures.append(entry)
        self.mates.append(mate)
        self.mirror_undo.clear()
        self.mate_log.append((mate, moved))
        self.mate_box['last'] = mate

    @staticmethod
    def entity_geometry(entity):
        """(kind, world point, world normal or None) of a selected mate entity, or None for one the solver does not know."""
        owner = getattr(entity, 'owner', None)
        total = owner.total() if owner is not None else IDENTITY16
        if isinstance(entity, MateRef):
            kind, point, normal = entity.geometry
        elif isinstance(entity, Face) and entity.cylinder is None:
            kind, point, normal = 'plane', entity.point, entity.__dict__['Normal']
        else:
            return None
        return kind, transform_point(total, point), (transform_vector(total, normal) if normal is not None else None)

    def solve_mate(self, typ, align, flip, distance, angle):
        """The placement SolidWorks would solve for a coincident, distance or angle mate between two planes / points (the mock's tiny
        solver): the free one of the two components is turned and moved so the mate holds. Returns (component, previous transform)
        for EditUndo2, or None when nothing moved."""
        picked = [e for e, mark in getattr(self.app, 'selections', []) if mark == 1]
        geometry = [self.entity_geometry(e) for e in picked]
        if len(picked) != 2 or None in geometry:
            return None
        owners = [getattr(e, 'owner', None) for e in picked]
        free = [i for i, o in enumerate(owners) if o is not None and not o.grounded and o.parent is None]
        if not free:
            return None
        mover = free[0]
        component = owners[mover]
        previous = component.transform
        def current(i):
            return self.entity_geometry(picked[i])
        def shift(delta):
            t = list(component.transform.ArrayData)
            for k in range(3):
                t[9 + k] += delta[k]
            component.transform = MathTransform(self.app, tuple(t))
        m, f = mover, 1 - mover
        (km, pm, nm), (kf, pf, nf) = current(m), current(f)
        if typ in (0, 5) and km == 'plane' and kf == 'plane':
            want = {0: 1.0, 1: -1.0}.get(align, 1.0 if _dot(nm, nf) >= 0 else -1.0)
            if self.app.coincident_align_inverted and align in (0, 1):
                want = -want
            target = tuple(want * v for v in nf)
            if _dot(nm, target) < 1 - 1e-9:
                axis = _cross(nm, target)
                if _dot(axis, axis) < 1e-18:
                    axis = _cross(nm, (1.0, 0.0, 0.0) if abs(nm[0]) < .9 else (0.0, 1.0, 0.0))
                component.transform = MathTransform(self.app, rotate_about(tuple(component.transform.ArrayData), axis, math.acos(max(-1.0, min(1.0, _dot(nm, target))))))
                (km, pm, nm) = current(m)
        if typ == 0:
            if km == 'point' and kf == 'point':
                delta = tuple(b - a for a, b in zip(pm, pf))
            elif km == 'plane' and kf == 'plane':
                delta = tuple(_dot(tuple(b - a for a, b in zip(pm, pf)), nf) * v for v in nf)
            elif km == 'point':       # a point onto a plane
                delta = tuple(_dot(tuple(b - a for a, b in zip(pm, pf)), nf) * v for v in nf)
            else:                     # a plane through a point
                delta = tuple(_dot(tuple(b - a for a, b in zip(pf, pm)), nm) * v for v in nm)
            shift(delta)
        elif typ == 5:
            # The distance is signed along the normal of the plane that was picked first: dot(second - first, n) = d (Flip: -d).
            # With a point picked first and the plane second it is dot(point - plane, n of the plane) = d.
            wanted = -distance if flip else distance
            if self.app.mate_distance_flipped:
                wanted = -wanted
            (ka, pa, na), (kb, pb, nb) = current(0), current(1)
            plane_first = na is not None
            normal = na if plane_first else nb
            value = _dot(tuple(q - p for p, q in zip(pa, pb)), normal) if plane_first else _dot(tuple(p - q for p, q in zip(pa, pb)), normal)
            error = value - wanted
            increases = (mover == 1) if plane_first else (mover == 0)
            shift(tuple((-error if increases else error) * v for v in normal))
        elif typ == 6 and km == 'plane' and kf == 'plane':
            if bool(flip) != bool(self.app.angle_mate_flipped):
                angle = -angle
            flipped = _dot(nm, nf) < 0
            reference = tuple(-v for v in nf) if flipped else nf
            cosine = max(-1.0, min(1.0, _dot(nm, reference)))
            now = math.acos(cosine)
            if abs(now - angle) > 1e-9:
                axis = _cross(reference, nm)
                if _dot(axis, axis) < 1e-18:
                    axis = _cross(nf, (1.0, 0.0, 0.0) if abs(nf[0]) < .9 else (0.0, 1.0, 0.0))
                component.transform = MathTransform(self.app, rotate_about(tuple(component.transform.ArrayData), axis, angle - now))
        return (component, previous) if tuple(component.transform.ArrayData) != tuple(previous.ArrayData) else None

    def place_tangent(self, align):
        """Move the first selected component against the second selected face, as SolidWorks would:
        anti-aligned puts the cylinder outside the plane, aligned inside (inverted or stuck by a test flag)."""
        moving = next(c for c in self.state.components if c.name == self.app.entity_owners[0])
        plane = [e for e, _ in self.app.selections][1]
        normal, point = plane.__dict__['Normal'], plane.__dict__['point']
        index = next(i for i in range(3) if normal[i])
        sign = normal[index]
        outside = (align == 1) != bool(self.app.tangent_inverted)
        if self.app.tangent_stuck:
            outside = None
        radius, length = .0025, .02
        box = [-radius, -length / 2, -radius, radius, length / 2, radius]
        low = point[index]
        if outside is None:
            span = (low - radius, low + radius)
        elif outside == (sign > 0):
            span = (low, low + 2 * radius)
        else:
            span = (low - 2 * radius, low)
        # Field (revision 34.4.0, round 6): IComponent2.GetBox is padded by about 0.44 mm on every side.
        pad = .00044
        box[index], box[index + 3] = span
        moving.box = tuple(v - pad if k < 3 else v + pad for k, v in enumerate(box))

    @property
    def latest(self):
        return self.tree[-1] if self.tree else None

    @latest.setter
    def latest(self, feature):
        # A sheet-metal part keeps Flat-Pattern last; new features go above it.
        if self.tree and self.tree[-1].kind == 'FlatPattern':
            self.tree.insert(len(self.tree) - 1, feature)
        else:
            self.tree.append(feature)

    def FirstFeature(self):
        feature = None
        group = self.mate_group() if self.mate_box.get('assembly', False) else self.mate_box['group']
        if group is not None and (group.subfeatures or self.mate_box.get('assembly', False)):
            group.next = None
            feature = group
        for created in reversed(self.tree):
            created.next = feature
            feature = created
        # Round 19: the Origin feature and the three default planes carry the names SolidWorks gives them (localised in the real
        # program, so the emitter finds them by position and type); the planes come first: Front, Top, Right.
        feature = Feature(self.app, 'OriginProfileFeature', feature)
        object.__setattr__(feature, 'Name', 'Origin')
        for plane, name in (('YZ', 'Right Plane'), ('XZ', 'Top Plane'), ('XY', 'Front Plane')):
            feature = Feature(self.app, 'RefPlane', feature)
            feature.plane = plane
            object.__setattr__(feature, 'Name', name)
        return feature

    def InsertSketchForEdgeFlange(self, edge, angle, flip):
        self.app.record('InsertSketchForEdgeFlange', edge.kind, angle, flip)
        # The profile plane contains the edge; sketch x along the edge, y = +Z.
        u = tuple(float(v) for v in edge.tangent)
        v = (0.0, 0.0, 1.0) if abs(u[2]) < .5 else (1.0, 0.0, 0.0)
        n = (u[1]*v[2]-u[2]*v[1], u[2]*v[0]-u[0]*v[2], u[0]*v[1]-u[1]*v[0])
        axes, origin = (u, v, n), edge.point
        rotation = [axes[j][i] for i in range(3) for j in range(3)]
        translation = [-sum(o*a for o, a in zip(origin, axis)) for axis in axes]
        sketch = Feature(self.app, 'ProfileFeature')
        sketch.plane = ('matrix', tuple(rotation + translation + [1.0, 0.0, 0.0, 0.0]))
        self.SketchManager.ActiveSketch.segments = []
        self.latest = sketch
        return sketch

    def EditUndo2(self, steps):
        self.app.record('EditUndo2', steps)
        if self.mirror_undo:
            # Round 19b: undo the mirror made last (its new components go away).
            if self.app.mirror_undo_does_nothing:
                if self.app.mirror_undo_takes_other:
                    # Round 28 review: with no mirror undoable the undo takes the newest feature that is not a mirror (the mirror plane, an earlier feature).
                    others = [f for f in self.tree if f.kind != 'MirrorCompFeat']
                    if others:
                        self.tree.remove(others[-1])
                        self.app.undone_other.append(others[-1])
                return          # Round 28 (field 2026.11.26.2, SolidWorks 2023): EditUndo2 leaves a MirrorComponents3 result where it is
            undone = self.mirror_undo.pop()
            for component in undone:
                if component in self.state.components:
                    self.state.components.remove(component)
            self.tree[:] = [f for f in self.tree if getattr(f, 'made', None) is not undone]
            return
        if self.mate_box['last'] is not None and self.mate_log and self.mate_log[-1][0] is self.mate_box['last']:
            # Round 19: undo the mate made last, and put the component back where it was.
            mate, moved = self.mate_log.pop()
            self.mates.remove(mate)
            group = self.mate_box['group']
            group.subfeatures.pop()
            if group.subfeatures:
                group.subfeatures[-1].next_sub = None
            if moved is not None:
                moved[0].transform = moved[1]
            self.mate_box['last'] = None
            return
        for feature in self.command:
            if feature in self.tree:
                self.tree.remove(feature)
        self.command, self.shift = [], {}

    def InsertSheetMetalBreakCorner(self, kind, distance):
        self.app.record('InsertSheetMetalBreakCorner', kind, distance)
        if not any(e.kind == 'Edge' for e, _ in getattr(self.app, 'selections', [])):
            raise AssertionError('InsertSheetMetalBreakCorner requires selected corner edges')
        self.latest = Feature(self.app, 'BreakCorner')
        # Round 8: the volume a corner round removes per corner edge, thickness t, radius r: a fillet (type 0) leaves the
        # quarter-circle spandrel t*r*r*(1 - pi/4), a chamfer (type 1) the triangle t*r*r/2 (field S07a-c: 9, 25 and 36 mm3
        # instead of 3.86, 10.73 and 15.45). The mock's volume is the recipe's expected one plus the difference.
        sheet = next((f for f in self.tree if f.kind == 'SheetMetal'), None)
        if sheet is not None:
            t, edges = sheet.definition.Thickness, len([e for e, _ in self.app.selections if e.kind == 'Edge'])
            fillet, actual = t*distance*distance*(1 - math.pi/4), t*distance*distance*(0.5 if kind == 1 else (1 - math.pi/4))
            self.volume_extra = getattr(self, 'volume_extra', 0.0) + edges*(fillet - actual)*1e9

    def ClearSelection2(self, all):
        self.app.record('ClearSelection2', all)
        self.app.selections = []
        self.app.selected_component = None
        self.app.selected_view = None
        self.app.entity_owners = []

    def AddDimension2(self, x, y, z):
        self.app.record('AddDimension2', x, y, z)
        if self.app.toggles[10]:
            raise RuntimeError('Input dimension value would open Modify dialog')
        self.dimension_count = getattr(self, 'dimension_count', 0) + 1
        return DisplayDimension(self.app, 'D%d@Sketch%d' % (self.dimension_count, getattr(self.app, 'sketch_count', 1)))

    def GetPartBox(self, visible_only):
        """Round 20: IPartDoc.GetPartBox, the box of the whole part (metres), from the same geometry as the body."""
        self.app.record('GetPartBox', visible_only)
        return (-.01, -.015, 0.0, .01, .015, self.extrusion_dimension.depth_of(self.state.active))

    def GetEquationMgr(self):
        self.app.record('GetEquationMgr')
        if not hasattr(self, 'equation_manager'):
            self.equation_manager = EquationMgr(self.app)
        return self.equation_manager

    def GetBodies2(self, typ, visible):
        bodies = self.part_bodies if self.part_bodies is not None else self.app.bodies
        for body in bodies:
            body.app = self.app
        if self.extrusion_dimension is not None and self.part_bodies is None:
            # Round 20: a part opened from a file: its bodies also know the box of the extrusion depth in the active configuration.
            dimension = self.extrusion_dimension
            bodies = [BoxedBody(body, lambda: dimension.depth_of(self.state.active)) for body in bodies]
        self.app.record('GetBodies2', typ, visible)
        return bodies

    def InsertFeatureShell(self, thickness, outward):
        self.app.record('InsertFeatureShell', thickness, outward)
        self.latest = Feature(self.app, 'Shell')

    def InsertHelix(self, reverse, clockwise, tapered, outward, defined, height, pitch, revolution, taper_angle, start_angle):
        self.app.record('InsertHelix', reverse, clockwise, tapered, outward, defined, height, pitch, revolution, taper_angle, start_angle)
        radius = self.FeatureManager._helix_circle()
        if self.app.helix_not_created:
            return
        if defined == 0:
            height = pitch * revolution
        elif defined == 1:
            pitch = height / revolution
        elif defined == 2:
            revolution = height / pitch
        self.FeatureManager.helix_feature(defined, height, pitch, revolution, reverse, clockwise, start_angle, taper_angle,
                                          tapered, outward, radius)

    def SketchAddConstraints(self, constraint):
        self.app.record('SketchAddConstraints', constraint)
        if self.app.pierce_fails:
            raise RuntimeError('SketchAddConstraints failed')
        kinds = sorted(e.kind for e, _ in getattr(self.app, 'selections', []))
        if constraint != 'sgATPIERCE' or kinds != ['Helix', 'Point']:
            raise AssertionError('a Pierce relation needs the circle centre and the helix selected, got %r' % kinds)
        self.app.pierced = True
        for entity, _mark in getattr(self.app, 'selections', []):
            if isinstance(entity, CentrePoint):
                entity.pierced = True

    def InsertPart3(self, path, options, config):
        """W05: IPartDoc.InsertPart3. The part is a new, empty one (the inserted part is the base body), the file is a saved part of the run, the
        Solid bodies transfer is on, and the configuration name is the one the part has (app.insert_part_rejects: answer Nothing, as a refused file)."""
        self.app.record('InsertPart3', pathlib.Path(path).name, options, config)
        if not options & 1 or not str(path).endswith('.sldprt') or config != self.state.active or not config:
            raise AssertionError('InsertPart3 needs a part file, Solid bodies and the active configuration name: %r %r %r' % (path, options, config))
        if getattr(self, 'inserted_part', None):
            raise AssertionError('the mock inserts a part only as the first feature of a new part')
        if self.app.insert_part_rejects or not pathlib.Path(path).exists():
            return None
        self.inserted_part = (pathlib.Path(path).name, options)
        self.latest = Feature(self.app, 'CompFeature')
        self.latest.Name = pathlib.Path(path).stem
        return self.latest

    def InsertAxis2(self, automatic):
        self.app.record('InsertAxis2', automatic)
        if self.app.insert_axis_makes_nothing:
            return True         # Round 23: answers True and makes no axis
        self.latest = Feature(self.app, 'RefAxis')
        line = next((e for e, _m in getattr(self.app, 'selections', []) if hasattr(e, 'line_ends_m')), None)
        if line is not None:
            self.latest.direction = _unit(tuple(b - a for a, b in zip(*line.line_ends_m)))
            self.latest.axis_origin = tuple(line.line_ends_m[0])
        return True

    def EditSketch(self):
        self.app.record('EditSketch')

    def mate_group(self):
        if self.mate_box['group'] is None:
            self.mate_box['group'] = Feature(self.app, 'MateGroup')
            self.mate_box['group'].subfeatures = []
        return self.mate_box['group']

    def FeatureByPositionReverse(self, index):
        # Field 2026.11.25.1, a volunteer, SW 2026: in an assembly a reference plane from InsertRefPlane goes ABOVE the Mates folder
        # (MateGroup): A20's newest feature right after the offset plane was "MateGroup", so the mirror was handed the Mates
        # folder. A reference axis from a 3D sketch line (InsertAxis2) goes below it: A21c's pattern direction, taken as the
        # newest feature, built and placed correctly in the same run. Only those two cases are modelled.
        tree = self.tree
        if self.mate_box.get('assembly', False) and tree and tree[-1].kind == 'RefPlane':
            tree = tree + [self.mate_group()]
        if index not in (0, 1) or len(tree) <= index:
            raise AssertionError(index)
        return tree[-1 - index]

    def GraphicsRedraw2(self):
        self.app.record('GraphicsRedraw2')

    def ForceRebuild3(self, top_only):
        self.app.record('ForceRebuild3', top_only)
        target = getattr(self.app, 'variable_helix_rebuild_target', None)
        if target is not None:
            target['rebuilt'] = True
        return True

    def FeatureFillet3(self, r1, propagate, ftyp, var_rad_typ, overflow, nradii, radii, help_point, tangent_hold):
        # Round 13: the old IModelDoc2.FeatureFillet3 returns the number of fillets made (0 when none).
        self.app.record('DocFeatureFillet3', r1, propagate, ftyp, var_rad_typ, overflow, nradii, help_point, tangent_hold)
        gate = self.FeatureManager.variable_fillet_gate(ftyp)
        if not gate or getattr(self.app, 'variable_fillet_calls_return_nothing', False):
            return 0
        feature = Feature(self.app, 'Fillet')
        self.latest = feature
        return 1

    def EditRebuild3(self):
        self.app.record('EditRebuild3')
        if getattr(self, 'state', None) is not None:
            self.state.rebuilt = True
        # Round 20: the real SolidWorks answers False when nothing needed rebuilding (app.rebuild_returns_false).
        return not self.app.rebuild_returns_false

    def GetConfigurationNames(self):
        return tuple(self.state.configs)

    def ShowConfiguration2(self, name):
        self.app.record('ShowConfiguration2', name)
        if name not in self.state.configs:
            return False
        # Round 8 field defect (34.4.0, A08a/A08b): False for the configuration that is already active.
        if self.app.show_configuration_false_when_active and name == self.state.active:
            return False
        self.state.active = name
        self.state.serial += 1
        return True

    def GetTitle(self):
        return getattr(self, 'title', 'mock-document')

    def GetSaveFlag(self):
        self.app.record('GetSaveFlag', getattr(self, 'title', 'mock-document'))
        return bool(self.state.dirty)


class CentrePoint(Feature):
    """ISketchPoint of a circle centre (sketch coordinates, metres). Round 13: a Pierce relation can move it (app.pierce_moves_circle, the
    SolidWorks 2026 field behaviour: the solver takes another crossing of the plane with the helix)."""
    def __init__(self, app, centre):
        super().__init__(app, 'Point')
        self.base = tuple(centre)
        self.pierced = False

    def _moved(self, index):
        shift = self.app.pierce_moves_circle if self.pierced and self.app.pierce_moves_circle else (0.0, 0.0, 0.0)
        return self.base[index] + shift[index]

    @property
    def X(self):
        return self._moved(0)

    @property
    def Y(self):
        return self._moved(1)

    @property
    def Z(self):
        return self._moved(2)


class MateRef(Feature):
    """A component's origin point or default plane (or the assembly's own) as SelectByID2 selects it in an assembly: its geometry in
    the owner's own frame (metres), the owner being the component it belongs to, or None for the assembly."""
    def __init__(self, app, owner, kind, point, normal):
        super().__init__(app, 'MateRef')
        self.owner, self.geometry = owner, (kind, point, normal)


class Vertex(Feature):
    def __init__(self, app, point):
        super().__init__(app, 'Vertex')
        self.point = point

    def GetPoint(self):
        self.app.record('GetPoint', self.point)
        return self.point


class Edge(Feature):
    def __init__(self, app, point=(0, 0, 0), tangent=(1, 0, 0), ends=None):
        super().__init__(app, 'Edge')
        self.point, self.tangent = point, tangent
        ends = ends or [tuple(point[i]+sign*tangent[i]*.005 for i in range(3)) for sign in (-1, 1)]
        self.vertices = [Vertex(app, tuple(end)) for end in ends]

    def GetStartVertex(self):
        self.app.record('GetStartVertex')
        return self.vertices[0]

    def GetEndVertex(self):
        self.app.record('GetEndVertex')
        return self.vertices[1]

    def GetClosestPointOn(self, x, y, z):
        return tuple(self.point) + (0.0,)

    def GetCurve(self):
        curve = Curve(self.app, self.point, self.tangent)
        curve.end_point = getattr(self, 'end_point', None)
        return curve

    def GetTwoAdjacentFaces2(self):
        # A circular edge between a cylinder wall and the planar end face whose normal is the circle's axis (round 9, A05b).
        self.app.record('GetTwoAdjacentFaces2')
        if getattr(self.app, 'adjacent_faces', None) is not None:
            return self.app.adjacent_faces
        axis = self.GetCurve().CircleParams[3:6]
        wall = Face(self.app, self.point, tuple(self.point[:2]) + (0,), cylinder=((0.0, 0.0, 0.0), tuple(axis), math.hypot(*self.point[:2])))
        end = Face(self.app, self.point, tuple(axis))
        return (wall, end)


class Curve:
    def __init__(self, app, point, tangent):
        self.app, self.point, self.tangent = app, point, tangent

    @property
    def CircleParams(self):
        if '_circle' in self.__dict__:
            return self.__dict__['_circle']
        # ICurve.CircleParams: centre xyz, axis xyz, radius. The mock circle is about the axis through the origin that is
        # perpendicular to both the tangent and the radial direction of the edge point.
        radial = (self.point[0], self.point[1], 0.0)
        axis = (radial[1]*self.tangent[2] - radial[2]*self.tangent[1], radial[2]*self.tangent[0] - radial[0]*self.tangent[2],
                radial[0]*self.tangent[1] - radial[1]*self.tangent[0])
        size = math.sqrt(sum(v*v for v in axis)) or 1.0
        return (0.0, 0.0, self.point[2], axis[0]/size, axis[1]/size, axis[2]/size, math.hypot(radial[0], radial[1]))

    def IsCircle(self):
        return True

    @CircleParams.setter
    def CircleParams(self, value):
        self.__dict__['_circle'] = value

    def GetEndParams(self, start, end, closed, periodic):
        # ICurve.GetEndParams with its four ByRef outputs, as pywin32 returns them: (result, start, end, closed, periodic).
        self.app.record('GetEndParams')
        return (True, 0.0, 1.0, False, False)

    def GetLength3(self, start, end):
        # Round 13: ICurve.GetLength3 over the parameter range; the helix edge's length is app.helix_length (metres) when set.
        self.app.record('GetLength3', start, end)
        return self.app.helix_length if self.app.helix_length is not None else 0.2521

    def Evaluate2(self, parameter, derivatives):
        # Round 11: a helix edge evaluates to its end point at the end parameter (the tangent is the same after whole turns).
        point = getattr(self, 'end_point', None) if parameter >= 0.5 else None
        return tuple(point or self.point) + tuple(self.tangent)


class Surface:
    def __init__(self, app, cylinder=None):
        self.app, self.cylinder = app, cylinder
        # ISurface.CylinderParams: origin xyz, axis xyz, radius (metres).
        self.CylinderParams = tuple(cylinder[0]) + tuple(cylinder[1]) + (cylinder[2],) if cylinder else None

    def IsCylinder(self):
        self.app.record('IsCylinder')
        return self.cylinder is not None

    def IsPlane(self):
        self.app.record('IsPlane')
        return self.cylinder is None


class Face(Feature):
    def __init__(self, app, point=(0, 0, 0), normal=(0, 0, 1), cylinder=None):
        super().__init__(app, 'Face')
        self.point, self.Normal, self.cylinder = point, normal, cylinder

    def GetSurface(self):
        self.app.record('GetSurface')
        return Surface(self.app, self.cylinder)

    def GetBox(self):
        # Round 13: IFace2.GetBox, the face's bounding box (xmin, ymin, zmin, xmax, ymax, zmax; metres); a point face has a point box.
        self.app.record('GetBox')
        return getattr(self, 'box', None) or tuple(self.point) + tuple(self.point)

    def GetClosestPointOn(self, x, y, z):
        model = getattr(self.app, 'chamfer_model', None)
        if model and tuple(self.Normal) == (0, 0, 1) and all(abs(a - b) < 1e-9 for a, b in zip((x, y, z), model[3])):
            # After an angle-distance chamfer on the top-face edge: the top face
            # recedes by the distance (on this face) or by distance*tan(angle).
            distance, angle, flipped = model[:3]
            return (x, y - (distance * math.tan(angle) if flipped else distance), z, 0, 0)
        return tuple(self.point) + (0, 0)


# Hem model: the part's centre of mass before a hem, the hem's added material (mm3) and the height of its return leg.
HEM_BASE_COM, HEM_ADDED_MM3, HEM_LEG_Z = (50.0, 36.7, 3.3), 970.8, 17.7
DEFAULT_GEOMETRY = dict(volume=1000.0, bbox=[[0, 0, 0], [10, 10, 10]])


class BoxedBody:
    """A body of a part opened from a file with the box of its extrusion depth (IBody2.GetBodyBox); everything else is the body's."""
    def __init__(self, body, depth_source):
        self.body, self.depth_source = body, depth_source

    def GetBodyBox(self):
        self.body.app.record('GetBodyBox')
        return (-.01, -.015, 0.0, .01, .015, self.depth_source())

    def __getattr__(self, name):
        return getattr(self.body, name)


class Body:
    def __init__(self, edges=(), faces=()):
        self.edges, self.faces = edges, faces
        self.depth_source = None

    def GetBodyBox(self):
        """Round 20: IBody2.GetBodyBox, metres (x low, y low, z low, x high, y high, z high). A part opened from a file is the 20 x 30 mm box of
        its extrusion depth in the ACTIVE configuration: the geometry, which no dimension handle can misreport."""
        if self.depth_source is None:
            raise AttributeError('the mock body has no box')
        return (-.01, -.015, 0.0, .01, .015, self.depth_source())

    def GetEdges(self):
        return self.edges

    def GetFaces(self):
        # Round 13: once a sweep along a helix was made, the planar faces are its two end caps.
        return getattr(getattr(self.app, 'currentdoc', None), 'sweep_faces', None) or self.faces

    def geometry(self):
        source = getattr(self.app, 'geometry', None)
        return (source() if source else None) or DEFAULT_GEOMETRY

    def volume_m3(self):
        volume = (self.geometry()['volume'] + getattr(self.app.currentdoc, 'volume_extra', 0.0)
                  + self.app.candidate_volume_extra.get(self.app.current_candidate(), 0.0)) * 1e-9
        if self.app.current_identity() in self.app.hem_recipes and getattr(self.app.currentdoc, 'hem', None) is None:
            volume -= HEM_ADDED_MM3 * 1e-9  # the geometry's volume is the finished part's: the hem is not in it yet
        # P04f-h: an independent block/vertical-fillet oracle, driven by the retained feature.
        if self.app.current_identity() in ('P04f', 'P04g', 'P04h'):
            feature = getattr(self.app.currentdoc, 'p04_fillet', None)
            removed = 0 if feature is None or getattr(feature, 'suppressed', False) else (
                (1 - math.pi / 4) * feature.fillet_radius**2 * 10 * feature.fillet_edges)
            volume = (6000 - removed) * 1e-9
        return volume

    def GetMassProperties(self, density):
        self.app.record('GetMassProperties', density)
        volume = self.volume_m3()
        com = self.centre_of_mass(volume * 1e9)
        return tuple(c * 1e-3 for c in com) + (volume, 0.0, volume*density) + (0.0,)*6

    def centre_of_mass(self, volume):
        """mm. The geometry's own 'com' (default HEM_BASE_COM) before a hem; after one, the volume-weighted mix with the hem's material."""
        base = tuple(self.geometry().get('com', HEM_BASE_COM))
        hem = getattr(self.app.currentdoc, 'hem', None)
        if hem is None:
            return base
        thickness = next((f.definition.Thickness * 1000 for f in self.app.currentdoc.tree if f.kind == 'SheetMetal'), 2.0)
        middle = hem['outer'] - thickness / 2
        leg = (base[0], middle + hem['side'] * (thickness + hem['gap']), HEM_LEG_Z)
        added = HEM_ADDED_MM3 + getattr(self.app.currentdoc, 'volume_extra', 0.0)  # extra material (a defect) sits in the same leg
        weight = added / max(volume, added)
        return tuple(b + weight * (l - b) for b, l in zip(base, leg))

    def GetExtremePoint(self, x, y, z, outx, outy, outz):
        direction = (x, y, z)
        axis_index = next(i for i in range(3) if direction[i])
        side = 1 if direction[axis_index] > 0 else 0
        doc = self.app.currentdoc
        value = self.geometry()['bbox'][side][axis_index] + doc.shift.get(axis_index, 0)*1000
        sheet = next((f for f in doc.tree if f.kind == 'SheetMetal'), None)
        if sheet is not None and side and axis_index == 2 and not any(f.kind in ('EdgeFlange', 'Hem') for f in doc.tree):
            # Before any flange the part is the flat base flange: thickness above its sketch.
            value = sheet.definition.Thickness * 1000 + doc.shift.get(axis_index, 0)*1000
        if side:
            value += doc.grow.get(axis_index, 0)
        for i, out in enumerate((outx, outy, outz)):
            out.value = float(value if i == axis_index else 0.0) * 0.001
        self.app.record('GetExtremePoint', x, y, z)
        return True


# ---- Round 7: drawings (D05a) -------------------------------------------------------------------
# A wire model of the drawn part (its edges and circles, metres), standard views of it by a hidden-line
# rule that is only right for coincident edges (the nearest to the viewer is the visible one), and
# dimensions measured in the view. Not a kernel: it exists to check call order, signatures and read-back.
# Columns of each standard view's model-to-view rotation: view x, view y, and the direction toward the viewer.
VIEW_COLUMNS = {
    '*Front': ((1, 0, 0), (0, 1, 0), (0, 0, 1)),
    '*Back': ((-1, 0, 0), (0, 1, 0), (0, 0, -1)),
    '*Top': ((1, 0, 0), (0, 0, -1), (0, 1, 0)),
    '*Right': ((0, 0, -1), (0, 1, 0), (1, 0, 0)),
    '*Left': ((0, 0, 1), (0, 1, 0), (-1, 0, 0)),
    # The drawings package: the Bottom view (viewer below, X to the right, Z up), and the isometric view, whose rotation is not an axis permutation.
    '*Bottom': ((1, 0, 0), (0, 0, 1), (0, -1, 0)),
    '*Isometric': ((0.7071067811865476, 0.0, -0.7071067811865476), (0.4082482904638631, 0.816496580927726, 0.4082482904638631),
                   (0.5773502691896258, -0.5773502691896258, 0.5773502691896258)),
}
# Round 8 (field, 34.4.0, D05a): the view projected beside the Top view reported the rotation rows
# (0,0,1), (-1,0,0), (0,-1,0): a signed axis permutation whose z column (X) and z row (Y) differ.
FIELD_VIEW_COLUMNS = {'*Right': ((0, -1, 0), (0, 0, -1), (1, 0, 0)), '*Left': ((0, 1, 0), (0, 0, -1), (-1, 0, 0))}


def view_columns(app, orientation):
    if getattr(app, 'view_permuted_projection', False) and orientation in FIELD_VIEW_COLUMNS:
        return FIELD_VIEW_COLUMNS[orientation]
    return VIEW_COLUMNS[orientation]


VIEW_ENTITY_SILHOUETTE = 4   # swViewEntityType_SilhouetteEdge, as the enum table above has it
VIEW_ORIGIN_OFFSET = (0.05, 0.07, 0.0)  # where a view's origin sits, when entities are reported in view space


def wire_box(wire):
    """The box of a part's wire model (metres): the low and the high corner. A circle reaches its radius from its centre across its axis."""
    points = [p for a, b in wire['segments'] for p in (a, b)] + [c for c, _, _ in wire['circles']]
    low = [min(p[i] for p in points) for i in range(3)]
    high = [max(p[i] for p in points) for i in range(3)]
    for centre, axis, radius in wire['circles']:
        for i in range(3):
            if abs(axis[i]) < 0.5:
                low[i], high[i] = min(low[i], centre[i] - radius), max(high[i], centre[i] + radius)
    return tuple(low), tuple(high)


def _move_wire(wire, shift):
    """A wire (part_wire) moved by `shift` (metres)."""
    def point(p):
        return tuple(p[i] + shift[i] for i in range(3))
    def circle(c):
        return (point(c[0]), c[1], c[2])
    return dict(segments=[(point(a), point(b)) for a, b in wire['segments']], circles=[circle(c) for c in wire['circles']],
                rims=[circle(c) for c in wire['rims']], inner=[(point(a), point(b)) for a, b in wire['inner']],
                openings=[(point(a), point(b)) for a, b in wire['openings']], top_only=[circle(c) for c in wire['top_only']],
                cylinders=[(point(a), point(b), r) for a, b, r in wire.get('cylinders', ())])


def assembly_wire(design):
    """F10a / D19a: the model edges of an assembly whose components are made in its own recipe (build_part ops, each a sketch and an extrude), each part's
    wire moved to its place in the assembly (design['placements']). wire['components'] = {name: (that component's wire in the assembly, the place of its
    origin in metres)}; the assembly's own lists are the components' together. wire['bom'] = [(part name, quantity)] as the parts list must show them."""
    poses = {i['path']: i['t'] for i in design['placements']['instances']}
    parts = {o['build_part']['file']: o['build_part']['ops'] for o in design['ops'] if o['kind'] == 'assembly' and 'build_part' in o}
    wire = dict(segments=[], circles=[], rims=[], inner=[], openings=[], top_only=[], cylinders=[], components={}, bom=[])
    counts = {}
    for op in design['ops']:
        insertion = op.get('insert') if op['kind'] == 'assembly' else None
        if not insertion or insertion['file'] not in parts:
            continue
        shift = tuple(float(v) * 0.001 for v in poses[insertion['name']])
        moved = _move_wire(part_wire(dict(id=insertion['file'], ops=parts[insertion['file']])), shift)
        for key in ('segments', 'circles', 'rims', 'inner', 'openings', 'top_only', 'cylinders'):
            wire[key] += moved[key]
        wire['components'][insertion['name']] = (moved, shift)
        counts[insertion['file']] = counts.get(insertion['file'], 0) + 1
    wire['bom'] = list(counts.items())
    return wire


def part_wire(design):
    """The MODEL EDGES of a part, from the recipe's own ops (metres): what IView.GetVisibleEntities2 returns, edges and not silhouettes.

    Modelled: a sketch of lines (any plane; the D04a bracket), or on XY a rect_center, a rect_2pt or a circle, extruded along +Z; holes from the top
    face through all (simple, or counterbore: the bore's rim, its floor ring and the hole circle on the floor), a rectangular pattern (pattern_rect) and a
    circular pattern about Z (pattern_circ) of a named hole, and a shell with the top face removed (the opening's rim, the floor and the inner corners).
    Not modelled: fillets, chamfers, draft, other planes for rect and circle sketches, a hole from a side face, several bodies, a pattern of anything but
    a hole, a shell that removes another face. A cylinder's side is no edge (SolidWorks draws no seam on one), so the disc has two circle edges only.

    wire: segments (a, b), circles (centre, axis, radius), rims (the circles that are on the outside of the body: an edge-on rim is visible as a
    straight line, every other circle edge-on is inside the material and hidden) and inner (segments of a shell's inside: visible from the open side
    only; its rim at the opening is visible from the open side and from the sides)."""
    if any(o['kind'] == 'assembly' and 'build_part' in o for o in design['ops']):
        return assembly_wire(design)
    plane_axis = {'XY': 2, 'XZ': 1, 'YZ': 0}
    sketch = next(o for o in design['ops'] if o['kind'] == 'sketch')
    extrude = next(o for o in design['ops'] if o['kind'] == 'extrude')
    vector = [0.0, 0.0, 0.0]
    vector[plane_axis[sketch['plane']]] = extrude['distance'] * 0.001
    segments, circles, rims, inner, openings, top_only, cylinders = [], [], [], [], [], [], []
    def metres(p):
        return tuple(float(c) * 0.001 for c in p)
    far = lambda p: tuple(p[i] + vector[i] for i in range(3))
    corners = []
    for entity in sketch['entities']:
        kind = entity.get('type', 'line')
        if kind == 'line':
            a, b = metres(entity['a']), metres(entity['b'])
            segments += [(a, b), (far(a), far(b)), (a, far(a))]
            corners.append(a)
        elif sketch['plane'] != 'XY':
            raise ValueError('the mock models rect and circle sketches on XY only')
        elif kind in ('rect_center', 'rect_2pt'):
            if kind == 'rect_center':
                (cx, cy, _), w, h = metres(entity['c']), entity['w'] * 0.001, entity['h'] * 0.001
                x0, x1, y0, y1 = cx - w / 2, cx + w / 2, cy - h / 2, cy + h / 2
            else:
                (xa, ya, _), (xb, yb, _) = metres(entity['p1']), metres(entity['p2'])
                x0, x1, y0, y1 = min(xa, xb), max(xa, xb), min(ya, yb), max(ya, yb)
            ring = [(x0, y0, 0.0), (x1, y0, 0.0), (x1, y1, 0.0), (x0, y1, 0.0)]
            for i in range(4):
                a, b = ring[i], ring[(i + 1) % 4]
                segments += [(a, b), (far(a), far(b)), (a, far(a))]
            corners += ring
        elif kind == 'circle':
            centre, radius = metres(entity['c']), entity['r'] * 0.001
            for c in (centre, far(centre)):
                circles.append((c, (0.0, 0.0, 1.0), radius))
                rims.append(circles[-1])
            cylinders.append((centre, far(centre), radius))   # its side is no model edge: seen across its axis it is two silhouette lines
            corners.append(centre)
        else:
            raise ValueError('the mock does not model a %s sketch entity' % kind)
    low_z, high_z = min(c[2] for c in corners), max(c[2] for c in corners) + vector[2]
    holes = {}
    for index, hole in enumerate(o for o in design['ops'] if o['kind'] == 'hole'):
        x, y, z = metres(hole['at'])
        radius = hole['dia'] * 0.0005
        made = [((x, y, z), radius), ((x, y, low_z), radius)]
        if hole.get('hole_type') == 'counterbore':
            bore, floor = hole['cb_dia'] * 0.0005, z - hole['cb_depth'] * 0.001
            made = [((x, y, z), bore), ((x, y, floor), bore), ((x, y, floor), radius), ((x, y, low_z), radius)]
        holes[hole.get('name', 'hole%d' % index)] = made
    for op in design['ops']:
        if op['kind'] == 'pattern_rect':
            made = holes[op['feature']]
            offsets = [(i * op['dir1']['spacing'] * 0.001, j * op['dir2']['spacing'] * 0.001)
                       for j in range(op['dir2']['count']) for i in range(op['dir1']['count'])]
            holes[op['feature']] = [((c[0] + dx, c[1] + dy, c[2]), r) for dx, dy in offsets for c, r in made]
        elif op['kind'] == 'pattern_circ':
            made = holes[op['feature']]
            step = op['angle'] / op['count'] if op['angle'] == 360 else op['angle'] / (op['count'] - 1)   # about Z through the origin
            holes[op['feature']] = [((c[0] * math.cos(t) - c[1] * math.sin(t), c[0] * math.sin(t) + c[1] * math.cos(t), c[2]), r)
                                    for t in (math.radians(step * k) for k in range(op['count'])) for c, r in made]
    for made in holes.values():
        circles += [(centre, (0.0, 0.0, 1.0), radius) for centre, radius in made]
        # A circle above the body's bottom face is on the surface or in the bore: the body hides it from below.
        top_only += [(centre, (0.0, 0.0, 1.0), radius) for centre, radius in made if centre[2] > low_z + 1e-12]
    for shell in (o for o in design['ops'] if o['kind'] == 'shell'):
        t = shell['thickness'] * 0.001
        xs, ys = [c[0] for c in corners], [c[1] for c in corners]
        x0, x1, y0, y1 = min(xs) + t, max(xs) - t, min(ys) + t, max(ys) - t
        floor = low_z + t
        for z, group in ((high_z, openings), (floor, inner)):
            ring = [(x0, y0, z), (x1, y0, z), (x1, y1, z), (x0, y1, z)]
            group += [(ring[i], ring[(i + 1) % 4]) for i in range(4)]
        ring = [(x0, y0), (x1, y0), (x1, y1), (x0, y1)]
        inner += [((x, y, floor), (x, y, high_z)) for x, y in ring]
    segments += openings + inner
    return dict(segments=segments, circles=circles, rims=rims, inner=inner, openings=openings, top_only=top_only, cylinders=cylinders)


class ViewCurve(Curve):
    def __init__(self, app, kind, point, tangent, circle=None):
        super().__init__(app, point, tangent)
        self.kind, self.CircleParams = kind, circle

    def IsLine(self):
        return self.kind == 'line'

    def IsCircle(self):
        return self.kind == 'circle'


class SilhouetteEdge:
    """ISilhouetteEdge, as IView.GetVisibleEntities2(component, swViewEntityType_SilhouetteEdge) answers it. Its members are GetCurve, GetStartPoint and
    GetEndPoint (each end an IMathPoint: read ArrayData), GetFace, GetView, Select and Select2: NO GetStartVertex, GetEndVertex or Select4, so code that
    reads it as an IEdge fails here as it does on SolidWorks."""
    def __init__(self, app, view, points, flat, depth):
        self.app, self.view, self._points = app, view, points
        self.kind_of_edge, self.flat_points, self.depth, self.circle = 'line', flat, depth, None
        self.selected_in = None

    def GetCurve(self):
        self.app.record('GetCurve')
        return ViewCurve(self.app, 'line', self._points[0], (1, 0, 0), None)

    def GetStartPoint(self):
        self.app.record('GetStartPoint')
        return MathPoint(self.app, tuple(self._points[0]))

    def GetEndPoint(self):
        self.app.record('GetEndPoint')
        return MathPoint(self.app, tuple(self._points[1]))


class DrawingEdge(Edge):
    """A visible edge of a drawing view: its points in model space (or view space) and flattened in the view."""
    def __init__(self, app, view, kind, points, flat, depth, circle=None):
        super().__init__(app, points[0], (1, 0, 0), ends=points if kind == 'line' else [points[0], points[0]])
        self.view, self.kind_of_edge, self.flat_points, self.depth, self.circle = view, kind, flat, depth, circle
        self.selected_in = None

    def GetCurve(self):
        self.app.record('GetCurve')
        return ViewCurve(self.app, self.kind_of_edge, self.point, self.tangent, self.circle)

    def Select4(self, append, data):
        self.selected_in = data.View
        if self.app.select4_fails_for_views:
            self.app.record('Select4', self.kind, append, getattr(data, 'Mark', 0))
            return False
        return super().Select4(append, data)


class DrawingDisplayDimension(DisplayDimension):
    def __init__(self, app, view, value_m, name):
        super().__init__(app, name)
        self.view, self.value_m, self.following = view, value_m, None
        self.dimension = DimensionValue(app, name)
        self.dimension.value_m = value_m

    def GetNext3(self):
        self.app.record('GetNext3')
        return self.following

    def GetType(self):
        # IDisplayDimension.GetType: swDimensionType_e. The mock has no table of those numbers: it answers 3 for any of its dimensions (the field log
        # shows what SolidWorks answers).
        self.app.record('GetType')
        return 3


class Sheet:
    def __init__(self, app):
        self.app = app
        self.numerator, self.denominator = 1.0, 2.0  # a template sheet is not 1:1
        self.paper, self.template = app.template_paper[0], 0
        self.width, self.height = app.template_paper[1], app.template_paper[2]

    @property
    def scale(self):
        return self.numerator / self.denominator

    def SetScale(self, numerator, denominator, anno_position, anno_text):
        self.app.record('SetScale', numerator, denominator, anno_position, anno_text)
        if not self.app.sheet_scale_ignored:
            self.numerator, self.denominator = numerator, denominator
        return True

    def GetProperties2(self):
        # ISheet.GetProperties2: paper size, template, scale numerator, scale denominator, first angle, width, height, same custom property.
        self.app.record('GetProperties2')
        if self.app.sheet_properties_unreadable:
            raise RuntimeError('ISheet.GetProperties2 is not available')
        return (float(self.paper), float(self.template), float(self.numerator), float(self.denominator), 1.0 if self.app.first_angle else 0.0,
                self.width, self.height, 0.0)

    def SetProperties2(self, paper, template, scale1, scale2, first_angle, width, height, same):
        self.app.record('SetProperties2', paper, template, scale1, scale2, first_angle, width, height, same)
        if not self.app.paper_set_ignored:
            self.paper, self.width, self.height = paper, width, height

    @property
    def TitleBlock(self):
        mode = self.app.title_block
        if mode == 'absent':
            return None
        return TitleBlock(self.app, mode)


class Note:
    def __init__(self, app, text):
        self.app, self.text = app, text

    def GetText(self):
        self.app.record('GetText')
        return self.text


class TitleBlock:
    """ISheet.TitleBlock: the template's own title block, whose notes either show the drawing's custom property values ('shown') or are
    fixed text that does not link them ('unlinked')."""
    def __init__(self, app, mode):
        self.app, self.mode = app, mode

    def GetNotes(self):
        self.app.record('GetNotes')
        notes = [Note(self.app, 'DRAWN BY'), Note(self.app, 'SCALE')]
        if self.mode == 'shown':
            for properties in getattr(self.app.currentdoc, 'custom_properties', {}).values():
                notes += [Note(self.app, value) for value in properties.values() if value]
        return tuple(notes)


class SectionData:
    """IDrSection: the section data of a section view."""
    def __init__(self, app, label):
        self.app, self.label = app, label

    def GetLabel(self):
        self.app.record('GetLabel')
        return self.label


class VisibleComponent:
    """IComponent2 as IView.GetVisibleComponents answers it: the name (Name2 is <part>-<instance>) and the transform of the component in the assembly
    (Transform2, GetTotalTransform: its rotation is the identity, its translation the place of its origin; app.assembly_component_transform_unreadable
    makes both raise, as a drawing view's component may)."""
    def __init__(self, name, form='', app=None, shift=(0.0, 0.0, 0.0)):
        self.name, self.app, self.shift = name, app, shift
        # form (app.assembly_view_name_form): how SolidWorks may write the name: 'upper' (BLOCK-1), 'prefix' (F10a/block-1), 'suffix' (block-1@F10a),
        # 'renamed' (a name that is none of the recipe's, ghost-<name>-1), 'subassembly' (inside another subassembly: sub-1/block-1, not top-level).
        self.Name2 = {'': name + '-1', 'upper': name.upper() + '-1', 'prefix': 'F10a/' + name + '-1', 'instance': 'F10a-1/' + name + '-1', 'suffix': name + '-1@F10a',
                      'renamed': 'ghost-' + name + '-1', 'subassembly': 'sub-1/' + name + '-1'}[form]

    @property
    def Transform2(self):
        if self.app is not None and self.app.assembly_component_transform_unreadable:
            raise AttributeError('Transform2')
        return MathTransform(self.app, IDENTITY16[:9] + tuple(self.shift) + (1.0, 0.0, 0.0, 0.0))

    def GetTotalTransform(self, use_parent):
        if self.app is not None and self.app.assembly_component_transform_unreadable:
            raise AttributeError('GetTotalTransform')
        return self.Transform2


class BomTableAnnotation:
    """What IView.InsertBomTable4 answers (IBomTableAnnotation). It does NOT carry RowCount, ColumnCount or Text: they belong to ITableAnnotation, which
    is reached with QueryInterface (api_interface(result, 'TableAnnotation'); Set table = result in VBA), so code that reads them straight off the answer
    fails here as late binding may on a real SolidWorks. The table's cells (TableAnnotation below): RowCount and ColumnCount (the header row counts), Text(row, column). The header row is
    ITEM NO. | PART NUMBER | DESCRIPTION | QTY.; a row is the component's number, its file name, no description and its quantity. Knobs on the
    application change what it reads: bom_extra_row (a row of a component the assembly does not have), bom_wrong_quantity (the first quantity + 1),
    bom_no_header (no header row), bom_part_name_suffix (the part number cell carries <1> after the name, as a configuration does)."""
    def __init__(self, app, rows, place):
        self.app, self.place = app, place
        header = [] if app.bom_no_header else [['ITEM NO.', 'PART NUMBER', 'DESCRIPTION', 'QTY.']]
        body = [[str(n), name + (app.bom_part_name_suffix or ''), '', str(count + (1 if app.bom_wrong_quantity and n == 1 else 0))] for n, (name, count) in enumerate(rows, 1)]
        if app.bom_quantity_text and body:
            body[0][3] = app.bom_quantity_text
        if app.bom_extra_row:
            body.append([str(len(body) + 1), 'washer', '', '1'])
        self.cells = header + body
        self._oleobj_ = InterfaceDispatch(self)


class TableAnnotation:
    """ITableAnnotation of a BomTableAnnotation: the rows and columns read back."""
    def __init__(self, table):
        self.table, self.app = table, table.app

    @property
    def RowCount(self):
        return len(self.table.cells)

    @property
    def ColumnCount(self):
        return 4

    def Text(self, row, column):
        self.app.record('Text', row, column)
        return self.table.cells[row][column]


class DrawingView:
    def __init__(self, app, doc, name, orientation, wire, position):
        self.app, self.doc, self.name, self.orientation = app, doc, name, orientation
        self.wire, self.position, self.next_view, self.dimensions = wire, position, None, []
        self.section_label, self.section_cut = None, None
        self.UseSheetScale = 1
        if orientation is None:  # the sheet's own view
            self._transform = MathTransform(app, (1.0, 0, 0, 0, 1.0, 0, 0, 0, 1.0, 0, 0, 0, 1.0, 0, 0, 0))
            self._scale = 1.0
            return
        columns = self.columns = view_columns(app, orientation)
        values = [float(columns[j][i]) for i in range(3) for j in range(3)]
        translation = VIEW_ORIGIN_OFFSET if app.view_space_entities else (0.0, 0.0, 0.0)
        self._transform = MathTransform(app, tuple(values) + translation + (1.0, 0.0, 0.0, 0.0))
        self._scale = 0.5 if app.view_scale_wrong else doc.sheet.scale

    @property
    def ModelToViewTransform(self):
        """With app.sheet_space_views (the drawings package) the transform maps model metres to SHEET metres, like the real one: the view's scale in
        its scale slot and the model box centre at the view's position. Otherwise the older one (no position, scale 1)."""
        if self.orientation is None or not self.app.sheet_space_views or self.wire is None:
            return self._transform
        return self.sheet_matrix(self.app.view_local_transform)

    def sheet_matrix(self, local=False):
        """The model-to-sheet transform (metres, scale in slot 12). local=True is a view-local one: the model box centre lands at VIEW_ORIGIN_OFFSET, not at the
        view's place on the sheet."""
        columns, scale = self.columns, self._scale
        low, high = wire_box(self.wire)
        centre = [(low[i] + high[i]) / 2 for i in range(3)]
        rotated = [sum(centre[i] * columns[j][i] for i in range(3)) for j in range(3)]
        place = VIEW_ORIGIN_OFFSET if local else self.position
        translation = (place[0] - rotated[0] * scale, place[1] - rotated[1] * scale, -rotated[2] * scale)
        values = [float(columns[j][i]) for i in range(3) for j in range(3)]
        return MathTransform(self.app, tuple(values) + translation + (scale, 0.0, 0.0, 0.0))

    @ModelToViewTransform.setter
    def ModelToViewTransform(self, value):
        self._transform = value

    def GetSection(self):
        self.app.record('GetSection')
        if self.section_label is None or self.app.section_no_data:
            return None
        return SectionData(self.app, self.section_label)

    @property
    def ScaleDecimal(self):
        return self._scale

    @ScaleDecimal.setter
    def ScaleDecimal(self, value):
        if not self.app.view_scale_stuck:
            self._scale = value

    def GetName2(self):
        return self.name

    def GetNextView(self):
        self.app.record('GetNextView')
        return self.next_view

    def GetOutline(self):
        self.app.record('GetOutline')
        x, y = self.position
        if self.app.sheet_space_views and self.orientation is not None and self.wire is not None:
            low, high = wire_box(self.wire)
            half = [self._scale * sum(abs(self.columns[j][i]) * (high[i] - low[i]) / 2 for i in range(3)) for j in range(2)]
            return (x - half[0], y - half[1], x + half[0], y + half[1])
        return (x - 0.02, y - 0.015, x + 0.02, y + 0.015)

    def SelectEntity(self, entity, append):
        self.app.record('SelectEntity', append)
        if not append:
            self.app.selections = []
        entity.selected_in = self
        self.app.selections = getattr(self.app, 'selections', []) + [(entity, 0)]
        return True

    def GetFirstDisplayDimension5(self):
        self.app.record('GetFirstDisplayDimension5')
        return self.dimensions[0] if self.dimensions else None

    def SetDisplayMode3(self, use_parent, mode, facetted, edges):
        self.app.record('SetDisplayMode3', use_parent, mode, facetted, edges)
        if self.app.assembly_hidden_mode_refused:
            return False
        self.hidden_edges_shown = mode == 1
        self.component_edges = {}
        return True

    def GetVisibleEntities2(self, component, kind):
        self.app.record('GetVisibleEntities2', getattr(component, 'name', component), kind)
        if self.app.no_visible_entities or self.orientation is None:
            return None
        outlines = kind == VIEW_ENTITY_SILHOUETTE
        if outlines and self.app.assembly_no_silhouette_edges:
            return None
        if 'components' in self.wire:
            # An assembly's view: the edges of the component asked for; Nothing answers nothing (the call is made once per component).
            if component is None:
                return None
            if component.name not in self.wire['components']:
                return None
            wire, shift = self.wire['components'][component.name]
            reported_shift = shift if self.app.assembly_edges_part_space else (0.0, 0.0, 0.0)
            if outlines:
                return tuple(self.visible_edges(wire, reported_shift, True))
            if getattr(self, 'component_edges', None) is None:
                self.component_edges = {}
            if component.name not in self.component_edges:
                # app.assembly_edges_part_space: the points of a component's edges are in the part's own coordinates (the origin of the part at its origin).
                self.component_edges[component.name] = self.visible_edges(wire, reported_shift)
            result = self.component_edges[component.name]
            if self.app.assembly_seating_rim_hidden and component.name == 'pin' and not getattr(self, 'hidden_edges_shown', False):
                # The pin's lower rim seats against the block and is occluded in a hidden-lines-removed view.
                result = [edge for edge in result if edge.kind_of_edge != 'circle' or edge.circle[2] > (0.0 if self.app.assembly_edges_part_space else 0.01) + 1e-8]
            if self.app.assembly_edge_filter:
                result = [edge for edge in result if self.app.assembly_edge_filter(component.name, edge)]
            return tuple(result)
        if outlines:
            return tuple(self.visible_edges(None, (0.0, 0.0, 0.0), True))
        if getattr(self, 'edges', None) is None:
            self.edges = self.visible_edges()
        return tuple(self.edges)

    def GetVisibleComponents(self):
        self.app.record('GetVisibleComponents')
        if self.wire is None or 'components' not in self.wire or self.app.assembly_view_no_components:
            return None
        return tuple(VisibleComponent(name, self.app.assembly_view_name_form, self.app, self.wire['components'][name][1]) for name in self.wire['components'])

    def InsertBomTable4(self, use_anchor_point, x, y, anchor_type, bom_type, configuration, template, hidden, numbering_type, detailed_cut_list):
        """IView.InsertBomTable4 (the parts list of a drawing view of an assembly). The table lists the assembly's components, top level only. Knobs:
        bom_returns_nothing (no table), bom_extra_row, bom_wrong_quantity, bom_no_header, bom_part_name_suffix, bom_quantity_text (see
        BomTableAnnotation)."""
        self.app.record('InsertBomTable4', use_anchor_point, round(x, 6), round(y, 6), anchor_type, bom_type, configuration, pathlib.PurePath(template).name,
                        hidden, numbering_type, detailed_cut_list)
        if self.wire is None or 'bom' not in self.wire or self.app.bom_returns_nothing:
            return None
        table = BomTableAnnotation(self.app, self.wire['bom'], (x, y, anchor_type))
        self.doc.bom_tables.append(table)
        return table

    def visible_edges(self, wire=None, report_shift=(0.0, 0.0, 0.0), silhouettes=False):
        columns = self.columns
        toward = columns[2]
        def dot(p, axis):
            return sum(p[i] * axis[i] for i in range(3))
        def flat(p):
            return (round(dot(p, columns[0]), 9), round(dot(p, columns[1]), 9))
        def reported(p):
            p = tuple(p[i] - report_shift[i] for i in range(3))
            if not self.app.view_space_entities:
                return tuple(p)
            return tuple(sum(p[i] * columns[j][i] for i in range(3)) + VIEW_ORIGIN_OFFSET[j] for j in range(3))
        def direction(v):
            return tuple(sum(v[i] * columns[j][i] for i in range(3)) for j in range(3)) if self.app.view_space_entities else tuple(v)
        wire = wire or self.wire
        if silhouettes:
            # The side outline of each cylinder seen across its axis: two straight lines through the ends of its axis, offset by the radius across the
            # axis and the viewing direction. SolidWorks reports them as silhouette edges, not model edges.
            lines = []
            for a, b, radius in wire.get('cylinders', ()):
                axis = tuple(b[i] - a[i] for i in range(3))
                size = math.sqrt(sum(c * c for c in axis))
                axis = tuple(c / size for c in axis)
                if abs(abs(dot(axis, toward)) - 1) <= 1e-9:
                    continue          # seen end-on: its outline is the rim circle
                across = (axis[1] * toward[2] - axis[2] * toward[1], axis[2] * toward[0] - axis[0] * toward[2], axis[0] * toward[1] - axis[1] * toward[0])
                norm = math.sqrt(sum(c * c for c in across))
                for sign in (-1, 1):
                    ends = [tuple(p[i] + sign * radius * across[i] / norm for i in range(3)) for p in (a, b)]
                    lines.append(SilhouetteEdge(self.app, self, [reported(ends[0]), reported(ends[1])], [flat(ends[0]), flat(ends[1])],
                                                (dot(ends[0], toward) + dot(ends[1], toward)) / 2))
            return lines
        inner = set(wire.get('inner', ())) | set(wire.get('openings', ()))
        openings = set(wire.get('openings', ()))
        # The side of the part a shell is open on is +Z: from there (toward +Z) its inside is seen; from the sides only its rim at the opening is.
        from_open_side = toward[2] > 0.5
        from_side = abs(toward[2]) <= 0.5
        groups = {}
        for a, b in wire['segments']:
            if (a, b) in openings and not (from_open_side or from_side):
                continue
            if (a, b) in inner and (a, b) not in openings and not from_open_side:
                continue              # behind the wall
            if flat(a) == flat(b):
                continue              # an edge seen end-on is a point
            key = ('line',) + tuple(sorted((flat(a), flat(b))))
            groups.setdefault(key, []).append(((a, b), (dot(a, toward) + dot(b, toward)) / 2))
        rims = wire.get('rims', ())
        top_only = wire.get('top_only', ())
        for circle in wire['circles']:
            centre, axis, radius = circle
            if abs(abs(dot(axis, toward)) - 1) > 1e-9 and circle not in rims:
                continue  # seen edge-on and inside the material: hidden behind it, never a visible circle
            if circle in top_only and dot(axis, toward) < -0.5:
                continue  # seen from below: the body is in the way of a hole's rim and of a bore's rim and floor
            key = ('circle', flat(centre), round(radius, 9))
            groups.setdefault(key, []).append((circle, dot(centre, toward)))
        edges = []
        for key, members in groups.items():
            shape, depth = max(members, key=lambda item: item[1])
            if key[0] == 'line':
                edges.append(DrawingEdge(self.app, self, 'line', [reported(shape[0]), reported(shape[1])], [flat(shape[0]), flat(shape[1])], depth))
            else:
                centre, axis, radius = shape
                if abs(abs(dot(axis, toward)) - 1) > 1e-9 and self.app.edge_on_rims_as_lines:
                    # The rim's projection as the two straight ends of its line: across the axis and the viewing direction.
                    across = (axis[1] * toward[2] - axis[2] * toward[1], axis[2] * toward[0] - axis[0] * toward[2], axis[0] * toward[1] - axis[1] * toward[0])
                    ends = [tuple(centre[i] + sign * radius * across[i] for i in range(3)) for sign in (-1, 1)]
                    edges.append(DrawingEdge(self.app, self, 'line', [reported(ends[0]), reported(ends[1])], [flat(ends[0]), flat(ends[1])], depth))
                    continue
                # ICurve.CircleParams: centre, axis, radius. A circle seen edge-on is still a circle curve (the view only draws it as a line).
                mode = self.app.circle_axis_mode
                reported_axis = {None: lambda: tuple(axis), 'zero': lambda: (0.0, 0.0, 0.0), 'scaled': lambda: tuple(3.0 * c for c in axis),
                                 'view': lambda: tuple(sum(axis[i] * columns[j][i] for i in range(3)) for j in range(3))}[mode]() if mode else None
                circle = tuple(reported(centre)) + (reported_axis if mode else direction(axis)) + (radius,)
                edges.append(DrawingEdge(self.app, self, 'circle', [reported(centre)], [flat(centre)], depth, circle))
        return edges


def _measure(entities):
    """The distance SolidWorks reports for the selected edges, in the view (metres). One line: its length. One circle: its diameter (the
    mock's single_circle_radius makes it the radius, as a template that defaults to radius dimensions would). Two circles: centre to centre
    (circle_tangent: the gap between the rims). A line and a circle: the line to the circle's centre (circle_tangent: to its rim)."""
    app = entities[0].app
    if len(entities) == 1 and entities[0].kind_of_edge == 'line':
        (ax, ay), (bx, by) = entities[0].flat_points
        return math.hypot(bx - ax, by - ay)
    if len(entities) == 1:
        radius = entities[0].circle[6]
        return radius if app.single_circle_radius else 2 * radius
    if all(e.kind_of_edge == 'circle' for e in entities):
        (ax, ay), (bx, by) = entities[0].flat_points[0], entities[1].flat_points[0]
        distance = math.hypot(bx - ax, by - ay)
        return distance - entities[0].circle[6] - entities[1].circle[6] if app.circle_tangent else distance
    line = next(e for e in entities if e.kind_of_edge == 'line')
    other = next(e for e in entities if e is not line)
    (ax, ay), (bx, by) = line.flat_points
    length = math.hypot(bx - ax, by - ay)
    px, py = other.flat_points[0]
    distance = abs((px - ax) * (by - ay) - (py - ay) * (bx - ax)) / length
    if other.kind_of_edge == 'circle':
        return distance - other.circle[6] if app.circle_tangent else distance
    return distance


class DrawingDocument(Document):
    def __init__(self, app):
        super().__init__(app)
        self.sheet = Sheet(app)
        self.views = [DrawingView(app, self, 'Sheet1', None, None, (0.0, 0.0))]
        self.bom_tables = []
        # The document's drawing standard and linear units, as the template has them (swDetailingDimensionStandard 13, swUnitsLinear 47).
        self.doc_prefs = {13: app.template_standard, 47: app.template_units}

    def GetCurrentSheet(self):
        self.app.record('GetCurrentSheet')
        return self.sheet

    def _add_view(self, orientation, position):
        name = 'Drawing View%d' % len(self.views)
        view = DrawingView(self.app, self, name, orientation, self.wire, position)
        self.views[-1].next_view = view
        self.views.append(view)
        return view

    @property
    def wire(self):
        return self.model_wire

    def CreateDrawViewFromModelView3(self, model_name, view_name, x, y, z):
        self.app.record('CreateDrawViewFromModelView3', pathlib.Path(model_name).name, view_name, x, y, z)
        stem = pathlib.Path(model_name).stem
        if not pathlib.Path(model_name).is_file() or stem not in self.app.opened:
            return None
        self.model_wire = self.app.drawing_models[stem]
        if view_name == '*Bottom' and self.app.base_view_upside_down:
            view_name = '*Top'        # SolidWorks' Top shows +Z pointing down: the L upside down
        if view_name == '*Isometric' and self.app.iso_axis_aligned:
            view_name = '*Front'      # SolidWorks gave a flat view where the isometric one was asked for
        return self._add_view(view_name, (x, y))

    def CreateUnfoldedViewAt3(self, x, y, z, not_aligned):
        self.app.record('CreateUnfoldedViewAt3', x, y, z, not_aligned)
        base = getattr(self.app, 'selected_view', None)
        if base is None:
            return None
        dx, dy = x - base.position[0], y - base.position[1]
        columns, vertical = base.columns, abs(dy) > abs(dx)
        # Third angle: the view below looks from below (toward the viewer is the base's -y), the view to the right from the right (+x), the view above
        # from above and the view to the left from the left; first angle is the other way round.
        axis, sign = (columns[1], -1 if dy < 0 else 1) if vertical else (columns[0], 1 if dx > 0 else -1)
        if self.app.first_angle:
            sign = -sign
        primary_side = dy > 0 if vertical else dx > 0     # the package places the Top view above and the Right view to the right first
        if self.app.projection_both_wrong or (self.app.projection_wrong_side and primary_side):
            axis = columns[0] if vertical else columns[1]    # a projection along the other axis
        elif self.app.projection_wrong_side and not primary_side:
            sign = -sign        # the opposite side of this template is a first-angle one: the viewer is on the other side
        toward = tuple(sign * c for c in axis)
        orientation = next(name for name, cols in VIEW_COLUMNS.items() if tuple(cols[2]) == toward)
        return self._add_view(orientation, (x, y))

    def CreateSectionViewAt5(self, x, y, z, label, options, excluded, depth):
        self.app.record('CreateSectionViewAt5', x, y, z, label, options, excluded, depth)
        if self.app.section_returns_nothing:
            return None
        base = next((v for v in self.views if v.name == getattr(self.app, 'active_view_name', None)), None)
        line = self.app.section_line
        if base is None or line is None or line not in [e for e, _ in getattr(self.app, 'selections', [])]:
            return None  # SolidWorks needs the line of the active view selected
        (x1, y1, _), (x2, y2, _) = line.line_ends_m
        vertical = abs(x1 - x2) <= 1e-9 and abs(y1 - y2) > 1e-9
        if not vertical and not (abs(y1 - y2) <= 1e-9 and abs(x1 - x2) > 1e-9):
            return None
        left, bottom, right, top = base.GetOutline()
        if (vertical and not (left < x1 < right and min(y1, y2) <= bottom and max(y1, y2) >= top)) \
                or (not vertical and not (bottom < y1 < top and min(x1, x2) <= left and max(x1, x2) >= right)):
            return None  # the line must cross the whole view
        columns = base.columns
        axis = columns[0] if vertical else columns[1]
        toward = tuple(axis)
        orientation = next(name for name, cols in VIEW_COLUMNS.items() if tuple(cols[2]) == toward)
        if self.app.section_wrong_axis:
            orientation = base.orientation
        view = self._add_view(orientation, (x, y))
        view.section_label = 'B' if self.app.section_label_wrong else label
        # The model coordinate the line cuts at (mm), along the axis the view's horizontal (or vertical) direction runs: undo the base transform.
        matrix = base.sheet_matrix().ArrayData if self.app.sheet_space_views else base.ModelToViewTransform.ArrayData
        sheet_point = (x1, (y1 + y2) / 2, matrix[11])
        local = [(sheet_point[j] - matrix[9 + j]) / matrix[12] for j in range(3)]
        model = [sum(local[j] * matrix[3 * i + j] for j in range(3)) for i in range(3)]
        index = next(i for i in range(3) if abs(axis[i]) > 0.5)
        view.section_cut = (index, model[index] * 1000)
        self.app.selections = []
        self.app.section_line = None
        return view

    def ActivateView(self, name):
        self.app.record('ActivateView', name)
        self.app.active_view_name = name  # on the application: a queried interface is a copy of this object
        return any(v.name == name for v in self.views)

    def GetFirstView(self):
        self.app.record('GetFirstView')
        return self.views[0]

    def AddDimension2(self, x, y, z):
        self.app.record('AddDimension2', x, y, z)
        entities = [e for e, _ in getattr(self.app, 'selections', [])]
        if not entities or any(not isinstance(e, (DrawingEdge, SilhouetteEdge)) for e in entities):
            return None
        view = entities[0].selected_in
        if view is None or view.name != getattr(self.app, 'active_view_name', None):
            return None
        if self.app.dimension_returns_nothing:
            return None
        display = self._attach(view, _measure(entities) + self.app.dimension_value_offset)
        if self.app.extra_drawing_dimension and not getattr(self, 'extra_added', False):
            self.extra_added = True
            self._attach(view, 0.123)
        return display

    def _attach(self, view, value):
        display = DrawingDisplayDimension(self.app, view, value, 'D%d@%s' % (sum(len(v.dimensions) for v in self.views) + 1, view.name))
        if view.dimensions:
            view.dimensions[-1].following = display
        view.dimensions.append(display)
        return display


class Application:
    def __init__(self, revision='26.5.0', bodies=()):
        self.calls = []
        self.dispatch_calls = []
        self.interface_queries = []
        self.revision, self.bodies = revision, bodies
        self.save_error = 0
        self.property_error = 0
        self.suppression_status = 2  # swSuppressionChangeOk
        self.mate_error = 1  # swAddMateError_NoError
        self.opened = {}
        self.saved_states = {}
        self.entity_owners = []
        # Round 19 (A11 and up) failure injection: a limit mate (Upper != Lower) returns error 0; SelectByID2 of a component's plane or
        # origin point works only with the full Name@Instance@Assembly; IFeature.SetSuppression2 returns False.
        self.limit_mate_error = self.reference_select_rejects_assembly_name = self.feature_suppression_fails = False
        # Round 19: SolidWorks measures a distance mate the other way round (the Flip argument undoes it).
        self.mate_distance_flipped = False
        # Round 19b (A20 to A26) failure injection: Solving put ignored (CompConfigProperties5 then, which can be ignored too); SetTransformAndSolve2
        # does not move the part; MakeVirtual2 and MakeVirtual do nothing; AddComponent5 ignores its configuration argument and the put of
        # ReferencedConfiguration is ignored; a component pattern call returns nothing (every FeatureLinearPattern3 / FeatureCircularPattern5),
        # the circular one wants the axis at mark 1 and the components at mark 4, the pattern feature data makes nothing; MirrorComponents3
        # refuses empty array arguments, does not save the mirrored part file, and has its orientation enum shifted by mirror_orientation_shift;
        # SetSystemValue3 for specific configurations changes nothing.
        self.solving_put_ignored = self.compconfig_ignored = self.set_transform_ignored = False
        self.make_virtual2_ignored = self.make_virtual_ignored = False
        self.add_component_ignores_config = self.referenced_configuration_put_ignored = False
        self.pattern_returns_nothing = self.pattern_wants_swapped_marks = self.pattern_data_nothing = False
        self.mirror_returns_nothing_for_empty_arrays = self.mirror_part_not_saved = False
        self.mirror_orientation_shift = 0
        # Round 28 (field 2026.11.26.2, SolidWorks 2023): EditUndo2 does not remove a MirrorComponents3 result (its components and MirrorCompFeat stay).
        self.mirror_undo_does_nothing = False
        self.mirror_undo_takes_other, self.undone_other = False, []
        # Round 25 (field 2026.11.25.3, SolidWorks 2023, A20b): where the orientation argument of MirrorComponents3 reaches SolidWorks. 'any' (default):
        # always; 'none': nowhere (the instance is turned by mirror_ignored_orientation, 0 = the half turn about Y that is right for A20a, whatever is passed, and the feature definition is ignored too);
        # 'int_array' (the array is VT_I2), 'variant_array' (VT_VARIANT), 'center_of_mass_off' (OrientAboutCenterOfMass False), 'definition' (only
        # IMirrorComponentFeatureData.ComponentOrientationsAlignToComponentOrigin set through ModifyDefinition turns it).
        self.mirror_orientation_works_with, self.mirror_ignored_orientation = 'any', 0
        # Round 25: ModifyDefinition of a MirrorCompFeat refuses a Long array (needs Integer) / raises (Automation error).
        self.mirror_definition_needs_integer = self.mirror_definition_raises = False
        # Round 26 (field, A20c): a new mirrored part is framed with a half turn about Z (the geometry turned with it; the part is symmetric about Z, so its box is unchanged).
        self.mirror_part_half_turn = False
        self.specific_configuration_ignored = False
        self.saved_parts, self.selected_component_mark = {}, 0
        self.saved_boxes = {}       # F10a: the box (metres, x y z low then high) of each saved part made from a sketch and an extrusion
        # Round 19c: titles of documents closed with unsaved changes; limit-mate read-back unavailable; the part a mirror writes is not
        # mirrored (a copy); a component pattern goes the other way (the first direction reversed, the circular one backwards).
        self.lost_changes, self.file_docs = [], []
        self.mate_variation_unreadable = self.mirror_part_unmirrored = self.pattern_reversed = False
        # Round 19c: SolidWorks reads Anti-Aligned / Aligned the other way round (a coincident mate turns the part over); an angle mate goes the
        # other way round the axis unless Flip is set; MirrorComponents3 returns the one new component, not an array of it.
        self.coincident_align_inverted = self.angle_mate_flipped = self.mirror_returns_single_object = False
        self.open_docs, self.selected_component = [], None
        # Round 6 failure injection: a tangent mate on the wrong side, no side at all, AddConfiguration
        # returning Nothing or not activating, CreateDisplayState failing, Visible ignored.
        self.tangent_inverted = self.tangent_stuck = False
        # Round 7: stale component objects after AddConfiguration; a suppression that needs a rebuild first.
        self.stale_components_after_add = self.suppress_needs_rebuild = False
        self.add_configuration_nothing = self.new_configuration_stays_inactive = False
        self.display_state_create_fails = self.visible_put_ignored = False
        self.reopen_states = None
        # Round 7 failure injection (drawing). first_angle: the view below the Top view is the Back (not
        # the Front) view; view_space_entities: visible entities report view coordinates; view_scale_wrong /
        # view_scale_stuck: a view that is not 1:1 and one whose scale cannot be set; circle_tangent: a line
        # and a circle are dimensioned to the circle's tangent; extra_drawing_dimension: a dimension that
        # is not the recipe's appears; select4_fails_for_views: Select4 returns False without selecting;
        # dxf_missing / dxf_empty: the DXF file is not written or has no data.
        self.first_angle = self.view_space_entities = self.view_scale_wrong = self.view_scale_stuck = False
        # The parts list of the drawings package (IView.InsertBomTable4, D19a): see InsertBomTable4 and BomTableAnnotation.
        self.bom_returns_nothing = self.bom_extra_row = self.bom_wrong_quantity = self.bom_no_header = False
        self.bom_part_name_suffix = self.bom_quantity_text = ''     # bom_quantity_text: what the first row's QTY. cell reads instead of its number ('1.5')
        # An assembly's drawing view (D19a): assembly_edges_part_space: the edge points of a component are its part's own coordinates, not the assembly's;
        # assembly_view_no_components: IView.GetVisibleComponents answers nothing.
        self.assembly_edges_part_space = self.assembly_view_no_components = False
        self.assembly_seating_rim_hidden = False
        # Round 36 (field, D19a): assembly_hidden_mode_refused (IView.SetDisplayMode3 answers False: the hidden seating rim stays hidden),
        # assembly_no_silhouette_edges (GetVisibleEntities2 answers Nothing for swViewEntityType_SilhouetteEdge), assembly_component_transform_unreadable
        # (IComponent2.Transform2 and GetTotalTransform raise), assembly_edge_filter (callable(component name, edge) -> keep it) to hide model edges.
        self.assembly_hidden_mode_refused = self.assembly_no_silhouette_edges = self.assembly_component_transform_unreadable = False
        self.assembly_edge_filter = None
        self.pdf_extra = ''        # text the PDF carries besides its own (a personal name, to test the privacy scan)
        self.name_opt_in = False        # final, per-run consent; unattended/default is Cancel
        self.assembly_view_name_form = ''        # how GetVisibleComponents writes Name2: see VisibleComponent
        self.edge_on_rims_as_lines = self.single_circle_radius = self.circle_tangent = self.extra_drawing_dimension = self.select4_fails_for_views = False
        self.dxf_missing = self.dxf_empty = self.no_visible_entities = self.dimension_returns_nothing = False
        self.dimension_value_offset = 0.0
        # circle_axis_mode: what ICurve.CircleParams reports as the axis: None (the model axis), 'zero', 'scaled' (not a unit vector), 'view' (rotated into
        # the view's space while the points stay model coordinates); edge_on_rims_as_lines: an outline circle seen edge-on is a line edge (the two
        # straight lines of its projection), not a circle curve.
        self.circle_axis_mode = None
        self.view_permuted_projection = False
        # The drawings package (FixtureDrawings). sheet_space_views: a view's ModelToViewTransform maps to sheet metres with its scale (the real one), and
        # its outline follows the model. template_*: what the default drawing template has (ISO 2, mm 0, A4 landscape 6). projection_wrong_side /
        # projection_both_wrong: the projected view on the first side (below, to the right) looks along the other axis / on neither side is right.
        # section_*: CreateSectionViewAt5 returns Nothing; makes a view along the wrong axis; reads back another label; the view has no section data;
        # the new section line is not left selected. title_block: 'shown' (its notes show the drawing's property values), 'unlinked', 'absent'.
        self.sheet_space_views, self.section_line = False, None
        self.view_local_transform = self.line_points_shifted = self.base_view_upside_down = False
        self.template_standard, self.template_units, self.template_paper = 2, 0, (6, 0.297, 0.210)
        self.projection_wrong_side = self.projection_both_wrong = False
        self.section_returns_nothing = self.section_wrong_axis = self.section_label_wrong = self.section_no_data = self.section_line_unselected = False
        self.title_block, self.title_property_unreadable = 'shown', False
        self.pdf_missing = self.pdf_empty = self.delete_selection_fails = self.iso_axis_aligned = False
        self.sheet_properties_unreadable = self.sheet_scale_ignored = self.paper_set_ignored = self.preference_set_ignored = False
        # Round 8 failure injection: corner relief needs SetBodyScope (and optionally ignores it); outside hems; a distance
        # mate rejects non-zero limits; ShowConfiguration2 is False for the active configuration; the variable fillet
        # data object disconnects at AccessSelections.
        self.corner_relief_needs_body_scope = self.corner_relief_scope_ignored = self.hem_outside_defect = False
        self.mate_variation_absolute = self.negative_limit_distance_ok = False
        self.mirror_only_form, self.mirror_forms_seen = None, []
        self.rebuild_returns_false = False
        # Round 20: A24: a child of a flexible instance takes its SetTransformAndSolve2 transform as a local one (the earlier model); a dragged
        # child's GetTotalTransform reads its local transform (the field's misreport; the box is right).
        self.flexible_child_takes_local = self.flexible_total_misreads = False
        # Round 22 (field 2026.11.24.6, SolidWorks 2023, A24): SetTransformAndSolve2 answers True for a child of a flexible instance and moves nothing, a
        # Transform2 put does not move it either (flexible_solve_ignored); a child's Transform2 reads its WORLD pose (child_transform2_world); the
        # assembly's drag operator exists (drag_operator_available) and moves it, unless it is made to ignore the drag (drag_operator_ignored) or to
        # answer False for a collision (drag_operator_collision).
        self.flexible_solve_ignored = self.child_transform2_world = False
        self.drag_operator_available = self.drag_operator_ignored = self.drag_operator_collision = False
        # Round 23 (field 2026.11.25.1, SolidWorks 2026, A24): IDragOperator.AddComponent answers False for a handle that did not come from the selection
        # manager (drag_operator_refuses_non_selected); SetTransformAndSolve2 on a child of a flexible instance answers True and every handle of it then reads
        # the pose the child has in its own subassembly (flexible_stas2_resets_child); deleting a top-level mate that moved a child puts the child back where
        # it was before the mate (mate_delete_snaps_back; the default keeps it where the mate solved it).
        self.drag_operator_refuses_non_selected = self.flexible_stas2_resets_child = self.mate_delete_snaps_back = False
        # (component_select_by_path_fails: SelectByID2 of a component path selects nothing, in every form the builder tries.)
        self.component_select_by_path_fails = False
        # Round 23: InsertAxis2 answers True and makes no axis (insert_axis_makes_nothing); DeleteSelection2 answers False and deletes nothing for a selected
        # feature of one of these kinds (delete_selection_fails_kinds, e.g. {'MateFeature'}).
        self.insert_axis_makes_nothing, self.delete_selection_fails_kinds = False, set()
        self.insert_part_rejects = False        # W05: InsertPart3 answers Nothing
        # (concentric_mate_moves_flexible_child: the field-expected behaviour of the temporary Concentric mate of A24 - a top-level Concentric mate between a
        # child face of a flexible instance and a top-level axis moves the child. Off by default: the earlier ladders' tests then reach the later rungs as before.)
        self.concentric_mate_moves_flexible_child = False
        # Round 22 (field 2026.11.24.6, SolidWorks 2023, A20): MirrorComponents3 makes the component and answers an empty Variant array, and
        # GetComponents answers an array whose lower bound is 1 (OneBasedArray).
        self.mirror_empty_variant_one_based = False
        # Round 22 (A05a): the error an edge Coincident mate with Align 1 answers (0 for none) and how many it has answered.
        self.edge_coincident_align1_error, self.edge_coincident_refusals = 0, 0
        # Round 20: A26: dimension handles go stale after a configuration switch (reads the last value written); a stale handle's write for this
        # configuration is lost; SetSystemValue3 for this configuration changes every configuration.
        self.stale_dimension_handles = self.stale_handle_writes_ignored = self.this_configuration_writes_all = False
        self.distance_mate_limits_error = self.show_configuration_false_when_active = False
        self.fillet_access_selections_disconnects = False
        # Round 11 failure injection (P04d/e): every variable-radius fillet call returns no feature; only the ones without the
        # UniformRadius flag do (the other half of the same switch); a constant fillet cannot be edited into a variable one.
        self.variable_fillet_calls_return_nothing = self.variable_fillet_call_needs_no_uniform = False
        self.fillet_edit_to_variable_fails = False
        # Round 13 failure injection (P04d/e): a variable fillet needs the edge AND its two end vertices selected (see variable_fillet_gate).
        self.variable_fillet_needs_vertices = False
        self.variable_fillet_vertex_marks = {1}
        # Round 14 failure injection (P04d/e): the one variable fillet route this kernel accepts (see variable_fillet_wanted); None = any.
        self.variable_fillet_wants = None
        # Round 13 (W01h): the variable-pitch sequence makes a feature only for this call order: None (any), 'segments-only' (the first region as a
        # plain segment), 'first-before-insert', or 'height-revolution-rebuild' (Helixdef HeightAndRevolution and a rebuild before End).
        self.variable_helix_needs_sequence = None
        # Round 9 failure injection (helix, W01): InsertHelix / InsertVariablePitchHelix create nothing; the plane is not
        # created; Select2 of a Helix or of the plane normal to it returns False but selects, or returns False and selects nothing;
        # which point selection types SolidWorks accepts; SelectByID2 returns False although it selects; the Pierce
        # relation raises; overrides of what the helix definition reads back; the Height a variable-pitch helix shows.
        self.helix_not_created = self.plane_not_created = self.variable_helix_refused = False
        self.select2_false_but_selects = self.select_by_id2_returns_false = self.pierce_fails = False
        self.select2_nothing_kinds = set()
        self.point_select_types = {'VERTEX', 'POINT', 'EXTSKETCHPOINT', 'DATUMPOINT'}
        self.helix_readback_overrides = {}
        # Round 10 (W01 field defects): the helix starts at (0, 0, r); the variable-pitch sequence makes a feature only for this Helixdef.
        self.helix_starts_at_6_oclock = False
        self.vertex_by_coordinates_picks_far_end = False
        self.helix_insert_record_refused = False
        self.variable_helix_needs_defined = None
        self.variable_height_shown = None
        self.pierced = False
        # Round 13: where a Pierce relation moves the circle centre (sketch coordinates, metres), and the helix edge length (metres).
        self.pierce_moves_circle = None
        self.helix_length = None
        self.sweep_circular_nothing = self.sweep_featuredata_nothing = False
        self.drawing_models = {}
        # Round 9 (probe mode): see record(). candidate_volume_extra maps a candidate to mm3 added to every mass-property read while it
        # runs; hem_grows_both_ways: a hem raises the hem-axis + extreme by thickness plus gap whichever Reverse value is used (field S04a/b/g).
        self.candidate_failures = {}
        self.candidate_volume_extra = {}
        self.current_candidate = lambda: ''
        self.hem_grows_both_ways = False
        # Round 10: True folds every hem to the opposite side of the one the model gives it.
        self.hem_side_flipped = False
        self.hem_recipes, self.current_identity = set(), lambda: ''
        self.selected_view = None
        self.dxf_version_at_save = None
        self.preferences = {78: 203, 306: 3, 0: 7}
        self.toggles = {10: False, 77: True, 329: True}
        # A real existing file, so tests cannot bypass the filesystem check.
        self.string_preferences = {8: __file__, 9: __file__, 10: __file__, 6: ''}
        # The default drawing template is a different file, which is how NewDocument knows to make a drawing.
        self.drawing_template = str(pathlib.Path(__file__).with_name('solidworks_signatures.py'))
        self.string_preferences[10] = self.drawing_template
        self.install_path = str(pathlib.Path(__file__).parent)
        self.language = 'english'
        # 2026.12.02.1 (a fresh SolidWorks 2026 with no template file anywhere): no_builtin_documents makes NewPart, NewAssembly and NewDocument with an
        # empty template answer Nothing; document_template is what GetDocumentTemplate(mode) answers ('' = nothing); new_part_raises makes NewPart raise.
        # shipped_part_names are files OpenDoc6 opens as a part that ships with SolidWorks (an origin, a plane and a boss), which the builder may turn
        # into a template: shipped_part_keeps_body (the boss cannot be deleted), delete_selection_fails (DeleteSelection2 answers False).
        self.preflight_calls = []
        self.no_builtin_documents = self.new_part_raises = False
        self.document_template = {}
        self.shipped_part_names = set()
        self.shipped_part_keeps_body = self.delete_selection_fails = False

    def record(self, name, *args):
        for position, group in ENUM_ARGUMENTS.get(name, {}).items():
            validate_enum(group, args[position])
        if name == 'SetUserPreferenceIntegerValue' and args[0] == 0:
            validate_enum('swDxfFormat_e', args[1])
        if name == 'SetUserPreferenceIntegerValue' and args[0] == 78 and args[1] not in (203, 214, 242):
            raise ValueError('unknown STEP application protocol')
        scope = getattr(self, 'scope', None)
        if scope is not None and scope.get('current_identity') == 'preflight':
            # 2026.12.02.1: the preflight before recipe 1 makes a throw-away part and closes it; those calls are kept apart, so the call sequence of a recipe is its own.
            self.preflight_calls.append((name,) + args)
            return
        self.calls.append((name,) + args)
        # Round 9 probe mode: per-candidate failure injection. candidate_failures maps a candidate name to {call name: error text};
        # the call raises while that candidate runs (current_candidate is bound to the builder's probe_candidate by prepare_topology).
        failing = self.candidate_failures.get(self.current_candidate(), {})
        if name in failing:
            raise RuntimeError(failing[name])

    def RevisionNumber(self):
        self.record('RevisionNumber')
        return self.revision

    def GetMathUtility(self):
        return MathUtility(self)

    def GetUserPreferenceToggle(self, key):
        self.record('GetUserPreferenceToggle', key)
        return self.toggles[key]

    def SetUserPreferenceToggle(self, key, value):
        self.record('SetUserPreferenceToggle', key, value)
        self.toggles[key] = bool(value)
        return None

    def GetUserPreferenceStringValue(self, key):
        self.record('GetUserPreferenceStringValue', key)
        return self.string_preferences.get(key, '')

    def GetUserPreferenceIntegerValue(self, key):
        self.record('GetUserPreferenceIntegerValue', key)
        return self.preferences[key]

    def SetUserPreferenceIntegerValue(self, key, value):
        self.record('SetUserPreferenceIntegerValue', key, value)
        self.preferences[key] = value
        return True

    def GetExecutablePath(self):
        return self.install_path

    def GetCurrentLanguage(self):
        return self.language

    def NewDocument(self, template, size, width, height):
        self.record('NewDocument', template, size, width, height)
        crash_on = getattr(self, 'crash_on', None)
        scope = getattr(self, 'scope', None)
        if crash_on and scope is not None and (scope['current_identity'], scope['probe_candidate'] or '-') == tuple(crash_on):
            # Round 12 crash guard: SolidWorks dies here. Nothing after this runs, no cleanup, no zip.
            raise ProcessDied('SolidWorks crashed in %s %s' % tuple(crash_on))
        if template == '' and self.no_builtin_documents:
            return None
        return self._new_document(template == self.drawing_template or (template == '' and size == 12))

    def _new_document(self, drawing):
        self.currentdoc = DrawingDocument(self) if drawing else Document(self)
        # Round 19: a second new document (a subassembly built while the top assembly is open) has its own title.
        if any(d.GetTitle() == 'mock-document' for d in self.open_docs):
            self.currentdoc.title = 'mock-document-%d' % (len(self.open_docs) + 2)
        self.open_docs.append(self.currentdoc)
        self.chamfer_model = None
        return self.currentdoc

    def NewPart(self):
        self.record('NewPart')
        if self.new_part_raises:
            raise RuntimeError('NewPart is not available')
        return None if self.no_builtin_documents else self._new_document(False)

    def NewAssembly(self):
        self.record('NewAssembly')
        return None if self.no_builtin_documents else self._new_document(False)

    def GetDocumentTemplate(self, mode, name, kind, width, height):
        self.record('GetDocumentTemplate', mode, name, kind, width, height)
        return self.document_template.get(mode, '')

    def OpenDoc6(self, path, typ, options, config, errors, warnings):
        self.record('OpenDoc6', pathlib.Path(path).name, typ, options, config)
        if not pathlib.Path(path).is_file():
            errors.value = 2
            return None
        if pathlib.Path(path).name in self.shipped_part_names:
            shipped = ShippedPart(self, path)
            self.file_docs.append(shipped)
            return shipped
        # Round 19c: a document that is already open is the one OpenDoc6 returns (SolidWorks does not read the file a second time).
        already = next((d for d in self.file_docs if d.GetTitle() == pathlib.Path(path).name), None)
        if already is not None:
            self.opened[pathlib.Path(path).stem] = already
            return already
        model = Document(self)
        model.title = pathlib.Path(path).name
        model.local_box = self.saved_boxes.get(pathlib.Path(path).name)
        model.read_only = bool(options & 2)      # swOpenDocOptions_ReadOnly
        self.file_docs.append(model)
        if str(path).endswith('.sldprt'):
            model.open_as_part(self.saved_parts.get(pathlib.Path(path).name))
        saved = self.saved_states.get(pathlib.Path(path).name)
        if saved is not None:
            # Reopening a saved assembly: its states come back as saved (or as a test altered them).
            saved = self.reopen_states(saved) if self.reopen_states else saved
            state = model.state
            state.configs, state.active = list(saved['configs']), saved['active']
            state.suppressed, state.visibility = dict(saved['suppressed']), dict(saved['visibility'])
            state.display_states, state.active_display = list(saved['display_states']), saved['active_display']
            for name in saved['components']:
                Component(self, name, None, state)
            model.saved_tree = saved.get('tree')
        self.opened[pathlib.Path(path).stem] = model
        return model

    def ActivateDoc3(self, title, visible, rebuild, errors):
        self.record('ActivateDoc3', title, visible, rebuild)
        wanted = next((d for d in self.open_docs if d.GetTitle() == title), None)
        if wanted is not None:
            self.currentdoc = wanted
        return self.currentdoc

    def CloseDoc(self, title):
        self.record('CloseDoc', title)
        for doc in self.open_docs + self.file_docs:
            if doc.GetTitle() == title:
                if doc in self.open_docs:
                    self.open_docs.remove(doc)
                else:
                    self.file_docs.remove(doc)
                # Round 19c: a document closed with changes that were not saved loses them (what is on disk is the last SaveAs); and its
                # components are gone: any call on one raises (Component.alive).
                if doc.state.dirty:
                    self.lost_changes.append(title)
                doc.state.closed = True
                break

    def CloseAllDocuments(self, include_unsaved):
        self.record('CloseAllDocuments', include_unsaved)
        for doc in list(self.open_docs) + list(self.file_docs):
            self.CloseDoc(doc.GetTitle())


class _ShippedFeature:
    def __init__(self, name, type_name, nxt=None):
        self.name, self.type_name, self.next, self.selected = name, type_name, nxt, False

    def GetTypeName2(self):
        return self.type_name

    def GetNextFeature(self):
        return self.next

    def Select2(self, append, mark):
        self.selected = True
        return True


class ShippedPart:
    """A part that ships with SolidWorks (a sample), opened read-only: the origin, a plane and a boss. The builder deletes the features after the
    origin and saves what is left as a template; the body goes with the boss."""

    def __init__(self, app, path):
        self.app, self.path = app, path
        self.title = pathlib.Path(path).name
        self.features = [_ShippedFeature('Origin', 'OriginProfileFeature'), _ShippedFeature('Plane1', 'RefPlane'), _ShippedFeature('Boss-Extrude1', 'Extrusion')]
        for here, after in zip(self.features, self.features[1:]):
            here.next = after
        self.state = types.SimpleNamespace(dirty=False, closed=False)
        self.Extension = types.SimpleNamespace(DeleteSelection2=self.DeleteSelection2, SaveAs=self.SaveAs)
        self.saved = []

    def GetTitle(self):
        return self.title

    def ClearSelection2(self, all_):
        for feature in self.features:
            feature.selected = False
        return True

    def FirstFeature(self):
        return self.features[0] if self.features else None

    def DeleteSelection2(self, options):
        self.app.calls.append(('DeleteSelection2', options))
        if self.app.delete_selection_fails:
            return False
        self._delete()
        return True

    def EditDelete(self):
        self.app.calls.append(('EditDelete',))
        self._delete()

    def _delete(self):
        for feature in [f for f in self.features if f.selected]:
            if feature.type_name == 'Extrusion' and self.app.shipped_part_keeps_body:
                continue
            self.features.remove(feature)

    def ForceRebuild3(self, top_only):
        return True

    def GetBodies2(self, kind, visible):
        return ('body',) if any(f.type_name == 'Extrusion' for f in self.features) else None

    def SaveAs(self, path, version, options, export, errors, warnings):
        self.app.calls.append(('SaveAs', pathlib.Path(path).name))
        pathlib.Path(path).write_text('template made from %s' % self.title)
        self.saved.append(str(path))
        return True


class ProcessDied(BaseException):
    """A simulated SolidWorks crash (app.crash_on = (recipe id, candidate or '-')): not an Exception, so no handler of the builder sees it."""


def prepare_topology(scope, app):
    """Seed selector topology identically for coverage and contract tests."""
    app.scope = scope
    # Topology fixtures come from the selector coordinates, never from names.
    edges, faces = [], []
    geometry = {}
    for design in scope['DESIGNS']:
        points = []
        rect = next((e for o in design['ops'] if o['kind'] == 'sketch' for e in o.get('entities', []) if e.get('type') == 'rect_2pt'), None)
        for op in design['ops']:
            if op['kind'] == 'sheetmetal' and op.get('action') == 'corner_round':
                for corner in op['app']['corners']:
                    p = scope['xyz'](corner)
                    if not any(e.point == p and e.tangent == (0, 0, 1) for e in edges):
                        edges.append(Edge(app, p, (0, 0, 1)))
            if op['kind'] == 'sheetmetal' and op.get('action') == 'flange' and rect:
                # A flange edge runs the whole side of the base flange's rectangle.
                for selector in op['app']['edges']:
                    q = selector['edge']; p = scope['xyz'](q['through']); n = scope['axis'](q['dir'])
                    k = n.index(1)
                    ends = []
                    for value in sorted((rect['p1'][k], rect['p2'][k])):
                        end = list(p); end[k] = value * .001; ends.append(tuple(end))
                    edges[:] = [e for e in edges if not (e.point == p and e.tangent == n)]
                    edges.append(Edge(app, p, n, ends))
            selectors = []
            def collect(value):
                if isinstance(value, dict):
                    if 'edge' in value or 'face' in value or isinstance(value.get('vertex'), list):
                        selectors.append(value)
                    for child in value.values(): collect(child)
                elif isinstance(value, list):
                    for child in value: collect(child)
            collect(op)
            points += [s['edge']['through'] for s in selectors if 'edge' in s and 'through' in s['edge']]
            points += [s['face']['contains'] for s in selectors if 'face' in s and 'contains' in s['face']]
            points += [s['vertex'] for s in selectors if isinstance(s.get('vertex'), list)]
            for selector in selectors:
                if isinstance(selector.get('vertex'), list):
                    # W03: a vertex is the end of an edge; the mock gives it one running toward -X from it (a block corner at its +X end).
                    p = scope['xyz'](selector['vertex'])
                    if not any(v.point == p for e in edges for v in e.vertices):
                        edges.append(Edge(app, (p[0] - .005, p[1], p[2]), (1, 0, 0), [(p[0] - .01, p[1], p[2]), p]))
                if 'edge' in selector and 'through' in selector['edge']:
                    q = selector['edge']; p = scope['xyz'](q['through'])
                    n = q.get('tangent') or scope['axis'](q['dir'])
                    if not any(e.point == p and e.tangent == n for e in edges):
                        edges.append(Edge(app, p, n))
                if 'face' in selector and 'contains' in selector['face']:
                    q = selector['face']; p = scope['xyz'](q['contains'])
                    n = scope['axis'](q['normal'])
                    if not any(f.point == p and f.Normal == n for f in faces):
                        faces.append(Face(app, p, n))
            # W04: a wrap onto a cylinder names its round face; the mock's face there is a Z-axis cylinder through the origin.
            for sub_op in [op] if op['kind'] == 'app_specific' and op.get('op') == 'wrap' else []:
                q = sub_op['params']['face']['face']
                if sub_op['params'].get('cylindrical'):
                    p = scope['xyz'](q['contains']); n = scope['axis'](q['normal'])
                    for face in faces:
                        if face.point == p and face.Normal == n:
                            face.cylinder = ((0.0, 0.0, 0.0), (0.0, 0.0, 1.0), math.hypot(p[0], p[1]))
        # A correct kernel's result: expect.json's values, the rest spanning the selectors.
        expect = design.get('expect') or {}
        low = [min([pt[i] for pt in points] + [0]) for i in range(3)]
        high = [max([pt[i] for pt in points] + [10]) for i in range(3)]
        size = expect.get('size')
        default_box = [[0, 0, 0], list(size)] if size else [[None]*3, [None]*3]
        bbox = [[(expect.get('bbox') or default_box)[side][i] for i in range(3)] for side in (0, 1)]
        # Round 9 (W01f, W01g): an entry with a size and a bbox of nulls (or one null side) is a correct kernel's box too.
        def side(axis_index, which):
            given, other = bbox[which][axis_index], bbox[1 - which][axis_index]
            if given is not None:
                return given
            if size and size[axis_index] is not None:
                extent = size[axis_index] * (-1 if which == 0 else 1)
                return other + extent if other is not None else extent / 2
            return (low if which == 0 else high)[axis_index]
        bbox = [[side(i, 0) for i in range(3)], [side(i, 1) for i in range(3)]]
        geometry[design['id']] = dict(volume=float(expect.get('volume', 1000.0)), bbox=bbox)
    # A tangent mate's cylinder (selector a): a Z-axis pin face of radius 2.5 mm through the origin.
    for design in scope['DESIGNS']:
        for op in design['ops']:
            constraint = op.get('constraint') or {}
            if constraint.get('type') == 'tangent':
                q = constraint['a']['face']; p = scope['xyz'](q['contains']); n = scope['axis'](q['normal'])
                for face in faces:
                    if face.point == p and face.Normal == n:
                        face.cylinder = ((0.0, 0.0, 0.0), (0.0, 0.0, 1.0), .0025)
    # Round 9 (probe mode): the edge at the other face of a flange top that a hem may be picked on, one sheet thickness from the recipe's.
    for design in scope['DESIGNS']:
        sheet = next((o['app'] for o in design['ops'] if o['kind'] == 'sheetmetal' and o.get('action') == 'base_flange'), None)
        for op in design['ops']:
            if op['kind'] == 'sheetmetal' and op.get('action') == 'hem' and sheet:
                query = op['app']['edge']['edge']
                hem_axis = {'X': 0, 'Y': 1, 'Z': 2}[op['app']['direction'][-1]]
                other = list(query['through'])
                other[hem_axis] -= sheet['thickness']
                p, n = scope['xyz'](other), scope['axis'](query['dir'])
                if not any(e.point == p and e.tangent == n for e in edges):
                    edges.append(Edge(app, p, n))
    app.current_candidate = lambda: scope.get('probe_candidate', '')
    app.current_identity = lambda: scope.get('current_identity')
    app.hem_recipes = {d['id'] for d in scope['DESIGNS'] if any(o['kind'] == 'sheetmetal' and o.get('action') == 'hem' for o in d['ops'])}
    app.bodies = [Body(edges, faces)]
    app.geometry = lambda: geometry.get(scope.get('current_identity'))
    # Round 7: the wire model of every model a drawing is of, from that recipe's own ops.
    designs = {d['id']: d for d in scope['DESIGNS']}
    # Only a model drawn from line sketches (the D04a L bracket) has a wire model; a drawing of another model is not scripted.
    app.drawing_models = {op['model']: part_wire(designs[op['model']]) for d in scope['DESIGNS']
                          for op in d['ops'] if op['kind'] == 'drawing' and op['model'] in designs
                          and any(e.get('type', 'line') == 'line' for o in designs[op['model']]['ops'] if o['kind'] == 'sketch' for e in o['entities'])}


def prepare_drawing_models(app, designs, ids):
    """The wire model of each part the drawings package draws (from that recipe's own ops), and sheet-space view transforms."""
    by_id = {d['id']: d for d in designs}
    app.drawing_models = {part: part_wire(by_id[part]) for part in ids}
    app.sheet_space_views = True


# Validate at dispatch entry, before legacy log normalization drops ByRef outputs
# or adds context such as a feature kind/configuration name.
def _interfaces(obj):
    override = obj.__dict__.get('_interface_override')
    if override: return override
    if isinstance(obj, Vertex): return ('IVertex', 'IEntity')
    if isinstance(obj, Face): return ('IFace2',)
    if isinstance(obj, Edge): return ('IEdge', 'IEntity')
    if isinstance(obj, Feature):
        if obj.kind == 'Mate': return ('IMate2',)
        if obj.kind == 'Line': return ('ISketchSegment', 'ISketchLine')
        if obj.kind == 'Circle': return ('ISketchSegment', 'ISketchArc')
        if obj.kind in ('Arc', 'CenterLine'): return ('ISketchSegment',)
        if obj.kind == 'Point': return ('ISketchPoint',)
        return ('IFeature',)
    return obj._interfaces


def _install_dispatch(cls, interfaces):
    cls._interfaces = interfaces
    # Include inherited API methods so calling an IFeature method on an edge or
    # sketch segment is rejected even though the original double shared a class.
    for name in set().union(*(set(METHODS.get(i, {})) for i in METHODS)):
        method = getattr(cls, name, None)
        if not callable(method): continue
        def dispatch(self, *args, _name=name, _method=method, **kwargs):
            if kwargs: raise AssertionError('COM dispatch requires positional arguments')
            owners = [i for i in _interfaces(self) if _name in METHODS.get(i, {})]
            # Indexed COM properties use PROPERTYGET, never a METHOD invocation.
            if not owners:
                raise AssertionError('%s.%s is not a documented method' % (_interfaces(self), _name))
            interface = owners[0]
            validate_call(interface, _name, args)
            app = self if isinstance(self, Application) else getattr(self, 'app', None)
            if app is not None:
                app.dispatch_calls.append((interface, _name, args, 'method'))
            result = _method(self, *args)
            if (interface, _name) in VOID_METHODS and result is not None:
                raise AssertionError('%s.%s must return no value' % (interface, _name))
            return result
        # Avoid wrapping an already validated inherited method twice.
        if name in cls.__dict__:
            setattr(cls, name, dispatch)


for _class, _owners in (
    (Application, ('ISldWorks',)), (Document, ('IModelDoc2',)),
    (Extension, ('IModelDocExtension',)), (SketchManager, ('ISketchManager',)),
    (FeatureManager, ('IFeatureManager',)), (MassProperty2, ('IMassProperty2',)),
    (Sketch, ('ISketch',)), (Feature, ('IFeature',)), (Face, ('IFace2', 'IEntity')),
    (Edge, ('IEdge', 'IEntity')), (Body, ('IBody2',)), (Vertex, ('IVertex',)),
    (MathUtility, ('IMathUtility',)), (MathPoint, ('IMathPoint',)),
    (DisplayDimension, ('IDisplayDimension',)), (Properties, ('ICustomPropertyManager',)),
    (Component, ('IComponent2',)), (SelectionManager, ('ISelectionMgr',)),
    (Curve, ('ICurve',)), (ReferenceCurve, ('IReferenceCurve',)), (EdgeFlangeFeatureData, ('IEdgeFlangeFeatureData',)),
    (SheetMetalFeatureData, ('ISheetMetalFeatureData',)),
    (BaseFlangeFeatureData, ('IBaseFlangeFeatureData',)),
    (SimpleFilletFeatureData2, ('ISimpleFilletFeatureData2',)),
    (CornerReliefFeatureData, ('ICornerReliefFeatureData',)), (EquationMgr, ('IEquationMgr',)),
    (Configuration, ('IConfiguration',)), (ConfigurationManager, ('IConfigurationManager',)),
    (Surface, ('ISurface',)), (HelixFeatureData, ('IHelixFeatureData',)),
    (DrawingDocument, ('IModelDoc2', 'IDrawingDoc')), (DrawingView, ('IView',)), (Sheet, ('ISheet',)),
    (SectionData, ('IDrSection',)), (TitleBlock, ('ITitleBlock',)), (Note, ('INote',)),
    (DrawingDisplayDimension, ('IDisplayDimension',)), (DrawingEdge, ('IEdge', 'IEntity')), (ViewCurve, ('ICurve',)),
    (BomTableAnnotation, ('IBomTableAnnotation',)), (TableAnnotation, ('ITableAnnotation',)),
    (PartDimension, ('IDimension',)), (DragOperator, ('IDragOperator',)),
):
    _install_dispatch(_class, _owners)


_ALL_PROPERTIES = set().union(*(set(members) for members in PROPERTIES.values()))


def _install_properties(cls, interfaces):
    cls._interfaces = interfaces
    original_init = cls.__init__
    def initialize(self, *args, **kwargs):
        depth = self.__dict__.get('_constructing', 0)
        object.__setattr__(self, '_constructing', depth + 1)
        try:
            original_init(self, *args, **kwargs)
        finally:
            object.__setattr__(self, '_constructing', depth)
    cls.__init__ = initialize

    def get(self, name):
        value = object.__getattribute__(self, name)
        if name in _ALL_PROPERTIES and not self.__dict__.get('_constructing', 0):
            owners = [i for i in _interfaces(self) if name in PROPERTIES.get(i, {})]
            if not owners: raise AssertionError('wrong interface for property ' + name)
            interface = owners[0]
            # Indexed access is validated by Summary/Extension.Invoke.
            if not PROPERTIES[interface][name][0]:
                validate_call(interface, name, (), 'get')
                app = self if isinstance(self, Application) else getattr(self, 'app', None)
                if app is not None: app.dispatch_calls.append((interface, name, (), 'get'))
        return value

    def put(self, name, value):
        if name in _ALL_PROPERTIES and not self.__dict__.get('_constructing', 0):
            owners = [i for i in _interfaces(self) if name in PROPERTIES.get(i, {})]
            if not owners: raise AssertionError('wrong interface for property ' + name)
            interface = owners[0]
            validate_call(interface, name, (value,), 'put')
            if (interface, name) in PROPERTY_ENUMS:
                validate_enum(PROPERTY_ENUMS[interface, name], value)
            app = self if isinstance(self, Application) else getattr(self, 'app', None)
            if app is not None: app.dispatch_calls.append((interface, name, (value,), 'put'))
        object.__setattr__(self, name, value)
    cls.__getattribute__, cls.__setattr__ = get, put


for _class, _owners in (
    (Application, ('ISldWorks',)), (Document, ('IModelDoc2',)),
    (Extension, ('IModelDocExtension',)), (SketchManager, ('ISketchManager',)),
    (FeatureManager, ('IFeatureManager',)), (MassProperty2, ('IMassProperty2',)),
    (Sketch, ('ISketch',)), (Feature, ('IFeature',)), (Face, ('IFace2', 'IEntity')),
    (Edge, ('IEdge', 'IEntity')), (Vertex, ('IVertex', 'IEntity')),
    (MathPoint, ('IMathPoint',)), (MathTransform, ('IMathTransform',)),
    (DimensionValue, ('IDimension',)), (Component, ('IComponent2',)),
    (SelectData, ('ISelectData',)), (SketchPoint, ('ISketchPoint',)),
    (CustomBendAllowance, ('ICustomBendAllowance',)), (SheetMetalFeatureData, ('ISheetMetalFeatureData',)),
    (EdgeFlangeFeatureData, ('IEdgeFlangeFeatureData',)),
    (BaseFlangeFeatureData, ('IBaseFlangeFeatureData',)),
    (SimpleFilletFeatureData2, ('ISimpleFilletFeatureData2',)),
    (SMCornerReliefData, ('ISMCornerReliefData',)), (CornerReliefFeatureData, ('ICornerReliefFeatureData',)),
    (EquationMgr, ('IEquationMgr',)),
    (Configuration, ('IConfiguration',)), (ConfigurationManager, ('IConfigurationManager',)),
    (Surface, ('ISurface',)), (HelixFeatureData, ('IHelixFeatureData',)), (DrawingView, ('IView',)), (ViewCurve, ('ICurve',)), (Sheet, ('ISheet',)),
    (CentrePoint, ('ISketchPoint', 'IFeature')), (SweepFeatureData, ('ISweepFeatureData',)),
    (LocalLinearPatternFeatureData, ('ILocalLinearPatternFeatureData',)), (DragOperator, ('IDragOperator',)),
    (MirrorComponentFeatureData, ('IMirrorComponentFeatureData',)),
    (BomTableAnnotation, ('IBomTableAnnotation',)), (TableAnnotation, ('ITableAnnotation',)),
):
    _install_properties(_class, _owners)


class Environment:
    """The Windows environment variables the builder reads (USERPROFILE, USERNAME, PUBLIC): a callable that stands in for the twin's
    environment_value(name) and for Environ$ in the VBA. Names are case-insensitive, as on Windows; an unset one reads as ''."""

    def __init__(self, **values):
        self.values = {name.upper(): value for name, value in values.items()}

    def __call__(self, name):
        return self.values.get(name.upper(), '').strip()
