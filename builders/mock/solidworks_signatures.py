"""Independent dispatch contract for the emitter's SolidWorks 2018+ API subset.

Source for each entry: official API Help, interface/member page:
https://help.solidworks.com/2024/english/api/sldworksapi/
SolidWorks.Interop.sldworks~SolidWorks.Interop.sldworks.<interface>~<member>.html
The audit and version decisions are in builders/solidworks-api-audit.md.
Types: B=Boolean, I=Long/Integer/Short, D=Double, S=String, O=COM object/
VARIANT (including Nothing/Empty), A=SAFEARRAY(double), L=ByRef Long,
R=ByRef Double, Y=ByRef Boolean, T=ByRef String.
Round 4 (sheet metal) entries were also checked against the member lists of the
SolidWorks.Interop.sldworks 25.5.0 (SolidWorks 2017) and 32.1.0 (2024)
assemblies; every round-4 member exists in both.
Round 5 entries (base-flange feature data, variable fillet feature data, corner
relief, equations, ModifyDefinition) were read from the same two interop
assemblies (25.5.0 / 32.1.0; ICornerReliefFeatureData exists only in 32.1.0);
the doc source of each is in builders/solidworks-api-audit.md, "Round 5".
Round 6 entries (tangent mate, configurations, display states, saved-file read-back)
were read from the same two interop assemblies (25.5.0 / 32.1.0): IConfigurationManager.AddConfiguration,
IConfiguration.CreateDisplayState / ApplyDisplayState / GetDisplayStates, IComponent2.GetBox /
SetVisibility / IsSuppressed / Name2, IModelDoc2.ShowConfiguration2 / ConfigurationManager,
IAssemblyDoc.GetComponents, IFace2.GetSurface, ISurface.IsCylinder / CylinderParams all exist in
both; the doc source of each is in builders/solidworks-api-audit.md, "Round 6".
Round 7 entries (drawing D05a: IDrawingDoc, IView, ISheet, IDisplayDimension.GetNext3, ICurve.IsLine /
IsCircle / CircleParams, ISelectData.View, IModelDocExtension.SelectByID2, DXF version preferences) were read
from the same two interop assemblies; every member exists in both (2017 and 2024). The one 2024-only value
in the area, swDxfFormat_R2018, is not used (R2000 is). help.solidworks.com was not readable in round 7, so
the source of each is the interop dump named in builders/solidworks-api-audit.md, "Round 7".
Round 9 (helix and spiral, W01): IModelDoc2.InsertHelix, IFeatureManager.InsertVariablePitchHelix /
AddVariablePitchHelixFirstPitchAndDiameter / AddVariablePitchHelixSegment / EndVariablePitchHelix, IHelixFeatureData
(DefinedBy, Height, Pitch, Revolution, StartingAngle, ReverseDirection, Clockwise, Taper, TaperAngle, TaperOutward,
VariablePitch, PitchCount, GetRegionParameterAtIndex), IModelDoc2.SketchAddConstraints and ISketchArc.GetCenterPoint2
were read from the SolidWorks 2024 interop (swconst 32.1.0); see builders/solidworks-api-audit.md, "Round 9".
Property signatures include index arguments; puts append the assigned value.
This table is intentionally independent of the emitter and mock implementations.
"""
REVOLVE_PARAMETERS = (
    'SingleDir', 'IsSolid', 'IsThin', 'IsCut', 'ReverseDir',
    'BothDirectionUpToSameEntity', 'Dir1Type', 'Dir2Type', 'Dir1Angle',
    'Dir2Angle', 'OffsetReverse1', 'OffsetReverse2', 'OffsetDistance1',
    'OffsetDistance2', 'ThinType', 'ThinThickness1', 'ThinThickness2',
    'Merge', 'UseFeatScope', 'UseAutoSelect',
)
METHODS = {
    'ISldWorks': {
        'GetUserPreferenceToggle': 'I', 'SetUserPreferenceToggle': 'IB',
        'GetUserPreferenceStringValue': 'I', 'GetUserPreferenceIntegerValue': 'I',
        'SetUserPreferenceIntegerValue': 'II', 'GetExecutablePath': '',
        'GetCurrentLanguage': '', 'NewDocument': 'SIDD', 'RevisionNumber': '',
        # 2026.12.02.1: the built-in ways to a document when no template file exists, and the template the user's SolidWorks names.
        'NewPart': '', 'NewAssembly': '', 'GetDocumentTemplate': 'ISIDD',
        'GetMathUtility': '', 'OpenDoc6': 'SIISLL', 'ActivateDoc3': 'SBIL', 'CloseDoc': 'S',
        # Round 20: ISldWorks.CloseAllDocuments(IncludeUnsaved As Boolean) closes every open document (the zip retry, so no file is held open).
        'CloseAllDocuments': 'B',
    },
    'IModelDoc2': {
        'GetEquationMgr': '', 'FirstFeature': '', 'BlankSketch': '', 'ClearSelection2': 'B', 'AddDimension2': 'DDD',
        'InsertFeatureShell': 'DB', 'InsertAxis2': 'B', 'FeatureByPositionReverse': 'I',
        'EditSketch': '', 'GraphicsRedraw2': '', 'GetConfigurationNames': '',
        'GetTitle': '', 'EditRebuild3': '',
        # Round 19c: IModelDoc2.GetSaveFlag() -> Boolean (True while the document has changes that are not saved).
        'GetSaveFlag': '',
        # Round 13 (interop dump 32.1.0): ForceRebuild3(TopOnly) -> Boolean; the old FeatureFillet3(R1, Propagate, Ftyp, VarRadTyp, OverflowType,
        # NRadii, Radii, UseHelpPoint, UseTangentHoldLine) -> Int32.
        'ForceRebuild3': 'B', 'FeatureFillet3': 'DBIBIIOBB',
        # Round 6: IModelDoc2.ShowConfiguration2(ConfigurationName) -> Boolean (activates a configuration).
        'ShowConfiguration2': 'S',
        # Round 4: IModelDoc2.InsertSketchForEdgeFlange (FlangeEdge, DAngle, FlipDir)
        # returns the sketch feature; EditUndo2 and InsertSheetMetalBreakCorner are Subs.
        'InsertSketchForEdgeFlange': 'ODB', 'EditUndo2': 'I', 'InsertSheetMetalBreakCorner': 'ID',
        # Round 9: InsertHelix(Reversed, Clockwised, Tapered, Outward, Helixdef, Height, Pitch, Revolution, TaperAngle,
        # Startangle) is a Sub (metres and radians); SketchAddConstraints(IDString) is a Sub ("sgATPIERCE" = Pierce).
        'InsertHelix': 'BBBBIDDDDD', 'SketchAddConstraints': 'S',
    },
    # Round 9: ISketchArc.GetCenterPoint2() -> ISketchPoint (a circle is an ISketchArc).
    'ISketchArc': {'GetCenterPoint2': ''},
    # Round 9: IHelixFeatureData (IFeature.GetDefinition of a helix); the region at an index is read by reference.
    # Round 11 (interop dump 32.1.0): GetRegionParameterAtIndex(Index, RegionParameter) -> Double, SetRegionParameterAtIndex(Index, Parameter,
    # PitchValue) -> Int32 (swSetHelixRegionParameterStatus_e), InsertRecord(Index) -> Boolean, AddLastRecord(HelixPointValue) -> Boolean.
    'IHelixFeatureData': {'GetRegionParameterAtIndex': 'II', 'SetRegionParameterAtIndex': 'IID', 'InsertRecord': 'I', 'AddLastRecord': 'O'},
    # Round 20: IPartDoc.GetPartBox(VisibleOnly As Boolean) -> Variant (6 doubles, metres).
    # W05: IPartDoc.InsertPart3(FileName As String, Options As swInsertPartOptions_e, ConfigName As String) -> IFeature (the 2024 help page; Options is a bitmask).
    'IPartDoc': {'GetBodies2': 'IB', 'GetPartBox': 'B', 'InsertPart3': 'SIS'},
    'IAssemblyDoc': {'GetComponentByName': 'S', 'AddComponent5': 'SISBSDDD', 'AddMate5': 'IIBDDDDDDDDBBIL',
                     'FixComponent': '', 'UnfixComponent': '',
                     # Round 6: IAssemblyDoc.GetComponents(TopLevelOnly) -> array of IComponent2.
                     'GetComponents': 'B',
                     # Round 19b (interop 25.5.0 and 32.1.0): MirrorComponents3(MirrorPlane, ComponentsToInstance, ComponentOrientations,
                     # OrientAboutCenterOfMass, ComponentsToMirror, CreateDerivedConfigurations, MirroredComponentFilenames, NameModifierType,
                     # NameModifier, MirroredComponentFileLocation, ImportOptions, BreakLinks, PreserveZAxis, SyncFlexibleSubAssemblies) -> Object;
                     # CompConfigProperties5(Suppression, Solving, Visibility, UseNamedRefConfig, RefConfigName, ExcludeFromBOM, IsEnvelope) -> Boolean
                     # works on the selected components.
                     'MirrorComponents3': 'OOOBOBOISSIBBB', 'CompConfigProperties5': 'IIIBSBB',
                     # Round 22: IAssemblyDoc.GetDragOperator() -> IDragOperator (API Help, IAssemblyDoc.GetDragOperator).
                     'GetDragOperator': ''},
    # Round 22 (A24 on SolidWorks 2023): IDragOperator.AddComponent(Component As IComponent2, Rigid As Boolean) -> Boolean, BeginDrag() -> Boolean (true when
    # the drag started), Drag(Transform As IMathTransform) -> Boolean (false when the move cannot be done, a collision for one), EndDrag(). Read from the
    # API Help pages and the "Rotate Assembly Component on Axis Using IDragOperator::Drag Example" (help.solidworks.com 2012 to 2023).
    'IDragOperator': {'AddComponent': 'OB', 'BeginDrag': '', 'Drag': 'O', 'EndDrag': ''},
    # Round 6. IConfigurationManager.AddConfiguration(Name, Comment, AlternateName, Options,
    # ParentConfigName, Description) -> IConfiguration (Options: swConfigurationOptions2_e flags;
    # the 2018 floor has this, AddConfiguration2 (with Rebuild) is 2024 only).
    'IConfigurationManager': {'AddConfiguration': 'SSSISS'},
    # IConfiguration.GetDisplayStates() -> array of names; CreateDisplayState / ApplyDisplayState(Name) -> Boolean.
    'IConfiguration': {'GetDisplayStates': '', 'CreateDisplayState': 'S', 'ApplyDisplayState': 'S'},
    # Round 9: ISurface.IsPlane() -> Boolean; IEdge.GetTwoAdjacentFaces2() -> array of the two IFace2 beside the edge.
    'ISurface': {'IsCylinder': '', 'IsPlane': ''},
    # Round 7. IDrawingDoc.GetCurrentSheet() -> ISheet; CreateDrawViewFromModelView3(ModelName, ViewName, LocX,
    # LocY, LocZ) -> IView; CreateUnfoldedViewAt3(X, Y, Z, NotAligned) -> IView (the projected view of the
    # selected view); ActivateView(ViewName) -> Boolean; GetFirstView() -> IView (the sheet's own view first).
    # The drawings package (interop dumps 25.5.0 and 32.1.0: every member below exists in both; doc pages SolidWorks.Interop.sldworks~<interface>~<member>):
    # IDrawingDoc.CreateSectionViewAt5(X, Y, Z, SectionLabel, Options (swCreateSectionViewAtOptions_e flags), ExcludedComponents, SectionDepth) -> IView;
    # the view made from the line that is selected in the active view. ISheet.GetProperties2() -> double[8] (PaperSz, Templ, Scale1, Scale2, FirstAngle,
    # Width, Height, SameCustomPropAsSheetInDocProp); ISheet.SetProperties2 takes those 8 (PaperSz and Templ Integer, FirstAngle and Same Boolean).
    # ISheet.TitleBlock (a property) -> ITitleBlock; ITitleBlock.GetNotes() -> INote[]; INote.GetText() -> String. IView.GetSection() -> IDrSection;
    # IDrSection.GetLabel() -> String. IModelDocExtension.GetUserPreferenceInteger(UserPref, UserPrefOption) -> Integer, SetUserPreferenceInteger(UserPref,
    # UserPrefOption, Value) -> Boolean. ICustomPropertyManager.Get5(FieldName, UseCached, ByRef ValOut As String, ByRef ResolvedValOut As String,
    # ByRef WasResolved As Boolean) -> Integer (swCustomInfoGetResult_e: cached 0, not present 1, resolved 2); the three by-reference arguments are 'O' here.
    'IDrawingDoc': {'GetCurrentSheet': '', 'CreateDrawViewFromModelView3': 'SSDDD', 'CreateUnfoldedViewAt3': 'DDDB',
                    'ActivateView': 'S', 'GetFirstView': '', 'CreateSectionViewAt5': 'DDDSIOD'},
    # ISheet.SetScale(Numerator, Denominator, ScaleAnnoPosition, ScaleAnnoTextHeight) -> Boolean.
    'ISheet': {'SetScale': 'DDBB', 'GetProperties2': '', 'SetProperties2': 'IIDDBDDB'},
    'IDrSection': {'GetLabel': ''}, 'ITitleBlock': {'GetNotes': ''}, 'INote': {'GetText': ''},
    # IView.GetName2() -> String; GetVisibleEntities2(Component2, swViewEntityType_e) -> array of IEntity (IEdge for
    # swViewEntityType_Edge = 1); GetOutline() -> double[4] (sheet metres); SelectEntity(Entity, Append) -> Boolean;
    # GetFirstDisplayDimension5() -> IDisplayDimension; GetNextView() -> IView.
    # The parts list (D19a). IView.GetVisibleComponents() -> array of IComponent2; IView.InsertBomTable4(UseAnchorPoint, X, Y, AnchorType
    # (swBOMConfigurationAnchorType_e), BomType (swBomType_e), Configuration, TableTemplate, Hidden, IndentedNumberingType (swNumberingType_e),
    # DetailedCutList) -> IBomTableAnnotation (an ITableAnnotation: RowCount, ColumnCount, Text(Row, Col)). Written from memory of the API Help and
    # the interop (help.solidworks.com is not readable here); builders/solidworks-api-audit.md lists it as unverified.
    'IView': {'SetDisplayMode3': 'BIBB', 'GetName2': '', 'GetVisibleEntities2': 'OI', 'GetOutline': '', 'SelectEntity': 'OB',
              'GetFirstDisplayDimension5': '', 'GetNextView': '', 'GetSection': '',
              'GetVisibleComponents': '', 'InsertBomTable4': 'BDDIISSBIB'},
    # ISilhouetteEdge (swconst/interop): GetCurve, GetStartPoint and GetEndPoint (IMathPoint; ArrayData), GetFace, GetView, Select, Select2; no vertices.
    'ISilhouetteEdge': {'GetStartPoint': '', 'GetEndPoint': ''},
    'ITableAnnotation': {'Text': 'II'},
    'IModelDocExtension': {'SelectByRay': 'DDDDDDDIBII', 'MultiSelect2': 'OBO', 'SaveAs': 'SIIOLL',
                           'DeleteSelection2': 'I',
                           # Round 15: CreateMassProperty2() -> IMassProperty2 (interop 32.1.0: IModelDocExtension.CreateMassProperty2).
                           'CreateMassProperty2': '',
                           # Round 7: SelectByID2(Name, Type, X, Y, Z, Append, Mark, Callout, SelectOption) -> Boolean;
                           # a drawing view is selected with Type "DRAWINGVIEW" and its name.
                           'SelectByID2': 'SSDDDBIOI',
                           'GetUserPreferenceInteger': 'II', 'SetUserPreferenceInteger': 'III'},
    'ISketchManager': {'InsertSketch': 'B', 'Insert3DSketch': 'B',
        'CreateCornerRectangle': 'DDDDDD', 'CreateCircleByRadius': 'DDDD',
        'CreateLine': 'DDDDDD', 'CreateCenterLine': 'DDDDDD', 'CreatePoint': 'DDD',
        'Create3PointArc': 'DDDDDDDDD', 'SketchUseEdge3': 'BB'},
    'IFeatureManager': {
        'FeatureExtrusion3': 'BBBIIDDBBBBDDBBBBBBBIDB',
        'FeatureCut4': 'BBBIIDDBBBBDDBBBBBBBBBBIDBB',
        'FeatureRevolve2': 'BBBBBBIIDDBBDDIDDBBB',
        'FeatureFillet3': 'IDDDIIIOOOOOOO', 'FeatureFillet': 'IDIIOOO',
        'InsertFeatureChamfer': 'IIDDDDDD', 'InsertRefPlane': 'IDIDID',
        # W04: IFeatureManager.InsertWrapFeature2(Type As swWrapSketchType_e, Thickness, ReverseDir, Method As swWrapMethods_e, 5): five
        # arguments, in the order of a call verified live on SolidWorks 2025 (the help page's own text could not be read).
        'InsertWrapFeature2': 'IDBII',
        'HoleWizard5': 'IIISIDDD' + 'D'*12 + 'S' + 'B'*6,
        'FeatureLinearPattern3': 'IDIDBBSSBB', 'FeatureCircularPattern4': 'IDBSBBB',
        # Round 19b: FeatureCircularPattern5(Number, Spacing, FlipDirection, DName, GeometryPattern, EqualSpacing, VaryInstance,
        # SyncSubAssemblies, BDir2, BSymmetric, Number2, Spacing2, DName2, EqualSpacing2) (interop 25.5.0 and 32.1.0).
        'FeatureCircularPattern5': 'IDBSBBBBBBIDSB',
        'InsertMirrorFeature': 'BBBB',
        'InsertProtrusionBlend2': 'BBB DIIDD BBB DDIBBBI'.replace(' ', ''),
        'InsertProtrusionSwept3': 'BBIBBIIBDDIIBBBDB',
        # Round 13 (interop 32.1.0): InsertProtrusionSwept4 adds CircularProfile, CircularProfileDiameter and Direction after MergeSmoothFaces.
        'InsertProtrusionSwept4': 'BBIBBIIBDDIIBBBDBBDI',
        # Round 9. InsertVariablePitchHelix(Reversed, Clockwise, Helixdef, Startangle) -> Boolean;
        # AddVariablePitchHelixFirstPitchAndDiameter(FirstPitch, FirstDiameter) -> Boolean;
        # AddVariablePitchHelixSegment(Height, Diameter, Pitch) -> Boolean; EndVariablePitchHelix() -> IFeature.
        'InsertVariablePitchHelix': 'BBID', 'AddVariablePitchHelixFirstPitchAndDiameter': 'DD',
        'AddVariablePitchHelixSegment': 'DDD', 'EndVariablePitchHelix': '',
        # Round 4 (sheet metal).
        # InsertSheetMetalBaseFlange2: Thickness, ThickenDir, Radius, ExtrudeDist1,
        # ExtrudeDist2, FlipExtruDir, EndCondition1, EndCondition2, DirToUse, PCBA,
        # UseDefaultRelief, ReliefType, ReliefWidth, ReliefDepth, ReliefRatio,
        # UseReliefRatio, Merge, UseFeatScope, UseAutoSelect (19).
        'InsertSheetMetalBaseFlange2': 'DBDDDBIIIOBIDDDBBBB',
        # Round 23: the older InsertSheetMetalBaseFlange (obsolete, superseded by the 2 method) is the same list without Merge, UseFeatScope and UseAutoSelect (16).
        'InsertSheetMetalBaseFlange': 'DBDDDBIIIOBIDDDB',
        'CreateCustomBendAllowance': '', 'CreateDefinition': 'I', 'CreateFeature': 'O',
        # InsertSheetMetalHem2: Type, Position, Reverse, DLength, DGap, DAngle, DRad,
        # DMiterGap, PCBA, UseDefaultRelief, ReliefType, ReliefTearTypes,
        # UseReliefRatio, ReliefRatio, ReliefWidth, ReliefDepth (16).
        'InsertSheetMetalHem2': 'IIBDDDDDOBIIBDDD',
        # Round 21 (SolidWorks API Help, IFeatureManager.InsertSheetMetalEdgeFlange2, obsolete, since 2007): FlangeEdges, SketchFeats,
        # BooleanOptions (swInsertEdgeFlangeOptions_e), FlangeAngle, FlangeRadius, BendPosition (swFlangePositionTypes_e), FlangeOffsetDist,
        # ReliefType (swSheetMetalReliefTypes_e), FlangeReliefRatio, FlangeReliefWidth, FlangeReliefDepth, FlangeSharpType (swFlangeDimTypes_e),
        # CustomBendAllowance (13).
        'InsertSheetMetalEdgeFlange2': 'OOIDDIDIDDDIO',
    },
    'IFeature': {'GetFaces': '', 'GetTypeName2': '', 'GetNextFeature': '', 'Select2': 'BI', 'GetSpecificFeature2': '',
                 'GetDefinition': '', 'IsSuppressed2': 'IO',
                 # Round 5: IFeature.ModifyDefinition(Data, TopDoc, Component) -> Boolean;
                 # IFeature.GetFirstDisplayDimension -> IDisplayDimension (an extrusion's depth).
                 'ModifyDefinition': 'OOO', 'GetFirstDisplayDimension': '',
                 # Round 19: IFeature.SetSuppression2(SuppressionState, ConfigurationOption, ConfigurationNames) -> Boolean (a mate is
                 # suppressed with swSuppressFeature = 0), and GetFirstSubFeature / GetNextSubFeature walk the MateGroup's mates.
                 'SetSuppression2': 'IIO', 'GetFirstSubFeature': '', 'GetNextSubFeature': ''},
    # Round 25 (A20b): IMirrorComponentFeatureData, IFeature.GetDefinition of a MirrorCompFeat: AccessSelections(TopDoc, Component) -> Boolean and
    # ReleaseSelectionAccess() as for every feature data; the property ComponentOrientationsAlignToComponentOrigin (Object, get and put) is the array of
    # orientations of the components to instance (the 2024 Help's Mirror Components II example fills it with swMirrorComponentOrientation2_e values). The member
    # is listed in a third-party wrapper of the interop (rimptec JACOB listing of IMirrorComponentFeatureData); the Help page itself renders with script and
    # was not readable, so the element type is unconfirmed.
    'IMirrorComponentFeatureData': {'AccessSelections': 'OO', 'ReleaseSelectionAccess': ''},
    'IMate2': {},  # AddMate5 returns IMate2, not IFeature.
    'ISketch': {'GetSketchSegments': ''},  # In particular, there is NO ISketch.GetFeature.
    'ISketchLine': {'GetStartPoint2': '', 'GetEndPoint2': ''},
    'ISketchSegment': {'Select4': 'BO'}, 'ISketchPoint': {'Select4': 'BO'},
    'ISelectionMgr': {'CreateSelectData': '', 'GetSelectedObjectCount2': 'I', 'GetSelectedObjectType3': 'II', 'GetSelectedObjectMark': 'I',  # Round 13
                      # Round 23: ISelectionMgr.GetSelectedObjectsComponent4(AtIndex As Long, Mark As Long) -> IComponent2: the component the selected entity belongs
                      # to, as the TOP assembly sees it (API Help, ISelectionMgr.GetSelectedObjectsComponent4).
                      'GetSelectedObjectsComponent4': 'II'},
    'IMathUtility': {'CreatePoint': 'A', 'CreateTransform': 'A'},
    'IMathPoint': {'MultiplyTransform': 'O'},
    # Round 7: IDisplayDimension.GetNext3() -> the next display dimension of the view (Nothing at the end).
    'IDisplayDimension': {'GetDimension2': 'I', 'GetNext3': '', 'GetType': ''},
    # Round 19b: IDimension.SetSystemValue3(NewValue, WhichConfigurations, Config_names) -> Int32 (swSetValueReturnStatus_e).
    # Round 20: IDimension.GetSystemValue3(WhichConfigurations, Config_names) -> Variant (one value per configuration name).
    'IDimension': {'SetSystemValue3': 'DIO', 'GetSystemValue3': 'IO'},
    'ICustomPropertyManager': {'Delete2': 'S', 'Add3': 'SISI', 'Get5': 'SBOOO'},
    # Round 6: GetBox(IncludeRefPlanes, IncludeSketches) -> double[6] (assembly coordinates, metres);
    # IsSuppressed() -> Boolean; SetVisibility(State, Config_opt, Config_names) is a Sub.
    # Round 19 (A11 and up; interop 25.5.0 and 32.1.0): IComponent2.GetTotalTransform(IncludePresentationXform) -> IMathTransform in
    # top assembly space; GetChildren() -> the components of a subassembly.
    'IComponent2': {'Select4': 'BOB', 'GetModelDoc2': '', 'GetCorrespondingEntity': 'O',
                    'SetSuppression2': 'I', 'GetBox': 'BB', 'IsSuppressed': '', 'SetVisibility': 'IIO',
                    'GetTotalTransform': 'B', 'GetChildren': '',
                    # Round 19b (interop 25.5.0 and 32.1.0): SetTransformAndSolve2(Transform) -> Boolean; MakeVirtual2(AlsoChildVirtual) and
                    # MakeVirtual(); GetPathName(); IsPatternInstance() and IsMirrored() -> Boolean.
                    'SetTransformAndSolve2': 'O', 'MakeVirtual2': 'B', 'MakeVirtual': '', 'GetPathName': '',
                    'IsPatternInstance': '', 'IsMirrored': ''},
    'IEntity': {'Select4': 'BO'},
    'IMassProperty2': {'Recalculate': ''},  # Round 15
    # Round 20: IBody2.GetBodyBox() -> Variant (x low, y low, z low, x high, y high, z high; metres).
    'IBody2': {'Select2': 'BO', 'GetFaces': '', 'GetEdges': '', 'GetMassProperties': 'D', 'GetExtremePoint': 'DDDRRR', 'GetBodyBox': ''},
    # S02j: the flange's own bend allowance. IEdgeFlangeFeatureData.GetCustomBendAllowance() -> CustomBendAllowance and
    # SetCustomBendAllowance(CustomBendAllowance) -> Void exist in both interop assemblies (25.5.0 and 32.1.0).
    'IEdgeFlangeFeatureData': {'AddEdges': 'OO', 'SetCustomBendAllowance': 'O', 'GetCustomBendAllowance': ''},
    # Round 21: ISheetMetalFeatureData.SetCustomBendAllowance(CustomBendAllowance) -> Void puts the allowance back after GetCustomBendAllowance;
    # IBaseFlangeFeatureData.SetCustomBendAllowance is NOT in the Help's member list (only GetCustomBendAllowance, since 2022 FCS); the builder tries it
    # under a guard, and Err 438 on SolidWorks 2021 is what the Help predicts (round 23).
    # Round 23: GetUseGaugeTable(ByRef UseGaugeTable As Boolean, ByRef GaugeTableFile As String) and SetUseGaugeTable(UseGaugeTable, GaugeTableFile) ->
    # swSheetMetalModifierError_e (Help: ISheetMetalFeatureData members; the gauge table is a method pair there, not a property).
    'ISheetMetalFeatureData': {'GetCustomBendAllowance': '', 'SetCustomBendAllowance': 'O', 'AccessSelections': 'OO', 'ReleaseSelectionAccess': '',
                               'GetUseGaugeTable': 'YT', 'SetUseGaugeTable': 'BS'},
    # Round 5. IBaseFlangeFeatureData.Initialize(UseMaterialSheetMetalParameters,
    # OverrideDefaultBendAllowance, CustomBendAllowance, OverrideDefaultBendRelief,
    # ReliefType, UseReliefRatio, ReliefRatio, ReliefWidth, ReliefDepth) (9), Void.
    'IBaseFlangeFeatureData': {'Initialize': 'BBOBIBDDD', 'AccessSelections': 'OO', 'ReleaseSelectionAccess': '', 'SetCustomBendAllowance': 'O', 'GetCustomBendAllowance': ''},
    # ISimpleFilletFeatureData2.Initialize(FilletType) -> Boolean; GetFilletItemAtIndex(Index);
    # SetRadius(FilletItem, Radius) is a Sub.
    'ISimpleFilletFeatureData2': {'AccessSelections': 'OO', 'ReleaseSelectionAccess': '', 'Initialize': 'I', 'GetFilletItemAtIndex': 'I', 'SetRadius': 'OD', 'GetRadius': 'O'},
    # Round 15: CreateDefinition(swFmVarFillet) is IVariableFilletFeatureData2 (interop 32.1.0): SetRadius(Object FilletItem, Double) Sub, GetRadius(Object).
    'IVariableFilletFeatureData2': {'SetRadius': 'OD', 'GetRadius': 'O'},
    # ICornerReliefFeatureData (2022+): Initialize(CornerType) -> Boolean;
    # CollectAllCorners(ReliefType, ByRef Corners) -> swCornerReliefError_e;
    # GetCornerAtIndex(CornerIndex, ByRef Corner) -> swCornerReliefError_e.
    # Round 8 (interop 25.5.0 and 32.1.0): GetBodyScope() -> Object; SetBodyScope(SheetBody) -> Int32 (swCornerReliefError_e).
    'ICornerReliefFeatureData': {'Initialize': 'I', 'CollectAllCorners': 'IO', 'GetCornerAtIndex': 'IO', 'GetBodyScope': '', 'SetBodyScope': 'O'},
    # IEquationMgr.Add2(Index, Equation, Solve) -> index (-1 on failure).
    'IEquationMgr': {'Add2': 'ISB', 'GetCount': '', 'EvaluateAll': ''},
    'IChamferFeatureData2': {},
    'ICustomBendAllowance': {},
    # Round 6: IFace2.GetSurface() -> ISurface.
    'IFace2': {'GetBody': '', 'GetClosestPointOn': 'DDD', 'GetSurface': '', 'GetBox': ''},
    'IEdge': {'GetClosestPointOn': 'DDD', 'GetCurve': '', 'GetStartVertex': '', 'GetEndVertex': '', 'GetTwoAdjacentFaces2': ''},
    'IVertex': {'GetPoint': ''}, 'ICurve': {'Evaluate2': 'DI', 'IsLine': '', 'IsCircle': '', 'GetEndParams': 'OOOO', 'GetLength3': 'DD'},
    # Round 10: IFeature.GetSpecificFeature2 of a helix is its IReferenceCurve; GetFirstSegment is its first edge.
    'IReferenceCurve': {'GetFirstSegment': '', 'GetSegmentCount': '', 'GetNextSegment': ''},
}
PROPERTIES = {
    'ITableAnnotation': {'RowCount': ('', None), 'ColumnCount': ('', None)},
    'ISldWorks': {'Visible': ('', 'B')},
    'IModelDoc2': {'ShowFeatureErrorDialog': ('', 'B'), 'SketchManager': ('', None),
        'ConfigurationManager': ('', None),
        'FeatureManager': ('', None), 'Extension': ('', None), 'SelectionManager': ('', None),
        'SummaryInfo': ('I', 'IS')},
    'IPartDoc': {'MaterialPropertyValues': ('', 'A')},
    # Round 19c (interop 25.5.0 and 32.1.0): IMate2.MaximumVariation / MinimumVariation (Double; the limits of a limit distance or angle mate).
    'IMate2': {'Type': ('', None), 'Alignment': ('', None), 'MaximumVariation': ('', None), 'MinimumVariation': ('', None)},
    'ISketchManager': {'ActiveSketch': ('', None), 'AddToDB': ('', 'B')},
    'ISketch': {'ModelToSketchTransform': ('', None)},
    'ISketchSegment': {'ConstructionGeometry': ('', 'B')},
    'IModelDocExtension': {'CustomPropertyManager': ('S', None)},
    'ISheet': {'TitleBlock': ('', None)},
    # Round 7: ISelectData.View is the drawing view an edge is selected in.
    # W02 (EV-05 pairs): IFeature.Name is read-write ("Gets or sets the name of the feature"); the pairs name their block and seed features.
    'ISelectData': {'Mark': ('', 'I'), 'View': ('', 'O')}, 'IFeature': {'Name': ('', 'S')},
    'IMathPoint': {'ArrayData': ('', 'A')}, 'IMathTransform': {'ArrayData': ('', 'A')},
    'IDimension': {'SystemValue': ('', 'D'), 'FullName': ('', None)},
    'IFace2': {'Normal': ('', None), 'MaterialPropertyValues': ('', 'A')},
    # Round 22: IDragOperator.TransformType (0 translation, 1 axial rotation, 2 general) and DragMode (0 minimum move, 1 maximum move, 2 relaxation,
    # 3 no propagation) are Long properties; CollisionDetectionEnabled is a Boolean property (named by the field brief; its page was not readable, so the
    # builder puts it inside an error guard and logs the answer).
    'IDragOperator': {'TransformType': ('', 'I'), 'DragMode': ('', 'I'), 'CollisionDetectionEnabled': ('', 'B')},
    'IComponent2': {'Transform2': ('', 'O'), 'Visible': ('', 'I'), 'MaterialPropertyValues': ('', 'A'),
                    'Name2': ('', None),
                    # Round 19b: Solving (swComponentSolvingOption_e), ReferencedConfiguration (String), IsVirtual (read only).
                    'Solving': ('', 'I'), 'ReferencedConfiguration': ('', 'S'), 'IsVirtual': ('', None)},
    # Round 19b: ILocalLinearPatternFeatureData (CreateDefinition(swFmLocalLPattern), the 2024 interop).
    'IMirrorComponentFeatureData': {'ComponentOrientationsAlignToComponentOrigin': ('', 'O')},
    'ILocalLinearPatternFeatureData': {'SeedComponentArray': ('', 'O'), 'D1Axis': ('', 'O'), 'D1Spacing': ('', 'D'), 'D1TotalInstances': ('', 'I')},
    # Round 6: IConfigurationManager.ActiveConfiguration, IConfiguration.Name, ISurface.CylinderParams
    # (origin xyz, axis xyz, radius) are read-only uses.
    'IConfigurationManager': {'ActiveConfiguration': ('', None)},
    'IConfiguration': {'Name': ('', None)},
    'ISurface': {'CylinderParams': ('', None)},
    # Round 7: ICurve.CircleParams (centre xyz, axis xyz, radius; metres); IView.ModelToViewTransform (IMathTransform),
    # ScaleDecimal and UseSheetScale (0 = the view has its own scale).
    'ICurve': {'CircleParams': ('', None)},
    'IView': {'ModelToViewTransform': ('', None), 'ScaleDecimal': ('', 'D'), 'UseSheetScale': ('', 'I')},
    'ISketchPoint': {'X': ('', 'D'), 'Y': ('', 'D'), 'Z': ('', 'D')},
    # Round 13: ISweepFeatureData (CreateDefinition(swFmSweep)), interop 32.1.0.
    'ISweepFeatureData': {'TwistControlType': ('', 'I'), 'Merge': ('', 'B'), 'FeatureScope': ('', 'B'), 'AutoSelect': ('', 'B'),
                          'MergeSmoothFaces': ('', 'B')},
    # Round 9: IHelixFeatureData read-backs (metres, radians, revolutions).
    'IHelixFeatureData': {name: ('', typ) for name, typ in (
        ('DefinedBy', 'I'), ('Height', 'D'), ('Pitch', 'D'), ('Revolution', 'D'), ('StartingAngle', 'D'),
        ('ReverseDirection', 'B'), ('Clockwise', 'B'), ('Taper', 'B'), ('TaperAngle', 'D'), ('TaperOutward', 'B'),
        ('VariablePitch', 'B'), ('PitchCount', 'I'))},
    # Round 15: IMassProperty2 (interop 32.1.0): AccuracyLevel Int32 (swMassPropertyAccuracyLevel_e Lower 0, Medium 1, Higher 2),
    # UseSystemUnits and IncludeHiddenBodiesOrComponents Boolean, Volume Double (m3 with system units); Recalculate() -> Boolean.
    'IMassProperty2': {'AccuracyLevel': ('', 'I'), 'UseSystemUnits': ('', 'B'), 'IncludeHiddenBodiesOrComponents': ('', 'B'),
                       'Volume': ('', None)},
    'ICustomBendAllowance': {'Type': ('', 'I'), 'KFactor': ('', 'D')},
    'ISheetMetalFeatureData': {'Thickness': ('', 'D'), 'BendRadius': ('', 'D'), 'BendAllowanceType': ('', 'I'),
                               'KFactor': ('', 'D'), 'UseMaterialSheetMetalParameters': ('', 'B')},
    # Round 23: OverrideKFactor, KFactor, OverrideRadius and OverrideThickness are in the 2017 member list of IBaseFlangeFeatureData (the members
    # before the 2022 Initialize); UseGaugeTable is read from the 2024 Help.
    'IBaseFlangeFeatureData': {'Thickness': ('', 'D'), 'ReverseThickness': ('', 'B'), 'BendRadius': ('', 'D'),
                               'UseGaugeTable': ('', 'B'), 'ReverseDirection': ('', 'B'), 'OverrideKFactor': ('', 'B'), 'KFactor': ('', 'D'),
                               'OverrideRadius': ('', 'B'), 'OverrideThickness': ('', 'B')},
    # Variable-radius fillet through ISimpleFilletFeatureData2 (Type is read-only; Initialize sets it).
    'ISimpleFilletFeatureData2': {'Edges': ('', 'O'), 'DefaultRadius': ('', 'D'), 'FilletItemsCount': ('', None),
                                  'IsMultipleRadius': ('', 'B'), 'Type': ('', None)},
    'IVariableFilletFeatureData2': {'FilletEdgeCount': ('', None), 'DefaultRadius': ('', 'D')},
    # ISMCornerReliefData members (returned by CollectAllCorners / GetCornerAtIndex).
    'ISMCornerReliefData': {'ReliefType': ('', 'I'), 'SlotLength': ('', 'D'), 'SlotWidth': ('', 'D'),
                            'RatioToThickness': ('', 'B')},
    'ICornerReliefFeatureData': {'CornerCount': ('', None)},
    # Round 5: IEquationMgr.Value(Index) / .Equation(Index) are indexed reads.
    'IEquationMgr': {'Value': ('I', None), 'Equation': ('I', None)},
    'IEdgeFlangeFeatureData': {name: ('', typ) for name, typ in (
        ('BendAngle', 'D'), ('OffsetType', 'I'), ('OffsetDistance', 'D'), ('OffsetDimType', 'I'),
        ('PositionType', 'I'), ('UsePositionOffset', 'B'), ('UseDefaultBendAllowance', 'B'),
        ('UseDefaultBendRadius', 'B'), ('BendRadius', 'D'), ('UseDefaultBendRelief', 'B'),
        ('AutoReliefType', 'I'), ('UseReliefRatio', 'B'), ('ReliefRatio', 'D'), ('ReliefWidth', 'D'),
        ('ReliefDepth', 'D'), ('GapDistance', 'D'))},
}
VOID_METHODS = {('ISldWorks', 'SetUserPreferenceToggle'), ('ISldWorks', 'CloseDoc'), ('ISldWorks', 'CloseAllDocuments'),
    ('IModelDoc2', 'ClearSelection2'), ('IModelDoc2', 'InsertFeatureShell'),
    ('IModelDoc2', 'EditSketch'), ('IModelDoc2', 'GraphicsRedraw2'),
    ('IModelDoc2', 'InsertHelix'), ('IModelDoc2', 'SketchAddConstraints'),
    ('ISketchManager', 'InsertSketch'), ('ISketchManager', 'Insert3DSketch'),
    ('IAssemblyDoc', 'FixComponent'), ('IAssemblyDoc', 'UnfixComponent'), ('IDragOperator', 'EndDrag'),
    ('IModelDoc2', 'EditUndo2'), ('IModelDoc2', 'InsertSheetMetalBreakCorner'),
    ('ISheetMetalFeatureData', 'ReleaseSelectionAccess'), ('IBaseFlangeFeatureData', 'Initialize'), ('IBaseFlangeFeatureData', 'ReleaseSelectionAccess'),
    ('ISimpleFilletFeatureData2', 'SetRadius'), ('IVariableFilletFeatureData2', 'SetRadius'), ('ISimpleFilletFeatureData2', 'ReleaseSelectionAccess'), ('IComponent2', 'SetVisibility'), ('IEdgeFlangeFeatureData', 'SetCustomBendAllowance'),
    ('ISheetMetalFeatureData', 'SetCustomBendAllowance'), ('IBaseFlangeFeatureData', 'SetCustomBendAllowance'),
    # The drawings package: ISheet.SetProperties2 is a Sub (interop 25.5.0 and 32.1.0: return type void).
    ('ISheet', 'SetProperties2')}


def validate_call(interface, member, args, access='method'):
    if access == 'method':
        signature = METHODS.get(interface, {}).get(member)
    else:
        prop = PROPERTIES.get(interface, {}).get(member)
        signature = prop[0 if access == 'get' else 1] if prop else None
    if signature is None:
        raise AssertionError('%s.%s is not a documented %s' % (interface, member, access))
    if len(args) != len(signature):
        raise AssertionError('%s.%s requires %d arguments, got %d' %
                             (interface, member, len(signature), len(args)))
    for index, (typ, value) in enumerate(zip(signature, args)):
        valid = True
        if typ == 'B': valid = type(value) is bool
        elif typ == 'I': valid = type(value) is int
        elif typ == 'D': valid = type(value) in (float, int)
        elif typ == 'S': valid = isinstance(value, str)
        elif typ == 'L': valid = hasattr(value, 'value') and type(value.value) is int
        elif typ == 'R': valid = hasattr(value, 'value') and type(value.value) is float
        elif typ == 'Y': valid = hasattr(value, 'value') and type(value.value) is bool
        elif typ == 'T': valid = hasattr(value, 'value') and isinstance(value.value, str)
        elif typ == 'A': valid = getattr(value, 'kind', None) == 8197
        if not valid:
            raise TypeError('%s.%s argument %d requires %s, got %r' %
                            (interface, member, index + 1, typ, value))
