"""Independent dispatch contract for the emitter's SolidWorks 2018+ API subset.

Source for each entry: official API Help, interface/member page:
https://help.solidworks.com/2024/english/api/sldworksapi/
SolidWorks.Interop.sldworks~SolidWorks.Interop.sldworks.<interface>~<member>.html
The audit and version decisions are in builders/solidworks-api-audit.md.
Types: B=Boolean, I=Long/Integer/Short, D=Double, S=String, O=COM object/
VARIANT (including Nothing/Empty), A=SAFEARRAY(double), L=ByRef Long,
R=ByRef Double.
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
        'GetMathUtility': '', 'OpenDoc6': 'SIISLL', 'ActivateDoc3': 'SBIL', 'CloseDoc': 'S',
    },
    'IModelDoc2': {
        'GetEquationMgr': '', 'FirstFeature': '', 'ClearSelection2': 'B', 'AddDimension2': 'DDD',
        'InsertFeatureShell': 'DB', 'InsertAxis2': 'B', 'FeatureByPositionReverse': 'I',
        'EditSketch': '', 'GraphicsRedraw2': '', 'GetConfigurationNames': '',
        'GetTitle': '', 'EditRebuild3': '',
        # Round 6: IModelDoc2.ShowConfiguration2(ConfigurationName) -> Boolean (activates a configuration).
        'ShowConfiguration2': 'S',
        # Round 4: IModelDoc2.InsertSketchForEdgeFlange (FlangeEdge, DAngle, FlipDir)
        # returns the sketch feature; EditUndo2 and InsertSheetMetalBreakCorner are Subs.
        'InsertSketchForEdgeFlange': 'ODB', 'EditUndo2': 'I', 'InsertSheetMetalBreakCorner': 'ID',
    },
    'IPartDoc': {'GetBodies2': 'IB'},
    'IAssemblyDoc': {'AddComponent5': 'SISBSDDD', 'AddMate5': 'IIBDDDDDDDDBBIL',
                     'FixComponent': '', 'UnfixComponent': '',
                     # Round 6: IAssemblyDoc.GetComponents(TopLevelOnly) -> array of IComponent2.
                     'GetComponents': 'B'},
    # Round 6. IConfigurationManager.AddConfiguration(Name, Comment, AlternateName, Options,
    # ParentConfigName, Description) -> IConfiguration (Options: swConfigurationOptions2_e flags;
    # the 2018 floor has this, AddConfiguration2 (with Rebuild) is 2024 only).
    'IConfigurationManager': {'AddConfiguration': 'SSSISS'},
    # IConfiguration.GetDisplayStates() -> array of names; CreateDisplayState / ApplyDisplayState(Name) -> Boolean.
    'IConfiguration': {'GetDisplayStates': '', 'CreateDisplayState': 'S', 'ApplyDisplayState': 'S'},
    'ISurface': {'IsCylinder': ''},
    'IDrawingDoc': {},  # No drawing calls emitted: drawing recipes fail preflight.
    'IModelDocExtension': {'SelectByRay': 'DDDDDDDIBII', 'MultiSelect2': 'OBO', 'SaveAs': 'SIIOLL',
                           'DeleteSelection2': 'I'},
    'ISketchManager': {'InsertSketch': 'B', 'Insert3DSketch': 'B',
        'CreateCornerRectangle': 'DDDDDD', 'CreateCircleByRadius': 'DDDD',
        'CreateLine': 'DDDDDD', 'CreateCenterLine': 'DDDDDD', 'CreatePoint': 'DDD',
        'Create3PointArc': 'DDDDDDDDD', 'SketchUseEdge3': 'BB'},
    'IFeatureManager': {
        'FeatureExtrusion3': 'BBBIIDDBBBBDDBBBBBBBIDB',
        'FeatureCut4': 'BBBIIDDBBBBDDBBBBBBBBBBIDBB',
        'FeatureRevolve2': 'BBBBBBIIDDBBDDIDDBBB',
        'FeatureFillet3': 'IDDDIIIOOOOOOO',
        'InsertFeatureChamfer': 'IIDDDDDD', 'InsertRefPlane': 'IDIDID',
        'HoleWizard5': 'IIISIDDD' + 'D'*12 + 'S' + 'B'*6,
        'FeatureLinearPattern3': 'IDIDBBSSBB', 'FeatureCircularPattern4': 'IDBSBBB',
        'InsertMirrorFeature': 'BBBB',
        'InsertProtrusionBlend2': 'BBB DIIDD BBB DDIBBBI'.replace(' ', ''),
        'InsertProtrusionSwept3': 'BBIBBIIBDDIIBBBDB',
        # Round 4 (sheet metal).
        # InsertSheetMetalBaseFlange2: Thickness, ThickenDir, Radius, ExtrudeDist1,
        # ExtrudeDist2, FlipExtruDir, EndCondition1, EndCondition2, DirToUse, PCBA,
        # UseDefaultRelief, ReliefType, ReliefWidth, ReliefDepth, ReliefRatio,
        # UseReliefRatio, Merge, UseFeatScope, UseAutoSelect (19).
        'InsertSheetMetalBaseFlange2': 'DBDDDBIIIOBIDDDBBBB',
        'CreateCustomBendAllowance': '', 'CreateDefinition': 'I', 'CreateFeature': 'O',
        # InsertSheetMetalHem2: Type, Position, Reverse, DLength, DGap, DAngle, DRad,
        # DMiterGap, PCBA, UseDefaultRelief, ReliefType, ReliefTearTypes,
        # UseReliefRatio, ReliefRatio, ReliefWidth, ReliefDepth (16).
        'InsertSheetMetalHem2': 'IIBDDDDDOBIIBDDD',
    },
    'IFeature': {'GetTypeName2': '', 'GetNextFeature': '', 'Select2': 'BI',
                 'GetDefinition': '', 'IsSuppressed2': 'IO',
                 # Round 5: IFeature.ModifyDefinition(Data, TopDoc, Component) -> Boolean;
                 # IFeature.GetFirstDisplayDimension -> IDisplayDimension (an extrusion's depth).
                 'ModifyDefinition': 'OOO', 'GetFirstDisplayDimension': ''},
    'IMate2': {},  # AddMate5 returns IMate2, not IFeature.
    'ISketch': {'GetSketchSegments': ''},  # In particular, there is NO ISketch.GetFeature.
    'ISketchLine': {'GetStartPoint2': '', 'GetEndPoint2': ''},
    'ISketchSegment': {'Select4': 'BO'}, 'ISketchPoint': {'Select4': 'BO'},
    'ISelectionMgr': {'CreateSelectData': '', 'GetSelectedObjectCount2': 'I'},
    'IMathUtility': {'CreatePoint': 'A', 'CreateTransform': 'A'},
    'IMathPoint': {'MultiplyTransform': 'O'},
    'IDisplayDimension': {'GetDimension2': 'I'}, 'IDimension': {},
    'ICustomPropertyManager': {'Delete2': 'S', 'Add3': 'SISI'},
    # Round 6: GetBox(IncludeRefPlanes, IncludeSketches) -> double[6] (assembly coordinates, metres);
    # IsSuppressed() -> Boolean; SetVisibility(State, Config_opt, Config_names) is a Sub.
    'IComponent2': {'Select4': 'BOB', 'GetModelDoc2': '', 'GetCorrespondingEntity': 'O',
                    'SetSuppression2': 'I', 'GetBox': 'BB', 'IsSuppressed': '', 'SetVisibility': 'IIO'},
    'IEntity': {'Select4': 'BO'},
    'IBody2': {'GetFaces': '', 'GetEdges': '', 'GetMassProperties': 'D', 'GetExtremePoint': 'DDDRRR'},
    'IEdgeFlangeFeatureData': {'AddEdges': 'OO'},
    'ISheetMetalFeatureData': {'GetCustomBendAllowance': '', 'AccessSelections': 'OO', 'ReleaseSelectionAccess': ''},
    # Round 5. IBaseFlangeFeatureData.Initialize(UseMaterialSheetMetalParameters,
    # OverrideDefaultBendAllowance, CustomBendAllowance, OverrideDefaultBendRelief,
    # ReliefType, UseReliefRatio, ReliefRatio, ReliefWidth, ReliefDepth) (9), Void.
    'IBaseFlangeFeatureData': {'Initialize': 'BBOBIBDDD'},
    # ISimpleFilletFeatureData2.Initialize(FilletType) -> Boolean; GetFilletItemAtIndex(Index);
    # SetRadius(FilletItem, Radius) is a Sub.
    'ISimpleFilletFeatureData2': {'Initialize': 'I', 'GetFilletItemAtIndex': 'I', 'SetRadius': 'OD', 'GetRadius': 'O'},
    # ICornerReliefFeatureData (2022+): Initialize(CornerType) -> Boolean;
    # CollectAllCorners(ReliefType, ByRef Corners) -> swCornerReliefError_e;
    # GetCornerAtIndex(CornerIndex, ByRef Corner) -> swCornerReliefError_e.
    'ICornerReliefFeatureData': {'Initialize': 'I', 'CollectAllCorners': 'IO', 'GetCornerAtIndex': 'IO'},
    # IEquationMgr.Add2(Index, Equation, Solve) -> index (-1 on failure).
    'IEquationMgr': {'Add2': 'ISB', 'GetCount': '', 'EvaluateAll': ''},
    'IChamferFeatureData2': {},
    'ICustomBendAllowance': {},
    # Round 6: IFace2.GetSurface() -> ISurface.
    'IFace2': {'GetClosestPointOn': 'DDD', 'GetSurface': ''},
    'IEdge': {'GetClosestPointOn': 'DDD', 'GetCurve': '', 'GetStartVertex': '', 'GetEndVertex': ''},
    'IVertex': {'GetPoint': ''}, 'ICurve': {'Evaluate2': 'DI'},
}
PROPERTIES = {
    'ISldWorks': {'Visible': ('', 'B')},
    'IModelDoc2': {'ShowFeatureErrorDialog': ('', 'B'), 'SketchManager': ('', None),
        'ConfigurationManager': ('', None),
        'FeatureManager': ('', None), 'Extension': ('', None), 'SelectionManager': ('', None),
        'SummaryInfo': ('I', 'IS')},
    'IPartDoc': {'MaterialPropertyValues': ('', 'A')},
    'ISketchManager': {'ActiveSketch': ('', None), 'AddToDB': ('', 'B')},
    'ISketch': {'ModelToSketchTransform': ('', None)},
    'ISketchSegment': {'ConstructionGeometry': ('', 'B')},
    'IModelDocExtension': {'CustomPropertyManager': ('S', None)},
    'ISelectData': {'Mark': ('', 'I')}, 'IFeature': {'Name': ('', None)},
    'IMathPoint': {'ArrayData': ('', 'A')}, 'IMathTransform': {'ArrayData': ('', 'A')},
    'IDimension': {'SystemValue': ('', 'D'), 'FullName': ('', None)},
    'IFace2': {'Normal': ('', None), 'MaterialPropertyValues': ('', 'A')},
    'IComponent2': {'Transform2': ('', 'O'), 'Visible': ('', 'I'), 'MaterialPropertyValues': ('', 'A'),
                    'Name2': ('', None)},
    # Round 6: IConfigurationManager.ActiveConfiguration, IConfiguration.Name, ISurface.CylinderParams
    # (origin xyz, axis xyz, radius) are read-only uses.
    'IConfigurationManager': {'ActiveConfiguration': ('', None)},
    'IConfiguration': {'Name': ('', None)},
    'ISurface': {'CylinderParams': ('', None)},
    'ISketchPoint': {'X': ('', 'D'), 'Y': ('', 'D')},
    'ICustomBendAllowance': {'Type': ('', 'I'), 'KFactor': ('', 'D')},
    'ISheetMetalFeatureData': {'Thickness': ('', 'D'), 'BendRadius': ('', 'D'), 'BendAllowanceType': ('', 'I'),
                               'KFactor': ('', 'D')},
    'IBaseFlangeFeatureData': {'Thickness': ('', 'D'), 'ReverseThickness': ('', 'B'), 'BendRadius': ('', 'D'),
                               'UseGaugeTable': ('', 'B')},
    # Variable-radius fillet through ISimpleFilletFeatureData2 (Type is read-only; Initialize sets it).
    'ISimpleFilletFeatureData2': {'Edges': ('', 'O'), 'DefaultRadius': ('', 'D'), 'FilletItemsCount': ('', None)},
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
VOID_METHODS = {('ISldWorks', 'SetUserPreferenceToggle'), ('ISldWorks', 'CloseDoc'),
    ('IModelDoc2', 'ClearSelection2'), ('IModelDoc2', 'InsertFeatureShell'),
    ('IModelDoc2', 'EditSketch'), ('IModelDoc2', 'GraphicsRedraw2'),
    ('ISketchManager', 'InsertSketch'), ('ISketchManager', 'Insert3DSketch'),
    ('IAssemblyDoc', 'FixComponent'), ('IAssemblyDoc', 'UnfixComponent'),
    ('IModelDoc2', 'EditUndo2'), ('IModelDoc2', 'InsertSheetMetalBreakCorner'),
    ('ISheetMetalFeatureData', 'ReleaseSelectionAccess'), ('IBaseFlangeFeatureData', 'Initialize'),
    ('ISimpleFilletFeatureData2', 'SetRadius'), ('IComponent2', 'SetVisibility')}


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
        elif typ == 'A': valid = getattr(value, 'kind', None) == 8197
        if not valid:
            raise TypeError('%s.%s argument %d requires %s, got %r' %
                            (interface, member, index + 1, typ, value))
