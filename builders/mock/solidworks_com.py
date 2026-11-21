"""Recording COM double for the *specific* public API used by our emitter.

This checks dispatch signatures, selection marks, units and save ordering. It is
not a geometric kernel and cannot certify a feature's validity in SolidWorks.
"""
import pathlib
import sys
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
    'swUserPreferenceIntegerValue_e': {'swStepAP': 78, 'swRebuildErrorAction': 306},
    'swDocumentTypes_e': {'swDocPART': 1, 'swDocASSEMBLY': 2, 'swDocDRAWING': 3},
    'swBodyType_e': {'swSolidBody': 0},
    'swDwgPaperSizes_e': {'swDwgPaperAsize': 0},
    'swSaveAsVersion_e': {'swSaveAsCurrentVersion': 0},
    'swSaveAsOptions_e': {'swSaveAsOptions_Silent': 1},
    'swOpenDocOptions_e': {'swOpenDocOptions_Silent': 1},
    'swRebuildOnActivation_e': {'swUserDecision': 0, 'swDontRebuildActiveDoc': 1, 'swRebuildActiveDoc': 2},
    'swAddComponentConfigOptions_e': {'swAddComponentConfigOptions_CurrentSelectedConfig': 0},
    'swComponentSuppressionState_e': {'swComponentSuppressed': 0, 'swComponentResolved': 2},
    'swComponentVisibilityState_e': {'swComponentHidden': 0, 'swComponentVisible': 1},
    'swSelectType_e': {'swSelFACES': 2},
    'swSelectOption_e': {'swSelectOptionDefault': 0, 'swSelectOptionExtensive': 1},
    'swRefPlaneReferenceConstraints_e': {'swRefPlaneReferenceConstraint_Distance': 8},
    'swEndConditions_e': {'swEndCondBlind': 0, 'swEndCondThroughAll': 1, 'swEndCondMidPlane': 6},
    'swStartConditions_e': {'swStartSketchPlane': 0},
    'swFeatureFilletOptions_e': {'swFeatureFilletPropagate': 1, 'swFeatureFilletUniformRadius': 2,
        'swFeatureFilletVarRadiusType': 4, 'swFeatureFilletCornerType': 32,
        'swFeatureFilletAttachEdges': 64, 'swFeatureFilletKeepFeatures': 128},
    'swFeatureFilletType_e': {'swFeatureFilletType_Simple': 0, 'swFeatureFilletType_VariableRadius': 1},
    'swFilletOverFlowType_e': {'swFilletOverFlowType_Default': 0},
    'swFeatureFilletProfileType_e': {'swFeatureFilletCircular': 0},
    'swChamferType_e': {'swChamferAngleDistance': 1, 'swChamferDistanceDistance': 2},
    'swFeatureChamferOption_e': {'swFeatureChamferFlipDirection': 1, 'swFeatureChamferTangentPropagation': 4},
    'swWzdGeneralHoleTypes_e': {'swWzdCounterBore': 0, 'swWzdCounterSink': 1, 'swWzdHole': 2},
    'swWzdHoleStandards_e': {'swStandardISO': 8},
    'swWzdHoleStandardFastenerTypes_e': {'swStandardISOSocketHeadCap': 139,
        'swStandardISOSocketCTSKFlatHead': 140, 'swStandardISOScrewClearances': 144},
    'swMateType_e': {'swMateCOINCIDENT': 0, 'swMateCONCENTRIC': 1, 'swMateDISTANCE': 5, 'swMateANGLE': 6},
    'swMateAlign_e': {'swMateAlignALIGNED': 0, 'swMateAlignANTI_ALIGNED': 1, 'swMateAlignCLOSEST': 2},
    'swMateWidthOptions_e': {'swMateWidth_Centered': 0},
    'swSummInfoField_e': {'swSumInfoAuthor': 2, 'swSumInfoKeywords': 4, 'swSumInfoComment': 5},
    'swCustomInfoType_e': {'swCustomInfoText': 30},
    'swCustomPropertyAddOption_e': {'swCustomPropertyReplaceValue': 2},
    'swTangencyType_e': {'swTangencyNone': 0},
    'swTwistControlType_e': {'swTwistControlFollowPath': 0},
    'swGuideCurveInfluence_e': {'swGuideCurveInfluenceNextGuide': 0},
    # PathAlign values are documented inline on InsertProtrusionSwept3.
    'SweepPathAlign': {'None': 0, 'DirectionVector': 2, 'AllFaces': 3},
    'swThinWallType_e': {'swThinWallOneDirection': 0},
}
BITMASKS = {'swFeatureFilletOptions_e', 'swFeatureChamferOption_e', 'swRefPlaneReferenceConstraints_e'}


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
    'ActivateDoc3': {2: 'swRebuildOnActivation_e'},
    'SaveAs': {1: 'swSaveAsVersion_e', 2: 'swSaveAsOptions_e'},
    'AddComponent5': {1: 'swAddComponentConfigOptions_e'},
    'SetSuppression2': {1: 'swComponentSuppressionState_e'},
    'Visible': {1: 'swComponentVisibilityState_e'},
    'AddMate5': {0: 'swMateType_e', 1: 'swMateAlign_e', 13: 'swMateWidthOptions_e'},
    'GetBodies2': {0: 'swBodyType_e'},
    'SelectByRay': {7: 'swSelectType_e', 10: 'swSelectOption_e'},
    'InsertRefPlane': {0: 'swRefPlaneReferenceConstraints_e',
        2: 'swRefPlaneReferenceConstraints_e', 4: 'swRefPlaneReferenceConstraints_e'},
    'FeatureExtrusion3': {3: 'swEndConditions_e', 4: 'swEndConditions_e', 20: 'swStartConditions_e'},
    'FeatureCut4': {3: 'swEndConditions_e', 4: 'swEndConditions_e', 23: 'swStartConditions_e'},
    'FeatureRevolve2': {6: 'swEndConditions_e', 7: 'swEndConditions_e', 14: 'swThinWallType_e'},
    'FeatureFillet3': {0: 'swFeatureFilletOptions_e', 4: 'swFeatureFilletType_e',
        5: 'swFilletOverFlowType_e', 6: 'swFeatureFilletProfileType_e'},
    'HoleWizard5': {0: 'swWzdGeneralHoleTypes_e', 1: 'swWzdHoleStandards_e',
        2: 'swWzdHoleStandardFastenerTypes_e', 4: 'swEndConditions_e'},
    'InsertFeatureChamfer': {0: 'swFeatureChamferOption_e', 1: 'swChamferType_e'},
    'InsertProtrusionBlend2': {4: 'swTangencyType_e', 5: 'swTangencyType_e', 13: 'swThinWallType_e', 17: 'swGuideCurveInfluence_e'},
    'InsertProtrusionSwept3': {2: 'swTwistControlType_e', 5: 'swTangencyType_e',
        6: 'swTangencyType_e', 10: 'swThinWallType_e', 11: 'SweepPathAlign'},
    'SummaryInfo': {0: 'swSummInfoField_e'},
    'Add3': {2: 'swCustomInfoType_e', 4: 'swCustomPropertyAddOption_e'},
}


class Variant:
    def __init__(self, kind, value):
        self.kind, self.value = kind, value


def install_pywin32():
    """No pywin32 import is needed on the test host."""
    pythoncom = types.ModuleType('pythoncom')
    pythoncom.VT_BYREF, pythoncom.VT_I4 = 16384, 3
    pythoncom.IID_IDispatch = 'IDispatch'
    pythoncom.VT_ARRAY, pythoncom.VT_R8 = 8192, 5
    pythoncom.VT_DISPATCH = 9
    client = types.ModuleType('win32com.client')
    client.VARIANT = Variant
    client.Dispatch = lambda obj: obj
    parent = types.ModuleType('win32com')
    parent.client = client
    dynamic = types.ModuleType('win32com.client.dynamic')
    dynamic.Dispatch = lambda obj: obj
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
    names = ('IModelDoc2', 'IPartDoc', 'IAssemblyDoc', 'IEntity')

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
        if isinstance(owner, Document):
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
        self.ConstructionGeometry = False

    def GetTypeName2(self):
        return self.kind

    def GetNextFeature(self):
        return self.next

    def Select2(self, append, mark):
        self.app.record('Select2', self.kind, append, mark)
        if not append:
            self.app.selections = []
        self.app.selections = getattr(self.app, 'selections', []) + [(self, mark)]
        if hasattr(self, 'plane'):
            self.app.currentdoc.SketchManager.ActiveSketch.__dict__['plane'] = self.plane
        return True

    def Select4(self, append, data):
        self.app.record('Select4', self.kind, append, getattr(data, 'Mark', 0))
        if not append:
            self.app.selections = []
        self.app.selections = getattr(self.app, 'selections', []) + [(self, getattr(data, 'Mark', 0))]
        return True


class MathTransform:
    def __init__(self, app, values):
        self.app, self.ArrayData = app, values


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
        self.app, self.Mark = app, 0


class SelectionManager:
    def __init__(self, app):
        self.app = app

    def CreateSelectData(self):
        return SelectData(self.app)

    def GetSelectedObjectCount2(self, mark):
        selections = getattr(self.app, 'selections', [])
        return len([s for s in selections if mark == -1 or s[1] == mark])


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

    @property
    def ModelToSketchTransform(self):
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

    def Insert3DSketch(self, update):
        self.app.record('Insert3DSketch', update)
        self.app.currentdoc.latest = Feature(self.app, 'Sketch')

    def InsertSketch(self, update):
        self.app.record('InsertSketch', update)
        self.app.currentdoc.latest = Feature(self.app, 'Sketch')

    def CreateCornerRectangle(self, x1, y1, z1, x2, y2, z2):
        self.app.record('CreateCornerRectangle', x1, y1, z1, x2, y2, z2)
        return [Feature(self.app, 'Line') for _ in range(4)]

    def CreateCircleByRadius(self, x, y, z, radius):
        self.app.record('CreateCircleByRadius', x, y, z, radius)
        return Feature(self.app, 'Circle')

    def CreateLine(self, x1, y1, z1, x2, y2, z2):
        self.app.record('CreateLine', x1, y1, z1, x2, y2, z2)
        return Feature(self.app, 'Line')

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
        plane = self.app.currentdoc.SketchManager.ActiveSketch.plane
        if isinstance(plane, tuple):
            plane = plane[0]
        feature.plane = (plane, distance)
        self.app.currentdoc.latest = feature
        # InsertRefPlane returns IRefPlane, not IFeature.
        return types.SimpleNamespace()

    def FeatureExtrusion3(self, *args):
        return self.feature('FeatureExtrusion3', args, 23)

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
        return self.feature('FeatureFillet3', tuple(v.value if isinstance(v, Variant) else v for v in values), 14)

    def HoleWizard5(self, *args):
        return self.feature('HoleWizard5', args, 27)

    def FeatureLinearPattern3(self, *args):
        return self.feature('FeatureLinearPattern3', args, 10)

    def FeatureCircularPattern4(self, *args):
        return self.feature('FeatureCircularPattern4', args, 7)

    def InsertMirrorFeature(self, body, geometry, merge, knit):
        return self.feature('InsertMirrorFeature', (body, geometry, merge, knit), 4)

    def InsertFeatureChamfer(self, options, typ, distance, angle, distance2, vertex1, vertex2, vertex3):
        return self.feature('InsertFeatureChamfer', (options, typ, distance, angle, distance2, vertex1, vertex2, vertex3), 8)

    def InsertProtrusionBlend2(self, *args):
        return self.feature('InsertProtrusionBlend2', args, 18)

    def InsertProtrusionSwept3(self, *args):
        return self.feature('InsertProtrusionSwept3', args, 17)


class Summary(InterfaceDispatch):
    def __init__(self, app, owner):
        self.app, self.owner = app, owner

    def __setitem__(self, key, value):
        validate_call('IModelDoc2', 'SummaryInfo', (key, value), 'put')
        self.app.dispatch_calls.append(('IModelDoc2', 'SummaryInfo', (key, value), 'put'))
        self.app.record('SummaryInfo', key, value)

    def GetIDsOfNames(self, name):
        if name != 'SummaryInfo':
            raise AssertionError(name)
        return 42

    def Invoke(self, dispatch, lcid, flags, result, field, value):
        if (dispatch, lcid, flags, result) != (42, 0, 4, 0):
            raise AssertionError('expected indexed DISPATCH_PROPERTYPUT')
        self[field] = value


class Properties:
    def __init__(self, app, config):
        self.app, self.config = app, config

    def Delete2(self, name):
        self.app.record('Delete2', self.config, name)
        return 0

    def Add3(self, name, typ, value, options):
        self.app.record('Add3', self.config, name, typ, value, options)
        return self.app.property_error


class Extension:
    def __init__(self, app):
        self.app = app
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

    def SelectByRay(self, x, y, z, dx, dy, dz, radius, typ, append, mark, options):
        self.app.record('SelectByRay', x, y, z, dx, dy, dz, radius, typ, append, mark, options)
        return True

    def MultiSelect2(self, objects, append, data):
        if objects.kind != 8201:
            raise TypeError('MultiSelect2 requires a dispatch array')
        entities = objects.value
        if not append:
            self.app.selections = []
        self.app.selections = getattr(self.app, 'selections', []) + [(e, data.Mark) for e in entities]
        self.app.record('MultiSelect2', len(entities), append, data.Mark)
        return len(entities)


    def SaveAs(self, path, version, options, export, errors, warnings):
        self.app.record('SaveAs', pathlib.Path(path).name, version, options)
        errors.value = self.app.save_error
        pathlib.Path(path).write_text('recording fake CAD file', encoding='utf-8')
        return not bool(errors.value)


class DimensionValue:
    def __init__(self, app):
        self.app = app

    @property
    def SystemValue(self):
        return 0

    @SystemValue.setter
    def SystemValue(self, value):
        self.app.record('DimensionValue', value)


class DisplayDimension:
    def __init__(self, app):
        self.app = app

    def GetDimension2(self, index):
        return DimensionValue(self.app)


class Component:
    @property
    def MaterialPropertyValues(self):
        return self.material

    @MaterialPropertyValues.setter
    def MaterialPropertyValues(self, values):
        self.material = values.value if isinstance(values, Variant) else values
        self.app.record('MaterialPropertyValues', tuple(self.material))

    def __init__(self, app, name, model):
        self.app, self.name, self.model = app, name, model

    def Select4(self, append, data, popup):
        self.app.record('ComponentSelect4', self.name, append, getattr(data, 'Mark', 0), popup)
        return True

    def GetModelDoc2(self):
        self.app.record('GetModelDoc2', self.name)
        return self.model

    def GetCorrespondingEntity(self, entity):
        self.app.record('GetCorrespondingEntity', self.name, entity.kind)
        return entity

    @property
    def Transform2(self):
        return self.transform

    @Transform2.setter
    def Transform2(self, value):
        self.transform = value
        self.app.record('Transform2', self.name, tuple(value.ArrayData))

    @property
    def Visible(self):
        return 1

    @Visible.setter
    def Visible(self, value):
        self.app.record('Visible', self.name, value)

    def SetSuppression2(self, state):
        self.app.record('SetSuppression2', self.name, state)
        return self.app.suppression_error


class Document:
    @property
    def MaterialPropertyValues(self):
        return self.material

    @MaterialPropertyValues.setter
    def MaterialPropertyValues(self, values):
        self.material = values.value if isinstance(values, Variant) else values
        self.app.record('MaterialPropertyValues', tuple(self.material))

    def __init__(self, app):
        self.app = app
        self.ShowFeatureErrorDialog = True
        self.SketchManager = SketchManager(app)
        self.FeatureManager = FeatureManager(app)
        self.Extension = Extension(app)
        self.SummaryInfo = Summary(app, self)
        self._oleobj_ = self.SummaryInfo
        self.SelectionManager = SelectionManager(app)

    def AddComponent5(self, path, option, new_config, use_reference, config, x, y, z):
        name = pathlib.Path(path).stem
        self.app.record('AddComponent5', name, option, new_config, use_reference, config, x, y, z)
        return Component(self.app, name, self.app.opened[name])

    def FixComponent(self):
        self.app.record('FixComponent')

    def UnfixComponent(self):
        self.app.record('UnfixComponent')

    def AddMate5(self, typ, align, flip, distance, upper, lower, numerator, denominator, angle, angle_upper, angle_lower, positioning, rotation, width, errors):
        self.app.record('AddMate5', typ, align, flip, distance, upper, lower, numerator, denominator, angle, angle_upper, angle_lower, positioning, rotation, width)
        errors.value = self.app.mate_error
        return Feature(self.app, 'Mate')

    def FirstFeature(self):
        feature = None
        for plane in ('YZ', 'XZ', 'XY'):
            feature = Feature(self.app, 'RefPlane', feature)
            feature.plane = plane
        return feature

    def ClearSelection2(self, all):
        self.app.record('ClearSelection2', all)
        self.app.selections = []

    def AddDimension2(self, x, y, z):
        self.app.record('AddDimension2', x, y, z)
        if self.app.toggles[10]:
            raise RuntimeError('Input dimension value would open Modify dialog')
        return DisplayDimension(self.app)

    def GetBodies2(self, typ, visible):
        for body in self.app.bodies:
            body.app = self.app
        self.app.record('GetBodies2', typ, visible)
        return self.app.bodies

    def InsertFeatureShell(self, thickness, outward):
        self.app.record('InsertFeatureShell', thickness, outward)
        self.latest = Feature(self.app, 'Shell')

    def InsertAxis2(self, automatic):
        self.app.record('InsertAxis2', automatic)
        self.latest = Feature(self.app, 'RefAxis')
        return True

    def EditSketch(self):
        self.app.record('EditSketch')

    def FeatureByPositionReverse(self, index):
        if index != 0:
            raise AssertionError(index)
        return self.latest

    def GraphicsRedraw2(self):
        self.app.record('GraphicsRedraw2')

    def EditRebuild3(self):
        self.app.record('EditRebuild3')
        return True

    def GetConfigurationNames(self):
        return ('Default',)

    def GetTitle(self):
        return getattr(self, 'title', 'mock-document')


class Vertex(Feature):
    def __init__(self, app, point):
        super().__init__(app, 'Vertex')
        self.point = point

    def GetPoint(self):
        self.app.record('GetPoint', self.point)
        return self.point


class Edge(Feature):
    def __init__(self, app, point=(0, 0, 0), tangent=(1, 0, 0)):
        super().__init__(app, 'Edge')
        self.point, self.tangent = point, tangent
        self.vertices = [Vertex(app, tuple(point[i]+sign*tangent[i]*.005 for i in range(3))) for sign in (-1, 1)]

    def GetStartVertex(self):
        self.app.record('GetStartVertex')
        return self.vertices[0]

    def GetEndVertex(self):
        self.app.record('GetEndVertex')
        return self.vertices[1]

    def GetClosestPointOn(self, x, y, z):
        return tuple(self.point) + (0.0,)

    def GetCurve(self):
        return Curve(self.app, self.point, self.tangent)


class Curve:
    def __init__(self, app, point, tangent):
        self.app, self.point, self.tangent = app, point, tangent

    def Evaluate2(self, parameter, derivatives):
        return tuple(self.point) + tuple(self.tangent)


class Face(Feature):
    def __init__(self, app, point=(0, 0, 0), normal=(0, 0, 1)):
        super().__init__(app, 'Face')
        self.point, self.Normal = point, normal

    def GetClosestPointOn(self, x, y, z):
        return tuple(self.point) + (0, 0)


class Body:
    def __init__(self, edges=(), faces=()):
        self.edges, self.faces = edges, faces

    def GetEdges(self):
        return self.edges

    def GetFaces(self):
        return self.faces


class Application:
    def __init__(self, revision='26.5.0', bodies=()):
        self.calls = []
        self.dispatch_calls = []
        self.interface_queries = []
        self.revision, self.bodies = revision, bodies
        self.save_error = 0
        self.property_error = 0
        self.suppression_error = 0
        self.mate_error = 0
        self.opened = {}
        self.preferences = {78: 203, 306: 3}
        self.toggles = {10: False, 77: True, 329: True}
        # A real existing file, so tests cannot bypass the filesystem check.
        self.string_preferences = {8: __file__, 9: __file__, 10: __file__, 6: ''}
        self.install_path = str(pathlib.Path(__file__).parent)
        self.language = 'english'

    def record(self, name, *args):
        for position, group in ENUM_ARGUMENTS.get(name, {}).items():
            validate_enum(group, args[position])
        if name == 'SetUserPreferenceIntegerValue' and args[0] == 78 and args[1] not in (203, 214, 242):
            raise ValueError('unknown STEP application protocol')
        self.calls.append((name,) + args)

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
        self.currentdoc = Document(self)
        return self.currentdoc

    def OpenDoc6(self, path, typ, options, config, errors, warnings):
        self.record('OpenDoc6', pathlib.Path(path).name, typ, options, config)
        if not pathlib.Path(path).is_file():
            errors.value = 2
            return None
        model = Document(self)
        model.title = pathlib.Path(path).name
        self.opened[pathlib.Path(path).stem] = model
        return model

    def ActivateDoc3(self, title, visible, rebuild, errors):
        self.record('ActivateDoc3', title, visible, rebuild)
        return self.currentdoc

    def CloseDoc(self, title):
        self.record('CloseDoc', title)


def prepare_topology(scope, app):
    """Seed selector topology identically for coverage and contract tests."""
    # Topology fixtures come from the selector coordinates, never from names.
    edges, faces = [], []
    for design in scope['DESIGNS']:
        for op in design['ops']:
            selectors = []
            def collect(value):
                if isinstance(value, dict):
                    if 'edge' in value or 'face' in value:
                        selectors.append(value)
                    for child in value.values(): collect(child)
                elif isinstance(value, list):
                    for child in value: collect(child)
            collect(op)
            for selector in selectors:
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
    app.bodies = [Body(edges, faces)]


# Validate at dispatch entry, before legacy log normalization drops ByRef outputs
# or adds context such as a feature kind/configuration name.
def _interfaces(obj):
    override = obj.__dict__.get('_interface_override')
    if override: return override
    if isinstance(obj, Vertex): return ('IVertex', 'IEntity')
    if isinstance(obj, Face): return ('IFace2',)
    if isinstance(obj, Edge): return ('IEdge',)
    if isinstance(obj, Feature):
        if obj.kind == 'Mate': return ('IMate2',)
        if obj.kind in ('Line', 'Circle', 'Arc', 'CenterLine'): return ('ISketchSegment',)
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
    (FeatureManager, ('IFeatureManager',)),
    (Sketch, ('ISketch',)), (Feature, ('IFeature',)), (Face, ('IFace2', 'IEntity')),
    (Edge, ('IEdge', 'IEntity')), (Body, ('IBody2',)), (Vertex, ('IVertex',)),
    (MathUtility, ('IMathUtility',)), (MathPoint, ('IMathPoint',)),
    (DisplayDimension, ('IDisplayDimension',)), (Properties, ('ICustomPropertyManager',)),
    (Component, ('IComponent2',)), (SelectionManager, ('ISelectionMgr',)),
    (Curve, ('ICurve',)),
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
            app = self if isinstance(self, Application) else getattr(self, 'app', None)
            if app is not None: app.dispatch_calls.append((interface, name, (value,), 'put'))
        object.__setattr__(self, name, value)
    cls.__getattribute__, cls.__setattr__ = get, put


for _class, _owners in (
    (Application, ('ISldWorks',)), (Document, ('IModelDoc2',)),
    (Extension, ('IModelDocExtension',)), (SketchManager, ('ISketchManager',)),
    (FeatureManager, ('IFeatureManager',)),
    (Sketch, ('ISketch',)), (Feature, ('IFeature',)), (Face, ('IFace2', 'IEntity')),
    (Edge, ('IEdge', 'IEntity')), (Vertex, ('IVertex', 'IEntity')),
    (MathPoint, ('IMathPoint',)), (MathTransform, ('IMathTransform',)),
    (DimensionValue, ('IDimension',)), (Component, ('IComponent2',)),
    (SelectData, ('ISelectData',)),
):
    _install_properties(_class, _owners)
