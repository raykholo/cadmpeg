"""Recording COM double for the *specific* public API used by our emitter.

This checks dispatch signatures, selection marks, units and save ordering. It is
not a geometric kernel and cannot certify a feature's validity in SolidWorks.
"""
import pathlib
import sys
import types


class Variant:
    def __init__(self, kind, value):
        self.value = value


def install_pywin32():
    """No pywin32 import is needed on the test host."""
    pythoncom = types.ModuleType('pythoncom')
    pythoncom.VT_BYREF, pythoncom.VT_I4 = 16384, 3
    pythoncom.VT_ARRAY, pythoncom.VT_R8 = 8192, 5
    client = types.ModuleType('win32com.client')
    client.VARIANT = Variant
    parent = types.ModuleType('win32com')
    parent.client = client
    modules = {'pythoncom': pythoncom, 'win32com': parent, 'win32com.client': client}
    return modules


class Feature:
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
        if hasattr(self, 'plane'):
            self.app.currentdoc.SketchManager.ActiveSketch.ModelToSketchTransform = self.plane
        return True

    def Select4(self, append, data):
        self.app.record('Select4', self.kind, append, getattr(data, 'Mark', 0))
        return True


class MathPoint:
    def __init__(self, coordinates):
        self.ArrayData = coordinates

    def MultiplyTransform(self, transform):
        offset = 0
        if isinstance(transform, tuple):
            transform, offset = transform
        p = self.ArrayData
        coordinate = {'XY':2,'XZ':1,'YZ':0}[transform]
        p = tuple(v-offset if i == coordinate else v for i,v in enumerate(p))
        if transform == 'XZ':
            return MathPoint((p[0], p[2], -p[1]))
        if transform == 'YZ':
            return MathPoint((p[2], p[1], -p[0]))
        return self


class MathUtility:
    def CreateTransform(self, values):
        return types.SimpleNamespace(ArrayData=values.value if isinstance(values, Variant) else values)

    def CreatePoint(self, point):
        return MathPoint(point)


class Sketch:
    def __init__(self, app):
        self.app = app
        self.ModelToSketchTransform = 'XY'

    def GetFeature(self):
        return Feature(self.app, 'Sketch')


class SketchManager:
    def __init__(self, app):
        self.app = app
        self.ActiveSketch = Sketch(app)

    def Insert3DSketch(self, update):
        self.app.record('Insert3DSketch', update)

    def InsertSketch(self, update):
        self.app.record('InsertSketch', update)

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
        return Feature(self.app, 'CenterLine')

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
        plane = self.app.currentdoc.SketchManager.ActiveSketch.ModelToSketchTransform
        feature.plane = (plane, distance)
        self.app.currentdoc.latest = feature
        # InsertRefPlane returns IRefPlane, not IFeature.
        return types.SimpleNamespace()

    def FeatureExtrusion2(self, *args):
        return self.feature('FeatureExtrusion2', args, 23)

    def FeatureCut3(self, *args):
        return self.feature('FeatureCut3', args, 26)

    def FeatureRevolve2(self, *args):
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
        return self.feature('InsertProtrusionBlend2', args, 17)

    def InsertProtrusionSwept4(self, *args):
        return self.feature('InsertProtrusionSwept4', args, 19)


class Summary:
    def __init__(self, app):
        self.app = app

    def __setitem__(self, key, value):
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

    def SelectByRay(self, x, y, z, dx, dy, dz, radius, typ, append, mark, options):
        self.app.record('SelectByRay', x, y, z, dx, dy, dz, radius, typ, append, mark, options)
        return True

    def CustomPropertyManager(self, config):
        return Properties(self.app, config)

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
        self.SketchManager = SketchManager(app)
        self.FeatureManager = FeatureManager(app)
        self.Extension = Extension(app)
        self.SummaryInfo = Summary(app)
        self._oleobj_ = self.SummaryInfo
        self.SelectionManager = types.SimpleNamespace(CreateSelectData=lambda: types.SimpleNamespace(Mark=0))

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

    def AddDimension2(self, x, y, z):
        self.app.record('AddDimension2', x, y, z)
        return DisplayDimension(self.app)

    def GetBodies2(self, typ, visible):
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
        return self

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
        self.revision, self.bodies = revision, bodies
        self.save_error = 0
        self.property_error = 0
        self.suppression_error = 0
        self.mate_error = 0
        self.opened = {}
        self.preferences = {78: 203}

    def record(self, name, *args):
        self.calls.append((name,) + args)

    def RevisionNumber(self):
        self.record('RevisionNumber')
        return self.revision

    def GetMathUtility(self):
        return MathUtility()

    def GetUserPreferenceStringValue(self, key):
        self.record('GetUserPreferenceStringValue', key)
        return 'default-part-template'

    def GetUserPreferenceIntegerValue(self, key):
        self.record('GetUserPreferenceIntegerValue', key)
        return self.preferences[key]

    def SetUserPreferenceIntegerValue(self, key, value):
        self.record('SetUserPreferenceIntegerValue', key, value)
        self.preferences[key] = value
        return True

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
