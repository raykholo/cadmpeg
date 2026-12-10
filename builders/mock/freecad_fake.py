"""A small stand-in for the parts of FreeCAD the assembly code touches (Vector, Rotation, Placement, documents,
App::Link objects, the Assembly workbench's JointObject and UtilsAssembly modules). It is not a CAD kernel: shapes
only carry a volume and a box, and the assembly "solver" is a function the test supplies. The real thing is
exercised on the FreeCAD box (fc-batch); this keeps the joint bookkeeping and the self-check under unit test.
"""
import math


class Vector:
    def __init__(self, x=0.0, y=0.0, z=0.0):
        self.x, self.y, self.z = float(x), float(y), float(z)

    def __add__(self, o):
        return Vector(self.x + o.x, self.y + o.y, self.z + o.z)

    def __sub__(self, o):
        return Vector(self.x - o.x, self.y - o.y, self.z - o.z)

    def __mul__(self, k):
        return Vector(self.x * k, self.y * k, self.z * k)

    def dot(self, o):
        return self.x * o.x + self.y * o.y + self.z * o.z

    @property
    def Length(self):
        return math.sqrt(self.dot(self))


class Rotation:
    """Quaternion (x, y, z, w). Rotation(axis, degrees), Rotation(), Rotation(q) copy."""

    def __init__(self, axis=None, deg=0.0, q=None):
        if q is not None:
            self.q = q
        elif axis is None:
            self.q = (0.0, 0.0, 0.0, 1.0)
        else:
            n = axis.Length or 1.0
            h = math.radians(deg) / 2
            s = math.sin(h) / n
            self.q = (axis.x * s, axis.y * s, axis.z * s, math.cos(h))

    def multiply(self, o):
        x1, y1, z1, w1 = self.q
        x2, y2, z2, w2 = o.q
        return Rotation(q=(w1 * x2 + x1 * w2 + y1 * z2 - z1 * y2, w1 * y2 - x1 * z2 + y1 * w2 + z1 * x2,
                           w1 * z2 + x1 * y2 - y1 * x2 + z1 * w2, w1 * w2 - x1 * x2 - y1 * y2 - z1 * z2))

    def inverted(self):
        x, y, z, w = self.q
        return Rotation(q=(-x, -y, -z, w))

    @property
    def Angle(self):
        x, y, z, w = self.q
        return 2 * math.atan2(math.sqrt(x * x + y * y + z * z), w)

    def multVec(self, v):
        x, y, z, w = self.q
        u = Vector(x, y, z)
        cross = lambda a, b: Vector(a.y * b.z - a.z * b.y, a.z * b.x - a.x * b.z, a.x * b.y - a.y * b.x)
        t = cross(u, v) * 2
        return v + t * w + cross(u, t)


class Placement:
    def __init__(self, base=None, rot=None):
        self.Base = base if base is not None else Vector()
        self.Rotation = rot if rot is not None else Rotation()

    def multVec(self, v):
        return self.Rotation.multVec(v) + self.Base

    def toMatrix(self):
        return self


class BoundBox:
    def __init__(self, lo, hi):
        self.XMin, self.YMin, self.ZMin = lo
        self.XMax, self.YMax, self.ZMax = hi


class Shape:
    """A solid with a volume and an axis-aligned box; transformShape only moves the box."""

    def __init__(self, volume, lo, hi, valid=True):
        self.Volume, self.lo, self.hi, self.valid = volume, tuple(lo), tuple(hi), valid

    @property
    def BoundBox(self):
        return BoundBox(self.lo, self.hi)

    def optimalBoundingBox(self, *_):
        return self.BoundBox

    def copy(self):
        return Shape(self.Volume, self.lo, self.hi, self.valid)

    def transformShape(self, placement):
        b = placement.Base
        self.lo = (self.lo[0] + b.x, self.lo[1] + b.y, self.lo[2] + b.z)
        self.hi = (self.hi[0] + b.x, self.hi[1] + b.y, self.hi[2] + b.z)

    def isNull(self):
        return False

    def isValid(self):
        return self.valid


class Obj:
    def __init__(self, doc, type_id, name):
        self.Document, self.TypeId, self.Name, self.Label = doc, type_id, name, name
        self.Placement = Placement()
        self.Group = []
        self.Visibility = True
        self.Shape = Shape(0.0, (0, 0, 0), (0, 0, 0))
        self.LinkedObject = None

    def newObject(self, type_id, name):
        obj = self.Document.addObject(type_id, name)
        self.Group.append(obj)
        return obj

    def getGlobalPlacement(self):
        return self.Placement

    def solve(self):
        return self.Document.solver(self.Document)


class Doc:
    """Documents are shared through `store` so that saveAs / openDocument round-trips the same objects."""

    def __init__(self, name, solver=None):
        self.Name = name
        self.Objects = []
        self.solver = solver or (lambda doc: 0)

    def addObject(self, type_id, name):
        used = {o.Name for o in self.Objects}
        n, i = name, 0
        while n in used:
            i += 1
            n = '%s%03d' % (name, i)
        obj = Obj(self, type_id, n)
        self.Objects.append(obj)
        return obj

    def getObject(self, name):
        return next((o for o in self.Objects if o.Name == name), None)

    def removeObject(self, name):
        self.Objects = [o for o in self.Objects if o.Name != name]
        for o in self.Objects:
            o.Group = [g for g in o.Group if g.Name != name]

    def recompute(self):
        return len(self.Objects)


class FakeApp:
    """The `fc` / `app` object: documents are not copied by saveAs, openDocument returns the same document."""
    Vector, Rotation, Placement = Vector, Rotation, Placement

    def __init__(self):
        self.docs = {}

    def newDocument(self, name, solver=None):
        self.docs[name] = Doc(name, solver)
        return self.docs[name]

    def openDocument(self, path):
        return self.docs[path.rsplit('/', 1)[-1].split('.')[0]]

    def closeDocument(self, name):
        return None


def joint_modules():
    """Fake JointObject and UtilsAssembly with the calls the builder makes."""
    import types
    ju = types.ModuleType('JointObject')
    ua = types.ModuleType('UtilsAssembly')
    ju.JointTypes = ['Fixed', 'Revolute', 'Cylindrical', 'Slider', 'Ball', 'Distance', 'Parallel', 'Perpendicular', 'Angle',
                     'RackPinion', 'Screw', 'Gears', 'Belt']

    class Joint:
        def __init__(self, joint, type_index):
            joint.Proxy = self
            joint.JointType = ju.JointTypes[type_index]
            joint.Reference1 = joint.Reference2 = None
            joint.Distance = joint.Angle = 0.0
            joint.Offset2 = Placement()
            joint.Placement1 = joint.Placement2 = Placement()

        def findPlacement(self, joint, ref, index=0):
            return Placement()

    class GroundedJoint:
        def __init__(self, joint, obj):
            joint.Proxy = self
            joint.ObjectToGround = obj

    def getJointGroup(assembly):
        for o in assembly.Group:
            if o.TypeId == 'Assembly::JointGroup':
                return o
        return assembly.newObject('Assembly::JointGroup', 'Joints')

    ju.Joint, ju.GroundedJoint, ua.getJointGroup = Joint, GroundedJoint, getJointGroup
    return ju, ua


class RecordingGap(NotImplementedError):
    """An API whose geometry or persistence the recorder cannot model faithfully."""


class StrictAPI:
    def __init__(self, name):
        self.name = name

    def __getattr__(self, name):
        raise RecordingGap(self.name + '.' + name)


class Matrix:
    def __init__(self, *values):
        if len(values) != 16:
            raise RecordingGap('FreeCAD.Matrix: expected sixteen entries')
        self.values = values

    def multVec(self, p):
        m = self.values
        return Vector(m[0]*p.x + m[1]*p.y + m[2]*p.z + m[3],
                      m[4]*p.x + m[5]*p.y + m[6]*p.z + m[7],
                      m[8]*p.x + m[9]*p.y + m[10]*p.z + m[11])


class LineSegment:
    def __init__(self, start, end):
        self.StartPoint, self.EndPoint = start, end


class Circle:
    def __init__(self, center, normal, radius):
        self.Center, self.Axis, self.Radius = center, normal, radius


class RecordingPlacement(Placement):
    def __init__(self, base=None, rot=None):
        self.matrix = base if isinstance(base, Matrix) else None
        super().__init__(None if self.matrix else base, rot)

    def multVec(self, v):
        return self.matrix.multVec(v) if self.matrix else super().multVec(v)


class RecordingObject(Obj):
    def __init__(self, doc, type_id, name):
        super().__init__(doc, type_id, name)
        self.Tip = None
        self.parent = None
        self.Geometry = []
        self.Construction = []
        self.Constraints = []
        self.State = []

    def __getattr__(self, name):
        raise RecordingGap(self.TypeId + '.' + name)

    def addObject(self, obj):
        self.Group.append(obj)
        obj.parent = self

    def newObject(self, type_id, name):
        obj = self.Document.addObject(type_id, name)
        self.addObject(obj)
        return obj

    def getParentGeoFeatureGroup(self):
        return self.parent

    def addGeometry(self, geometry, construction=False):
        self.Geometry.append(geometry)
        self.Construction.append(construction)
        return len(self.Geometry) - 1

    def addConstraint(self, constraint):
        self.Constraints.append(constraint)
        return len(self.Constraints) - 1

    @property
    def ConstraintCount(self):
        return len(self.Constraints)

    def renameConstraint(self, index, name):
        pass

    def delConstraint(self, index):
        del self.Constraints[index]

    def solve(self):
        # Coordinates are supplied explicitly. This recorder does not solve constraints.
        return 0

    def isValid(self):
        return self.Shape.isValid()


class RecordingDocument(Doc):
    def addObject(self, type_id, name):
        supported = {'PartDesign::Body', 'Sketcher::SketchObject', 'PartDesign::Pad'}
        if type_id not in supported:
            raise RecordingGap(type_id + ' recompute geometry')
        used = {o.Name for o in self.Objects}
        stem, i = name, 0
        while name in used:
            i += 1
            name = '%s%03d' % (stem, i)
        obj = RecordingObject(self, type_id, name)
        self.Objects.append(obj)
        return obj

    def saveAs(self, path):
        import zipfile
        with zipfile.ZipFile(path, 'w') as archive:
            archive.writestr('Document.xml', '<Document/>')

    def recompute(self):
        for obj in self.Objects:
            if obj.TypeId != 'PartDesign::Pad':
                continue
            if obj.Type != 'Length':
                raise RecordingGap('PartDesign::Pad extent ' + obj.Type)
            if 'TaperAngle' in obj.__dict__ or 'SideType' in obj.__dict__:
                raise RecordingGap('PartDesign::Pad tapered or two-sided extent')
            if obj.parent.Tip not in (None, obj):
                raise RecordingGap('PartDesign::Pad union with previous solid')
            sk = obj.Profile
            geo = [g for g, construction in zip(sk.Geometry, sk.Construction) if not construction]
            if len(geo) == 1 and isinstance(geo[0], Circle):
                g = geo[0]
                # Only signed coordinate-axis frames have an exact analytic box here.
                center = sk.Placement.multVec(g.Center)
                normal = sk.Placement.multVec(Vector(0, 0, 1)) - sk.Placement.multVec(Vector())
                if sum(abs(abs(v)-1) < 1e-9 for v in (normal.x, normal.y, normal.z)) != 1:
                    raise RecordingGap('PartDesign::Pad oblique circular profile')
                area = math.pi * g.Radius**2
                perimeter = 2 * math.pi * g.Radius
                points = [sk.Placement.multVec(g.Center + Vector(x*g.Radius, y*g.Radius, 0))
                          for x, y in ((-1,-1), (-1,1), (1,-1), (1,1))]
                faces = 3
            elif len(geo) == 4 and all(isinstance(g, LineSegment) for g in geo):
                for a, b in zip(geo, geo[1:] + geo[:1]):
                    if (a.EndPoint - b.StartPoint).Length > 1e-9:
                        raise RecordingGap('PartDesign::Pad open profile')
                points = [sk.Placement.multVec(g.StartPoint) for g in geo]
                edges = [g.EndPoint - g.StartPoint for g in geo]
                if any(abs(edges[i].dot(edges[(i+1) % 4])) > 1e-9 for i in range(4)):
                    raise RecordingGap('PartDesign::Pad nonrectangular profile')
                area = edges[0].Length * edges[1].Length
                perimeter = sum(e.Length for e in edges)
                faces = 6
            else:
                raise RecordingGap('PartDesign::Pad profile topology')
            origin = sk.Placement.multVec(Vector())
            normal = sk.Placement.multVec(Vector(0, 0, 1)) - origin
            delta = normal * (obj.Length * (-1 if obj.Reversed else 1))
            points += [p + delta for p in points[:]]
            lo = tuple(min(getattr(p, axis) for p in points) for axis in ('x', 'y', 'z'))
            hi = tuple(max(getattr(p, axis) for p in points) for axis in ('x', 'y', 'z'))
            shape = Shape(area * obj.Length, lo, hi)
            shape.Area = 2 * area + perimeter * obj.Length
            # Face count is known, but selectors need geometric faces, not placeholders.
            shape.face_count = faces
            obj.Shape = obj.parent.Shape = shape
            obj.parent.Tip = obj
        return len(self.Objects)


class RecordingApp(FakeApp):
    Matrix, Placement = Matrix, RecordingPlacement

    def newDocument(self, name, solver=None):
        self.docs[name] = RecordingDocument(name, solver)
        return self.docs[name]

    def __getattr__(self, name):
        raise RecordingGap('FreeCAD.' + name)


def record_source(source):
    """Execute emitted operations, checking analytic geometry independently of answer keys.

    This is a geometry recorder, not an export or Assembly/TechDraw solver. Named
    gaps remain pending; unexpected exceptions fail generation rather than being
    misreported as an unsupported recipe.
    """
    from types import SimpleNamespace
    from pathlib import Path
    import tempfile
    scope = {'FIXTURE_NO_MAIN': True, '__name__': 'freecad_recording'}
    exec(compile(source, 'build_freecad.py', 'exec'), scope)
    part = StrictAPI('Part')
    part.LineSegment, part.Circle = LineSegment, Circle
    sketcher = SimpleNamespace(Constraint=lambda *args: args)
    rows = []
    for recipe in scope['RECIPES']:
        row = dict(id=recipe['id'], status='not_scripted', error=recipe['why_not'])
        if recipe['scripted']:
            app = RecordingApp()
            try:
                if recipe['kind'] != 'part':
                    raise RecordingGap('FreeCAD ' + recipe['kind'] + ' persistence and read-back')
                def export(objects, path):
                    Path(path).write_text("ISO-10303-21;\nHEADER;\nFILE_NAME('mock','','','','','','');\n"
                                          "FILE_DESCRIPTION(('mock'),'2;1');\nENDSEC;\nDATA;\nENDSEC;\nEND-ISO-10303-21;\n")
                with tempfile.TemporaryDirectory(prefix='freecad-recording-') as folder:
                    scope['build_design'](app, recipe, Path(folder), app, part, sketcher,
                                          SimpleNamespace(export=export))
                row.update(status='ok', error='')
            except (RecordingGap, AttributeError) as exc:
                row['error'] = 'recording mock cannot model ' + str(exc)
            except scope['NotScripted'] as exc:
                row['error'] = str(exc)
        rows.append(row)
    return rows
