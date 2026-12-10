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
        if type_id.startswith('PartDesign::') and type_id != 'PartDesign::Body':
            self.Suppressed = False

    def newObject(self, type_id, name):
        obj = self.Document.addObject(type_id, name)
        self.Group.append(obj)
        if self.TypeId == 'PartDesign::Body' and type_id.startswith('PartDesign::'):
            self.Tip = obj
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
        for obj in self.Objects:
            if obj.TypeId == 'PartDesign::Fillet' and hasattr(obj, 'Base'):
                base, edges = obj.Base
                volume = base.Shape.Volume
                if not getattr(obj, 'Suppressed', False):
                    height = base.Shape.hi[2] - base.Shape.lo[2]
                    volume -= len(edges) * (1 - math.pi / 4) * obj.Radius ** 2 * height
                obj.Shape = Shape(volume, base.Shape.lo, base.Shape.hi)
        for obj in self.Objects:
            if obj.TypeId == 'PartDesign::Body' and hasattr(obj, 'Tip'):
                obj.Shape = obj.Tip.Shape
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
