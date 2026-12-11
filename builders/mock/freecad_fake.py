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

    @property
    def Solids(self):
        return [self] if self.Volume > 0 else []

    def copy(self):
        import copy
        return copy.deepcopy(self)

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


class RecordingGap(NotImplementedError):
    """An API whose geometry or persistence the recorder cannot model faithfully."""


class FilletShape(Shape):
    def __getattr__(self, name):
        if name in ('Edges', 'Faces'):
            raise RecordingGap('PartDesign::Fillet rounded topology: ' + name)
        raise AttributeError(name)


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
        if type_id == 'PartDesign::Pad':
            self.Type = 'Length'
            self.Reversed = False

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
        supported = {'PartDesign::Body', 'Sketcher::SketchObject', 'PartDesign::Pad', 'PartDesign::Fillet'}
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
            if obj.TypeId == 'PartDesign::Fillet':
                self.recompute_fillet(obj)
                continue
            if obj.TypeId != 'PartDesign::Pad':
                continue
            if obj.Type != 'Length':
                raise RecordingGap('PartDesign::Pad extent ' + obj.Type)
            if 'TaperAngle' in obj.__dict__ or 'SideType' in obj.__dict__:
                raise RecordingGap('PartDesign::Pad tapered or two-sided extent')
            if any(o.TypeId == 'PartDesign::Pad' and o is not obj
                   for o in obj.parent.Group):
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
            attach_topology(shape, geo, sk.Placement, delta)
            obj.Shape = obj.parent.Shape = shape
            obj.parent.Tip = obj
        return len(self.Objects)

    def recompute_fillet(self, obj):
        base, names = obj.Base
        shape = base.Shape
        if base.TypeId != 'PartDesign::Pad' or len(shape.Faces) != 6:
            raise RecordingGap('PartDesign::Fillet requires a rectangular box pad')
        box_volume = math.prod(shape.hi[i]-shape.lo[i] for i in range(3))
        if not math.isclose(shape.Volume, box_volume, rel_tol=1e-9):
            raise RecordingGap('PartDesign::Fillet requires an axis-aligned box')
        r = obj.Radius
        if not math.isfinite(r) or r <= 0 or not names or len(set(names)) != len(names):
            raise RecordingGap('PartDesign::Fillet radius or edge selection')
        selected = []
        for name in names:
            if not name.startswith('Edge') or not name[4:].isdigit() or not 1 <= int(name[4:]) <= len(shape.Edges):
                raise RecordingGap('PartDesign::Fillet edge name')
            edge = shape.Edges[int(name[4:])-1]
            direction = edge.Vertexes[1].Point - edge.Vertexes[0].Point
            components = [abs(getattr(direction, a)) for a in ('x', 'y', 'z')]
            axis = max(range(3), key=components.__getitem__)
            if any(v > 1e-9 for i, v in enumerate(components) if i != axis):
                raise RecordingGap('PartDesign::Fillet requires axis-aligned straight box edges')
            selected.append((axis, edge))
        axis = selected[0][0]
        if any(a != axis for a, e in selected):
            raise RecordingGap('PartDesign::Fillet intersecting edge blends')
        widths = [shape.hi[i]-shape.lo[i] for i in range(3) if i != axis]
        if 2*r >= min(widths):
            raise RecordingGap('PartDesign::Fillet overlapping or oversized radius')
        # Each independent convex corner removes a square minus a quarter disk.
        length = sum(e.Length for a, e in selected)
        loss = (1-math.pi/4)*r*r
        result = FilletShape(shape.Volume-loss*length, shape.lo, shape.hi)
        result.Area = shape.Area + (math.pi/2-2)*r*length - 2*loss*len(selected)
        # Subsequent topology operations must refuse until rounded topology is modeled.
        obj.Shape = shape.copy() if obj.Suppressed else result
        obj.parent.Shape, obj.parent.Tip = obj.Shape, obj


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
    import sys
    import types
    from unittest.mock import patch
    scope = {'FIXTURE_NO_MAIN': True, '__name__': 'freecad_recording'}
    exec(compile(source, 'build_freecad.py', 'exec'), scope)
    part = StrictAPI('Part')
    part.LineSegment, part.Circle, part.Vertex = LineSegment, Circle, Vertex
    sketcher = SimpleNamespace(Constraint=lambda *args: args)
    # Keep results independent of add-ons installed on the recording machine.
    modules = {}
    for name in ('Materials', 'TechDraw') + tuple(scope.get('SHEETMETAL_MODULES', ())):
        module = types.ModuleType(name)
        module.__file__ = ''
        module.__getattr__ = StrictAPI(name).__getattr__
        modules[name] = module
    modules['Materials'].Material = Material
    rows = []
    for recipe in scope['RECIPES']:
        row = dict(id=recipe['id'], status='not_scripted', error=recipe['why_not'])
        if recipe['scripted']:
            app = RecordingApp()
            try:
                def export(objects, path):
                    Path(path).write_text("ISO-10303-21;\nHEADER;\nFILE_NAME('mock','','','','','','');\n"
                                          "FILE_DESCRIPTION(('mock'),'2;1');\nENDSEC;\nDATA;\nENDSEC;\nEND-ISO-10303-21;\n")
                with patch.dict(sys.modules, modules), tempfile.TemporaryDirectory(prefix='freecad-recording-') as folder:
                    scope['build_design'](app, recipe, Path(folder), app, part, sketcher,
                                          SimpleNamespace(export=export))
                row.update(status='ok', error='')
            except (RecordingGap, AttributeError, ModuleNotFoundError) as exc:
                # Cleanup can itself fail after a missing API. Keep the original
                # cause, rather than reporting an unrelated cleanup attribute.
                cause = exc
                while cause.__context__ is not None:
                    cause = cause.__context__
                if isinstance(cause, (RecordingGap, AttributeError, ModuleNotFoundError)):
                    exc = cause
                row['error'] = 'recording mock cannot model ' + str(exc)
            except scope['NotScripted'] as exc:
                row['error'] = str(exc)
        rows.append(row)
    return rows


class Vertex:
    def __init__(self, point):
        self.Point = point


class Line:
    pass


class Edge:
    def __init__(self, a, b):
        self.Vertexes = [Vertex(a), Vertex(b)]
        self.Curve = Line()
        self.Length = (b - a).Length
        self.CenterOfMass = (a + b) * 0.5

    def distToShape(self, vertex):
        a, b = (v.Point for v in self.Vertexes)
        direction = b - a
        t = max(0, min(1, (vertex.Point - a).dot(direction) / direction.dot(direction)))
        return ((vertex.Point - (a + direction*t)).Length, [], [])


class Plane:
    def parameter(self, point):
        return 0, 0


class PlanarFace:
    def __init__(self, points):
        self.points = points
        self.Surface = Plane()
        self.Edges = [Edge(a, b) for a, b in zip(points, points[1:] + points[:1])]
        a, b = points[1] - points[0], points[-1] - points[0]
        n = Vector(a.y*b.z-a.z*b.y, a.z*b.x-a.x*b.z, a.x*b.y-a.y*b.x)
        self.Area = n.Length
        self.normal = n * (1/n.Length)
        self.CenterOfMass = sum(points, Vector()) * (1/len(points))
        self.BoundBox = BoundBox(tuple(min(getattr(p, a) for p in points) for a in ('x', 'y', 'z')),
                                 tuple(max(getattr(p, a) for p in points) for a in ('x', 'y', 'z')))

    def normalAt(self, u, v):
        return self.normal

    def distToShape(self, vertex):
        p = vertex.Point
        distance = (p-self.points[0]).dot(self.normal)
        projected = p-self.normal*distance
        # Convex rectangular face: check all four oriented half planes.
        signs = []
        for a, b in zip(self.points, self.points[1:] + self.points[:1]):
            e, v = b-a, projected-a
            cross = Vector(e.y*v.z-e.z*v.y, e.z*v.x-e.x*v.z, e.x*v.y-e.y*v.x)
            signs.append(cross.dot(self.normal))
        if all(s >= -1e-9 for s in signs) or all(s <= 1e-9 for s in signs):
            return abs(distance), [], []
        return min(e.distToShape(vertex)[0] for e in self.Edges), [], []


def attach_topology(shape, geometry, placement, delta):
    if len(geometry) == 1 and isinstance(geometry[0], Circle):
        circle = geometry[0]
        base = placement.multVec(circle.Center)
        normal = delta * (1/delta.Length)
        shape.Faces = [DiskFace(base, normal*-1, circle.Radius),
                       DiskFace(base+delta, normal, circle.Radius),
                       CylindricalFace(base, normal, circle.Radius, delta.Length)]
        shape.Edges = [CircularEdge(base, normal, circle.Radius),
                       CircularEdge(base+delta, normal, circle.Radius)]
        return
    if not all(isinstance(g, LineSegment) for g in geometry):
        raise RecordingGap('profile boundary topology')
    points = [placement.multVec(g.StartPoint) for g in geometry]
    a, b = points[1]-points[0], points[2]-points[1]
    normal = Vector(a.y*b.z-a.z*b.y, a.z*b.x-a.x*b.z, a.x*b.y-a.y*b.x)
    if delta.dot(normal) < 0:
        points.reverse()
    top = [p+delta for p in points]
    shape.Faces = [PlanarFace(list(reversed(points))), PlanarFace(top)]
    shape.Faces += [PlanarFace([a, b, b+delta, a+delta])
                    for a, b in zip(points, points[1:] + points[:1])]
    shape.Edges = [Edge(a, b) for ring in (points, top)
                   for a, b in zip(ring, ring[1:] + ring[:1])]
    shape.Edges += [Edge(p, p+delta) for p in points]


class CircularEdge:
    def __init__(self, center, normal, radius):
        self.Curve = Circle(center, normal, radius)
        self.Length = 2 * math.pi * radius
        self.CenterOfMass = center
        self.Vertexes = []

    def distToShape(self, vertex):
        v = vertex.Point - self.Curve.Center
        height = v.dot(self.Curve.Axis)
        radial = (v - self.Curve.Axis*height).Length
        return math.hypot(height, radial-self.Curve.Radius), [], []


class DiskFace:
    def __init__(self, center, normal, radius):
        self.CenterOfMass, self.normal, self.radius = center, normal, radius
        self.Area = math.pi * radius**2
        self.Surface = Plane()
        self.Edges = [CircularEdge(center, normal, radius)]

    def normalAt(self, u, v):
        return self.normal

    def distToShape(self, vertex):
        v = vertex.Point-self.CenterOfMass
        height = v.dot(self.normal)
        radial = (v-self.normal*height).Length
        return math.hypot(height, max(0, radial-self.radius)), [], []


class Cylinder:
    def __init__(self, center, normal, radius):
        self.Center, self.Axis, self.Radius = center, normal, radius
        # Stable perpendicular frame for cylindrical surface parameters.
        a = Vector(1, 0, 0) if abs(normal.x) < 0.9 else Vector(0, 1, 0)
        u = a-normal*a.dot(normal)
        self.u = u * (1/u.Length)
        self.v = Vector(normal.y*self.u.z-normal.z*self.u.y,
                        normal.z*self.u.x-normal.x*self.u.z,
                        normal.x*self.u.y-normal.y*self.u.x)

    def parameter(self, point):
        d = point-self.Center
        return math.atan2(d.dot(self.v), d.dot(self.u)), d.dot(self.Axis)


class CylindricalFace:
    def __init__(self, base, normal, radius, length):
        self.Surface = Cylinder(base, normal, radius)
        self.length = length
        self.Area = 2 * math.pi * radius * length
        self.CenterOfMass = base+normal*(length/2)
        self.Edges = [CircularEdge(base, normal, radius), CircularEdge(base+normal*length, normal, radius)]

    def normalAt(self, u, v):
        return self.Surface.u*math.cos(u)+self.Surface.v*math.sin(u)

    def distToShape(self, vertex):
        v = vertex.Point-self.Surface.Center
        height = v.dot(self.Surface.Axis)
        radial = (v-self.Surface.Axis*height).Length
        return math.hypot(radial-self.Surface.Radius, max(0, -height, height-self.length)), [], []


class Material:
    def __init__(self):
        self.appearance_models = []
        self.appearance_values = {}

    def addAppearanceModel(self, identifier):
        self.appearance_models.append(identifier)

    def setAppearanceValue(self, name, value):
        self.appearance_values[name] = value
