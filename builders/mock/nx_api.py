"""Recording NX Open contract double, not evidence of a licensed NX run.

Every object records the names of the NX Open members the journal touches (ACCESSED), reading or writing; a member the
double does not define raises AttributeError. Geometry is analytic (boxes, cylinders, simple revolves) so that the
parameters the journal sends (radius, distances, thickness, angle, placement) show in the measured volume and box."""
import math
import types
from pathlib import Path
from unittest.mock import patch

ACCESSED = set()


class Ready(type):
    def __call__(cls, *a, **k):
        obj = super().__call__(*a, **k)
        object.__setattr__(obj, '_ready', True)
        return obj


class Rec(metaclass=Ready):
    """Records every public member name used. After construction only FIELDS (the CapitalCase members NX Open lets a journal set) may be assigned; lowercase names are the double's own state."""
    FIELDS = ()
    def __getattribute__(self, name):
        if not name.startswith('_'):
            ACCESSED.add(name)
        return object.__getattribute__(self, name)
    def __setattr__(self, name, value):
        if self.__dict__.get('_ready') and name not in type(self).FIELDS and name[0].isupper():
            raise AttributeError('unknown NX Open member: ' + name)
        ACCESSED.add(name)
        object.__setattr__(self, name, value)


class NS(Rec):
    """A namespace of NX Open members (collections, enums); every member read is recorded."""
    def __init__(self, **kw): self.__dict__.update(kw)
    def __setattr__(self, name, value): object.__setattr__(self, name, value)


def ns(**kw):
    return NS(**kw)


def _double(v, what):
    """Real NX (2512) refuses an int where a double is expected: "First parameter is invalid. Expecting double type, found int"."""
    if type(v) is not float:
        raise TypeError('%s: Expecting double type, found %s.' % (what, type(v).__name__))
    return v


class Point3d:
    def __init__(self, x=0.0, y=0.0, z=0.0):
        self.X, self.Y, self.Z = (_double(c, type(self).__name__) for c in (x, y, z))
    def __iter__(self): return iter((self.X, self.Y, self.Z))


class Vector3d(Point3d):
    pass


class Matrix3x3:
    def __init__(self):
        for n in ('Xx Xy Xz Yx Yy Yz Zx Zy Zz').split():
            setattr(self, n, 0.0)


class Disposable(Rec):
    FIELDS = ('Volume',)
    def Dispose(self): pass
    def Destroy(self): pass


class Expr(Rec):
    FIELDS = ('RightHandSide',)
    def __init__(self): self.RightHandSide = '0'
    def SetFormula(self, value): self.RightHandSide = value


class Limit(Rec):
    def __init__(self): self.Value = Expr()


class Limits(Rec):
    def __init__(self): self.StartExtend, self.EndExtend = Limit(), Limit()


class Section(Rec):
    def __init__(self): self.curves = []
    def AddToSection(self, rules, seed, a, b, point, mode, flag):
        assert mode == 0 and a is None and b is None
        for kind, items in rules:
            assert kind == 'curves'
            self.curves += items


class Collector(Rec):
    def __init__(self): self.items = []
    def ReplaceRules(self, rules, flag):
        assert flag is False
        self.items = [i for kind, items in rules for i in items]


class Edge(Rec):
    def __init__(self, a, b): self.a, self.b, self.Tag = a, b, self
    def GetVertices(self): return Point3d(*self.a), Point3d(*self.b)


class Face(Rec):
    FIELDS = ('Color',)
    def __init__(self, tag): self.Tag = tag


class Body(Rec):
    FIELDS = ('Color',)
    def __init__(self, box, volume, lo=None, hi=None, uf_faces=None):
        self.Tag, self.volume, self.lo, self.hi = list(box), volume, lo, hi
        self.faces = []
        if lo is not None:
            x0, y0, z0 = lo; x1, y1, z1 = hi
            self.edges = [Edge((x0, y0, z0), (x0, y0, z1)), Edge((x1, y0, z0), (x1, y0, z1)), Edge((x1, y1, z0), (x1, y1, z1)), Edge((x0, y1, z0), (x0, y1, z1)),
                          Edge((x0, y0, z1), (x1, y0, z1)), Edge((x1, y0, z1), (x1, y1, z1)), Edge((x1, y1, z1), (x0, y1, z1)), Edge((x0, y1, z1), (x0, y0, z1)),
                          Edge((x0, y0, z0), (x1, y0, z0)), Edge((x1, y0, z0), (x1, y1, z0)), Edge((x1, y1, z0), (x0, y1, z0)), Edge((x0, y1, z0), (x0, y0, z0))]
            for axis in range(3):
                for side, value in ((-1, lo[axis]), (1, hi[axis])):
                    face = Face(len(FACES))
                    point = [0, 0, 0]; point[axis] = value
                    normal = [0, 0, 0]; normal[axis] = side
                    # A planar face as UF reports it: a plane normal that may be opposite the outward face normal (flag -1).
                    FACES[face.Tag] = (22, point, [-n for n in normal], [0] * 6, 0, 0, -1)
                    self.faces.append(face)
        else:
            self.edges = []
    def GetEdges(self): return list(self.edges)
    def GetFaces(self): return list(self.faces)


class RoundEdge(Rec):
    def __init__(self, centre, radius, faces):
        self.Tag = self
        self.arc = ns(center=centre, radius=radius, x_axis=(1,0,0), y_axis=(0,1,0))
        self.faces = faces
    def GetFaces(self): return self.faces


def cylinder_faces(body, centre, radius, lo, hi, inward=False):
    faces = []
    for z, normal in ((lo,-1),(hi,1)):
        face = Face(len(FACES))
        FACES[face.Tag] = (22, [centre[0],centre[1],z], [0,0,normal], body.Tag, 0,0,1)
        faces.append(face)
    side = Face(len(FACES))
    FACES[side.Tag] = (16, [centre[0],centre[1],lo], [0,0,1], body.Tag, radius,0,-1 if inward else 1)
    body.faces += faces+[side]
    body.edges += [RoundEdge([centre[0],centre[1],z],radius,[f,side]) for z,f in zip((lo,hi),faces)]


FACES = {}


def edge_length(edge):
    return math.dist(edge.a, edge.b)


def curve_bounds(curves):
    pts = []
    for c in curves:
        if c[0] == 'line':
            pts += [c[1], c[2]]
        else:
            _, centre, u, v, r, s, e = c
            pts += [[centre[i] + r * (u[i] * math.cos(t) + v[i] * math.sin(t)) for i in range(3)]
                    for t in [s + (e - s) * k / 360 for k in range(361)]]
    return [min(p[i] for p in pts) for i in range(3)], [max(p[i] for p in pts) for i in range(3)]


def curve_area(curves):
    lo, hi = curve_bounds(curves)
    if curves[0][0] == 'arc':
        return math.pi * curves[0][4] ** 2
    spans = sorted(hi[i] - lo[i] for i in range(3))
    return spans[1] * spans[2]


class BooleanOperation(Rec):
    FIELDS = ('Type',)
    def __init__(self): self.Type, self.targets = 'new', []
    def SetTargetBodies(self, bodies): self.targets = list(bodies)


def commit_solid(builder, tool):
    operation = builder.BooleanOperation
    if operation.Type != 'subtract':
        builder._part.Bodies = [tool]
        return
    assert operation.targets == builder._part.Bodies
    for body in operation.targets:
        # Exact for disjoint boxes and fully contained tools, the cases exercised here.
        if any(tool.Tag[i+3] <= body.Tag[i] or tool.Tag[i] >= body.Tag[i+3] for i in range(3)):
            continue
        if not all(body.Tag[i] <= tool.Tag[i] and tool.Tag[i+3] <= body.Tag[i+3] for i in range(3)):
            raise NotImplementedError('mock cut requires a contained tool')
        body.volume -= tool.volume


class Extrude(Disposable):
    FIELDS = ('Section', 'Direction', 'Limits', 'BooleanOperation')
    def __init__(self, part): self._part, self.Limits, self.BooleanOperation = part, Limits(), BooleanOperation()
    def CommitFeature(self):
        sec, d = self.Section, self.Direction
        assert float(self.Limits.StartExtend.Value.RightHandSide) == 0
        dist = self._part.Expressions.evaluate(self.Limits.EndExtend.Value.RightHandSide)
        lo, hi = curve_bounds(sec.curves)
        axis = next(i for i in range(3) if d[i])
        assert abs(d[axis]) == 1 and abs(lo[axis] - hi[axis]) < 1e-9
        top = list(hi)
        if d[axis] > 0: top[axis] += dist
        else: lo[axis] -= dist
        volume = curve_area(sec.curves) * dist
        commit_solid(self, Body(lo + top, volume, *((lo, top) if sec.curves[0][0] == 'line' else (None, None))))
        if sec.curves[0][0] == 'arc':
            cylinder_faces(self._part.Bodies[0], sec.curves[0][1], sec.curves[0][4], lo[2], top[2])


class Revolve(Disposable):
    FIELDS = ('Section', 'Axis', 'Limits', 'BooleanOperation')
    def __init__(self, part): self._part, self.Limits, self.BooleanOperation = part, Limits(), BooleanOperation()
    def CommitFeature(self):
        lo, hi = curve_bounds(self.Section.curves)
        assert self.Axis == ('axis', (0, 0, 0), (0, 0, 1)) and float(self.Limits.StartExtend.Value.RightHandSide) == 0
        angle = float(self.Limits.EndExtend.Value.RightHandSide)
        r1, r2, h = lo[0], hi[0], hi[2] - lo[2]
        pts = [(r * math.cos(math.radians(t * angle / 360)), r * math.sin(math.radians(t * angle / 360))) for t in range(361) for r in (r1, r2)]
        box = [min(p[0] for p in pts), min(p[1] for p in pts), lo[2], max(p[0] for p in pts), max(p[1] for p in pts), hi[2]]
        commit_solid(self, Body(box, math.pi * (r2 ** 2 - r1 ** 2) * h * angle / 360))
        if angle == 360:
            cylinder_faces(self._part.Bodies[0], [0,0,0], r2, lo[2], hi[2])


class Sweep(Disposable):
    FIELDS = ('Section', 'Guide')
    def CommitFeature(self):
        path, profile = self.Guide.curves, self.Section.curves
        length = sum(math.dist(c[1], c[2]) if c[0] == 'line' else c[4] * (c[6] - c[5]) for c in path)
        lo, hi = curve_bounds(path)
        r = profile[0][4]
        self._part.Bodies = [Body([lo[i] - r for i in range(3)] + [hi[i] + r for i in range(3)], math.pi * r * r * length)]
    def __init__(self, part): self._part = part


class Loft(Disposable):
    def __init__(self, part): self._part, self.SectionsList = part, ns(Append=self._append); self._sections = []
    def _append(self, section): self._sections.append(section)
    def CommitFeature(self):
        boxes = [curve_bounds(s.curves) for s in self._sections]
        assert len(boxes) == 2
        lo = [min(b[0][i] for b in boxes) for i in range(3)]; hi = [max(b[1][i] for b in boxes) for i in range(3)]
        height = hi[2] - lo[2]
        areas = [curve_area(s.curves) for s in self._sections]
        self._part.Bodies = [Body(lo + hi, sum(areas) / 2 * height)]


class SuppressibleFeature(Rec):
    def __init__(self, body, volume):
        self.body, self.volume, self.suppressed = body, volume, False
    def Suppress(self):
        self.body.volume = self.volume
        self.suppressed = True


class Blend(Disposable):
    def __init__(self, part): self._part, self._chains = part, []
    def AddChainset(self, collector, radius):
        assert isinstance(radius, str) and float(radius) > 0
        assert collector.items
        self._chains.append((collector, radius))
        return len(self._chains) - 1
    def CommitFeature(self):
        body = self._part.Bodies[0]
        original_volume = body.volume
        for collector, radius in self._chains:
            r = float(radius)
            for edge in collector.items:
                body.volume -= (1 - math.pi / 4) * r * r * edge_length(edge)

        return SuppressibleFeature(body, original_volume)


class Chamfer(Disposable):
    FIELDS = ('Option', 'FirstOffset', 'SecondOffset', 'SmartCollector')
    def __init__(self, part): self._part = part
    def CommitFeature(self):
        body = self._part.Bodies[0]
        original_volume = body.volume
        d1 = float(self.FirstOffset)
        d2 = d1 if self.Option == 'sym' else float(self.SecondOffset)
        for edge in self.SmartCollector.items:
            body.volume -= d1 * d2 / 2 * edge_length(edge)

        return SuppressibleFeature(body, original_volume)


class Shell(Disposable):
    FIELDS = ('RemovedFacesCollector', 'DefaultThickness')
    def __init__(self, part): self._part, self.DefaultThickness = part, Expr()
    def CommitFeature(self):
        body = self._part.Bodies[0]
        original_volume = body.volume
        t = float(self.DefaultThickness.RightHandSide)
        faces = self.RemovedFacesCollector.items
        assert len(faces) == 1 and FACES[faces[0].Tag][1][2] == body.hi[2]
        w, d, h = (body.hi[i] - body.lo[i] for i in range(3))
        body.volume = w * d * h - (w - 2 * t) * (d - 2 * t) * (h - t)


class Expressions(Rec):
    def __init__(self): self.values = {}
    def CreateExpression(self, kind, text):
        assert kind == 'Number'
        name, value = text.split('=')
        assert name.isidentifier() and name not in self.values
        self.values[name] = float(value)
        expression = Expr()
        expression.RightHandSide = value
        return expression
    def evaluate(self, text):
        numerator, *denominator = text.split('/')
        value = self.values[numerator] if numerator in self.values else float(numerator)
        return value / float(denominator[0]) if denominator else value


class DimensionGeometry(Rec):
    FIELDS = ('Geometry', 'PointType', 'AssocValue')


class SketchBuilder(Disposable):
    def __init__(self, part): self._part = part
    FIELDS = ('PlaneReference', 'PlaneOption')
    def __setattr__(self, name, value):
        super().__setattr__(name, value)
        if name == 'PlaneOption':
            super().__setattr__('PlaneReference', ('plane', (0, 0, 0), (0, 0, 1)))
    def Commit(self):
        assert self.PlaneOption == 1
        return Sketch(self.PlaneReference, self._part)


class Sketch(Rec):
    # Like NX 2512: geometry and constraints only go into the active sketch (NXException 910013 otherwise).
    active = False
    @property
    def Orientation(self):
        matrix = Matrix3x3()
        matrix.Zx, matrix.Zy, matrix.Zz = self.plane[2]
        return matrix
    @property
    def Origin(self):
        return Point3d(*map(float, self.plane[1]))
    def __init__(self, plane, part=None): self.plane, self._part = plane, part
    def Activate(self, reorient): assert reorient is False; self.active = True
    def Deactivate(self, reorient, level): assert reorient is False and level == 1 and self.active; self.active = False
    def AddGeometry(self, curve, inference):
        assert self.active, 'Sketch is not initialized'
        assert inference == 0
        _, origin, normal = self.plane
        if curve[0] == 'arc':
            if any(abs(sum(axis[i] * normal[i] for i in range(3))) > 1e-8 for axis in curve[2:4]):
                raise RuntimeError('Plane of arc must be parallel to sketch plane')
        points = curve[1:3] if curve[0] == 'line' else [curve[1]]
        if any(abs(sum((p[i] - origin[i]) * normal[i] for i in range(3))) > 1e-8 for p in points):
            raise RuntimeError('Object not in the plane of the sketch')
    def CreateFixedConstraint(self, geometry):
        # Like NX 2512: a bare curve is refused; NX wants a Sketch.ConstraintGeometry.
        raise TypeError('First parameter is invalid. Expecting NXOpen.Sketch.ConstraintGeometry type.')
    def CreateDimension(self, kind, first, second, origin, option):
        assert self.active and kind == 1 and option == 1
        assert first.Geometry is second.Geometry and first.Geometry[0] == 'line'
        assert first.PointType == 1 and second.PointType == 2
        assert first.AssocValue == second.AssocValue == 0
        dimension = ns(Expression=Expr())
        self._part.dimensions.append(dimension)
        return dimension
    def Update(self): assert self.active, 'Sketch is not initialized'


class Step(Disposable):
    FIELDS = ('ExportAs', 'InputFile', 'OutputFile', 'FileSaveFlag')
    def Commit(self):
        assert self.ExportAs == 214 and Path(self.InputFile).exists()
        Path(self.OutputFile).write_text('ISO-10303-21;\nEND-ISO-10303-21;\n')


class Hole(Disposable):
    FIELDS = ('Type', 'HoleDepthLimitOption', 'GeneralHoleForm')
    def __init__(self, part):
        self._part = part
        self.Type = self.HoleDepthLimitOption = self.GeneralHoleForm = None
        self.HolePosition = Section()
        for name in ('GeneralSimpleHoleDiameter', 'GeneralSimpleHoleDepth', 'GeneralCounterboreDiameter', 'GeneralCounterboreDepth', 'GeneralCountersinkDiameter', 'GeneralCountersinkAngle'):
            object.__setattr__(self, name, Expr())
    def Commit(self):
        body = self._part.Bodies[0]
        depth = body.Tag[5]-body.Tag[2] if self.HoleDepthLimitOption == 'ThroughBody' else float(self.GeneralSimpleHoleDepth.RightHandSide)
        r = float(self.GeneralSimpleHoleDiameter.RightHandSide)/2
        body.volume -= math.pi*r*r*depth
        if self.GeneralHoleForm == 'Counterbored':
            body.volume -= math.pi*(float(self.GeneralCounterboreDiameter.RightHandSide)**2/4-r*r)*float(self.GeneralCounterboreDepth.RightHandSide)
        point = self.HolePosition.curves[0]
        # The top/bottom seating faces belong to the existing box.
        side = Face(len(FACES))
        FACES[side.Tag] = (16, list(point), [0,0,1], body.Tag, r,0,-1)
        body.faces.append(side)
        for z, sign in ((body.Tag[2],-1),(body.Tag[5],1)):
            planar = [f for f in body.faces if FACES[f.Tag][0] == 22 and FACES[f.Tag][2] == [0,0,sign]]
            body.edges.append(RoundEdge([point[0],point[1],z],r,planar+[side]))
        return self


class Constraint(Rec):
    FIELDS = ('ConstraintAlignment', 'ConstraintType')
    def __init__(self):
        self.ConstraintAlignment = self.ConstraintType = None
        self.references = []
    def CreateConstraintReference(self, component, geometry, a, b, c):
        assert (a,b,c) == (False,False,False)
        ref = ns(SetFixHint=lambda value: None)
        self.references.append((component, geometry, ref))
        return ref
    def SetExpression(self, value): self.expression = value


class Network(Rec):
    def __init__(self): self.constraints = []
    def AddConstraint(self, constraint): self.constraints.append(constraint)
    def Solve(self): self.solved = True


class Positioner(Rec):
    def BeginAssemblyConstraints(self): self.active = True
    def EndAssemblyConstraints(self): self.active = False
    def EstablishNetwork(self): self.network = Network(); return self.network
    def CreateNetwork(self): return self.EstablishNetwork()
    def CreateConstraint(self, persistent):
        assert persistent is True and self.active
        return Constraint()
class Component(Rec):
    FIELDS = ('Name',)
    def __init__(self, name, origin=None, matrix=None):
        self.Name, self.name, self.blanked = name, name, False
        self.origin, self.matrix = origin, matrix
    def FindOccurrence(self, geometry): return geometry
    def GetPosition(self): return self.origin, self.matrix
    def Blank(self): self.blanked = True
    def Unblank(self): self.blanked = False


class ComponentAssembly(Rec):
    def __init__(self, part): self._part = part; self.Positioner = Positioner()
    def AddComponent(self, base, ref_set, name, origin, matrix, layer):
        assert isinstance(base, Base) and ref_set == 'Entire Part' and layer == -1 and isinstance(matrix, Matrix3x3)
        self._part.placements.append((base.stem, tuple(origin), matrix))
        return Component(name, origin, matrix), Disposable()


class Base(Rec):
    FIELDS = ('FullPath',)
    def __init__(self, stem): self.stem = stem
    def Close(self, *a): pass


class SheetmetalBuilder(Disposable):
    """Lifecycle contract only: no invented configuration or measured geometry."""
    def __init__(self):
        self.committed = False
        self.destroyed = False
    def Commit(self):
        assert not self.destroyed
        self.committed = True
        return self
    def Destroy(self):
        self.destroyed = True


class SheetmetalManager(Rec):
    def __init__(self): self.builders = []
    def create(self, feature):
        assert feature is None
        builder = SheetmetalBuilder()
        self.builders.append(builder)
        return builder
    def CreateTabFeatureBuilder(self, feature): return self.create(feature)
    def CreateFlangeBuilder(self, feature): return self.create(feature)
    def CreateContourFlangeBuilder(self, feature): return self.create(feature)
    def CreateHemFlangeBuilder(self, feature): return self.create(feature)
    def CreateBendBuilder(self, feature): return self.create(feature)
    def CreateFlatPatternBuilder(self, feature): return self.create(feature)


class Part(Rec):
    FIELDS = ('Bodies',)
    def __init__(self, session, name):
        self._session, self.name, self.Bodies, self.attributes, self.placements = session, name, [], {}, []
        self.dimensions = []
        self.Expressions = Expressions()
        self.Planes = ns(CreatePlane=lambda o, n, u: ('plane', tuple(o), tuple(n)))
        self.Sketches = ns(CreateSketchInPlaceBuilder2=lambda a: SketchBuilder(self))
        self.Curves = ns(CreateLine=lambda a, b: ('line', tuple(a), tuple(b)), CreateArc=self.arc)
        self.Sections = ns(CreateSection=lambda *a: Section())
        self.ScRuleFactory = ns(CreateRuleCurveDumb=lambda c: ('curves', list(c)), CreateRuleCurveDumbFromPoints=lambda c: ('curves', list(c)), CreateRuleEdgeDumb=lambda e: ('edges', list(e)),
                                CreateRuleFaceDumb=lambda f: ('faces', list(f)))
        self.ScCollectors = ns(CreateCollector=lambda: Collector())
        self.Directions = ns(CreateDirection=lambda o, v, u: tuple(v))
        self.Points = ns(CreatePoint=lambda p: tuple(p))
        self.Axes = ns(CreateAxis=lambda point, direction, u: ('axis', point, direction))
        self.Features = ns(SheetmetalManager=SheetmetalManager(), CreateExtrudeBuilder=lambda a: Extrude(self), CreateRevolveBuilder=lambda a: Revolve(self),
                           CreateSweepAlongGuideBuilder=lambda a: Sweep(self), CreateThroughCurvesBuilder=lambda a: Loft(self),
                           CreateEdgeBlendBuilder=lambda a: Blend(self), CreateChamferBuilder=lambda a: Chamfer(self),
                           CreateShellBuilder=lambda a: Shell(self), CreateHolePackageBuilder=lambda a: Hole(self))
        self.UnitCollection = ns(FindObject=lambda n: n)
        self.MeasureManager = ns(NewMassProperties=self.measure)
        self.ComponentAssembly = ComponentAssembly(self)
    def arc(self, c, u, v, r, s, e): return ('arc', tuple(c), tuple(u), tuple(v), _double(r, 'CreateArc radius'), _double(s, 'CreateArc start'), _double(e, 'CreateArc end'))
    def measure(self, units, accuracy, bodies):
        m = Disposable(); m.Volume = sum(b.volume for b in bodies); return m
    def SetUserAttribute(self, key, index, value, option): self.attributes[key] = value
    def SaveAs(self, name):
        if Path(name).exists():
            raise RuntimeError('File already exists')
        Path(name).write_bytes(b'NX mock part\n' + self._session.planted)
        self._session.saved[self.name] = (list(self.Bodies), list(self.placements))
        return Disposable()
    def Close(self, *a): self._session.closed += 1


class DisplayModification(Disposable):
    FIELDS = ('NewColor', 'ApplyToAllFaces')
    def Apply(self, targets):
        for target in targets:
            target.Color = self.NewColor
            if self.ApplyToAllFaces:
                for face in target.GetFaces():
                    face.Color = self.NewColor


class PartCollection(Rec):
    FIELDS = ('NewDisplay', 'OpenBase')   # tests replace these to make a step fail
    def __init__(self, session):
        self.session, self.loaded = session, []
    def __iter__(self): return iter(self.loaded)
    def NewDisplay(self, name, units): return Part(self.session, name)
    def OpenBase(self, path):
        if any(p.FullPath == path for p in self.loaded):
            raise RuntimeError('File already exists')
        part, status = self.session.open_base(path)
        part.FullPath = path
        self.loaded.append(part)
        return part, status


class Session(Rec):
    def __init__(self):
        self.planted, self.closed, self.saved = b'', 0, {}
        self.DisplayManager = ns(NewDisplayModification=DisplayModification)
        self.Parts = PartCollection(self)
        self.DexManager = ns(CreateStepCreator=lambda: Step())
        self.shown = []
        self.ListingWindow = ns(Open=lambda: None, WriteLine=self.shown.append)
    def open_base(self, path):
        assert Path(path).exists()
        base = Base(Path(path).stem)
        if base.stem in self.saved:   # a file a test put there itself has no recorded bodies
            object.__setattr__(base, 'Bodies', self.saved[base.stem][0])
        return base, Disposable()
    def GetEnvironmentVariableValue(self, key): return '2412'


def install():
    nx, uf = NS(), NS()
    nx.Point3d, nx.Vector3d, nx.Matrix3x3 = Point3d, Vector3d, Matrix3x3
    nx.Part = ns(Units=ns(Millimeters='mm'))
    nx.SmartObject = ns(UpdateOption=ns(WithinModeling=0))
    nx.Update = ns(Option=ns(Now=0))
    nx.Sketch = ns(DimensionGeometry=DimensionGeometry, AssocType=ns(StartPoint=1, EndPoint=2), ConstraintType=ns(HorizontalDim=1), DimensionOption=ns(CreateAsDriving=1), PlaneOption=ns(ExistingPlane=1), InferConstraintsOption=ns(InferNoConstraints=0), ViewReorient=ns(FalseValue=False, TrueValue=True),
                   UpdateLevel=ns(SketchOnly=0, Model=1))
    nx.Section = ns(Mode=ns(Create=0))
    nx.StepCreator = ns(ExportAsOption=ns(Ap214=214))
    nx.BasePart = ns(CloseWholeTree=ns(FalseValue=0), CloseModified=ns(CloseModified=0, UseResponses=1))
    nx.Positioning = ns(Constraint=ns(Alignment=ns(ContraAlign='ContraAlign', CoAlign='CoAlign', InferAlign='InferAlign'), Type=ns(**{k:k for k in ('Touch','Concentric','Distance','Angle','Parallel','Perpendicular','Fix','Tangent')})))
    nx.Features = ns(HolePackage=ns(Null=None), HolePackageBuilder=ns(Types=ns(GeneralHole='GeneralHole'), HoleDepthLimitOptions=ns(Value='Value', ThroughBody='ThroughBody'), HoleForms=ns(Counterbored='Counterbored', Countersunk='Countersunk')), ChamferBuilder=ns(ChamferOption=ns(SymmetricOffsets='sym')))
    nx.GeometricUtilities = ns(BooleanOperation=ns(BooleanType=ns(Subtract='subtract')))
    session = Session()
    nx.Session = ns(GetSession=lambda: session)
    uf.UFSession = ns(GetUFSession=lambda: ns(Eval=ns(Initialize2=lambda tag: tag, Free=lambda h: None, IsArc=lambda h: isinstance(h, RoundEdge), AskArc=lambda h: h.arc), Modl=ns(AskBoundingBox=lambda tag: tag, AskFaceData=lambda tag: FACES[tag])))
    nx.UF = uf
    nx.NXMessageBox = ns(DialogType=ns(Information='info', Error='error'))
    nx.UI = ns(GetUI=lambda: ns(NXMessageBox=ns(Show=lambda title, kind, text: session.shown.append(text))))
    return {'NXOpen': nx, 'NXOpen.UF': uf, 'NXOpen.Features': nx.Features, 'NXOpen.GeometricUtilities': nx.GeometricUtilities, 'NXOpen.Positioning': nx.Positioning}, session


def run_source(source, folder, ident=None):
    modules, session = install()
    scope = {'__name__': 'nx_mock', '__file__': 'FixtureBuilderNX.py'}
    with patch.dict('sys.modules', modules):
        exec(compile(source, scope['__file__'], 'exec'), scope)
        return scope['run'](session, folder, ident=ident)[1]
