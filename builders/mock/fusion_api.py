"""Recording, deliberately limited Fusion API double; no CAD geometry solver.

Models the verified block's B-rep for coordinate selectors. It writes placeholder
archives and STEP headers so batch packaging and privacy cleanup run unchanged.
"""
import math
import re
import tempfile
from pathlib import Path
from types import SimpleNamespace as NS


# Independent documented numeric API values, NOT values copied from the emitter.
# https://help.autodesk.com/cloudhelp/ENU/Fusion-360-API/files/fusion_<enum>.htm
# DocumentTypes, SurfaceTypes and Curve3DTypes use core_<enum>.htm.
ENUMS = {'FlangeOrientations': {'SideOneFlangeOrientation': 0, 'SideTwoFlangeOrientation': 1}, 'ThinExtrudeWallLocation': {'Side1': 0, 'Center': 1, 'Side2': 2},'FeatureOperations': {'CutFeatureOperation': 1,
                       'IntersectFeatureOperation': 2,
                       'JoinFeatureOperation': 0,
                       'NewBodyFeatureOperation': 3,
                       'NewComponentFeatureOperation': 4},
 'ExtentDirections': {'NegativeExtentDirection': 1,
                      'PositiveExtentDirection': 0,
                      'SymmetricExtentDirection': 2},
 'DimensionOrientations': {'AlignedDimensionOrientation': 0,
                           'HorizontalDimensionOrientation': 1,
                           'VerticalDimensionOrientation': 2},
 'DocumentTypes': {'FusionDesignDocumentType': 0},
 'DesignTypes': {'DirectDesignType': 0, 'ParametricDesignType': 1},
 'DistanceUnits': {'CentimeterDistanceUnits': 1,
                   'FootDistanceUnits': 4,
                   'HectometerDistanceUnits': 7,
                   'InchDistanceUnits': 3,
                   'MeterDistanceUnits': 2,
                   'MicronDistanceUnits': 6,
                   'MilDistanceUnits': 9,
                   'MileDistanceUnits': 8,
                   'MillimeterDistanceUnits': 0,
                   'NauticalMileDistanceUnits': 10,
                   'YardDistanceUnits': 5},
 'JointKeyPointTypes': {'CenterKeyPoint': 1, 'EndKeyPoint': 3, 'MiddleKeyPoint': 2, 'StartKeyPoint': 0},
 'JointDirections': {'CustomJointDirection': 3,
                     'XAxisJointDirection': 0,
                     'YAxisJointDirection': 1,
                     'ZAxisJointDirection': 2},
 'SurfaceContinuityTypes': {'ConnectedSurfaceContinuityType': 0,
                            'CurvatureSurfaceContinuityType': 2,
                            'TangentSurfaceContinuityType': 1},
 'PatternDistanceType': {'ExtentPatternDistanceType': 0, 'SpacingPatternDistanceType': 1},
 'FeatureHealthStates': {'ErrorFeatureHealthState': 2,
                         'HealthyFeatureHealthState': 0,
                         'RolledBackFeatureHealthState': 4,
                         'SuppressedFeatureHealthState': 3,
                         'UnknownFeatureHealthState': 5,
                         'WarningFeatureHealthState': 1},
 'BendPositionTypes': {'InsideBendPositionType': 2, 'LegacyBendPositionType': 0, 'OutsideBendPositionType': 1,
                       'StartEdgeBendPositionType': 3, 'TangentToSideBendPositionType': 4},
 'FlangeHeightDatumTypes': {'InnerFacesFlangeHeightDatumType': 0, 'OuterFacesFlangeHeightDatumType': 1,
                            'TangentToBendFlangeHeightDatumType': 2},
 'BendReliefShapes': {'RoundBendReliefShape': 2, 'StraightBendReliefShape': 0, 'TearBendReliefShape': 1},
 'CornerTwoBendReliefShapeTypes': {'ArcWeldCornerTwoBendReliefShapeType': 5, 'LaserWeldCornerTwoBendReliefShapeType': 6,
                                   'LinearWeldCornerTwoBendReliefShapeType': 4, 'RoundCornerTwoBendReliefShapeType': 0,
                                   'SquareCornerTwoBendReliefShapeType': 1, 'TearCornerTwoBendReliefShapeType': 2,
                                   'TrimToBendCornerTwoBendReliefShapeType': 3},
 'CornerTwoBendReliefPlacementTypes': {'IntersectionCornerTwoBendReliefPlacementType': 1,
                                       'TangentCornerTwoBendReliefPlacementType': 0,
                                       'VertexCornerTwoBendReliefPlacementType': 2},
 'CalculationAccuracy': {'HighCalculationAccuracy': 2,
                         'LowCalculationAccuracy': 0,
                         'MediumCalculationAccuracy': 1,
                         'VeryHighCalculationAccuracy': 3},
 'SurfaceTypes': {'ConeSurfaceType': 2,
                  'CylinderSurfaceType': 1,
                  'EllipticalConeSurfaceType': 6,
                  'EllipticalCylinderSurfaceType': 5,
                  'NurbsSurfaceType': 7,
                  'PlaneSurfaceType': 0,
                  'SphereSurfaceType': 3,
                  'TorusSurfaceType': 4},
 'Curve3DTypes': {'Arc3DCurveType': 1,
                  'Circle3DCurveType': 2,
                  'Ellipse3DCurveType': 3,
                  'EllipticalArc3DCurveType': 4,
                  'InfiniteLine3DCurveType': 5,
                  'Line3DCurveType': 0,
                  'NurbsCurve3DCurveType': 6,
                  'Polyline3DCurveType': 7}}


def validate_enum(group, value):
    if type(value) is not int or value not in ENUMS[group].values():
        raise ValueError('unknown %s value: %r' % (group, value))


def enum_namespace(group):
    return NS(**ENUMS[group])


# The open design's type (1 parametric, 0 direct). Real Fusion: a sketch dimension made in a direct design has no parameter.
DESIGN_TYPE = [1]


class EnumProperties(NS):
    def __setattr__(self, name, value):
        group = {'designType': 'DesignTypes', 'distanceDisplayUnits': 'DistanceUnits',
                 'continuity': 'SurfaceContinuityTypes'}.get(name)
        if group:
            validate_enum(group, value)
        if name == 'designType':
            DESIGN_TYPE[0] = value
        super().__setattr__(name, value)


class Items(list):
    @property
    def count(self):
        return len(self)

    def item(self, index):
        return self[index]

    def add(self, item):
        self.append(item)
        return True


class BodyItems(Items):
    def add(self, body, base=None):
        self.append(body)
        return body


class Point:
    def __init__(self, x, y, z):
        self.x, self.y, self.z = x, y, z

    def normalize(self):
        length = math.hypot(self.x, self.y, self.z)
        self.x, self.y, self.z = self.x/length, self.y/length, self.z/length
        return True

    @property
    def xyz_(self):
        return (self.x, self.y, self.z)

    def distanceTo(self, other):
        return math.dist((self.x, self.y, self.z), (other.x, other.y, other.z))


class Parameter:
    def __init__(self, log):
        self.log = log

    @property
    def expression(self):
        return self._expression

    @expression.setter
    def expression(self, value):
        self._expression = value
        self.log.append(('dimension', value))


class SketchPoint(NS):
    def __init__(self, geometry, **kwargs):
        super().__init__(geometry=geometry, isFixed=False, **kwargs)
        self.drivers = set()


# Real Fusion (measured on F35) refuses some origin dimensions as over-constrained in a way no simple rule
# reproduces; tests name the (x, y, axis) dimensions Fusion should refuse, in sketch units (cm).
REFUSE_DIMENSIONS = set()


class Dimension:
    def __init__(self, sketch, args, driving):
        self.sketch, self.args = sketch, args
        self.parameter = Parameter(sketch.log) if DESIGN_TYPE[0] != 0 else None
        self._driving = False
        if driving and len(args) == 4:
            b = args[1]; axis = {1:'x', 2:'y', 0:'aligned'}[args[2]]
            if (round(b.geometry.x, 6), round(b.geometry.y, 6), axis) in REFUSE_DIMENSIONS:
                raise RuntimeError('3 : VCS_SKETCH_OVER_CONSTRAINTS - Sketch geometry is over constrained')
        self.isDriving = driving
        sketch.log.append(('dimension', len(args)))

    def deleteMe(self):
        if self._driving and len(self.args) == 4:
            self.args[1].drivers.discard({1:'x', 2:'y', 0:'aligned'}[self.args[2]])
        self._driving = False
        self.sketch.log.append(('dimension_deleted',))
        return True

    @property
    def isDriving(self):
        return self._driving

    @isDriving.setter
    def isDriving(self, value):
        if value and not self._driving and len(self.args) == 4:
            a, b, orientation, _ = self.args
            axis = {1:'x', 2:'y', 0:'aligned'}[orientation]
            # A fixed/coincident coordinate or an existing driver removes this
            # degree of freedom. Reference dimensions do not remove another.
            if ((a.isFixed and b.isFixed) or axis in b.drivers):
                raise RuntimeError('VCS_SKETCH_OVER_CONSTRAINTS - Sketch geometry is over constrained')
            b.drivers.add(axis)
        self._driving = value


class BoundaryCurve:
    def __init__(self, points=None, circle=None):
        self.points, self.circle = points, circle
        self.evaluator = self

    def getParameterExtents(self):
        return True, 0, 1

    def getStrokes(self, low, high, tolerance):
        if not self.circle:
            return True, self.points
        c, r, start, sweep = self.circle
        step = 2*math.acos(max(-1, 1-tolerance/r))
        count = max(2, math.ceil(abs(sweep)/step))
        return True, [Point(c.x+r*math.cos(start+sweep*i/count),
                            c.y+r*math.sin(start+sweep*i/count),0) for i in range(count+1)]


class Profile:
    def __init__(self, sketch, label, loops, reference_loops=()):
        # reference_loops: indexes of loops made of reference (projected) sketch curves, like a face's outline.
        self.sketch, self.name = sketch, label
        self.area = 1.0
        self.profileLoops = Items([NS(profileCurves=Items([NS(geometry=c, sketchEntity=NS(isReference=i in reference_loops))
                                                           for c in loop])) for i, loop in enumerate(loops)])


    def areaProperties(self, accuracy=None):
        """Like Profile.areaProperties: the region's area and centroid in sketch space (cm, cm²), from its loops:
        the first loop is the outline, the others are holes. A profile without loop geometry keeps the old
        placeholder (area 1, centroid at the origin)."""
        rings = [ring for ring in (loop_points(loop) for loop in self.profileLoops) if len(ring) >= 3]
        if not rings:
            return NS(area=self.area, centroid=Point(0, 0, 0))
        total = sx = sy = 0.0
        for i, ring in enumerate(rings):
            a, cx, cy = ring_area(ring)
            sign = 1 if i == 0 else -1
            total += sign*abs(a)
            sx += sign*abs(a)*cx
            sy += sign*abs(a)*cy
        if abs(total) < 1e-15:
            return NS(area=0.0, centroid=Point(0, 0, 0))
        return NS(area=total, centroid=Point(sx/total, sy/total, 0))


def loop_points(loop):
    """The loop's boundary as one closed point ring: each curve stroked, chained end to start (reversed if needed)."""
    strokes = []
    for item in loop.profileCurves:
        curve = getattr(item, 'geometry', None)
        if curve is None or not hasattr(curve, 'getStrokes'):
            return []
        ok, points = curve.getStrokes(0, 1, 1e-4)
        if ok and points:
            strokes.append([(q.x, q.y) for q in points])
    if not strokes:
        return []
    close = lambda a, b: abs(a[0]-b[0]) < 1e-7 and abs(a[1]-b[1]) < 1e-7
    ring, rest = list(strokes[0]), strokes[1:]
    while rest:
        for j, stroke in enumerate(rest):
            if close(stroke[0], ring[-1]):
                ring += stroke[1:]
            elif close(stroke[-1], ring[-1]):
                ring += list(reversed(stroke))[1:]
            else:
                continue
            del rest[j]
            break
        else:
            return []
    if close(ring[0], ring[-1]):
        ring.pop()
    return ring


def ring_area(ring):
    """Signed shoelace area and centroid of a closed point ring."""
    a = cx = cy = 0.0
    for (x1, y1), (x2, y2) in zip(ring, ring[1:]+ring[:1]):
        cross = x1*y2-x2*y1
        a += cross
        cx += (x1+x2)*cross
        cy += (y1+y2)*cross
    a /= 2
    if abs(a) < 1e-15:
        return 0.0, 0.0, 0.0
    return a, cx/(6*a), cy/(6*a)


def projected_profiles(sketch):
    """A face sketch that projects an edge and draws lines closed by it (X04). Real Fusion (measured on X04a/b)
    makes two profiles: the drawn region, bounded by drawn lines and the projected edge, and the rest of the face,
    whose loop holds the drawn lines plus the face's other outline curves."""
    def curve(reference, token):
        return NS(geometry=None, sketchEntity=NS(isReference=reference, entityToken=token))
    drawn = [curve(False, 'drawn%d' % i) for i in range(3)]
    region = Profile(sketch, 'drawn_region', [])
    region.profileLoops = Items([NS(profileCurves=Items(drawn + [curve(True, sketch.projected_tokens[0])]))])
    rest = Profile(sketch, 'face_rest', [])
    rest.profileLoops = Items([NS(profileCurves=Items(drawn + [curve(True, 'outline%d' % i) for i in range(3)]))])
    rest.area = 5.0
    return Items([rest, region])


def polygon(points):
    return [BoundaryCurve([points[i-1],points[i]]) for i in range(len(points))]


def overlapping_rectangles(sketch, rectangles):
    """The regions of two overlapping rectangles: each one's own part and the overlap, as polygon loops."""
    xs = sorted({v for a, b in rectangles for v in (a.x, b.x)})
    ys = sorted({v for a, b in rectangles for v in (a.y, b.y)})
    classes = {}
    for x1, x2 in zip(xs, xs[1:]):
        for y1, y2 in zip(ys, ys[1:]):
            cx, cy = (x1+x2)/2, (y1+y2)/2
            key = tuple(min(a.x, b.x) < cx < max(a.x, b.x) and min(a.y, b.y) < cy < max(a.y, b.y) for a, b in rectangles)
            if any(key):
                classes.setdefault(key, []).append((x1, x2, y1, y2))
    result = Items()
    for key, cells in classes.items():
        edges = {}
        for x1, x2, y1, y2 in cells:
            corners = [(x1, y1), (x2, y1), (x2, y2), (x1, y2)]
            for i in range(4):
                edge = (corners[i], corners[(i+1) % 4])
                if (edge[1], edge[0]) in edges:
                    del edges[(edge[1], edge[0])]
                else:
                    edges[edge] = True
        following = {a: b for a, b in edges}
        start = next(iter(following))
        loop, here = [], start
        while True:
            loop.append(Point(here[0], here[1], 0))
            here = following[here]
            if here == start:
                break
        result.append(Profile(sketch, 'region%s' % (key,), [polygon(loop)]))
    return result



def line_regions(sketch):
    """The bounded regions of a network of straight sketch lines (construction lines left out), as point rings,
    like Fusion's profiles for a sketch drawn from lines: every closed cell of the network, the outside dropped.
    Lines are expected to meet at their endpoints (as drawn); lines crossing mid-span are not split here."""
    key = lambda q: (round(q.x, 9), round(q.y, 9))
    neighbours, where = {}, {}
    for line in sketch.sketchCurves.sketchLines:
        if getattr(line, 'isConstruction', False):
            continue
        a, b = line.startSketchPoint.geometry, line.endSketchPoint.geometry
        ka, kb = key(a), key(b)
        if ka == kb:
            continue
        where[ka], where[kb] = a, b
        neighbours.setdefault(ka, set()).add(kb)
        neighbours.setdefault(kb, set()).add(ka)
    angle = lambda u, v: math.atan2(v[1]-u[1], v[0]-u[0])
    ordered = {v: sorted(ns, key=lambda n: angle(v, n)) for v, ns in neighbours.items()}
    seen, cycles = set(), []
    for u in ordered:
        for v in ordered[u]:
            if (u, v) in seen:
                continue
            cycle, a, b = [], u, v
            while (a, b) not in seen:
                seen.add((a, b))
                cycle.append(a)
                around = ordered[b]
                # next edge: the one just clockwise of the way back, so the region stays on the left
                c = around[(around.index(a)-1) % len(around)]
                a, b = b, c
            if len(cycle) >= 3:
                cycles.append(cycle)
    signed = lambda cyc: sum(x1*y2-x2*y1 for (x1, y1), (x2, y2) in zip(cyc, cyc[1:]+cyc[:1]))/2
    return [[Point(where[k].x, where[k].y, 0) for k in cyc] for cyc in cycles if signed(cyc) > 1e-12]


def sketch_profiles(sketch):
    """Small independent region model: circle intersections and split rectangles.

    Intentionally not a general CAD solver. Exposes clipped boundary curves,
    never a contains/pick shortcut that could hide emitter selection mistakes.
    """
    circles = [e[1:] for e in sketch.entities if e[0]=='circle']
    rectangles = [e[1:] for e in sketch.entities if e[0]=='rectangle']
    result = Items()
    full_circle = lambda c,r: [BoundaryCurve(circle=(c,r,0,2*math.pi))]
    if len(circles)==2 and not rectangles:
        (a,ra),(b,rb) = circles
        d = a.distanceTo(b)
        if abs(ra-rb)<d<ra+rb:
            regions = {(True,False):[],(True,True):[],(False,True):[]}
            for i,(c,r) in enumerate(circles):
                other,ro = circles[1-i]
                heading = math.atan2(other.y-c.y,other.x-c.x)
                half = math.acos((r*r+d*d-ro*ro)/(2*r*d))
                for start,sweep,overlap in ((heading-half,2*half,True),
                                            (heading+half,2*math.pi-2*half,False)):
                    curve = BoundaryCurve(circle=(c,r,start,sweep))
                    inside = (True,overlap) if i==0 else (overlap,True)
                    outside = (False,overlap) if i==0 else (overlap,False)
                    regions[inside].append(curve)
                    if outside in regions:
                        regions[outside].append(curve)
            return Items([Profile(sketch,str(key),[curves]) for key,curves in regions.items()])
    if len(rectangles) == 2 and not circles:
        overlap = [min(max(a.x,b.x),max(c.x,d.x))-max(min(a.x,b.x),min(c.x,d.x)) for (a,b),(c,d) in [rectangles]] + \
                  [min(max(a.y,b.y),max(c.y,d.y))-max(min(a.y,b.y),min(c.y,d.y)) for (a,b),(c,d) in [rectangles]]
        if min(overlap) > 1e-9:
            return overlapping_rectangles(sketch, rectangles)
    for a,b in rectangles:
        xmin,xmax = sorted((a.x,b.x)); ymin,ymax = sorted((a.y,b.y))
        xs = {xmin,xmax}
        for line in sketch.sketchCurves.sketchLines:
            if getattr(line,'isConstruction',False):
                continue
            p,q = line.startSketchPoint.geometry,line.endSketchPoint.geometry
            if abs(p.x-q.x)<1e-9 and min(p.y,q.y)<=ymin and max(p.y,q.y)>=ymax and xmin<p.x<xmax:
                xs.add(p.x)
        xs = sorted(xs)
        for x1,x2 in zip(xs,xs[1:]):
            ys = {ymin,ymax}
            for line in sketch.sketchCurves.sketchLines:
                if getattr(line,'isConstruction',False):
                    continue
                p,q = line.startSketchPoint.geometry,line.endSketchPoint.geometry
                if abs(p.y-q.y)<1e-9 and min(p.x,q.x)<=x1 and max(p.x,q.x)>=x2 and ymin<p.y<ymax:
                    ys.add(p.y)
            ys = sorted(ys)
            for y1,y2 in zip(ys,ys[1:]):
                loops = [polygon([Point(x1,y1,0),Point(x2,y1,0),Point(x2,y2,0),Point(x1,y2,0)])]
                for c,r in circles:
                    if x1<c.x-r and c.x+r<x2 and y1<c.y-r and c.y+r<y2:
                        loops.append(full_circle(c,r))
                result.append(Profile(sketch,'cell%d'%len(result),loops))
    for c,r in circles:
        result.append(Profile(sketch,'circle%d'%len(result),[full_circle(c,r)]))
    if not result and not circles and not rectangles:
        for i, ring in enumerate(line_regions(sketch)):
            result.append(Profile(sketch, 'line_region%d' % i, [polygon(ring)]))
    if not result and (sketch.sketchCurves.sketchLines or any(e[0] == 'spline' for e in sketch.entities)
                       or sketch.curves):
        result.append(Profile(sketch,'line_profile',[]))
    return result


class Curves(NS):
    def __iter__(self):
        return iter(list(self.sketchLines)+list(self.sketchCircles)
                    +[c for c in self._curves if c not in self.sketchLines and c not in self.sketchCircles])


class Sketch:
    def __init__(self, log, plane):
        self.log, self.plane = log, plane
        self._direct = DESIGN_TYPE[0] == 0
        self.name = 'Sketch'
        self.isFullyConstrained = True
        self.originPoint = SketchPoint(Point(0, 0, 0))
        self.originPoint.isFixed = True
        self.entities = []
        self.projected_edges = False
        self.projected_tokens = []
        self.sketchPoints = Items()
        def point_add(p):
            log.append(('point', p.x, p.y, p.z))
            point = SketchPoint(p, sketch=self)
            def in_context(occurrence):
                point.occurrence = occurrence
                return point
            point.createForAssemblyContext = in_context
            self.sketchPoints.append(point)
            return point
        self.sketchPoints.add = point_add
        if not isinstance(plane, str):
            # Like Fusion, a sketch on a model face starts with the face's projected edges,
            # so its sketch points include the face corners, not only the points added.
            for corner in ((-1, -1), (1, -1), (1, 1), (-1, 1)):
                self.sketchPoints.append(NS(geometry=Point(corner[0], corner[1], 0), sketch=self, projected=True))
        lines = Items()
        lines.addTwoPointRectangle = self.rectangle
        lines.addByTwoPoints = self.line
        self.curves = Items()
        circles = Items()
        circles.addByCenterRadius = self.circle
        self.circles = circles
        owner = self

        class CurveSet(Curves):
            @property
            def count(self):
                return len(owner.curves)
        self.sketchCurves = CurveSet(sketchLines=lines, sketchCircles=circles,
                                     sketchArcs=NS(addByThreePoints=self.arc, addByCenterStartEnd=self.arc_center,
                                                   addFillet=self.fillet),
                                     sketchFittedSplines=NS(add=self.spline),
                                     item=lambda index: self.curves[index])
        self.sketchCurves._curves = self.curves
        self.geometricConstraints = NS(**{name: self.constraint(name) for name in
            ('addHorizontal', 'addVertical', 'addVerticalPoints', 'addHorizontalPoints', 'addCoincident', 'addFixed')})
        self.sketchDimensions = NS(addDistanceDimension=self.dimension, addDiameterDimension=self.dimension,
                                   addRadialDimension=self.dimension)

    @property
    def healthState(self):
        # Real Fusion: a sketch made in a direct design has no history entry; reading its health raises (F50b, 2707.1.23).
        if self._direct:
            raise RuntimeError('2 : InternalValidationError : iDcSketch')
        return ENUMS['FeatureHealthStates']['HealthyFeatureHealthState']

    @property
    def profiles(self):
        if self.projected_tokens and not isinstance(self.plane, str) and len(self.sketchCurves.sketchLines) == 3:
            return projected_profiles(self)
        result = sketch_profiles(self)
        rectangles = [e for e in self.entities if e[0] == 'rectangle']
        if not isinstance(self.plane, str) and rectangles and not self.projected_edges:
            # Measured on Fusion 2706.1.17: a sketch on a model face holds the face outline as reference curves,
            # so the face minus the drawn rectangle is a profile of its own (outer loop = the reference outline).
            a, b = rectangles[0][1:]
            outline = polygon([Point(-1, -1, 0), Point(1, -1, 0), Point(1, 1, 0), Point(-1, 1, 0)])
            inner = polygon([a, Point(b.x, a.y, 0), b, Point(a.x, b.y, 0)])
            result.append(Profile(self, 'face_ring', [inner, outline], reference_loops=(1,)))
        return result

    def frame(self):
        """(base plane name, world position along its axis) of a base or offset construction plane."""
        if isinstance(self.plane, str):
            return str(self.plane), 0
        if getattr(self.plane, 'base', None):
            return self.plane.base, self.plane.pos
        return 'XY', getattr(self.plane, 'z', 0)

    @property
    def xDirection(self):
        if isinstance(self.plane, PlanarFace):
            return self._face_axes()[0]
        return Point(*{'XY': (1, 0, 0), 'XZ': (1, 0, 0), 'YZ': (0, 1, 0)}[self.frame()[0]])

    @property
    def yDirection(self):
        if isinstance(self.plane, PlanarFace):
            return self._face_axes()[1]
        return Point(*{'XY': (0, 1, 0), 'XZ': (0, 0, 1), 'YZ': (0, 0, 1)}[self.frame()[0]])

    def _face_axes(self):
        axis = self.plane.axis
        first, second = [i for i in range(3) if i != axis]
        x, y = [0, 0, 0], [0, 0, 0]
        x[first] = 1
        y[second] = 1
        cross = (x[1]*y[2]-x[2]*y[1], x[2]*y[0]-x[0]*y[2], x[0]*y[1]-x[1]*y[0])
        if cross[axis] != self.plane.sign:
            y[second] = -1
        return Point(*x), Point(*y)

    def modelToSketchSpace(self, p):
        if isinstance(self.plane, PlanarFace) and self.plane.axis != 2:
            axis = self.plane.axis
            first, second = [i for i in range(3) if i != axis]
            xyz = (p.x, p.y, p.z)
            plane_at = self.plane.high[axis] if self.plane.sign == 1 else self.plane.low[axis]
            return Point(xyz[first], xyz[second], xyz[axis]-plane_at)
        base, pos = self.frame()
        if base == 'XZ':
            return Point(p.x, p.z, -(p.y-pos))
        if base == 'YZ':
            return Point(p.y, p.z, p.x-pos)
        return Point(p.x, p.y, p.z-pos)

    def normal(self):
        """(world axis index, sign) of the sketch normal."""
        if isinstance(self.plane, PlanarFace):
            return self.plane.axis, self.plane.sign
        return {'XY': (2, 1), 'XZ': (1, -1), 'YZ': (0, 1)}[self.frame()[0]]

    def sketchToModelSpace(self, p):
        if isinstance(self.plane, PlanarFace) and self.plane.axis != 2:
            axis = self.plane.axis
            first, second = [i for i in range(3) if i != axis]
            xyz = [0, 0, 0]
            xyz[first], xyz[second] = p.x, p.y
            xyz[axis] = self.plane.high[axis] if self.plane.sign == 1 else self.plane.low[axis]
            return Point(*xyz)
        base, pos = self.frame()
        if base == 'XZ':
            return Point(p.x, pos-p.z, p.y)
        if base == 'YZ':
            return Point(pos+p.z, p.x, p.y)
        return Point(p.x, p.y, pos)

    def line(self, a, b):
        # Like Fusion, an end may be a point of an earlier curve (joined) or a plain 3D point.
        joined = hasattr(a, 'geometry')
        start = a if joined else SketchPoint(a)
        a = a.geometry if joined else a
        self.log.append(('line', (a.x,a.y,a.z), (b.x,b.y,b.z)))
        line = NS(startSketchPoint=start, endSketchPoint=SketchPoint(b), isConstruction=False)
        self.sketchCurves.sketchLines.append(line)
        self.curves.append(line)
        return line

    def circle(self, center, radius):
        self.log.append(('circle', center.x,center.y, radius))
        self.entities.append(('circle',center,radius))
        circle = NS(centerSketchPoint=SketchPoint(center), radius=radius, isConstruction=False)
        self.circles.append(circle)
        return circle

    def arc(self, a, through, b):
        self.log.append(('arc', (a.x,a.y), (through.x,through.y), (b.x,b.y)))
        # Circle through the three points (2D, sketch units).
        d = 2*(a.x*(through.y-b.y)+through.x*(b.y-a.y)+b.x*(a.y-through.y))
        ux = ((a.x**2+a.y**2)*(through.y-b.y)+(through.x**2+through.y**2)*(b.y-a.y)+(b.x**2+b.y**2)*(a.y-through.y))/d
        uy = ((a.x**2+a.y**2)*(b.x-through.x)+(through.x**2+through.y**2)*(a.x-b.x)+(b.x**2+b.y**2)*(through.x-a.x))/d
        # Like Fusion, an arc is stored counter-clockwise: a clockwise a-through-b has b as its start point.
        clockwise = ((through.x-a.x)*(b.y-through.y)-(through.y-a.y)*(b.x-through.x)) < 0
        start, end = (b, a) if clockwise else (a, b)
        arc = NS(centerSketchPoint=SketchPoint(Point(ux, uy, 0)), startSketchPoint=SketchPoint(start),
                 endSketchPoint=SketchPoint(end), through=through, radius=math.hypot(a.x-ux, a.y-uy))
        self.curves.append(arc)
        return arc

    def fillet(self, first, first_point, second, second_point, radius):
        self.log.append(('sketch_fillet', radius))
        return NS(centerSketchPoint=SketchPoint(Point(0, 0, 0)), startSketchPoint=SketchPoint(Point(0, 0, 0)),
                  endSketchPoint=SketchPoint(Point(0, 0, 0)))

    def spline(self, points):
        self.log.append(('spline', len(points)))
        fit = Items([SketchPoint(p) for p in points])
        spline = Recorded(self.log, 'spline_property', fitPoints=fit)
        self.entities.append(('spline',))
        return spline

    def project(self, entity):
        self.log.append(('project',))
        self.projected_edges = True
        self.projected_tokens.append('projected%d' % len(self.projected_tokens))
        return Items([NS(entityToken=self.projected_tokens[-1])])

    def arc_center(self, centre, start, end):
        self.log.append(('arc_center', (centre.x,centre.y), (start.x,start.y), (end.x,end.y)))
        arc = NS(centerSketchPoint=SketchPoint(centre), startSketchPoint=SketchPoint(start),
                 endSketchPoint=SketchPoint(end), radius=math.dist((centre.x,centre.y),(start.x,start.y)))
        self.curves.append(arc)
        return arc

    def rectangle(self, a, b):
        self.log.append(('rectangle', (a.x, a.y, a.z), (b.x, b.y, b.z)))
        self.entities.append(('rectangle',a,b))
        points = [a, Point(b.x, a.y, 0), b, Point(a.x, b.y, 0)]
        points = [SketchPoint(p) for p in points]
        lines = Items([NS(startSketchPoint=points[i], endSketchPoint=points[(i+1) % 4]) for i in range(4)])
        self.sketchCurves.sketchLines.extend(lines)
        return lines

    def constraint(self, name):
        def call(*args):
            self.log.append((name,))
            if name == 'addFixed':
                args[0].isFixed = True
                for endpoint in ('startSketchPoint','endSketchPoint','centerSketchPoint'):
                    if hasattr(args[0],endpoint):
                        getattr(args[0],endpoint).isFixed = True
            elif name == 'addCoincident':
                first, second = args[0].geometry, args[1].geometry
                if math.dist((first.x, first.y), (second.x, second.y)) > 1e-6:
                    # What Fusion does when asked to move a placed end onto another place (measured on X06b).
                    raise RuntimeError('3 : failed to create offset: VCS_SKETCH_SOLVING_FAILED - Failed to solve.')
                args[0].isFixed = args[1].isFixed
                args[0].drivers.update(args[1].drivers)
            elif name in ('addHorizontalPoints','addVerticalPoints'):
                axis = 'y' if name=='addHorizontalPoints' else 'x'
                args[1].drivers.add(axis)
                point = args[1]
                return NS(deleteMe=lambda: point.drivers.discard(axis) or True)
            return True
        return call

    def dimension(self, *args):
        driving = args[4] if len(args)==5 else True
        args = args[:4] if len(args)==5 else args
        if len(args) == 4:  # addDistanceDimension; radial and diameter dimensions have no orientation
            validate_enum('DimensionOrientations', args[2])
        return Dimension(self,args,driving)


class Recorded(EnumProperties):
    def __init__(self, log, label, **values):
        object.__setattr__(self,'_log',log)
        object.__setattr__(self,'_label',label)
        super().__init__(**values)

    def __setattr__(self,name,value):
        if not name.startswith('_'):
            self._log.append((self._label,name,value))
        super().__setattr__(name,value)


class Input:
    def setThinExtrude(self, location, thickness):
        validate_enum('ThinExtrudeWallLocation', location)
        self.thin_thickness = number(thickness)
        self.thin_location = location
        self.log.append(('thin_extrude', location, thickness))
        return True

    def defineAsFreeMove(self, transform):
        self.transform = transform
        self.log.append(('free_move', transform.translation.x, transform.translation.y, transform.translation.z))
        return True

    def __setattr__(self, name, value):
        if name in {'tipAngle','directionTwoEntity','quantityTwo','distanceTwo','quantity','totalAngle',
                    'isSymmetric','insideThickness','isModeled','isFullLength','isRightHanded',
                    'threadLength','threadOffset','offset','angle','offsetZ','participantBodies','startExtent','isFlipped','isSolid'}:
            self.log.append(('input_property',name,value))
        object.__setattr__(self,name,value)

    def __init__(self, log):
        self.log = log
        self.edgeSetInputs = self
        self.chamferEdgeSets = self
        self.chamfer = None
        self.loftSections = Items()

    def setAsRigidJointMotion(self):
        self.log.append(('joint_rigid',))
        self.motion_kind, self.motion_dirs = 'rigid', ()
        return True

    def setAsRevoluteJointMotion(self, direction):
        validate_enum('JointDirections', direction)
        self.log.append(('joint_revolute',direction))
        self.motion_kind, self.motion_dirs = 'revolute', (direction,)
        self.motion_type = 1
        return True

    def setAsSliderJointMotion(self, direction):
        validate_enum('JointDirections', direction)
        self.log.append(('joint_slider',direction))
        self.motion_kind, self.motion_dirs = 'slider', (direction,)
        return True

    def setAsCylindricalJointMotion(self, direction):
        validate_enum('JointDirections', direction)
        self.log.append(('joint_cylindrical',direction))
        self.motion_kind, self.motion_dirs = 'cylindrical', (direction,)
        return True

    def setAsPinSlotJointMotion(self, rotation, slide):
        validate_enum('JointDirections', rotation)
        validate_enum('JointDirections', slide)
        self.log.append(('joint_pin_slot',rotation,slide))
        return True

    def setAsPlanarJointMotion(self, normal):
        validate_enum('JointDirections', normal)
        self.log.append(('joint_planar',normal))
        self.motion_kind, self.motion_dirs = 'planar', (normal,)
        self.motion_type = 5
        return True

    def setAsBallJointMotion(self, pitch, yaw):
        validate_enum('JointDirections', pitch)
        validate_enum('JointDirections', yaw)
        # Measured on Fusion 2706.1.17: only (pitch Z, yaw X) from a point anchor; every other pairing is refused.
        if (pitch, yaw) != (ENUMS['JointDirections']['ZAxisJointDirection'], ENUMS['JointDirections']['XAxisJointDirection']):
            raise RuntimeError('3 : Invalid parameter pitchDirection/yawDirection')
        self.log.append(('joint_ball',pitch,yaw))
        self.motion_kind, self.motion_dirs = 'ball', (pitch, yaw)
        return True

    def setOneSideExtent(self, extent, direction, taper='0 deg'):
        validate_enum('ExtentDirections', direction)
        self.extent, self.direction = extent, direction
        self.log.append(('extent', extent, direction))
        self.log.append(('taper', taper))
        return True

    def setTwoSidesExtent(self, first, second, taper1, taper2):
        self.second_extent = second
        self.extent, self.direction = first, 'two_sides'
        self.log.append(('two_extents', first,second,taper1,taper2))
        return True

    def setSymmetricExtent(self, distance, whole, taper):
        self.whole = whole
        self.extent, self.direction = distance, 'sym'
        self.log.append(('symmetric_extent',distance,whole,taper))
        return True

    def setTwoSideAngleExtent(self, first, second):
        self.log.append(('two_angles',first,second))
        return True

    def setAngleExtent(self, symmetric, angle):
        self.log.append(('angle', symmetric, angle))
        return True

    def setPositionBySketchPoints(self, points):
        self.points = points
        self.log.append(('hole_points', len(points)))
        return True

    def setAllExtent(self, direction):
        validate_enum('ExtentDirections', direction)
        self.log.append(('through_all', direction))
        return True

    def setDistanceExtent(self, depth):
        self.log.append(('hole_depth', depth, self.tipAngle))
        return True

    def setOneSideToExtent(self, face, match=None):
        self.log.append(('hole_to_face', getattr(getattr(face,'centroid',None),'z',face), match))
        return True

    def addConstantRadiusEdgeSet(self, edges, radius, tangent):
        self.log.append(('constant_fillet', len(edges), radius, tangent))
        return Recorded(self.log,'edge_property',continuity=0,tangencyWeight=NS(realValue=1))

    def addVariableRadiusEdgeSet(self, edges, start, end, tangent):
        self.log.append(('variable_fillet', len(edges), start, end, tangent))
        return Recorded(self.log,'edge_property',continuity=0,tangencyWeight=NS(realValue=1))

    def addEqualDistanceChamferEdgeSet(self, edges, distance, tangent):
        self.log.append(('equal_chamfer', len(edges), distance, tangent))
        return True

    def addTwoDistancesChamferEdgeSet(self, edges, d1, d2, flip, tangent):
        self.log.append(('two_chamfer', len(edges), d1, d2, flip, tangent))
        return True

    def addDistanceAndAngleChamferEdgeSet(self, edges, d1, angle, flip, tangent):
        self.log.append(('angle_chamfer', len(edges), d1, angle, flip, tangent))
        self.chamfer = (edges, number(d1), math.radians(number(angle)*10), flip)
        return True


VALUE_LIMITS = {'rotationValue': 'rotationLimits', 'slideValue': 'slideLimits', 'primarySlideValue': 'primarySlideLimits',
                'secondarySlideValue': 'secondarySlideLimits', 'pitchValue': 'pitchLimits', 'yawValue': 'yawLimits',
                'rollValue': 'rollLimits'}


def joint_limits(log, label):
    return Recorded(log, label, isMinimumValueEnabled=False, isMaximumValueEnabled=False, isRestValueEnabled=False,
                    minimumValue=0.0, maximumValue=0.0, restValue=0.0)


class JointMotion(Recorded):
    """A joint motion that, like the real API, keeps its old value without an error when the new one is outside an
    enabled limit, and that moves the first joint geometry's occurrence when it has point anchors."""
    def __setattr__(self, name, value):
        if name in VALUE_LIMITS:
            limits = getattr(self, VALUE_LIMITS[name])
            if ((limits.isMinimumValueEnabled and value < limits.minimumValue-1e-9)
                    or (limits.isMaximumValueEnabled and value > limits.maximumValue+1e-9)):
                self._log.append((self._label, name, value))
                return
        super().__setattr__(name, value)
        if name in VALUE_LIMITS and getattr(self, '_solve', None):
            self._solve()


def make_joint_motion(log, inp):
    motion = JointMotion(log, 'motion', rotationValue=0.0, slideValue=0.0, primarySlideValue=0.0, secondarySlideValue=0.0,
                         pitchValue=0.0, yawValue=0.0, rollValue=0.0,
                         rotationLimits=joint_limits(log, 'rotation_limit'), slideLimits=joint_limits(log, 'slide_limit'),
                         primarySlideLimits=joint_limits(log, 'primary_limit'),
                         secondarySlideLimits=joint_limits(log, 'secondary_limit'),
                         pitchLimits=joint_limits(log, 'pitch_limit'), yawLimits=joint_limits(log, 'yaw_limit'),
                         rollLimits=joint_limits(log, 'roll_limit'))
    one, two = (inp.args[0], inp.args[1]) if len(inp.args) > 1 else (None, None)
    if not (getattr(one, 'occurrence', None) is not None and getattr(two, 'occurrence', None) is not None):
        return motion
    moving, fixed = one.occurrence, two.occurrence
    local_one = one.sketch.sketchToModelSpace(one.geometry)
    local_two = two.sketch.sketchToModelSpace(two.geometry)
    frame = rotation_of(fixed.transform2)
    anchor = apply(frame, [local_two.x, local_two.y, local_two.z])
    anchor = [anchor[i]+fixed.transform2.cells[i][3] for i in range(3)]
    angle = getattr(inp, 'angle', '0 deg')
    base = mul(frame, turn_about('Z', float(str(angle).split()[0])))
    kind = getattr(inp, 'motion_kind', 'rigid')
    axes = [[frame[i][j] for i in range(3)] for j in range(3)]   # the joint frame's X, Y, Z
    direction = lambda d: axes[d] if d in (0, 1, 2) else axes[2]
    def solve():
        rotation, centre = base, list(anchor)
        if kind in ('revolute', 'cylindrical'):
            rotation = mul(turn_about(direction(inp.motion_dirs[0]), math.degrees(motion.rotationValue)), base)
        if kind in ('slider', 'cylindrical'):
            centre = [centre[i]+direction(inp.motion_dirs[0])[i]*motion.slideValue for i in range(3)]
        if kind == 'planar':
            rotation = mul(turn_about(direction(inp.motion_dirs[0]), math.degrees(motion.rotationValue)), base)
            centre = [centre[i]+axes[0][i]*motion.primarySlideValue+axes[1][i]*motion.secondarySlideValue for i in range(3)]
        if kind == 'ball':
            rotation = mul(mul(turn_about(axes[0], math.degrees(motion.yawValue)), turn_about(axes[2], math.degrees(motion.pitchValue))), base)
        carried = apply(rotation, [local_one.x, local_one.y, local_one.z])
        object.__setattr__(moving, 'transform2', matrix_from(rotation, [centre[i]-carried[i] for i in range(3)]))
    object.__setattr__(motion, '_solve', solve)
    solve()
    return motion


class FeatureCollection:
    def __init__(self, log, kind):
        self.log, self.kind = log, kind
        self.count = 0
        self.root = None

    def createInput(self, *args):
        if self.kind in ('extrude', 'revolve', 'loft', 'sweep'):
            validate_enum('FeatureOperations', args[-1])
        elif self.kind == 'rectangularPattern':
            validate_enum('PatternDistanceType', args[-1])
        self.log.append(('input', self.kind, *args[1:]))
        inp = Input(self.log)
        inp.args = args
        return inp

    createInput2 = createInput

    def createCountersinkInput(self, diameter, cs_diameter, angle):
        self.log.append(('countersink',diameter,cs_diameter,angle))
        return self.hole_input(diameter)

    def hole_input(self, diameter):
        inp = Input(self.log)
        inp.diameter = diameter
        return inp

    def createThreadInfo(self, internal, profile, designation, thread_class):
        self.log.append(('thread_info',internal,profile,designation,thread_class))
        return NS()

    def createSimpleInput(self, diameter):
        self.log.append(('simple_hole', diameter))
        return self.hole_input(diameter)

    def createCounterboreInput(self, diameter, cb_diameter, cb_depth):
        self.log.append(('counterbore', diameter, cb_diameter, cb_depth))
        return self.hole_input(diameter)

    def add(self, inp=None):
        self.count += 1
        self.log.append(('feature', self.kind))
        if self.kind == 'extrude' and getattr(inp.args[0], 'open_curve', None) is not None:
            a, b = inp.args[0].open_curve
            height = number(inp.extent) if isinstance(inp.extent, str) and inp.extent[0].isdigit() else 1
            half = height/2 if inp.direction == 'sym' else 0
            sheet = Body((a.x, a.y, -half), (b.x, b.y, height-half))
            sheet.isSolid = getattr(inp, 'isSolid', False)
            if sheet.isSolid:
                thickness = inp.thin_thickness
                low = -height if inp.direction == 'sym' and not inp.whole else -half
                if inp.direction == 'two_sides':
                    low = -number(inp.second_extent)
                high = height if inp.direction != 'sym' or not inp.whole else height/2
                offset = {0: 0, 1: -thickness/2, 2: -thickness}[inp.thin_location]
                sheet = Body((a.x, a.y+offset, low), (b.x, b.y+offset+thickness, high))
                sheet.mock_volume = (b.x-a.x)*thickness*(high-low)
            self.root.bRepBodies.append(sheet)
            self.log.append(('surface_extrude', inp.isSolid))
        elif self.kind == 'extrude':
            profiles = inp.args[0] if isinstance(inp.args[0],Items) else [inp.args[0]]
            self.log.append(('extrude_profiles',tuple(p.name for p in profiles)))
            profile = profiles[0]
            sketch = profile.sketch
            shapes = [e for e in sketch.entities if e[0] in ('rectangle', 'circle')]
            if not shapes:
                # Lines, arcs and splines: the mock has no solver. A polyline profile gives its bounding block
                # plus one face per axis-aligned segment; anything else is a generic block.
                if inp.args[1] == ENUMS['FeatureOperations']['NewBodyFeatureOperation']:
                    height = number(inp.extent) if isinstance(inp.extent, str) and inp.extent[0].isdigit() else 1
                    height *= -1 if inp.direction == ENUMS['ExtentDirections']['NegativeExtentDirection'] else 1
                    self.root.bRepBodies.append(self.polyline_body(sketch, height) or Body())
            elif sketch.entities and sketch.plane != 'XZ':
                entity = shapes[0]
                if entity[0] == 'rectangle':
                    a,b = [sketch.sketchToModelSpace(p) for p in entity[1:]]
                    height = number(inp.extent) if isinstance(inp.extent, str) and inp.extent[0].isdigit() else 1
                    height *= -1 if inp.direction == ENUMS['ExtentDirections']['NegativeExtentDirection'] else 1
                    axis, sign = sketch.normal()
                    pa, pb = [a.x, a.y, a.z], [b.x, b.y, b.z]
                    start = self.start_z(inp, pa[axis])
                    target = inp.extent[1] if isinstance(inp.extent, tuple) and inp.extent[0] == 'to' else None
                    if target is not None and (hasattr(getattr(target, 'geometry', None), 'x') or isinstance(target, Body)):
                        end = getattr(target.geometry if hasattr(target, 'geometry') else target.boundingBox.minPoint, 'xyz'[axis])
                        height = (end-start)/sign
                    low = [min(pa[i], pb[i]) for i in range(3)]
                    high = [max(pa[i], pb[i]) for i in range(3)]
                    low[axis], high[axis] = sorted((start, start+height*sign))
                    body = Body(tuple(low), tuple(high))
                    body.mock_volume = body.volume
                else:
                    _, c, r = entity
                    c = sketch.sketchToModelSpace(c)
                    c.z = self.start_z(inp,c.z)
                    height = number(inp.extent) if isinstance(inp.extent,str) and inp.extent != 'all' else 1
                    body = Body((c.x-r,c.y-r,c.z),(c.x+r,c.y+r,c.z+height))
                    body.faces = Items([f for f in body.faces if f.axis == 2])
                    body.faces.append(CylinderFace(c,r,c.z,c.z+height))
                    body.edges.extend(Items([CircleEdge(c, r, c.z), CircleEdge(c, r, c.z+height)]))
                if inp.args[1] == ENUMS['FeatureOperations']['NewBodyFeatureOperation']:
                    self.root.bRepBodies.append(body)
                elif inp.args[1] == ENUMS['FeatureOperations']['JoinFeatureOperation'] and entity[0] == 'rectangle' \
                        and self.root.bRepBodies:
                    # The joined solid's edges become edges of the body (later fillets pick them).
                    self.root.bRepBodies[0].edges.extend(body.edges)
                elif inp.args[1] == ENUMS['FeatureOperations']['CutFeatureOperation'] and entity[0] == 'rectangle':
                    # A rectangular pocket leaves a planar floor; the mock keeps no other pocket geometry.
                    z = start
                    floor = z + min(0, height)
                    self.root.bRepBodies[0].faces.append(PlanarFace((min(a.x, b.x), min(a.y, b.y), floor),
                                                                   (max(a.x, b.x), max(a.y, b.y), floor), 2, 1))
                    for x in (a.x, b.x):
                        for y in (a.y, b.y):
                            self.root.bRepBodies[0].edge((x, y, floor), (x, y, z))
                elif inp.args[1] == ENUMS['FeatureOperations']['CutFeatureOperation'] and entity[0] == 'circle':
                    self.root.bRepBodies[0].faces.append(CylinderFace(c,r,0,c.z,internal=True))
        if self.kind == 'revolve':
            self.root.bRepBodies.append(self.revolved_body(inp))
        elif self.kind in ('loft', 'sweep'):
            self.root.bRepBodies.append(Body())
        if self.kind == 'loft':
            self.log.append(('loft_sections', len(inp.loftSections), inp.isSolid))
        if self.kind == 'sweep':
            self.log.append(('sweep_path', inp.args[1].name if hasattr(inp.args[1], 'name') else 'path'))
        if self.kind in ('splitBody', 'splitFace'):
            self.log.append(('split', self.kind))
            if self.kind == 'splitBody':
                whole = inp.args[0]
                tool = inp.args[1]
                at = (tool.preciseBoundingBox.minPoint.x if hasattr(tool, 'preciseBoundingBox')
                      else getattr(tool, 'pos', None))
                low, high = whole.preciseBoundingBox.minPoint, whole.preciseBoundingBox.maxPoint
                axis = ('X' if hasattr(tool, 'preciseBoundingBox') else
                        {'XY': 'Z', 'XZ': 'Y', 'YZ': 'X'}.get(getattr(tool, 'base', 'YZ'), 'X')).lower()
                if at is None or not getattr(low, axis) < at < getattr(high, axis):
                    self.root.bRepBodies.append(Body())
                else:
                    self.root.bRepBodies.remove(whole)
                    lo = [low.x, low.y, low.z]
                    hi = [high.x, high.y, high.z]
                    lower_hi, upper_lo = hi[:], lo[:]
                    lower_hi['xyz'.index(axis)] = at
                    upper_lo['xyz'.index(axis)] = at
                    self.root.bRepBodies.append(Body(tuple(lo), tuple(lower_hi)))
                    self.root.bRepBodies.append(Body(tuple(upper_lo), tuple(hi)))
        if self.kind == 'mirror':
            self.log.append(('mirror', len(inp.args[0])))
            self.mirror_occurrences(inp)
        if self.kind == 'hole' and self.root.bRepBodies:
            for point in inp.points:
                c = point.sketch.sketchToModelSpace(point.geometry)
                self.root.bRepBodies[0].faces.append(CylinderFace(c,number(inp.diameter)/2,0,c.z,internal=True))
                self.root.bRepBodies[0].edges.append(CircleEdge(c, number(inp.diameter)/2, c.z))
        if self.kind == 'thread':
            self.log.append(('thread_options', inp.isModeled, inp.isFullLength,
                             getattr(inp,'isRightHanded',True),getattr(inp,'threadLength',None),getattr(inp,'threadOffset',None)))
        if self.kind in ('rectangularPattern','circularPattern','shell'):
            fields = ('directionTwoEntity','quantityTwo','distanceTwo','quantity','totalAngle','isSymmetric','insideThickness')
            self.log.append((self.kind+'_options',)+tuple((f,getattr(inp,f)) for f in fields if hasattr(inp,f)))
            self.pattern_occurrences(inp)
        if self.kind == 'move':
            for body in inp.args[0]:
                points = [apply(rotation_of(inp.transform), [v.geometry.x,v.geometry.y,v.geometry.z]) for v in body.vertices]
                points = [[p[i]+inp.transform.cells[i][3] for i in range(3)] for p in points]
                low = [min(p[i] for p in points) for i in range(3)]
                high = [max(p[i] for p in points) for i in range(3)]
                replacement = Body(low, high)
                replacement.mock_volume = body.getPhysicalProperties(ENUMS['CalculationAccuracy']['VeryHighCalculationAccuracy']).volume
                self.root.bRepBodies[self.root.bRepBodies.index(body)] = replacement
        if self.kind == 'remove':
            self.log.append(('remove_body',))
            self.root.bRepBodies.remove(inp)
        undo = self.chamfer_effect(inp) if self.kind == 'chamfer' else (lambda: None)
        obj = NS(name=self.kind,deleteMe=lambda: self.log.append(('delete', self.kind)) or undo() or True,
                 jointMotion=make_joint_motion(self.log, inp) if self.kind == 'joint' else Recorded(self.log,'motion',
                 rotationLimits=Recorded(self.log,'rotation_limit'),slideLimits=Recorded(self.log,'slide_limit')),
                 isSuppressed=False)
        if self.kind != 'jointOrigin':
            obj.healthState = ENUMS['FeatureHealthStates']['HealthyFeatureHealthState']
        if self.kind in ('extrude', 'sweep') and self.root.bRepBodies:
            obj.bodies = Items([self.root.bRepBodies[-1]])
        if self.kind == 'joint':
            obj.jointMotion.jointType = getattr(inp, 'motion_type', 0)
        if hasattr(self, 'root'):
            self.root.timeline.insert(obj)
        return obj

    def mirror_occurrences(self, inp):
        """Mirror of an occurrence makes a NEW component 'X(Mirror)' with the mirrored geometry baked in (measured on
        Fusion 2706.1.17); the plane is an offset construction plane whose `pos` is its world position (cm)."""
        plane = inp.args[1]
        axis = {'YZ': 0, 'XZ': 1, 'XY': 2}[getattr(plane, 'base', None) or str(plane)]
        pos = getattr(plane, 'pos', 0)
        for source in inp.args[0]:
            if not hasattr(source, 'component'):
                continue
            component = make_root(self.log)
            component.name = source.component.name+'(Mirror)'
            for body in source.bRepBodies:
                low, high = [list((b.minPoint.x, b.minPoint.y, b.minPoint.z)) for b in (body.preciseBoundingBox,)][0], \
                    list((body.preciseBoundingBox.maxPoint.x, body.preciseBoundingBox.maxPoint.y, body.preciseBoundingBox.maxPoint.z))
                low[axis], high[axis] = 2*pos-high[axis], 2*pos-low[axis]
                component.bRepBodies.append(Body(tuple(low), tuple(high)))
            make_occurrence(self.root, self.log, component, Matrix(), False)

    def pattern_occurrences(self, inp):
        """A pattern of occurrences makes more instances of the SAME component (measured on Fusion 2706.1.17)."""
        sources = [e for e in inp.args[0] if hasattr(e, 'component')]
        for source in sources:
            rotation, shift = rotation_of(source.transform2), [source.transform2.cells[i][3] for i in range(3)]
            if self.kind == 'circularPattern':
                count = int(float(str(inp.quantity)))
                step = float(str(inp.totalAngle).split()[0])/count
                for k in range(1, count):
                    turn = turn_about(inp.args[1], step*k)
                    make_occurrence(self.root, self.log, source.component,
                                    matrix_from(mul(turn, rotation), apply(turn, shift)), True).isGroundToParent = source.isGroundToParent
            else:
                axes = [(inp.args[1], int(inp.args[2]), number(inp.args[3]))]
                if getattr(inp, 'quantityTwo', None) is not None:
                    axes.append((getattr(inp, 'directionTwoEntity', None), int(float(str(inp.quantityTwo))), number(getattr(inp, 'distanceTwo', 0.0))))
                else:
                    # Real Fusion (2706.1.17, mini 512, 2026-11-24): a pattern of occurrences whose second direction is left
                    # unset gets a second direction of 3 at distance 0, so every copy is made three times over.
                    axes.append((None, 3, 0.0))
                grid = [[0.0, 0.0, 0.0]]
                for axis, count, spacing in axes:
                    unit = {'X': 0, 'Y': 1, 'Z': 2}.get(axis, 1)
                    grid = [[v+(n*spacing if i == unit else 0) for i, v in enumerate(point)] for point in grid for n in range(count)]
                for offset in grid[1:]:   # grid[0] is the source itself; every other place is a copy, even at distance 0
                    make_occurrence(self.root, self.log, source.component,
                                    matrix_from(rotation, [shift[i]+offset[i] for i in range(3)]), True
                                    ).isGroundToParent = source.isGroundToParent

    @staticmethod
    def revolved_body(inp):
        """A rectangle on XZ revolved about Z is a tube: its end faces are planar discs the size of the outside."""
        sketch = inp.args[0].sketch if hasattr(inp.args[0], 'sketch') else None
        rectangles = [e for e in getattr(sketch, 'entities', []) if e[0] == 'rectangle']
        if inp.args[1] != 'Z' or not rectangles or sketch.plane != 'XZ':
            return Body()
        points = [sketch.sketchToModelSpace(p) for p in rectangles[0][1:]]
        outer = max(abs(p.x) for p in points)
        low, high = sorted(p.z for p in points)
        return Body((-outer, -outer, low), (outer, outer, high))

    @staticmethod
    def polyline_body(sketch, height):
        lines = [c for c in sketch.curves if not hasattr(c, 'radius')]
        arcs = [c for c in sketch.curves if hasattr(c, 'radius')]
        if len(lines)+len(arcs) < 2 or (len(lines) < 3 and not arcs):
            return None
        axis, sign = sketch.normal()
        model = [[sketch.sketchToModelSpace(l.startSketchPoint.geometry), sketch.sketchToModelSpace(l.endSketchPoint.geometry)]
                 for l in lines]
        points = [p for pair in model for p in pair]
        for arc in arcs:
            points += [sketch.sketchToModelSpace(q.geometry if hasattr(q, 'geometry') else q)
                       for q in (arc.startSketchPoint, arc.endSketchPoint)]
            if hasattr(arc, 'through'):
                points.append(sketch.sketchToModelSpace(arc.through))
        coords = [[getattr(p, 'xyz'[i]) for p in points] for i in range(3)]
        low = [min(c) for c in coords]
        high = [max(c) for c in coords]
        start = low[axis]
        low[axis], high[axis] = sorted((start, start+height*sign))
        body = Body(tuple(low), tuple(high))
        if arcs:
            # The curved side replaces the block's flat sides.
            body.faces = Items([f for f in body.faces if f.axis == axis])
        if axis == 2:
            for arc in arcs:
                centre = sketch.sketchToModelSpace(arc.centerSketchPoint.geometry)
                body.faces.append(CylinderFace(centre, arc.radius, low[2], high[2]))
        flat = [i for i in range(3) if i != axis]
        area = sum(getattr(a, 'xyz'[flat[0]])*getattr(b, 'xyz'[flat[1]])-getattr(b, 'xyz'[flat[0]])*getattr(a, 'xyz'[flat[1]])
                   for a, b in model)
        for a, b in model:
            delta = [getattr(b, 'xyz'[i])-getattr(a, 'xyz'[i]) for i in flat]
            if min(abs(d) for d in delta) > 1e-9:
                continue            # sloped segments get no face in the mock
            run = 0 if abs(delta[0]) > 1e-9 else 1
            across = 1-run
            outward = (delta[run] > 0) == (area > 0)
            normal_axis = flat[across]
            face_low, face_high = list(low), list(high)
            position = getattr(a, 'xyz'[normal_axis])
            face_low[normal_axis] = face_high[normal_axis] = position
            for i in (flat[run],):
                lo, hi = sorted((getattr(a, 'xyz'[i]), getattr(b, 'xyz'[i])))
                face_low[i], face_high[i] = lo, hi
            # With counter-clockwise winding the outward normal of a run along +u is -v.
            direction = (-1 if run == 0 else 1) if outward else (1 if run == 0 else -1)
            if arcs and abs(area) < 1e-9 and hasattr(arcs[0], 'through'):
                # An open run closed by an arc: the flat side faces away from the arc.
                inside = getattr(sketch.sketchToModelSpace(arcs[0].through), 'xyz'[normal_axis])
                direction = -1 if inside > position else 1
            body.faces.append(PlanarFace(face_low, face_high, normal_axis, direction))
        return body

    def chamfer_effect(self, inp):
        """Pull the two faces of a distance-and-angle chamfer back from its edge. The mock's rule for which face
        the distance runs along is deliberately arbitrary (the face with the higher normal axis when not flipped),
        so the emitter must find out by measuring, as it must on real Fusion."""
        if not inp.chamfer:
            return lambda: None
        edges, distance, angle, flip = inp.chamfer
        edge = edges[0]
        faces = edge.faces
        primary, secondary = sorted(faces, key=lambda f: -f.axis)
        if flip:
            primary, secondary = secondary, primary
        saved = [(f, list(f.low), list(f.high)) for f in faces]
        a, b = edge.startVertex.geometry, edge.endVertex.geometry
        run = [i for i in range(3) if abs(getattr(a, 'xyz'[i])-getattr(b, 'xyz'[i])) > 1e-9][0]
        for face, amount in ((primary, distance), (secondary, distance*math.tan(angle))):
            t = [i for i in range(3) if i not in (run, face.axis)][0]
            coordinate = getattr(a, 'xyz'[t])
            if abs(coordinate-face.high[t]) < 1e-9:
                face.high[t] -= amount
            else:
                face.low[t] += amount
        def undo():
            for face, low, high in saved:
                face.low[:], face.high[:] = low, high
        return undo

    @staticmethod
    def start_z(inp, default):
        start = getattr(inp,'startExtent',None)
        if start is None:
            return default
        if start.kind == 'offset':
            return default+number(start.offset)
        return start.entity.z + getattr(start.entity, 'sign', 1)*number(start.offset)


def number(value):
    return float(str(value).split()[0])/10


class PlanarFace:
    def createForAssemblyContext(self, occurrence):
        return self  # mock occurrences have identity transforms
    def __init__(self, low, high, axis, sign):
        self.low, self.high, self.axis, self.sign = low, high, axis, sign
        normal = [0,0,0]; normal[axis] = sign
        self.geometry = NS(surfaceType=ENUMS['SurfaceTypes']['PlaneSurfaceType'],normal=Point(*normal))
        center = [(a+b)/2 for a,b in zip(low,high)]
        center[axis] = high[axis] if sign == 1 else low[axis]
        self.centroid = Point(*center)
        self.z = self.centroid.z
        self.evaluator = self
        self.appearance = None

    @property
    def boundingBox(self):
        low, high = list(self.low), list(self.high)
        low[self.axis] = high[self.axis] = self.high[self.axis] if self.sign == 1 else self.low[self.axis]
        return NS(minPoint=Point(*low), maxPoint=Point(*high))

    @property
    def area(self):
        spans = [self.high[i] - self.low[i] for i in range(3) if i != self.axis]
        return spans[0] * spans[1]

    @property
    def pointOnFace(self):
        center = [(a+b)/2 for a, b in zip(self.low, self.high)]
        center[self.axis] = self.high[self.axis] if self.sign == 1 else self.low[self.axis]
        return Point(*center)

    def getParameterAtPoint(self, point):
        return True, point

    def isParameterOnFace(self, p):
        return all(self.low[i]-1e-6 <= getattr(p,'xyz'[i]) <= self.high[i]+1e-6 for i in range(3))

    def getPointAtParameter(self, p):
        xyz = [p.x,p.y,p.z]
        xyz[self.axis] = getattr(self.centroid,'xyz'[self.axis])
        return True,Point(*xyz)

    def getNormalAtPoint(self, point):
        return True,self.geometry.normal


class CylinderFace:
    def createForAssemblyContext(self, occurrence):
        return self  # mock occurrences have identity transforms

    def __init__(self, center, radius, low, high, internal=False):
        self.center, self.radius, self.low, self.high, self.internal = center,radius,low,high,internal
        self.evaluator = self
        self.geometry = NS(surfaceType=ENUMS['SurfaceTypes']['CylinderSurfaceType'],origin=center,axis=Point(0,0,1),radius=radius)

    def getParameterAtPoint(self,p):
        return True,p

    def isParameterOnFace(self,p):
        return self.low-1e-6 <= p.z <= self.high+1e-6

    def getPointAtParameter(self,p):
        dx,dy = p.x-self.center.x,p.y-self.center.y
        length = math.hypot(dx,dy)
        if length == 0:
            return False,p
        return True,Point(self.center.x+dx/length*self.radius,self.center.y+dy/length*self.radius,p.z)

    def getNormalAtPoint(self,p):
        dx,dy = p.x-self.center.x,p.y-self.center.y
        length = math.hypot(dx,dy)
        sign = -1 if self.internal else 1
        return bool(length),Point(sign*dx/(length or 1),sign*dy/(length or 1),0)


class CircleEdge:
    def __init__(self, centre, radius, z):
        self.centre, self.radius, self.z = centre, radius, z
        self.geometry = NS(curveType=ENUMS['Curve3DTypes']['Circle3DCurveType'])
        self.startVertex = self.endVertex = None
        self.evaluator = self

    def createForAssemblyContext(self, occurrence):
        return self

    def getParameterAtPoint(self, point):
        return True, point

    def getPointAtParameter(self, point):
        dx, dy = point.x-self.centre.x, point.y-self.centre.y
        length = math.hypot(dx, dy) or 1
        return True, Point(self.centre.x+dx/length*self.radius, self.centre.y+dy/length*self.radius, self.z)

    def getTangent(self, point):
        dx, dy = point.x-self.centre.x, point.y-self.centre.y
        length = math.hypot(dx, dy) or 1
        return True, Point(-dy/length, dx/length, 0)


class Body:
    @property
    def volume(self):
        box = self.boundingBox
        return (box.maxPoint.x-box.minPoint.x)*(box.maxPoint.y-box.minPoint.y)*(box.maxPoint.z-box.minPoint.z)

    def __init__(self, low=(-1,-1.5,0), high=(1,1.5,1)):
        self.edges = Items()
        for axis in range(3):
            other = [i for i in range(3) if i != axis]
            for first in (low[other[0]],high[other[0]]):
                for second in (low[other[1]],high[other[1]]):
                    a,b = list(low),list(low)
                    a[other[0]]=b[other[0]]=first
                    a[other[1]]=b[other[1]]=second
                    b[axis] = high[axis]
                    self.edge(a,b)
        self.faces = Items([PlanarFace(list(low),list(high),axis,sign) for axis in range(3) for sign in (-1,1)])
        self.vertices = Items([NS(geometry=Point(x,y,z)) for x in (low[0],high[0]) for y in (low[1],high[1]) for z in (low[2],high[2])])
        self.appearance = None
        # Fusion gives every BRepBody a default name ("Body1", "Body2", ...) and a physical material.
        self.name = 'Body1'
        self.material = None
        self.isSolid = True
        self.isSheetMetal = False
        self.isLightBulbOn = True
        self.preciseBoundingBox = NS(minPoint=Point(*low),maxPoint=Point(*high))
        self.boundingBox = self.preciseBoundingBox  # BRepBody has both; the mock box is exact

    def createForAssemblyContext(self, occurrence):
        return self  # mock occurrences have identity transforms

    def edge(self,a,b):
        body = self
        class Edge:
            startVertex = NS(geometry=Point(*a))
            endVertex = NS(geometry=Point(*b))
            geometry = NS(curveType=ENUMS['Curve3DTypes']['Line3DCurveType'])
            @property
            def faces(self_):
                # The planar faces whose plane holds both ends of the edge.
                return Items([f for f in body.faces if isinstance(f, PlanarFace) and
                              all(abs(v[f.axis]-(f.high[f.axis] if f.sign == 1 else f.low[f.axis])) < 1e-9 for v in (a, b))])
        self.edges.append(Edge())

    def getPhysicalProperties(self,accuracy):
        validate_enum('CalculationAccuracy', accuracy)
        return NS(volume=getattr(self, "mock_volume", 6))


class PlaneInput:
    def __init__(self, log):
        self.log = log

    def setByOffset(self, base, offset):
        self.z = number(offset) + getattr(base,'z',0)
        self.base = str(base) if isinstance(base, str) else getattr(base, 'base', 'XY')
        sign = base.geometry.normal.x + base.geometry.normal.y + base.geometry.normal.z if isinstance(base, str) else 1
        self.pos = number(offset)*sign if isinstance(base, str) else number(offset)+getattr(base,'pos',0)
        self.log.append(('plane_offset',base if isinstance(base,str) else 'face',offset))
        return True

    def setByAngle(self, edge, angle, plane):
        self.log.append(('plane_angle',angle,plane))
        return True

    def setByTwoPlanes(self,a,b):
        self.log.append(('plane_midplane',))
        return True

    def setByTangent(self, face,angle,plane):
        self.log.append(('plane_tangent',angle,plane))
        return True

    def setByDistanceOnPath(self,path,distance):
        self.log.append(('plane_path',distance))
        return True


# ---- Sheet metal. Call names and the numbers that matter were measured on Fusion 2706.1.17; the mock has no solver,
# so it keeps only the edges, bounding boxes and faces the builder reads back.
class RuleValue:
    def __init__(self, expression, centimetres):
        self._expression, self.value = expression, centimetres

    @property
    def expression(self):
        return self._expression

    @expression.setter
    def expression(self, text):
        self._expression = text
        self.value = float(text.split()[0]) / 10 if text[0].isdigit() else self.value


class Rule:
    def __init__(self, name, log):
        self.log = log
        self.name = name
        self.thickness = RuleValue('2.50 mm', .25)
        self.bendRadius = RuleValue('Thickness', .25)
        self.reliefWidth = RuleValue('Thickness', .25)
        self.reliefDepth = RuleValue('Thickness * 0.5', .125)
        self.reliefRemnant = RuleValue('Thickness * 2.0', .5)
        self.gap = RuleValue('Thickness', .25)
        self.twoBendReliefSize = RuleValue('Thickness * 4.0', 1.0)
        self.kFactor = .44
        self.reliefShape = 0
        self.twoBendReliefShape = 3
        self.twoBendReliefPlacement = 0
        self.ready = True

    def __setattr__(self, name, value):
        if name in ('kFactor', 'reliefShape', 'twoBendReliefShape', 'twoBendReliefPlacement') and hasattr(self, 'ready'):
            group = {'reliefShape': 'BendReliefShapes', 'twoBendReliefShape': 'CornerTwoBendReliefShapeTypes',
                     'twoBendReliefPlacement': 'CornerTwoBendReliefPlacementTypes'}.get(name)
            if group:
                validate_enum(group, value)
            self.log.append(('rule_property', name, value))
        object.__setattr__(self, name, value)


class SheetMetalRules(Items):
    def __init__(self, log):
        super().__init__()
        self.log, self.first = log, True

    def addByCopy(self, existing, name):
        if not isinstance(existing, Rule) or name in [r.name for r in self]:
            raise RuntimeError('3 : invalid argument')
        self.append(Rule(name, self.log))
        self.log.append(('rule_copy', name))
        if self.first:
            self.first = False
            # Measured: the first copy into a new design is made, then the call raises.
            raise RuntimeError('2 : InternalValidationError : smDataRoot')
        return self[-1]

    def itemByName(self, name):
        return next((r for r in self if r.name == name), None)


class Override:
    def __init__(self, log, label, groups=()):
        self.log, self.label, self.groups = log, label, groups

    def setOverride(self, *values):
        for group, value in zip(self.groups, values):
            if group:
                validate_enum(group, value)
        self.log.append((self.label, *values))
        return True


class Definition:
    def __init__(self, edge, definitions):
        self.edge, self.definitions = edge, definitions

    def deleteMe(self):
        self.definitions.remove(self)


class EdgeDefinitions(Items):
    def addTwoOffsetsEdge(self, edge, one, two):
        item = Definition(edge, self)
        self.append(item)
        self.log.append(('two_offsets', one, two))
        return item


class SheetInput:
    def __init__(self, log, kind, edges=()):
        object.__setattr__(self, 'log', log)
        object.__setattr__(self, 'kind', kind)
        self.edges = list(edges)
        self.edgeDefinitions = EdgeDefinitions()
        self.edgeDefinitions.log = log
        for edge in self.edges:
            self.edgeDefinitions.append(Definition(edge, self.edgeDefinitions))
        self.bendRadiusOverride = Override(log, 'bend_radius_override')
        self.bendReliefOverride = Override(log, 'bend_relief_override', ('BendReliefShapes',))
        self.twoBendCornerOverride = Override(log, 'corner_override',
                                              ('CornerTwoBendReliefShapeTypes', None, 'CornerTwoBendReliefPlacementTypes'))

    def __setattr__(self, name, value):
        group = {'heightDatumType': 'FlangeHeightDatumTypes', 'bendPositionType': 'BendPositionTypes'}.get(name)
        if group:
            validate_enum(group, value)
        if name in ('angle', 'heightDatumType', 'bendPositionType'):
            self.log.append(('flange_property', name, value))
        object.__setattr__(self, name, value)

    def hem(self, name, edge, *values):
        validate_enum('BendPositionTypes', values[-1])
        self.log.append((name, *values[:-1]))
        self.hem_edge = edge
        return True

    def setFlatHem(self, edge, length, flipped, position):
        return self.hem('hem_flat', edge, length, flipped, position)

    def setOpenHem(self, edge, length, gap, flipped, position):
        return self.hem('hem_open', edge, length, gap, flipped, position)

    def setDoubleHem(self, edge, gap, length, setback, flipped, position):
        return self.hem('hem_double', edge, gap, length, setback, flipped, position)

    def setTeardropHem(self, edge, radius, length, gap, flipped, position):
        return self.hem('hem_teardrop', edge, radius, length, gap, flipped, position)

    def setRolledHem(self, edge, radius, angle, flipped, position):
        return self.hem('hem_rolled', edge, radius, angle, flipped, position)


def sheet_metal(root, log):
    def thickness():
        rule = getattr(root, 'activeSheetMetalRule', None)
        if rule is None:
            raise RuntimeError('3 : there is no active sheet-metal rule')
        return rule.thickness.value

    def feature(name, body):
        faces = Items([NS(boundingBox=NS(minPoint=Point(0, 0, 0), maxPoint=Point(1, 1, 1)))])
        return NS(name=name, faces=faces, bodies=Items([body]),
                  healthState=ENUMS['FeatureHealthStates']['HealthyFeatureHealthState'])

    class Flanges:
        def createBaseFlangeInput(self, profiles):
            if not isinstance(profiles, list):
                raise TypeError('createBaseFlangeInput takes a list of profiles')
            return SheetInput(log, 'base', profiles)

        def createEdgeFlangeInput(self, edges, distance):
            if not isinstance(edges, list):
                raise TypeError('createEdgeFlangeInput takes a list of edges')
            inp = SheetInput(log, 'edge', edges)
            inp.height = number(distance)
            return inp

        def createContourFlangeInput(self, profiles, distance):
            if not isinstance(profiles, list):
                raise TypeError('createContourFlangeInput takes a list of profiles')
            inp = SheetInput(log, 'contour', profiles)
            inp.width = number(distance)
            return inp

        def add(self, inp):
            log.append(('flange', inp.kind))
            if inp.kind == 'base' and not getattr(root, 'activeSheetMetalRule', None):
                root.activeSheetMetalRule = Rule('Default', log)
                root.activeSheetMetalRule.thickness.value = .2
            t = thickness()
            if inp.kind == 'base':
                sketch = inp.edges[0].sketch
                shape = next((e for e in sketch.entities if e[0] == 'rectangle'), None)
                if shape:
                    a, b = [sketch.sketchToModelSpace(p) for p in shape[1:]]
                else:
                    points = [sketch.sketchToModelSpace(v.geometry) for line in sketch.sketchCurves.sketchLines
                              for v in (line.startSketchPoint, line.endSketchPoint)]
                    a = Point(min(p.x for p in points), min(p.y for p in points), 0)
                    b = Point(max(p.x for p in points), max(p.y for p in points), 0)
                body = Body((min(a.x, b.x), min(a.y, b.y), -t if getattr(inp, 'orientation', 0) == 1 else 0), (max(a.x, b.x), max(a.y, b.y), 0 if getattr(inp, 'orientation', 0) == 1 else t))
                body.isSheetMetal = True
                root.bRepBodies.append(body)
                made = body
            elif inp.kind == 'contour':
                a, b = inp.edges[0].open_curve
                body = Body((min(a.x, b.x), 0, 0), (max(a.x, b.x), inp.width, max(a.z, b.z)))
                body.isSheetMetal = True
                root.bRepBodies.append(body)
                made = body
            else:
                made = root.bRepBodies[0]
                for edge in inp.edges:
                    a, b = edge.startVertex.geometry, edge.endVertex.geometry
                    inner = a.y - t if a.y > 0 else a.y + t
                    for y in (a.y, inner):
                        made.edge((a.x, y, inp.height), (b.x, y, inp.height))
            obj = feature('Flange', made)
            obj.twoBendCornerOverride = inp.twoBendCornerOverride
            obj.timelineObject = NS(rollTo=lambda before: True)
            return obj

    class Hems:
        def createHemFeatureInput(self):
            return SheetInput(log, 'hem')

        def add(self, inp):
            if not hasattr(inp, 'hem_edge'):
                raise RuntimeError('3 : the hem has no definition')
            log.append(('hem', inp.hem_edge.startVertex.geometry.y))
            return feature('Hem', root.bRepBodies[0])

    class Unfolds:
        def createInput(self, stationary):
            log.append(('unfold_stationary', stationary))
            return NS(stationaryFace=stationary)

        def add(self, inp):
            log.append(('unfold', inp.isUnfoldAllBends))
            return feature('Unfold', root.bRepBodies[0])

    class Refolds:
        def createInput(self, unfold):
            if unfold.name != 'Unfold':
                raise TypeError('Refold requires the Unfold feature')
            return NS(unfold=unfold)

        def add(self, inp):
            log.append(('refold', inp.unfold.name))
            return feature('Refold', root.bRepBodies[0])

    root.features.unfoldFeatures = Unfolds()
    root.features.refoldFeatures = Refolds()
    root.features.flangeFeatures = Flanges()
    root.features.hemFeatures = Hems()
    root.flatPattern = None

    def create_flat_pattern(face):
        if getattr(face, 'sign', None) != -1 or getattr(face, 'axis', None) != 2:
            raise RuntimeError('3 : the stationary face must be on the top or bottom of the sheet')
        body = root.bRepBodies[0]
        low, high = body.preciseBoundingBox.minPoint, body.preciseBoundingBox.maxPoint
        log.append(('flat_pattern',))
        root.flatPattern = NS(name='Flat Pattern', healthState=ENUMS['FeatureHealthStates']['HealthyFeatureHealthState'],
                              flatBody=NS(preciseBoundingBox=NS(minPoint=Point(0, 0, -.2), maxPoint=Point(high.x - low.x + 1, high.y - low.y + 1, 0))))
        return root.flatPattern
    root.createFlatPattern = create_flat_pattern


class Timeline:
    def __init__(self, log):
        self.log, self.items, self._marker = log, [], 0

    @property
    def count(self):
        return len(self.items)

    @property
    def markerPosition(self):
        return self._marker

    @markerPosition.setter
    def markerPosition(self, position):
        if not 0 <= position <= self.count:
            raise RuntimeError('Timeline marker out of range')
        self._marker = position
        self.log.append(('timeline_marker', position))

    def moveToEnd(self):
        self._marker = self.count
        self.log.append(('timeline_end',))

    def insert(self, obj):
        obj.timelineObject = Recorded(self.log, 'timeline_state', index=self._marker, isSuppressed=False)
        self.items.insert(self._marker, obj)
        self._marker += 1
        for index, item in enumerate(self.items):
            item.timelineObject.index = index
class ConstraintRows(Items):
    def createAlignDefinition(self, e1, e2, offset):
        return NS(e1=e1, e2=e2, offset=number(offset), isFlipped=False)

    def addAlign(self, e1, e2, offset):
        definition = self.createAlignDefinition(e1, e2, offset)
        self.append(definition)
        return definition

    def add(self, definition):
        self.append(definition)
        if hasattr(definition.e1, 'plane'):
            matrix = definition.e1.occurrence.transform2
            matrix.setCell(1, 3, -definition.offset)
        return NS(definition=definition)


class ConstraintSets(Items):
    def __init__(self, log):
        super().__init__()
        self.log = log

    def createInput(self):
        return NS(assemblyConstraintDefinitions=ConstraintRows())

    def add(self, inp):
        rows = ConstraintRows(inp.assemblyConstraintDefinitions)
        self.log.append(('constraint_set', len(rows)))
        obj = NS(name='Constraint 1', healthState=ENUMS['FeatureHealthStates']['HealthyFeatureHealthState'], assemblyConstraints=rows, timelineObject=NS(
            rollTo=lambda before: self.log.append(('constraint_roll', before))))
        self.append(obj)
        return obj


def make_root(log):
    class BasePlane(str):
        def createForAssemblyContext(self, occurrence):
            return NS(plane=str(self), occurrence=occurrence)
    def base_plane(name, normal):
        plane = BasePlane(name)
        plane.geometry = NS(normal=Point(*normal))
        return plane
    # Fusion's XZ plane normal points along -Y: an offset on it is measured the other way round.
    root = NS(name='Root',bRepBodies=Items(),xYConstructionPlane=base_plane('XY', (0, 0, 1)),
              xZConstructionPlane=base_plane('XZ', (0, -1, 0)), yZConstructionPlane=base_plane('YZ', (1, 0, 0)),
              xConstructionAxis='X',yConstructionAxis='Y',zConstructionAxis='Z')
    root.timeline = Timeline(log)
    def sketch_add(plane):
        log.append(('sketch',plane if isinstance(plane,str) else 'face'))
        sketch = Sketch(log,plane)
        if getattr(root, "design", None) is None or getattr(root.design, "designType", 1) != 0:
            root.timeline.insert(sketch)
        else:
            sketch.timelineObject = None
        return sketch
    root.sketches = NS(add=sketch_add)
    root.features = NS(**{k+'Features':FeatureCollection(log,k) for k in
        ('extrude','revolve','hole','fillet','chamfer','rectangularPattern','circularPattern','shell','thread',
         'loft','sweep','mirror','splitBody','splitFace','move')})
    for feature in vars(root.features).values():
        feature.root = root
    def create_path(curves, chain=True):
        log.append(('path_curves', len(curves) if isinstance(curves, list) else 1, chain))
        return curves
    root.features.createPath = create_path
    def plane_add(inp):
        return NS(name='Plane',healthState=ENUMS['FeatureHealthStates']['HealthyFeatureHealthState'],z=getattr(inp,'z',0),
                  base=getattr(inp,'base',None),pos=getattr(inp,'pos',0))
    root.constructionPlanes = NS(createInput=lambda:PlaneInput(log),add=plane_add)
    root.bRepBodies = BodyItems()
    root.features.removeFeatures = FeatureCollection(log,'remove')
    root.features.removeFeatures.root = root
    root.features.baseFeatures = NS(add=lambda: NS(startEdit=lambda: True, finishEdit=lambda: True))
    root.createOpenProfile = lambda curve, chain: (NS(open_curve=(curve[0].startSketchPoint.geometry, curve[-1].endSketchPoint.geometry))
                                                   if isinstance(curve, list) else
                                                   NS(open_curve=(curve.startSketchPoint.geometry, curve.endSketchPoint.geometry)))
    sheet_metal(root, log)
    root.joints = FeatureCollection(log,'joint')
    root.joints.root = root
    root.jointOrigins = FeatureCollection(log,'jointOrigin')
    root.jointOrigins.root = root
    root.assemblyConstraintSets = ConstraintSets(log)
    def axis_input():
        inp = NS()
        def set_edge(edge):
            inp.edge = edge
            return True
        inp.setByEdge = set_edge
        return inp
    root.constructionAxes = NS(createInput=axis_input, add=lambda inp:
        NS(createForAssemblyContext=lambda occ: NS(axis=inp.edge, occurrence=occ)))
    root.occurrences = Items()
    def occurrence_add(matrix):
        log.append(('component',))
        return make_occurrence(root, log, make_root(log), matrix, False)
    def occurrence_existing(component, matrix):
        log.append(('component_instance',))
        return make_occurrence(root, log, component, matrix, True)
    root.occurrences.addNewComponent = occurrence_add
    root.occurrences.addExistingComponent = occurrence_existing
    return root


class Matrix:
    def __init__(self):
        self.cells = [[1 if i == j else 0 for j in range(4)] for i in range(4)]

    def setCell(self, row, column, value):
        self.cells[row][column] = value
        return True

    def getCell(self, row, column):
        return self.cells[row][column]

    @property
    def translation(self):
        return Point(*[self.cells[i][3] for i in range(3)])

    @translation.setter
    def translation(self, vector):
        for i, value in enumerate((vector.x, vector.y, vector.z)):
            self.cells[i][3] = value

    def setToRotation(self, angle, axis, origin):
        """Rodrigues rotation about `axis` through `origin`; the origin is baked into the translation, as in Fusion."""
        length = math.hypot(axis.x, axis.y, axis.z)
        x, y, z = axis.x/length, axis.y/length, axis.z/length
        c, s_ = math.cos(angle), math.sin(angle)
        rotation = [[c+x*x*(1-c), x*y*(1-c)-z*s_, x*z*(1-c)+y*s_],
                    [y*x*(1-c)+z*s_, c+y*y*(1-c), y*z*(1-c)-x*s_],
                    [z*x*(1-c)-y*s_, z*y*(1-c)+x*s_, c+z*z*(1-c)]]
        point = (origin.x, origin.y, origin.z)
        for i in range(3):
            for j in range(3):
                self.cells[i][j] = rotation[i][j]
            self.cells[i][3] = point[i]-sum(rotation[i][k]*point[k] for k in range(3))
        return True

    def copy(self):
        other = Matrix()
        other.cells = [list(row) for row in self.cells]
        return other

    def determinant3(self):
        m = self.cells
        return (m[0][0]*(m[1][1]*m[2][2]-m[1][2]*m[2][1]) - m[0][1]*(m[1][0]*m[2][2]-m[1][2]*m[2][0])
                + m[0][2]*(m[1][0]*m[2][1]-m[1][1]*m[2][0]))


def matrix_from(rotation, translation):
    m = Matrix()
    for i in range(3):
        for j in range(3):
            m.cells[i][j] = rotation[i][j]
        m.cells[i][3] = translation[i]
    return m


def rotation_of(m):
    return [[m.cells[i][j] for j in range(3)] for i in range(3)]


def turn_about(axis, degrees):
    a = math.radians(degrees)
    c, s_ = math.cos(a), math.sin(a)
    if isinstance(axis, str):
        axis = {'X': (1, 0, 0), 'Y': (0, 1, 0), 'Z': (0, 0, 1)}[axis]
    x, y, z = axis
    return [[c+x*x*(1-c), x*y*(1-c)-z*s_, x*z*(1-c)+y*s_],
            [y*x*(1-c)+z*s_, c+y*y*(1-c), y*z*(1-c)-x*s_],
            [z*x*(1-c)-y*s_, z*y*(1-c)+x*s_, c+z*z*(1-c)]]


def mul(a, b):
    return [[sum(a[i][k]*b[k][j] for k in range(3)) for j in range(3)] for i in range(3)]


def apply(r, v):
    return [sum(r[i][k]*v[k] for k in range(3)) for i in range(3)]


def world_body(body, matrix):
    """The body's bounding box carried through a transform (the mock keeps boxes, not shapes)."""
    low, high = body.preciseBoundingBox.minPoint, body.preciseBoundingBox.maxPoint
    rotation = rotation_of(matrix)
    corners = [apply(rotation, [x, y, z]) for x in (low.x, high.x) for y in (low.y, high.y) for z in (low.z, high.z)]
    shift = [matrix.cells[i][3] for i in range(3)]
    new = Body(tuple(min(c[i] for c in corners)+shift[i] for i in range(3)),
               tuple(max(c[i] for c in corners)+shift[i] for i in range(3)))
    new.isSolid = body.isSolid
    return new


class Occurrence(Recorded):
    """A placed component. Its bodies are read in the placing frame (one level: a nested occurrence reports its own
    placement inside its parent, which is what the builder reads back)."""
    @property
    def bRepBodies(self):
        return BodyItemsView([world_body(b, self.transform2) for b in self.component.bRepBodies])


class BodyItemsView(Items):
    pass


def make_occurrence(root, log, component, matrix, existing):
    root.occurrences.counter = getattr(root.occurrences, 'counter', 0)+1
    index = sum(1 for o in root.occurrences if o.component is component)+1
    occurrence = Occurrence(log, 'occurrence_property', name='%s:%d' % (getattr(component, 'name', 'Occurrence'), index) if existing else 'Occurrence',
                            component=component, timelineObject=NS(isSuppressed=False), transform2=matrix.copy(),
                            isGroundToParent=bool(existing), entityToken='occ%d' % next(ENTITY_TOKENS))
    root.occurrences.append(occurrence)
    return occurrence


ENTITY_TOKENS = iter(range(1, 10**9))


class HelixWire:
    """A right-handed helix about an axis through the start of its first turn; a reflection makes it left-handed."""
    def __init__(self, origin, axis, start, pitch, turns):
        self.origin, self.axis, self.start, self.pitch, self.turns = origin, axis, start, pitch, turns
        self.mirrored = False
        self.isSolid = False
        self.isLightBulbOn = True
        wire = self
        class Evaluator:
            def getParameterExtents(self_):
                return True, 0.0, 1.0
            def getPointAtParameter(self_, t):
                # A quarter of a turn on, counter-clockwise about the axis seen from its tip when right-handed.
                a = [self_.vec(wire.start, wire.origin)[i] for i in range(3)]
                ax = [wire.axis.x, wire.axis.y, wire.axis.z]
                cross = [ax[1]*a[2]-ax[2]*a[1], ax[2]*a[0]-ax[0]*a[2], ax[0]*a[1]-ax[1]*a[0]]
                sign = -1 if wire.mirrored else 1
                return True, Point(*[wire.origin.xyz_[i]+sign*cross[i] for i in range(3)])
            @staticmethod
            def vec(p, o):
                return [p.x-o.x, p.y-o.y, p.z-o.z]
        self.edge = NS(evaluator=Evaluator())
        self.edges = Items([self.edge])


class Exports:
    def __init__(self, log):
        self.log = log
        self.fail = None

    def createFusionArchiveExportOptions(self, path):
        return ('f3d', path)

    def createSTEPExportOptions(self, path):
        return ('step', path)

    def createDXFFlatPatternExportOptions(self, path, flat_pattern):
        if not isinstance(path, str) or flat_pattern is None:
            raise TypeError('createDXFFlatPatternExportOptions takes the file name, then the flat pattern')
        return ('dxf', path)

    def execute(self, options):
        kind, path = options
        self.log.append(('export', kind, Path(path).name))
        if self.fail == kind:
            return False
        Path(path).write_text("ISO-10303-21;\nHEADER;\nFILE_NAME('file','date',('PRIVATE'),('PRIVATE'),'','','');\nENDSEC;\n" if kind == 'step' else 'mock archive')
        return True


# ---- Fusion Manufacture (CAM) double. Parameter names are the ones read from a real operation on 2706.1.17.
CAM_PARAMETER_NAMES = {
    'setup': ['job_stockOffsetSides', 'job_stockOffsetTop', 'job_stockOffsetBottom', 'wcs_origin_mode',
              'wcs_origin_boxPoint', 'wcs_orientation_mode', 'wcs_orientation_flipX', 'wcs_orientation_flipZ',
              'job_programName', 'job_programComment'],
    'operation': ['tool_number', 'tool_diameter', 'tool_spindleSpeed', 'tool_feedCutting', 'tool_feedPlunge',
                  'stepover', 'optimalLoad', 'maximumStepover', 'maximumStepdown', 'doMultipleDepths',
                  'useStockToLeave', 'stockToLeave', 'verticalStockToLeave', 'passAngle', 'breakThroughDepth',
                  'peckingDepth', 'drillTipThroughBottom', 'cycleType', 'holeMode', 'bottomHeight_mode',
                  'bottomHeight_offset', 'group_tabs', 'tabShape', 'tabWidth', 'tabHeight', 'tabPositioning',
                  'tabDistance', 'pockets', 'contours', 'holeFaces'],
}


class CamParameter:
    def __init__(self, log, owner, name, value=''):
        self.log, self.owner, self.name = log, owner, name
        self._expression = value
        outer = self
        class Value(NS):
            def __setattr__(inner, key, val):
                if key == 'value':
                    outer.log.append(('cam_value', outer.owner, outer.name, len(val)))
                super().__setattr__(key, val)
        self.value = Value(value=None, getCurveSelections=self.selections, applyCurveSelections=self.apply)
        self._selections = []

    def selections(self):
        owner = self
        class Selections(list):
            def createNewPocketSelection(inner):
                sel = NS(kind='pocket', inputGeometry=[]); inner.append(sel); return sel
            def createNewChainSelection(inner):
                sel = NS(kind='chain', inputGeometry=[]); inner.append(sel); return sel
        return Selections(self._selections)

    def apply(self, selections):
        self._selections = list(selections)
        self.log.append(('cam_select', self.owner, self.name, [(s.kind, len(s.inputGeometry)) for s in selections]))

    @property
    def expression(self):
        return self._expression

    @expression.setter
    def expression(self, value):
        self._expression = value
        self.log.append(('cam_param', self.owner, self.name, value))


class CamParameters:
    def __init__(self, log, owner, kind, defaults=None):
        self.params = {n: CamParameter(log, owner, n) for n in CAM_PARAMETER_NAMES[kind]}
        for name, value in (defaults or {}).items():
            self.params[name]._expression = value

    def itemByName(self, name):
        return self.params.get(name)


class CamOperation:
    def __init__(self, log, cam, strategy, tool):
        self.log, self.tool = log, tool
        self.strategy = strategy
        self.parameters = CamParameters(log, strategy, 'operation',
                                        {'tool_number': str(tool.number), 'tool_diameter': '%g mm' % tool.diameter})
        self.hasToolpath = self.isToolpathValid = False
        self.hasError = self.hasWarning = False
        self.error = self.warning = ''


class CamSetup:
    def __init__(self, log, cam):
        self.log, self.cam, self.name = log, cam, 'Setup'
        self.parameters = CamParameters(log, 'setup', 'setup')
        self.operations = NS(createInput=self.create_input, add=self.add)
        self.workCoordinateSystem = NS(asArray=self.matrix)
        self.models = []

    def create_input(self, strategy):
        if strategy not in ('face', 'adaptive2d', 'pocket2d', 'contour2d', 'drill', 'adaptive', 'parallel', 'scallop'):
            raise RuntimeError('unknown strategy ' + strategy)
        return NS(strategy=strategy, tool=None)

    def add(self, inp):
        if inp.tool is None:
            raise RuntimeError('operation input has no tool')
        op = CamOperation(self.log, self.cam, inp.strategy, inp.tool)
        self.cam.operations.append(op)
        self.log.append(('cam_operation', inp.strategy, inp.tool.number))
        return op

    def matrix(self):
        p = self.parameters.params
        side, top = (float(re.match(r'[-0-9.]+', p[n].expression).group()) for n in ('job_stockOffsetSides', 'job_stockOffsetTop'))
        bounds = self.cam.bounds
        lo = [bounds[0][0] - side, bounds[0][1] - side, bounds[0][2] - float(re.match(r'[-0-9.]+', p['job_stockOffsetBottom'].expression).group())]
        hi = [bounds[1][0] + side, bounds[1][1] + side, bounds[1][2] + top]
        point = p['wcs_origin_boxPoint'].expression.strip("'")
        face, index = point.split()
        flipped = p['wcs_orientation_flipZ'].expression == 'true'
        if flipped:
            # The stock box is laid out in the WCS: its top offset lies below the part when Z points down.
            lo[2], hi[2] = bounds[0][2] - top, bounds[1][2] + float(re.match(r'[-0-9.]+', p['job_stockOffsetBottom'].expression).group())
            z = lo[2] if face == 'top' else hi[2]
        else:
            z = hi[2] if face == 'top' else lo[2]
        corner = {'center': ((lo[0] + hi[0]) / 2, (lo[1] + hi[1]) / 2), '1': (lo[0], lo[1]), '2': (hi[0], lo[1]),
                  '3': (lo[0], hi[1]), '4': (hi[0], hi[1])}[index]
        # Fusion reports the matrix in millimetres.
        return [1, 0, 0, corner[0], 0, 1, 0, corner[1], 0, 0, -1 if flipped else 1, z, 0, 0, 0, 1]


class CamFuture:
    isGenerationCompleted = True


class Cam:
    def __init__(self, log, design):
        self.log, self.operations, self.design = log, [], design
        self.setups = NS(createInput=lambda kind: NS(kind=kind, models=None, stockMode=None), add=self.add_setup)
        self.ncPrograms = NS(createInput=self.nc_input, add=self.nc_add)
        self.fail_generation = None
        self.generated = []

    @property
    def bounds(self):
        box = self.design.rootComponent.bRepBodies[0].preciseBoundingBox
        return [[box.minPoint.x * 10, box.minPoint.y * 10, box.minPoint.z * 10],
                [box.maxPoint.x * 10, box.maxPoint.y * 10, box.maxPoint.z * 10]]

    def add_setup(self, inp):
        if not inp.models or inp.stockMode is None:
            raise RuntimeError('setup input needs models and a stock mode')
        setup = CamSetup(self.log, self)
        self.log.append(('cam_setup', len(inp.models)))
        return setup

    def generateToolpath(self, operation):
        if isinstance(operation, list):
            raise RuntimeError('generateToolpath takes one object')
        self.log.append(('cam_generate', operation.strategy))
        if self.fail_generation != operation.strategy:
            operation.hasToolpath = operation.isToolpathValid = True
        else:
            operation.error = 'Generated toolpath is empty'
        return CamFuture()

    def postProcessAll(self, *args):
        if len(args) != 1:
            raise RuntimeError('postProcessAll takes only the input')
        pi = args[0]
        self.log.append(('cam_post', Path(pi.postConfiguration).name))
        Path(pi.outputFolder, pi.programName + '.nc').write_text('%\nO' + pi.programName + '\nG21\nM30\n%\n')
        return True

    def nc_input(self):
        return NS(parameters=CamParameters(self.log, 'nc', 'nc'), operations=None, displayName='')

    def nc_add(self, inp):
        self.log.append(('cam_nc_program', len(inp.operations or [])))
        params = inp.parameters.params
        post = params['nc_program_post'].expression.strip("'")
        folder = params['nc_program_output_folder'].expression.strip("'")
        number = params['nc_program_name'].expression.strip("'")
        # Fusion reads a backslash in a quoted expression as an escape (seen on Windows, 2026.12): a post path written with
        # backslashes is not found, and an output folder written with them gets no file.
        if '\\' in post:
            raise RuntimeError('3 : Configuration file not found.')
        def post_process(options):
            self.log.append(('cam_post', Path(post).name))
            if '\\' in folder:
                return True
            Path(folder, number + '.nc').write_text('%\nO' + number + '\n(MOCK POST OUTPUT)\nG21\nG90\nM30\n%\n')
            return True
        return NS(postProcess=post_process, parameters=inp.parameters)


CAM_NC_NAMES = ['nc_program_name', 'nc_program_comment', 'nc_program_unit', 'nc_program_post',
                'nc_program_output_folder', 'nc_program_openInEditor']
CAM_PARAMETER_NAMES['nc'] = CAM_NC_NAMES


def make_cam_api(log, state):
    tool_numbers = {}
    def create_from_json(text):
        import json as _json
        data = _json.loads(text)
        log.append(('cam_tool_json', data['type'], data['geometry']['DC']))
        if 'n_ramp' not in data['start-values']['presets'][0]:
            raise ValueError('ramp spindle speed is zero')
        return NS(number=data['post-process']['number'], diameter=data['geometry']['DC'], data=data,
                  description=data['description'])
    class Library:
        def __init__(self): self.tools = []
        def add(self, tool): self.tools.append(tool); return True
        def toJson(self):
            import json as _json
            return _json.dumps({'data': [t.data for t in self.tools], 'version': 1})
    def post_input(name, post, folder, units):
        return NS(programName=name, postConfiguration=post, outputFolder=folder, units=units, isOpenInEditor=True)
    post_dir = Path(tempfile.mkdtemp(prefix='mock-fusion-app-'))
    (post_dir / 'PostEngine' / 'bin').mkdir(parents=True)
    (post_dir / 'PostEngine' / 'Data' / 'Posts').mkdir(parents=True)
    for name in ('fanuc.cps', 'haas.cps'):
        (post_dir / 'PostEngine' / 'Data' / 'Posts' / name).write_text('// mock post\n')
    manager = NS(postEnginePath=str(post_dir / 'PostEngine' / 'bin'))
    return NS(
        CAM=NS(cast=lambda product: product if isinstance(product, Cam) else None),
        OperationTypes=NS(MillingOperation=0),
        SetupStockModes=NS(RelativeBoxStock=1),
        Tool=NS(createFromJson=create_from_json),
        ToolLibrary=NS(createEmpty=Library),
        PostProcessInput=NS(create=post_input),
        PostOutputUnitOptions=NS(MillimetersOutput=1),
        CAMManager=NS(get=lambda: manager),
        NCProgramPostProcessOptions=NS(create=lambda: NS()))


def make_drawing_api(log):
    # adsk.drawing as read live on Fusion 2706.1.17 (mini 512, 2026-11-25): a preview API. DrawingManager.createDrawingInput
    # takes (design: DataFile, creationMode), so an unsaved local design (dataFile None) cannot start a drawing; Views has
    # only add(BaseViewInput) and createBaseViewInput (no projected, section or detail call). Every call is logged so a
    # test can prove the builder never makes one.
    class DrawingManager:
        def createDrawingInput(self, design, creationMode):
            log.append(('drawing_call', 'createDrawingInput'))
            if design is None or not hasattr(design, 'isCloudDataFile'):
                raise TypeError("in method 'DrawingManager_createDrawingInput', argument 2 of type 'adsk::core::Ptr< adsk::core::DataFile > const &'")
            return NS(creationMode=creationMode)
        def createDrawing(self, drawing_input):
            log.append(('drawing_call', 'createDrawing'))
            return None
    manager = DrawingManager()
    return NS(DrawingManager=NS(get=lambda: manager),
              DrawingCreationModes=NS(AutomaticDrawingCreationMode=0, ManualDrawingCreationMode=1))


def make_api():
    log = []
    root = make_root(log)
    def parameter_add(name,value,units,comment):
        log.append(('parameter',name,value,units,comment))
        return NS(name=name)
    def appearance_copy(source, name):
        log.append(('appearance', name))
        return NS(name=name)
    library = NS(name='Fusion Appearance Library', appearances=NS(itemByName=lambda name: NS(name=name)
                 if name.startswith('Paint - Enamel Glossy (') else None),
                 materials=NS(itemByName=lambda name: NS(name=name, id='steel')
                              if name == 'Steel' else None))
    library_rules = SheetMetalRules(log)
    library_rules.append(Rule('Steel (mm)', log))
    library_rules.itemByName = lambda name: next((r for r in library_rules if r.name == name), None)
    design = EnumProperties(timeline=NS(moveToEnd=lambda:log.append(('timeline_end',))), rootComponent=root, unitsManager=EnumProperties(), exportManager=Exports(log),
                designSheetMetalRules=SheetMetalRules(log), librarySheetMetalRules=library_rules,
                appearances=NS(addByCopy=appearance_copy),
                userParameters=NS(add=parameter_add),activateRootComponent=lambda:log.append(('activate_root',)))
    design.timeline = root.timeline
    root.design = design
    DESIGN_TYPE[0] = 1
    def set_suppressed(entities, flag):
        log.append(('suppress', len(entities), flag))
        for entity in entities:
            entity.timelineObject.isSuppressed = flag
        return True
    design.setSuppressed = set_suppressed
    def close(save):
        log.append(('close', save))
        return True
    state = NS(workspace='FusionSolidEnvironment', cam=None)
    def product(kind):
        if kind == 'CAMProductType':
            if state.workspace != 'CAMEnvironment':
                raise RuntimeError('2 : failed to find product')
            if state.cam is None:
                state.cam = Cam(log, design)
            return state.cam
        return design
    doc = NS(products=NS(itemByProductType=product), close=close)
    def add_doc(kind):
        validate_enum('DocumentTypes', kind)
        design.rootComponent = make_root(log)
        design.timeline = design.rootComponent.timeline
        design.designSheetMetalRules = SheetMetalRules(log)
        log.append(('document', kind))
        return doc
    def workspace(identifier):
        def activate():
            state.workspace = identifier
            log.append(('workspace', identifier))
            return True
        return NS(id=identifier, activate=activate)
    ui = NS(workspaces=NS(itemById=workspace), activeWorkspace=None)
    class Ui(NS):
        @property
        def activeWorkspace(self):
            return NS(id=state.workspace)
    ui = Ui(workspaces=ui.workspaces)
    app = NS(version='2.0.12345', documents=NS(add=add_doc), materialLibraries=[library], userInterface=ui)
    core = NS(Point3D=NS(create=Point), ValueInput=NS(createByString=lambda s: s, createByReal=lambda n:n),
              Matrix3D=NS(create=Matrix), Vector3D=NS(create=Point),
              ObjectCollection=NS(create=Items), Application=NS(get=lambda: app))
    fusion = NS(Design=NS(cast=lambda d: d),
                JointGeometry=NS(createByPoint=lambda p:p, createByPlanarFace=lambda face, edge, key: face,
                                 createByCurve=lambda edge, key: edge),
                TemporaryBRepManager=NS(get=lambda: NS(
                    createHelixWire=lambda origin, axis, start, pitch, turns, taper: HelixWire(origin, axis, start, pitch, turns),
                    transform=lambda wire, matrix: setattr(wire, 'mirrored', matrix.determinant3() < 0) or True)),
                DistanceExtentDefinition=NS(create=lambda v: v),
                OffsetStartDefinition=NS(create=lambda v:NS(kind='offset',offset=v)),
                FromEntityStartDefinition=NS(create=lambda e,v:NS(kind='entity',entity=e,offset=v)),
                ThroughAllExtentDefinition=NS(create=lambda:'all'),
                ToEntityExtentDefinition=NS(create=lambda plane,match:('to',plane,match)))
    for group in ENUMS:
        setattr(core if group in ('DocumentTypes', 'SurfaceTypes', 'Curve3DTypes') else fusion,
                group, enum_namespace(group))
    return NS(core=core, fusion=fusion, drawing=make_drawing_api(log), cam=make_cam_api(log, state), doEvents=lambda: None, SETTLE_SECONDS=0), app, design, log
