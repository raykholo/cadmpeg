"""Recipe spec of the FreeCAD-specific N family (62 designs), written to builders/spec/recipes/freecad-n.json.

The N recipes exist only in the booklet (they use FreeCAD's own Sketcher constraint types, PartDesign containers and
links), so they have no Inventor or Fusion twin to borrow. This file turns each recipe's text into data the runtime
builds (geometry with exact coordinates, constraints, pad, container layout) and into the expected volume and bounding
box. The expected values do NOT come from FreeCAD: every closed outline is sampled from its own formula (ellipse,
hyperbola, parabola, B-spline basis functions) and measured with the shoelace formula, so a wrong construction in the
builder cannot agree with itself.

Run `python3 builders/gen/freecad_n_spec.py` to rewrite the JSON; the test suite fails when the file is stale.
"""
import json
import math
from pathlib import Path

SPEC_PATH = Path(__file__).resolve().parents[1] / 'spec' / 'recipes' / 'freecad-n.json'
R2 = math.sqrt(2.0)
R3 = math.sqrt(3.0)
R15 = math.sqrt(15.0)
SAMPLES = 40000


# ---------------------------------------------------------------- outline sampling (the independent expected values)
def seg(p, q):
    return (lambda t: (p[0] + (q[0] - p[0]) * t, p[1] + (q[1] - p[1]) * t), 0.0, 1.0)


def ellipse_curve(c, a, b, rot, t0, t1):
    cr, sr = math.cos(rot), math.sin(rot)
    return (lambda t: (c[0] + a * math.cos(t) * cr - b * math.sin(t) * sr,
                       c[1] + a * math.cos(t) * sr + b * math.sin(t) * cr), t0, t1)


def hyperbola_curve(c, a, b, t0, t1):
    return (lambda t: (c[0] + a * math.cosh(t), c[1] + b * math.sinh(t)), t0, t1)


def parabola_curve(vertex, focal, u0, u1):
    return (lambda u: (vertex[0] + u * u / (4.0 * focal), vertex[1] + u), u0, u1)


def basis(i, p, knots, t):
    """Cox-de Boor basis function N(i, p) at t on an expanded knot vector."""
    if p == 0:
        last = len(knots) - 1
        if knots[i] <= t < knots[i + 1]:
            return 1.0
        return 1.0 if t == knots[last] and knots[i] < knots[i + 1] == knots[last] else 0.0
    out = 0.0
    d1 = knots[i + p] - knots[i]
    if d1:
        out += (t - knots[i]) / d1 * basis(i, p - 1, knots, t)
    d2 = knots[i + p + 1] - knots[i + 1]
    if d2:
        out += (knots[i + p + 1] - t) / d2 * basis(i + 1, p - 1, knots, t)
    return out


def nurbs_curve(poles, weights, mults, knots, degree):
    full = []
    for k, m in zip(knots, mults):
        full += [float(k)] * m
    ws = weights or [1.0] * len(poles)

    def at(t):
        num = [0.0, 0.0]
        den = 0.0
        for i, (p, w) in enumerate(zip(poles, ws)):
            n = basis(i, degree, full, t) * w
            num[0] += n * p[0]
            num[1] += n * p[1]
            den += n
        return (num[0] / den, num[1] / den)
    return (at, float(knots[0]), float(knots[-1]))


def periodic_quadratic(poles):
    """Uniform periodic quadratic B-spline: segment k blends poles k, k+1, k+2 (cyclic)."""
    n = len(poles)

    def at(t):
        k = min(int(t), n - 1)
        s = t - k
        w = ((1 - s) ** 2 / 2.0, (-2 * s * s + 2 * s + 1) / 2.0, s * s / 2.0)
        ps = [poles[(k + j) % n] for j in range(3)]
        return (sum(w[j] * ps[j][0] for j in range(3)), sum(w[j] * ps[j][1] for j in range(3)))
    return (at, 0.0, float(n))


def circle_curve(c, r, t0, t1):
    return (lambda t: (c[0] + r * math.cos(t), c[1] + r * math.sin(t)), t0, t1)


def outline(curves):
    pts = []
    for fn, t0, t1 in curves:
        n = SAMPLES
        for k in range(n):
            pts.append(fn(t0 + (t1 - t0) * k / n))
        pts.append(fn(t1))
    return pts


def area_bbox(curves):
    pts = outline(curves)
    area = 0.0
    for i in range(len(pts) - 1):
        area += pts[i][0] * pts[i + 1][1] - pts[i + 1][0] * pts[i][1]
    area += pts[-1][0] * pts[0][1] - pts[0][0] * pts[-1][1]
    xs, ys = [p[0] for p in pts], [p[1] for p in pts]
    return abs(area) / 2.0, (min(xs), min(ys), max(xs), max(ys))


def expect_for(curves, length, reverse=False):
    area, (x0, y0, x1, y1) = area_bbox(curves)
    z0, z1 = (-length, 0.0) if reverse else (0.0, float(length))
    return {'volume': round(area * length, 5), 'bbox': [[round(x0, 5), round(y0, 5), z0], [round(x1, 5), round(y1, 5), z1]]}


# ---------------------------------------------------------------- spec pieces
def C(t, *g, v=None, **kw):
    row = {'t': t, 'g': list(g)}
    if v is not None:
        row['v'] = v
    row.update(kw)
    return row


def line(a, b, construction=False):
    row = {'t': 'line', 'a': list(a), 'b': list(b)}
    if construction:
        row['construction'] = True
    return row


def rect_lines(x0, y0, x1, y1):
    """Four lines counter-clockwise from the lower-left corner; each ends where the next starts."""
    return [line((x0, y0), (x1, y0)), line((x1, y0), (x1, y1)), line((x1, y1), (x0, y1)), line((x0, y1), (x0, y0))]


def rect_joins(base):
    return [C('Coincident', base + i, 2, base + (i + 1) % 4, 1) for i in range(4)]


def rect_axes(base):
    return [C('Horizontal', base), C('Vertical', base + 1), C('Horizontal', base + 2), C('Vertical', base + 3)]


def rect_curves(x0, y0, x1, y1):
    return [seg((x0, y0), (x1, y0)), seg((x1, y0), (x1, y1)), seg((x1, y1), (x0, y1)), seg((x0, y1), (x0, y0))]


def op(name, params):
    return {'type': 'app_specific', 'app': 'FreeCAD', 'op': name, 'params': params}


def sketch_pad(rid, title, geometry, constraints, curves, length, reverse=False, fully=True, **extra):
    params = {'geometry': geometry, 'constraints': constraints, 'pad': {'length': length, 'reversed': reverse},
              'fully_constrained': fully}
    params.update(extra)
    return {'id': rid, 'title': title, 'scripted': True, 'why_not': '', 'kind': 'part',
            'ops': [op('n_sketch_pad', params)], 'expect': expect_for(curves, length, reverse)}


def blocked(geometry, curves, rid, title, length=5, **extra):
    return sketch_pad(rid, title, geometry, [C('Block', i) for i in range(len(geometry))], curves, length, **extra)


# ---------------------------------------------------------------- N01-N09: Block-fixed curves, pad 5
def n01_09():
    out = []
    pi = math.pi
    for v, rot in (('a', 0.0), ('b', math.radians(30))):
        g = [{'t': 'ellipse', 'c': [0, 0], 'a': 20, 'b': 10, 'rot': rot}]
        out.append(blocked(g, [ellipse_curve((0, 0), 20, 10, rot, 0, 2 * pi)], 'N01' + v,
                           'Ellipse 20 by 10' + (', major axis turned 30 degrees' if v == 'b' else '')))
    for v, (t0, t1) in (('a', (0.0, pi / 2)), ('b', (pi / 2, 2 * pi))):
        g = [{'t': 'ellipse_arc', 'c': [0, 0], 'a': 20, 'b': 10, 'rot': 0, 't0': t0, 't1': t1},
             line((20 * math.cos(t1), 10 * math.sin(t1)), (20 * math.cos(t0), 10 * math.sin(t0)))]
        curves = [ellipse_curve((0, 0), 20, 10, 0, t0, t1), seg((20 * math.cos(t1), 10 * math.sin(t1)), (20 * math.cos(t0), 10 * math.sin(t0)))]
        out.append(blocked(g, curves, 'N02' + v, 'Elliptical arc ' + ('0 to pi/2' if v == 'a' else 'pi/2 to 2pi') + ' closed by its chord'))
    for v, deg in (('a', 2), ('b', 3)):
        spline = {'t': 'bspline', 'poles': [[0, 0], [10, 20], [20, 0]], 'mults': [3, 3], 'knots': [0, 1], 'degree': 2, 'periodic': False}
        if deg == 3:
            spline['elevate_to'] = 3
        g = [spline, line((20, 0), (0, 0))]
        curves = [nurbs_curve([(0, 0), (10, 20), (20, 0)], None, [3, 3], [0, 1], 2), seg((20, 0), (0, 0))]
        out.append(blocked(g, curves, 'N03' + v, 'Quadratic B-spline' + (' elevated to degree 3' if deg == 3 else '') + ' closed by a line'))
    sq = [[-10, -10], [10, -10], [10, 10], [-10, 10]]
    out.append(blocked([{'t': 'bspline', 'poles': sq, 'mults': [1, 1, 1, 1, 1], 'knots': [0, 1, 2, 3, 4], 'degree': 2, 'periodic': True}],
                       [periodic_quadratic([tuple(p) for p in sq])], 'N04a', 'Periodic quadratic B-spline'))
    out[-1]['expect']['volume_by'] = 'tessellation'
    out.append(blocked([{'t': 'bspline', 'poles': sq, 'mults': [1, 1, 1, 1, 1], 'knots': [0, 1, 2, 3, 4], 'degree': 2, 'periodic': True}],
                       [periodic_quadratic([tuple(p) for p in sq])], 'N04b', 'Periodic quadratic B-spline, pad 6', length=6))
    out[-1]['expect']['volume_by'] = 'tessellation'
    cp = sq + [[-10, -10]]
    out.append(blocked([{'t': 'bspline', 'poles': cp, 'mults': [3, 1, 1, 3], 'knots': [0, 1, 2, 3], 'degree': 2, 'periodic': False}],
                       [nurbs_curve([tuple(p) for p in cp], None, [3, 1, 1, 3], [0, 1, 2, 3], 2)], 'N04c', 'Clamped quadratic B-spline'))
    out[-1]['expect']['volume_by'] = 'tessellation'
    for v, lim in (('a', math.log(2)), ('b', math.log(3))):
        ends = [(10 * math.cosh(lim), -5 * math.sinh(lim)), (10 * math.cosh(lim), 5 * math.sinh(lim))]
        g = [{'t': 'hyperbola_arc', 'c': [0, 0], 'a': 10, 'b': 5, 't0': -lim, 't1': lim}, line(ends[1], ends[0])]
        out.append(blocked(g, [hyperbola_curve((0, 0), 10, 5, -lim, lim), seg(ends[1], ends[0])], 'N05' + v,
                           'Hyperbola arc, limit ln ' + ('2' if v == 'a' else '3') + ', closed by its chord'))
    for v, f in (('a', 2.0), ('b', 4.0)):
        xe = 64.0 / (4 * f)
        g = [{'t': 'parabola_arc', 'vertex': [0, 0], 'focal': f, 'u0': -8, 'u1': 8}, line((xe, 8), (xe, -8))]
        out.append(blocked(g, [parabola_curve((0, 0), f, -8, 8), seg((xe, 8), (xe, -8))], 'N06' + v,
                           'Parabola, focal length %g, trimmed at y = -8 and 8' % f))
    for v, a in (('a', 20.0), ('b', 25.0)):
        g = [{'t': 'ellipse_arc', 'c': [0, 0], 'a': a, 'b': 10, 'rot': 0, 't0': -pi / 2, 't1': pi / 2},
             line((0, 10), (-20, 10)), line((-20, 10), (-20, -10)), line((-20, -10), (0, -10))]
        curves = [ellipse_curve((0, 0), a, 10, 0, -pi / 2, pi / 2), seg((0, 10), (-20, 10)), seg((-20, 10), (-20, -10)), seg((-20, -10), (0, -10))]
        out.append(blocked(g, curves, 'N07' + v, 'Right half of an ellipse, semi-major %g, closed through (-20, +-10)' % a))
    for v, r in (('a', 10.0), ('b', 12.0)):
        out.append(blocked([{'t': 'circle', 'c': [0, 0], 'r': r}], [circle_curve((0, 0), r, 0, 2 * pi)], 'N08' + v, 'Circle radius %g' % r))
    for v, (t0, t1) in (('a', (0.0, pi / 2)), ('b', (pi / 2, 2 * pi))):
        p0, p1 = (10 * math.cos(t0), 10 * math.sin(t0)), (10 * math.cos(t1), 10 * math.sin(t1))
        g = [{'t': 'arc', 'c': [0, 0], 'r': 10, 'a0': t0, 'a1': t1}, line(p1, p0)]
        out.append(blocked(g, [circle_curve((0, 0), 10, t0, t1), seg(p1, p0)], 'N09' + v,
                           'Circle arc ' + ('0 to pi/2' if v == 'a' else 'pi/2 to 2pi') + ' closed by its chord'))
    return out


# ---------------------------------------------------------------- N10-N18: PartDesign containers and links
def structure(rid, title, expect, **params):
    return {'id': rid, 'title': title, 'scripted': True, 'why_not': '', 'kind': 'part',
            'ops': [op('n_structure', params)], 'expect': expect}


def box_expect(boxes):
    """Volume and bbox of axis-aligned boxes [(x0, y0, z0, x1, y1, z1)] that do not overlap."""
    vol = sum((b[3] - b[0]) * (b[4] - b[1]) * (b[5] - b[2]) for b in boxes)
    lo = [min(b[i] for b in boxes) for i in range(3)]
    hi = [max(b[i + 3] for b in boxes) for i in range(3)]
    return {'volume': float(vol), 'bbox': [lo, hi]}


def moved(box, d):
    return (box[0] + d[0], box[1] + d[1], box[2] + d[2], box[3] + d[0], box[4] + d[1], box[5] + d[2])


def n10_18():
    out = []
    rect = (0, 0, 10, 20, 5)    # x0, y0, x1, y1, pad
    sketch_cons = lambda w, h: rect_joins(0) + rect_axes(0) + [C('Coincident', 0, 1, -1, 1), C('DistanceX', 0, 1, 0, 2, v=w, name='width'),
                                                                C('DistanceY', 3, 2, 3, 1, v=h, name='height')]
    for v, w in (('a', 40), ('b', 50)):
        out.append(structure('N10' + v, 'Pad length = Sketch.Constraints.width / 2, width %d' % w, box_expect([(0, 0, 0, w, 20, w / 2)]),
                             layout='expression_pad', geometry=rect_lines(0, 0, w, 20), constraints=sketch_cons(w, 20),
                             expression='Sketch.Constraints.width / 2', length=w / 2.0))
    for v, w in (('a', 30), ('b', 45)):
        out.append(structure('N11' + v, 'Sketch width from spreadsheet Dimensions.w = %d mm' % w, box_expect([(0, 0, 0, w, 20, 10)]),
                             layout='spreadsheet_width', geometry=rect_lines(0, 0, w, 20), constraints=sketch_cons(w, 20),
                             sheet={'name': 'Dimensions', 'cell': 'B1', 'alias': 'w', 'value': w}, expression='Dimensions.w', length=10))
    unit = (0, 0, 0, 10, 20, 5)
    for v, pp in (('a', (100, 20, 5)), ('b', (120, 20, 5))):
        # Body at (2, 3, 0); Part at pp, rotated 90 degrees about Z: (x, y) -> (-y, x)
        bx = moved(unit, (2, 3, 0))
        xs = [-bx[4] + pp[0], -bx[1] + pp[0]]
        ys = [bx[0] + pp[1], bx[3] + pp[1]]
        out.append(structure('N12' + v, 'Body in a Part container, Part at %s turned 90 degrees' % (list(pp),),
                             {'volume': 1000.0, 'bbox': [[xs[0], ys[0], 5.0], [xs[1], ys[1], 10.0]]},
                             layout='part_body', rect=list(rect), body=[2, 3, 0], part=list(pp), part_turn=90))
    for v, hide in (('a', None), ('b', 1)):
        out.append(structure('N13' + v, 'Document group holding two Bodies' + (', the second hidden' if hide else ''),
                             box_expect([moved(unit, (2, 3, 0)), moved(unit, (32, 3, 0))]),
                             layout='group_bodies', rect=list(rect), bodies=[[2, 3, 0], [32, 3, 0]], hide=hide))
    for v, lp in (('a', (32, 3, 0)), ('b', (52, 3, 0))):
        out.append(structure('N14' + v, 'Body and a link to it at %s' % (list(lp),), box_expect([moved(unit, (2, 3, 0)), moved(unit, lp)]),
                             layout='body_link', rect=list(rect), body=[2, 3, 0], link=list(lp)))
    for v, p2 in (('a', 200), ('b', 250)):
        out.append(structure('N15' + v, 'Two Part containers, second at x = %d' % p2,
                             box_expect([moved(unit, (102, 3, 0)), moved(unit, (32 + p2, 3, 0))]),
                             layout='parts', rect=list(rect), bodies=[[2, 3, 0], [32, 3, 0]], parts=[[100, 0, 0], [p2, 0, 0]]))
    for v, plane in (('a', 'YZ'), ('b', 'XZ')):
        out.append(structure('N16' + v, 'Plate with a boss mirrored about ' + plane,
                             box_expect([(-20, -15, 0, 20, 15, 4), (5, 5, 4, 10, 10, 10) if plane == 'YZ' else (5, 5, 4, 10, 10, 10),
                                         (-10, 5, 4, -5, 10, 10) if plane == 'YZ' else (5, -10, 4, 10, -5, 10)]),
                             layout='boss', plate=[-20, -15, 20, 15], plate_pad=4, boss=[5, 5, 10, 10], boss_pad=6, mirror=plane, pattern=None))
    for v, occ in (('a', 2), ('b', 3)):
        boxes = [(-20, -30, 0, 20, 30, 4)]
        for k in range(occ):
            y0 = -20 + 10 * k
            boxes += [(5, y0, 4, 10, y0 + 5, 10), (-10, y0, 4, -5, y0 + 5, 10)]
        out.append(structure('N17' + v, 'Plate with a boss in one MultiTransform: mirror YZ, then %d along +Y pitch 10' % occ, box_expect(boxes),
                             layout='boss', plate=[-20, -30, 20, 30], plate_pad=4, boss=[5, -20, 10, -15], boss_pad=6, mirror='YZ',
                             pattern={'occurrences': occ, 'pitch': 10}))
    for v, h in (('a', 4), ('b', 8)):
        src = (0, 0, 0, 20, 10, h)
        res = (0, 0, h, 10, 6, h + 5)
        out.append(structure('N18' + v, 'Body built on a hidden SubShapeBinder of the top face of a source Body (pad %d)' % h, box_expect([src, res]),
                             layout='binder', source=[0, 0, 20, 10], source_pad=h, result=[0, 0, 10, 6], result_pad=5))
    return out


# ---------------------------------------------------------------- N30-N40: exact coordinates with constraints
def n30_40():
    out = []
    pi = math.pi
    # N30: 12 x 8 rectangle starting at (x0, 0)
    for v, x0 in (('a', 4), ('b', -4)):
        cons = rect_joins(0) + [C('Horizontal', 0), C('Parallel', 2, 0), C('Perpendicular', 3, 0), C('Vertical', 1),
                                C('PointOnObject', 0, 1, -1), C('Distance', 0, 1, 0, 2, v=12), C('Distance', 2, 2, 0, v=8),
                                C('DistanceX', -1, 1, 0, 1, v=x0)]
        out.append(sketch_pad('N30' + v, '12 x 8 rectangle starting at (%d, 0)' % x0, rect_lines(x0, 0, x0 + 12, 8), cons,
                              rect_curves(x0, 0, x0 + 12, 8), 2))
    # N31: 6 x 3 rectangle placed from a reference point at (3, 2)
    for v, (dx, dy) in (('a', (-8, -6)), ('b', (8, -6)), ('c', (-8, 6))):
        x0, y0 = 3 + dx, 2 + dy
        geo = rect_lines(x0, y0, x0 + 6, y0 + 3) + [{'t': 'point', 'p': [3, 2], 'construction': True}]
        cons = rect_joins(0) + rect_axes(0) + [C('DistanceX', 0, 1, 0, 2, v=6), C('DistanceY', 3, 2, 3, 1, v=3),
                                               C('DistanceX', -1, 1, 4, 1, v=3), C('DistanceY', -1, 1, 4, 1, v=2),
                                               C('DistanceX', 4, 1, 0, 1, v=dx), C('DistanceY', 4, 1, 0, 1, v=dy)]
        out.append(sketch_pad('N31' + v, '6 x 3 rectangle from reference point (3, 2): DistanceX %d, DistanceY %d' % (dx, dy), geo, cons,
                              rect_curves(x0, y0, x0 + 6, y0 + 3), 2))
    # N32: right triangle with the hypotenuse of 10 at an angle from +X
    for v, ang in (('a', 30), ('b', -30), ('c', 120)):
        t = math.radians(ang)
        px, py = 10 * math.cos(t), 10 * math.sin(t)
        geo = [line((0, 0), (px, py)), line((px, py), (px, 0)), line((px, 0), (0, 0))]
        cons = [C('Coincident', 0, 1, -1, 1), C('Coincident', 0, 2, 1, 1), C('Coincident', 1, 2, 2, 1), C('Coincident', 2, 2, 0, 1),
                C('Angle', -1, 0, v=ang, deg=True), C('Distance', 0, v=10), C('Vertical', 1), C('PointOnObject', 2, 1, -1)]
        out.append(sketch_pad('N32' + v, 'Right triangle, hypotenuse of 10 at %+d degrees' % ang, geo, cons,
                              [seg((0, 0), (px, py)), seg((px, py), (px, 0)), seg((px, 0), (0, 0))], 2))
    # N33: capsule; b mirrors it so the right center sits at DistanceX -8
    for v, s in (('a', 1), ('b', -1)):
        cx = 8 * s
        if s == 1:
            left = {'t': 'arc', 'c': [0, 0], 'r': 2, 'a0': pi / 2, 'a1': 3 * pi / 2}
            right = {'t': 'arc', 'c': [cx, 0], 'r': 2, 'a0': -pi / 2, 'a1': pi / 2}
            top_a, top_b, bot_a, bot_b = (0, 2), (cx, 2), (0, -2), (cx, -2)
            joins = [C('Tangent', 2, 1, 0, 1), C('Tangent', 2, 2, 1, 2), C('Tangent', 3, 1, 0, 2), C('Tangent', 3, 2, 1, 1)]
        else:
            left = {'t': 'arc', 'c': [0, 0], 'r': 2, 'a0': -pi / 2, 'a1': pi / 2}
            right = {'t': 'arc', 'c': [cx, 0], 'r': 2, 'a0': pi / 2, 'a1': 3 * pi / 2}
            top_a, top_b, bot_a, bot_b = (0, 2), (cx, 2), (0, -2), (cx, -2)
            joins = [C('Tangent', 2, 1, 0, 2), C('Tangent', 2, 2, 1, 1), C('Tangent', 3, 1, 0, 1), C('Tangent', 3, 2, 1, 2)]
        geo = [left, right, line(top_a, top_b), line(bot_a, bot_b), {'t': 'circle', 'c': [cx / 2.0, 3], 'r': 1, 'construction': True}]
        cons = joins + [C('Equal', 0, 1), C('Horizontal', 2), C('Tangent', 2, 4), C('Block', 4), C('Coincident', 0, 3, -1, 1), C('DistanceX', 0, 3, 1, 3, v=cx)]
        arcs = [circle_curve((0, 0), 2, -pi / 2, pi / 2), circle_curve((cx, 0), 2, pi / 2, 3 * pi / 2)] if s == -1 else \
               [circle_curve((0, 0), 2, pi / 2, 3 * pi / 2), circle_curve((cx, 0), 2, -pi / 2, pi / 2)]
        order = [arcs[0], seg(bot_a, bot_b), arcs[1], seg(top_b, top_a)] if s == 1 else [arcs[0], seg(top_a, top_b), arcs[1], seg(bot_b, bot_a)]
        out.append(sketch_pad('N33' + v, 'Capsule, right center DistanceX %d' % cx, geo, cons, order, 2))
    # N34: triangle with the base symmetric about a vertical construction line
    for v, lx in (('a', 2), ('b', -2)):
        b0, b1, ap = (lx - 4, 1), (lx + 4, 1), (lx, 7)
        geo = [line(b0, b1), line(b1, ap), line(ap, b0), line((lx, 0), (lx, 10), construction=True)]
        cons = [C('Coincident', 0, 2, 1, 1), C('Coincident', 1, 2, 2, 1), C('Coincident', 2, 2, 0, 1),
                C('Vertical', 3), C('DistanceX', -1, 1, 3, 1, v=lx), C('Symmetric', 0, 1, 0, 2, 3), C('PointOnObject', 1, 2, 3),
                C('Distance', 0, v=8), C('DistanceY', -1, 1, 0, 1, v=1), C('DistanceY', -1, 1, 1, 2, v=7)]
        out.append(sketch_pad('N34' + v, 'Triangle, base symmetric about the line x = %d' % lx, geo, cons,
                              [seg(b0, b1), seg(b1, ap), seg(ap, b0)], 2, fully=False, free_note="the construction line's two end heights"))
    # N35: annulus
    for v, cx in (('a', -7), ('b', 7)):
        geo = [{'t': 'circle', 'c': [cx, 0], 'r': 5}, {'t': 'circle', 'c': [cx, 0], 'r': 2}]
        cons = [C('Radius', 0, v=5), C('Diameter', 1, v=4), C('Diameter', 0, v=10, driving=False), C('Radius', 1, v=2, driving=False),
                C('Coincident', 0, 3, 1, 3), C('DistanceX', -1, 1, 0, 3, v=cx), C('PointOnObject', 0, 3, -1)]
        row = sketch_pad('N35' + v, 'Annulus, center DistanceX %d' % cx, geo, cons, [circle_curve((cx, 0), 5, 0, 2 * pi)], 2)
        row['expect']['volume'] = round(math.pi * (25 - 4) * 2, 5)
        out.append(row)
    # N36: blocked circle; a and b differ in the pad direction, c needs a Lock constraint that FreeCAD does not have
    for v, rev in (('a', False), ('b', True)):
        out.append(sketch_pad('N36' + v, 'Blocked circle, pad ' + ('toward -Z' if rev else 'toward +Z'), [{'t': 'circle', 'c': [-6, 2], 'r': 3}],
                              [C('Block', 0)], [circle_curve((-6, 2), 3, 0, 2 * pi)], 2, reverse=rev))
    out.append({'id': 'N36c', 'title': 'Circle with Lock instead of Block', 'scripted': False, 'kind': 'part', 'ops': [], 'expect': {},
                'why_not': ('FreeCAD\'s Sketcher has no Lock constraint type to replace Block with (its constraint types are Coincident, Horizontal, '
                            'Vertical, Parallel, Tangent, Distance, DistanceX, DistanceY, Angle, Perpendicular, Radius, Diameter, Equal, '
                            'PointOnObject, Symmetric, InternalAlignment, SnellsLaw, Block and Weight); the Lock command only adds a DistanceX '
                            'and a DistanceY on one point, which would leave the circle radius free, so it is not the recipe\'s constraint '
                            'swapped in and the recipe\'s own "where that constraint type exists" condition is not met')})
    # N37: refraction. Interface and incident ray are blocked construction lines; the refracted ray closes the triangle.
    for v, ratio in (('a', 2), ('b', -2)):
        sx = 8.0 / R15 * (1 if ratio > 0 else -1)
        geo = [line((-10, 0), (10, 0), True), line((-5, 5 * R3), (0, 0), True), line((0, 0), (sx, -8)), line((sx, -8), (0, -8)), line((0, -8), (0, 0))]
        cons = [C('Block', 0), C('Block', 1), C('Coincident', 1, 2, 2, 1), C('SnellsLaw', 1, 2, 2, 1, 0, v=ratio), C('Coincident', 2, 2, 3, 1), C('Coincident', 3, 2, 4, 1),
                C('Coincident', 4, 2, 2, 1), C('Horizontal', 3), C('Vertical', 4), C('DistanceY', -1, 1, 2, 2, v=-8)]
        out.append(sketch_pad('N37' + v, 'Refracted ray, SnellsLaw ratio %+d' % ratio, geo, cons,
                              [seg((0, 0), (sx, -8)), seg((sx, -8), (0, -8)), seg((0, -8), (0, 0))], 2))
    # N38: rational quadratic B-spline quarter disc; the pole circles are the exposed internal geometry
    for v, sgn in (('a', 1), ('b', -1)):
        poles = [(4, 0), (4, 4 * sgn), (0, 4 * sgn)]
        w = [1.0, 1.0 / R2, 1.0]
        geo = [{'t': 'bspline', 'poles': [list(p) for p in poles], 'weights': w, 'mults': [3, 3], 'knots': [0, 1], 'degree': 2, 'periodic': False},
               line((0, 4 * sgn), (0, 0)), line((0, 0), (4, 0))]
        cons = [C('Coincident', 0, 2, 1, 1), C('Coincident', 1, 2, 2, 1), C('Coincident', 2, 2, 0, 1), C('Coincident', 1, 2, -1, 1),
                C('Vertical', 1), C('Horizontal', 2), C('Weight', 'pole:0:1', v=w[1]),
                C('Horizontal', 'pole:0:1', 3, 'pole:0:2', 3), C('DistanceY', 'pole:0:0', 3, 'pole:0:1', 3, v=4 * sgn)]
        curves = [nurbs_curve(poles, w, [3, 3], [0, 1], 2), seg((0, 4 * sgn), (0, 0)), seg((0, 0), (4, 0))]
        out.append(sketch_pad('N38' + v, 'Rational B-spline quarter disc, middle pole DistanceY %+d' % (4 * sgn), geo, cons, curves, 2,
                              fully=False, free_note='the x positions of the first two poles', expose=[0]))
    # N39: ellipse driven through its internal-alignment diameters
    for v, ang in (('a', 30), ('b', -30)):
        t = math.radians(ang)
        c = (6 * math.cos(t), 6 * math.sin(t))
        n = (-math.sin(t), math.cos(t))
        geo = [{'t': 'ellipse', 'c': list(c), 'a': 6, 'b': 3, 'rot': t},
               line((0, 0), (12 * math.cos(t), 12 * math.sin(t)), True),
               line((c[0] - 3 * n[0], c[1] - 3 * n[1]), (c[0] + 3 * n[0], c[1] + 3 * n[1]), True)]
        cons = [C('InternalAlignment:EllipseMajorDiameter', 1, 0), C('InternalAlignment:EllipseMinorDiameter', 2, 0),
                C('Coincident', 1, 1, -1, 1), C('Distance', 1, v=12), C('Angle', -1, 1, v=ang, deg=True), C('Distance', 2, v=6)]
        out.append(sketch_pad('N39' + v, 'Ellipse, major diameter 12 at %+d degrees, minor 6' % ang, geo, cons,
                              [ellipse_curve(c, 6, 3, t, 0, 2 * pi)], 2))
    # N40: 8 x 6 rectangle with opposite corners symmetric about a construction point
    for v, py in (('a', 3), ('b', -3)):
        geo = rect_lines(0, py - 3, 8, py + 3) + [{'t': 'point', 'p': [4, py], 'construction': True}]
        cons = rect_joins(0) + rect_axes(0) + [C('Symmetric', 0, 1, 2, 1, 4, 1), C('DistanceX', 0, 1, 0, 2, v=8), C('DistanceY', 3, 2, 3, 1, v=6),
                                               C('DistanceX', -1, 1, 4, 1, v=4), C('DistanceY', -1, 1, 4, 1, v=py)]
        out.append(sketch_pad('N40' + v, '8 x 6 rectangle, symmetry point (4, %d)' % py, geo, cons, rect_curves(0, py - 3, 8, py + 3), 2))
    return out


def build():
    rows = n01_09() + n10_18() + n30_40()
    ids = [r['id'] for r in rows]
    if len(ids) != 62 or len(set(ids)) != 62:
        raise ValueError('the N family has 62 designs, built %d' % len(ids))
    return {'schema_version': 1, 'app': 'freecad', 'family': 'N', 'units': 'mm', 'recipes': rows}


def steady(value):
    """Floats rounded to 10 decimals (and -0.0 written as 0.0): math.sin/cos/cosh and friends may differ in the last bit
    between C libraries, and the committed file must be what every machine writes."""
    if isinstance(value, float):
        value = round(value, 10)
        return 0.0 if value == 0 else value
    if isinstance(value, dict):
        return {k: steady(v) for k, v in value.items()}
    if isinstance(value, (list, tuple)):
        return [steady(v) for v in value]
    return value


def render():
    return json.dumps(steady(build()), indent=1, sort_keys=True) + '\n'


if __name__ == '__main__':
    SPEC_PATH.write_text(render(), encoding='utf-8')
    for row in build()['recipes']:
        print(row['id'], row['expect'].get('volume'), row['expect'].get('bbox'))
