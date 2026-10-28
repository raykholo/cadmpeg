"""CC0-1.0. Native Sketcher curves, fixed in XY and padded along +Z.

Block fixes the complete curve definition, including spline poles, weights,
knots, conic axes, and trim parameters. Closing lines are fixed separately.
Twins retain the saved sketch and Pad; only the named profile input changes.
"""
# Analytic answer-key derivations (area times Pad length gives volume):
# N01: pi*a*b; rotated half-extents are sqrt(a² cos² t+b² sin² t)
# and sqrt(a² sin² t+b² cos² t).
# N02/N09: short chord segment a*b*(pi/4-1/2); complement pi*a*b-A.
# N03: Bezier x=20t, y=40t(1-t), so integral y dx = 400/3.
# Degree elevation preserves the same polynomial and its y maximum of 10.
# N04: each knot interval is a rotated copy of x=20u-10u²,
# y=-10+10u², u in [0,1]. Half the integral (x dy-y dx) is
# 250/3 per quadrant, hence area 1000/3 and bounds [-10,10]².
# N04c: the clamped spline splits at its knots into quadratic Beziers
# (P0,P1,M12), (M12,P2,M23), (M23,P3,P4); exact Green integration gives
# area 950/3, and its extremes stay [-10,10]².
# N05: with endpoint parameter T, chord x=a*cosh(T), y=±b*sinh(T),
# integral (a*cosh(T)-a*sqrt(1+(y/b)²)) dy
# = a*b*(sinh(T)*cosh(T)-T). Bounds x=[a,a*cosh(T)].
# N06: x=y²/(4f), y=±8: base=16, height=16/f;
# parabolic segment area = (2/3)*base*height.
# N07: rectangle area 20*20 plus half-ellipse pi*a*10/2.
# N08: pi*r². All z bounds are [0,Pad.Length].

import math

import gen
from gen import C, Part, V


def profile(recipe, variant='a'):
    """Return exact native curves; no sampled polyline approximations."""
    if recipe == 'N01':
        angle = math.pi / 6 if variant == 'b' else 0
        return [Part.Ellipse(V(20*math.cos(angle), 20*math.sin(angle)),
                             V(-10*math.sin(angle), 10*math.cos(angle)), V())]
    if recipe == 'N02':
        ellipse = Part.Ellipse(V(), 20, 10)
        first, last = (math.pi/2, 2*math.pi) if variant == 'b' else (0, math.pi/2)
        arc = Part.ArcOfEllipse(ellipse, first, last)
    elif recipe == 'N03':
        spline = Part.BSplineCurve()
        spline.buildFromPolesMultsKnots([V(0, 0), V(10, 20), V(20, 0)],
                                        [3, 3], [0, 1], False, 2)
        if variant == 'b':
            spline.increaseDegree(3)
        arc = spline
    elif recipe == 'N04':
        spline = Part.BSplineCurve()
        if variant == 'c':
            # Clamped (non-periodic): the first pole repeated at the end closes it.
            spline.buildFromPolesMultsKnots([V(-10, -10), V(10, -10), V(10, 10), V(-10, 10), V(-10, -10)],
                                            [3, 1, 1, 3], [0, 1, 2, 3], False, 2)
        else:
            spline.buildFromPolesMultsKnots([V(-10, -10), V(10, -10), V(10, 10), V(-10, 10)],
                                            [1]*5, [0, 1, 2, 3, 4], True, 2)
        return [spline]
    elif recipe == 'N05':
        end = math.log(3 if variant == 'b' else 2)
        arc = Part.ArcOfHyperbola(Part.Hyperbola(V(), 10, 5), -end, end)
    elif recipe == 'N06':
        parabola = Part.Parabola()
        parabola.Focal = 4 if variant == 'b' else 2
        arc = Part.ArcOfParabola(parabola, -8, 8)
    elif recipe == 'N07':
        arc = Part.ArcOfEllipse(Part.Ellipse(V(), 25 if variant == 'b' else 20, 10),
                               -math.pi/2, math.pi/2)
        return [arc, Part.LineSegment(V(0, 10), V(-20, 10)),
                Part.LineSegment(V(-20, 10), V(-20, -10)),
                Part.LineSegment(V(-20, -10), V(0, -10))]
    elif recipe == 'N08':
        return [Part.Circle(V(), V(0, 0, 1), 12 if variant == 'b' else 10)]
    elif recipe == 'N09':
        first, last = (math.pi/2, 2*math.pi) if variant == 'b' else (0, math.pi/2)
        arc = Part.ArcOfCircle(Part.Circle(V(), V(0, 0, 1), 10), first, last)
    else:
        raise ValueError(recipe)
    if recipe == 'N03':
        start, end = arc.value(arc.FirstParameter), arc.value(arc.LastParameter)
    else:
        start, end = arc.StartPoint, arc.EndPoint
    return [arc, Part.LineSegment(end, start)]


def set_profile(s, recipe, variant='a'):
    # Replacing the fixed definition is necessary: Sketcher has no public
    # setGeometry API for changing a fixed curve's axis, degree, or trim range.
    for i in reversed(range(s.GeometryCount)):
        s.delGeometry(i)
    for curve in profile(recipe, variant):
        i = s.addGeometry(curve, False)
        s.addConstraint(C('Block', i))
    s.Document.recompute()
    assert s.solve() == 0 and s.DoF == 0


def build(recipe):
    d, body = gen.new_doc(recipe)
    s = gen.sketch(body)
    set_profile(s, recipe)
    gen.pad(body, s, 5)
    gen.finish_visibility(body)
    return d


def change(d, recipe, variant):
    if variant not in ('b', 'c') or (variant == 'c' and recipe != 'N04'):
        raise ValueError(recipe+variant)
    if recipe == 'N04' and variant == 'b':
        d.getObject('Pad').Length = 6
    else:
        set_profile(d.getObject('Sketch'), recipe, variant)
    d.recompute()
    gen.finish_visibility(d.getObject('Body'))


def measure(d, result):
    """Avoid kernel quadrature error on a multi-span periodic spline face.

    Integrate native subedges separated at every knot, using the saved sketch
    definition, rather than the answer key. The saved profile remains one
    periodic B-spline. All other measurements use the normal generator path.
    """
    if d.Label.startswith('N04'):
        curve = d.getObject('Sketch').Geometry[0]
        knots = curve.getKnots()
        edges = [curve.toShape(a, b) for a, b in zip(knots, knots[1:])]
        wire = Part.Wire(edges)
        area = Part.Face(wire).Area
        length = d.getObject('Pad').Length.Value
        result['volume_mm3'] = gen.rounded(area*length)
        result['bodies'][0]['volume_mm3'] = result['volume_mm3']
        result['area_mm2'] = gen.rounded(2*area + wire.Length*length)
    return result
