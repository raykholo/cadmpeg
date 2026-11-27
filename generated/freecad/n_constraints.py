"""CC0-1.0. Native Sketcher constraints, N30-N40.

Only public runtime APIs are used. Every solid is a Pad of its constrained
profile, including the optical triangle, rational spline, and aligned ellipse.

Answer-key derivations (all pads have thickness 2): rectangles use 2*w*h;
right triangles use abs(x*y); the capsule uses 2*(2*r*L + pi*r*r);
the annulus uses 2*pi*(R*R-r*r); the blocked disc uses 2*pi*r*r.
Snell's sin(theta_out) = sin(30 degrees)/ratio gives x = +/-8/sqrt(15),
so its triangle volume is 64/sqrt(15). The rational quadratic with weights
(1, 1/sqrt(2), 1) is an exact circular quadrant: volume 8*pi. The ellipse
has semiaxes 6 and 3: volume 36*pi, centre (3*sqrt(3), +/-3), and bounding
half-widths sqrt(117)/2 and sqrt(63)/2. These formulas, not measurements,
supply expect.json.
"""
import math
import xml.etree.ElementTree as ET

import gen
from gen import App, Part, V, C

# Constructor forms tested at runtime in all three runners. Qualified internal
# alignment names are constructor selectors, not separate constraint Types.
FORMS = {
    'Coincident': (0, 1, 1, 2), 'PointOnObject': (0, 1, 1),
    'Vertical': (0,), 'Horizontal': (0,), 'Parallel': (0, 1),
    'Perpendicular': (0, 1), 'Tangent': (0, 1), 'Equal': (0, 1),
    'Symmetric': (0, 1, 1, 2, 2), 'Block': (0,),
    'Distance': (0, 1.0), 'DistanceX': (0, 1.0), 'DistanceY': (0, 1.0),
    'Radius': (0, 1.0), 'Diameter': (0, 1.0), 'Angle': (0, 1.0),
    'AngleViaPoint': (0, 1, 1, 2, 1.0),
    'SnellsLaw': (0, 1, 1, 2, 2, 1.0), 'Weight': (0, 1.0),
    'Lock': (0,),
}
for _kind in ('EllipseMajorDiameter', 'EllipseMinorDiameter',
              'HyperbolaMajorDiameter', 'HyperbolaMinorDiameter'):
    FORMS['InternalAlignment:'+_kind] = (0, 1)
for _kind in ('EllipseFocus1', 'EllipseFocus2', 'HyperbolaFocus', 'ParabolaFocus'):
    FORMS['InternalAlignment:'+_kind] = (0, 1, 1)
for _kind in ('BSplineControlPoint', 'BSplineKnotPoint'):
    FORMS['InternalAlignment:'+_kind] = (0, 1, 1, 2)


def supported_constraints():
    accepted, rejected = {}, []
    for name, args in FORMS.items():
        try:
            accepted[name] = C(name, *args).Type
        except (TypeError, ValueError):
            rejected.append(name)
    return {'accepted_names': dict(sorted(accepted.items())),
            'types': sorted(set(accepted.values())), 'rejected_names': sorted(rejected)}


def omissions():
    # Sketcher.Constraint rejects the name Lock, but the sketch editor's Lock is two dimensional constraints
    # on the point; N36c uses those (see change), so every N36 twin is made.
    return {}


def dimension(s, kind, *args, name):
    i = s.addConstraint(C(kind, *args))
    s.renameConstraint(i, name)
    return i


def lines(s, points):
    return [s.addGeometry(Part.LineSegment(V(*a, 0), V(*b, 0)), False)
            for a, b in zip(points, points[1:]+points[:1])]


def closed(s, ids):
    for a, b in zip(ids, ids[1:]+ids[:1]):
        s.addConstraint(C('Coincident', a, 2, b, 1))


def triangle(s, angle):
    """Hypotenuse 10, foot on the X axis; directed line-line angle."""
    x, y = 10*math.cos(angle), 10*math.sin(angle)
    ids = lines(s, [(0, 0), (x, y), (x, 0)])
    closed(s, ids)
    s.addConstraint([C('Coincident', 0, 1, -1, 1), C('Vertical', 1),
                     C('Horizontal', 2), C('Distance', 0, 10.0)])
    dimension(s, 'Angle', -1, 0, angle, name='direction')


def build(recipe):
    d, b = gen.new_doc(recipe)
    s = gen.sketch(b)
    if recipe == 'N30':
        ids = lines(s, [(4, 0), (16, 0), (16, 8), (4, 8)])
        closed(s, ids)
        s.addConstraint([C('Horizontal', 0), C('Perpendicular', 0, 1),
                         C('Parallel', 0, 2), C('Vertical', 3),
                         C('PointOnObject', 0, 1, -1),
                         C('Distance', 0, 1, 0, 2, 12.0),
                         C('Distance', 2, 1, 0, 8.0)])
        dimension(s, 'DistanceX', 0, 1, 4.0, name='offset')
    elif recipe == 'N31':
        ids = lines(s, [(-5, -4), (1, -4), (1, -1), (-5, -1)])
        closed(s, ids)
        s.addConstraint([C('Horizontal', 0), C('Vertical', 1),
                         C('Horizontal', 2), C('Vertical', 3),
                         C('Distance', 0, 6.0), C('Distance', 1, 3.0)])
        p = s.addGeometry(Part.Point(V(3, 2, 0)), True)
        gen.constrain_xy(s, p, 1, 3, 2)
        dimension(s, 'DistanceX', p, 1, 0, 1, -8.0, name='dx')
        dimension(s, 'DistanceY', p, 1, 0, 1, -6.0, name='dy')
    elif recipe == 'N32':
        triangle(s, math.pi/6)
    elif recipe == 'N33':
        s.addGeometry(Part.LineSegment(V(0, 2, 0), V(8, 2, 0)), False)
        s.addGeometry(Part.ArcOfCircle(Part.Circle(V(8, 0, 0), V(0, 0, 1), 2), -math.pi/2, math.pi/2), False)
        s.addGeometry(Part.LineSegment(V(8, -2, 0), V(0, -2, 0)), False)
        s.addGeometry(Part.ArcOfCircle(Part.Circle(V(0, 0, 0), V(0, 0, 1), 2), math.pi/2, 3*math.pi/2), False)
        s.addConstraint([C('Tangent', 0, 2, 1, 2), C('Tangent', 1, 1, 2, 1),
                         C('Tangent', 2, 2, 3, 2), C('Tangent', 3, 1, 0, 1),
                         C('Horizontal', 0), C('Radius', 1, 2.0),
                         C('Equal', 1, 3), C('Distance', 0, 8.0)])
        guide = s.addGeometry(Part.Circle(V(4, 3, 0), V(0, 0, 1), 1), True)
        s.addConstraint([C('Block', guide), C('Tangent', 0, guide)])
        dimension(s, 'DistanceX', 1, 3, 8.0, name='offset')
    elif recipe == 'N34':
        ids = lines(s, [(-2, 1), (6, 1), (2, 7)])
        closed(s, ids)
        axis = s.addGeometry(Part.LineSegment(V(2, -10, 0), V(2, 10, 0)), True)
        s.addConstraint([C('Vertical', axis), C('DistanceY', axis, 1, -10.0),
                         C('Distance', axis, 20.0),
                         C('Symmetric', 0, 1, 0, 2, axis),
                         C('DistanceY', 0, 1, 1.0), C('Distance', 0, 8.0),
                         C('PointOnObject', 1, 2, axis), C('DistanceY', 1, 2, 7.0)])
        dimension(s, 'DistanceX', axis, 1, 2.0, name='offset')
    elif recipe == 'N35':
        for r in (5, 2):
            s.addGeometry(Part.Circle(V(-7, 0, 0), V(0, 0, 1), r), False)
        s.addConstraint([C('Coincident', 0, 3, 1, 3), C('PointOnObject', 0, 3, -1),
                         C('Radius', 0, 5.0), C('Diameter', 1, 4.0)])
        dimension(s, 'DistanceX', 0, 3, -7.0, name='offset')
        for kind, geo, value in [('Diameter', 0, 10.0), ('Radius', 1, 2.0)]:
            i = s.addConstraint(C(kind, geo, value))
            s.setDriving(i, False)
    elif recipe == 'N36':
        s.addGeometry(Part.Circle(V(-6, 2, 0), V(0, 0, 1), 3), False)
        s.addConstraint(C('Block', 0))
    elif recipe == 'N37':
        optical_triangle(s)
    elif recipe == 'N38':
        spline_quadrant(s)
    elif recipe == 'N39':
        # Internal axes constrain the actual ellipse; neither is a profile edge.
        s.addGeometry(Part.Ellipse(V(3*math.sqrt(3), 3, 0), 6, 3), False)
        a = s.addGeometry(Part.LineSegment(V(), V(6*math.sqrt(3), 6, 0)), True)
        m = s.addGeometry(Part.LineSegment(V(3*math.sqrt(3)+1.5, 3-1.5*math.sqrt(3), 0),
                                           V(3*math.sqrt(3)-1.5, 3+1.5*math.sqrt(3), 0)), True)
        s.addConstraint([C('InternalAlignment:EllipseMajorDiameter', a, 0),
                         C('InternalAlignment:EllipseMinorDiameter', m, 0),
                         C('Coincident', a, 1, -1, 1), C('Distance', a, 12.0),
                         C('Distance', m, 6.0)])
        dimension(s, 'Angle', -1, a, math.pi/6, name='direction')
    elif recipe == 'N40':
        ids = lines(s, [(0, 0), (8, 0), (8, 6), (0, 6)])
        closed(s, ids)
        p = s.addGeometry(Part.Point(V(4, 3, 0)), True)
        s.addConstraint([C('Horizontal', 0), C('Vertical', 1),
                         C('Horizontal', 2), C('Vertical', 3),
                         C('Symmetric', 0, 1, 2, 1, p, 1),
                         C('Distance', 0, 8.0), C('Distance', 1, 6.0),
                         C('DistanceX', p, 1, 4.0)])
        dimension(s, 'DistanceY', p, 1, 3.0, name='offset')
    else:
        raise ValueError(recipe)
    d.recompute()
    assert s.solve() == 0, recipe+': solver failed'
    d.recompute()
    assert s.DoF == 0, (recipe, s.DoF)
    gen.pad(b, s, 2)
    gen.finish_visibility(b)
    return d


def optical_triangle(s):
    # Incident ray arrives at the origin at 30 degrees to the downward normal.
    # n2/n1 = 2 gives sin(theta2)=1/4, hence x/y=1/sqrt(15).
    x = 8/math.sqrt(15)
    ids = lines(s, [(0, 0), (x, -8), (0, -8)])
    closed(s, ids)
    incident = s.addGeometry(Part.LineSegment(V(-5, 5*math.sqrt(3), 0), V()), True)
    boundary = s.addGeometry(Part.LineSegment(V(-10, 0, 0), V(10, 0, 0)), True)
    s.addConstraint([C('Block', incident), C('Block', boundary),
                     C('Coincident', 0, 1, -1, 1), C('Horizontal', 1),
                     C('Vertical', 2), C('DistanceY', 0, 2, -8.0)])
    dimension(s, 'SnellsLaw', incident, 2, 0, 1, boundary, 2.0, name='ratio')


def spline_quadrant(s):
    curve = Part.BSplineCurve()
    curve.buildFromPolesMultsKnots([V(4, 0, 0), V(4, 4, 0), V(0, 4, 0)],
                                  [3, 3], [0., 1.], False, 2, [1., math.sqrt(.5), 1.])
    s.addGeometry(curve, False)
    s.exposeInternalGeometry(0)
    # Public exposeInternalGeometry creates pole circles, knot points, a unit
    # first Weight, and equality of the last and first weights on these runners.
    poles = [c.First for c in s.Constraints if c.Type == 'InternalAlignment'
             and ET.fromstring(c.Content).get('InternalAlignmentType') == '9']
    assert len(poles) == 3
    a, m, z = poles
    gen.constrain_xy(s, a, 3, 4, 0)
    s.addConstraint([C('Vertical', a, 3, m, 3), C('Horizontal', m, 3, z, 3),
                     C('PointOnObject', z, 3, -2), C('Weight', m, math.sqrt(.5))])
    dimension(s, 'DistanceY', m, 3, 4.0, name='offset')
    first = s.addGeometry(Part.LineSegment(V(0, 4, 0), V()), False)
    second = s.addGeometry(Part.LineSegment(V(), V(4, 0, 0)), False)
    s.addConstraint([C('Coincident', first, 1, 0, 2),
                     C('Coincident', first, 2, -1, 1),
                     C('Coincident', second, 1, -1, 1), C('Coincident', second, 2, 0, 1)])


def change(d, recipe, variant):
    s = d.getObject('Sketch')
    if recipe == 'N36':
        if variant == 'b':
            d.getObject('Pad').Reversed = True
        else:
            # The editor's Lock fixes a point with a DistanceX and a DistanceY from the origin; the circle's center is
            # locked that way and its radius dimensioned, which fixes the same circle that Block fixed.
            s.delConstraint(0)
            dimension(s, 'DistanceX', 0, 3, -6.0, name='lock_x')
            dimension(s, 'DistanceY', 0, 3, 2.0, name='lock_y')
            dimension(s, 'Radius', 0, 3.0, name='radius')
    else:
        name, value = {
            'N30': ('offset', -4), 'N31': ('dx' if variant == 'b' else 'dy', 8 if variant == 'b' else 6),
            'N32': ('direction', -30 if variant == 'b' else 120),
            'N33': ('offset', -8), 'N34': ('offset', -2), 'N35': ('offset', 7),
            'N37': ('ratio', -2), 'N38': ('offset', -4),
            'N39': ('direction', -30), 'N40': ('offset', -3),
        }[recipe]
        unit = ' deg' if name == 'direction' else ('' if name == 'ratio' else ' mm')
        s.setDatum(name, App.Units.Quantity(str(value)+unit))
    d.recompute(None, True)
    assert s.solve() == 0 and s.DoF == 0, (recipe, variant, s.DoF)
    d.recompute()


def measure(d, actual):
    """Record native values (angles in radians), geometry IDs, and point slots.

    -1/-2 identify built-in axes; -2000 means no geometry reference. Internal
    alignment subtype/index come from the public Constraint.Content property.
    The shared measurement hook makes saved-file verification see these too.
    """
    for item in actual['sketches']:
        s = d.getObject(item['name'])
        details = []
        for i, c in enumerate(s.Constraints):
            raw = ET.fromstring(c.Content)
            detail = {'index': i, 'name': c.Name, 'type': c.Type,
                      'value': gen.rounded(c.Value), 'driving': raw.get('IsDriving') == '1',
                      'active': c.IsActive,
                      'geometry': [c.First, c.Second, c.Third],
                      'positions': [c.FirstPos, c.SecondPos, c.ThirdPos]}
            for attr in ('InternalAlignmentType', 'InternalAlignmentIndex'):
                if attr in raw.attrib:
                    detail[attr] = int(raw.get(attr))
            details.append(detail)
        item['constraint_list'] = details
    return actual


def record(d, recipe, variant, text, errors):
    result = gen.record_part(d, recipe, variant, text, errors)
    result['sketcher_api'] = supported_constraints()
    if recipe == 'N36' and variant == 'c':
        result['note'] = ('Sketcher.Constraint has no Lock type; the sketch editor locks a point with a DistanceX and a DistanceY, '
                          'so the circle center is locked that way and the radius dimensioned, giving the same fixed circle as Block.')
    return result
