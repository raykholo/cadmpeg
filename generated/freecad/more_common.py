"""CC0-1.0. Shared helpers for the X, E, W and extra F recipes (more.py).

Nothing here reads a booklet number: every helper builds native FreeCAD objects
from the values its caller passes in.
"""
import math

import gen
from gen import App, Part, Sketcher, V, C


def own(body, role):
    """The body's own origin feature (XY_Plane, XZ_Plane, YZ_Plane, X_Axis, Y_Axis, Z_Axis)."""
    return next(o for o in body.Origin.OriginFeatures if o.Role == role)


def sk(body, support=None, face=None, name='Sketch', role='XY_Plane'):
    """A sketch attached to the body's own origin plane, or to a given support and face."""
    s = body.newObject('Sketcher::SketchObject', name)
    target = support if support is not None else own(body, role)
    gen.compatibility('attach', s, (target, [face] if face else ['']))
    s.MapMode = 'FlatFace'
    body.Document.recompute()
    return s


def rect(s, x0, y0, w, h, centered=False, tag=''):
    """A dimensioned rectangle appended to a sketch; returns the index of its first line."""
    n = s.GeometryCount
    pts = [(x0, y0), (x0 + w, y0), (x0 + w, y0 + h), (x0, y0 + h)]
    for i in range(4):
        s.addGeometry(Part.LineSegment(V(*pts[i], 0), V(*pts[(i + 1) % 4], 0)), False)
    for i in range(4):
        s.addConstraint(C('Coincident', n + i, 2, n + (i + 1) % 4, 1))
        s.addConstraint(C('Horizontal' if i % 2 == 0 else 'Vertical', n + i))
    if centered:
        s.addConstraint(C('Symmetric', n, 1, n + 2, 1, -1, 1))
    else:
        gen.constrain_xy(s, n, 1, x0, y0)
    s.renameConstraint(s.addConstraint(C('Distance', n, w)), 'width' + tag)
    s.renameConstraint(s.addConstraint(C('Distance', n + 1, h)), 'height' + tag)
    s.Document.recompute()
    return n


def edges(first, count):
    """Sub-element names of count consecutive normal geometries of a sketch (no construction before them)."""
    return ['Edge%d' % (first + i + 1) for i in range(count)]


def edge_names(s, geos):
    """Sub-element names of the sketch shape's edges that came from the given geometry indices. A sketch's
    edges are numbered by the wires it builds, which is not the geometry order once lines meet in T-junctions,
    so each edge is found by its midpoint."""
    names = []
    shape = s.Shape
    for i in geos:
        g = s.Geometry[i]
        point = Part.Vertex(g.value((g.FirstParameter + g.LastParameter) / 2) if g.TypeId != 'Part::GeomCircle'
                            else g.value(0.0))
        hits = [j for j, e in enumerate(shape.Edges, 1) if e.distToShape(point)[0] < 1e-6]
        assert len(hits) == 1, (i, hits)
        names.append('Edge%d' % hits[0])
    return names


def profile(feature, sketch, names=None):
    feature.Profile = (sketch, names) if names else sketch


def pad_of(body, s, length, name='Pad', names=None):
    p = body.newObject('PartDesign::Pad', name)
    profile(p, s, names)
    p.Length = length
    body.Document.recompute()
    s.Visibility = False
    return p


def pocket_of(body, s, length, name='Pocket', names=None):
    p = body.newObject('PartDesign::Pocket', name)
    profile(p, s, names)
    p.Length = length
    body.Document.recompute()
    s.Visibility = False
    return p


def new_body(d, name, container=None):
    return (container or d).newObject('PartDesign::Body', name)


def wipe(d, keep=('Body',)):
    """Remove every object a build made except the named bodies and the origins, so a twin can start again."""
    for _ in range(6):
        for o in reversed(list(d.Objects)):
            if o.Name in keep or o.TypeId.startswith('App::Origin') or o.TypeId.startswith('App::Plane') \
                    or o.TypeId.startswith('App::Line'):
                continue
            if o.TypeId == 'PartDesign::Body' and o.Name in keep:
                continue
            try:
                if o.InList and any(p.TypeId not in ('PartDesign::Body', 'App::Part') for p in o.InList):
                    continue
                d.removeObject(o.Name)
            except Exception:
                pass
    d.recompute()


def points_of(g):
    kinds = {'Part::GeomLineSegment': (1, 2), 'Part::GeomArcOfCircle': (3, 1, 2),
             'Part::GeomCircle': (3,), 'Part::GeomPoint': (1,),
             'Part::GeomArcOfEllipse': (3,), 'Part::GeomEllipse': (3,)}
    return kinds.get(g.TypeId, ())


def auto_constrain(s, tol=1e-7):
    """Coincident constraints where endpoints meet, and Horizontal or Vertical on axis-parallel lines."""
    s.solve()
    seen = []  # (point, geo, pos) representatives
    for geo in range(s.GeometryCount):
        g = s.Geometry[geo]
        if g.TypeId == 'Part::GeomLineSegment':
            a, b = g.StartPoint, g.EndPoint
            if abs(a.y - b.y) < tol:
                s.addConstraint(C('Horizontal', geo))
            elif abs(a.x - b.x) < tol:
                s.addConstraint(C('Vertical', geo))
        for pos in points_of(g):
            if pos == 3:
                continue
            p = s.getPoint(geo, pos)
            hit = next((r for r in seen if (r[0] - p).Length < tol), None)
            if hit:
                s.addConstraint(C('Coincident', hit[1], hit[2], geo, pos))
            else:
                seen.append((p, geo, pos))
    s.Document.recompute()


def dimension_all(s):
    """Dimension a sketch from the origin until nothing is free: a radius or diameter per round
    geometry, then an X and a Y distance per point, each kept only if it removes a degree of freedom."""
    s.solve()
    for geo in range(s.GeometryCount):
        g = s.Geometry[geo]
        if g.TypeId in ('Part::GeomCircle', 'Part::GeomArcOfCircle') and s.DoF:
            before = s.DoF
            i = s.addConstraint(C('Radius', geo, g.Radius))
            if s.solve() != 0 or s.DoF >= before:
                s.delConstraint(i)
    for geo in range(s.GeometryCount):
        g = s.Geometry[geo]
        for pos in points_of(g):
            if s.DoF == 0:
                return
            p = s.getPoint(geo, pos)
            for kind, value, axis in (('DistanceX', p.x, -2), ('DistanceY', p.y, -1)):
                before = s.DoF
                if abs(value) < 1e-9:
                    i = s.addConstraint(C('PointOnObject', geo, pos, axis))
                else:
                    i = s.addConstraint(C(kind, geo, pos, value))
                if s.solve() != 0 or s.DoF >= before:
                    s.delConstraint(i)
                    s.solve()
    s.Document.recompute()


def arc(cx, cy, r, a0, a1):
    return Part.ArcOfCircle(Part.Circle(V(cx, cy, 0), V(0, 0, 1), r), a0, a1)


def line(a, b):
    return Part.LineSegment(V(a[0], a[1], 0), V(b[0], b[1], 0))


def circle_geo(s, x, y, r, tag=''):
    g = s.addGeometry(Part.Circle(V(x, y, 0), V(0, 0, 1), r), False)
    gen.constrain_xy(s, g, 3, x, y)
    s.renameConstraint(s.addConstraint(C('Diameter', g, 2 * r)), 'diameter' + tag)
    return g


def datum_on(body, role, offset, name='DatumPlane'):
    p = body.newObject('PartDesign::Plane', name)
    gen.compatibility('attach', p, (own(body, role), ['']))
    p.MapMode = 'FlatFace'
    p.AttachmentOffset = App.Placement(V(0, 0, offset), App.Rotation())
    body.Document.recompute()
    return p


def cylinder_face(feature):
    return next('Face%d' % i for i, f in enumerate(feature.Shape.Faces, 1) if isinstance(f.Surface, Part.Cylinder))


def box_edges(feature, **limits):
    """Edge names whose bounding box meets every limit: xmin=, xmax=, ymin=, ... (None skips an axis)."""
    names = []
    for i, e in enumerate(feature.Shape.Edges, 1):
        b = e.BoundBox
        if all(abs(getattr(b, k[0].upper() + k[1:].capitalize()) - v) < 1e-6 for k, v in limits.items()):
            names.append('Edge%d' % i)
    return names

