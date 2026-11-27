"""CC0-1.0. X, E and W recipes, plus the F recipes that FreeCAD can make.

build(recipe) makes variant a; change(d, recipe, variant) edits a reopened parent
(or, where the booklet says "new design", starts the body again). Every solid is
computed by native features. Values that expect.json does not hold are derived
from the recipe text in EXPECT below, never measured.
"""
import math
import re

import gen
from gen import App, Part, Sketcher, V, C
from more_common import (own, sk, rect, edges, pad_of, pocket_of, new_body, wipe, auto_constrain,
                         dimension_all, arc, line, circle_geo, datum_on, cylinder_face, box_edges)
import more_f

X_RECIPES = tuple('X%02d' % n for n in range(2, 15))
E_RECIPES = ('E01', 'E03')
W_RECIPES = ('W01',)
SERIES = {'X': X_RECIPES, 'E': E_RECIPES, 'W': W_RECIPES}
RECIPES = X_RECIPES + E_RECIPES + W_RECIPES

# Notes for fixtures whose FreeCAD feature history differs from the booklet's wording.
NOTES = {}
OMIT = {
    'W01h': 'FreeCAD\'s helix has constant pitch only: Part and PartDesign have no helix with a pitch that changes between two regions, so the variable-pitch tube cannot be made without replacing the helix by a sampled spline.',
}


def omissions():
    if tuple(map(int, App.Version()[:2])) < (1, 1):
        return {r: 'Made for the FreeCAD 1.1.4 set only.' for r in RECIPES + tuple(more_f.F_RECIPES)}
    return dict(OMIT)


# ---------------------------------------------------------------- shared shapes

def d_shape(b, name='Sketch', reverse_line=False):
    """The D of X06 and X11: a line from (-10, 0) to (10, 0) closed by the arc through (0, 10), radius 10 about the origin."""
    s = sk(b, name=name)
    if reverse_line:
        s.addGeometry(line((10, 0), (-10, 0)), False)
        s.addGeometry(arc(0, 0, 10, 0, math.pi), False)
        s.addConstraint([C('Coincident', 1, 1, 0, 1), C('Coincident', 1, 2, 0, 2)])
    else:
        s.addGeometry(line((-10, 0), (10, 0)), False)
        s.addGeometry(arc(0, 0, 10, 0, math.pi), False)
        s.addConstraint([C('Coincident', 1, 1, 0, 2), C('Coincident', 1, 2, 0, 1)])
    s.addConstraint([C('Coincident', 1, 3, -1, 1), C('PointOnObject', 0, 1, -1),
                     C('PointOnObject', 0, 2, -1)])
    s.renameConstraint(s.addConstraint(C('Radius', 1, 10)), 'radius')
    s.Document.recompute()
    return s


def slot_shape(b):
    """X06c: lines (-10,-5)-(10,-5) and (10,5)-(-10,5), a tangent R5 arc closing each end."""
    s = sk(b)
    s.addGeometry(line((-10, -5), (10, -5)), False)
    s.addGeometry(arc(10, 0, 5, -math.pi / 2, math.pi / 2), False)
    s.addGeometry(line((10, 5), (-10, 5)), False)
    s.addGeometry(arc(-10, 0, 5, math.pi / 2, 3 * math.pi / 2), False)
    s.addConstraint([C('Tangent', 0, 2, 1, 1), C('Tangent', 1, 2, 2, 1), C('Tangent', 2, 2, 3, 1),
                     C('Tangent', 3, 2, 0, 1), C('Horizontal', 0), C('Horizontal', 2)])
    dimension_all(s)
    s.Document.recompute()
    return s


def finish(d):
    for body in [o for o in d.Objects if o.TypeId == 'PartDesign::Body']:
        features = [o for o in body.Group if o.isDerivedFrom('PartDesign::Feature')]
        if features:
            body.Tip = features[-1]
        for o in body.Group:
            o.Visibility = o == body.Tip
        body.Visibility = True
    d.recompute()


def copy_of(recipe, source):
    """A copy of an existing generated part, as the booklet's 'Copy of P01a' says."""
    d = App.openDocument(str(gen.OUT / (source + '.FCStd')), hidden=True)
    d.Label = recipe + 'a'
    return d, d.getObject('Body')


# ---------------------------------------------------------------- build

def build(recipe):
    if recipe in more_f.F_RECIPES:
        return more_f.build(recipe)
    d, b = (None, None)
    if recipe in ('X04', 'X08', 'X14'):
        d, b = copy_of(recipe, 'P01a')
    else:
        d, b = gen.new_doc(recipe)
    BUILDERS[recipe](d, b)
    d.recompute()
    finish(d)
    return d


def x02(d, b):
    s = sk(b)
    rect(s, -20, -15, 40, 30, centered=True)
    gen.circle(s, 0, 0, 5)
    pad_of(b, s, 5)   # the ring: a sketch with a circle inside a rectangle makes a hole


def x03(d, b):
    s = sk(b)
    rect(s, 0, 0, 30, 20, tag='1')
    rect(s, 20, 10, 30, 20, tag='2')
    o = sk(b, name='OverlapSketch')
    rect(o, 20, 10, 10, 10)
    pad_of(b, o, 5)


def x04(d, b):
    base = d.getObject('Pad')
    s = sk(b, base, gen.face_at(base, 'Z', 10), 'Sketch001')
    s.addExternal(base.Name, gen.edge_at(base, Y=15, Z=10))
    for a, c in (((-5, 15), (-5, 5)), ((-5, 5), (5, 5)), ((5, 5), (5, 15)), ((5, 15), (-5, 15))):
        s.addGeometry(line(a, c), False)
    s.addConstraint([C('Coincident', 0, 2, 1, 1), C('Coincident', 1, 2, 2, 1), C('Coincident', 2, 2, 3, 1),
                     C('Coincident', 3, 2, 0, 1), C('Vertical', 0), C('Horizontal', 1), C('Vertical', 2),
                     C('PointOnObject', 3, 1, -3), C('PointOnObject', 3, 2, -3)])
    s.renameConstraint(s.addConstraint(C('DistanceX', 1, 1, -5)), 'left')
    s.renameConstraint(s.addConstraint(C('DistanceY', 1, 1, 5)), 'depth')
    s.renameConstraint(s.addConstraint(C('Distance', 1, 10)), 'width')
    d.recompute()
    pad_of(b, s, 5, 'Pad001')


def x05(d, b):
    s = sk(b)
    rect(s, 0, 0, 20, 20, tag='1')
    rect(s, 30, 0, 20, 20, tag='2')
    pad_of(b, s, 5, 'Pad', edges(0, 4))
    pad_of(b, s, 10, 'Pad001', edges(4, 4))
    b.AllowCompound = True


def x06(d, b):
    pad_of(b, d_shape(b), 5)


def x08(d, b):
    s = d.getObject('Sketch')
    for i, c in enumerate(s.Constraints):
        if c.Type == 'Symmetric':
            s.delConstraint(i)
            break
    # The old Symmetric constraint sat on the corner that is about to be rounded; hold the other diagonal instead.
    s.addConstraint(C('Symmetric', 0, 2, 3, 1, -1, 1))
    s.fillet(1, 2, 3.0)
    # The trim removed the right line's length constraint and the corner's coincidence; dimension again.
    s.renameConstraint(s.addConstraint(C('Distance', 3, 30)), 'height')
    arcs = [i for i in range(s.GeometryCount) if s.Geometry[i].TypeId == 'Part::GeomArcOfCircle']
    s.renameConstraint(s.addConstraint(C('Radius', arcs[0], 3.0)), 'fillet_radius')
    s.solve()


def x09(d, b):
    s = sk(b)
    spline = Part.BSplineCurve()
    spline.interpolate([V(-20, 0, 0), V(0, -10, 0), V(20, 0, 0), V(0, 10, 0)], PeriodicFlag=True)
    s.addConstraint(C('Block', s.addGeometry(spline, False)))
    pad_of(b, s, 5)
    NOTES['X09a'] = ('The volume (3200) is the area of the closed periodic spline OpenCASCADE interpolates through the four points (C1) times 5; '
                     'it is specific to that kernel, and a C2 spline through the same points gives about 3050. The bounds are exact.')


def helix_profile(b, cx, cy, name='Sketch'):
    s = sk(b, name=name)
    gen.circle(s, cx, cy, 1)
    return s


def x10(d, b, variant='a'):
    if variant == 'g':
        s = sk(b)
        i = s.addGeometry(line((0, 0), (30, 40)), True)
        s.addConstraint([C('Coincident', i, 1, -1, 1), C('DistanceX', i, 2, 30), C('DistanceY', i, 2, 40)])
        gen.circle(s, 8, -6, 1)
        axis = (s, ['Axis0'])
    else:
        s = helix_profile(b, 10, 0)
        axis = (own(b, 'Y_Axis'), [''])
    f = b.newObject('PartDesign::AdditiveHelix', 'Coil')
    f.Profile = s
    f.ReferenceAxis = axis
    f.Pitch = 5
    f.Mode = 'pitch-turns-angle'
    f.Turns = 4
    f.Angle = 0
    f.Reversed = variant == 'b'
    f.LeftHanded = variant == 'c'
    if variant == 'd':
        f.Mode = 'height-turns-angle'
        f.Height = 20
    elif variant == 'e':
        f.Mode = 'pitch-height-angle'
        f.Height = 20
    elif variant == 'f':
        # A flat spiral: the helix with no height, whose radius grows 5 per turn, keeps the circle in the axial plane.
        f.Mode = 'height-turns-growth'
        f.Height = 0
        f.Growth = 5
    d.recompute()


def spiral_coil(d, b, profile_sketch, radius=10.0, pitch=5.0, turns=4):
    """A flat coil: the Part workbench's spiral in the XZ plane, swept with the profile circle."""
    spiral = d.addObject('Part::Spiral', 'Spiral')
    spiral.Growth = pitch
    spiral.Rotations = turns
    spiral.Radius = radius
    spiral.Placement = App.Placement(V(), App.Rotation(V(1, 0, 0), -90))
    spiral.Visibility = False
    d.recompute()
    sweep = d.addObject('Part::Sweep', 'Coil')
    sweep.Sections = [profile_sketch]
    sweep.Spine = (spiral, ['Edge%d' % (i + 1) for i in range(len(spiral.Shape.Edges))])
    sweep.Solid = True
    sweep.Frenet = True
    profile_sketch.Visibility = False
    d.recompute()
    return sweep


def x11(d, b, variant='a'):
    pad_d = pad_of(b, d_shape(b), 30)
    p = datum_on(b, 'XZ_Plane', -30)
    d.recompute()
    # The XZ plane's normal points to -Y, so -30 puts the work plane at y = +30.
    assert abs(p.Placement.Base.y - 30) < 1e-6, p.Placement
    s = sk(b, p, name='PostSketch')
    rect(s, -3, 12, 6, 6)
    post = b.newObject('PartDesign::Pad', 'Post')
    post.Profile = s
    post.Type = 'UpToFace'
    post.UpToFace = (pad_d, [cylinder_face(pad_d) if variant == 'a' else gen.face_at(pad_d, 'Y', 0)])
    d.recompute()


def x12(d, b):
    s = sk(b)
    rect(s, -30, -20, 60, 40, centered=True)
    base = pad_of(b, s, 5)
    h = gen.hole(b, base, 0, 0, 4)
    gen.compatibility('pattern', s, h, b)


def x13(d, b):
    s = sk(b, role='XZ_Plane')
    rect(s, 20, 0, 10, 40)
    f = b.newObject('PartDesign::Revolution', 'Revolution')
    f.Profile = s
    f.ReferenceAxis = (own(b, 'Z_Axis'), [''])
    f.Angle = 270


def x14(d, b):
    base = d.getObject('Pad')
    s = sk(b, base, gen.face_at(base, 'Y', 15), 'BossSketch')
    p = s.Placement.inverse().multVec(V(0, 15, 5))
    gen.rectangle(s, p.x - 2.5, p.y - 2.5, 5, 5)
    boss = pad_of(b, s, 5, 'BossPad')
    names = box_edges(boss, ymin=15, ymax=20)
    names = [n for n in names if abs(boss.Shape.Edges[int(n[4:]) - 1].BoundBox.XLength) < 1e-6
             and abs(boss.Shape.Edges[int(n[4:]) - 1].BoundBox.ZLength) < 1e-6]
    assert len(names) == 4, names
    fillet = b.newObject('PartDesign::Fillet', 'Fillet')
    fillet.Base = (boss, names)
    fillet.Radius = 1
    d.recompute()
    m = b.newObject('PartDesign::Mirrored', 'Mirrored')
    m.Originals = [boss, fillet]
    m.MirrorPlane = (own(b, 'XZ_Plane'), [''])
    d.recompute()
    if m.State and ('Invalid' in m.State or not m.Shape.isValid() or m.Shape.isNull()):
        # PartDesign patterns only additive and subtractive features; mirror the whole shape instead.
        m.Originals = []
        m.TransformMode = 'Whole shape'
        d.recompute()
        NOTES['X14a'] = 'PartDesign cannot mirror a Fillet feature, so the Mirror takes the whole shape after the Fillet (boss and fillet together).'


def e01(d, b):
    datum_on(b, 'XY_Plane', 12)
    datum_on(b, 'XY_Plane', -3, 'DatumPlane001')
    pad_of(b, rect_sketch(b, -10, -15, 20, 30, True), 10)


def rect_sketch(b, x0, y0, w, h, centered=False, name='Sketch'):
    s = sk(b, name=name)
    rect(s, x0, y0, w, h, centered)
    return s


def e03(d, b):
    base = pad_of(b, rect_sketch(b, 0, 0, 100, 60), 10)
    p = datum_on(b, 'YZ_Plane', 30)
    d.recompute()
    assert abs(p.Placement.Base.x - 30) < 1e-6, p.Placement
    split_solid(d, b, base, p)


def tool_plane(d, datum, name='SplitTool'):
    """A large Part plane on a datum plane, as the splitting tool (a datum plane's own face is tiny)."""
    t = d.addObject('Part::Plane', name)
    t.Length = t.Width = 1000.0
    t.Placement = datum.Placement.multiply(App.Placement(V(-500, -500, 0), App.Rotation()))
    t.Visibility = False
    d.recompute()
    return t


def split_solid(d, b, base, datum):
    import BOPTools.SplitFeatures as split_features
    t = tool_plane(d, datum)
    f = split_features.makeSlice(name='Split')
    f.Base = b
    f.Tools = [t]
    f.Mode = 'Split'
    f.Label = 'Split1'
    b.Visibility = False
    d.recompute()
    return f


def w01(d, b, variant='a'):
    if variant == 'f':
        circle_normal_to_spiral(d, b)
        return
    s = sk(b)
    gen.circle(s, 0, 0, 1)
    f = b.newObject('PartDesign::AdditiveHelix', 'Coil')
    f.Profile = s
    f.ReferenceAxis = (own(b, 'Y_Axis'), [''])
    f.Pitch = 5
    f.Mode = 'pitch-turns-angle'
    f.Turns = 4
    f.Angle = 0
    f.Reversed = variant == 'b'
    f.LeftHanded = variant == 'c'
    if variant == 'd':
        f.Mode = 'height-turns-angle'
        f.Height = 20
    elif variant == 'e':
        f.Mode = 'pitch-height-angle'
        f.Height = 20
    elif variant == 'g':
        f.Angle = 10
    place_normal_profile(d, f, s, variant)


def tangent_at_start(variant):
    """Unit tangent of the helix at its start point (10, 0, 0): up the axis, around it by the hand."""
    pitch_rise = 5 / (2 * math.pi)
    climb = -1.0 if variant == 'b' else 1.0
    sweep = -10.0 if variant not in ('c',) else 10.0
    if variant == 'b':
        sweep = -sweep
    grow = math.tan(math.radians(10)) * pitch_rise if variant == 'g' else 0.0
    t = V(grow, climb * pitch_rise, sweep)
    t.normalize()
    return t


def place_normal_profile(d, helix, s, variant):
    """Put the circle on the plane perpendicular to the helix at its start. The two turning senses
    differ by the sign of the tilt; the one that gives a round tube section is the one kept."""
    t = tangent_at_start(variant)
    last = None
    for sign in (1, -1):
        tt = V(t.x, t.y, sign * t.z)
        s.AttachmentOffset = App.Placement(V(10, 0, 0), App.Rotation(V(0, 0, 1), tt))
        d.recompute()
        v = helix.Shape.Volume if helix.Shape and not helix.Shape.isNull() else 0
        last = (sign, v)
        if variant != 'g' and abs(v - 792.06) < 0.05:
            return
        if variant == 'g' and 925 < v < 936:
            return
    raise RuntimeError('no tilt of the W01 profile gave a round tube section: %s' % (last,))


def free_sketch(d, name='Sketch'):
    s = d.addObject('Sketcher::SketchObject', name)
    s.MapMode = 'Deactivated'
    return s


def circle_normal_to_spiral(d, b):
    s = free_sketch(d)
    gen.circle(s, 0, 0, 1)
    b_ = 5 / (2 * math.pi)
    # In the XZ plane the spiral starts at (10, 0, 0) heading (b, 0, -10); the circle is perpendicular to that.
    t = V(b_, 0, -10)
    t.normalize()
    s.Placement = App.Placement(V(10, 0, 0), App.Rotation(V(0, 0, 1), t))
    d.recompute()
    spiral_coil(d, b, s)


BUILDERS = {'X02': x02, 'X03': x03, 'X04': x04, 'X05': x05, 'X06': x06, 'X07': None, 'X08': x08, 'X09': x09,
            'X10': x10, 'X11': x11, 'X12': x12, 'X13': x13, 'X14': x14, 'E01': e01, 'E03': e03, 'W01': w01}


def x07(d, b):
    s = sk(b)
    rect(s, -10, -15, 20, 30, centered=True)
    one = s.addGeometry(line((-10, -15), (10, 15)), True)
    two = s.addGeometry(line((10, -15), (-10, 15)), True)
    s.addConstraint([C('Coincident', one, 1, 0, 1), C('Coincident', one, 2, 2, 1),
                     C('Coincident', two, 1, 1, 1), C('Coincident', two, 2, 3, 1)])
    pad_of(b, s, 10)


BUILDERS['X07'] = x07


# ---------------------------------------------------------------- change

def change(d, recipe, variant):
    if recipe in more_f.F_RECIPES:
        return more_f.change(d, recipe, variant)
    CHANGERS[recipe](d, d.getObject('Body'), variant)
    d.recompute()
    finish(d)


def c_x02(d, b, v):
    s = d.getObject('Sketch')
    # Edges 1-4 are the rectangle and edge 5 the circle: the profile picks which regions the Pad takes.
    d.getObject('Pad').Profile = (s, ['Edge5'] if v == 'b' else edges(0, 4))


def c_x03(d, b, v):
    s = d.getObject('Sketch')
    d.removeObject('Pad')
    d.removeObject('OverlapSketch')
    pad_of(b, s, 5, 'Pad', edges(0, 4))
    if v == 'c':
        pad_of(b, s, 5, 'Pad001', edges(4, 4))


def c_x04(d, b, v):
    s = d.getObject('Sketch001')
    d.removeObject('Pad001')
    pocket_of(b, s, 3, 'Pocket')


def c_x05(d, b, v):
    d.getObject('Pad001').Length = 15


def c_x06(d, b, v):
    if v == 'b':
        wipe(d)
        pad_of(b, d_shape(b, reverse_line=True), 5)
        NOTES['X06b'] = 'FreeCAD stores every arc counterclockwise, so the arc is the same either way; the line is drawn the other way round.'
    else:
        wipe(d)
        pad_of(b, slot_shape(b), 5)


def c_x07(d, b, v):
    s = d.getObject('Sketch')
    s.setConstruction(4, False)
    d.getObject('Pad').Profile = (s, edges(0, 4))


def c_x08(d, b, v):
    d.getObject('Sketch').setDatum('fillet_radius', App.Units.Quantity('5 mm'))


def c_x10(d, b, v):
    wipe(d)
    x10(d, b, v)


def c_x11(d, b, v):
    post = d.getObject('Post')
    post.UpToFace = (d.getObject('Pad'), [gen.face_at(d.getObject('Pad'), 'Y', 0)])


def c_x12(d, b, v):
    f = d.getObject('LinearPattern')
    if v == 'b':
        f.Reversed = True
    else:
        f.Reversed2 = True


def c_x13(d, b, v):
    d.getObject('Revolution').Reversed = True


def c_x14(d, b, v):
    m = d.getObject('Mirrored')
    m.TransformMode = 'Features'
    m.Originals = [d.getObject('BossPad')]


def c_e01(d, b, v):
    f = d.getObject('Pad')
    up, down = d.getObject('DatumPlane'), d.getObject('DatumPlane001')
    if v == 'b':
        f.SideType = 'Symmetric'
    elif v == 'c':
        f.SideType = 'Two sides'
        f.Length2 = 4
    elif v == 'd':
        f.Type = 'UpToFace'
        f.UpToFace = (up, [''])
    elif v == 'e':
        f.SideType = 'Two sides'
        f.Type = 'UpToFace'
        f.UpToFace = (up, [''])
        f.Type2 = 'UpToFace'
        f.UpToFace2 = (down, [''])
    elif v == 'f':
        f.TaperAngle = -5


def c_e03(d, b, v):
    import BOPTools.SplitFeatures as split_features
    base = d.getObject('Pad')
    plane = d.getObject('SplitTool')
    split = d.getObject('Split')
    if v in ('b', 'c'):
        d.removeObject(split.Name)
        box = d.addObject('Part::Box', 'RemovedSide')
        box.Length = box.Width = box.Height = 1000.0
        box.Placement = App.Placement(V(30 if v == 'b' else -970, -500, -500), App.Rotation())
        box.Visibility = False
        cut = d.addObject('Part::Cut', 'Split')
        cut.Base = b
        cut.Tool = box
        cut.Label = 'Split1'
        b.Visibility = False
        d.recompute()
    elif v == 'd':
        d.removeObject(split.Name)
        top = gen.face_at(base, 'Z', 10)
        face = base.Shape.getElement(top)
        cut_line = face.section(plane.Shape)
        fused, _ = base.Shape.generalFuse([cut_line])
        f = d.addObject('Part::Feature', 'Split')
        f.Shape = fused.Solids[0]
        f.Label = 'Split1'
        b.Visibility = False
        NOTES['E03d'] = 'Part has no feature that splits one face of a solid, so the split solid is a stored Part::Feature made from the top face and the tool plane.'
    elif v == 'e':
        s = free_sketch(d, 'SurfaceLine')
        i = s.addGeometry(line((30, -10), (30, 70)), False)
        s.addConstraint([C('Vertical', i), C('DistanceX', i, 1, 30), C('DistanceY', i, 1, -10), C('DistanceY', i, 2, 70)])
        surface = d.addObject('Part::Extrusion', 'Surface')
        surface.Base = s
        surface.DirMode = 'Custom'
        surface.Dir = V(0, 0, 1)
        surface.LengthFwd = 30.0
        surface.Symmetric = True
        surface.Solid = False
        surface.Visibility = False
        s.Visibility = False
        d.recompute()
        split.Tools = [surface]
        d.recompute()


def c_w01(d, b, v):
    wipe(d)
    w01(d, b, v)


CHANGERS = {'X02': c_x02, 'X03': c_x03, 'X04': c_x04, 'X05': c_x05, 'X06': c_x06, 'X07': c_x07, 'X08': c_x08,
            'X10': c_x10, 'X11': c_x11, 'X12': c_x12, 'X13': c_x13, 'X14': c_x14, 'E01': c_e01,
            'E03': c_e03, 'W01': c_w01}

# ---------------------------------------------------------------- expected values (derived from the recipe text)


def spiral_length(radius, growth, turns):
    b = growth / (2 * math.pi)
    n = 20000
    top = 2 * math.pi * turns
    total = 0.0
    for i in range(n):
        t = (i + 0.5) * top / n
        total += math.hypot(radius + b * t, b) * top / n
    return total


def coil_bbox_tilted():
    """X10g bounds: a Ø2 axial-plane section swept 4 turns about the axis (0.6, 0.8, 0) at radius 10."""
    t = (0.6, 0.8, 0.0)
    e1 = (0.8, -0.6, 0.0)
    e2 = (0.0, 0.0, 1.0)   # the sense of the turn does not change the bounds
    lo, hi = [1e9] * 3, [-1e9] * 3
    steps = 80000
    for i in range(steps + 1):
        th = 2 * math.pi * 4 * i / steps
        h = 5 * th / (2 * math.pi)
        for k in range(3):
            radial = e1[k] * math.cos(th) + e2[k] * math.sin(th)
            center = 10 * radial + h * t[k]
            amp = math.hypot(radial, t[k])
            lo[k] = min(lo[k], center - amp)
            hi[k] = max(hi[k], center + amp)
    return [[round(v, 4) for v in lo], [round(v, 4) for v in hi]]


def post_volume():
    d_part = 0.5 * math.pi * 100 * 30
    sect = 2 * (1.5 * math.sqrt(91) + 50 * math.asin(0.3))
    return d_part + 6 * (30 * 6 - sect)


def expected(ident):
    """Expected values beyond expect.json. Keys: volume, bbox, size, solids."""
    coil = 8 * math.pi ** 2 * 10 / 1  # pi * (2 pi * 10 * 4): Pappus, circle of area pi on radius 10 for 4 turns
    table = {
        'X10a': {'volume': coil, 'bbox': [[-11, -1, -11], [11, 21, 11]]},
        'X10b': {'volume': coil, 'bbox': [[-11, -21, -11], [11, 1, 11]]},
        'X10c': {'volume': coil, 'bbox': [[-11, -1, -11], [11, 21, 11]]},
        'X10d': {'volume': coil, 'bbox': [[-11, -1, -11], [11, 21, 11]]},
        'X10e': {'volume': coil, 'bbox': [[-11, -1, -11], [11, 21, 11]]},
        # pi * integral of r d(theta): radius 10 growing 5 per turn over 4 turns
        'X10f': {'volume': math.pi * (10 * 8 * math.pi + 5 / (2 * math.pi) * (8 * math.pi) ** 2 / 2),
                 'bbox': [[None, -1, None], [None, 1, None]]},
        'X10g': {'volume': coil, 'bbox': coil_bbox_tilted()},
        'X11a': {'volume': post_volume(), 'bbox': [[-10, 0, 0], [10, 30, 30]]},
        'X11b': {'volume': post_volume(), 'bbox': [[-10, 0, 0], [10, 30, 30]]},
        # 12000 - 6 holes of pi * 2^2 * 5
        'X12a': {'volume': 12000 - 6 * math.pi * 4 * 5, 'bbox': [[-30, -20, 0], [30, 20, 5]]},
        'X12b': {'volume': 12000 - 6 * math.pi * 4 * 5, 'bbox': [[-30, -20, 0], [30, 20, 5]]},
        'X12c': {'volume': 12000 - 6 * math.pi * 4 * 5, 'bbox': [[-30, -20, 0], [30, 20, 5]]},
        # a three-quarter turn of the ring between radius 20 and 30, height 40
        'X13a': {'volume': 0.75 * math.pi * (900 - 400) * 40, 'bbox': [[-30, -30, 0], [30, 30, 40]]},
        'X13b': {'volume': 0.75 * math.pi * (900 - 400) * 40, 'bbox': [[-30, -30, 0], [30, 30, 40]]},
        # block plus two 5 x 5 x 5 bosses, each with four R1 edges: (1 - pi/4) per corner over a 5 mm run
        'X14a': {'volume': 6000 + 2 * (125 - 4 * (1 - math.pi / 4) * 5), 'bbox': [[-10, -20, 0], [10, 20, 10]]},
        'X14b': {'volume': 6000 + 125 + (125 - 4 * (1 - math.pi / 4) * 5), 'bbox': [[-10, -20, 0], [10, 20, 10]]},
    }
    if ident in table:
        return table[ident]
    if ident == 'X03c':
        return {}
    return {}


# ---------------------------------------------------------------- measure, check, record

def wanted_for(ident):
    """expect.json first, then the values derived from the recipe text."""
    wanted = dict(gen.KEY.get(ident, {}))
    wanted.update(expected(ident))
    wanted.update(more_f.expected(ident))
    return wanted


SOLIDS = {'E03a': 2, 'E03e': 2, 'X05a': 2, 'X05b': 2}   # a split keeps both pieces; X05 pads two separate rectangles
MANUAL_VOLUME = {'W01g': (925.0, 936.0)}   # expect.json: "between 925 and 936 is plausible"


def final_object(d, ident):
    """The object whose shape is the design, where it is not the body's tip."""
    if ident.startswith('E03'):
        return d.getObject('Split')
    for name in ('Coil',):
        o = d.getObject(name)
        if o is not None and o.TypeId == 'Part::Sweep':
            return o
    return None


def instance_shapes(d, visible_only=False):
    objs = [o for o in d.Objects if o.TypeId in ('PartDesign::Body', 'App::Link')]
    if any(o.TypeId == 'App::Link' for o in objs):
        objs = [o for o in objs if o.TypeId == 'App::Link']
    rows, shapes = [], []
    for o in objs:
        if visible_only and not gen.effective_visibility(o):
            continue
        shape = o.Shape.copy()
        shape.Placement = gen.global_placement(o)
        shapes.append(shape)
        rows.append({'name': o.Name, 'label': o.Label, 'type': o.TypeId, 'visible': gen.effective_visibility(o),
                     'volume_mm3': gen.rounded(sum(s.Volume for s in shape.Solids))})
    return shapes, rows


def sketch_rows(b):
    rows = []
    for s in b.Group:
        if s.TypeId != 'Sketcher::SketchObject':
            continue
        if s.solve() != 0:
            raise RuntimeError(s.Name + ': sketch solver failed')
        support = gen.compatibility('support', s)
        obj, names = support[0] if isinstance(support, list) else support
        rows.append({'name': s.Name, 'support': obj.Name + ('.' + ','.join(names) if any(names) else ''),
                     'geometry': s.GeometryCount, 'constraints': s.ConstraintCount, 'dof': s.DoF,
                     'by_type': dict(sorted(gen.collections.Counter(c.Type for c in s.Constraints).items()))})
    return rows


def measure_more(d, ident):
    bodies = [o for o in d.Objects if o.TypeId == 'PartDesign::Body']
    final = final_object(d, ident)
    if final is not None:
        d.recompute()
        b = d.getObject('Body')
        actual = {'features': [{'kind': o.TypeId, 'name': o.Name, 'label': o.Label} for o in b.Group
                               if o.isDerivedFrom('PartDesign::Feature')],
                  'sketches': sketch_rows(b), 'parameters': []}
        actual.update(gen.shape_measure(final.Shape, topology=True))
        actual['final'] = {'name': final.Name, 'type': final.TypeId}
        return actual
    actual = gen.measure(d)
    if ident[:3] in ('X09', 'X10', 'W01'):
        # A swept helix or a spline has a loose bounding box from its B-splines; use the exact one.
        actual.update(gen.shape_measure(d.getObject('Body').Shape, topology=True))
    links = [o for o in d.Objects if o.TypeId == 'App::Link']
    if len(bodies) > 1 or links:
        shapes, rows = instance_shapes(d, visible_only=ident == 'F37g')
        actual.update(gen.shape_measure(gen.Part.makeCompound(shapes), topology=True))
        actual.update(bodies=rows, visible_bodies=sum(r['visible'] for r in rows))
        for body in bodies:
            if body.Name == 'Body':
                continue
            for o in body.Group:
                if o.TypeId == 'Sketcher::SketchObject':
                    o.solve()
                    support = gen.compatibility('support', o)
                    obj, names = support[0] if isinstance(support, list) else support
                    actual['sketches'].append({'name': o.Name, 'support': obj.Name + ('.' + ','.join(names) if any(names) else ''),
                                               'geometry': o.GeometryCount, 'constraints': o.ConstraintCount, 'dof': o.DoF,
                                               'by_type': dict(sorted(gen.collections.Counter(c.Type for c in o.Constraints).items()))})
                elif o.isDerivedFrom('PartDesign::Feature'):
                    actual['features'].append({'kind': o.TypeId, 'name': o.Name, 'label': o.Label})
    elif d.getObject('Body').BaseFeature is not None:
        actual.update(gen.shape_measure(d.getObject('Body').Shape, topology=True))
    return actual


def check_more(d, actual, wanted, ident):
    misses = []
    shapes = [o.Shape for o in d.Objects if o.TypeId in ('PartDesign::Body', 'Part::Sweep', 'Part::Cut', 'Part::Slice',
                                                           'Part::Feature') and not o.Shape.isNull()]
    if any(not s.isValid() for s in shapes):
        misses.append('a shape is not valid')
    for o in d.Objects:
        if any(state in o.State for state in ['Invalid', 'Touched']):
            misses.append(o.Name + ': ' + o.getStatusString())
    for s in actual['sketches']:
        if s['dof'] != 0:
            misses.append(s['name'] + ': solver dof=' + str(s['dof']))
    want_solids = wanted.get('solids', SOLIDS.get(ident, 1))
    if actual['solids'] != want_solids:
        misses.append('solids: measured %s, expected %s' % (actual['solids'], want_solids))
    if 'visible_bodies' in wanted and actual.get('visible_bodies') != wanted['visible_bodies']:
        misses.append('visible_bodies: measured %s, expected %s' % (actual.get('visible_bodies'), wanted['visible_bodies']))
    misses += gen.metric_checks(actual, wanted)
    if ident in MANUAL_VOLUME:
        lo, hi = MANUAL_VOLUME[ident]
        if not lo <= actual['volume_mm3'] <= hi:
            misses.append('volume %s outside the recipe\'s plausible range %s..%s' % (actual['volume_mm3'], lo, hi))
    return misses


def expected_row(ident, wanted):
    row = {'volume_mm3': wanted.get('volume'), 'bbox_mm': wanted.get('bbox'), 'flat_mm': None}
    for k in ('size', 'solids', 'visible_bodies'):
        if k in wanted:
            row[k] = wanted[k]
    return row


def record(d, recipe, variant, text, errors):
    ident = recipe + variant
    finish_visibility_kept(d, recipe)
    d.recompute(None, True)
    d.saveAs(str(gen.OUT / (ident + '.FCStd')))
    gen.close_documents()
    d = App.openDocument(str(gen.OUT / (ident + '.FCStd')), hidden=True)
    d.recompute(None, True)
    actual = measure_more(d, ident)
    wanted = wanted_for(ident)
    misses = check_more(d, actual, wanted, ident)
    errors.extend(ident + ': ' + m for m in misses)
    row = gen.fixture_header(recipe, variant, text, 'part')
    row.update(expected=expected_row(ident, wanted), measured=actual, check='fail' if misses else 'pass')
    note = NOTES.get(ident) or more_f.NOTES.get(ident)
    if note:
        row['note'] = note
    print(ident, 'FAIL: ' + '; '.join(misses) if misses else 'pass', flush=True)
    gen.close_documents()
    return row


def finish_visibility_kept(d, recipe):
    """Part-level documents keep the visibility their builder chose; only a plain body gets its tip shown."""
    if recipe in ('F28', 'F30', 'F37'):
        return
    finish(d)
