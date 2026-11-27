"""CC0-1.0. The F recipes that need more than gen.py's single-body builders.

F19 (a Part::Box as the body's base feature), F22 (two bodies, one moved), F23 (a
pocket and its pattern), F28 (components with visibility), F29 (regions of two
circles), F30 (links in two components), F32 to F35 (history of a box, a plate,
a window and countersunk holes), F37 (components whose cylinder starts on another
component's face), and the thin wall of F20d.
"""
import math

import gen
from gen import App, Part, Sketcher, V, C
from more_common import (edge_names, own, sk, rect, edges, pad_of, pocket_of, wipe, auto_constrain, dimension_all,
                         arc, line, circle_geo, box_edges)

F_RECIPES = ('F19', 'F22', 'F23', 'F28', 'F29', 'F30', 'F32', 'F33', 'F34', 'F35', 'F37')
NOTES = {}
UNION_NOTE = ('The volume is the sum of the separate bodies, so overlaps are counted twice (a body per Fusion body, as the recipe says); '
              'the volume of their union is %s mm3.')


def local_point(s, x, y, z):
    """Sketch-local coordinates of a global point, for sketches attached to a face."""
    p = s.Placement.inverse().multVec(V(x, y, z))
    assert abs(p.z) < 1e-6, p
    return p


def finish_all(d):
    for body in [o for o in d.Objects if o.TypeId == 'PartDesign::Body']:
        features = [o for o in body.Group if o.isDerivedFrom('PartDesign::Feature')]
        if features:
            body.Tip = features[-1]
        for o in body.Group:
            o.Visibility = o == body.Tip
        body.Visibility = body.Label != 'L-part'
    d.recompute()


def block_on(b):
    return pad_of(b, rect_s(b, -10, -15, 20, 30, True), 10)


def rect_s(b, x0, y0, w, h, centered=False, support=None, face=None, name='Sketch'):
    s = sk(b, support, face, name)
    rect(s, x0, y0, w, h, centered)
    return s


# ---------------------------------------------------------------- builds

def build(recipe):
    d, b = gen.new_doc(recipe)
    {'F19': f19, 'F22': f22, 'F23': f23, 'F28': f28, 'F29': f29, 'F30': f30, 'F32': f32, 'F33': f33,
     'F34': f34, 'F35': f35, 'F37': f37}[recipe](d, b)
    d.recompute()
    finish_all(d)
    return d


def f19(d, b):
    box = d.addObject('Part::Box', 'BaseBox')
    box.Length, box.Width, box.Height = 20, 30, 10
    d.recompute()
    b.BaseFeature = box
    d.recompute()
    box.Visibility = False
    if abs(b.Shape.Volume - 6000) > 1e-6:
        raise RuntimeError('the body did not take the box as its base feature: %s' % b.Shape.Volume)


def f22(d, b):
    block_on(b)
    second = d.addObject('PartDesign::Body', 'SecondBody')
    pad_of(second, rect_s(second, 30, 0, 10, 10), 10)


def f23(d, b):
    s = rect_s(b, 0, 0, 60, 40)
    base = pad_of(b, s, 5)
    c = sk(b, base, gen.face_at(base, 'Z', 5), 'HoleSketch')
    p = local_point(c, 5, 5, 5)
    gen.circle(c, p.x, p.y, 2)
    cut = b.newObject('PartDesign::Pocket', 'HolePocket')
    cut.Profile = c
    cut.Type = 'ThroughAll'
    d.recompute()
    c.Visibility = False
    gen.compatibility('pattern', s, cut, b)
    NOTES['F23a'] = 'PartDesign patterns features, not faces: the pattern repeats the Pocket that cut the hole, which gives the same faces.'


def f28(d, b):
    one = d.addObject('App::Part', 'Component1')
    one.addObject(b)
    b.Label = 'Body1'
    pad_of(b, rect_s(b, -10, -15, 20, 30, True), 10)
    two = d.addObject('App::Part', 'Component2')
    cyl = two.newObject('PartDesign::Body', 'Cylinder')
    cs = sk(cyl)
    gen.circle(cs, 40, 0, 8)
    pad_of(cyl, cs, 15)
    blk = two.newObject('PartDesign::Body', 'Block')
    pad_of(blk, rect_s(blk, 60, -5, 10, 10), 5)


def f29(d, b, region='a'):
    s = sk(b)
    ca = circle_geo(s, 0, 0, 20, 'A')
    cb = circle_geo(s, 0, -20, 6, 'B')
    y = -19.1
    x = math.sqrt(400 - y * y)
    two_pi = 2 * math.pi
    a_r, a_l = math.atan2(y, x) % two_pi, math.atan2(y, -x) % two_pi          # on circle A
    b_r, b_l = math.atan2(y + 20, x), math.atan2(y + 20, -x)                 # on circle B
    if region == 'd':
        d.getObject('Body')  # circle A alone is the whole disc
        pad_of(b, s, 10, 'Pad', ['Edge1'])
        return
    if region == 'a':
        first = s.addGeometry(arc(0, 0, 20, a_r, a_l + two_pi if a_l < a_r else a_l), False)   # A outside B, the long way
        second = s.addGeometry(arc(0, -20, 6, b_r, b_l), False)                                # B inside A
        joins = [(first, 1, second, 1), (first, 2, second, 2)]
        centers = [(first, ca), (second, cb)]
    elif region == 'b':
        first = s.addGeometry(arc(0, -20, 6, b_r, b_l), False)                                 # B inside A
        second = s.addGeometry(arc(0, 0, 20, a_l, a_r), False)                                 # A inside B
        joins = [(first, 1, second, 2), (first, 2, second, 1)]
        centers = [(first, cb), (second, ca)]
    else:
        first = s.addGeometry(arc(0, -20, 6, b_l, b_r + two_pi), False)                        # B outside A
        second = s.addGeometry(arc(0, 0, 20, a_l, a_r), False)                                 # A inside B
        joins = [(first, 1, second, 1), (first, 2, second, 2)]
        centers = [(first, cb), (second, ca)]
    for g, circle in centers:
        s.addConstraint([C('Coincident', g, 3, circle, 3), C('Equal', g, circle)])
    for ga, pa, gb, pb in joins:
        s.addConstraint(C('Coincident', ga, pa, gb, pb))
    d.recompute()
    pad_of(b, s, 10, 'Pad', edges(2, 2))


def f30(d, b):
    b.Label = 'L-part'
    s = sk(b)
    pts = [(0, 0), (40, 0), (40, 10), (10, 10), (10, 20), (0, 20)]
    for i in range(6):
        s.addGeometry(line(pts[i], pts[(i + 1) % 6]), False)
    auto_constrain(s)
    dimension_all(s)
    pad_of(b, s, 10)
    b.Visibility = False
    for name, owner_placement in (('Owner A', App.Placement()),
                                  ('Owner B', App.Placement(V(110, 130, 170), App.Rotation(V(0, 0, 1), 180)))):
        owner = d.addObject('App::Part', name.replace(' ', ''))
        owner.Label = name
        link = d.addObject('App::Link', 'LPart' + name[-1])
        link.setLink(b)
        link.Placement = App.Placement(V(10, 0, 0), App.Rotation())
        owner.addObject(link)
        owner.Placement = owner_placement


def f32(d, b, up_to='a'):
    box = pad_of(b, rect_s(b, -20, -20, 40, 40, True), 30)
    s = sk(b, name='FlangeSketch')
    rect(s, 20, -20, 10, 40, tag='1')
    rect(s, -30, -20, 10, 40, tag='2')
    pad_of(b, s, 3, 'FlangePad')
    if up_to in ('b', 'c'):
        add_f32_fillet(d, b)
    if up_to == 'c':
        add_f32_chamfer(d, b)
    NOTES['F32a'] = 'The flange sketch sits on the XY plane (z = 0, the box\'s bottom face) and is padded up 3, which starts the flanges on that face.'


def add_f32_fillet(d, b):
    base = d.getObject('FlangePad')
    names = []
    for x in (-20, 20):
        for y in (-20, 20):
            found = [n for n in box_edges(base, xmin=x, xmax=x, ymin=y, ymax=y, zmax=30)]
            found = [n for n in found if abs(base.Shape.Edges[int(n[4:]) - 1].BoundBox.ZMin - 3) < 1e-6]
            assert len(found) == 1, (x, y, found)
            names += found
    f = b.newObject('PartDesign::Fillet', 'Fillet')
    f.Base = (base, names)
    f.Radius = 4
    d.recompute()


def add_f32_chamfer(d, b):
    base = d.getObject('Fillet')
    names = box_edges(base, zmin=30, zmax=30)
    assert len(names) == 8, names
    c = b.newObject('PartDesign::Chamfer', 'Chamfer')
    c.Base = (base, names)
    c.ChamferType = 'Equal distance'
    c.Size = 0.5
    d.recompute()


def f33(d, b, strips_split=True):
    s = sk(b)
    segs = []
    ys = (-20, 0, 20) if strips_split else (-20, 20)
    # Outer frame, split where the strip lines meet it.
    for y in (-20, 20):
        xs = (-20, -17, 17, 20)
        segs += [((xs[i], y), (xs[i + 1], y)) for i in range(3)]
    for x in (-20, -17, 17, 20):
        segs += [((x, ys[i]), (x, ys[i + 1])) for i in range(len(ys) - 1)]
    if strips_split:
        segs += [((-20, 0), (-17, 0)), ((17, 0), (20, 0))]
    for a, c in segs:
        s.addGeometry(line(a, c), False)
    n = len(segs)
    s.addGeometry(Part.Circle(V(0, 0, 0), V(0, 0, 1), 7.5), False)
    auto_constrain(s)
    dimension_all(s)
    on_plate = lambda a, c: ((a[1] == c[1] and -17 <= min(a[0], c[0]) and max(a[0], c[0]) <= 17)
                             or (a[0] == c[0] and abs(a[0]) == 17))
    # Extrude1: the plate between the strips (x = -17 ... 17) outside the circle; Extrude2: the strip pieces.
    plate = [i for i, (a, c) in enumerate(segs) if on_plate(a, c)] + [n]
    pad_of(b, s, 3, 'Pad', edge_names(s, plate))
    # Extrude2 takes the strip pieces. They share the strip lines and the short cross lines with the plate and with each
    # other, and a profile cannot pick edges that meet three at a point, so the strips are drawn again, dimensioned from
    # the origin, in a second sketch (the two pieces of a strip meet along the cross line and join into one wall).
    w = sk(b, name='StripSketch')
    for k, x0 in enumerate((-20, 17)):
        rect(w, x0, -20, 3, 40, tag='_%d' % k)
    pad_of(b, w, 15, 'WallPad')
    NOTES['F33a'] = NOTES['F33b'] = ('Extrude2 takes its strips from a second sketch, StripSketch (two 3 x 40 rectangles): FreeCAD cannot pick sketch edges that '
                                     'meet three at a point (the short cross line meets the strip line), so one Pad cannot take the pieces from Sketch.')
    b.AllowCompound = True


def f34(d, b):
    pad_of(b, rect_s(b, -30, -20, 60, 40, True), 10).Midplane = True
    s = sk(b, name='WindowSketch')
    r = 4
    top = [-16, -11.5, -8.5, 8.5, 11.5, 16]
    segs = {}     # name -> (a, b): every piece of the sketch, split where lines meet
    for tag, y in (('T', 12), ('B', -12)):
        for i in range(5):
            segs['%s%d' % (tag, i + 1)] = ((top[i], y), (top[i + 1], y))
    segs['SL'] = ((-20, -8), (-20, 8))
    segs['SR'] = ((20, -8), (20, 8))
    # The four rib lines, each split at the crossings (+-1.5, 0) and (0, +-1.8).
    ribs = {'1a': [(-11.5, -12), (-1.5, 0), (0, 1.8), (8.5, 12)],
            '1b': [(-8.5, -12), (0, -1.8), (1.5, 0), (11.5, 12)],
            '2a': [(11.5, -12), (1.5, 0), (0, 1.8), (-8.5, 12)],
            '2b': [(8.5, -12), (0, -1.8), (-1.5, 0), (-11.5, 12)]}
    for name, pts in ribs.items():
        for i in range(3):
            segs['R%s_%d' % (name, i + 1)] = (pts[i], pts[i + 1])
    order = list(segs)
    for name in order:
        s.addGeometry(line(*segs[name]), False)
    for cx, cy, a0 in ((16, 8, 0), (-16, 8, math.pi / 2), (-16, -8, math.pi), (16, -8, 3 * math.pi / 2)):
        s.addGeometry(arc(cx, cy, r, a0, a0 + math.pi / 2), False)
    auto_constrain(s)
    dimension_all(s)
    # The four openings around the ribs; the rib arms and the small diamond stay solid.
    wanted = ['SL', 'T1', 'B1', 'R2b_3', 'R1a_1',      # left
              'SR', 'T5', 'B5', 'R1b_3', 'R2a_1',      # right
              'T3', 'R2a_3', 'R1a_3',                  # top
              'B3', 'R1b_1', 'R2b_1']                  # bottom
    names = edge_names(s, [order.index(n) for n in wanted] + [len(order) + j for j in range(4)])
    p = b.newObject('PartDesign::Pocket', 'WindowCut')
    p.Profile = (s, names)
    p.Type = 'ThroughAll'
    p.SideType = 'Symmetric'
    d.recompute()
    s.Visibility = False


def f35(d, b, count=4):
    base = pad_of(b, rect_s(b, -20, -20, 40, 40, True), 10)
    s = sk(b, base, gen.face_at(base, 'Z', 10), 'HoleSketch')
    pts = [(10, 10), (-10, 10), (-10, -10), (10, -10)][:count]
    for i, (x, y) in enumerate(pts):
        p = local_point(s, x, y, 10)
        circle_geo(s, p.x, p.y, 2.5, str(i))
    d.recompute()
    h = b.newObject('PartDesign::Hole', 'Hole')
    h.Profile = s
    h.Diameter = 5
    h.HoleCutType = 'Countersink'
    h.HoleCutDiameter = 10
    h.HoleCutCountersinkAngle = 90
    h.DepthType = 'Dimension'
    h.Depth = 6
    h.DrillPoint = 'Angled'
    h.DrillPointAngle = 118
    h.DrillForDepth = False
    d.recompute()
    s.Visibility = False


def cylinder_from(d, cyl, support, face, z0, name='CylinderSketch', pad_name='CylinderPad', shift=0):
    binder = cyl.newObject('PartDesign::SubShapeBinder', 'StartFace')
    binder.Support = [(support, [face])]
    d.recompute()
    s = sk(cyl, binder, 'Face1', name)
    if shift:
        # A binder gives the face in its own component's frame; the copy sits `shift` higher.
        s.AttachmentOffset = App.Placement(V(0, 0, shift), App.Rotation())
        d.recompute()
    p = local_point(s, 20, 10, z0)
    gen.circle(s, p.x, p.y, 4)
    pad = pad_of(cyl, s, 15, pad_name)
    if abs(pad.Shape.BoundBox.ZMin - z0) > 1e-6:
        pad.Reversed = not pad.Reversed
        d.recompute()
    assert abs(pad.Shape.BoundBox.ZMin - z0) < 1e-6 and abs(pad.Shape.BoundBox.ZMax - z0 - 15) < 1e-6, pad.Shape.BoundBox
    return pad


def f37(d, b):
    a = d.addObject('App::Part', 'A')
    a.addObject(b)
    b.Label = 'A box'
    pad_a = pad_of(b, rect_s(b, 0, 0, 40, 20), 10)
    comp_b = d.addObject('App::Part', 'B')
    plate = comp_b.newObject('PartDesign::Body', 'Plate')
    pp = pad_of(plate, rect_s(plate, 10, 0, 20, 20), 5)
    pp.Reversed = True
    d.recompute()
    cyl = comp_b.newObject('PartDesign::Body', 'Cylinder')
    cylinder_from(d, cyl, pad_a, gen.face_at(pad_a, 'Z', 10), 10)


# ---------------------------------------------------------------- twins

def change(d, recipe, variant):
    b = d.getObject('Body')
    if recipe == 'F19':
        d.getObject('BaseBox').Height = 15
    elif recipe == 'F22':
        second = d.getObject('SecondBody')
        # Align puts the second body's bottom face center (35, 5, 0) on the first body's top face center (0, 0, 10);
        # Move/Copy translates it 20 along Y.
        second.Placement = App.Placement(V(-35, -5, 10) if variant == 'b' else V(0, 20, 0), App.Rotation())
    elif recipe == 'F28':
        if variant == 'b':
            d.getObject('Component2').Visibility = False
        else:
            d.getObject('Cylinder').Visibility = False
        d.recompute()
        return
    elif recipe == 'F29':
        wipe(d)
        f29(d, b, variant)
    elif recipe == 'F30':
        d.getObject('OwnerA').Placement = App.Placement(V(20, 30, 50), App.Rotation())
    elif recipe == 'F32':
        add_f32_fillet(d, b)
        if variant == 'c':
            add_f32_chamfer(d, b)
    elif recipe == 'F33':
        wipe(d)
        f33(d, b, strips_split=False)
    elif recipe == 'F35':
        if variant == 'b':
            d.getObject('Hole').DrillPoint = 'Flat'
        else:
            wipe(d)
            f35(d, b, count=1)
    elif recipe == 'F37':
        change_f37(d, variant)
    d.recompute()
    finish_all(d)
    if recipe == 'F37' and variant == 'g':
        d.getObject('Body').Visibility = False


def change_f37(d, v):
    a_body = d.getObject('Body')
    pad_a = d.getObject('Pad')
    cyl = d.getObject('Cylinder')
    plate = d.getObject('Plate')
    pad_p = plate.Group[-1] if plate.Group[-1].TypeId == 'PartDesign::Pad' else d.getObject('Pad001')

    def restart(support, face, z0, shift=0):
        for o in reversed(list(cyl.Group)):
            d.removeObject(o.Name)
        cylinder_from(d, cyl, support, face, z0, shift=shift)

    NOTES.update({'F37b': UNION_NOTE % 10251.33, 'F37c': UNION_NOTE % 10000, 'F37e': UNION_NOTE % 18502.65})
    if v == 'b':
        restart(pad_a, gen.face_at(pad_a, 'Z', 0), 0)
    elif v == 'c':
        restart(pad_p, gen.face_at(pad_p, 'Z', -5), -5)
    elif v == 'd':
        f = a_body.newObject('PartDesign::Fillet', 'Fillet')
        f.Base = (pad_a, box_edges(pad_a, zmin=10, zmax=10))
        f.Radius = 2
        d.recompute()
    elif v == 'e':
        d.copyObject(d.getObject('A'), True)
        copy = next(o for o in d.Objects if o.TypeId == 'App::Part' and o.Name not in ('A', 'B'))
        copy.Placement = App.Placement(V(0, 0, 20), App.Rotation())
    elif v == 'f':
        second = next(o for o in d.Objects if o.TypeId == 'App::Part' and o.Name not in ('A', 'B'))
        body2 = next(o for o in second.Group if o.TypeId == 'PartDesign::Body')
        pad2 = next(o for o in body2.Group if o.TypeId == 'PartDesign::Pad')
        restart(pad2, gen.face_at(pad2, 'Z', 10), 30, shift=20)
    elif v == 'g':
        # Combine consumes its tool (Keep Tools off): the box's body leaves component A and becomes the Combine's tool.
        d.getObject('A').removeObject(a_body)
        combine = plate.newObject('PartDesign::Boolean', 'Combine')
        combine.Group = [a_body]
        combine.Type = 'Fuse'
        d.recompute()
        a_body.Visibility = False


# ---------------------------------------------------------------- the thin wall of F20d

def thin_wall(d):
    """F20d: PartDesign's Pad has no thin mode, so a wall 2 mm thick centered on the rectangle's outline is a ring
    sketch whose two outlines follow the rectangle by expression, padded 10."""
    b = d.getObject('Body')
    s = d.getObject('Sketch')
    sheet = d.addObject('Spreadsheet::Sheet', 'ThinWall')
    sheet.set('A1', 'thickness')
    sheet.set('B1', '2 mm')
    sheet.setAlias('B1', 'thickness')
    d.recompute()
    for g in range(4):
        s.setConstruction(g, True)
    outer = rect(s, -11, -16, 22, 32, True, '_outer')
    inner = rect(s, -9, -14, 18, 28, True, '_inner')
    s.setExpression('Constraints.width_outer', 'Constraints.width + ThinWall.thickness')
    s.setExpression('Constraints.height_outer', 'Constraints.height + ThinWall.thickness')
    s.setExpression('Constraints.width_inner', 'Constraints.width - ThinWall.thickness')
    s.setExpression('Constraints.height_inner', 'Constraints.height - ThinWall.thickness')
    d.recompute()
    NOTES['F20d'] = ('PartDesign\'s Pad has no Thin Extrude mode: the wall is a ring sketch (the rectangle offset 1 mm each way, driven '
                     'by a ThinWall.thickness cell) padded 10; the original rectangle stays as construction geometry.')


# ---------------------------------------------------------------- expected values (derived from the recipe text)

def expected(ident):
    pi = math.pi
    plate = 3 * (34 * 40 - pi * 7.5 ** 2)
    box = 40 * 40 * 30 + 2 * 10 * 40 * 3
    fillet = 4 * (16 - 4 * pi) * 27
    chamfer = 128 * 0.125 + 4 * 0.125 * (pi / 2) * (4 - 0.5 / 3)
    window = 960 - 4 * (16 - 4 * pi)
    ribs = 2 * 72 - 0.5 * 3 * 3.6
    csk = pi * 2.5 / 3 * (25 + 12.5 + 6.25)
    shaft = pi * 6.25 * 3.5
    tip = pi * 6.25 * (2.5 / math.tan(math.radians(59))) / 3
    one_hole = csk + shaft + (tip if not ident.startswith('F35b') else 0)
    cyl = pi * 16 * 15
    r = 2.0
    rim = 120 * (1 - pi / 4) * r * r - 4 * r ** 3 * (5 / 3 - pi / 2)
    table = {
        'F28a': {'solids': 3, 'visible_bodies': 3}, 'F28b': {'solids': 3, 'visible_bodies': 1},
        'F28c': {'solids': 3, 'visible_bodies': 2},
        'F22a': {'solids': 2}, 'F22b': {'solids': 2}, 'F22c': {'solids': 2},
        'F30a': {'volume': 10000, 'bbox': [[10, 0, 0], [100, 130, 180]], 'solids': 2},
        'F30b': {'volume': 10000, 'bbox': [[30, 30, 50], [100, 130, 180]], 'solids': 2},
        'F32a': {'volume': box, 'bbox': [[-30, -20, 0], [30, 20, 30]]},
        'F32b': {'volume': box - fillet, 'bbox': [[-30, -20, 0], [30, 20, 30]]},
        'F32c': {'volume': box - fillet - chamfer, 'bbox': [[-30, -20, 0], [30, 20, 30]]},
        'F33a': {'volume': plate + 3600, 'bbox': [[-20, -20, 0], [20, 20, 15]]},
        'F33b': {'volume': plate + 3600, 'bbox': [[-20, -20, 0], [20, 20, 15]]},
        'F34a': {'volume': 24000 - 10 * (window - ribs), 'bbox': [[-30, -20, -5], [30, 20, 5]]},
        'F35a': {'volume': 16000 - 4 * one_hole, 'bbox': [[-20, -20, 0], [20, 20, 10]]},
        'F35b': {'volume': 16000 - 4 * one_hole, 'bbox': [[-20, -20, 0], [20, 20, 10]]},
        'F35c': {'volume': 16000 - one_hole_for('F35a'), 'bbox': [[-20, -20, 0], [20, 20, 10]]},
        'F37a': {'volume': 10000 + cyl, 'bbox': [[0, 0, -5], [40, 20, 25]], 'solids': 3},
        'F37b': {'volume': 10000 + cyl, 'bbox': [[0, 0, -5], [40, 20, 15]], 'solids': 3},
        'F37c': {'volume': 10000 + cyl, 'bbox': [[0, 0, -5], [40, 20, 10]], 'solids': 3},
        'F37d': {'volume': 10000 + cyl - rim, 'bbox': [[0, 0, -5], [40, 20, 25]], 'solids': 3},
        'F37e': {'volume': 18000 + cyl - 0, 'bbox': [[0, 0, -5], [40, 20, 30]], 'solids': 4},
        'F37f': {'volume': 18000 + cyl, 'bbox': [[0, 0, -5], [40, 20, 45]], 'solids': 4},
        'F37g': {'volume': 10000 + cyl, 'bbox': [[0, 0, -5], [40, 20, 25]], 'solids': 2},
    }
    return table.get(ident, {})


def one_hole_for(ident):
    pi = math.pi
    csk = pi * 2.5 / 3 * (25 + 12.5 + 6.25)
    shaft = pi * 6.25 * 3.5
    tip = pi * 6.25 * (2.5 / math.tan(math.radians(59))) / 3
    return csk + shaft + tip
