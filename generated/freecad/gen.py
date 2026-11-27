"""CC0-1.0. Original fixture generator using FreeCAD's public Python API.

Run with run.sh, never with the system Python. No FreeCAD implementation code
is used. Native features compute every solid; no precomputed BREP is assigned.
"""
import collections
import html
import json
import math
import hashlib
import os
import signal
import subprocess
import tempfile
from pathlib import Path
import re
import sys
import traceback

import FreeCAD as App
import FreeCADGui as Gui
import Part
import Sketcher

ROOT = Path(__file__).resolve().parents[2]
VERSION = '.'.join(App.Version()[:3])
OUT = ROOT / 'generated' / ('freecad-' + VERSION)
TOL = {'length_mm': 0.01, 'volume_rel': 1e-4, 'angle_deg': 0.01}
KEY = json.loads((ROOT / 'expect.json').read_text())['files']
BOOKLET = re.search(r'<title>CAD Fixture Recipes v([0-9.]+)</title>', (ROOT / 'recipes.html').read_text())[1]
V = App.Vector
C = Sketcher.Constraint


def compatibility(operation, *args):
    """Keep release-specific public API names and pattern setup in one place."""
    version = tuple(map(int, App.Version()[:2]))
    if operation == 'refold_side':
        # The older kernel selects the opposite stationary half of a refined
        # flat face. Keep the plate at y < fold_start stationary in all sets.
        args[0].invertbend = version < (1, 0)
        return
    if operation in ('attach', 'support'):
        obj = args[0]
        prop = 'Support' if version < (1, 0) else 'AttachmentSupport'
        if operation == 'attach':
            setattr(obj, prop, args[1])
        return getattr(obj, prop)
    sketch, hole, body = args
    if version >= (1, 1):
        pattern = body.newObject('PartDesign::LinearPattern', 'LinearPattern')
        pattern.Originals = [hole]
        pattern.Direction = (sketch, ['H_Axis'])
        pattern.Occurrences = 3
        pattern.setExpression('Length', '(Occurrences - 1) * 10 mm')
        pattern.Direction2 = (sketch, ['V_Axis'])
        pattern.Length2 = 10
        pattern.Occurrences2 = 2
        return pattern
    multi = body.newObject('PartDesign::MultiTransform', 'MultiTransform')
    multi.Originals = [hole]
    transforms = []
    for name, axis, count in [('LinearPattern', 'H_Axis', 3),
                              ('LinearPatternY', 'V_Axis', 2)]:
        pattern = body.newObject('PartDesign::LinearPattern', name)
        pattern.Direction = (sketch, [axis])
        pattern.Occurrences = count
        pattern.setExpression('Length', '(Occurrences - 1) * 10 mm')
        transforms.append(pattern)
    multi.Transformations = transforms
    multi.BaseFeature = hole
    # MultiTransform children describe transforms, not sequential body solids.
    for pattern in transforms:
        pattern.BaseFeature = None
    return multi


def new_doc(recipe):
    d = App.newDocument(recipe + 'a', hidden=True)
    d.Label = recipe + 'a'
    d.Comment = 'CC0-1.0; CAD Fixture Recipes v1.23; generated with FreeCAD ' + VERSION
    d.CreatedBy = ''
    d.License = 'CC0-1.0'
    d.LicenseURL = 'https://creativecommons.org/publicdomain/zero/1.0/'
    b = d.addObject('PartDesign::Body', 'Body')
    return d, b


def sketch(b, support='XY_Plane', face=None, name='Sketch'):
    s = b.newObject('Sketcher::SketchObject', name)
    obj = b.Document.getObject(support) if isinstance(support, str) else support
    compatibility('attach', s, (obj, [face] if face else ['']))
    s.MapMode = 'FlatFace'
    b.Document.recompute()
    return s


def constrain_xy(s, geo, point, x, y):
    if x == 0 and y == 0:
        s.addConstraint(C('Coincident', geo, point, -1, 1))
    else:
        for kind, value, axis in [('DistanceX', x, -2), ('DistanceY', y, -1)]:
            if value == 0:
                s.addConstraint(C('PointOnObject', geo, point, axis))
            else:
                s.addConstraint(C(kind, geo, point, value))


def rectangle(s, x0, y0, w, h, centered=False):
    pts = [(x0, y0), (x0+w, y0), (x0+w, y0+h), (x0, y0+h)]
    for i in range(4):
        s.addGeometry(Part.LineSegment(V(*pts[i], 0), V(*pts[(i+1) % 4], 0)), False)
    for i in range(4):
        s.addConstraint(C('Coincident', i, 2, (i+1) % 4, 1))
        s.addConstraint(C('Horizontal' if i % 2 == 0 else 'Vertical', i))
    if centered:
        s.addConstraint(C('Symmetric', 0, 1, 2, 1, -1, 1))
    else:
        constrain_xy(s, 0, 1, x0, y0)
    width = s.addConstraint(C('Distance', 0, w))
    s.renameConstraint(width, 'width')
    height = s.addConstraint(C('Distance', 1, h))
    s.renameConstraint(height, 'height')
    s.Document.recompute()
    return s


def circle(s, x, y, radius):
    g = s.addGeometry(Part.Circle(V(x, y, 0), V(0, 0, 1), radius), False)
    constrain_xy(s, g, 3, x, y)
    c = s.addConstraint(C('Diameter', g, 2*radius))
    s.renameConstraint(c, 'diameter')
    s.Document.recompute()
    return s


def pad(b, s, length, name='Pad'):
    p = b.newObject('PartDesign::Pad', name)
    p.Profile = s
    p.Length = length
    b.Document.recompute()
    s.Visibility = False
    return p


def block(b):
    return pad(b, rectangle(sketch(b), -10, -15, 20, 30, True), 10)


def face_at(feature, axis, value):
    found = []
    for i, f in enumerate(feature.Shape.Faces, 1):
        box = f.BoundBox
        if abs(getattr(box, axis+'Min')-value) < 1e-6 and abs(getattr(box, axis+'Max')-value) < 1e-6:
            found.append('Face' + str(i))
    assert len(found) == 1, found
    return found[0]


def edge_at(feature, **coords):
    names = []
    for i, e in enumerate(feature.Shape.Edges, 1):
        if all(abs(getattr(e.BoundBox, a+'Min')-v) < 1e-6 and
               abs(getattr(e.BoundBox, a+'Max')-v) < 1e-6 for a, v in coords.items()):
            names.append('Edge' + str(i))
    assert len(names) == 1, names
    return names[0]


def hole(b, base, x, y, diameter):
    s = circle(sketch(b, base, face_at(base, 'Z', base.Shape.BoundBox.ZMax)), x, y, diameter/2)
    # Attached planar faces can have a different local origin. Place the centre
    # using the inverse attachment, rather than assuming face UV coordinates.
    local = s.Placement.inverse().multVec(V(x, y, base.Shape.BoundBox.ZMax))
    # Our top faces have their sketch axes parallel to global XY, at the origin.
    assert (local - V(x, y, 0)).Length < 1e-6, local
    f = b.newObject('PartDesign::Hole', 'Hole')
    f.Profile = s
    f.Diameter = diameter
    f.DepthType = 'ThroughAll'
    f.DrillPoint = 'Flat'
    b.Document.recompute()
    s.Visibility = False
    base.Visibility = False
    return f


def datum(b, z):
    p = b.newObject('PartDesign::Plane', 'DatumPlane')
    compatibility('attach', p, (b.Document.getObject('XY_Plane'), ['']))
    p.MapMode = 'FlatFace'
    p.AttachmentOffset = App.Placement(V(0, 0, z), App.Rotation())
    b.Document.recompute()
    return p


def build(recipe, document_recipe=None):
    d, b = new_doc(document_recipe or recipe)
    if recipe in ['P01', 'P03', 'P04', 'P05', 'P06', 'P09', 'P15']:
        base = block(b)
    if recipe == 'P01':
        pass
    elif recipe == 'P02':
        s = rectangle(sketch(b, 'XZ_Plane'), 20, 0, 10, 40)
        f = b.newObject('PartDesign::Revolution', 'Revolution')
        f.Profile = s
        f.ReferenceAxis = (d.getObject('Z_Axis'), [''])
        f.Angle = 360
    elif recipe == 'P03':
        hole(b, base, 0, 0, 5)
    elif recipe == 'P04':
        f = b.newObject('PartDesign::Fillet', 'Fillet')
        f.Base = (base, [edge_at(base, X=10, Y=15)])
        f.Radius = 2
    elif recipe == 'P05':
        f = b.newObject('PartDesign::Chamfer', 'Chamfer')
        f.Base = (base, [edge_at(base, Y=15, Z=10)])
        f.Size = 1
    elif recipe == 'P06':
        f = b.newObject('PartDesign::Thickness', 'Thickness')
        f.Base = (base, [face_at(base, 'Z', 10)])
        f.Value = 1.5
        f.Reversed = True
        f.Join = 'Intersection'
    elif recipe == 'P07':
        s = rectangle(sketch(b), 0, 0, 60, 40)
        base = pad(b, s, 5)
        h = hole(b, base, 5, 5, 4)
        compatibility('pattern', s, h, b)
    elif recipe == 'P08':
        s = circle(sketch(b), 0, 0, 30)
        base = pad(b, s, 5)
        h = hole(b, base, 20, 0, 6)
        f = b.newObject('PartDesign::PolarPattern', 'PolarPattern')
        f.Originals = [h]
        f.Axis = (d.getObject('Z_Axis'), [''])
        f.Angle = 360
        f.Occurrences = 6
    elif recipe == 'P09':
        s = sketch(b, base, face_at(base, 'Y', 15))
        # The attached end-face frame has local X = -global X, and local Y = Z.
        # Calculate its centre so that the boss stays centred on (0,15,5).
        p = s.Placement.inverse().multVec(V(0, 15, 5))
        rectangle(s, p.x-2.5, p.y-2.5, 5, 5)
        # Centre the width on its local X coordinate when the dimension changes.
        s.setExpression('Constraints[8]', '-Constraints.width / 2')
        f = pad(b, s, 5, 'BossPad')
        m = b.newObject('PartDesign::Mirrored', 'Mirrored')
        m.Originals = [f]
        m.MirrorPlane = (d.getObject('XZ_Plane'), [''])
    elif recipe == 'P10':
        path = sketch(b, name='PathSketch')
        path.addGeometry(Part.LineSegment(V(0, 0, 0), V(30, 0, 0)), False)
        path.addGeometry(Part.ArcOfCircle(Part.Circle(V(30, 10, 0), V(0, 0, 1), 10), -math.pi/2, 0), False)
        path.addGeometry(Part.LineSegment(V(40, 10, 0), V(40, 30, 0)), False)
        path.addConstraint([C('Coincident', 0, 1, -1, 1),
                            C('Horizontal', 0), C('Vertical', 2),
                            C('Tangent', 0, 2, 1, 1), C('Tangent', 1, 2, 2, 1),
                            C('Radius', 1, 10), C('DistanceX', 2, 2, 40),
                            C('DistanceY', 2, 2, 30)])
        section = circle(sketch(b, 'YZ_Plane'), 0, 0, 2)
        f = b.newObject('PartDesign::AdditivePipe', 'AdditivePipe')
        f.Profile = section
        f.Spine = (path, [])
    elif recipe == 'P11':
        s = rectangle(sketch(b), -10, -10, 20, 20, True)
        p = datum(b, 30)
        top = circle(sketch(b, p), 0, 0, 5)
        f = b.newObject('PartDesign::AdditiveLoft', 'AdditiveLoft')
        f.Profile = s
        f.Sections = [top]
    elif recipe == 'P12':
        table = d.addObject('Spreadsheet::Sheet', 'Parameters')
        table.set('A1', 'plate_w')
        table.set('B1', '20 mm')
        table.setAlias('B1', 'plate_w')
        s = rectangle(sketch(b), -10, -15, 20, 30, True)
        s.setExpression('Constraints.width', 'Parameters.plate_w')
        f = pad(b, s, 10)
        f.setExpression('Length', 'Parameters.plate_w / 2')
    elif recipe == 'P13':
        p = datum(b, 15)
        pad(b, circle(sketch(b, p), 0, 0, 5), 5)
    elif recipe == 'P15':
        b.ViewObject.ShapeColor = (1.0, 0.0, 0.0)
        base.ViewObject.ShapeColor = (1.0, 0.0, 0.0)
        base.ViewObject.DiffuseColor = [(1.0, 0.0, 0.0)] * len(base.Shape.Faces)
    elif recipe == 'P16':
        pad(b, circle(sketch(b), 0, 0, 2.5), 20)
    else:
        raise ValueError(recipe)
    d.recompute()
    finish_visibility(b)
    return d


def finish_visibility(b):
    features = [o for o in b.Group if o.isDerivedFrom('PartDesign::Feature')]
    b.Tip = features[-1]
    for o in b.Group:
        o.Visibility = o == b.Tip
    b.Visibility = True


def change(d, recipe, variant):
    if recipe in ['P01']:
        d.getObject('Pad').Length = 12
    elif recipe == 'P02':
        d.getObject('Revolution').Angle = 270
    elif recipe == 'P03':
        f = d.getObject('Hole')
        f.HoleCutType = 'Counterbore'
        f.HoleCutDiameter = 9
        f.HoleCutDepth = 3
    elif recipe == 'P04':
        f = d.getObject('Fillet')
        if variant == 'b':
            f.Radius = 3
        else:
            base = d.getObject('Pad')
            f.Base = (base, [edge_at(base, X=10, Y=15), edge_at(base, X=-10, Y=15)])
    elif recipe == 'P05':
        d.getObject('Chamfer').Size = 1.5
    elif recipe == 'P06':
        d.getObject('Thickness').Value = 2
    elif recipe == 'P07':
        f = d.getObject('LinearPattern')
        f.Occurrences = 4
    elif recipe == 'P08':
        d.getObject('PolarPattern').Occurrences = 8
    elif recipe == 'P09':
        d.getObject('Sketch001').setDatum('width', App.Units.Quantity('6 mm'))
    elif recipe == 'P10':
        d.getObject('Sketch').setDatum('diameter', App.Units.Quantity('5 mm'))
    elif recipe in ['P11', 'P13']:
        d.getObject('DatumPlane').AttachmentOffset = App.Placement(V(0, 0, 40 if recipe == 'P11' else 20), App.Rotation())
    elif recipe == 'P12':
        d.getObject('Parameters').set('B1', '25 mm')
    elif recipe == 'P15':
        p = d.getObject('Pad')
        colors = [(1.0, 0.0, 0.0)] * len(p.Shape.Faces)
        colors[int(face_at(p, 'Z', 10)[4:])-1] = (0.0, 0.0, 1.0)
        p.ViewObject.DiffuseColor = colors
    d.recompute()


def rounded(x):
    x = round(float(x), 8)
    return 0.0 if x == 0 else x


def measure(d):
    b = d.getObject('Body')
    for s in b.Group:
        if s.TypeId == 'Sketcher::SketchObject' and s.solve() != 0:
            raise RuntimeError(s.Name + ': sketch solver failed')
    # In 0.21, solve() touches a sketch even when its solution is unchanged.
    d.recompute()
    shape = b.Shape
    # Display triangulation must not replace exact analytic extrema.
    box = shape.copy().cleaned().BoundBox
    sketches = []
    for s in b.Group:
        if s.TypeId != 'Sketcher::SketchObject':
            continue
        support = compatibility('support', s)
        obj, names = support[0] if isinstance(support, list) else support
        support_name = obj.Name + ('.' + ','.join(names) if any(names) else '')
        types = collections.Counter(c.Type for c in s.Constraints)
        sketches.append({'name': s.Name, 'support': support_name, 'geometry': s.GeometryCount,
                         'constraints': s.ConstraintCount, 'dof': s.DoF, 'by_type': dict(sorted(types.items()))})
    parameters = []
    if d.getObject('Parameters'):
        q = d.getObject('Parameters').get('B1')
        parameters = [{'name': 'plate_w', 'value': rounded(q.Value), 'unit': 'mm'}]
    return {'solids': len(shape.Solids), 'volume_mm3': rounded(shape.Volume),
            'bbox_mm': [[rounded(box.XMin), rounded(box.YMin), rounded(box.ZMin)],
                        [rounded(box.XMax), rounded(box.YMax), rounded(box.ZMax)]],
            'faces': len(shape.Faces), 'edges': len(shape.Edges), 'vertices': len(shape.Vertexes),
            'features': [{'kind': o.TypeId, 'name': o.Name, 'label': o.Label} for o in b.Group
                         if o.isDerivedFrom('PartDesign::Feature')],
            'sketches': sketches, 'parameters': parameters}


def checks(d, actual, wanted, ident):
    misses = n_count_checks(actual, wanted) if ident.startswith('N') else []
    if actual['solids'] != 1 or not d.getObject('Body').Shape.isValid():
        misses.append('expected one valid solid')
    for o in d.Objects:
        if any(state in o.State for state in ['Invalid', 'Touched']):
            misses.append(o.Name + ': ' + o.getStatusString())
    for s in actual['sketches']:
        if s['dof'] != 0:
            misses.append(s['name'] + ': solver dof=' + str(s['dof']))
    vol = wanted.get('volume')
    if vol is not None and abs(actual['volume_mm3']-vol) > abs(vol)*TOL['volume_rel']:
        misses.append('volume: measured %.8f, expected %.8f' % (actual['volume_mm3'], vol))
    for i, row in enumerate(wanted.get('bbox') or []):
        for j, value in enumerate(row):
            if value is not None and abs(actual['bbox_mm'][i][j]-value) > TOL['length_mm']:
                misses.append('bbox[%d][%d]: measured %s, expected %s' % (i, j, actual['bbox_mm'][i][j], value))
    for j, value in enumerate(wanted.get('size') or []):
        size = actual['bbox_mm'][1][j]-actual['bbox_mm'][0][j]
        if value is not None and abs(size-value) > TOL['length_mm']:
            misses.append('size[%d]: measured %s, expected %s' % (j, size, value))
    if ident.startswith('P15'):
        p = d.getObject('Pad')
        top = int(face_at(p, 'Z', 10)[4:]) - 1
        colors = p.ViewObject.DiffuseColor
        for i, color in enumerate(colors):
            expected = (0.0, 0.0, 1.0) if ident.endswith('b') and i == top else (1.0, 0.0, 0.0)
            if tuple(color[:3]) != expected:
                misses.append('persisted face colour differs on Face' + str(i+1))
        if len(colors) != len(p.Shape.Faces):
            misses.append('persisted face colour count differs')
    if wanted.get('flat') is not None:
        misses.append('unexpected flat-pattern requirement for a P-series solid')
    return misses


def twins(series='P'):
    """Read exact twin text from the booklet, without maintaining another list."""
    text = (ROOT / 'recipes.html').read_text()
    result = {}
    for row in re.findall(r'<tr>.*?</tr>', text, re.S):
        match = re.search(r'class="id">([' + series + r']\d\d)', row)
        cell = re.search(r'class="twin">(.*?)</td>', row, re.S)
        if not match or not cell:
            continue
        plain = html.unescape(re.sub('<[^>]+>', '', cell[1]))
        result[match[1]] = {'a': None}
        for segment in plain.split(' · '):
            if re.match(r'^[b-z]: ', segment):
                result[match[1]][segment[0]] = segment[3:]
    return result


# F recipes are mapped by semantics, including portable features in the
# booklet's Fusion-only history section. Unsupported history is never faked.
F_SOURCE = {'F01': 'P01', 'F02': 'P12', 'F03': 'P04', 'F04': 'P03',
            'F05': 'P07', 'F06': 'P02', 'F11': 'P15'}


def api_sides(feature, mode):
    """Public Pad side-setting API changed in 1.1; keep the adapter small."""
    if 'SideType' in feature.PropertiesList:
        feature.SideType = mode
    elif mode == 'Two sides':
        feature.Type = 'TwoLengths'
    else:
        feature.Midplane = mode == 'Symmetric'


def build_f(recipe):
    import more_f
    if recipe in more_f.F_RECIPES:
        return more_f.build(recipe)
    if recipe in F_SOURCE:
        return build(F_SOURCE[recipe], document_recipe=recipe)
    d, b = new_doc(recipe)
    if recipe == 'F13':
        table = d.addObject('Spreadsheet::Sheet', 'CoilParameters')
        for row, name, value in [(1, 'pitch', '5 mm'), (2, 'radius', '10 mm'),
                                 (3, 'turns', '4'), (4, 'left_handed', '0')]:
            table.set('A'+str(row), name)
            table.set('B'+str(row), value)
            table.setAlias('B'+str(row), name)
        s = circle(sketch(b, 'XZ_Plane'), 10, 0, 1)
        s.renameConstraint(0, 'coil_radius')
        s.setExpression('Constraints.coil_radius', 'CoilParameters.radius')
        # One handedness input drives both the native helix flag and its normal
        # section plane. Mirroring a helix also mirrors the section's tilt.
        tilt = math.degrees(math.atan(5 / (20 * math.pi)))
        s.AttachmentOffset = App.Placement(V(), App.Rotation(V(1, 0, 0), tilt))
        inclination = 'atan(CoilParameters.pitch / (2 * pi * CoilParameters.radius))'
        s.setExpression('AttachmentOffset.Rotation.Angle',
                        '(1 - 2 * CoilParameters.left_handed) * '+inclination)
        f = b.newObject('PartDesign::AdditiveHelix', 'AdditiveHelix')
        f.Profile = s
        f.ReferenceAxis = (d.getObject('Z_Axis'), [''])
        f.setExpression('Pitch', 'CoilParameters.pitch')
        f.setExpression('Height', 'CoilParameters.pitch * CoilParameters.turns')
        f.setExpression('LeftHanded', 'CoilParameters.left_handed')
    elif recipe == 'F14':
        f = b.newObject('PartDesign::AdditiveBox', 'AdditiveBox')
        f.Length, f.Width, f.Height = 20, 30, 10
    elif recipe == 'F15':
        s = rectangle(sketch(b, 'XZ_Plane'), 20, 0, 10, 40)
        f = b.newObject('PartDesign::Revolution', 'Revolution')
        f.Profile = s
        f.ReferenceAxis = (d.getObject('Z_Axis'), [''])
        f.Angle = 90
    elif recipe == 'F24':
        base = block(b)
        b.AllowCompound = True
        f = b.newObject('PartDesign::LinearPattern', 'BodyPattern')
        f.TransformMode = 'Whole shape'
        f.Originals = [base]
        f.Direction = (d.getObject('Sketch'), ['H_Axis'])
        f.Occurrences = 3
        f.setExpression('Length', '(Occurrences - 1) * 30 mm')
    elif recipe in ('F16', 'F18', 'F20', 'F21'):
        f = block(b)
        if recipe == 'F20':
            api_sides(f, 'Two sides')
            f.Length2 = 4
        if recipe == 'F21':
            s = rectangle(sketch(b, f, face_at(f, 'Z', 10)), -5, -5, 10, 10, True)
            pad(b, s, 2, 'EmbossPad')
    else:
        raise ValueError('No native builder for ' + recipe)
    d.recompute()
    finish_visibility(b)
    return d


def record_f(d, recipe, variant, text, errors):
    import more
    import more_f
    if recipe in more_f.F_RECIPES or recipe + variant == 'F20d':
        return more.record(d, recipe, variant, text, errors)
    return record_part(d, recipe, variant, text, errors)


def sketch_point(s, x, y):
    i = s.addGeometry(Part.Point(V(x, y, 0)), False)
    constrain_xy(s, i, 1, x, y)
    for i, constraint in enumerate(s.Constraints):
        if constraint.Type in ('DistanceX', 'DistanceY'):
            s.renameConstraint(i, 'point_' + ('x' if constraint.Type == 'DistanceX' else 'y'))
    s.Document.recompute()
    return s


def point_reference(s):
    if s.Shape.Vertexes:
        return (s, ['Vertex1'])
    # Older Sketcher versions omit standalone points from the exposed shape.
    # A native datum point, driven by the sketch coordinates, bridges that API.
    b = next(o for o in s.InList if o.TypeId == 'PartDesign::Body')
    p = b.newObject('PartDesign::Point', 'SketchDatumPoint')
    names = {c.Name for c in s.Constraints}
    for axis in ['x', 'y', 'z']:
        expr = s.Name + '.Placement.Base.' + axis
        if 'point_'+axis in names:
            expr += ' + '+s.Name+'.Constraints.point_'+axis
        p.setExpression('Placement.Base.'+axis, expr)
    s.Document.recompute()
    return (p, ['Vertex1'])


def vertex_at(feature, xyz):
    ids = [i for i, v in enumerate(feature.Shape.Vertexes, 1) if (v.Point-V(*xyz)).Length < 1e-6]
    assert len(ids) == 1, ids
    return 'Vertex' + str(ids[0])


def change_f(d, recipe, variant):
    import more_f
    if recipe in more_f.F_RECIPES:
        return more_f.change(d, recipe, variant)
    b = d.getObject('Body')
    if recipe in F_SOURCE and (recipe != 'F04' or variant == 'b'):
        change(d, F_SOURCE[recipe], variant)
    elif recipe == 'F04':
        f = d.getObject('Hole')
        f.DepthType = 'Dimension'
        f.Depth = 6
        if variant == 'e':
            f.DrillPoint = 'Angled'
            f.DrillPointAngle = 118
            f.DrillForDepth = False
    elif recipe == 'F13':
        d.getObject('CoilParameters').set('B4', '1')
    elif recipe == 'F14':
        f = d.getObject('AdditiveBox')
        if variant == 'b':
            s = sketch_point(sketch(b), 5, -7)
            compatibility('attach', f, point_reference(s))
            f.MapMode = 'Translate'
        elif variant == 'c':
            compatibility('attach', f, (d.getObject('XZ_Plane'), ['']))
            f.MapMode = 'FlatFace'  # local Y is +Z; primitive height is -Y.
        elif variant == 'd':
            # The recipe explicitly asks for a new cylinder design.
            d.removeObject(f.Name)
            p = datum(b, 3)
            s = sketch_point(sketch(b, p), 5, -7)
            f = b.newObject('PartDesign::AdditiveCylinder', 'AdditiveCylinder')
            compatibility('attach', f, point_reference(s))
            f.MapMode = 'Translate'
            f.Radius, f.Height = 4, 12
    elif recipe == 'F15':
        f = d.getObject('Revolution')
        s = d.getObject('Sketch')
        if variant == 'b':
            f.Type = 'TwoAngles'
            f.Angle, f.Angle2 = 90, 45
        elif variant == 'c':
            f.Midplane = True
            f.Angle = 180
        elif variant == 'd':
            i = s.addGeometry(Part.LineSegment(V(40, 0, 0), V(40, 40, 0)), True)
            s.addConstraint([C('Vertical', i), C('DistanceX', i, 1, 40),
                             C('PointOnObject', i, 1, -1), C('Distance', i, 40)])
            f.ReferenceAxis = (s, ['Axis0'])
            f.Angle = 360
        elif variant == 'e':
            # New design, with the rectangle starting on the revolution axis.
            # Rebuild its position constraints; retain the sketch and feature.
            s.delConstraint(9)  # y=0 point-on-axis
            s.delConstraint(8)  # x=20
            s.addConstraint(C('Coincident', 0, 1, -1, 1))
            f.Angle = 360
        elif variant == 'f':
            f.Type = 'UpToFace'
            f.UpToFace = (d.getObject('YZ_Plane'), [''])
    elif recipe == 'F16':
        base = d.getObject('Pad')
        if variant in ('b', 'c'):
            if variant == 'b':
                p = datum(b, 20)
            else:
                p = b.newObject('PartDesign::Plane', 'DatumPlane')
                compatibility('attach', p, (base, [face_at(base, 'Z', 10)]))
                p.MapMode = 'FlatFace'
                p.AttachmentOffset.Base = V(0, 0, 5)
            d.recompute()
            second = d.addObject('PartDesign::Body', 'SecondBody')
            binder = second.newObject('PartDesign::SubShapeBinder', 'DatumReference')
            binder.Support = [(p, ['Face1'])]
            d.recompute()
            pad(second, rectangle(sketch(second, binder, 'Face1'), -10, -15, 20, 30, True), 5)
        elif variant in ('d', 'e'):
            p = b.newObject('PartDesign::Plane', 'DatumPlane')
            compatibility('attach', p, (base, [face_at(base, 'Z', 10)]))
            p.MapMode = 'FlatFace'
            if variant == 'd':
                p.AttachmentOffset = App.Placement(V(0, 15, 0), App.Rotation(V(1, 0, 0), 30))
                p.setExpression('AttachmentOffset.Base.y', 'Sketch.Constraints.height / 2')
            else:
                p.setExpression('AttachmentOffset.Base.z', '-Pad.Length / 2')
        elif variant == 'f':
            d.removeObject(base.Name)
            d.removeObject('Sketch')
            base = pad(b, circle(sketch(b), 0, 0, 10), 10)
            p = b.newObject('PartDesign::Plane', 'DatumPlane')
            side = next('Face'+str(i) for i, f in enumerate(base.Shape.Faces, 1) if isinstance(f.Surface, Part.Cylinder))
            point = sketch_point(sketch(b), 0, -10)
            point.setExpression('Constraints[1]', '-Sketch.Constraints.diameter / 2')
            compatibility('attach', p, [(base, [side]), point_reference(point)])
            p.MapMode = 'TangentPlane'
        elif variant == 'g':
            p = b.newObject('PartDesign::Plane', 'DatumPlane')
            names = [vertex_at(base, xyz) for xyz in [(-10, -15, 10), (10, -15, 10), (10, 15, 0)]]
            compatibility('attach', p, (base, names))
            p.MapMode = 'ThreePointsPlane'
        elif variant == 'h':
            p = b.newObject('PartDesign::Plane', 'DatumPlane')
            compatibility('attach', p, (base, [edge_at(base, X=10, Y=15)]))
            p.MapMode = 'NormalToEdge'
            p.MapPathParameter = 0.5
    elif recipe == 'F18':
        base = d.getObject('Pad')
        p = b.newObject('PartDesign::CoordinateSystem', 'JointOrigin')
        if variant == 'c':
            point = sketch_point(sketch(b, base, face_at(base, 'Z', 10)), 5, 5)
            compatibility('attach', p, point_reference(point))
            p.MapMode = 'Translate'
        else:
            compatibility('attach', p, (base, [face_at(base, 'Z', 10)]))
            p.MapMode = 'FlatFace'
            if variant == 'd':
                p.AttachmentOffset = App.Placement(V(0, 0, 5), App.Rotation(V(0, 0, 1), 45))
            elif variant == 'e':
                second = b.newObject('PartDesign::CoordinateSystem', 'JointOrigin001')
                compatibility('attach', second, (base, [face_at(base, 'Z', 0)]))
                second.MapMode = 'FlatFace'
            elif variant == 'f':
                p.setExpression('AttachmentOffset.Base.z', '-Pad.Length / 2')
    elif recipe == 'F20':
        f = d.getObject('Pad')
        api_sides(f, 'One side')
        if 'SideType' not in f.PropertiesList:
            f.Type = 'Length'
        if variant == 'b':
            p = datum(b, 12)
            f.Type = 'UpToFace'
            f.UpToFace = (p, [''])
        elif variant == 'c':
            f.TaperAngle = -5
        elif variant == 'd':
            more_f.thin_wall(d)
    elif recipe == 'F21':
        old = d.getObject('EmbossPad')
        s = old.Profile
        d.removeObject(old.Name)
        f = b.newObject('PartDesign::Pocket', 'DebossPocket')
        f.Profile = s
        f.Length = 2
    d.recompute()
    for body in [o for o in d.Objects if o.TypeId == 'PartDesign::Body']:
        finish_visibility(body)


def measure_part(d):
    """Extend the existing part schema to intentional multiple-body recipes."""
    bodies = [o for o in d.Objects if o.TypeId == 'PartDesign::Body']
    result = measure(d)
    coil = d.getObject('CoilParameters')
    if coil:
        result['parameters'] = [{'name': name, 'value': quantity(coil.get('B'+str(row))), 'unit': unit}
                                for row, name, unit in [(1, 'pitch', 'mm'), (2, 'radius', 'mm'),
                                                        (3, 'turns', ''), (4, 'left_handed', '')]]
    result.update(shape_measure(bodies[0].Shape, topology=True))
    if d.Label.startswith('S'):
        result['bbox_mm'] = sheet_bounds(bodies[0].Shape)
    if len(bodies) > 1:
        shape = Part.makeCompound([b.Shape for b in bodies])
        result.update(shape_measure(shape, topology=True))
        for b in bodies[1:]:
            for s in b.Group:
                if s.TypeId == 'Sketcher::SketchObject':
                    s.solve()
                    support = compatibility('support', s)
                    obj, names = support[0] if isinstance(support, list) else support
                    result['sketches'].append({'name': s.Name, 'support': obj.Name + ('.'+','.join(names) if any(names) else ''),
                        'geometry': s.GeometryCount, 'constraints': s.ConstraintCount, 'dof': s.DoF,
                        'by_type': dict(sorted(collections.Counter(c.Type for c in s.Constraints).items()))})
                elif s.isDerivedFrom('PartDesign::Feature'):
                    result['features'].append({'kind': s.TypeId, 'name': s.Name, 'label': s.Label})
        d.recompute()
    if d.Label.startswith('N'):
        result = measure_n_results(d, result)
        measurer = getattr(n_module(d.Label[:3]), 'measure', None)
        if measurer:
            result = measurer(d, result)
    return result


def global_placement(obj):
    if hasattr(obj, 'getGlobalPlacement'):
        return obj.getGlobalPlacement()
    # App::Link has Placement but no getGlobalPlacement on these releases.
    parent = next((p for p in obj.Document.Objects
                   if p.TypeId == 'App::Part' and obj in p.Group), None)
    return global_placement(parent).multiply(obj.Placement) if parent else obj.Placement


def effective_visibility(obj, ancestors=()):
    """Use persisted object visibility, including enclosing groups and Parts."""
    if obj in ancestors:
        return True
    parents = [p for p in obj.Document.Objects
               if p.TypeId in ('App::Part', 'App::DocumentObjectGroup')
               and obj in p.Group]
    return bool(obj.Visibility) and all(effective_visibility(p, ancestors+(obj,)) for p in parents)


def measure_n_results(d, actual):
    objects = [o for o in d.Objects if o.TypeId in ('PartDesign::Body', 'App::Link')]
    shapes, bodies = [], []
    for obj in objects:
        shape = obj.Shape.copy()
        # Shape includes the object's own placement; replace it with the
        # accumulated placement to include enclosing App::Part transforms.
        shape.Placement = global_placement(obj)
        shapes.append(shape)
        bodies.append({'name': obj.Name, 'label': obj.Label, 'type': obj.TypeId,
                       'visible': effective_visibility(obj),
                       'volume_mm3': rounded(sum(s.Volume for s in shape.Solids))})
    actual.update(shape_measure(Part.makeCompound(shapes), topology=True))
    actual.update(area_mm2=rounded(sum(s.Area for shape in shapes for s in shape.Solids)),
                  bodies=bodies, visible_bodies=sum(b['visible'] for b in bodies))
    return actual


def n_count_checks(actual, wanted):
    return ['%s: measured %s, expected %s' % (field, actual[field], wanted[field])
            for field in ('solids', 'visible_bodies') if actual[field] != wanted[field]]


def shape_measure(shape, topology=False):
    # 0.21 exposes the older one-argument API.
    box = shape.copy().cleaned().optimalBoundingBox(False)
    result = {'volume_mm3': rounded(shape.Volume),
              'bbox_mm': [[rounded(box.XMin), rounded(box.YMin), rounded(box.ZMin)],
                          [rounded(box.XMax), rounded(box.YMax), rounded(box.ZMax)]]}
    if topology:
        result.update(solids=len(shape.Solids), faces=len(shape.Faces), edges=len(shape.Edges), vertices=len(shape.Vertexes))
    return result


def extended_checks(d, actual, wanted, ident):
    # Existing P checks stay unchanged. Multiple solids are allowed only for
    # recipes that explicitly create multiple bodies.
    misses = checks(d, actual, wanted, ident)
    if ident[:3] == 'F16' and ident[-1] in 'bc':
        misses = [m for m in misses if m != 'expected one valid solid']
        bodies = [o for o in d.Objects if o.TypeId == 'PartDesign::Body']
        if len(bodies) != 2 or any(not b.Shape.isValid() or len(b.Shape.Solids) != 1 for b in bodies):
            misses.append('expected two valid bodies')
    if ident.startswith('F13'):
        ideal_volume = math.pi * 4 * math.hypot(20*math.pi, 5)
        if abs(actual['volume_mm3']-ideal_volume)/ideal_volume > TOL['volume_rel']:
            misses.append('coil volume differs from a normal round section swept along the specified helix')
    if ident == 'F24a':
        misses = [m for m in misses if m != 'expected one valid solid']
        if actual['solids'] != 3 or not d.getObject('Body').Shape.isValid():
            misses.append('expected three valid solids in the native body pattern')
    if ident.startswith('F11'):
        misses.extend(checks(d, actual, {}, 'P15'+ident[-1]))
    return misses


def f_omissions():
    result = {
        'F07': 'Sheet metal requires the SheetMetal add-on, rather than a direct PartDesign feature.',
        'F08': 'Sheet-metal flanges require the SheetMetal add-on, rather than a direct PartDesign feature.',
        'F09': 'A sheet-metal flat pattern has no direct PartDesign feature.',
        'F10': 'Fusion component joints and driven positions are assembly history, not PartDesign features.',
        'F12': 'Fusion joint motion history and rest positions are not PartDesign features.',
        'F17': 'Fusion cosmetic external threads and their modeled-history switch have no direct PartDesign equivalent.',
        'F21c': 'FreeCAD text (Draft ShapeString) needs a font file, and its glyph outlines would carry that font\'s license into a CC0 file; drawing the letters as sketch lines would not be Text.',
        'F24': 'A pattern of disconnected bodies is not a direct single-body PartDesign feature.',
        'F04d': 'The native Hole DepthType supports Dimension and ThroughAll, but not a To-face extent.',
        'F15f': 'Native Revolution To-face computation returns an invalid null shape for the YZ limit in these runners.',
    }
    if tuple(map(int, App.Version()[:2])) < (1, 1):
        import more_f
        for recipe in list(more_f.F_RECIPES) + ['F20d']:
            result[recipe] = 'Made for the FreeCAD 1.1.4 set only.'
    if tuple(map(int, App.Version()[:2])) >= (1, 1):
        result.pop('F24')
    if tuple(map(int, App.Version()[:2])) < (1, 1):
        result['F15b'] = 'This release has no native two-angle Revolution extent.'
        result['F15f'] = 'This release has no native Revolution To-face extent.'
    return result



def assembly_api(action, *args):
    """The public joint-reference root changed between 1.0 and 1.1."""
    if action == 'angle':
        joint, value = args
        setattr(joint, 'Angle' if 'Angle' in joint.PropertiesList else 'Distance', value)
        return
    if action == 'reference':
        assembly, link, element = args
        path = link.LinkedObject.Tip.Name + '.' + element
        if tuple(map(int, App.Version()[:2])) < (1, 1):
            return (assembly, [link.Name + '.' + path, link.Name + '.' + path])
        return (link, [path, path])
    raise ValueError(action)


def metadata(d, ident):
    d.Label = ident
    d.CreatedBy = ''
    d.Comment = 'CC0-1.0; CAD Fixture Recipes v1.23; generated with FreeCAD ' + VERSION
    d.License = 'CC0-1.0'
    d.LicenseURL = 'https://creativecommons.org/publicdomain/zero/1.0/'


def assembly_links(d):
    return [o for o in d.getObject('Assembly').Group if o.TypeId == 'App::Link']


def joint_objects(d):
    import UtilsAssembly
    return UtilsAssembly.getJointGroup(d.getObject('Assembly')).Group


def ground(d, link):
    import JointObject, UtilsAssembly
    g = UtilsAssembly.getJointGroup(d.getObject('Assembly'))
    j = g.newObject('App::FeaturePython', 'Grounded')
    JointObject.GroundedJoint(j, link)
    JointObject.ViewProviderGroundedJoint(j.ViewObject)
    return j


def native_joint(d, kind, links, references, frames):
    import JointObject, UtilsAssembly
    a = d.getObject('Assembly')
    g = UtilsAssembly.getJointGroup(a)
    j = g.newObject('App::FeaturePython', 'Joint')
    type_index = {'Fixed': 0, 'Revolute': 1, 'Cylindrical': 2, 'Slider': 3,
                  'Ball': 4, 'Distance': 5, 'Parallel': 6, 'Perpendicular': 7, 'Angle': 8}[kind]
    JointObject.Joint(j, type_index)
    JointObject.ViewProviderJoint(j.ViewObject)
    assert j.JointType == kind
    j.Reference1 = assembly_api('reference', a, links[0], references[0])
    j.Reference2 = assembly_api('reference', a, links[1], references[1])
    # Explicit, part-local JCS frames are derived from the selected faces or
    # circular edges. Detached JCS is a supported native joint option. It avoids
    # depending on interactive mouse-position snapping in a hidden document.
    j.Detach1 = True
    j.Detach2 = True
    j.Placement1, j.Placement2 = frames
    return j


def circular_edge(body, radius, z):
    names = [str(i) for i, e in enumerate(body.Shape.Edges, 1)
             if isinstance(e.Curve, Part.Circle) and abs(e.Curve.Radius-radius) < 1e-6
             and abs(e.Curve.Center.z-z) < 1e-6]
    assert len(names) == 1, names
    return 'Edge' + names[0]


def override_color(link, rgb):
    material = link.ViewObject.ShapeMaterial
    material.DiffuseColor = rgb
    link.ViewObject.ShapeMaterial = material
    link.ViewObject.OverrideMaterial = True


def build_a(recipe):
    import Assembly, UtilsAssembly
    d = App.newDocument(recipe+'a', hidden=True)
    metadata(d, recipe+'a')
    a = d.addObject('Assembly::AssemblyObject', 'Assembly')
    # Owner filename must be established before creating external App::Links.
    d.saveAs(str(OUT/(recipe+'a.FCStd')))
    ids = ['P03a', 'P16a'] if recipe == 'A05' else ['P01a', 'P16a'] if recipe == 'A06' else ['P01a', 'P02a']
    links = []
    for ident in ids:
        src = App.openDocument(str(OUT/(ident+'.FCStd')), hidden=True)
        link = a.newObject('App::Link', ident)
        link.setLink(src.getObject('Body'))
        links.append(link)
    ground(d, links[0])
    links[1].Placement = App.Placement(V(70, 0, 0), App.Rotation())
    first, second = [l.LinkedObject for l in links]
    identity = App.Rotation()
    if recipe in ('A02', 'A03'):
        z = 10 if recipe == 'A02' else 0
        refs = [face_at(first, 'Z', z), face_at(second, 'Z', 0)]
        native_joint(d, 'Distance', links, refs,
                     [App.Placement(V(0, 0, z), identity), App.Placement()])
    elif recipe == 'A04':
        refs = [face_at(first, 'Z', 10), face_at(second, 'Z', 40)]
        j = native_joint(d, 'Angle', links, refs,
                         [App.Placement(V(0, 0, 10), identity), App.Placement(V(0, 0, 40), identity)])
        assembly_api('angle', j, 30)
        # Avoid the parallel-axis singularity without placing the final result.
        links[1].Placement = App.Placement(V(70, 0, 0), App.Rotation(V(1, 0, 0), 20))
    elif recipe == 'A05':
        refs = [circular_edge(first, 2.5, 10), circular_edge(second, 2.5, 0)]
        native_joint(d, 'Revolute', links, refs,
                     [App.Placement(V(0, 0, 10), identity), App.Placement()])
        links[1].Placement = App.Placement(V(5, 4, 30), identity)
    elif recipe == 'A06':
        side = next('Face'+str(i) for i, f in enumerate(second.Shape.Faces, 1) if isinstance(f.Surface, Part.Cylinder))
        native_joint(d, 'Distance', links, [face_at(first, 'Z', 10), side],
                     [App.Placement(V(0, 0, 10), identity), App.Placement(V(0, 0, 10), identity)])
        links[1].Placement = App.Placement(V(0, 0, 15), App.Rotation(V(0, 1, 0), 65))
    elif recipe == 'A10':
        override_color(links[0], (0.0, 0.0, 1.0))
    d.recompute()
    solve_a(d, recipe+'a')
    return d


def change_a(d, recipe, variant):
    links = assembly_links(d)
    a = d.getObject('Assembly')
    j = d.getObject('Joint')
    if recipe == 'A01':
        if variant == 'b':
            d.removeObject('Grounded')
        elif variant == 'c':
            ground(d, links[1])
        elif variant == 'd':
            links[1].Visibility = False
    elif recipe in ('A02', 'A03'):
        j.Distance = 5
    elif recipe == 'A04':
        assembly_api('angle', j, 45)
    elif recipe == 'A05':
        j.Offset1 = App.Placement(V(0, 0, 2), App.Rotation())
        j.Placement1 = App.Placement(V(0, 0, 12), App.Rotation())
    elif recipe == 'A06':
        # Reversing the plane JCS selects the native tangent's opposite side.
        reverse = App.Rotation(V(1, 0, 0), 180)
        j.Offset1 = App.Placement(V(), reverse)
        j.Placement1 = App.Placement(V(0, 0, 10), reverse)
    elif recipe == 'A10':
        override_color(links[0], (0.0, 1.0, 0.0))
    d.recompute()
    solve_a(d, recipe+variant)


def solve_a(d, ident):
    d.recompute()
    result = d.getObject('Assembly').solve()
    # A01b deliberately has no grounded component and no joints. -6 describes
    # that requested state; adding a temporary anchor would change the fixture.
    if result != 0 and not (ident == 'A01b' and result == -6):
        raise RuntimeError(ident + ': assembly solve returned ' + str(result))
    d.recompute()
    return result


def quantity(value):
    return rounded(value.Value if hasattr(value, 'Value') else value)


def joint_limits(j):
    for prefix, unit in [('Angle', 'deg'), ('Length', 'mm')]:
        enabled_min = getattr(j, 'Enable'+prefix+'Min', False)
        enabled_max = getattr(j, 'Enable'+prefix+'Max', False)
        if enabled_min or enabled_max:
            return {'min': quantity(getattr(j, prefix+'Min')) if enabled_min else None,
                    'max': quantity(getattr(j, prefix+'Max')) if enabled_max else None, 'unit': unit}
    return None


def measure_a(d):
    links = assembly_links(d)
    parts = []
    for link in links:
        rot = link.Placement.Rotation
        parts.append({'name': link.Name, 'file': Path(link.LinkedObject.Document.FileName).name,
                      'placement': {'base': [rounded(v) for v in link.Placement.Base],
                                    'rotation_deg_axis': [rounded(math.degrees(rot.Angle)), [rounded(v) for v in rot.Axis]]},
                      'measured': shape_measure(link.Shape)})
    joints = []
    for j in joint_objects(d):
        if 'ObjectToGround' in j.PropertiesList:
            joints.append({'kind': 'Grounded', 'parts': [j.ObjectToGround.Name]})
            continue
        refs = [j.Reference1, j.Reference2]
        names, elements = [], []
        for obj, subs in refs:
            path = subs[0].split('.')
            names.append(obj.Name if obj.TypeId == 'App::Link' else path[0])
            elements.append(path[-1])
        offset = quantity(j.Distance) if j.JointType == 'Distance' else rounded(j.Offset1.Base.z)
        joints.append({'kind': j.JointType, 'parts': names, 'references': elements,
                       'offset_mm': offset, 'limits': joint_limits(j)})
    return parts, joints, shape_measure(Part.makeCompound([l.Shape for l in links]))


def a_checks(d, ident):
    """Check the actual solved geometry, independently of manifest metadata."""
    links = assembly_links(d)
    recipe, variant = ident[:3], ident[-1]
    misses = []
    a = d.getObject('Assembly')
    expected_grounded = 0 if ident == 'A01b' else (2 if ident == 'A01c' else 1)
    if sum(a.isPartGrounded(l) for l in links) != expected_grounded:
        misses.append('grounded component count differs')
    if any(not l.Shape.isValid() or l.LinkedObject is None for l in links):
        misses.append('invalid linked part')
    if recipe in ('A02', 'A03'):
        z = 10 if recipe == 'A02' else 0
        z += 5 if variant == 'b' else 0
        bottom = links[1].Placement.multVec(V())
        if abs(bottom.z-z) > TOL['length_mm']:
            misses.append('solved bottom z=%s, expected %s' % (bottom.z, z))
        normal = links[1].Placement.Rotation.multVec(V(0, 0, 1))
        if normal.getAngle(V(0, 0, 1)) > math.radians(TOL['angle_deg']):
            misses.append('mate/flush orientation differs')
    elif recipe == 'A04':
        angle = math.degrees(links[0].Placement.Rotation.multVec(V(0, 0, 1)).getAngle(
                            links[1].Placement.Rotation.multVec(V(0, 0, 1))))
        target = 45 if variant == 'b' else 30
        if abs(angle-target) > TOL['angle_deg']:
            misses.append('solved face angle=%s, expected %s' % (angle, target))
    elif recipe == 'A05':
        pos = links[1].Placement.multVec(V())
        target = V(0, 0, 12 if variant == 'b' else 10)
        if (pos-target).Length > TOL['length_mm']:
            misses.append('insert position differs: '+str(pos))
        if links[1].Placement.Rotation.multVec(V(0, 0, 1)).getAngle(V(0, 0, 1)) > math.radians(TOL['angle_deg']):
            misses.append('insert axes differ')
    if recipe == 'A06':
        axis = links[1].Placement.Rotation.multVec(V(0, 0, 1))
        radius = next(f.Surface.Radius for f in links[1].LinkedObject.Shape.Faces if isinstance(f.Surface, Part.Cylinder))
        target_z = 10 + (-radius if variant == 'b' else radius)
        if abs(axis.z) > math.sin(math.radians(TOL['angle_deg'])):
            misses.append('cylinder axis is not parallel to the tangent plane')
        if abs(links[1].Placement.Base.z-target_z) > TOL['length_mm']:
            misses.append('cylinder lies on the wrong tangent side')
    if recipe == 'A01' and links[1].Visibility != (variant != 'd'):
        misses.append('component visibility differs')
    if recipe == 'A10':
        target = (0.0, 1.0, 0.0) if variant == 'b' else (0.0, 0.0, 1.0)
        if not links[0].ViewObject.OverrideMaterial or tuple(links[0].ViewObject.ShapeMaterial.DiffuseColor[:3]) != target:
            misses.append('component appearance override differs')
    return misses


def a_omissions():
    return {
        'A01e': 'The built-in workbench has no native component-suppression state; hiding or deleting the link would change the recipe.',
        'A07': 'The built-in workbench has no native rectangular component-pattern history feature.',
        'A08': 'The built-in workbench has no model-state configuration with per-state component suppression.',
        'A09': 'The built-in workbench has no saved view-representation activation equivalent.',
    }



def sheetmetal_installation():
    """Discover only the supplied local add-on; never install or download."""
    import xml.etree.ElementTree as ET
    path = Path(os.environ.get('FCGEN_SHEETMETAL_DIR', str(Path(App.getHomePath()).parent.parent.parent / 'addons' / 'SheetMetal')))
    if not path.is_dir():
        return None, None
    installed = Path(App.getUserAppDataDir()) / 'Mod' / 'SheetMetal'
    sys.path.insert(0, str(installed if installed.is_dir() else path))
    package = path / 'package.xml'
    version = ET.parse(str(package)).getroot().findtext('{*}version') if package.is_file() else None
    if not version:
        version = 'unversioned (no package version)'
    return path, str(version).strip()


def sheet_property(obj, name, value):
    """Use existing, public proxy properties; never invent stand-in properties."""
    def normalize(text):
        return text.replace(' ', '').replace('_', '').lower()
    matches = [p for p in obj.PropertiesList if normalize(p) == normalize(name)]
    if len(matches) != 1:
        raise RuntimeError('Installed SheetMetal API lacks ' + obj.Name + '.' + name)
    setattr(obj, matches[0], value)


def sheet_feature(b, name, module_name, proxy_name, *args):
    import importlib
    module = importlib.import_module(module_name)
    cls = getattr(module, proxy_name)
    obj = b.newObject('PartDesign::FeaturePython', name)
    cls(obj, *args)
    return obj


def sheet_wall(b, base, edges, name='Bend'):
    f = sheet_feature(b, name, 'SheetMetalCmd', 'SMBendWall', base, edges)
    for prop, value in [('radius', 1), ('length', 20), ('angle', 90),
                        ('BendType', 'Material Inside'), ('LengthSpec', 'Outer Sharp'),
                        ('kfactor', 0.44), ('minGap', 0.5)]:
        sheet_property(f, prop, value)
    b.Document.recompute()
    return f


def sheet_flat(d):
    b = d.getObject('Body')
    folded = b.Tip
    top = face_at(folded, 'Z', 2)
    flat = sheet_feature(b, 'FlatPattern', 'SheetMetalUnfoldCmd', 'SMUnfold', folded, [top])
    sheet_property(flat, 'KFactor', 0.44)
    sheet_property(flat, 'KFactorStandard', 'ansi')
    sheet_property(flat, 'GenerateSketch', False)
    d.recompute()
    b.addProperty('App::PropertyLink', 'FoldedTip', 'SheetMetal')
    b.FoldedTip = folded
    b.Tip = folded
    flat.Visibility = False
    folded.Visibility = True
    return flat


def sheet_rules(d):
    table = d.addObject('Spreadsheet::Sheet', 'SheetRules')
    for i, (name, value) in enumerate([('thickness', '2 mm'), ('bend_radius', '1 mm'),
                                      ('kfactor', '0.44'), ('corner_gap', '0.5 mm'),
                                      ('corner_relief_size', '4 mm')], 1):
        table.set('A'+str(i), name)
        table.set('B'+str(i), value)
        table.setAlias('B'+str(i), name)


def build_s(recipe):
    """Deferred add-on path. Property/API mismatches fail with an explicit error.

    The closed base uses Pad, a supported SheetMetal base-plate workflow. Every
    bend, contour, and unfold below is computed by the installed add-on proxy.
    The installed add-on is discovered and registered by the runner.
    """
    if recipe == 'S12':
        d = build_s('S11')
        metadata(d, 'S12a')
        b = d.getObject('Body')
        base = b.Tip
        def top_face(feature):
            candidates = [('Face'+str(i), f.Area) for i, f in enumerate(feature.Shape.Faces, 1)
                          if abs(f.BoundBox.ZMin-2) < 1e-6 and abs(f.BoundBox.ZMax-2) < 1e-6]
            return max(candidates, key=lambda item: item[1])[0]
        profile = rectangle(sketch(b, base, top_face(base)), 40, 50, 20, 16)
        pocket = b.newObject('PartDesign::Pocket', 'FlatCut')
        pocket.Profile = profile
        pocket.Type = 'ThroughAll'
        # The fold tool needs the continuous flat face, rather than the
        # coplanar bend-region seams retained by older kernels.
        pocket.Refine = True
        d.recompute()
        # A plane attachment fixes the directed fold line in global +X. Face
        # attachment frames can reverse X between Open CASCADE releases.
        line = sketch(b, name='FoldLine')
        line.setExpression('AttachmentOffset.Base.z', 'SheetRules.thickness')
        line.addGeometry(Part.LineSegment(V(0, 57, 0), V(100, 57, 0)), False)
        line.addConstraint([C('Horizontal', 0), C('PointOnObject', 0, 1, -2),
                            C('DistanceY', 0, 1, 57), C('Distance', 0, 100)])
        line.renameConstraint(2, 'fold_start')
        line.setExpression('Constraints.fold_start',
                           'Sketch.Constraints.height - SheetRules.bend_radius - SheetRules.thickness')
        refold = sheet_feature(b, 'Refold', 'SheetMetalFoldCmd', 'SMFoldWall',
                               pocket, [top_face(pocket)], line)
        for name, value in [('radius', 1), ('angle', 90), ('kfactor', 0.44), ('position', 'forward')]:
            sheet_property(refold, name, value)
        compatibility('refold_side', refold)
        d.recompute()
        finish_visibility(b)
        return d
    if recipe == 'S05':
        d = App.openDocument(str(OUT/'S03a.FCStd'), hidden=True)
        metadata(d, 'S05a')
        sheet_flat(d)
        return d
    d, b = new_doc(recipe)
    sheet_rules(d)
    if recipe == 'S08':
        s = sketch(b, 'XZ_Plane')
        s.addGeometry([Part.LineSegment(V(), V(50, 0, 0)), Part.LineSegment(V(50, 0, 0), V(50, 30, 0))], False)
        s.addConstraint([C('Coincident', 0, 1, -1, 1), C('Coincident', 0, 2, 1, 1),
                         C('Horizontal', 0), C('Vertical', 1), C('Distance', 0, 50), C('Distance', 1, 30)])
        f = sheet_feature(b, 'BaseBend', 'SheetMetalBaseCmd', 'SMBaseBend', s)
        for prop, value in [('BendSketch', s), ('thickness', 2), ('radius', 1), ('length', 40)]:
            sheet_property(f, prop, value)
    else:
        base = pad(b, rectangle(sketch(b), 0, 0, 100, 60), 2)
        base.setExpression('Length', 'SheetRules.thickness')
        if recipe == 'S03':
            f = sheet_wall(b, base, [edge_at(base, Y=60, Z=2), edge_at(base, X=100, Z=2)])
            face = f.Shape.getElement(face_at(f, 'Z', 0))
            corner = max(face.Vertexes, key=lambda v: v.Point.x+v.Point.y).Point
            edges = ['Edge'+str(i) for i, e in enumerate(f.Shape.Edges, 1)
                     if any(e.isSame(fe) for fe in face.Edges)
                     and any((v.Point-corner).Length < 1e-6 for v in e.Vertexes)]
            relief = sheet_feature(b, 'CornerRelief', 'SheetMetalCornerReliefCmd', 'SMCornerRelief', f, edges)
            sheet_property(relief, 'Size', 4)
            sheet_property(relief, 'kfactor', 0.44)
        elif recipe in ('S02', 'S06', 'S09', 'S11'):
            f = sheet_wall(b, base, [edge_at(base, Y=60, Z=2)])
            if recipe == 'S06':
                sheet_property(f, 'reliefType', 'Round')
                sheet_property(f, 'reliefw', 3)
            elif recipe == 'S09':
                # A profile on the end plane drives the native wall contour.
                p = sketch(b, 'YZ_Plane', name='ContourSketch')
                p.addGeometry([Part.LineSegment(V(60, 2, 0), V(60, 22, 0)),
                               Part.LineSegment(V(60, 22, 0), V(70, 22, 0))], False)
                p.addConstraint([C('Coincident', 0, 2, 1, 1), C('Vertical', 0), C('Horizontal', 1),
                                 C('DistanceX', 0, 1, 60), C('DistanceY', 0, 1, 2),
                                 C('Distance', 0, 20), C('Distance', 1, 10)])
                sheet_property(f, 'Sketch', p)
            elif recipe == 'S11':
                sheet_property(f, 'unfold', True)
        elif recipe == 'S07':
            f = b.newObject('PartDesign::Fillet', 'CornerRound')
            f.Base = (base, [edge_at(base, X=100, Y=60)])
            f.Radius = 3
        elif recipe == 'S13':
            hole(b, base, 10, 10, 6)
    d.recompute()
    finish_visibility(b)
    return d


def change_s(d, recipe, variant):
    b = d.getObject('Body')
    f = d.getObject('Bend')
    if recipe == 'S01':
        d.getObject('SheetRules').set('B1', '2.5 mm')
    elif recipe == 'S02':
        changes = {'b': ('length', 25), 'c': ('angle', 60),
                   'd': ('LengthSpec', 'Inner Sharp'), 'e': ('BendType', 'Material Outside')}
        if variant in changes:
            sheet_property(f, *changes[variant])
        else:
            # Width=50, starting 20 from x=0, or offsets 10 and 30.
            # The selected top edge is oriented from x=100 toward x=0.
            sheet_property(f, 'gap1', 30)
            sheet_property(f, 'gap2', 20 if variant == 'f' else 10)
            assert variant in ('f', 'g'), 'unhandled S02 twin ' + variant
    elif recipe == 'S03':
        relief = d.getObject('CornerRelief')
        if variant == 'b':
            sheet_property(relief, 'ReliefSketch', 'Square')
        elif variant == 'd':
            sheet_property(relief, 'Size', 5)
        elif variant == 'e':
            sheet_property(f, 'minGap', 0.8)
        elif variant == 'f':
            sheet_property(f, 'reliefType', 'Round')
    elif recipe == 'S06':
        # The add-on's defaults (S02a) are a Rectangle relief 0.8 wide; it has no
        # separate straight shape, so b and c both end on Rectangle.
        if variant in ('b', 'c'):
            sheet_property(f, 'reliefType', 'Rectangle')
        else:
            sheet_property(f, 'reliefw', 0.8)
    elif recipe == 'S07':
        f = d.getObject('CornerRound')
        if variant == 'b':
            f.Radius = 5
        else:
            base = d.getObject('Pad')
            f.Base = (base, [edge_at(base, X=x, Y=y) for x, y in [(0, 0), (100, 0), (100, 60), (0, 60)]])
    elif recipe == 'S08':
        sheet_property(d.getObject('BaseBend'), 'length', 50)
    elif recipe == 'S09':
        d.getObject('ContourSketch').setDatum(6, App.Units.Quantity('15 mm'))
    elif recipe == 'S11':
        sheet_property(f, 'unfold', False)
    elif recipe == 'S13':
        h = d.getObject('Hole')
        if variant == 'b':
            f = b.newObject('PartDesign::LinearPattern', 'LinearPattern')
            f.Originals = [h]
            f.Direction = (d.getObject('Sketch'), ['H_Axis'])
            f.Occurrences, f.Length = 3, 30
        elif variant == 'c':
            # Per the booklet, c starts from b, and d starts from c.
            p = b.newObject('PartDesign::Plane', 'MirrorPlane')
            compatibility('attach', p, (d.getObject('YZ_Plane'), ['']))
            p.MapMode = 'FlatFace'
            p.AttachmentOffset.Base = V(0, 0, 50)
            m = b.newObject('PartDesign::Mirrored', 'Mirrored')
            m.MirrorPlane = (p, [''])
            pattern = d.getObject('LinearPattern')
            multi = b.newObject('PartDesign::MultiTransform', 'MultiTransform')
            multi.Originals = [h]
            pattern.Originals = []
            multi.Transformations = [pattern, m]
            multi.BaseFeature = h
            pattern.BaseFeature, m.BaseFeature = None, None
        elif variant == 'd':
            sheet_flat(d)
    d.recompute()
    finalize_part(d)


def finalize_part(d):
    for b in [o for o in d.Objects if o.TypeId == 'PartDesign::Body']:
        finish_visibility(b)
        if 'FoldedTip' in b.PropertiesList and b.FoldedTip:
            b.Tip = b.FoldedTip
            d.getObject('FlatPattern').Visibility = False
            b.FoldedTip.Visibility = True
    d.recompute()


def s_omissions():
    return {
        'S02h': 'The SheetMetal bend relief depth already defaults to 1, so S02h would be the same document as S02a.',
        'S03c': 'The native SheetMetal corner-relief proxy has Circle, Square, and Sketch modes, but no Tear mode.',
        'S03f': 'The add-on cuts a bend relief only where a flange is narrower than its edge; these flanges span their edges, so a round bend relief gives the same solid as S03a.',
        'S06c': 'The add-on has one rectangular relief shape, so S06c would be the same document as S06b.',
        'S06d': 'The add-on cuts a bend relief only where a flange is narrower than its edge; S02a\'s flange spans its edge, so the relief width alone gives the same solid as S06a.',
        'S04': 'A 180-degree wall can approximate a hem, but there is no native single-hem gap/default-extent feature; the booklet leaves the hem length implicit.',
        'S10': 'The add-on has no direct Bend joining the two separate Face features with these unspecified default bend options.',
    }


def sheet_bounds(shape):
    """Exact extrema of the planar/cylindrical sheets, excluding OCCT tolerance.

    Analytic edge extrema exclude display deflection and tolerance envelopes.
    No expected values enter this calculation. Circle extrema are evaluated
    from the native curve axes and its actual trimmed parameter interval.
    """
    if any(not isinstance(f.Surface, (Part.Plane, Part.Cylinder)) for f in shape.Faces):
        return shape_measure(shape)['bbox_mm']
    points = [v.Point for v in shape.Vertexes]
    for edge in shape.Edges:
        curve = edge.Curve
        if isinstance(curve, Part.Circle):
            lo, hi = edge.FirstParameter, edge.LastParameter
            for component in ['x', 'y', 'z']:
                angle = math.atan2(getattr(curve.YAxis, component), getattr(curve.XAxis, component))
                for candidate in [angle, angle+math.pi]:
                    for turn in range(math.floor((lo-candidate)/(2*math.pi))-1,
                                      math.ceil((hi-candidate)/(2*math.pi))+2):
                        t = candidate+turn*2*math.pi
                        if lo-1e-12 <= t <= hi+1e-12:
                            points.append(edge.valueAt(t))
        elif not isinstance(curve, Part.Line):
            return shape_measure(shape)['bbox_mm']
    return [[rounded(min(getattr(p, c) for p in points)) for c in ['x', 'y', 'z']],
            [rounded(max(getattr(p, c) for p in points)) for c in ['x', 'y', 'z']]]


def sheet_checks(d, actual, wanted, ident):
    misses = checks(d, actual, {k: v for k, v in wanted.items() if k != 'flat'}, ident)
    flat = wanted.get('flat')
    if flat:
        feature = d.getObject('FlatPattern')
        if feature is None or feature.Shape.isNull():
            misses.append('missing native flat pattern')
        else:
            bounds = sheet_bounds(feature.Shape)
            measured = sorted([bounds[1][i]-bounds[0][i] for i in [0, 1]], reverse=True)
            if any(abs(x-y) > TOL['length_mm'] for x, y in zip(measured, sorted(flat, reverse=True))):
                misses.append('flat extents: measured %s, expected %s' % (measured, flat))
    return misses



def close_documents():
    docs = list(App.listDocuments().values())
    for d in sorted(docs, key=lambda d: d.getObject('Assembly') is None):
        App.closeDocument(d.Name)


def expected_part(ident):
    wanted = KEY.get(ident, {})
    result = {'volume_mm3': wanted.get('volume'), 'bbox_mm': wanted.get('bbox'), 'flat_mm': wanted.get('flat')}
    if ident.startswith('N'):
        result.update({field: wanted[field] for field in ('solids', 'visible_bodies')})
    return result


def variant_parent(recipe, variant, text):
    if variant == 'a':
        return None
    match = re.match(r'^from ([a-z]):', text or '')
    return recipe + (match[1] if match else 'a')


def fixture_header(recipe, variant, text, kind):
    ident = recipe+variant
    return {'id': ident, 'recipe': recipe, 'variant': variant, 'file': ident+'.FCStd',
            'kind': kind, 'twin_of': variant_parent(recipe, variant, text), 'change': text}


def record_part(d, recipe, variant, text, errors):
    ident = recipe+variant
    finalize_part(d)
    d.recompute(None, True)
    d.saveAs(str(OUT/(ident+'.FCStd')))
    close_documents()
    d = App.openDocument(str(OUT/(ident+'.FCStd')), hidden=True)
    d.recompute(None, True)
    actual = measure(d) if recipe.startswith('P') else measure_part(d)
    wanted = KEY.get(ident, {})
    misses = sheet_checks(d, actual, wanted, ident) if recipe.startswith('S') else extended_checks(d, actual, wanted, ident)
    errors.extend(ident+': '+m for m in misses)
    record = fixture_header(recipe, variant, text, 'part')
    record.update(expected=expected_part(ident), measured=actual, check='fail' if misses else 'pass')
    print(ident, 'FAIL: '+'; '.join(misses) if misses else 'pass', flush=True)
    close_documents()
    return record


def metric_checks(actual, wanted):
    misses = []
    if wanted.get('volume') is not None:
        target = wanted['volume']
        if abs(actual['volume_mm3']-target) > abs(target)*TOL['volume_rel']:
            misses.append('volume: measured %s, expected %s' % (actual['volume_mm3'], target))
    for i, row in enumerate(wanted.get('bbox') or []):
        for j, target in enumerate(row):
            if target is not None and abs(actual['bbox_mm'][i][j]-target) > TOL['length_mm']:
                misses.append('bbox[%d][%d] differs' % (i, j))
    for j, target in enumerate(wanted.get('size') or []):
        if target is not None and abs(actual['bbox_mm'][1][j]-actual['bbox_mm'][0][j]-target) > TOL['length_mm']:
            misses.append('size[%d] differs' % j)
    return misses


def record_assembly(d, recipe, variant, text, errors):
    ident = recipe+variant
    solve_a(d, ident)
    d.saveAs(str(OUT/(ident+'.FCStd')))
    close_documents()
    d = App.openDocument(str(OUT/(ident+'.FCStd')), hidden=True)
    solve_a(d, ident)
    parts, joints, measured = measure_a(d)
    misses = a_checks(d, ident) + metric_checks(measured, KEY.get(ident, {}))
    errors.extend(ident+': '+m for m in misses)
    record = fixture_header(recipe, variant, text, 'assembly')
    expected = {'bbox_mm': KEY.get(ident, {}).get('bbox')}
    if KEY.get(ident, {}).get('volume') is not None:
        expected['volume_mm3'] = KEY[ident]['volume']
    record.update(parts=parts, joints=joints, expected=expected, measured=measured, check='fail' if misses else 'pass')
    print(ident, 'FAIL: '+'; '.join(misses) if misses else 'pass', flush=True)
    close_documents()
    return record


# N recipes are FreeCAD-only. Each range lives in its own module beside this one:
# n_curves (N01-N09), n_structure (N10-N29), and n_constraints (N30-N49). A module
# defines build(recipe) and change(d, recipe, variant), and may define
# omissions() -> {id: reason}, record(d, recipe, variant, text, errors), and
# measure(d, actual) -> actual for additional persisted measurement fields.
N_MODULES = ((1, 9, 'n_curves'), (10, 29, 'n_structure'), (30, 49, 'n_constraints'))


def n_module(recipe):
    import importlib
    number = int(recipe[1:3])
    for low, high, name in N_MODULES:
        if low <= number <= high:
            sys.path.insert(0, str(Path(__file__).parent))
            return importlib.import_module(name)
    raise RuntimeError('no N module for '+recipe)


def build_n(recipe):
    return n_module(recipe).build(recipe)


def change_n(d, recipe, variant):
    return n_module(recipe).change(d, recipe, variant)


def record_n(d, recipe, variant, text, errors):
    module = n_module(recipe)
    recorder = getattr(module, 'record', record_part)
    return recorder(d, recipe, variant, text, errors)


def n_omissions():
    result = {}
    for recipe in twins('N'):
        omissions = getattr(n_module(recipe), 'omissions', None)
        if omissions:
            result.update(omissions())
    return result


def make_family(recipe, variants, builder, changer, recorder, omissions, manifest, errors):
    for variant, text in variants.items():
        ident = recipe+variant
        if ident in omissions:
            manifest['not_made'].append({'recipe': ident, 'reason': omissions[ident]})
            continue
        try:
            parent = variant_parent(recipe, variant, text)
            if parent:
                d = App.openDocument(str(OUT/(parent+'.FCStd')), hidden=True)
                changer(d, recipe, variant)
            else:
                d = builder(recipe)
            manifest['fixtures'].append(recorder(d, recipe, variant, text, errors))
        except Exception:
            errors.append(ident+': '+traceback.format_exc())
            print(errors[-1], flush=True)
            close_documents()


def generate_in_process(selected=None, selected_variant=None, result_path=None):
    OUT.mkdir(parents=True, exist_ok=True)
    App.ParamGet('User parameter:BaseApp/Preferences/Document').SetInt('CountBackupFiles', 0)
    App.ParamGet('User parameter:BaseApp/Preferences/Document').SetBool('SaveThumbnail', False)
    if selected is None or selected in ('P15', 'F11') or selected.startswith(('A', 'M')):
        App.ParamGet('User parameter:BaseApp/Preferences/General').SetString('AutoloadModule', 'PartDesignWorkbench')
        Gui.showMainWindow()
        Gui.getMainWindow().hide()
        sys.stdout, sys.stderr = sys.__stdout__, sys.__stderr__
    before_p = {p.name: hashlib.sha256(p.read_bytes()).hexdigest() for p in OUT.glob('P*.FCStd')}
    old = json.loads((OUT/'manifest.json').read_text()) if (OUT/'manifest.json').is_file() else {'fixtures': []}
    old_p = {f['id']: f for f in old['fixtures'] if f['id'].startswith('P')}
    manifest = {'schema': 1, 'set': 'freecad-'+VERSION,
                'freecad': {'version': VERSION, 'build': ' '.join(App.Version()), 'addons': {'SheetMetal': None}},
                'booklet': BOOKLET, 'license': 'CC0-1.0', 'tolerance': TOL,
                'fixtures': [], 'not_made': []}
    errors = []
    for recipe, variants in sorted(twins().items()):
        if selected and recipe != selected:
            continue
        if recipe == 'P14':
            manifest['not_made'].append({'recipe': recipe, 'reason': 'P14a and P14b require a 3D polyline sketch. Sketcher is planar; splitting the path across sketches or using a static wire would change the requested editable feature history.'})
            continue
        if any((OUT/(recipe+v+'.FCStd')).exists() for v in variants):
            for variant, text in variants.items():
                ident = recipe+variant
                try:
                    d = App.openDocument(str(OUT/(ident+'.FCStd')), hidden=True)
                    d.recompute(None, True)
                    actual = measure(d)
                    misses = checks(d, actual, KEY[ident], ident)
                    if ident in old_p and actual != old_p[ident]['measured']:
                        misses.append('P measurements differ from the preserved manifest')
                    record = dict(old_p[ident]) if ident in old_p else fixture_header(recipe, variant, text, 'part')
                    record.update(expected=expected_part(ident), measured=actual, check='fail' if misses else 'pass')
                    manifest['fixtures'].append(record)
                    errors.extend(ident+': '+m for m in misses)
                    print(ident, 'preserved; '+('FAIL: '+'; '.join(misses) if misses else 'pass'), flush=True)
                except Exception:
                    errors.append(ident+': '+traceback.format_exc())
                finally:
                    close_documents()
        else:
            make_family(recipe, variants, build, change, record_part, {}, manifest, errors)

    # CAM references contain just the two design parts, with no CAM data.
    import cam
    for recipe, builder in [('M01', cam.build_plate), ('M07', cam.build_dome)]:
        if selected and recipe != selected:
            continue
        try:
            manifest['fixtures'].append(record_part(builder(), recipe, 'a', None, errors))
        except Exception:
            errors.append(recipe+'a: '+traceback.format_exc())
            close_documents()

    f_omit = f_omissions()
    for recipe, variants in sorted(twins('F').items()):
        if selected and recipe != selected:
            continue
        if selected_variant:
            variants = {v: t for v, t in variants.items() if v == selected_variant}
        if recipe in f_omit:
            manifest['not_made'].append({'recipe': recipe, 'reason': f_omit[recipe]})
        else:
            make_family(recipe, variants, build_f, change_f, record_f, f_omit, manifest, errors)

    try:
        sheet_path, sheet_version = sheetmetal_installation()
    except Exception as exc:
        sheet_path, sheet_version = None, None
        errors.append('SheetMetal discovery: '+str(exc))
    manifest['freecad']['addons']['SheetMetal'] = sheet_version
    if sheet_path is None:
        manifest['not_made'].append({'recipe': 'S', 'reason': 'SheetMetal add-on not installed'})
    else:
        s_omit = s_omissions()
        for recipe, variants in sorted(twins('S').items()):
            if selected and recipe != selected:
                continue
            if selected_variant:
                variants = {v: t for v, t in variants.items() if v == selected_variant}
            if recipe in s_omit:
                manifest['not_made'].append({'recipe': recipe, 'reason': s_omit[recipe]})
            else:
                make_family(recipe, variants, build_s, change_s, record_part, s_omit, manifest, errors)

    n_omit = n_omissions()
    for recipe, variants in sorted(twins('N').items()):
        if selected and recipe != selected:
            continue
        if selected_variant:
            variants = {v: t for v, t in variants.items() if v == selected_variant}
        if recipe in n_omit:
            manifest['not_made'].append({'recipe': recipe, 'reason': n_omit[recipe]})
        else:
            make_family(recipe, variants, build_n, change_n, record_n, n_omit, manifest, errors)

    import more
    more_omit = more.omissions()
    for series in ('X', 'E', 'W'):
        for recipe, variants in sorted(twins(series).items()):
            if recipe not in more.RECIPES or (selected and recipe != selected):
                continue
            if selected_variant:
                variants = {v: t for v, t in variants.items() if v == selected_variant}
            if recipe in more_omit:
                manifest['not_made'].append({'recipe': recipe, 'reason': more_omit[recipe]})
            else:
                make_family(recipe, variants, more.build, more.change, more.record, more_omit, manifest, errors)

    if tuple(map(int, App.Version()[:2])) < (1, 0):
        manifest['not_made'].append({'recipe': 'A', 'reason': 'FreeCAD 0.21.2 has no built-in Assembly workbench'})
    else:
        a_omit = a_omissions()
        for recipe, variants in sorted(twins('A').items()):
            if selected and recipe != selected:
                continue
            if selected_variant:
                variants = {v: t for v, t in variants.items() if v == selected_variant}
            if recipe in a_omit:
                manifest['not_made'].append({'recipe': recipe, 'reason': a_omit[recipe]})
            else:
                make_family(recipe, variants, build_a, change_a, record_assembly, a_omit, manifest, errors)

    for name, digest in before_p.items():
        if hashlib.sha256((OUT/name).read_bytes()).hexdigest() != digest:
            errors.append(name+': P file bytes changed')
    if not errors and not selected:
        wanted_files = {f['file'] for f in manifest['fixtures']}
        for path in OUT.glob('*.FCStd'):
            if path.stem.startswith(('A', 'E', 'F', 'N', 'S', 'W', 'X')) and path.name not in wanted_files:
                path.unlink()
    manifest['fixtures'].sort(key=lambda f: f['id'])
    manifest['not_made'].sort(key=lambda f: f['recipe'])
    target = Path(result_path) if result_path else OUT/'manifest.json'
    target.write_text(json.dumps(manifest, indent=2, ensure_ascii=False)+'\n')
    if errors:
        raise RuntimeError('Fixture generation failed:\n'+'\n'.join(errors))
    print('%s: %d fixtures passed; %d omission entries; P bytes preserved' %
          (VERSION, len(manifest['fixtures']), len(manifest['not_made'])), flush=True)




def recipe_jobs(manifest):
    """Plan supported families without initializing GUI state in the driver."""
    _, sheet_version = sheetmetal_installation()
    manifest['freecad']['addons']['SheetMetal'] = sheet_version
    jobs = []
    for series in ['P', 'F', 'S', 'A', 'N']:
        if series == 'A' and tuple(map(int, App.Version()[:2])) < (1, 0):
            manifest['not_made'].append({'recipe': 'A', 'reason': 'FreeCAD 0.21.2 has no built-in Assembly workbench'})
            continue
        if series == 'S' and sheet_version is None:
            manifest['not_made'].append({'recipe': 'S', 'reason': 'SheetMetal add-on not installed'})
            continue
        omissions = f_omissions() if series == 'F' else s_omissions() if series == 'S' else a_omissions() if series == 'A' else n_omissions() if series == 'N' else {
            'P14': 'P14a and P14b require a 3D polyline sketch. Sketcher is planar; splitting the path across sketches or using a static wire would change the requested editable feature history.'}
        for recipe, variants in sorted(twins(series).items()):
            if recipe in omissions:
                manifest['not_made'].append({'recipe': recipe, 'reason': omissions[recipe]})
                continue
            for variant in variants:
                if recipe+variant in omissions:
                    manifest['not_made'].append({'recipe': recipe+variant, 'reason': omissions[recipe+variant]})
            if recipe == 'A01':
                jobs.extend((recipe, v) for v in variants if recipe+v not in omissions)
            else:
                jobs.append((recipe, None))
    import more
    more_omit = more.omissions()
    for series in ('X', 'E', 'W'):
        for recipe, variants in sorted(twins(series).items()):
            if recipe not in more.RECIPES:
                continue
            if recipe in more_omit:
                manifest['not_made'].append({'recipe': recipe, 'reason': more_omit[recipe]})
                continue
            for variant in variants:
                if recipe+variant in more_omit:
                    manifest['not_made'].append({'recipe': recipe+variant, 'reason': more_omit[recipe+variant]})
            jobs.append((recipe, None))
    jobs.extend([('M01', 'a'), ('M07', 'a')])
    return jobs


def run_worker(script, arguments, log_path, timeout=120):
    """Run the same read-only FreeCAD distribution with a fresh GUI lifetime."""
    command = [str(ROOT/'generated/freecad/run.sh'), VERSION, str(script)] + list(arguments)
    with open(log_path, 'wb') as log:
        process = subprocess.Popen(command, stdout=log, stderr=subprocess.STDOUT, start_new_session=True)
        try:
            code = process.wait(timeout=timeout)
        except subprocess.TimeoutExpired:
            # Only terminate the process group created for this exact worker.
            os.killpg(process.pid, signal.SIGTERM)
            process.wait()
            raise RuntimeError('FreeCAD worker timed out: '+ ' '.join(arguments)+'; log: '+str(log_path))
    if code:
        tail = Path(log_path).read_text(errors='replace')[-12000:]
        raise RuntimeError('FreeCAD worker failed (%d): %s\n%s' % (code, ' '.join(arguments), tail))


def merge_family(recipe, variant=None):
    """Run one family and merge its fixtures and omissions into the set's manifest, leaving every other
    fixture file and manifest row as it was."""
    scratch = Path(tempfile.mkdtemp(prefix='add-'+VERSION+'-', dir=str(ROOT/'generated/.tmp')))
    result = scratch/'partial.json'
    generate_in_process(recipe, variant, str(result))
    partial = json.loads(result.read_text())
    path = OUT/'manifest.json'
    manifest = json.loads(path.read_text())
    ids = {f['id'] for f in partial['fixtures']}
    manifest['fixtures'] = [f for f in manifest['fixtures'] if f['id'] not in ids] + partial['fixtures']
    covered = {n['recipe'] for n in partial['not_made']}
    manifest['not_made'] = [n for n in manifest['not_made']
                            if n['recipe'] not in covered and not (n['recipe'] == recipe or (
                                n['recipe'].startswith(recipe) and len(n['recipe']) > len(recipe)
                                and (variant is None or n['recipe'] == recipe+variant)))
                            ] + partial['not_made']
    manifest['fixtures'].sort(key=lambda f: f['id'])
    manifest['not_made'].sort(key=lambda f: f['recipe'])
    path.write_text(json.dumps(manifest, indent=2, ensure_ascii=False)+'\n')
    print('merged %s: %d fixtures, %d omissions' % (recipe, len(partial['fixtures']), len(partial['not_made'])), flush=True)


def main():
    import argparse
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument('--only-family')
    parser.add_argument('--only-variant')
    parser.add_argument('--result')
    parser.add_argument('--add', action='store_true',
                        help='with --only-family: run that family and merge it into the existing manifest')
    options = parser.parse_args()
    if options.add:
        merge_family(options.only_family, options.only_variant)
        return
    if options.only_family:
        generate_in_process(options.only_family, options.only_variant, options.result)
        return
    OUT.mkdir(parents=True, exist_ok=True)
    before_p = {p.name: hashlib.sha256(p.read_bytes()).hexdigest() for p in OUT.glob('P[0-9][0-9][a-z].FCStd')}
    manifest = {'schema': 1, 'set': 'freecad-'+VERSION,
                'freecad': {'version': VERSION, 'build': ' '.join(App.Version()), 'addons': {'SheetMetal': None}},
                'booklet': BOOKLET, 'license': 'CC0-1.0', 'tolerance': TOL, 'fixtures': [], 'not_made': []}
    jobs = recipe_jobs(manifest)
    scratch = Path(tempfile.mkdtemp(prefix='gen-'+VERSION+'-', dir=str(ROOT/'generated/.tmp')))
    errors = []
    for recipe, variant in jobs:
        name = recipe + (variant or '')
        result_path = scratch/(name+'.json')
        arguments = ['--only-family', recipe, '--result', str(result_path)]
        if variant:
            arguments += ['--only-variant', variant]
        try:
            run_worker(Path(__file__), arguments, scratch/(name+'.log'))
            partial = json.loads(result_path.read_text())
            manifest['fixtures'].extend(partial['fixtures'])
            errors.extend(f['id']+': failed validation' for f in partial['fixtures'] if f['check'] != 'pass')
            print(name+': %d fixtures passed' % len(partial['fixtures']), flush=True)
        except Exception as exc:
            errors.append(name+': '+str(exc))
            print(errors[-1], flush=True)
    for name, digest in before_p.items():
        if hashlib.sha256((OUT/name).read_bytes()).hexdigest() != digest:
            errors.append(name+': P file bytes changed')
    manifest['fixtures'].sort(key=lambda f: f['id'])
    manifest['not_made'].sort(key=lambda f: f['recipe'])
    if not errors:
        wanted = {f['file'] for f in manifest['fixtures']}
        for path in OUT.glob('*.FCStd'):
            if path.stem.startswith(('A', 'E', 'F', 'N', 'S', 'W', 'X')) and path.name not in wanted:
                path.unlink()
    (OUT/'manifest.json').write_text(json.dumps(manifest, indent=2, ensure_ascii=False)+'\n')
    if errors:
        raise RuntimeError('Fixture generation failed:\n'+'\n'.join(errors))
    print('%s: %d fixtures passed; %d omission entries; P bytes preserved' % (VERSION, len(manifest['fixtures']), len(manifest['not_made'])), flush=True)


if __name__ == '__main__':
    main()
