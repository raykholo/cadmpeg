"""CC0-1.0. Original fixture generator using FreeCAD's public Python API.

Run with run.sh, never with the system Python. No FreeCAD implementation code
is used. Native features compute every solid; no precomputed BREP is assigned.
"""
import collections
import html
import json
import math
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
V = App.Vector
C = Sketcher.Constraint


def compatibility(operation, *args):
    """Keep release-specific public API names and pattern setup in one place."""
    version = tuple(map(int, App.Version()[:2]))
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


def build(recipe):
    d, b = new_doc(recipe)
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
    misses = []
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


def twins():
    """Read exact twin text from the booklet, without maintaining another list."""
    text = (ROOT / 'recipes.html').read_text()
    result = {}
    for row in re.findall(r'<tr>.*?</tr>', text, re.S):
        match = re.search(r'class="id">(P\d\d)', row)
        cell = re.search(r'class="twin">(.*?)</td>', row, re.S)
        if not match or not cell:
            continue
        plain = html.unescape(re.sub('<[^>]+>', '', cell[1]))
        result[match[1]] = {'a': None}
        for segment in plain.split(' · '):
            if re.match(r'^[b-z]: ', segment):
                result[match[1]][segment[0]] = segment[3:]
    return result


def main():
    OUT.mkdir(parents=True, exist_ok=True)
    App.ParamGet('User parameter:BaseApp/Preferences/Document').SetInt('CountBackupFiles', 0)
    App.ParamGet('User parameter:BaseApp/Preferences/Document').SetBool('SaveThumbnail', False)
    # Offscreen Qt supplies real view providers for saved native face colours.
    Gui.showMainWindow()
    Gui.getMainWindow().hide()
    sys.stdout, sys.stderr = sys.__stdout__, sys.__stderr__
    manifest = {'schema': 1, 'set': 'freecad-'+VERSION,
                'freecad': {'version': VERSION, 'build': ' '.join(App.Version()), 'addons': {'SheetMetal': None}},
                'booklet': '1.23', 'license': 'CC0-1.0', 'tolerance': TOL,
                'fixtures': [], 'not_made': []}
    errors = []
    for recipe, variants in sorted(twins().items()):
        if recipe == 'P14':
            manifest['not_made'].append({'recipe': recipe, 'reason': 'P14a and P14b require a 3D polyline sketch. Sketcher is planar; splitting the path across sketches or using a static wire would change the requested editable feature history.'})
            continue
        try:
            d = build(recipe)
            for variant, text in variants.items():
                ident = recipe + variant
                if variant != 'a':
                    # Always reopen a, including c, so twins never inherit b.
                    App.closeDocument(d.Name)
                    d = App.openDocument(str(OUT / (recipe+'a.FCStd')), hidden=True)
                    change(d, recipe, variant)
                finish_visibility(d.getObject('Body'))
                d.recompute(None, True)
                path = OUT / (ident + '.FCStd')
                d.saveAs(str(path))
                # Measure the saved document, including its persisted solver state.
                App.closeDocument(d.Name)
                d = App.openDocument(str(path), hidden=True)
                d.recompute(None, True)
                actual = measure(d)
                misses = checks(d, actual, KEY[ident], ident)
                errors.extend(ident + ': ' + m for m in misses)
                manifest['fixtures'].append({'id': ident, 'recipe': recipe, 'variant': variant,
                    'file': path.name, 'kind': 'part', 'twin_of': recipe+'a' if variant != 'a' else None,
                    'change': text, 'expected': {'volume_mm3': KEY[ident].get('volume'),
                    'bbox_mm': KEY[ident].get('bbox'), 'flat_mm': KEY[ident].get('flat')},
                    'measured': actual, 'check': 'fail' if misses else 'pass'})
                print(ident, 'FAIL: '+ '; '.join(misses) if misses else 'pass', flush=True)
            App.closeDocument(d.Name)
        except Exception:
            errors.append(recipe + ': ' + traceback.format_exc())
            print(errors[-1], flush=True)
    (OUT / 'manifest.json').write_text(json.dumps(manifest, indent=2, ensure_ascii=False)+'\n')
    if errors:
        raise RuntimeError('Fixture generation failed:\n' + '\n'.join(errors))
    print('%s: %d fixtures passed; %d recipes not made' % (VERSION, len(manifest['fixtures']), len(manifest['not_made'])), flush=True)


if __name__ == '__main__':
    main()
