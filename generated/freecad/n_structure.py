"""CC0-1.0. Native expressions, containers, instances, and transforms (N10-N18)."""
import math

import gen
from gen import App, Part, V


def placement(value):
    return {'base': [gen.rounded(v) for v in value.Base],
            'rotation_deg_axis': [gen.rounded(math.degrees(value.Rotation.Angle)),
                                  [gen.rounded(v) for v in value.Rotation.Axis]]}


def global_placement(obj):
    if hasattr(obj, 'getGlobalPlacement'):
        return obj.getGlobalPlacement()
    # App::Link exposes Placement but not getGlobalPlacement in these releases.
    parent = next((p for p in obj.Document.Objects
                   if p.TypeId == 'App::Part' and obj in p.Group), None)
    return global_placement(parent).multiply(obj.Placement) if parent else obj.Placement


def build(recipe):
    d, b = gen.new_doc(recipe)
    if recipe in ('N10', 'N11'):
        s = gen.rectangle(gen.sketch(b), 0, 0, 40 if recipe == 'N10' else 30, 20)
        f = gen.pad(b, s, 10)
        if recipe == 'N10':
            f.setExpression('Length', 'Sketch.Constraints.width / 2')
        else:
            table = d.addObject('Spreadsheet::Sheet', 'Dimensions')
            table.set('A1', 'width')
            table.set('B1', '30 mm')
            table.setAlias('B1', 'w')
            s.setExpression('Constraints.width', 'Dimensions.w')
    elif recipe in ('N12', 'N13', 'N14', 'N15'):
        gen.pad(b, gen.rectangle(gen.sketch(b), 0, 0, 10, 20), 5)
        b.Placement.Base = V(2, 3, 0)
        if recipe == 'N12':
            container = d.addObject('App::Part', 'Container')
            container.addObject(b)
            container.Placement = App.Placement(V(100, 20, 5), App.Rotation(V(0, 0, 1), 90))
        elif recipe == 'N14':
            link = d.addObject('App::Link', 'Instance')
            link.setLink(b)
            link.Placement.Base = V(32, 3, 0)
        else:
            second = d.addObject('PartDesign::Body', 'SecondBody')
            gen.pad(second, gen.rectangle(gen.sketch(second), 0, 0, 10, 20), 5)
            second.Placement.Base = V(32, 3, 0)
            if recipe == 'N13':
                group = d.addObject('App::DocumentObjectGroup', 'Group')
                group.addObject(b)
                group.addObject(second)
            else:
                for name, body, x in [('Container', b, 100), ('SecondContainer', second, 200)]:
                    container = d.addObject('App::Part', name)
                    container.addObject(body)
                    container.Placement.Base = V(x, 0, 0)
    elif recipe in ('N16', 'N17'):
        gen.pad(b, gen.rectangle(gen.sketch(b), -20, -30 if recipe == 'N17' else -15,
                                 40, 60 if recipe == 'N17' else 30), 4)
        s = gen.rectangle(gen.sketch(b, name='BossSketch'), 5, -20 if recipe == 'N17' else 5, 5, 5)
        s.AttachmentOffset.Base = V(0, 0, 4)
        boss = gen.pad(b, s, 6, 'BossPad')
        if recipe == 'N16':
            mirror = b.newObject('PartDesign::Mirrored', 'Mirrored')
            mirror.Originals = [boss]
            mirror.MirrorPlane = (d.getObject('YZ_Plane'), [''])
            b.Tip = mirror
        else:
            multi = b.newObject('PartDesign::MultiTransform', 'MultiTransform')
            multi.Originals = [boss]
            mirror = b.newObject('PartDesign::Mirrored', 'Mirrored')
            mirror.MirrorPlane = (d.getObject('YZ_Plane'), [''])
            linear = b.newObject('PartDesign::LinearPattern', 'LinearPattern')
            linear.Direction = (d.getObject('Sketch'), ['V_Axis'])
            linear.Occurrences = 2
            linear.setExpression('Length', '(Occurrences - 1) * 10 mm')
            multi.Transformations = [mirror, linear]
            multi.BaseFeature = boss
            mirror.BaseFeature = None
            linear.BaseFeature = None
            b.Tip = multi
    elif recipe == 'N18':
        source = gen.pad(b, gen.rectangle(gen.sketch(b), 0, 0, 20, 10), 4)
        result = d.addObject('PartDesign::Body', 'ResultBody')
        binder = result.newObject('PartDesign::SubShapeBinder', 'Reference')
        binder.Support = [(source, [gen.face_at(source, 'Z', 4)])]
        d.recompute()
        gen.pad(result, gen.rectangle(gen.sketch(result, binder, 'Face1'), 0, 0, 10, 6), 5)
    else:
        raise ValueError(recipe)
    d.recompute()
    for body in [o for o in d.Objects if o.TypeId == 'PartDesign::Body']:
        # MultiTransform children are parameter objects, not the final tip.
        tip = d.getObject('MultiTransform') if recipe == 'N17' else body.Tip
        for obj in body.Group:
            obj.Visibility = obj == tip
        body.Tip = tip
        body.Visibility = True
    d.recompute()
    return d


def change(d, recipe, variant):
    if variant != 'b':
        raise ValueError(variant)
    if recipe == 'N10':
        d.getObject('Sketch').setDatum('width', App.Units.Quantity('50 mm'))
    elif recipe == 'N11':
        d.getObject('Dimensions').set('B1', '45 mm')
    elif recipe == 'N12':
        d.getObject('Container').Placement.Base = V(120, 20, 5)
    elif recipe == 'N13':
        d.getObject('SecondBody').Visibility = False
    elif recipe == 'N14':
        d.getObject('Instance').Placement.Base = V(52, 3, 0)
    elif recipe == 'N15':
        d.getObject('SecondContainer').Placement.Base = V(250, 0, 0)
    elif recipe == 'N16':
        d.getObject('Mirrored').MirrorPlane = (d.getObject('XZ_Plane'), [''])
    elif recipe == 'N17':
        d.getObject('LinearPattern').Occurrences = 3
    elif recipe == 'N18':
        d.getObject('Pad').Length = 8
    else:
        raise ValueError(recipe)
    d.recompute(None, True)


def measure(d, result):
    """gen.measure_part's N hook: extend its base measurement with global placements."""
    actual = result
    bodies = [o for o in d.Objects if o.TypeId == 'PartDesign::Body']
    objects = bodies[:]
    objects += [o for o in d.Objects if o.TypeId == 'App::Link']
    shapes = []
    for obj in objects:
        shape = obj.Shape.copy()
        # Shape already includes the object's own placement. Replace it with
        # the accumulated placement to include enclosing App::Part transforms.
        shape.Placement = global_placement(obj)
        shapes.append(shape)
    actual.update(gen.shape_measure(Part.makeCompound(shapes), topology=True))
    actual['result_objects'] = [o.Name for o in objects]
    actual['measurement_scope'] = 'All Bodies, including hidden Bodies, plus each App::Link instance once.'
    if d.Label.startswith('N18'):
        actual['measurement_scope'] += ' Only the SubShapeBinder reference is excluded.'
    tree = []
    for obj in d.Objects:
        parents = [p for p in d.Objects if obj in getattr(p, 'Group', [])]
        # Origins own their axes and planes through OriginFeatures.
        parents += [p for p in d.Objects if obj in getattr(p, 'OriginFeatures', []) and p not in parents]
        parents += [p for p in d.Objects if getattr(p, 'Origin', None) == obj and p not in parents]
        entry = {'type': obj.TypeId, 'name': obj.Name, 'label': obj.Label,
                 'parent': parents[0].Name if parents else None,
                 'visible': bool(obj.Visibility)}
        if 'Placement' in obj.PropertiesList:
            entry['placement'] = placement(obj.Placement)
            entry['global_placement'] = placement(global_placement(obj))
        if obj.TypeId == 'App::Link':
            entry['linked_object'] = obj.LinkedObject.Name
        if obj.TypeId in ('PartDesign::Mirrored', 'PartDesign::SubShapeBinder'):
            reference = obj.MirrorPlane if obj.TypeId == 'PartDesign::Mirrored' else obj.Support
            if obj.TypeId == 'PartDesign::Mirrored':
                reference = [reference]
            entry['references'] = [[target.Name, list(subs)] for target, subs in reference]
        if obj.ExpressionEngine:
            entry['expressions'] = [list(pair) for pair in obj.ExpressionEngine]
        tree.append(entry)
    actual['object_tree'] = tree
    if d.getObject('Dimensions'):
        actual['parameters'] = [{'name': 'w', 'value': gen.quantity(d.Dimensions.get('B1')), 'unit': 'mm'}]
    return actual


def checks(d, actual, wanted, ident):
    misses = gen.metric_checks(actual, wanted)
    expected_bodies = 2 if ident[:3] in ('N13', 'N15', 'N18') else 1
    if sum(o.TypeId == 'PartDesign::Body' for o in d.Objects) != expected_bodies:
        misses.append('native Body count differs')
    expected_solids = 2 if ident[:3] in ('N13', 'N14', 'N15', 'N18') else 1
    if actual['solids'] != expected_solids:
        misses.append('result solid count differs')
    for obj in d.Objects:
        if any(s in obj.State for s in ('Invalid', 'Touched')):
            misses.append(obj.Name + ': ' + obj.getStatusString())
        if obj.TypeId == 'Sketcher::SketchObject' and obj.DoF != 0:
            misses.append(obj.Name + ': sketch is not fully constrained')
        if obj.TypeId == 'PartDesign::Body' and (not obj.Shape.isValid() or len(obj.Shape.Solids) != 1):
            misses.append(obj.Name + ': expected one valid native solid')
    if ident.startswith('N18') and (d.Reference.Visibility or not d.Body.Visibility or not d.ResultBody.Visibility
                                  or d.Reference.TypeId != 'PartDesign::SubShapeBinder'):
        misses.append('binder/source visibility or binder type differs')
    return misses


def record(d, recipe, variant, text, errors):
    ident = recipe + variant
    d.Label = ident
    d.recompute(None, True)
    d.saveAs(str(gen.OUT / (ident + '.FCStd')))
    gen.close_documents()
    d = App.openDocument(str(gen.OUT / (ident + '.FCStd')), hidden=True)
    d.recompute(None, True)
    actual = gen.measure_part(d)
    misses = checks(d, actual, gen.KEY[ident], ident)
    errors.extend(ident + ': ' + m for m in misses)
    result = gen.fixture_header(recipe, variant, text, 'part')
    result.update(expected=gen.expected_part(ident), measured=actual, check='fail' if misses else 'pass')
    print(ident, 'FAIL: ' + '; '.join(misses) if misses else 'pass', flush=True)
    gen.close_documents()
    return result
