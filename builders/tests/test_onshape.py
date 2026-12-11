import contextlib
import json
import math
import re
import sys
import tempfile
import unittest
from pathlib import Path

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT / 'gen'))
sys.path.insert(0, str(ROOT / 'mock'))

from core import iter_recipes  # noqa: E402
from emit_onshape import designs  # noqa: E402
from onshape_com import Application  # noqa: E402

import importlib.util  # noqa: E402

# The generated script: the runtime with BUILDER_VERSION, SCRIPT_NAME and DESIGNS prepended.
_spec = importlib.util.spec_from_file_location('build_onshape', ROOT / 'dist' / 'onshape' / 'build_onshape.py')
runtime = importlib.util.module_from_spec(_spec)
_spec.loader.exec_module(runtime)


@contextlib.contextmanager
def output_scratch():
    """Temporary mock output kept inside the lane, including lanes under HOME."""
    from unittest.mock import patch
    # Offline mock outputs must stay in the lane even when it is under HOME.
    with tempfile.TemporaryDirectory() as scratch, patch.object(runtime, "require_output_outside_profile"):
        yield scratch


SPEC = json.loads((ROOT / 'spec' / 'recipes' / 'onshape.json').read_text(encoding='utf-8'))


def design(design_id):
    return next(d for d in designs(SPEC) if d['id'] == design_id)


class SuppressionTest(unittest.TestCase):
    def test_suppressed_fillets_refuse_without_a_confirmed_part_studio_route(self):
        for suffix in 'fgh':
            rid = 'P04' + suffix
            row = design(rid)
            ops = row['ops']
            self.assertEqual(len(ops), 3)
            self.assertEqual(ops[-1]['type'], 'fillet')
            self.assertTrue(ops[-1]['suppressed_in_tree'])
            self.assertEqual(len(ops[-1]['edges']), 2 if suffix == 'h' else 1)
            self.assertEqual(row['not_scripted'], runtime.FEATURE_SUPPRESSION_REASON)
            self.assertEqual(runtime.static_reason(ops), row['not_scripted'])
            client = Recorder(row)
            builder = runtime.Builder(client, 'doc', 'workspace', 'element', [])
            with self.assertRaisesRegex(runtime.NotScripted, 'Part Studio feature suppression'):
                builder.run(ops[-1])
            self.assertEqual(client.features, [])


class Recorder(Application):
    def __init__(self, design):
        super().__init__(design)
        self.features = []
        self.posted_queries = []

    def call(self, method, path, query=None, body=None, raw=False):
        if path.endswith('/features') and method == 'POST':
            self.features.append(body['feature'])
            self.posted_queries.extend(
                q['queryString'] for p in body['feature'].get('parameters', [])
                for q in p.get('queries', []) if 'queryString' in q)
        return super().call(method, path, query, body, raw)


def build(design_id):
    d = design(design_id)
    client = Recorder(d)
    with output_scratch() as out:
        [row] = runtime.run(client, out, designs=[d])
    return row, client


def enum_param(pid, name, value):
    return runtime.enum(pid, name, value)


def params(feat):
    return {p['parameterId']: p for p in feat['parameters']}


class RevolveTest(unittest.TestCase):
    def test_p01_and_p02_are_scripted(self):
        for i in ('P01a', 'P01b', 'P02a', 'P02b'):
            self.assertNotIn('not_scripted', design(i), i)

    def test_a_full_revolve_turns_the_profile_about_a_construction_line_on_the_axis(self):
        row, client = build('P02a')
        self.assertEqual(row['status'], 'ok', row['error'])
        sketch, revolve = client.features
        axis = [e for e in sketch['entities'] if e['entityId'] == runtime.AXIS_LINE]
        self.assertEqual(len(axis), 1)
        self.assertTrue(axis[0]['isConstruction'])
        g = axis[0]['geometry']
        # XZ sketch: sketch y is world Z, so the Z axis runs along sketch y through the origin.
        self.assertEqual((g['pntX'], g['pntY'], g['dirX'], g['dirY']), (0.0, 0.0, 0.0, 1.0))
        self.assertEqual(len([e for e in sketch['entities'] if not e.get('isConstruction')]), 4)
        p = params(revolve)
        self.assertEqual(revolve['featureType'], 'revolve')
        self.assertTrue(p['fullRevolve']['value'])
        self.assertNotIn('angle', p)
        self.assertEqual(p['entities']['queries'][0]['btType'], 'BTMIndividualSketchRegionQuery-140')
        # sketch, axis evaluation, revolve, and measurement;
        # the first Part Studio comes with the document.
        self.assertEqual(row['build_calls'], 5)

    def test_a_partial_revolve_states_its_angle_and_leaves_null_bounds_free(self):
        row, client = build('P02b')
        self.assertEqual(row['status'], 'ok', row['error'])
        p = params(client.features[1])
        self.assertFalse(p['fullRevolve']['value'])
        self.assertEqual(p['endBound'], enum_param('endBound', 'RevolveBoundingType', 'BLIND'))
        # The featurespecs response lists revolve as fullRevolve + endBound + angle; revolveType and revolveAngle do not exist,
        # so Onshape ignored them and built a full turn.
        self.assertEqual(p['angle']['expression'], '270.0 deg')
        self.assertEqual(p['angle']['btType'], 'BTMParameterQuantity-147')
        self.assertNotIn('revolveAngle', p)
        self.assertNotIn('revolveType', p)

    def test_a_null_bound_is_free_and_a_stated_bound_is_checked(self):
        runtime.check_expect({'bbox': [[None, None, 0], [None, None, 40]]},
                             {'min': [-30, -30, 0], 'max': [22, 30, 40]})
        with self.assertRaises(RuntimeError):
            runtime.check_expect({'bbox': [[None, None, 0], [None, None, 40]]},
                                 {'min': [-30, -30, -40], 'max': [22, 30, 0]})

    def test_an_axis_normal_to_the_sketch_plane_is_not_scripted(self):
        d = json.loads(json.dumps(design('P02a')))
        d['ops'][0]['plane'] = 'XY'
        d['ops'][0]['entities'] = [{'type': 'rect_2pt', 'p1': [20, 0, 0], 'p2': [30, 10, 0]}]
        from emit_onshape import reason
        self.assertEqual(reason(d), 'revolve axis Z does not lie in the sketch plane')


class PortalFileListTest(unittest.TestCase):
    def test_portal_file_list_matches_the_builder(self):
        import subprocess
        script = ROOT / 'gen' / 'onshape_recipes.py'
        done = subprocess.run([sys.executable, str(script), '--check'], capture_output=True, text=True)
        self.assertEqual(done.returncode, 0, done.stdout + done.stderr)
        listed = (ROOT.parent / 'portal' / 'src' / 'onshape-files.txt').read_text().split()
        capability = json.loads((ROOT / 'dist' / 'onshape' / 'capability.json').read_text())
        scripted = sorted(k for k, v in capability.items() if v.get('scripted') and k[0] in 'PX')
        self.assertEqual(listed, scripted)
        self.assertIn('P13a', listed)
        self.assertIn('X01a', listed)


class PartOpsTest(unittest.TestCase):
    def ok(self, design_id):
        row, client = build(design_id)
        self.assertEqual(row['status'], 'ok', row['error'])
        return client.features

    def test_an_offset_plane_is_a_cplane_feature_and_the_sketch_sits_on_it(self):
        sketch_plane, = [f for f in self.ok('P13a') if f['featureType'] == 'cPlane']
        p = params(sketch_plane)
        self.assertEqual(p['cplaneType']['value'], 'OFFSET')
        self.assertEqual(p['offset']['expression'], '15.0 mm')
        self.assertFalse(p['oppositeDirection']['value'])
        sketch = self.ok('P13a')[1]
        self.assertEqual(sketch['featureType'], 'newSketch')
        self.assertEqual(params(sketch)['sketchPlane']['queries'][0]['btType'], 'BTMIndividualQuery-138')

    def test_an_offset_against_the_plane_normal_is_flipped(self):
        d = json.loads(json.dumps(design('P13a')))
        d['ops'][0]['plane'] = {'base': 'XZ', 'offset': 30}
        d['ops'][0]['entities'] = [{'type': 'circle', 'c': [0, 30, 15], 'r': 5}]
        d['ops'][1]['axis'] = 'Y'
        d['ops'][1]['direction'] = '+'
        client = Recorder(d)
        with output_scratch() as out:
            [row] = runtime.run(client, out, designs=[d])
        self.assertEqual(row['status'], 'ok', row['error'])
        plane, sketch, extrude = client.features
        self.assertTrue(params(plane)['oppositeDirection']['value'])  # Front faces -Y; the recipe offsets toward +Y
        # the plane keeps its -Y normal, so a +Y extrude runs against it
        self.assertTrue(params(extrude)['oppositeDirection']['value'])

    def test_sketch_arcs_are_counter_clockwise_circle_segments(self):
        sweep_path = self.ok('P10a')[0]
        arcs = [e for e in sweep_path['entities'] if e['geometry']['btType'] == 'BTCurveGeometryCircle-115']
        self.assertEqual(len(arcs), 1)
        g = arcs[0]['geometry']
        self.assertEqual((g['xCenter'], g['yCenter'], g['radius'], g['clockwise']), (0.03, 0.01, 0.01, False))
        # (30, 0) to (40, 10) about (30, 10): from -90 degrees through a quarter turn.
        self.assertAlmostEqual(arcs[0]['startParam'], 3 * math.pi / 2)
        self.assertAlmostEqual(arcs[0]['endParam'] - arcs[0]['startParam'], math.pi / 2)
        self.assertEqual(len([c for c in sweep_path['constraints'] if c['constraintType'] == 'COINCIDENT']), 2)

    def test_a_clockwise_arc_swaps_its_ends(self):
        frame = runtime.Frame((0, 0, 0), (1, 0, 0), (0, 0, 1))
        a, b, c = runtime.arc_ends({'a': [10, 0, 0], 'through': [0, 10, 0], 'b': [-10, 0, 0]}, frame)
        self.assertEqual((a, b), ((10.0, 0.0), (-10.0, 0.0)))
        a, b, c = runtime.arc_ends({'a': [-10, 0, 0], 'through': [0, 10, 0], 'b': [10, 0, 0]}, frame)
        self.assertEqual((a, b), ((10.0, 0.0), (-10.0, 0.0)))  # drawn clockwise, stored counter-clockwise
        self.assertAlmostEqual(c[1], 0.0)

    def test_construction_entities_are_flagged_and_an_axis_line_is_reused(self):
        sketch = self.ok('O04a')[0]
        flagged = [e for e in sketch['entities'] if e.get('isConstruction')]
        self.assertEqual([e['entityId'] for e in flagged], ['e1'])  # the recipe's own centre line; no second one is added
        self.assertEqual(len(sketch['entities']), 7)

    def test_shell_removes_the_named_face_inward(self):
        shell, = [f for f in self.ok('P06a') if f['featureType'] == 'shell']
        p = params(shell)
        self.assertEqual(p['thickness']['expression'], '1.5 mm')
        self.assertFalse(p['oppositeDirection']['value'])
        self.assertIn('qContainsPoint(qUnion([qParallelPlanes(', p['entities']['queries'][0]['queryString'])

    def test_loft_takes_its_profiles_as_an_array_parameter(self):
        loft = [f for f in self.ok('P11a') if f['featureType'] == 'loft'][0]
        arr = params(loft)['sheetProfilesArray']
        self.assertEqual(arr['btType'], 'BTMParameterArray-2025')
        self.assertEqual(len(arr['items']), 2)
        self.assertEqual(arr['items'][0]['parameters'][0]['parameterId'], 'sheetProfileEntities')

    def test_sweep_follows_every_edge_of_the_path_sketch(self):
        sweep = [f for f in self.ok('P10a') if f['featureType'] == 'sweep'][0]
        p = params(sweep)
        self.assertEqual(p['path']['queries'][0]['queryString'].count('sketchEntityQuery('), 3)
        self.assertEqual(p['profiles']['queries'][0]['btType'], 'BTMIndividualSketchRegionQuery-140')

    def test_what_is_not_scripted_names_its_reason(self):
        for design_id, text in (('S04c', 'no double hem'), ('A04a', 'angle')):
            self.assertIn(text, design(design_id)['not_scripted'], design_id)


SPECS = json.loads((ROOT / 'tests' / 'onshape_featurespecs.json').read_text(encoding='utf-8'))
KINDS = {'BTMParameterEnum-145': 'enum', 'BTMParameterQuantity-147': 'quantity', 'BTMParameterBoolean-144': 'boolean',
         'BTMParameterQueryList-148': 'query', 'BTMParameterString-149': 'string', 'BTMParameterArray-2025': 'array',
         'BTMParameterFeatureList-1749': 'featureList', 'BTMParameterLookupTablePath-1419': 'LookupTablePath'}


def spec_errors(parameters, table, where):
    """Every parameter the builder posts, checked against Onshape's featurespecs: id, kind, enum values and cached quantity defaults."""
    errors = []
    for p in parameters:
        spec = table.get(p['parameterId'])
        if spec is None:
            errors.append('%s: no parameter %s' % (where, p['parameterId']))
            continue
        if KINDS.get(p['btType']) != spec['kind']:
            errors.append('%s: %s is %s, the spec says %s' % (where, p['parameterId'], KINDS.get(p['btType'], p['btType']), spec['kind']))
        if spec['kind'] == 'enum' and (p['enumName'] != spec['enum'] or p['value'] not in spec['options']):
            errors.append('%s: %s %s=%s is not %s%s' % (where, p['parameterId'], p['enumName'], p['value'], spec['enum'], spec['options']))
        default = spec.get('defaultValue', {})
        if spec['kind'] == 'quantity' and default:
            if p['btType'] != default['btType']:
                errors.append('%s: %s differs from default quantity type' % (where, p['parameterId']))
            # Check literal expressions only; formulas are evaluated by the posted native feature.
            literal = re.fullmatch(r'\s*([+-]?(?:\d+(?:\.\d*)?|\.\d+)(?:[eE][+-]?\d+)?)\s*([A-Za-z]*)\s*',
                                   p.get('expression', ''))
            if literal:
                number, unit = literal.groups()
                units = {'mm': 'meter', 'cm': 'meter', 'm': 'meter', 'in': 'meter',
                         'deg': 'degree', 'rad': 'degree', '': ''}
                if units.get(unit, unit) != default.get('units', ''):
                    errors.append('%s: %s literal units differ from spec' % (where, p['parameterId']))
                value = float(number)
                if not math.isfinite(value) or (default.get('isInteger') and not value.is_integer()):
                    errors.append('%s: %s literal is not a valid quantity value' % (where, p['parameterId']))
        if spec['kind'] == 'quantity' and 'min' in spec and 'max' in spec:
            # A plain number is read in the parameter's own units, so it can be checked against the cached range.
            plain = re.fullmatch(r'\s*([+-]?(?:\d+(?:\.\d*)?|\.\d+)(?:[eE][+-]?\d+)?)\s*', p.get('expression', ''))
            if plain and not spec['min'] <= float(plain.group(1)) <= spec['max']:
                errors.append('%s: %s %s is outside [%s, %s] (library 3132)' % (where, p['parameterId'], plain.group(1),
                                                                             spec['min'], spec['max']))
        if spec['kind'] == 'array':
            for item in p['items']:
                errors += spec_errors(item['parameters'], spec['items'], where + '.' + p['parameterId'])
                # Onshape's UI posts every parameter of an array item, and the REST check rejects an item that lacks some.
                missing = set(spec['items']) - {q['parameterId'] for q in item['parameters']}
                if missing:
                    errors.append('%s: %s item lacks %s' % (where, p['parameterId'], sorted(missing)))
    return errors


class GroundingTest(unittest.TestCase):
    def test_every_posted_feature_matches_the_featurespecs(self):
        checked, errors = set(), []
        for d in designs(SPEC):
            # featurespecs lists Part Studio features. The A designs post assembly features (mateConnector, mate), which have no
            # entry there; test_onshape_assemblies is where those features and their fields are checked.
            if d.get('not_scripted') or d['id'][0] == 'A':
                continue
            row, client = build(d['id'])
            self.assertEqual(row['status'], 'ok', (d['id'], row['error']))
            for f in client.features:
                if f['featureType'] == 'newSketch':
                    continue
                self.assertIn(f['featureType'], SPECS, d['id'])
                checked.add(f['featureType'])
                errors += spec_errors(f['parameters'], SPECS[f['featureType']], d['id'] + ' ' + f['featureType'])
        self.assertEqual(sorted(set(errors)), [])
        self.assertTrue({'extrude', 'revolve', 'cPlane', 'shell', 'loft', 'sweep', 'linearPattern', 'circularPattern', 'mirror',
                         'splitPart', 'helix', 'assignVariable', 'sheetMetalStart', 'sheetMetalFlange'} <= checked, checked)


class SpecRangeTest(unittest.TestCase):
    def test_a_plain_number_outside_the_cached_range_is_reported(self):
        table = {'defaultBendReliefDepthScale': SPECS['sheetMetalStart']['defaultBendReliefDepthScale']}

        def posted(expression):
            return [{'btType': 'BTMParameterQuantity-147', 'parameterId': 'defaultBendReliefDepthScale', 'expression': expression}]

        errors = spec_errors(posted('0.5'), table, 'S02h sheetMetalStart')
        self.assertEqual(len(errors), 1, errors)
        self.assertIn('defaultBendReliefDepthScale 0.5 is outside [1.0, 5.0]', errors[0])
        self.assertEqual(spec_errors(posted('2.0'), table, 'S02h sheetMetalStart'), [])


class FeatureFamiliesTest(unittest.TestCase):
    def features(self, design_id, kind):
        row, client = build(design_id)
        self.assertEqual(row['status'], 'ok', row['error'])
        return [f for f in client.features if f['featureType'] == kind]

    def test_a_picked_region_keeps_its_point_predicate(self):
        # Onshape rebuilds a BTMIndividualSketchRegionQuery from qSketchRegion(sketch), so picks on one extruded every region.
        for design_id, picks in (('X01c', 1), ('X02b', 1), ('X03a', 1), ('X01a', 2)):
            extrude = self.features(design_id, 'extrude')[0]
            query, = params(extrude)['entities']['queries']
            self.assertEqual(query['btType'], 'BTMIndividualQuery-138', design_id)
            self.assertEqual(query['queryString'].count('qContainsPoint('), picks, design_id)
        extrude = self.features('P01a', 'extrude')[0]
        self.assertEqual(params(extrude)['entities']['queries'][0]['btType'], 'BTMIndividualSketchRegionQuery-140')

    def test_two_extrudes_of_one_sketch_each_pick_their_own_region(self):
        first, second = self.features('X05a', 'extrude')
        ids = [params(f)['entities']['queries'][0]['queryString'] for f in (first, second)]
        self.assertEqual(sum(q.count('qContainsPoint(') for q in ids), 2)
        self.assertNotEqual(ids[0], ids[1])
        self.assertEqual([params(f)['operationType']['value'] for f in (first, second)], ['NEW', 'NEW'])

    def test_multibody_through_all_cut_scopes(self):
        for twin in ('a', 'b'):
            features = self.features('P20' + twin, 'extrude')
            self.assertEqual([params(f)['operationType']['value'] for f in features],
                             ['NEW', 'NEW', 'REMOVE'])
            cut = params(features[-1])
            self.assertEqual(cut['endBound']['value'], 'THROUGH_ALL')
            self.assertEqual(cut['defaultScope']['value'], twin == 'a')
            if twin == 'b':
                # The cut names only the second body (sketch F1, "first" F2, sketch F3, "second" F4).
                query, = cut['booleanScope']['queries']
                self.assertEqual(query['queryString'], 'query=qCreatedBy(makeId("F4"), EntityType.BODY);')
            else:
                self.assertNotIn('booleanScope', cut)

    def test_join_cut_and_intersect_send_the_operation_and_merge_scope(self):
        for design_id, kind in (('E02b', 'ADD'), ('E02c', 'REMOVE'), ('E02d', 'INTERSECT')):
            p = params(self.features(design_id, 'extrude')[1])
            self.assertEqual((p['operationType']['enumName'], p['operationType']['value']), ('NewBodyOperationType', kind))
            self.assertTrue(p['defaultScope']['value'])

    def test_no_featurescript_calls_per_design(self):
        row, client = build('S02a')
        evaluations = [c for c in client.log if c[1].endswith('/featurescript')]
        # a sheet metal flange measures once: the direction check and the answer key share one measurement
        self.assertEqual(len(evaluations), 0)
        d = design('P10a')
        shared = Recorder(d)
        runtime.Builder(shared, 'd', 'w', 'e', []).default_plane_ids('YZ')
        runtime.Builder(shared, 'd', 'w', 'f', []).default_plane_ids('YZ')
        self.assertEqual(len([c for c in shared.log if c[1].endswith('/featurescript')]), 0)

    def test_a_rectangular_pattern_repeats_the_hole_feature_along_plane_normals(self):
        pattern, = self.features('P07a', 'linearPattern')
        p = params(pattern)
        self.assertEqual(p['patternType']['value'], 'FEATURE')
        self.assertEqual(len(p['instanceFunction']['featureIds']), 1)
        self.assertEqual((p['instanceCount']['expression'], p['distance']['expression']), ('3', '10.0 mm'))
        self.assertFalse(p['oppositeDirection']['value'])  # Right faces +X
        self.assertTrue(p['hasSecondDir']['value'])
        self.assertEqual(p['instanceCountTwo']['expression'], '2')
        self.assertTrue(p['oppositeDirectionTwo']['value'])  # Front faces -Y, the recipe runs +Y

    def test_a_circular_pattern_uses_the_circular_edge_on_the_axis(self):
        pattern, = self.features('P08a', 'circularPattern')
        p = params(pattern)
        self.assertEqual((p['instanceCount']['expression'], p['angle']['expression']), ('6', '360.0 deg'))
        self.assertIn('qCoaxial(qGeometry(', p['axis']['queries'][0]['queryString'])

    def test_a_mirror_takes_the_named_features_and_the_plane(self):
        mirror, = self.features('X14a', 'mirror')
        p = params(mirror)
        self.assertEqual(len(p['instanceFunction']['featureIds']), 2)
        self.assertEqual(p['patternType']['enumName'], 'MirrorType')

    def test_a_variable_fillet_gives_each_end_vertex_its_radius(self):
        fillet, = self.features('P04d', 'fillet')
        p = params(fillet)
        self.assertTrue(p['isVariable']['value'])
        radii = [i['parameters'][1]['expression'] for i in p['vertexSettings']['items']]
        self.assertEqual(radii, ['1.0 mm', '3.0 mm'])

    def test_distance_angle_chamfer_takes_the_recipe_reference_face(self):
        for ident, flipped in (("P05e", False), ("P05f", True)):
            self.assertNotIn('not_scripted', design(ident))
            row, client = build(ident)
            self.assertEqual(row['status'], 'ok', row['error'])
            chamfer, = [f for f in client.features if f['featureType'] == 'chamfer']
            p = params(chamfer)
            edge = p['entities']['queries'][0]['queryString']
            self.assertIn('qParallelEdges(', edge)
            self.assertIn('vector(0,15,10)', edge.replace(' ', '').replace('.0', ''))
            face = p['directionOverrides']['queries'][0]['queryString']
            self.assertIn('EntityType.FACE', face)
            self.assertIn('vector(0,0,10)', face.replace(' ', '').replace('.0', ''))
            self.assertEqual(p['chamferType']['value'], 'OFFSET_ANGLE')
            self.assertEqual(p['width']['expression'], '2.0 mm')
            self.assertEqual(p['angle']['expression'], '30.0 deg')
            self.assertIs(p['oppositeDirection']['value'], flipped)
            self.assertFalse(p['tangentPropagation']['value'])
            self.assertIn(p['directionOverrides']['queries'][0]['queryString'], client.posted_queries)
            self.assertFalse(any(c[1].endswith('/featurescript') for c in client.log))

    def test_split_trim_keeps_the_side_the_recipe_keeps(self):
        keep = lambda i: params(self.features(i, 'splitPart')[0])
        self.assertTrue(keep('E03b')['keepBothSides']['value'] is False)
        self.assertFalse(keep('E03b')['keepFront']['value'])  # remove +X: keep the -X side, against the plane's +X normal
        self.assertTrue(keep('E03c')['keepFront']['value'])
        self.assertNotIn('keepBothSides', keep('E03a'))  # the default keeps both sides
        self.assertEqual(keep('E03d')['splitType']['value'], 'FACE')

    def test_a_coil_is_a_helix_swept_along(self):
        helix, = self.features('X10a', 'helix')
        p = params(helix)
        self.assertEqual((p['pathType']['value'], p['revolutions']['expression'], p['helicalPitch']['expression']),
                         ('TURNS_PITCH', '4', '5.0 mm'))
        self.assertEqual(params(self.features('X10b', 'helix')[0])['oppositeDirection']['value'], True)
        self.assertEqual(params(self.features('X10c', 'helix')[0])['handedness']['value'], 'CCW')
        self.assertEqual(params(self.features('X10d', 'helix')[0])['pathType']['value'], 'TURNS')
        self.assertEqual(params(self.features('X10e', 'helix')[0])['height']['expression'], '20.0 mm')

    def test_a_variable_is_assigned_then_referenced_by_expression(self):
        variable, = self.features('P12a', 'assignVariable')
        self.assertEqual(params(variable)['name']['value'], 'plate_w')
        row, client = build('P12a')
        extrude = [f for f in client.features if f['featureType'] == 'extrude'][0]
        self.assertEqual(params(extrude)['depth']['expression'], '#plate_w/2')
        sketch = [f for f in client.features if f['featureType'] == 'newSketch'][0]
        self.assertIn('#plate_w', [c['parameters'][2]['expression'] for c in sketch['constraints'] if c['constraintType'] == 'LENGTH'])

    def test_a_3d_path_is_one_planar_sketch_per_line(self):
        row, client = build('P14a')
        self.assertEqual(row['status'], 'ok', row['error'])
        sketches = [f for f in client.features if f['featureType'] == 'newSketch']
        self.assertEqual(len(sketches), 3)  # two path lines and the profile
        sweep = [f for f in client.features if f['featureType'] == 'sweep'][0]
        self.assertEqual(params(sweep)['path']['queries'][0]['queryString'].count('sketchEntityQuery('), 2)

    def test_extents_between_planes_two_sides_and_taper(self):
        between = params(self.features('E01e', 'extrude')[0])
        self.assertEqual(between['endBound']['value'], 'UP_TO_SURFACE')
        self.assertTrue(between['startOffset']['value'])
        self.assertEqual(between['startOffsetBound']['value'], 'ENTITY')
        two = params(self.features('E01c', 'extrude')[0])
        self.assertEqual(two['secondDirectionDepth']['expression'], '4.0 mm')
        self.assertEqual(two['secondDirectionBound']['enumName'], 'BoundingType')
        taper = params(self.features('E01f', 'extrude')[0])
        self.assertEqual(taper['draftAngle']['expression'], '5.0 deg')

    def test_sheet_metal_converts_a_blank_then_flanges_and_hems(self):
        start = self.features('S04a', 'sheetMetalStart')[-1]  # the first is removed when it thickens below the sketch
        p = params(start)
        self.assertEqual((p['process']['value'], p['thickness']['expression'], p['kFactor']['expression']), ('THICKEN', '2.0 mm', '0.44'))
        self.assertEqual(p['defaultCornerStyle']['value'], 'SIZED_ROUND')
        flange, = self.features('S04a', 'sheetMetalFlange')
        self.assertEqual(params(flange)['distance']['expression'], '20.0 mm')
        hem, = self.features('S04a', 'sheetMetalHem')
        self.assertEqual(params(hem)['length']['expression'], '8.0 mm')
        self.assertEqual(len(self.features('S07a', 'sheetMetalCornerBreak')), 1)


class StatusClient(Recorder):
    """A Recorder whose split regenerates with a given status."""

    def __init__(self, design, status, split_adds_body=True):
        super().__init__(design)
        self.split_status, self.split_adds_body = status, split_adds_body

    def status(self, feat):
        return self.split_status if feat['featureType'] == 'splitPart' else 'OK'

    def call(self, method, path, query=None, body=None):
        before = self.bodies
        out = super().call(method, path, query, body)
        if not self.split_adds_body and body and body.get('feature', {}).get('featureType') == 'splitPart':
            self.bodies = before
        return out


def build_with(client, design_id):
    with output_scratch() as out:
        [row] = runtime.run(client, out, designs=[design(design_id)])
    return row


class SketchOnFaceFrameTest(unittest.TestCase):
    """A sketch on a face has its origin at the world origin projected onto the face, not at the point evPlane reports."""

    def test_a_hole_point_sketched_on_a_face_lands_on_the_recipe_point(self):
        row, client = build('P07a')
        self.assertEqual(row['status'], 'ok', row['error'])
        got = client.sketch_point(list(client.sketches)[1], 'e1')
        self.assertEqual([round(c, 6) for c in got], [5.0, 5.0, 5.0])

    def test_an_l_bracket_cuts_its_holes_where_the_recipe_puts_them(self):
        row, client = build('O09a')
        self.assertEqual(row['status'], 'ok', row['error'])
        centres = [[round(c, 6) for c in client.sketch_point(fid, 'e1')] for fid in list(client.sketches)[1:]]
        self.assertEqual(centres, [[40.0, 0.0, 5.0], [0.0, 0.0, 25.0]])


class SplitStatusTest(unittest.TestCase):
    def test_a_split_that_regenerates_with_info_builds(self):
        client = StatusClient(design('E03a'), 'INFO')
        row = build_with(client, 'E03a')
        self.assertEqual(row['status'], 'ok', row['error'])

    def test_a_split_that_regenerates_with_warning_or_error_fails(self):
        for status in ('WARNING', 'ERROR'):
            row = build_with(StatusClient(design('E03a'), status), 'E03a')
            self.assertEqual(row['status'], 'failed', status)
            self.assertIn('regenerated with status ' + status, row['error'])

    def test_a_split_solid_that_leaves_one_body_fails_even_with_info(self):
        row = build_with(StatusClient(design('E03a'), 'INFO', split_adds_body=False), 'E03a')
        self.assertEqual(row['status'], 'failed')
        self.assertIn('left 1 bodies', row['error'])


class SheetMetalBaseTest(unittest.TestCase):
    def test_a_base_flange_thickens_the_sketch_region_and_never_converts_a_solid(self):
        row, client = build('S02a')
        self.assertEqual(row['status'], 'ok', row['error'])
        kinds = [f['featureType'] for f in client.features]
        self.assertEqual(kinds.count('extrude'), 0)
        starts = [f for f in client.features if f['featureType'] == 'sheetMetalStart']
        self.assertTrue(starts)
        p = params(starts[-1])
        self.assertEqual(p['process']['value'], 'THICKEN')
        self.assertEqual(p['regions']['queries'][0]['btType'], 'BTMIndividualSketchRegionQuery-140')
        self.assertTrue(p['oppositeDirection']['value'])  # the mock's default side is below the sketch
        self.assertNotIn('partToConvert', p)

    def test_the_thickness_goes_up_when_the_default_side_is_below(self):
        row, client = build('S02a')
        starts = [f for f in client.features if f['featureType'] == 'sheetMetalStart']
        self.assertEqual([params(f)['oppositeDirection']['value'] for f in starts], [False, True])

    def test_every_sheet_metal_recipe_builds_on_the_new_base(self):
        for d in designs(SPEC):
            if d['id'][0] == 'S' and not d.get('not_scripted'):
                row, _ = build(d['id'])
                self.assertEqual(row['status'], 'ok', (d['id'], row['error']))


class RetryClient(Recorder):
    """A Recorder whose first feature POST fails with an internal error."""

    def __init__(self, design, failures=1):
        super().__init__(design)
        self.failures = failures

    def call(self, method, path, query=None, body=None):
        if path.endswith('/features') and method == 'POST' and self.failures:
            self.failures -= 1
            self.calls += 1
            return 500, {'message': 'An internal error has occurred', 'status': 500}
        return super().call(method, path, query, body)


class PatternAndFilletTest(unittest.TestCase):
    def test_a_circular_pattern_of_a_hole_reapplies_the_feature(self):
        for design_id in ('P08a', 'P08b'):
            row, client = build(design_id)
            self.assertEqual(row['status'], 'ok', (design_id, row['error']))
            pattern, = [f for f in client.features if f['featureType'] == 'circularPattern']
            self.assertTrue(params(pattern)['fullFeaturePattern']['value'], design_id)

    def test_the_mock_rejects_a_circular_pattern_of_a_hole_that_does_not_reapply(self):
        class Plain(Recorder):
            def call(self, method, path, query=None, body=None):
                if path.endswith('/features') and method == 'POST':
                    body['feature']['parameters'] = [p for p in body['feature']['parameters'] if p['parameterId'] != 'fullFeaturePattern']
                return super().call(method, path, query, body)
        row = build_with(Plain(design('P08a')), 'P08a')
        self.assertEqual(row['status'], 'failed')
        self.assertIn('Circular pattern', row['error'])

    def test_a_variable_fillet_posts_every_parameter_of_each_vertex_setting(self):
        for design_id in ('P04d', 'P04e'):
            row, client = build(design_id)
            self.assertEqual(row['status'], 'ok', (design_id, row['error']))
            fillet, = [f for f in client.features if f['featureType'] == 'fillet']
            for item in params(fillet)['vertexSettings']['items']:
                self.assertEqual({q['parameterId'] for q in item['parameters']}, set(SPECS['fillet']['vertexSettings']['items']))

    def test_the_featurespec_check_reports_a_short_array_item(self):
        item = [runtime.qlist('vertex', []), runtime.qty('vertexRadius', '1 mm')]
        errors = spec_errors([runtime.array('vertexSettings', [item])], SPECS['fillet'], 'x')
        self.assertTrue(any('lacks' in e for e in errors), errors)


class InternalErrorTest(unittest.TestCase):
    def test_a_feature_post_that_fails_with_500_is_logged_and_tried_once_more(self):
        client = RetryClient(design('O09a'))
        log = []
        d = design('O09a')
        with output_scratch() as out:
            [row] = runtime.run(client, out, designs=[d])
        self.assertEqual(row['status'], 'ok', row['error'])
        self.assertEqual(client.failures, 0)
        # a second consecutive failure is an error
        client = RetryClient(design('O09a'), failures=2)
        self.assertEqual(build_with(client, 'O09a')['status'], 'failed')


class QuantitySpecValidationTest(unittest.TestCase):
    def test_flange_distance_requires_length_units(self):
        for expression, valid in (('20 mm', True), ('0.02 m', True), ('20', False), ('20 deg', False)):
            with self.subTest(expression=expression):
                errors = spec_errors([runtime.qty('distance', expression)], SPECS['sheetMetalFlange'], 'flange')
                self.assertEqual(bool(errors), not valid, errors)

    def test_unknown_parameter_type_is_reported(self):
        p = runtime.qty('distance', '20 mm')
        p['btType'] = 'BTMParameterReal'
        self.assertTrue(spec_errors([p], SPECS['sheetMetalFlange'], 'flange'))

    def test_integer_quantity_defaults_reject_fractional_values(self):
        table = {'count': {'kind': 'quantity', 'defaultValue': {
            'btType': 'BTMParameterQuantity-147', 'units': '', 'isInteger': True}}}
        self.assertEqual(spec_errors([runtime.qty('count', '2')], table, 'x'), [])
        self.assertTrue(spec_errors([runtime.qty('count', '2.5')], table, 'x'))


if __name__ == '__main__':
    unittest.main()


def setUpModule():
    from unittest.mock import patch
    global lane_output_guard
    lane_output_guard = patch.object(runtime, "require_output_outside_profile")
    lane_output_guard.start()


def tearDownModule():
    lane_output_guard.stop()
