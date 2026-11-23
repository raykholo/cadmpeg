import json
import math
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

SPEC = json.loads((ROOT / 'spec' / 'recipes' / 'onshape.json').read_text(encoding='utf-8'))


def design(design_id):
    return next(d for d in designs(SPEC) if d['id'] == design_id)


class Recorder(Application):
    def __init__(self, design):
        super().__init__(design)
        self.features = []

    def call(self, method, path, query=None, body=None):
        if path.endswith('/features') and method == 'POST':
            self.features.append(body['feature'])
        return super().call(method, path, query, body)


def build(design_id):
    d = design(design_id)
    client = Recorder(d)
    with tempfile.TemporaryDirectory() as out:
        [row] = runtime.run(client, out, designs=[d])
    return row, client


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
        self.assertEqual(p['revolveType']['value'], 'FULL')
        self.assertNotIn('revolveAngle', p)
        self.assertNotIn('angle', p)
        self.assertEqual(p['entities']['queries'][0]['btType'], 'BTMIndividualSketchRegionQuery-140')
        # sketch, axis evaluation, revolve, measurement; the first Part Studio comes with the document.
        self.assertEqual(row['build_calls'], 4)

    def test_a_partial_revolve_states_its_angle_and_leaves_null_bounds_free(self):
        row, client = build('P02b')
        self.assertEqual(row['status'], 'ok', row['error'])
        p = params(client.features[1])
        self.assertEqual(p['revolveType']['value'], 'ONE_DIRECTION')
        # std revolve.fs reads the sweep as definition.revolveAngle; a parameter named 'angle' is ignored and gives a full turn.
        self.assertEqual(p['revolveAngle']['expression'], '270.0 deg')
        self.assertEqual(p['revolveAngle']['btType'], 'BTMParameterQuantity-147')
        self.assertNotIn('angle', p)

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
        self.assertEqual(listed, 'P01a P01b P02a P02b P03a P03b P04a P04b P04c P05a P05b P05c P05d P16a'.split())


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
        with tempfile.TemporaryDirectory() as out:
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
        self.assertEqual(len(p['entities']['queries'][0]['deterministicIds']), 1)

    def test_loft_takes_its_profiles_as_an_array_parameter(self):
        loft = [f for f in self.ok('P11a') if f['featureType'] == 'loft'][0]
        arr = params(loft)['profileSubqueries']
        self.assertEqual(arr['btType'], 'BTMParameterArray-2025')
        self.assertEqual(len(arr['items']), 2)
        self.assertEqual(arr['items'][0]['parameters'][0]['parameterId'], 'profileSubquery')

    def test_sweep_follows_every_edge_of_the_path_sketch(self):
        sweep = [f for f in self.ok('P10a') if f['featureType'] == 'sweep'][0]
        p = params(sweep)
        self.assertEqual(len(p['path']['queries'][0]['deterministicIds']), 3)
        self.assertEqual(p['profiles']['queries'][0]['btType'], 'BTMIndividualSketchRegionQuery-140')

    def test_what_is_not_scripted_names_its_reason(self):
        for design_id, text in (('P07a', 'seed-feature list'), ('P08a', 'seed-feature list'), ('P04d', 'variable-radius fillet'),
                                ('P05e', 'OFFSET_ANGLE'), ('P09a', 'mirror'), ('P12a', 'Variable'), ('S01a', 'sheetMetalStart'),
                                ('A01a', 'Assembly element')):
            self.assertIn(text, design(design_id)['not_scripted'], design_id)


if __name__ == '__main__':
    unittest.main()
