"""W03 (chamfer forms) and W04 (Wrap): the recipes' ops, their answer keys and the calls both routes make."""
import json
import re
import unittest
from pathlib import Path

from builders.gen import core, emit_solidworks

ROOT = Path(__file__).resolve().parents[2]
SPEC = json.loads((ROOT / 'builders/spec/recipes/solidworks.json').read_text())
KEY = json.loads((ROOT / 'expect.json').read_text())['files']
BLOCK = [[-10, -15, 0], [10, 15, 10]]


def ops_of(rid, letter):
    return core.resolve_variant(SPEC, rid, letter)


class ChamferForms(unittest.TestCase):
    def test_every_twin_is_the_block_and_one_chamfer(self):
        block = ops_of('P01', 'a')
        for letter in 'abcdefg':
            ops = ops_of('W03', letter)
            self.assertEqual(ops[:2], block, letter)
            self.assertEqual([o['type'] for o in ops[2:]], ['chamfer'], letter)

    def test_the_forms(self):
        chamfer = {l: ops_of('W03', l)[2] for l in 'abcdefg'}
        x_edge = {'edge': {'through': [0, 15, 10], 'dir': 'X'}}
        y_edge = {'edge': {'through': [10, 0, 10], 'dir': 'Y'}}
        self.assertEqual((chamfer['a']['mode'], chamfer['a']['d1'], chamfer['a']['flip']), ('distance', 1, False))
        self.assertEqual((chamfer['b']['mode'], chamfer['b']['d1'], chamfer['b']['d2'], chamfer['b']['flip']), ('two_distances', 1, 2, False))
        self.assertEqual(dict(chamfer['c'], flip=False), chamfer['b'] | {'flip': False})
        self.assertTrue(chamfer['c']['flip'])
        self.assertEqual((chamfer['d']['mode'], chamfer['d']['d1'], chamfer['d']['angle'], chamfer['d']['flip']), ('distance_angle', 2, 30, False))
        self.assertEqual(chamfer['d']['ref_face'], {'face': {'contains': [0, 0, 10], 'normal': '+Z'}})
        self.assertEqual(chamfer['e'], dict(chamfer['d'], flip=True))
        for letter in 'abcde':
            self.assertEqual(chamfer[letter]['edge'], x_edge, letter)
        self.assertEqual(chamfer['f']['edges'], [x_edge, y_edge])
        self.assertNotIn('edge', chamfer['f'])
        for key in ('mode', 'd1', 'angle'):
            self.assertEqual(chamfer['f'][key], chamfer['d'][key])
        self.assertEqual(chamfer['g'], {'type': 'chamfer', 'edge': {'vertex': [10, 15, 10]}, 'mode': 'vertex', 'd1': 1, 'd2': 1, 'd3': 1})

    def test_the_answer_key_is_the_analytic_volume(self):
        tan = 2 * 3 ** -0.5 * 0.5   # tan 30 degrees
        removed = {'a': 1 * 1 / 2 * 20, 'b': 1 * 2 / 2 * 20, 'c': 1 * 2 / 2 * 20, 'd': 2 * 2 * tan / 2 * 20, 'e': 2 * 2 * tan / 2 * 20, 'g': 1 / 6}
        for letter, cut in removed.items():
            expected = KEY['W03' + letter]
            self.assertAlmostEqual(expected['volume'], 6000 - cut, delta=0.005, msg=letter)
            self.assertEqual(expected['bbox'], BLOCK)
            self.assertEqual(expected['faces'], 7)
        # f: the corner of two chamfers is the app's, so no volume is checked, but the box is and the hand check says what to look for.
        self.assertIsNone(KEY['W03f']['volume'])
        self.assertEqual(KEY['W03f']['bbox'], BLOCK)
        self.assertIn('5943.80', KEY['W03f']['manual'])
        self.assertAlmostEqual(6000 - (146 / 3) * (2 / 3 ** 0.5), 5943.80, places=2)
        for letter in 'ce':
            self.assertIn('manual', KEY['W03' + letter])

    def test_the_spec_carries_the_same_expectations(self):
        recipe = next(r for r in SPEC['recipes'] if r['id'] == 'W03')
        for letter in 'abcdefg':
            self.assertEqual(recipe['expect'][letter], KEY['W03' + letter])


class Wrap(unittest.TestCase):
    def test_block_wraps(self):
        block = ops_of('P01', 'a')
        top = {'face': {'contains': [0, 0, 10], 'normal': '+Z'}}
        a, b = ops_of('W04', 'a'), ops_of('W04', 'b')
        self.assertEqual(a[:2], block)
        self.assertEqual(a[2]['entities'], [{'type': 'rect_center', 'c': [0, 0, 10], 'w': 10, 'h': 10}])
        self.assertEqual(a[2]['on_face'], top)
        params = a[3]['params']
        self.assertEqual((params['type'], params['depth'], params['face'], params['sketch']), ('emboss', 2, top, a[2]['name']))
        self.assertEqual(b[:3], a[:3])
        self.assertEqual((b[3]['params']['type'], b[3]['params']['depth']), ('deboss', 2))
        self.assertEqual(KEY['W04a'], {'volume': 6200, 'bbox': [[-10, -15, 0], [10, 15, 12]], 'solids': 1, 'faces': 11})
        self.assertEqual(KEY['W04b'], {'volume': 5800, 'bbox': BLOCK, 'solids': 1, 'faces': 11})

    def test_cylinder_wrap_has_its_own_base(self):
        c = ops_of('W04', 'c')
        self.assertEqual(c[0]['entities'], [{'type': 'circle', 'c': [0, 0, 0], 'r': 15}])
        self.assertEqual((c[1]['type'], c[1]['distance'], c[1]['op']), ('extrude', 40, 'new'))
        self.assertEqual(c[2]['plane'], {'base': 'YZ', 'offset': 15})
        self.assertEqual(c[2]['entities'], [{'type': 'rect_center', 'c': [15, 0, 20], 'w': 10, 'h': 10}])
        params = c[3]['params']
        self.assertEqual((params['type'], params['depth'], params.get('cylindrical')), ('emboss', 1, True))
        self.assertEqual(params['face'], {'face': {'contains': [15, 0, 20], 'normal': '+X'}})
        # No volume is derived (how far round the cylinder a 10 wide sketch reaches is the app's); the box and the one solid are exact.
        self.assertIsNone(KEY['W04c']['volume'])
        self.assertEqual((KEY['W04c']['bbox'], KEY['W04c']['solids']), ([[-15, -15, 0], [16, 15, 40]], 1))


class Routes(unittest.TestCase):
    @classmethod
    def setUpClass(cls):
        spec = core.load_spec('solidworks')
        cls.designs = emit_solidworks._designs(spec)
        cls.outputs = emit_solidworks.emit(spec)

    def macro_body(self, design):
        vb = self.outputs['builders/dist/solidworks/FixtureBuilder.bas']
        number = re.search(r'Case (\d+): DesignId = "' + design + '"', vb).group(1)
        return vb.split('Private Sub Build' + number + '()', 1)[1].split('End Sub', 1)[0]

    def test_all_ten_are_scripted(self):
        by_id = {d['id']: d for d in self.designs}
        for design in [f'W03{l}' for l in 'abcdefg'] + [f'W04{l}' for l in 'abc']:
            self.assertTrue(by_id[design]['scripted'], design)

    def lines(self, design):
        """The body's statements, without the line numbers the macro prefixes."""
        return [re.sub(r'^\d+ +', '', line.strip()) for line in self.macro_body(design).splitlines()]

    def test_chamfer_calls_in_the_macro(self):
        edge_x, edge_y = 'Pick Geom("edge", 0.0#, 0.015#, 0.01#, 1, 0, 0)', 'Pick Geom("edge", 0.01#, 0.0#, 0.01#, 0, 1, 0)'
        a = self.lines('W03a')
        self.assertIn(edge_x + ', False, 0', a)
        self.assertIn('Set feature = doc.FeatureManager.InsertFeatureChamfer(4, 1, 0.001#, 0.7853981633974483#, 0, 0, 0, 0)', a)
        # Distance Distance fills both slot pairs; Flip is the option bit 1.
        self.assertIn('Set feature = doc.FeatureManager.InsertFeatureChamfer(5, 2, 0.001#, 0, 0.002#, 0.001#, 0.002#, 0)', self.lines('W03c'))
        self.assertIn('Set feature = doc.FeatureManager.InsertFeatureChamfer(4, 2, 0.001#, 0, 0.002#, 0.001#, 0.002#, 0)', self.lines('W03b'))
        # Angle Distance with the top face as the reference goes through the measured helper; Flip is its last argument.
        d, e = self.macro_body('W03d'), self.macro_body('W03e')
        self.assertIn('ChamferByReferenceFace(', d)
        self.assertRegex(d, r'0\.5235987755982988#, False\)')
        self.assertRegex(e, r'0\.5235987755982988#, True\)')
        f = self.lines('W03f')
        self.assertEqual([l for l in f if l.startswith('Pick ')], [edge_x + ', False, 0', edge_y + ', True, 0'])
        self.assertIn('Set feature = doc.FeatureManager.InsertFeatureChamfer(4, 1, 0.002#, 0.5235987755982988#, 0, 0, 0, 0)', f)
        g = self.lines('W03g')
        self.assertEqual([l for l in g if l.startswith('Pick ')], ['Pick VertexAt(0.01#, 0.015#, 0.01#), False, 0'])
        self.assertIn('Set feature = doc.FeatureManager.InsertFeatureChamfer(0, 3, 0, 0, 0, 0.001#, 0.001#, 0.001#)', g)

    def test_wrap_calls_in_the_macro(self):
        a = self.lines('W04a')
        self.assertIn('Pick Geom("face", 0.0#, 0.0#, 0.01#, 0, 0, 1), False, 1', a)
        self.assertIn('If Not feature.Select2(True, 4) Then Err.Raise 5, , "Wrap sketch selection failed"', a)
        self.assertIn('Set feature = doc.FeatureManager.InsertWrapFeature2(swWrapSketchType_Emboss, 0.002#, False, swWrapMethods_Analytical, 5)', a)
        self.assertIn('Set feature = doc.FeatureManager.InsertWrapFeature2(swWrapSketchType_Engrave, 0.002#, False, swWrapMethods_Analytical, 5)', self.lines('W04b'))
        c = self.lines('W04c')
        self.assertIn('Pick CylinderFace(0.015#, 0.0#, 0.02#, 1, 0, 0), False, 1', c)
        self.assertIn('Set feature = doc.FeatureManager.InsertWrapFeature2(swWrapSketchType_Emboss, 0.001#, False, swWrapMethods_Analytical, 5)', c)
        macro = self.outputs['builders/dist/solidworks/FixtureBuilder.bas']
        self.assertIn('Private Const swChamferVertex As Long = 3', macro)
        self.assertIn('Private Function VertexAt(', macro)

    def test_python_route_has_the_same_calls(self):
        py = self.outputs['builders/dist/solidworks/build_solidworks.py']
        self.assertIn("fm.InsertWrapFeature2(wrap_type, params['depth'] * MM, False, swWrapMethods_Analytical, 5)", py)
        self.assertIn("select(doc, resolve(doc, params['face'], bool(params.get('cylindrical'))), False, 1)", py)
        self.assertIn("self.reference(params['sketch']).Select2(True, 4)", py)
        self.assertIn("for i, edge in enumerate(op['edges'] if 'edges' in op else [op['edge']]):", py)
        self.assertIn('select(doc, resolve(doc, edge), i > 0, 0)', py)
        self.assertIn('swChamferVertex = 3', py)
        self.assertIn('swWrapSketchType_Engrave = 1', py)


if __name__ == '__main__':
    unittest.main()
