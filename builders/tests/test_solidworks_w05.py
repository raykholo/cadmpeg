"""W05 (Insert Part): a part whose base body is an inserted part: the recipes' ops, their answer keys and the calls both routes make."""
import json
import os
import re
import sys
import tempfile
import unittest
from pathlib import Path
from unittest.mock import patch

from builders.gen import core, emit_solidworks
from builders.mock import solidworks_com as sw
from builders.tests.test_solidworks import GeneratedSolidWorksTests, runtime

ROOT = Path(__file__).resolve().parents[2]
SPEC = json.loads((ROOT / 'builders/spec/recipes/solidworks.json').read_text())
KEY = json.loads((ROOT / 'expect.json').read_text())['files']
BLOCK = [[-10, -15, 0], [10, 15, 10]]
TOP = {'face': {'contains': [0, 0, 10], 'normal': '+Z'}}


def ops_of(letter):
    return core.resolve_variant(SPEC, 'W05', letter)


class Recipe(unittest.TestCase):
    def test_a_is_the_inserted_part_alone(self):
        ops = ops_of('a')
        self.assertEqual([o['type'] for o in ops], ['app_specific'])
        self.assertEqual((ops[0]['app'], ops[0]['op']), ('solidworks', 'insert_part'))
        params = ops[0]['params']
        self.assertEqual((params['recipe'], params['at'], params['transfer'], params['break_link']), ('P01a', [0, 0, 0], ['solid_bodies'], False))

    def test_b_adds_a_6_by_6_through_all_cut_on_the_top_face(self):
        a, b = ops_of('a'), ops_of('b')
        self.assertEqual(b[0], a[0])
        self.assertEqual([o['type'] for o in b], ['app_specific', 'sketch', 'extrude'])
        self.assertEqual(b[1]['entities'], [{'type': 'rect_center', 'c': [0, 0, 10], 'w': 6, 'h': 6}])
        self.assertEqual(b[1]['on_face'], TOP)
        self.assertEqual((b[2]['op'], b[2]['extent'], b[2]['direction'], b[2]['profile']), ('cut', 'through_all', '-', b[1]['name']))

    def test_c_is_b_with_the_link_broken(self):
        b, c = ops_of('b'), ops_of('c')
        self.assertTrue(c[0]['params']['break_link'])
        self.assertEqual(dict(c[0]['params'], break_link=False), b[0]['params'])
        self.assertEqual(c[1:], b[1:])

    def test_answer_key_is_the_analytic_volume(self):
        self.assertEqual(KEY['W05a'], {'volume': 20 * 30 * 10, 'bbox': BLOCK, 'solids': 1, 'faces': 6})
        for letter in 'bc':
            self.assertEqual(KEY['W05' + letter], {'volume': 20 * 30 * 10 - 6 * 6 * 10, 'bbox': BLOCK, 'solids': 1, 'faces': 10}, letter)
        recipe = next(r for r in SPEC['recipes'] if r['id'] == 'W05')
        for letter in 'abc':
            self.assertEqual(recipe['expect'][letter], KEY['W05' + letter])


class Routes(unittest.TestCase):
    @classmethod
    def setUpClass(cls):
        spec = core.load_spec('solidworks')
        cls.designs = {d['id']: d for d in emit_solidworks._designs(spec)}
        cls.outputs = emit_solidworks.emit(spec)
        cls.scope, _ = runtime(spec)

    def lines(self, design):
        vb = self.outputs['builders/dist/solidworks/FixtureBuilder.bas']
        number = re.search(r'Case (\d+): DesignId = "' + design + '"', vb).group(1)
        body = vb.split('Private Sub Build' + number + '()', 1)[1].split('End Sub', 1)[0]
        return [re.sub(r'^\d+ +', '', line.strip()) for line in body.splitlines()]

    def test_all_three_are_scripted_and_need_p01a(self):
        for letter in 'abc':
            design = self.designs['W05' + letter]
            self.assertTrue(design['scripted'], design.get('why_not'))
            self.assertEqual(self.scope['design_dependencies'](design), ['P01a'])
            self.assertEqual(self.scope['design_dependencies'](design, True), ['P01a'])

    def test_macro_calls(self):
        call = 'Set feature = PartDocument(doc).InsertPart3(currentFolder & "\\" & "P01a.sldprt", swInsertPartImportSolids, CStr(doc.ConfigurationManager.ActiveConfiguration.Name))'
        a, b, c = self.lines('W05a'), self.lines('W05b'), self.lines('W05c')
        self.assertIn(call, a)
        self.assertIn(call, b)
        self.assertIn(call.replace('swInsertPartImportSolids,', 'swInsertPartImportSolids Or swInsertPartBreakLink,'), c)
        self.assertIn('If feature Is Nothing Then Err.Raise 5, , "InsertPart3 returned no feature: " & callInputs', a)
        self.assertFalse([l for l in a if 'FeatureExtrusion3' in l or 'FeatureCut4' in l or 'StartSketch' in l])
        self.assertTrue([l for l in b if 'FeatureCut4' in l])
        self.assertIn('Private Const swInsertPartImportSolids As Long = 1', self.outputs['builders/dist/solidworks/FixtureBuilder.bas'])
        self.assertIn('Private Const swInsertPartBreakLink As Long = 512', self.outputs['builders/dist/solidworks/FixtureBuilder.bas'])

    def test_python_route_has_the_same_call(self):
        py = self.outputs['builders/dist/solidworks/build_solidworks.py']
        self.assertIn("api_interface(self.doc, 'PartDoc').InsertPart3(str(path), options, config)", py)
        self.assertIn('options = swInsertPartImportSolids | (swInsertPartBreakLink if params.get(\'break_link\') else 0)', py)
        self.assertIn('swInsertPartBreakLink = 512', py)

    def test_preflight_refuses_what_is_not_implemented(self):
        base = dict(self.designs['W05a'])
        for change, text in (({'at': [5, 0, 0]}, 'origin'), ({'transfer': ['solid_bodies', 'planes']}, 'Solid bodies'),
                             ({'recipe': 'box'}, 'id of a saved part'), ({'break_link': 'yes'}, 'true or false')):
            op = dict(base['ops'][0], params=dict(base['ops'][0]['params'], **change))
            with self.assertRaisesRegex(self.scope['NotScripted'], text):
                self.scope['preflight'](dict(base, ops=[op]))
        with self.assertRaisesRegex(self.scope['NotScripted'], 'first operation'):
            self.scope['preflight'](dict(base, ops=[self.designs['P01a']['ops'][0]] + base['ops']))


class MockRun(GeneratedSolidWorksTests):
    def setUp(self):
        modules = patch.dict(sys.modules, sw.install_pywin32())
        modules.start()
        self.addCleanup(modules.stop)
        self.scope, self.artifacts = self.fresh_runtime()
        self.scope['DESIGNS'] = [d for d in self.scope['DESIGNS'] if d['id'] in ('P01a', 'W05a', 'W05b', 'W05c')]

    def run_all(self, **flags):
        app = sw.Application('34.4.0')
        for name, value in flags.items():
            setattr(app, name, value)
        sw.prepare_topology(self.scope, app)
        with tempfile.TemporaryDirectory(dir=os.environ['TMPDIR']) as output:
            rows = self.scope['run'](app, output)
        return app, rows

    def test_the_inserted_part_is_the_first_feature_and_the_cut_follows(self):
        app, rows = self.run_all()
        self.assertEqual([(r['id'], r['status']) for r in rows], [('P01a', 'ok'), ('W05a', 'ok'), ('W05b', 'ok'), ('W05c', 'ok')], rows)
        self.assertEqual([r['files'] for r in rows[1:]], [['W05a.sldprt', 'W05a.step'], ['W05b.sldprt', 'W05b.step'], ['W05c.sldprt', 'W05c.step']])
        inserts = [c for c in app.calls if c[0] == 'InsertPart3']
        config = inserts[0][3]
        self.assertTrue(config)
        self.assertEqual(inserts, [('InsertPart3', 'P01a.sldprt', 1, config), ('InsertPart3', 'P01a.sldprt', 1, config), ('InsertPart3', 'P01a.sldprt', 513, config)])
        # Each W05 part starts with the insert and has no extrude boss; only b and c cut.
        windows, current = {}, None
        for call in app.calls:
            if call[0] == 'SaveAs' and call[1].startswith('W05'):
                windows[call[1][:4]] = current
            if call[0] == 'NewDocument':
                current = []
            if current is not None:
                current.append(call[0])
        self.assertEqual(windows['W05a'].count('InsertPart3'), 1)
        self.assertNotIn('FeatureExtrusion3', windows['W05a'] + windows['W05b'] + windows['W05c'])
        self.assertNotIn('FeatureCut4', windows['W05a'])
        for letter in 'bc':
            names = [n for n in windows['W05' + letter] if n in ('InsertPart3', 'FeatureCut4')]
            self.assertEqual(names, ['InsertPart3', 'FeatureCut4'], letter)

    def test_a_refused_insert_is_a_failed_row_that_says_so(self):
        app, rows = self.run_all(insert_part_rejects=True)
        by_id = {r['id']: r for r in rows}
        self.assertEqual(by_id['P01a']['status'], 'ok')
        for letter in 'abc':
            self.assertEqual(by_id['W05' + letter]['status'], 'failed')
            self.assertIn('InsertPart3 returned no feature', by_id['W05' + letter]['error'])

    def test_without_p01a_the_recipe_is_not_built(self):
        self.scope['DESIGNS'] = [d for d in self.scope['DESIGNS'] if d['id'] == 'W05a']
        app, rows = self.run_all()
        self.assertEqual(rows[0]['status'], 'not_scripted', rows)
        self.assertIn('P01a', rows[0]['error'])
        self.assertNotIn('InsertPart3', [c[0] for c in app.calls])


if __name__ == '__main__':
    unittest.main()
