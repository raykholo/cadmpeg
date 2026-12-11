"""CATIA C-family declaration and recording-emitter contracts (no CAD execution)."""
import sys
import unittest
from pathlib import Path
from unittest.mock import patch
sys.path.insert(0, str(Path(__file__).resolve().parents[1]/'gen'))
import core
import emit_catia


class CatiaControlledSaves(unittest.TestCase):
    def setUp(self):
        self.spec = core.load_spec(core.BUILDERS/'spec/recipes/catia.json')
        self.rows = list(core.iter_recipes(self.spec))

    def test_counts_and_expansion(self):
        self.assertEqual(len(self.spec['recipes']), 4)
        self.assertEqual([d['id'] for d in self.rows], ['C01a','C01b','C02a','C02b','C03a','C04a'])
        self.assertEqual(len(emit_catia.designs()), len(list(core.iter_recipes(core.load_spec('inventor'))))+6-2)  # A27a/b are outside CATIA's scope.
        self.assertEqual(self.rows[3]['ops'][:2], self.rows[2]['ops'])
        self.assertEqual([d['expect']['faces'] for d in self.rows], [1,2,6,7,7,14])
        self.assertEqual(self.rows[4]['ops'][1]['op'], 'split_curve')
        self.assertEqual(self.rows[4]['ops'][2]['type'], 'extrude')
        self.assertEqual(sum(self.rows[-1]['expect']['component_volumes']), self.rows[-1]['expect']['volume'])

    def test_recording_emitter(self):
        # CATIA's existing mock seam records generated calls, not COM execution.
        with patch.object(emit_catia, 'designs', return_value=self.rows) as mock:
            source = next(iter(emit_catia.emit().values()))
            mock.assert_called_once_with()
            results = emit_catia.results()
        self.assertEqual([r['id'] for r in results if r['status']=='ok'], ['C02a'])
        for d in self.rows:
            if d['id'] != 'C02a':
                self.assertFalse(d['scripted'])
                self.assertTrue(d['why_not'])
                self.assertIn('WriteResult "'+d['id']+'", "not_scripted"', source)
                self.assertNotIn('Sub Run_'+d['id']+'()', source)
        routine = source.split('Sub Run_C02a()')[1]
        for call in ('factory.CreateLine(0.0, 0.0, 100.0, 0.0)',
                     'ShapeFactory.AddNewPad(sketch, 20)',
                     'CheckBlock doc, 120000', 'CheckFaces doc, 6',
                     'doc.SaveAs output & "\\C02a.CATPart"'):
            self.assertIn(call, routine)
        self.assertLess(routine.index('CheckFaces'), routine.index('doc.SaveAs'))
        self.assertIn('sel.Search "Topology.Face,all"', source)
