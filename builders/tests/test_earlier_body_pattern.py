"""The pattern seed belongs to the first solid, after the second solid exists."""
import math
from pathlib import Path
import sys
import unittest

sys.path.insert(0, str(Path(__file__).resolve().parents[1] / 'gen'))
import core
import emit_fusion


class EarlierBodyPatternTests(unittest.TestCase):
    def test_history_and_analytic_geometry(self):
        for app in ('inventor', 'solidworks', 'onshape'):
            spec = core.load_spec(app)
            ops = core.resolve_variant(spec, 'P18', 'a')
            self.assertEqual([o['op'] for o in ops if o['type'] == 'extrude'],
                             ['new', 'new', 'cut'])
            self.assertEqual(ops[5]['name'], ops[6]['feature'])
            self.assertEqual(ops[6]['dir1'], dict(axis='X', count=3, spacing=10))
            row = next(r for r in core.iter_recipes(spec) if r['id'] == 'P18a')
            self.assertAlmostEqual(row['expect']['volume'], 13000 - 60 * math.pi, places=2)
            self.assertEqual(row['expect']['bbox'], [[0, 0, 0], [90, 40, 10]])

    def test_fusion_uses_common_recipe(self):
        row = next(r for r in emit_fusion._rows(core.load_spec('fusion')) if r['id'] == 'P18a')
        self.assertTrue(row['scripted'])
        self.assertEqual(row['ops'][-1]['feature'], 'seed_cut')

    def test_solidedge_reports_targeting_gap(self):
        row = next(r for r in core.iter_recipes(core.load_spec('solidedge')) if r['id'] == 'P18a')
        self.assertFalse(row['scripted'])
        # The reason names the unverified API member and refuses rather than building unchecked.
        self.assertIn('TargetDesignBodyOption', row['why_not'])
        self.assertIn('earlier body', row['why_not'])
        self.assertIn('refused', row['why_not'])
