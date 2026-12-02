"""Analytic checks for the two reference frames in the F43 archive."""
import itertools
import json
from pathlib import Path
import unittest

ROOT = Path(__file__).resolve().parents[2]


class NestedArchiveTests(unittest.TestCase):
    def test_composed_placement_and_bounds(self):
        spec = json.loads((ROOT / 'builders/spec/recipes/fusion.json').read_text())
        recipe = next(r for r in spec['recipes'] if r['id'] == 'F43')
        self.assertFalse(recipe['scripted'])
        self.assertIn('createFusionArchiveExportOptions', recipe['why_not'])
        ops = recipe['variants']['a']['ops']
        inner = ops[0]['params']['ops'][0]['place']
        outer = ops[1]['place']
        self.assertTrue(inner['linked'] and outer['linked'])
        self.assertEqual(inner['turn'], [['Z', 90]])
        self.assertEqual(outer['turn'], [['X', 90]])

        def world(p):
            # Right-handed quarter turns: Rz first, then Rx in the parent.
            x, y, z = p
            q = [-y + inner['at'][0], x + inner['at'][1], z + inner['at'][2]]
            return [q[0] + outer['at'][0], -q[2] + outer['at'][1], q[1] + outer['at'][2]]

        expected = json.loads((ROOT / 'expect.json').read_text())
        assembly = expected['files']['F43a']['placement']
        self.assertEqual(world([0, 0, 0]), assembly['instances'][0]['t'])
        origin = world([0, 0, 0])
        columns = [[world(axis)[i] - origin[i] for i in range(3)]
                   for axis in ([1, 0, 0], [0, 1, 0], [0, 0, 1])]
        self.assertEqual([list(row) for row in zip(*columns)], assembly['instances'][0]['R'])
        corners = [world(p) for p in itertools.product((-10, 10), (-15, 15), (0, 10))]
        bounds = [[f(p[i] for p in corners) for i in range(3)] for f in (min, max)]
        self.assertEqual(bounds, assembly['bbox'])
        self.assertEqual(bounds, expected['files']['F43a']['bbox'])
        self.assertEqual(recipe['expect']['a'], expected['files']['F43a'])
        self.assertEqual(expected['files']['F43a']['volume'], 20 * 30 * 10)
        self.assertEqual(expected['files']['F43a']['faces'], 6)
