"""Area/centroid selection must choose one region, independent of profile order."""
import json
from pathlib import Path
import sys
import textwrap
import types
import unittest

sys.path.insert(0, str(Path(__file__).resolve().parents[1] / 'gen'))
import emit_fusion


class TouchingRevolveTests(unittest.TestCase):
    def select(self, regions):
        # Execute the emitted selection block against geometric property records.
        source = emit_fusion.GEOMETRY
        start = source.index('            sketch = sketches[-1]', source.index("elif kind == 'Revolve':"))
        end = source.index('            inp = root.features.revolveFeatures.createInput', start)
        class Point:
            def __init__(self, xyz):
                self.xyz = xyz
            def distanceTo(self, other):
                return sum((a-b)**2 for a,b in zip(self.xyz, other.xyz))**0.5
        def profile(area, center):
            props = types.SimpleNamespace(area=area/100, centroid=Point([v/10 for v in center]))
            return types.SimpleNamespace(areaProperties=lambda accuracy: props)
        profiles = [profile(*r) for r in regions]
        sketch = types.SimpleNamespace(profiles=profiles, sketchToModelSpace=lambda p:p)
        env = dict(sketches=[sketch], spec={'profile':{'area':400,'centroid':[25,0,20]}},
                   fusion=types.SimpleNamespace(CalculationAccuracy=types.SimpleNamespace(HighCalculationAccuracy=1)),
                   P=lambda xyz:Point([v/10 for v in xyz]))
        exec(textwrap.dedent(source[start:end]), env)
        return profiles.index(env['profile'])

    def test_correct_region_with_distractors_and_reversed_order(self):
        regions = [(120,[33,0,20]), (520,[26.8461538,0,20]), (400,[25,0,20]),
                   (400,[24,0,20])]
        self.assertEqual(self.select(regions), 2)
        self.assertEqual(self.select(regions[::-1]), 1)

    def test_missing_and_duplicate_matches_fail(self):
        for regions in ([(120,[33,0,20])], [(400,[25,0,20])]*2):
            with self.assertRaisesRegex(RuntimeError, 'not unique'):
                self.select(regions)

    def test_recipe_is_scripted(self):
        spec = json.loads((Path(__file__).resolve().parents[1] / 'spec/recipes/fusion.json').read_text())
        row = next(r for r in emit_fusion._recipes(spec) if r['id'] == 'F48a')
        self.assertTrue(row['scripted'])
        self.assertIsNone(emit_fusion._refusal(row['ops']))


if __name__ == '__main__':
    unittest.main()
