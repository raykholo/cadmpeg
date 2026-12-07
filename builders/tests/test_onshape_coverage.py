"""Generator-derived coverage and negative read-back checks."""
import json
import unittest
from test_onshape import ROOT, SPEC, designs, runtime


class CoverageTest(unittest.TestCase):
    def test_distribution_tracks_generator(self):
        rows = designs(SPEC)
        self.assertEqual(runtime.DESIGNS, rows)
        capability = json.loads((ROOT / 'dist/onshape/capability.json').read_text())
        expected = {r['id'] for r in rows if not r.get('not_scripted')}
        actual = {k for k, v in capability.items() if v.get('scripted')}
        self.assertEqual(actual, expected)
        self.assertEqual(len(actual), len(expected))

    def test_explicit_topology_and_sizes_raise_on_mismatch(self):
        for row in designs(SPEC):
            expect = row['expect']
            for key in ('solids', 'faces', 'size'):
                if key not in expect:
                    continue
                with self.subTest(recipe=row['id'], field=key):
                    lo, hi = expect.get('bbox', ([0, 0, 0], expect.get('size')))
                    measured = dict(volume=expect.get('volume'), min=lo, max=hi)
                    measured.update({k: expect[k] for k in ('solids', 'faces') if k in expect})
                    runtime.check_expect(expect, measured)
                    if key == 'size':
                        bad = dict(expect, size=[v + 1 for v in expect[key]])
                    else:
                        bad = dict(expect, **{key: expect[key] + 1})
                    with self.assertRaises(RuntimeError):
                        runtime.check_expect(bad, measured)
