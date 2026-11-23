"""Every Fixture Builder publishes a capability.json whose counts match coverage.json (the idle alarm reads it)."""
import json
import sys
import unittest
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parents[1] / 'gen'))
import core  # noqa: E402

DIST = Path(__file__).resolve().parents[1] / 'dist'
COVERAGE = json.loads((DIST / 'coverage.json').read_text(encoding='utf-8'))


def _table(app):
    return json.loads((DIST / app / 'capability.json').read_text(encoding='utf-8'))


class CapabilityMatchesCoverage(unittest.TestCase):
    pass


def _make(app):
    def test(self):
        table = _table(app)
        scripted = sum(1 for row in table.values() if row['scripted'])
        self.assertEqual(len(table), COVERAGE[app]['designs'])
        self.assertEqual(scripted, COVERAGE[app]['scripted'])
        self.assertEqual(len(table) - scripted, COVERAGE[app]['not_yet'])
        for did, row in table.items():
            self.assertIsInstance(row['scripted'], bool, did)
            if not row['scripted']:
                self.assertTrue(row['why_not'].strip(), did + ': a recipe the builder cannot script says why')
            if 'min_version' in row:
                self.assertIsInstance(row['min_version'], int, did)
                self.assertGreaterEqual(row['min_version'], 2016, did)
    return test


for _app in core.APPS:
    setattr(CapabilityMatchesCoverage, 'test_' + _app, _make(_app))


class VersionGates(unittest.TestCase):
    def test_inventor_model_states_and_flange_widths(self):
        table = _table('inventor')
        gated = {k: v['min_version'] for k, v in table.items() if 'min_version' in v}
        self.assertEqual(gated.get('A08a'), 2022)
        self.assertEqual(gated.get('S02f'), 2025)
        self.assertTrue(set(gated.values()) <= {2022, 2025})

    def test_solidworks_corner_relief_needs_2022(self):
        gated = {k: v['min_version'] for k, v in _table('solidworks').items() if 'min_version' in v}
        self.assertTrue(gated)
        self.assertEqual(set(gated.values()), {2022})

    def test_freecad_list_is_still_served_in_the_same_shape(self):
        table = _table('freecad')
        self.assertTrue(table)
        self.assertTrue(all(set(row) >= {'scripted', 'why_not'} for row in table.values()))


if __name__ == '__main__':
    unittest.main()
