"""The native Inventor Thread feature must never stand in for modeled threads."""
import json
import unittest
import test_inventor as base


class ThreadLayouts(unittest.TestCase):
    def test_cosmetic_threads_and_modeled_skip(self):
        spec = json.loads(base.REAL.read_text())
        module = base.generated(spec)
        rows = {r['id']: r for r in module.DESIGNS}
        for letter, internal, family, designation, fit in (
                ('a', False, 'ANSI Unified Screw Threads', '1/4-20 UNC', '2A'),
                ('c', True, 'ISO Metric profile', 'M6x1', '6H')):
            app, result = base.InventorContractTests().execute(module, rows['P17' + letter])
            self.assertEqual(result['status'], 'ok', result)
            self.assertIn(('ThreadFeatures.CreateStandardThreadInfo', internal, True,
                           family, designation, fit), app.calls)
            self.assertTrue(any(c[0] == 'ThreadFeatures.Add' for c in app.calls))
        self.assertFalse(rows['P17b']['scripted'])
        self.assertIn('cosmetic', rows['P17b']['why_not'])
