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

    def test_numbered_inch_and_parameter_length(self):
        module = base.generated(json.loads(base.REAL.read_text()))
        rows = {r['id']: r for r in module.DESIGNS}
        self.assertFalse(rows['P17d']['scripted'])
        self.assertIn('cosmetic', rows['P17d']['why_not'])
        for letter in 'ef':
            app, result = base.InventorContractTests().execute(module, rows['P17' + letter])
            self.assertEqual(result['status'], 'ok', result)
            if letter == 'e':
                # Inventor's thread table has '10-32 UNF' (no '#'); '#10-32 UNF' fails Add with E_FAIL on Inventor 2016.
                self.assertIn(('ThreadFeatures.CreateStandardThreadInfo', False, True,
                               'ANSI Unified Screw Threads', '10-32 UNF', '2A'), app.calls)
            else:
                call = next(c for c in app.calls if c[0] == 'ThreadFeatures.Add')
                self.assertEqual(call[-2], 'thread_len')
                self.assertTrue(any(c[0] == 'UserParameters.AddByExpression' and c[1:] == ('thread_len', '8 mm', 'mm') for c in app.calls))

    def test_ilogic_rule_drops_the_number_sign(self):
        rule = (base.DIST / 'build_inventor.vb').read_text(encoding='utf-8') if hasattr(base, 'DIST') else None
        if rule is None:
            from pathlib import Path
            rule = (Path(__file__).resolve().parents[1] / 'dist' / 'inventor' / 'build_inventor.vb').read_text(encoding='utf-8')
        self.assertIn('CStr(thread_spec("designation")).TrimStart("#"c)', rule)

