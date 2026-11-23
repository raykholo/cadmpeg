import json
import re
import sys
import unittest
from pathlib import Path

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT / 'gen'))
sys.path.insert(0, str(ROOT / 'mock'))

import alibre_com  # noqa: E402
import core  # noqa: E402
import emit_alibre  # noqa: E402

SPEC = core.load_spec('alibre')
SCRIPT = (ROOT / 'dist' / 'alibre' / 'build_alibre.ps1').read_text(encoding='utf-8')
DESIGNS = {d['id']: d for d in emit_alibre.designs(SPEC)}
SCRIPTED = [i for i, d in DESIGNS.items() if 'not_scripted' not in d]


class AlibreBuilderTest(unittest.TestCase):
    def test_committed_script_is_what_the_emitter_makes(self):
        self.assertEqual(SCRIPT, emit_alibre.emit(SPEC)['builders/dist/alibre/build_alibre.ps1'])

    def test_every_design_is_scripted_or_has_a_reason(self):
        self.assertEqual(len(DESIGNS), 97)
        for i, d in DESIGNS.items():
            if 'not_scripted' in d:
                self.assertGreater(len(d['not_scripted']), 40, i)
        self.assertEqual(SCRIPTED, ['P01a', 'P01b', 'P02a', 'P02b', 'P03a', 'P04a', 'P04b', 'P04c', 'P05a', 'P05b', 'P05c',
                                    'P13a', 'P13b', 'P16a'])

    def test_a09_is_left_out_with_the_booklets_reason_and_no_inventor_only_recipes(self):
        self.assertIn('no plain equivalent to a named view representation', DESIGNS['A09a']['not_scripted'])
        self.assertFalse([i for i in DESIGNS if i[0] in 'XED'])

    def test_every_call_in_the_script_has_the_real_signature(self):
        counts = alibre_com.argument_counts(SCRIPT)
        for name, n in alibre_com.SIGNATURES.items():
            self.assertEqual(counts.get(name), {n}, name)

    def test_every_scripted_plan_uses_known_members_that_the_script_calls(self):
        for i in SCRIPTED:
            for call in alibre_com.plan(DESIGNS[i]):
                self.assertIn(call, alibre_com.SIGNATURES, i)
                self.assertIn('.' + call + '(', SCRIPT, i)

    def test_answer_keys_travel_with_the_designs(self):
        self.assertEqual(DESIGNS['P01a']['expect']['volume'], 6000)
        self.assertEqual(DESIGNS['P02a']['expect']['bbox'], [[-30, -30, 0], [30, 30, 40]])

    def test_script_never_attaches_to_a_running_alibre(self):
        for forbidden in ('GetActiveObject', 'Stop-Process', 'CloseMainWindow', 'taskkill', '.Quit('):
            self.assertNotIn(forbidden, SCRIPT)
        self.assertIn('AlibreX.AutomationHook', SCRIPT)
        self.assertIn('not touched', SCRIPT)

    def test_only_documents_it_made_are_closed(self):
        self.assertEqual(SCRIPT.count('.Close($false)'), 1)
        self.assertIn('$ses = $Root.CreateEmptyPart', SCRIPT)

    def test_no_personal_data_is_written(self):
        self.assertIn("DesignProperties.Number = ''", SCRIPT)
        self.assertIsNone(re.search(r'COMPUTERNAME|USERPROFILE', SCRIPT.upper()))

    def test_coverage_mock_runs_every_design_in_order(self):
        rows = alibre_com.run([dict(d, expect={}) for d in DESIGNS.values()], alibre_com.Application(), '.')
        self.assertEqual([r['id'] for r in rows], list(DESIGNS))
        self.assertEqual([r['id'] for r in rows if r['status'] == 'ok'], SCRIPTED)

    def test_version_rules(self):
        emit_alibre.check_version_date()
        with self.assertRaises(ValueError):
            emit_alibre.check_version_date('2999.01.01.1')


if __name__ == '__main__':
    unittest.main()
