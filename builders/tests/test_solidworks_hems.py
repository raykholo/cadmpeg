"""S04d (teardrop) and S04e (rolled) hems stay NotScripted with a reason that says exactly why; the single hems still build."""
import unittest

from builders.gen import emit_solidworks as sw

from builders.tests.test_solidworks_round4 import Round4Base


class HemScope(Round4Base):
    def reason(self, design_id):
        return next(d['why_not'] for d in self.designs if d['id'] == design_id)

    def test_teardrop_and_rolled_are_not_scripted_with_the_precise_reason(self):
        for design_id, kind in (('S04d', 'teardrop'), ('S04e', 'rolled')):
            reason = self.reason(design_id)
            with self.subTest(design=design_id):
                self.assertTrue(reason.startswith('sheetmetal hem ' + kind))
                for text in ('swHemTypeTearDrop = 2', 'swHemTypeRolled = 3', 'DAngle', 'DRad', 'explicit numbers',
                             'no member returns the angle and radius the PropertyManager proposes', 'has no Initialize', 'not guessed'):
                    self.assertIn(text, reason)

    def test_the_rows_are_not_scripted_and_the_single_hems_build(self):
        rows, app, entries = self.build(('S01a', 'S02a', 'S04a', 'S04b', 'S04d', 'S04e'))
        for design_id in ('S04a', 'S04b'):
            self.assertEqual(rows[design_id]['status'], 'ok', rows[design_id])
        for design_id in ('S04d', 'S04e'):
            self.assertEqual(rows[design_id]['status'], 'not_scripted')
            self.assertEqual(rows[design_id]['files'], [])

    def test_the_macro_carries_the_reason_and_no_guessed_hem_call(self):
        macro = self.artifacts['builders/dist/solidworks/FixtureBuilder.bas']
        for design_id in ('S04d', 'S04e'):
            self.assertIn('Unsupported = %s' % sw._vb(self.reason(design_id)), macro)       # 2026.11.27.2: long text in joined pieces
        self.assertNotIn('swHemTypeTearDrop', macro.split('Private Function HemFeature')[1].split('End Function')[0])

    def test_the_guide_keeps_the_by_hand_steps(self):
        from pathlib import Path
        guide = (Path(__file__).resolve().parents[1] / 'docs' / 'solidworks.md').read_text(encoding='utf-8')
        self.assertIn('## Making S04d and S04e by hand', guide)
        self.assertIn('nothing in the API returns the angle and radius', guide)


if __name__ == '__main__':
    unittest.main()
