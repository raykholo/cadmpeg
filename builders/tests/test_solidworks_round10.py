"""Round 10: the side of a hem is judged by where the hem's material lies against the flange, not by the +Y extreme.

Field (SolidWorks 2026, builder 2026.11.22.7): S04a (folded toward -Y) and S04f (toward +Y) saved the same bbox, volume and centre of
mass, and the probe kept reverse-false for both. Run with TMPDIR set to a scratch directory; no CAD or pywin32 needed. The mock's hem
model (builders/mock/solidworks_com.py, InsertSheetMetalHem2) puts the hem on the +Y or -Y face of the flange by Reverse and by the
edge picked; it is a model of the numbers seen, not a kernel.
"""
import unittest

from builders.mock import solidworks_com as sw

from builders.tests.test_solidworks_round4 import Round4Base
from builders.tests.test_solidworks_vba_lint import bare_references

HEM_NAMES = ['reverse-false', 'reverse-true', 'edge-other-face-reverse-false', 'edge-other-face-reverse-true']
GEOMETRY = {d: dict(volume=16970.8, bbox=[[0, 0, 0], [100, 60, 20]]) for d in ('S04a', 'S04f')}


def flange_top_edges(app):
    """The flange's free edge at its outer face (y = 60) and at its inner face (y = 58), at the measured top z = 20."""
    for y in (.06, .058):
        app.bodies[0].edges.append(sw.Edge(app, (.05, y, .02), (1, 0, 0)))


class HemSideTests(Round4Base):
    def hems(self, ids=('S04a', 'S04f'), **flags):
        return self.build(ids, '34.4.0', geometry=GEOMETRY, setup=flange_top_edges, **flags)

    def test_the_right_candidate_is_kept_for_each_direction(self):
        rows, app, entries = self.hems()
        # Reverse False on the recipe edge lies toward +Y: right for S04f, wrong for S04a. Reverse True is the other way round.
        self.assertEqual([p['ok'] for p in rows['S04a']['probes']], [False, True, True, False])
        self.assertEqual(rows['S04a']['probe_kept'], 'reverse-true')
        self.assertEqual([p['ok'] for p in rows['S04f']['probes']], [True, False, False, True])
        self.assertEqual(rows['S04f']['probe_kept'], 'reverse-false')
        for design_id in ('S04a', 'S04f'):
            self.assertEqual(rows[design_id]['status'], 'ok', rows[design_id])

    def test_a_wrong_side_candidate_fails_with_both_centres_of_mass(self):
        rows, app, entries = self.hems(('S04a',))
        error = rows['S04a']['probes'][0]['error']
        self.assertIn('hem folded to the wrong side of the flange', error)
        self.assertIn('COM (50.0000, 36.7000, 3.3000) -> (50.0000, ', error)
        self.assertIn('added material centroid Y=62.0000 vs flange mid-plane 59.0000', error)

    def test_the_probe_note_carries_the_com_numbers_and_the_extreme(self):
        rows, app, entries = self.hems(('S04f',))
        note = rows['S04f']['probes'][0]['note']
        self.assertIn('Y+ extreme 60.0000 -> 65.0000 mm, recipe direction +Y; COM (50.0000, 36.7000, 3.3000) -> (', note)
        self.assertIn('added volume 970.8000 mm3', note)
        self.assertIn('added material centroid Y=62.0000 vs flange mid-plane 59.0000', note)
        log = [e['Err.Description'] for e in entries if e['recipe'] == 'S04f' and e['step'] == 'option' and e['Err.Description'].startswith('hem side: ')]
        self.assertEqual(len(log), 4)

    def test_the_trap_the_whole_body_centre_and_the_extreme_are_identical_for_both_sides(self):
        # Reproduces the field: whichever side the hem folds, the body's own centre of mass moves toward +Y and the +Y extreme can rise
        # (hem_grows_both_ways), so neither can tell S04a from S04f. Only the added material's centroid does.
        rows, app, entries = self.hems(hem_grows_both_ways=True)
        for design_id, kept in (('S04a', 'reverse-true'), ('S04f', 'reverse-false')):
            self.assertEqual(rows[design_id]['probe_kept'], kept)
            lines = [e['Err.Description'] for e in entries if e['recipe'] == design_id and e['Err.Description'].startswith('hem side: ')]
            self.assertEqual(len(lines), 4)
            for line in lines:
                self.assertIn('Y+ extreme 60.0000 -> 65.0000', line)
                before, after = line.split('COM (')[1].split(') mm,')[0].split(') -> (')
                self.assertGreater(float(after.split(',')[1]), float(before.split(',')[1]))

    def test_a_hem_that_always_folds_the_wrong_way_fails_every_candidate(self):
        rows, app, entries = self.hems(('S04a',), hem_side_flipped=True)
        # Flipped model: S04a's right candidates become the wrong ones and vice versa, so the kept one is still a passing one.
        self.assertEqual([p['ok'] for p in rows['S04a']['probes']], [True, False, False, True])

    def test_a_hem_that_adds_nothing_is_not_a_side(self):
        verdict = self.scope['hem_side_verdict']
        ok, text = verdict(1, 1, 60.0, 2.0, 16000.0, 16000.0, (50, 36.7, 3.3), (50, 36.7, 3.3))
        self.assertFalse(ok)
        self.assertIn('added no material', text)
        # the same added material, 970.8 mm3 centred at Y=62: right for +, wrong for -
        before, after = (50, 36.7, 3.3), (50, (16000 * 36.7 + 970.8 * 62) / 16970.8, 3.3)
        self.assertTrue(verdict(1, 1, 60.0, 2.0, 16000.0, 16970.8, before, after)[0])
        self.assertFalse(verdict(1, -1, 60.0, 2.0, 16000.0, 16970.8, before, after)[0])

    def test_the_macro_measures_the_centre_and_compares_the_added_material(self):
        macro = self.artifacts['builders/dist/solidworks/FixtureBuilder.bas']
        for text in ('Private Function MeasuredCenter() As Variant', 'comBefore = MeasuredCenter()', 'comAfter = MeasuredCenter()',
                     'Hem folded to the wrong side of the flange', 'vs flange mid-plane', 'If delta * hemSide <= 0.001'):
            self.assertIn(text, macro)
        self.assertNotIn('Hem requested toward + the axis did not raise', macro)
        self.assertEqual(bare_references(macro), [])


if __name__ == '__main__':
    unittest.main()
