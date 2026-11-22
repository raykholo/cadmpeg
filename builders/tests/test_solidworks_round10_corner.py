"""Round 10: corner-relief recipes S03a-f/S05a (field, SolidWorks 2026 / 34.4.0, builder 2026.11.22.7).

Two field findings: the several-edge flange came out one sheet thickness too tall (22 mm for 20) in every probe candidate, and a corner object
keeps only the one slot dimension its relief type uses (round SlotWidth, square SlotLength, tear none). The mock reproduces both
(multi_edge_flange_exact=False is the field behaviour); run with TMPDIR set, no CAD needed.
"""
import re

from builders.tests.test_solidworks_round4 import Round4Base

CORNERS = ('S03a', 'S03b', 'S03c', 'S03d', 'S03e', 'S03f', 'S05a')
NAMES = ['length-less-thickness', 'profile-less-thickness', 'offset-less-thickness', 'unchanged-length']


class FlangeLengthTests(Round4Base):
    def test_candidates_in_order_with_the_corrected_length_first(self):
        design = next(d for d in self.designs if d['id'] == 'S03a')
        self.assertEqual(self.scope['probe_candidates'](design), NAMES)

    def test_lengths_per_candidate(self):
        lengths = self.scope['multi_edge_lengths']
        self.assertEqual([lengths(n, 20.0, 2.0) for n in NAMES], [(18.0, 18.0), (18.0, 20.0), (20.0, 18.0), (20.0, 20.0)])
        self.assertEqual(lengths('', 20.0, 2.0), (18.0, 18.0))

    def test_the_old_reference_is_two_mm_too_tall_and_fails_the_expect_check(self):
        rows, app, entries = self.build(('S03a',), '34.4.0', multi_edge_flange_exact=False)
        row = rows['S03a']
        self.assertEqual(row['status'], 'ok', row)
        by_name = {p['name']: p for p in row['probes']}
        self.assertTrue(by_name['length-less-thickness']['ok'])
        self.assertTrue(by_name['offset-less-thickness']['ok'])
        for name in ('profile-less-thickness', 'unchanged-length'):
            self.assertFalse(by_name[name]['ok'], name)
            self.assertIn('bbox max Z 22', by_name[name]['error'])
        self.assertEqual(row['probe_kept'], 'length-less-thickness')

    def test_offset_distance_and_profile_height_are_reduced_by_the_thickness_in_candidate_one(self):
        rows, app, entries = self.build(('S03a',), '34.4.0', multi_edge_flange_exact=False)
        offsets = [dict(c[2])['OffsetDistance'] for c in app.calls if c[0] == 'CreateFeature' and c[1] == 'EdgeFlangeFeatureData']
        self.assertEqual([round(v, 6) for v in offsets], [0.018, 0.02, 0.018, 0.02])

    def test_every_corner_recipe_passes_with_the_field_behaviour(self):
        rows, app, entries = self.build(CORNERS, '34.4.0', multi_edge_flange_exact=False)
        for design_id in CORNERS:
            self.assertEqual(rows[design_id]['status'], 'ok', rows[design_id])
            self.assertEqual(rows[design_id]['probe_kept'], NAMES[0], design_id)

    def test_a_single_edge_flange_is_unchanged(self):
        rows, app, entries = self.build(('S02a',), '34.4.0', multi_edge_flange_exact=False)
        self.assertEqual(rows['S02a']['status'], 'ok')


class SlotDimensionTests(Round4Base):
    def puts(self, app):
        return [(m, a[0]) for o, m, a, access in app.dispatch_calls if access == 'put' and o == 'ISMCornerReliefData' and m.startswith('Slot')]

    def test_each_relief_type_sets_only_its_own_dimension(self):
        for design_id, member in (('S03a', 'SlotWidth'), ('S03b', 'SlotLength')):
            rows, app, entries = self.build((design_id,), '34.4.0')
            self.assertEqual(set(m for m, v in self.puts(app)), {member}, design_id)
        rows, app, entries = self.build(('S03c',), '34.4.0')
        self.assertEqual(self.puts(app), [])

    def test_the_mock_keeps_one_of_two_like_the_field(self):
        from builders.mock import solidworks_com as sw
        app = sw.Application('34.4.0')
        round_corner, square_corner = sw.SMCornerReliefData(app, 0, 0), sw.SMCornerReliefData(app, 1, 1)
        for corner in (round_corner, square_corner):
            corner.SlotLength = corner.SlotWidth = 0.004
        self.assertEqual((round_corner.SlotLength, round_corner.SlotWidth), (0.0, 0.004))
        self.assertEqual((square_corner.SlotLength, square_corner.SlotWidth), (0.004, 0.0))

    def test_the_old_both_dimensions_check_would_have_failed_the_round_relief(self):
        # A read-back of both members (round 9) sees SlotLength=0; the check now reads only the kept one and passes.
        rows, app, entries = self.build(('S03a', 'S03b', 'S03c', 'S05a'), '34.4.0')
        for design_id in ('S03a', 'S03b', 'S03c', 'S05a'):
            self.assertEqual(rows[design_id]['status'], 'ok', rows[design_id])


class MacroTests(Round4Base):
    def test_the_macro_mirrors_the_twin(self):
        macro = self.artifacts['builders/dist/solidworks/FixtureBuilder.bas']
        body = macro.split('Private Function CornerReliefFeature(', 1)[1].split('End Function', 1)[0]
        self.assertNotIn('cornerData.GetCornerAtIndex(', body)
        self.assertIn('If reliefType = swCornerCircularRelief Then cornerItem.SlotWidth = sizeValue', body)
        self.assertIn('If reliefType = swCornerSquareRelief Then cornerItem.SlotLength = sizeValue', body)
        check = macro.split('Private Sub CheckCornerSize(', 1)[1].split('End Sub', 1)[0]
        self.assertIn('kept = cornerItem.SlotWidth', check)
        self.assertIn('kept = cornerItem.SlotLength', check)
        length = macro.split('Private Function MultiEdgeLength(', 1)[1].split('End Function', 1)[0]
        for name in NAMES[:3]:
            self.assertIn('"%s"' % name, length)
        build = macro.split('Private Sub Build%d()' % [d['id'] for d in self.designs].index('S03a'), 1)[1].split('End Sub', 1)[0]
        self.assertEqual(len(re.findall(r'MultiEdgeLength\(0\.02#, 0\.002#, False\)', build)), 2)
        self.assertIn('MultiEdgeLength(0.02#, 0.002#, True)', build)
