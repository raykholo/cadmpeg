"""Round 23: the field run of 2026.11.25.1 on SolidWorks 2026 (f15sim): 143 recipes ok, 5 failed (A20a-c, A24a-b).

A20 MIRROR (a, b, c). The zero-length ReDim of round 22 is gone and MirrorComponents3 now runs, but every form made nothing: "returned an array
(UBound -1, 0 object(s)); no new component; last feature MateGroup", and form 4 "the plane feature gave no IRefPlane". The mirror plane was taken
as the NEWEST feature after InsertRefPlane, and in an assembly that is the Mates folder (MateGroup): the reference plane goes above it. The same
run built A21c, whose pattern axis (a 3D sketch line, InsertAxis2) is also taken as the newest feature, so an axis goes below the Mates folder.
The mock now models both; the builder takes the newest RefPlane instead.
"""
import unittest
from unittest.mock import patch

from builders.mock import solidworks_com as sw
from builders.tests.test_solidworks_round19b_asm import Round19bBase
from builders.tests.test_solidworks_round21_sm2021 import vba_body


class MirrorPlaneIsTheNewPlane(Round19bBase):
    def test_every_mirror_builds_on_the_new_reference_plane(self):
        rows, app, entries = self.build_asm(('A20a', 'A20b', 'A20c'))
        for design_id in ('A20a', 'A20b', 'A20c'):
            self.assertEqual(rows[design_id]['status'], 'ok', rows[design_id])
            lines = [t for t in self.options(entries, design_id) if t.startswith('reference plane ')]
            self.assertEqual(len(lines), 1, lines)
            self.assertRegex(lines[0], r'^reference plane \d+ mm from (YZ|XZ): RefPlane\d+ \(RefPlane\)$')

    def test_the_newest_feature_as_the_plane_fails_as_in_the_field(self):
        # The builder as it was: the newest feature after InsertRefPlane, which in an assembly is the Mates folder.
        with patch.dict(self.scope, {'newest_of_type': lambda doc, wanted: self.scope['newest_feature'](doc)}):
            rows, app, entries = self.build_asm(('A20a',))
        self.assertEqual(rows['A20a']['status'], 'failed', rows['A20a'])
        self.assertIn('MirrorComponents3 made no component in any of its forms', rows['A20a']['error'])
        self.assertIn('last feature MateGroup', rows['A20a']['error'])
        self.assertRegex(self.options(entries, 'A20a')[0], r'^reference plane 20 mm from YZ: MateGroup\d+ \(MateGroup\)$')
        self.assertIn('the plane feature gave no IRefPlane', self.options(entries, 'A20a')[-1])

    def test_the_mock_keeps_a_new_plane_above_the_mates_folder_and_a_new_axis_below_it(self):
        app = sw.Application()
        doc = app.NewDocument('assembly', 0, 0.0, 0.0)
        doc.mate_box['assembly'] = True
        plane = sw.Feature(app, 'RefPlane')
        doc.latest = plane
        self.assertEqual(doc.FeatureByPositionReverse(0).GetTypeName2(), 'MateGroup')
        self.assertIs(doc.FeatureByPositionReverse(1), plane)
        axis = sw.Feature(app, 'RefAxis')
        doc.latest = axis
        self.assertIs(doc.FeatureByPositionReverse(0), axis)

    def test_the_macro_takes_the_newest_refplane_and_logs_it(self):
        macro = self.artifacts['builders/dist/solidworks/FixtureBuilder.bas']
        body = vba_body(macro, 'Function ReferencePlaneAt(')
        self.assertIn('Set feature = NewestOfType("RefPlane")', body)
        self.assertNotIn('NewestFeature()', body)
        self.assertIn('NoteOption "reference plane "', body)
        newest = vba_body(macro, 'Function NewestOfType(')
        self.assertIn('If feature.GetTypeName2() = wanted Then Set NewestOfType = feature', newest)


if __name__ == '__main__':
    unittest.main()
