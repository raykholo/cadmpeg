"""Round 18: SolidWorks before 2026. a volunteer's SolidWorks 2023 run (revision 31.5.0, builder 2026.11.24.1) built 17 parts and failed 67:
70 CreateCornerRectangle calls got coordinates(m)=0,0,0,0,0,0 and 31 CreateCircleByRadius calls got (0,0,0)-based circles, all on
sketches off the XY plane. That is the revision 34.4.0 defect (IMathPoint.MultiplyTransform returns zeros), whose recovery ran only
on revision 34+. The 2026 mitigations (point recovery, AddToDB, selection fallbacks, two-distance chamfer slots, the
no-feature check) now run on every revision, and the coordinate log is locale-independent (a volunteer's log printed -0,01,0,0,0,001)."""
from builders.tests.test_solidworks_round4 import Round4Base

# P01 and P03 built on 2023; P02 (revolve on XZ), P05 (chamfers), P06 (shell) and P09 (face sketch) failed.
OFF_XY = ('P02a', 'P02b', 'P05e', 'P05f', 'P06a', 'P09a')


class Pre2026Revisions(Round4Base):
    def test_zero_math_points_recover_on_2021_2023_and_2024(self):
        for revision in ('29.5.0', '31.5.0', '32.1.0'):
            with self.subTest(revision=revision):
                rows, app, entries = self.build(OFF_XY, revision, zero_math_points=True)
                for identity in OFF_XY:
                    self.assertEqual(rows[identity]['status'], 'ok', (identity, rows[identity].get('error')))
                self.assertIn('arraydata-copy-always', rows['P02a']['mitigations'])
                self.assertTrue(any('localpoint-' in e['Err.Description'] for e in entries), 'no LocalPoint recovery logged')

    def test_the_macro_has_no_2026_only_gate_left(self):
        macro = self.artifacts['builders/dist/solidworks/FixtureBuilder.bas']
        self.assertNotIn('swMajor >= 34', macro)
        self.assertNotIn('swMajor < 34', macro)
        # The only remaining revision gate is the several-edge flange (SolidWorks 2022, revision 30).
        self.assertIn('If swMajor < 30 Then Err.Raise', macro)

    def test_logged_coordinates_use_a_point_whatever_the_locale(self):
        macro = self.artifacts['builders/dist/solidworks/FixtureBuilder.bas']
        self.assertNotIn('"coordinates(m)=" & CStr(', macro)
        self.assertNotIn('point(m)=" & CStr(', macro)
        self.assertIn('callInputs = "coordinates(m)=" & NumberList(Array(', macro)

    def test_wrong_but_not_zero_points_are_corrected_by_the_matrix_on_2023(self):
        # a volunteer's W01f: the circle centre came back as (-9.97e-3, 0, -7.93e-4) m while the plane's own matrix put the helix start at
        # sketch z = 0, so the profile check refused it. The cross-check against the matrix now runs on revision 31 too.
        ids = ('P09a', 'W01a', 'W01f')
        rows, app, entries = self.build(ids, '31.5.0', partial_zero_math_points=True)
        for identity in ids:
            self.assertEqual(rows[identity]['status'], 'ok', (identity, rows[identity].get('error')))
        self.assertTrue(any('localpoint-arraydata-mismatch' in e['Err.Description'] for e in entries), 'no matrix correction logged')

    def test_a_point_off_the_plane_only_in_z_is_corrected(self):
        # x and y right, z off by a volunteer's -7.93e-4 m: only a three-coordinate cross-check catches it.
        ids = ('P02a', 'W01a', 'W01f')
        reference, _, _ = self.build(ids, '31.5.0')
        rows, app, entries = self.build(ids, '31.5.0', z_off_math_points=True)
        for identity in ids:
            self.assertEqual(rows[identity]['status'], 'ok', (identity, rows[identity].get('error')))
            self.assertEqual(rows[identity].get('volume'), reference[identity].get('volume'), identity)
        mismatches = [e['Err.Description'] for e in entries if 'localpoint-arraydata-mismatch' in e['Err.Description']]
        self.assertTrue(mismatches, 'the z-only error was not detected')
