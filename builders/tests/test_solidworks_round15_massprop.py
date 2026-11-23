"""Round 15: the volume measurement. W01a (a tube along a helix) measured 791.888 mm3 on SolidWorks 2026 against 792.0644 analytic, and
the same geometry swept another way read 791.954 or 792.467: the spread is in the measurement (IBody2.GetMassProperties is approximate),
not in the solid. The volume now comes from IModelDocExtension.CreateMassProperty2() -> IMassProperty2 at AccuracyLevel 2
(swMassPropertyAccuracyLevel_Higher), falling back to the body sum; each part logs the route and both values."""
import re

from builders.mock import solidworks_com as sw
from builders.tests.test_solidworks_api import validate_vba_dispatch
from builders.tests.test_solidworks_round4 import Round4Base
from builders.tests.test_solidworks_vba_lint import bare_references

ROUTE = 'IMassProperty2.AccuracyLevel=2'
LINE = re.compile(r'^volume route=(\S+) value=([\d.]+) body-sum=([\d.]+)')


class MassPropertyRoute(Round4Base):
    def volume_lines(self, entries):
        return [e['Err.Description'] for e in entries if e['step'] == 'volume']

    def test_the_accurate_route_is_used_when_available(self):
        rows, app, entries = self.build(['P01a'])
        self.assertEqual(rows['P01a']['status'], 'ok', rows['P01a'].get('error'))
        lines = self.volume_lines(entries)
        self.assertEqual(len(lines), 1, lines)
        route, value, body_sum = LINE.match(lines[0]).groups()
        self.assertEqual(route, ROUTE)
        self.assertAlmostEqual(float(value) - float(body_sum), sw.ACCURATE_VOLUME_DELTA_MM3, places=5)
        set_calls = [c for c in app.dispatch_calls if c[0] == 'IMassProperty2' and c[3] == 'put']
        self.assertEqual([(c[1], c[2][0]) for c in set_calls][:2], [('UseSystemUnits', True), ('AccuracyLevel', 2)])
        self.assertIn(('Recalculate', 2), [(c[0].replace('MassProperty2.', ''), c[1]) for c in app.calls if c[0] == 'MassProperty2.Recalculate'])

    def test_the_fallback_is_the_body_sum_when_the_route_errors_or_reads_nothing(self):
        for mode in ('error', 'none', 'zero', 'recalculate-error'):
            with self.subTest(mode=mode):
                rows, app, entries = self.build(['P01a'], mass_property2=mode)
                self.assertEqual(rows['P01a']['status'], 'ok', rows['P01a'].get('error'))
                lines = self.volume_lines(entries)
                self.assertEqual(len(lines), 1, lines)
                route, value, body_sum = LINE.match(lines[0]).groups()
                self.assertEqual(route, 'body-sum')
                self.assertEqual(value, body_sum)
                if mode in ('error', 'recalculate-error'):
                    self.assertIn('accurate route failed', lines[0])

    def test_no_user_preference_is_changed_by_the_measurement(self):
        # The accuracy level is a property of the IMassProperty2 object (no document or system preference), so there is nothing to restore;
        # the only preference writes of a part build are the pre-existing ones, and none of them is new.
        rows, app, entries = self.build(['P01a'])
        names = [c[1] for c in app.dispatch_calls if c[0] == 'ISldWorks' and c[1].startswith('SetUserPreference')]
        rows2, app2, _ = self.build(['P01a'], mass_property2='error')
        names2 = [c[1] for c in app2.dispatch_calls if c[0] == 'ISldWorks' and c[1].startswith('SetUserPreference')]
        self.assertEqual(names, names2)

    def test_both_front_ends_log_one_line_per_part_and_the_macro_lints(self):
        macro = self.artifacts['builders/dist/solidworks/FixtureBuilder.bas']
        self.assertIn('Private Function AccurateVolume(ByRef failure As String) As Double', macro)
        self.assertIn('massProperty.AccuracyLevel = 2', macro)
        self.assertIn('"volume route=" & volumeRoute & " value="', macro)
        self.assertIn('volumeRoute = "body-sum"', macro)
        self.assertEqual(bare_references(macro), [])
        validate_vba_dispatch(macro)

    def test_assemblies_and_drawings_do_not_measure_a_volume(self):
        for design_id in ('A01e',):
            rows, app, entries = self.build(['P01a', 'P02a', design_id])
            self.assertEqual(rows[design_id]['status'], 'ok')
            self.assertEqual(len(self.volume_lines(entries)), 2)  # the two parts only
            rows, app, entries = self.build([design_id])
