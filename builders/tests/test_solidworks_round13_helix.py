"""Round 13: W01a-g, the sweep that came out short on SolidWorks 2026 (builder 2026.11.23.4, run r1232).

Field evidence: the profile plane was right everywhere (0 rad off the tangent, the helix start at the sketch origin), yet every clockwise
sweep was short (W01a/d/e 681-683 mm3 of 792.06, bbox max Y 18.48-18.61 of 21.0; W01g 18.56; W01f 1285 of 1580.5; W01b 98 mm3, half a turn
of four) and the counterclockwise W01c start-plane sweep was a 4.9 mm3 stub at the helix END (x -1.66..0.18, y from 18.88). Those are the
numbers of a circle sitting at another crossing of the profile plane with the helix (the plane cuts four turns nine times): the Pierce
relation between the circle centre and the helix lets the sketch solver move it. The first candidates leave that relation out and the
probe note records the helix length, the curve ends, the plane, the circle centre and the planar faces of the sweep, so the next run settles
it. The mock reproduces the move (pierce_moves_circle); the volume of a short sweep is injected with candidate_volume_extra.
"""
import re

from builders.tests.test_solidworks_round10_helix import PLANE_IDS, PLANE_NAMES, Round10Base
from builders.tests.test_solidworks_vba_lint import bare_references
from builders.tests.test_solidworks_api import validate_vba_dispatch

NO_PIERCE = [n for n in PLANE_NAMES if 'no-pierce' in n]
FIELD = dict(helix_starts_at_6_oclock=True)


def notes(row):
    return {p['name']: p.get('note', '') for p in row['probes']}


class CandidateList(Round10Base):
    def test_the_order_and_the_size_of_the_list(self):
        self.assertEqual(PLANE_NAMES, [
            'edge-start-vertex+no-pierce', 'edge-end-vertex+no-pierce', 'edge-start-vertex+no-pierce+featuredata',
            'edge-start-vertex+no-pierce+circular-profile', 'edge-start-vertex+no-pierce+path-segments',
            'edge-start-vertex+no-pierce+path-by-name', 'edge-start-vertex', 'curve-start-vertex', 'edge-end-vertex'])
        self.assertLessEqual(len(PLANE_NAMES), 20)
        self.assertEqual(NO_PIERCE, PLANE_NAMES[:6])  # the Pierce-free routes go first, the old routes stay as controls
        self.assertNotIn('origin-on-curve', PLANE_NAMES)  # made no plane in rounds 10-12, every recipe

    def test_every_w01_recipe_probes_exactly_that_list_in_order(self):
        for design_id in PLANE_IDS:
            with self.subTest(design=design_id):
                design = next(d for d in self.designs if d['id'] == design_id)
                self.assertEqual(self.scope['probe_candidates'](design), PLANE_NAMES)
                row, app, entries = self.build_one(design_id, **FIELD)
                self.assertEqual(row['status'], 'ok', row.get('error'))
                self.assertEqual([p['name'] for p in row['probes']], PLANE_NAMES)
                self.assertTrue(all(p['ok'] for p in row['probes']), [(p['name'], p['error']) for p in row['probes'] if not p['ok']])
                self.assertEqual(row['probe_kept'], PLANE_NAMES[0])

    def test_the_variable_pitch_recipe_keeps_its_own_candidates(self):
        design = next(d for d in self.designs if d['id'] == 'W01h')
        self.assertEqual(self.scope['probe_candidates'](design), ['segments-only-height-pitch', 'first-pitch-before-insert', 'height-revolution-rebuild'])


class PierceRelation(Round10Base):
    def test_only_the_control_candidates_add_the_pierce_relation(self):
        row, app, entries = self.build_one('W01a', **FIELD)
        self.assertEqual(len([c for c in app.calls if c[0] == 'SketchAddConstraints']), len(PLANE_NAMES) - len(NO_PIERCE))
        log = self.log(entries, 'pierce')
        self.assertEqual(len(log), len(PLANE_NAMES))
        self.assertTrue(all(t.startswith('Pierce relation left out (candidate ') for t in log[:len(NO_PIERCE)]), log)
        self.assertTrue(all(t.startswith('Pierce relation added') for t in log[len(NO_PIERCE):]), log)

    def test_a_pierce_relation_that_moves_the_circle_shows_in_the_note(self):
        # Field: the solver moved the centre to another crossing of the plane with the helix; 17.5 mm up along the axis here.
        row, app, entries = self.build_one('W01a', pierce_moves_circle=(0.0, -0.0175, 0.0), **FIELD)
        n = notes(row)
        centre = lambda text: re.search(r' C=(\S+)', text).group(1)
        start = re.search(r' S=(\S+) ', n[PLANE_NAMES[0]]).group(1)
        self.assertEqual(centre(n[PLANE_NAMES[0]]), start)  # without the relation the centre is the helix start
        self.assertNotEqual(centre(n['edge-start-vertex']), start)  # with it the centre moved
        self.assertIn('pierce=off', n[PLANE_NAMES[0]])
        self.assertIn('pierce=on', n['edge-start-vertex'])
        self.assertIn('model (mm)', ' '.join(self.log(entries, 'circle centre')))


class Diagnostics(Round10Base):
    def test_the_note_carries_length_ends_plane_centre_and_faces(self):
        row, app, entries = self.build_one('W01a', **FIELD)
        for name, note in notes(row).items():
            with self.subTest(candidate=name):
                self.assertLessEqual(len(note), 300)
                self.assertRegex(note, r'^L=252\.1 n=1 S=0,0,10 t=\S+ E=0,20,10 t=\S+ P=(0,0,10|0,20,10) n=\S+ a=0 C=\1 F=0,0,10;0,20,10 pierce=(on|off)$')  # the plane and the circle are at the start, or at the end for an end-vertex candidate
        text = notes(row)[PLANE_NAMES[0]]
        self.assertTrue(re.search(r' F=0,0,10;', text), text)  # the first cap is at the helix start

    def test_the_log_has_the_same_numbers(self):
        row, app, entries = self.build_one('W01a', **FIELD)
        self.assertIn('1 edge(s), ICurve length 252.1 mm', self.log(entries, 'helix length')[0])
        self.assertIn('2 planar face(s) at (mm) 0,0,10; 0,20,10', self.log(entries, 'end faces')[0])
        self.assertEqual(self.log(entries, 'circle centre')[0], 'sketch (m) = 0,0,0; model (mm) = 0,0,10')
        self.assertTrue(app.calls.count(('GetLength3', 0.0, 1.0)) >= 1)
        self.assertTrue(any(c[0] == 'GetBox' for c in app.calls))

    def test_a_candidate_that_fails_the_expect_check_keeps_its_note(self):
        row, app, entries = self.build_one('W01a', candidate_volume_extra={PLANE_NAMES[0]: -110.0}, **FIELD)
        first = row['probes'][0]
        self.assertFalse(first['ok'])
        self.assertIn('volume', first['error'])
        self.assertIn(' F=', first['note'])  # the face centres were read before the volume check failed
        self.assertTrue(row['probes'][1]['ok'])
        self.assertEqual(row['probe_kept'], PLANE_NAMES[1])

    def test_a_failing_diagnostic_is_never_fatal(self):
        from unittest.mock import patch
        from builders.mock import solidworks_com as sw
        with patch.object(sw.Curve, 'GetLength3', side_effect=RuntimeError('no length')), patch.object(sw.Face, 'GetBox', side_effect=RuntimeError('no box')):
            row, app, entries = self.build_one('W01a', **FIELD)
        self.assertEqual(row['status'], 'ok', row.get('error'))
        note = notes(row)[PLANE_NAMES[0]]
        self.assertNotIn('L=', note)
        self.assertNotIn(' F=', note)
        self.assertIn(' P=', note)
        self.assertIn('unavailable (no length)', ' '.join(self.log(entries, 'helix length')))

    def test_the_curve_length_of_a_spiral_and_a_taper_is_read_the_same_way(self):
        for design_id in ('W01f', 'W01g'):
            with self.subTest(design=design_id):
                row, app, entries = self.build_one(design_id, helix_length=0.2, **FIELD)
                self.assertTrue(notes(row)[PLANE_NAMES[0]].startswith('L=200 n=1 '), notes(row)[PLANE_NAMES[0]])


class SweepRoutes(Round10Base):
    def test_featuredata_makes_the_sweep_through_createdefinition_and_createfeature(self):
        row, app, entries = self.build_one('W01a', **FIELD)
        self.assertEqual([c for c in app.calls if c[0] == 'CreateDefinition'], [('CreateDefinition', 17)])
        self.assertEqual(len([c for c in app.calls if c[0] == 'CreateFeature' and c[1] == 'SweepFeatureData']), 1)
        settings = [c for c in app.dispatch_calls if c[0] == 'ISweepFeatureData' and c[3] == 'put']
        self.assertEqual([(c[1], c[2][0]) for c in settings], [('TwistControlType', 0), ('Merge', True), ('FeatureScope', True),
                                                               ('AutoSelect', True), ('MergeSmoothFaces', True)])

    def test_a_featuredata_sweep_that_returns_nothing_fails_only_that_candidate(self):
        row, app, entries = self.build_one('W01a', sweep_featuredata_nothing=True, **FIELD)
        probes = {p['name']: p for p in row['probes']}
        self.assertFalse(probes[PLANE_NAMES[2]]['ok'])
        self.assertIn('returned no feature', probes[PLANE_NAMES[2]]['error'])
        self.assertEqual(sum(1 for p in row['probes'] if not p['ok']), 1)
        self.assertEqual(row['probe_kept'], PLANE_NAMES[0])

    def test_circular_profile_sweeps_the_path_alone_with_the_circle_diameter(self):
        row, app, entries = self.build_one('W01a', **FIELD)
        fours = [c for c in app.calls if c[0] == 'InsertProtrusionSwept4']
        self.assertEqual(len(fours), 1)
        self.assertEqual(fours[0][1:], (False, False, 0, False, False, 0, 0, False, 0.0, 0.0, 0, 0, True, True, True, 0.0, True, True, 0.002, 0))
        # that candidate selects no profile sketch: its sweep follows one Select2 of the helix (mark 4) and no mark-1 Select2 of the sketch
        index = app.calls.index(fours[0])
        before = app.calls[:index]
        last_sweep = max(i for i, c in enumerate(before) if c[0] == 'InsertProtrusionSwept3' or c[0] == 'CreateFeature')
        window = before[last_sweep:]
        self.assertFalse([c for c in window if c[0] == 'Select2' and c[1] == 'Sketch' and c[3] == 1], window)

    def test_a_circular_profile_sweep_that_returns_nothing_fails_only_that_candidate(self):
        row, app, entries = self.build_one('W01a', sweep_circular_nothing=True, **FIELD)
        probes = {p['name']: p for p in row['probes']}
        self.assertFalse(probes[PLANE_NAMES[3]]['ok'])
        self.assertEqual(sum(1 for p in row['probes'] if not p['ok']), 1)

    def test_the_other_routes_use_the_legacy_call(self):
        row, app, entries = self.build_one('W01a', **FIELD)
        legacy = [c for c in app.calls if c[0] == 'InsertProtrusionSwept3']
        self.assertEqual(len(legacy), len(PLANE_NAMES) - 2)
        self.assertTrue(all(c[1:] == (False, False, 0, False, False, 0, 0, False, 0.0, 0.0, 0, 0, True, True, True, 0.0, True) for c in legacy))


class MacroTwin(Round10Base):
    def macro(self):
        return self.artifacts['builders/dist/solidworks/FixtureBuilder.bas']

    def test_the_macro_lists_the_candidates_and_the_routes(self):
        macro = self.macro()
        for name in PLANE_NAMES:
            self.assertIn('"%s"' % name, macro)
        self.assertNotIn('"edge-start-vertex+path-segments"', macro)
        for text in ('PlaneHas("no-pierce")', 'PlaneHas("featuredata")', 'PlaneHas("circular-profile")', 'PlaneHas("path-by-name")',
                     'PlaneHas("path-segments")', 'Private Function SweepAlongHelix(', 'Set made = doc.FeatureManager.CreateFeature(sweepData)',
                     'doc.FeatureManager.CreateDefinition(swFmSweep)', 'InsertProtrusionSwept4(False, False, 0, False, False, 0, 0, False, 0#, 0#, 0, 0, True, True, True, 0#, True, True, profileCircleRadius * 2#, 0)',
                     'curve.GetLength3(lowParameter, highParameter)', 'face.GetBox()', 'Private Function DiagnosticsNote()'):
            self.assertIn(text, macro)
        self.assertIn('Private Const swFmSweep As Long = 17', macro)
        self.assertIn('swFmSweep = 17', self.artifacts['builders/dist/solidworks/build_solidworks.py'])

    def test_the_diagnostics_never_stop_the_build(self):
        macro = re.sub(r'(?m)^\d+ ', '', self.macro())
        for name in ('DiagCurveLength', 'DiagCircleCentre', 'DiagEndFaces'):
            body = macro.split('Private Sub %s(' % name if name != 'DiagEndFaces' else 'Private Sub DiagEndFaces(', 1)[1].split('End Sub', 1)[0]
            self.assertIn('On Error Resume Next', body, name)
            self.assertNotIn('Err.Raise', body, name)
            self.assertIn('Err.Clear', body, name)

    def test_a_failed_plane_candidate_keeps_its_note_in_the_macro(self):
        macro = re.sub(r'(?m)^\d+ ', '', self.macro())
        # Round 13 (merged with the fillet lane): every failed candidate keeps its note, plane candidates included.
        self.assertIn('entry = ProbeEntry(itemName, False, failure, probeNote)', macro)

    def test_the_lints_pass(self):
        self.assertEqual(bare_references(self.macro()), [])
        validate_vba_dispatch(self.macro())

    def test_the_python_twin_and_the_macro_log_the_same_new_steps(self):
        python = self.artifacts['builders/dist/solidworks/build_solidworks.py']
        for step in ('helix length', 'circle centre', 'end faces'):
            self.assertIn('"%s"' % step, self.macro())
            self.assertIn("'%s'" % step, python)


class SolidWorksSize(Round10Base):
    """W01f/W01g: SolidWorks starts the helix and spiral at (0,0,10) (booklet v1.74), so X and Z swap; expect.json's
    'solidworks_size' replaces 'size' for SolidWorks only."""
    def test_solidworks_size_replaces_size(self):
        import json
        from pathlib import Path
        from builders.gen.emit_solidworks import _checked_expect
        files = json.loads((Path(__file__).resolve().parents[2] / 'expect.json').read_text())['files']
        self.assertEqual(_checked_expect(files['W01f'])['size'], [57.023, 2, 59.512])
        self.assertEqual(_checked_expect(files['W01g'])['size'], [28.173, 21.995, 28.612])
        self.assertNotIn('solidworks_size', _checked_expect(files['W01f']))
        self.assertEqual(_checked_expect(files['W01a']).get('size'), files['W01a'].get('size'))


class SolidWorksVolume(Round10Base):
    """W01a-e: SolidWorks' helix is 252.1132 mm against 252.1220 analytic, so its swept tube is 791.888 mm3 on every route, run and
    accuracy level; expect.json's 'solidworks_volume' replaces 'volume' for SolidWorks only, and 'solidworks_why' records why."""
    def test_solidworks_volume_replaces_volume(self):
        import json
        from pathlib import Path
        from builders.gen.emit_solidworks import _checked_expect
        files = json.loads((Path(__file__).resolve().parents[2] / 'expect.json').read_text())['files']
        for v in 'abcde':
            entry = files['W01' + v]
            self.assertEqual(entry['volume'], 792.06)
            self.assertEqual(_checked_expect(entry)['volume'], 791.888)
            self.assertIn('252.1132', entry['solidworks_why'])
            self.assertNotIn('solidworks_volume', _checked_expect(entry))
            self.assertNotIn('solidworks_why', _checked_expect(entry))
        self.assertEqual(_checked_expect(files['W01f'])['volume'], files['W01f']['volume'])
        self.assertEqual(_checked_expect(files['P01a'])['volume'], files['P01a']['volume'])

    def test_the_field_volume_passes_and_the_wrong_plane_hint_still_fails(self):
        import json
        from pathlib import Path
        from builders.gen.emit_solidworks import _checked_expect
        expected = _checked_expect(json.loads((Path(__file__).resolve().parents[2] / 'expect.json').read_text())['files']['W01a'])['volume']
        tolerance = expected * 1e-4
        self.assertLessEqual(abs(791.887841822685 - expected), tolerance)
        self.assertLessEqual(abs(791.887731923014 - expected), tolerance)
        self.assertGreater(abs(789.57 - expected), tolerance)
        self.assertGreater(abs(792.06 - expected), tolerance)
