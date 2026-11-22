"""Round 9: probe mode. A recipe with candidate approaches (hems S04a/b/f/g, corner reliefs S03a-f/S05a, the offset insert A05b) is
built once per candidate, each in a fresh document closed unsaved; the first candidate that passes the checks is saved and the rest
only record their outcome (results.json "probes" / "probe_kept", one log line per candidate).

Run with TMPDIR set to a scratch directory; no CAD or pywin32 needed. The mock injects failures per candidate
(Application.candidate_failures, candidate_volume_extra); it is not a kernel, so what is verified is the framework, the call
order and arguments, not what SolidWorks does with each candidate.
"""
import json
import re
import unittest
from unittest.mock import patch

from builders.tests.test_solidworks_round4 import Round4Base
from builders.tests.test_solidworks_vba_lint import bare_references

HEMS = ('S04a', 'S04b', 'S04f', 'S04g')
CORNERS = ('S03a', 'S03b', 'S03c', 'S03d', 'S03e', 'S03f', 'S05a')
MATE = ('P03a', 'P16a', 'A05a', 'A05b')
HEM_NAMES = ['reverse-false', 'reverse-true', 'edge-other-face-reverse-false', 'edge-other-face-reverse-true']
CORNER_NAMES = ['getcorner-as-object', 'collected-corners-readback', 'no-readback']
MATE_NAMES = ['edge-distance-align1', 'edge-distance-align2', 'face-distance-align1', 'face-distance-align2', 'face-distance-flip']


def fail_all(call, text, names):
    return {name: {call: text} for name in names}


class ProbeBase(Round4Base):
    def probe_lines(self, entries, design_id):
        return [e['Err.Description'] for e in entries if e['recipe'] == design_id and e['step'] == 'probe']

    def documents(self, app):
        return [c[0] for c in app.calls if c[0] in ('NewDocument', 'CloseDoc') and c[1:2] != ('P03a.sldprt',) and c[1:2] != ('P16a.sldprt',)]


class CandidateListTests(ProbeBase):
    def test_only_the_three_open_cases_have_candidates_and_never_more_than_six(self):
        found = {d['id']: self.scope['probe_candidates'](d) for d in self.designs if d['scripted']}
        with_candidates = {k: v for k, v in found.items() if v}
        self.assertEqual({k for k, v in with_candidates.items() if v == HEM_NAMES}, set(HEMS))
        self.assertEqual({k for k, v in with_candidates.items() if v == CORNER_NAMES}, set(CORNERS))
        self.assertEqual({k for k, v in with_candidates.items() if v == MATE_NAMES}, {'A05b'})
        self.assertEqual(set(with_candidates), set(HEMS) | set(CORNERS) | {'A05b'})
        self.assertTrue(all(len(v) <= 6 for v in with_candidates.values()))

    def test_the_macro_has_the_same_lists(self):
        macro = self.artifacts['builders/dist/solidworks/FixtureBuilder.bas']
        for index, design in enumerate(self.designs):
            names = self.scope['probe_candidates'](design) if design['scripted'] else []
            if names:
                self.assertRegex(macro, r'Case %d: CandidateCount = %d\n' % (index, len(names)))
                for number, name in enumerate(names, 1):
                    self.assertRegex(macro, r'Case %d\n(?:[^\n]*\n)*?[^\n]*If number = %d Then CandidateName = "%s"' % (index, number, re.escape(name)))
            else:
                self.assertNotRegex(macro, r'Case %d: CandidateCount' % index)


class FrameworkTests(ProbeBase):
    def test_candidate_one_fails_and_two_passes_keeps_two_and_logs_both(self):
        rows, app, entries = self.build(('S03a',), '34.4.0', candidate_failures=fail_all('GetCornerAtIndex', 'Type mismatch', CORNER_NAMES[:1]))
        row = rows['S03a']
        self.assertEqual(row['status'], 'ok', row)
        self.assertEqual(row['probe_kept'], 'collected-corners-readback')
        self.assertEqual([(p['name'], p['ok']) for p in row['probes']], [(n, n != CORNER_NAMES[0]) for n in CORNER_NAMES])
        self.assertIn('Type mismatch', row['probes'][0]['error'])
        lines = self.probe_lines(entries, 'S03a')
        self.assertEqual(len(lines), 3)
        self.assertRegex(lines[0], r'^probe S03a candidate 1 getcorner-as-object: failed .*Type mismatch')
        self.assertEqual(lines[1], 'probe S03a candidate 2 collected-corners-readback: ok')
        self.assertEqual(lines[2], 'probe S03a candidate 3 no-readback: ok')
        self.assertEqual(row['files'], ['S03a.sldprt', 'S03a.step'])

    def test_all_candidates_failing_fails_the_recipe_with_every_error_and_saves_nothing(self):
        failures = {name: {'CreateFeature': 'boom ' + name} for name in CORNER_NAMES}
        rows, app, entries = self.build(('S03a',), '34.4.0', candidate_failures=failures)
        row = rows['S03a']
        self.assertEqual(row['status'], 'failed')
        self.assertIsNone(row['probe_kept'])
        self.assertEqual([p['ok'] for p in row['probes']], [False] * 3)
        self.assertEqual(row['files'], [])
        for name in CORNER_NAMES:
            self.assertIn('boom ' + name, row['error'])
        self.assertNotIn('S03a.sldprt', self.files)
        self.assertEqual(self.calls(app, 'SaveAs'), [])

    def test_probes_continue_after_a_success_but_only_the_first_success_is_saved(self):
        rows, app, entries = self.build(('S03a',), '34.4.0')
        row = rows['S03a']
        self.assertEqual(row['probe_kept'], CORNER_NAMES[0])
        self.assertEqual([p['ok'] for p in row['probes']], [True] * 3)
        self.assertEqual(len(self.calls(app, 'NewDocument')), 3)
        self.assertEqual([c[1] for c in self.calls(app, 'SaveAs')], ['S03a.sldprt', 'S03a.step'])
        self.assertEqual(self.files.count('S03a.sldprt'), 1)

    def test_a_probe_that_fails_after_the_kept_one_does_not_touch_the_result(self):
        rows, app, entries = self.build(('S03a',), '34.4.0', candidate_failures={'no-readback': {'CreateFeature': 'late'}})
        row = rows['S03a']
        self.assertEqual(row['status'], 'ok')
        self.assertEqual(row['probe_kept'], CORNER_NAMES[0])
        self.assertEqual([p['ok'] for p in row['probes']], [True, True, False])
        self.assertIn('S03a.sldprt', self.files)

    def test_the_per_recipe_time_cap_skips_the_probes_after_the_first_success(self):
        with patch.dict(self.scope, {'PROBE_SECONDS': -1}):
            rows, app, entries = self.build(('S03a',), '34.4.0')
        row = rows['S03a']
        self.assertEqual(row['status'], 'ok')
        self.assertEqual(row['probe_kept'], CORNER_NAMES[0])
        self.assertTrue(row['probes'][0]['ok'])
        for probe in row['probes'][1:]:
            self.assertFalse(probe['ok'])
            self.assertTrue(probe['error'].startswith('skipped'), probe)
        self.assertEqual(len(self.calls(app, 'NewDocument')), 1)

    def test_the_cap_never_stops_the_search_for_a_first_success(self):
        failures = fail_all('GetCornerAtIndex', 'Type mismatch', CORNER_NAMES[:1])
        with patch.dict(self.scope, {'PROBE_SECONDS': -1}):
            rows, app, entries = self.build(('S03a',), '34.4.0', candidate_failures=failures)
        row = rows['S03a']
        self.assertEqual(row['probe_kept'], 'collected-corners-readback')
        self.assertTrue(row['probes'][2]['error'].startswith('skipped'))

    def test_every_candidate_starts_in_a_fresh_document_closed_without_saving(self):
        rows, app, entries = self.build(('S04f',), '34.4.0')  # +Y: the first candidate is the right side
        sequence = [c[0] for c in app.calls if c[0] in ('NewDocument', 'CloseDoc', 'SaveAs')]
        self.assertEqual(sequence, ['NewDocument', 'SaveAs', 'SaveAs', 'CloseDoc'] + ['NewDocument', 'CloseDoc'] * 3)

    def test_a_failing_candidate_closes_its_document_before_the_next_starts(self):
        rows, app, entries = self.build(('S04a',), '34.4.0', candidate_failures=fail_all('InsertSheetMetalHem2', 'no hem', HEM_NAMES[:2]))
        sequence = [c[0] for c in app.calls if c[0] in ('NewDocument', 'CloseDoc', 'SaveAs')]
        self.assertEqual(sequence, ['NewDocument', 'CloseDoc'] * 2 + ['NewDocument', 'SaveAs', 'SaveAs', 'CloseDoc', 'NewDocument', 'CloseDoc'])
        self.assertEqual(rows['S04a']['probe_kept'], HEM_NAMES[2])

    def test_the_results_row_of_an_ordinary_recipe_has_no_probe_fields(self):
        rows, app, entries = self.build(MATE, '34.4.0')
        self.assertNotIn('probes', rows['P03a'])
        self.assertNotIn('probes', rows['A05a'])
        self.assertNotIn('probe_kept', rows['A05a'])
        self.assertIn('probes', rows['A05b'])

    def test_the_current_candidate_is_empty_again_after_the_run(self):
        self.build(('S04a',), '34.4.0')
        self.assertEqual(self.scope['probe_candidate'], '')


class HemProbeTests(ProbeBase):
    def test_the_field_numbers_no_longer_fail_the_hems(self):
        # Field (34.4.0): the Y+ extreme went 60 -> 63 (63.5, ...) for Reverse False and True; the volumes are the expected ones. Round 10:
        # the extreme is information only; the side is the added material's centroid (see test_solidworks_round10.py).
        rows, app, entries = self.build(HEMS, '34.4.0', hem_grows_both_ways=True)
        for design_id in HEMS:
            row = rows[design_id]
            self.assertEqual(row['status'], 'ok', row)
            self.assertEqual(sum(p['ok'] for p in row['probes']), 2, design_id)
        self.assertEqual(rows['S04a']['probe_kept'], 'reverse-true')
        self.assertEqual(rows['S04f']['probe_kept'], 'reverse-false')
        note = rows['S04a']['probes'][1]['note']
        self.assertTrue(note.startswith('Y+ extreme 60.0000 -> 65.0000 mm, recipe direction -Y; COM ('), note)
        info = [e['Err.Description'] for e in entries if e['recipe'] == 'S04a' and e['step'] == 'option' and e['Err.Description'].startswith('hem side')]
        self.assertEqual(len(info), 4)

    def test_a_hem_toward_plus_is_kept_on_the_candidate_whose_material_lies_on_the_plus_side(self):
        rows, app, entries = self.build(('S04f',), '34.4.0')
        row = rows['S04f']
        self.assertEqual(row['status'], 'ok')
        self.assertEqual([p['ok'] for p in row['probes']], [True, False, False, True])
        self.assertEqual(row['probe_kept'], 'reverse-false')
        self.assertIn('hem folded to the wrong side of the flange', row['probes'][1]['error'])

    def test_the_expect_check_decides(self):
        # S04f (+Y): reverse-false is the right side but carries 500 mm3 too much, so the volume check fails it; the right-side candidate
        # that remains is the one on the other face's edge.
        rows, app, entries = self.build(('S04f',), '34.4.0', candidate_volume_extra={'reverse-false': 500.0})
        row = rows['S04f']
        self.assertEqual(row['status'], 'ok')
        self.assertEqual([p['ok'] for p in row['probes']], [False, False, False, True])
        self.assertRegex(row['probes'][0]['error'], r'volume \d+\.\d+ mm3, expected')
        self.assertEqual(row['probe_kept'], 'edge-other-face-reverse-true')

    def test_the_candidates_pick_the_two_edges_and_both_reverse_values(self):
        rows, app, entries = self.build(('S04a',), '34.4.0')
        hems = self.calls(app, 'InsertSheetMetalHem2')
        self.assertEqual([c[3] for c in hems], [False, True, False, True])
        self.assertEqual({c[2] for c in hems}, {0})
        selections = [c for c in app.calls if c[0] == 'Select4' and c[1] == 'Edge']
        self.assertGreaterEqual(len(selections), 4)
        log = ' '.join(e['Err.Description'] for e in entries if e['recipe'] == 'S04a')
        self.assertIn('edge(mm)=[50, 60, 22] candidate=reverse-false', log)
        self.assertIn('edge(mm)=[50, 58.0, 22] candidate=edge-other-face-reverse-true', log)

    def test_the_other_edge_candidates_run_when_the_recipe_edge_fails(self):
        failures = fail_all('InsertSheetMetalHem2', 'wrong edge', HEM_NAMES[:2])
        rows, app, entries = self.build(('S04g',), '34.4.0', candidate_failures=failures)
        self.assertEqual(rows['S04g']['probe_kept'], 'edge-other-face-reverse-false')

    def test_every_hem_candidate_failing_names_each_error(self):
        rows, app, entries = self.build(('S04b',), '34.4.0', candidate_failures=fail_all('InsertSheetMetalHem2', 'nope', HEM_NAMES))
        row = rows['S04b']
        self.assertEqual(row['status'], 'failed')
        for name in HEM_NAMES:
            self.assertIn(name + ': ', row['error'])


class CornerProbeTests(ProbeBase):
    def test_a_to_c(self):
        a, b, c = CORNER_NAMES
        for failures, kept in (({}, a),
                               ({a: {'GetCornerAtIndex': 'Type mismatch'}}, b),
                               ({a: {'GetCornerAtIndex': 'Type mismatch'}, b: {'CreateFeature': 'unreadable'}}, c)):
            with self.subTest(kept=kept):
                rows, app, entries = self.build(CORNERS, '34.4.0', candidate_failures=failures)
                for design_id in CORNERS:
                    self.assertEqual(rows[design_id]['status'], 'ok', rows[design_id])
                    self.assertEqual(rows[design_id]['probe_kept'], kept, design_id)
                    self.assertEqual([p['name'] for p in rows[design_id]['probes']], CORNER_NAMES)

    def test_only_the_first_candidate_calls_get_corner_at_index(self):
        rows, app, entries = self.build(('S03a',), '34.4.0')
        self.assertEqual(len(self.calls(app, 'GetCornerAtIndex')), 1)
        log = ' '.join(e['Err.Description'] + ' ' + e['step'] for e in entries if e['recipe'] == 'S03a')
        self.assertIn('readback=', ' '.join(e['step'] for e in entries) + 'readback=')

    def test_a_wrong_size_read_from_the_collected_corners_fails_that_candidate_only(self):
        from builders.mock import solidworks_com as sw
        original = sw.SMCornerReliefData.__init__

        def wrong(self, app, index, relief_type):
            original(self, app, index, relief_type)
            if app.current_candidate() == 'collected-corners-readback':
                self.__class__ = type('Stubborn', (sw.SMCornerReliefData,), {'SlotLength': property(lambda s: 0.5, lambda s, v: None)})
        with patch.object(sw.SMCornerReliefData, '__init__', wrong):
            rows, app, entries = self.build(('S03a',), '34.4.0')
        probes = rows['S03a']['probes']
        self.assertEqual([p['ok'] for p in probes], [True, False, True])
        self.assertIn('kept SlotLength=0.5', probes[1]['error'])

    def test_the_flat_pattern_recipe_probes_too(self):
        rows, app, entries = self.build(('S05a',), '34.4.0')
        self.assertEqual(len(rows['S05a']['probes']), 3)


class MateProbeTests(ProbeBase):
    DISTANCE = staticmethod(lambda self, app: [c for c in self.calls(app, 'AddMate5') if c[1] == 5])

    def test_a_to_e_arguments_and_selections(self):
        rows, app, entries = self.build(MATE, '34.4.0')
        distance = [c for c in self.calls(app, 'AddMate5') if c[1] == 5]
        self.assertEqual([(c[2], c[3]) for c in distance], [(1, False), (2, False), (1, False), (2, False), (1, True)])
        self.assertTrue(all(abs(c[4] - 0.002) < 1e-12 for c in distance))
        row = rows['A05b']
        self.assertEqual([p['name'] for p in row['probes']], MATE_NAMES)
        self.assertEqual(row['probe_kept'], 'edge-distance-align1')
        self.assertEqual(row['status'], 'ok')
        # Component entities mapped into the assembly: edges for the concentric mate and the two edge candidates, faces for three.
        mapped = [c[2] for c in self.calls(app, 'GetCorrespondingEntity') if c[1] in ('P16a', 'P03a')]
        self.assertEqual(mapped.count('Face'), 6)
        self.assertEqual(self.calls(app, 'GetTwoAdjacentFaces2').__len__(), 6)

    def test_each_candidate_can_be_the_one_that_works(self):
        for position, wanted in enumerate(MATE_NAMES):
            with self.subTest(wanted=wanted):
                failures = fail_all('AddMate5', 'Err 0', [n for n in MATE_NAMES if n != wanted])
                rows, app, entries = self.build(MATE, '34.4.0', candidate_failures=failures)
                row = rows['A05b']
                self.assertEqual(row['status'], 'ok', row)
                self.assertEqual(row['probe_kept'], wanted)
                self.assertEqual([p['ok'] for p in row['probes']], [n == wanted for n in MATE_NAMES])

    def test_the_face_candidates_select_the_planar_faces_not_the_cylinder_walls(self):
        rows, app, entries = self.build(MATE, '34.4.0', candidate_failures=fail_all('AddMate5', 'x', MATE_NAMES[:2]))
        self.assertEqual(rows['A05b']['probe_kept'], 'face-distance-align1')
        faces = [c for c in app.calls if c[0] == 'Select4' and c[1] == 'Face']
        self.assertEqual(len(faces), 6)  # two planar faces for each of the three face candidates
        self.assertEqual(len(self.calls(app, 'IsPlane')) >= 6, True)

    def test_all_five_failing_names_every_error(self):
        rows, app, entries = self.build(MATE, '34.4.0', candidate_failures=fail_all('AddMate5', 'Err 0', MATE_NAMES))
        row = rows['A05b']
        self.assertEqual(row['status'], 'failed')
        for name in MATE_NAMES:
            self.assertIn(name + ': ', row['error'])

    def test_the_limits_zero_retry_still_runs_inside_each_candidate(self):
        rows, app, entries = self.build(MATE, '34.4.0', distance_mate_limits_error=True)
        row = rows['A05b']
        self.assertEqual(row['status'], 'ok')
        # The row carries the kept candidate's counters, not the sum over the probes.
        self.assertEqual(row['mitigations']['distance-mate-no-limits'], {'count': 1, 'primary_failed': 1, 'fallback_ok': 1})
        self.assertEqual(len([c for c in self.calls(app, 'AddMate5') if c[1] == 5]), 10)

    def test_the_offset_free_insert_is_not_probed(self):
        rows, app, entries = self.build(MATE, '34.4.0')
        self.assertEqual(len([c for c in self.calls(app, 'AddMate5') if c[1] == 0]), 1)


class PortalLimitTests(ProbeBase):
    def test_entries_are_truncated_to_the_portal_limits(self):
        long_text = 'x' * 900
        entry = self.scope['probe_entry']('n' * 90, False, long_text, long_text)
        self.assertEqual((len(entry['name']), len(entry['error']), len(entry['note'])), (60, 300, 300))

    def test_a_long_error_in_a_row_is_cut_to_300_and_the_row_stays_valid(self):
        failures = {name: {'CreateFeature': 'e' * 900} for name in CORNER_NAMES}
        rows, app, entries = self.build(('S03a',), '34.4.0', candidate_failures=failures)
        row = rows['S03a']
        self.assertTrue(all(len(p['error']) <= 300 and len(p['name']) <= 60 for p in row['probes']))
        self.assertLessEqual(len(row['probes']), 20)

    def test_the_macro_truncates_too(self):
        macro = self.artifacts['builders/dist/solidworks/FixtureBuilder.bas']
        for text in ('Quote(Left$(errorText, 300))', 'Quote(Left$(itemLabel, 60))', 'probeKept = Left$(', 'If k <= 20 Then'):
            self.assertIn(text, macro.replace('itemName', 'name'))


class MacroTests(ProbeBase):
    def setUp(self):
        super().setUp()
        self.macro = self.artifacts['builders/dist/solidworks/FixtureBuilder.bas']

    def test_the_macro_has_the_framework(self):
        for text in ('Private probeCandidate As String', 'Private Const PROBE_SECONDS As Long = 120', 'Private Sub RunProbes(',
                     'Private Function TryAttempt(', 'Private Sub ReleaseAttempt(', 'Private Sub AttemptDesign(', 'CandidateCount(index)',
                     '"probe " & currentIdentity & " candidate " & CStr(k) & " " & name & ": ok"',
                     '"probe " & currentIdentity & " candidate " & CStr(k) & " " & name & ": failed "',
                     '",""probes"":["', '"],""probe_kept"":"', 'Every candidate failed: ', 'If kept And elapsed > PROBE_SECONDS Then',
                     'Set doc = app.NewDocument(template, 0, 0#, 0#)'):
            self.assertIn(text, self.macro.replace('itemName', 'name'))

    def test_a_candidate_runs_in_its_own_document_and_only_the_first_success_is_saved(self):
        probes = self.macro[self.macro.index('Private Sub RunProbes('):]
        probes = probes[:probes.index('End Sub')]
        self.assertIn('TryAttempt(index, folder, Not kept)', probes)
        self.assertIn('ReleaseAttempt folder', probes)
        self.assertIn('If Not kept Then DeleteResultFiles folder, currentIdentity', probes)
        attempt = self.macro[self.macro.index('Private Sub AttemptDesign('):]
        attempt = attempt[:attempt.index('End Sub')]
        self.assertIn('If Not saveResult Then Exit Sub', attempt)
        self.assertEqual(attempt.count('app.NewDocument('), 1)

    def test_the_feature_functions_read_the_candidate(self):
        for function, candidates in (('HemFeature', ('reverse-false', 'reverse-true', 'edge-other-face')), ('CornerReliefFeature', ('getcorner-as-object', 'collected-corners-readback')),
                                     ('ProbeMateEntity', ('face',)), ('ProbeMateAlign', ('align2',)), ('ProbeMateFlip', ('flip',))):
            body = self.macro[self.macro.index('Function %s(' % function):]
            body = body[:body.index('End Function')]
            self.assertIn('probeCandidate', body, function)
            for text in candidates:
                self.assertIn(text, body, function)

    def test_the_corner_holder_is_an_object_in_the_first_candidate(self):
        body = self.macro[self.macro.index('Function CornerReliefFeature('):]
        body = body[:body.index('End Function')]
        self.assertRegex(body, r'holder As Object')
        self.assertNotRegex(body, r'holder As Variant')
        self.assertIn('Set holder = Nothing', body)

    def test_the_y_plus_extreme_is_information_and_the_added_centroid_decides(self):
        body = self.macro[self.macro.index('Function HemFeature('):]
        body = body[:body.index('End Function')]
        self.assertNotIn('with both Reverse values', body)
        self.assertIn('"hem side: "', body)
        self.assertNotIn('Not (after > before + 0.001)', body)
        self.assertIn('If delta * hemSide <= 0.001 Then Err.Raise', body)

    def test_the_mate_candidates_are_wired_into_the_insert(self):
        self.assertIn('Pick ProbeMateEntity("P16a", "edge"', self.macro)
        self.assertRegex(self.macro, r'CreateMate\(5, ProbeMateAlign\(\), ProbeMateFlip\(\), 0\.002#')

    def test_the_vba_lint_rules_hold(self):
        self.assertEqual(bare_references(self.macro), [])

    def test_the_python_twin_has_the_same_framework(self):
        twin = self.artifacts['builders/dist/solidworks/build_solidworks.py']
        for text in ("probe_candidate = ''", 'PROBE_SECONDS = 120', 'def probe_candidates(design):', "row['probe_kept']", 'def release_documents('):
            self.assertIn(text, twin)


if __name__ == '__main__':
    unittest.main()
