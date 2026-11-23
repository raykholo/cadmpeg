"""Round 13: P04d/e (variable fillet) and W01h (variable-pitch helix) as new probe candidates (SolidWorks 2026, field run r1232).

Field evidence (builder 2026.11.23.2): every round 11 fillet candidate failed (the edge alone selected with mark 1 gave no feature in FeatureFillet3 /
FeatureFillet, FilletItemsCount was 1 after Edges, AccessSelections disconnected); both W01h sequences returned True from every call and
EndVariablePitchHelix made no feature (the newest feature stayed the circle sketch). The new candidates select the edge AND its end vertices, and
vary the order of the helix calls. The mock gates them (variable_fillet_needs_vertices, variable_helix_needs_sequence); what SolidWorks does is
only known from the next field run, which is why every probe keeps a diagnostic note, failed or not.
"""
import re
import unittest

from builders.tests.test_solidworks_api import validate_vba_dispatch
from builders.tests.test_solidworks_round4 import Round4Base
from builders.tests.test_solidworks_vba_lint import bare_references

FILLET_NAMES = ['fillet3-edge-vertices-mark1', 'featurefillet-edge-vertices-mark1', 'fillet3-edge-vertices-mark0',
                'modeldoc-fillet3-edge-vertices-mark1']
HELIX_NAMES = ['segments-only-height-pitch', 'first-pitch-before-insert', 'height-revolution-rebuild']
OLD_FILLET = ['legacy-routes', 'fillet3-no-uniform-flag', 'featurefillet-newer-api', 'featuredata-no-access']
OLD_HELIX = ['height-pitch-cumulative-height', 'revolution-pitch-revolutions']
BAS = 'builders/dist/solidworks/FixtureBuilder.bas'
PY = 'builders/dist/solidworks/build_solidworks.py'


def between(text, start, end):
    first = text.index(start)
    return text[first:text.index(end, first)]


class FilletBase(Round4Base):
    probe_variable_fillet = True

    def probes(self, design_id='P04d', **flags):
        rows, app, entries = self.build([design_id], '34.4.0', **flags)
        return rows[design_id], {p['name']: p for p in rows[design_id]['probes']}, app


class HelixBase(Round4Base):
    def probes(self, design_id='W01h', **flags):
        rows, app, entries = self.build([design_id], '34.4.0', **flags)
        return rows[design_id], {p['name']: p for p in rows[design_id]['probes']}, app


class FilletCandidates(FilletBase):
    def test_new_candidates_in_order_and_the_dead_ones_dropped(self):
        row, probes, app = self.probes(variable_fillet_needs_vertices=True)
        self.assertEqual(self.scope['VARIABLE_FILLET_CANDIDATES'], FILLET_NAMES)
        self.assertEqual(list(probes), FILLET_NAMES)
        for name in OLD_FILLET:
            self.assertNotIn(name, probes)

    def test_edge_alone_still_fails_the_way_the_field_did_and_the_vertices_fix_it(self):
        row, probes, app = self.probes(variable_fillet_needs_vertices=True)
        self.assertEqual(row['status'], 'ok', row.get('error'))
        self.assertEqual(row['probe_kept'], FILLET_NAMES[0])
        self.assertTrue(probes['fillet3-edge-vertices-mark1']['ok'])
        self.assertTrue(probes['featurefillet-edge-vertices-mark1']['ok'])
        # The vertices at mark 0 are not what this kernel wants (the mock's gate), a failure that keeps its note.
        self.assertFalse(probes['fillet3-edge-vertices-mark0']['ok'])
        self.assertTrue(probes['modeldoc-fillet3-edge-vertices-mark1']['ok'], probes['modeldoc-fillet3-edge-vertices-mark1'])

    def test_calls_select_edge_then_both_vertices_with_the_variable_type(self):
        row, probes, app = self.probes(variable_fillet_needs_vertices=True)
        first = next(c for c in app.calls if c[0] == 'FeatureFillet3')
        self.assertEqual((first[1], first[5]), (193, 1))
        self.assertGreater(first[2], 0.0)
        selects = [c[1:] for c in app.calls if c[0] == 'Select4' and c[1] in ('Edge', 'Vertex')][:3]
        self.assertEqual([s[0] for s in selects], ['Edge', 'Vertex', 'Vertex'])
        self.assertEqual([s[1] for s in selects], [False, True, True])
        legacy = next(c for c in app.calls if c[0] == 'DocFeatureFillet3')
        self.assertEqual((legacy[2], legacy[3], legacy[6]), (True, 1, 2))

    def test_failure_keeps_the_diagnostic_note(self):
        row, probes, app = self.probes(variable_fillet_needs_vertices=True, variable_fillet_calls_return_nothing=True)
        self.assertEqual(row['status'], 'failed')
        for name in FILLET_NAMES:
            entry = probes[name]
            self.assertFalse(entry['ok'])
            note = entry['note']
            self.assertLessEqual(len(note), 300)
            self.assertIn(name, note)
            self.assertIn('v0=(', note)
            self.assertIn('after edge sel=1:E1', note)
            self.assertRegex(note, r'ret=(none|0)')
        self.assertIn('before call sel=3:E1,V1,V1', probes['fillet3-edge-vertices-mark1']['note'])
        self.assertIn('before call sel=3:E1,V0,V0', probes['fillet3-edge-vertices-mark0']['note'])

    def test_first_candidate_reports_the_feature_data_item_counts_at_each_step(self):
        row, probes, app = self.probes(variable_fillet_needs_vertices=True)
        note = probes['fillet3-edge-vertices-mark1']['note']
        self.assertRegex(note, r'items init=True n0=\d+ n1=\d+ n2=\d+ item0=')
        self.assertNotIn('items', probes['featurefillet-edge-vertices-mark1']['note'])
        self.assertFalse([c for c in app.calls if c[0] in ('AccessSelections', 'ModifyDefinition')])

    def test_p04e_runs_the_same_candidates(self):
        rows, app, entries = self.build(['P04d', 'P04e'], '34.4.0', variable_fillet_needs_vertices=True)
        self.assertEqual([p['name'] for p in rows['P04e']['probes']], FILLET_NAMES)
        self.assertEqual(rows['P04e']['status'], 'ok')

    def test_the_old_route_without_probing_is_unchanged(self):
        self.probe_variable_fillet = False
        rows, app, entries = self.build(['P04d'], '34.4.0')
        self.assertEqual(rows['P04d']['status'], 'ok', rows['P04d'].get('error'))
        self.assertNotIn('probes', rows['P04d'])


class FilletCode(FilletBase):
    def test_no_modify_definition_access_selections_or_create_feature_in_the_fillet_candidates(self):
        python = self.artifacts[PY]
        bas = self.artifacts[BAS]
        pieces = [between(python, '    def variable_fillet_candidate(', '    def base_flange_feature('),
                  between(bas, 'Private Function FilletDataCounts(', 'Private Function YesNo(')]
        for piece in pieces:
            code = '\n'.join(line for line in piece.splitlines() if not line.strip().startswith(('#', "'", '"""')))
            for banned in ('ModifyDefinition', 'AccessSelections', 'CreateFeature('):
                self.assertNotIn(banned, code)

    def test_vba_candidates_obey_the_dispatch_and_lint_rules(self):
        bas = self.artifacts[BAS]
        validate_vba_dispatch(bas)
        self.assertEqual(bare_references(bas), [])
        for name in FILLET_NAMES:
            self.assertIn('"%s"' % name, bas)
        for old in OLD_FILLET[1:]:
            self.assertNotIn('"%s"' % old, bas)
        self.assertIn('doc.FeatureManager.FeatureFillet(options, startRadius, 1, 0, radii, Empty, Empty)', bas)
        self.assertIn('doc.FeatureFillet3(startRadius, True, 1, (straight <> 0), 0, 2, radii, False, False)', bas)
        self.assertIn('If Not IsFilletCandidate(probeCandidate) Then', bas)
        self.assertIn('ProbeEntry(itemName, False, failure, probeNote)', bas)

    def test_every_diagnostic_helper_is_guarded_in_vba(self):
        bas = self.artifacts[BAS]
        for helper in ('SelectionDetail', 'VertexText', 'ItemKind', 'FilletDataCounts'):
            body = between(bas, 'Private Function %s(' % helper, 'End Function')
            self.assertIn('On Error Resume Next', body, helper)


class HelixCandidates(HelixBase):
    def test_new_candidates_in_order_and_the_dead_ones_dropped(self):
        row, probes, app = self.probes()
        self.assertEqual(self.scope['VARIABLE_HELIX_CANDIDATES'], HELIX_NAMES)
        self.assertEqual(list(probes), HELIX_NAMES)
        for name in OLD_HELIX:
            self.assertNotIn(name, probes)
        self.assertEqual(row['status'], 'ok', row.get('error'))
        self.assertEqual(row['probe_kept'], HELIX_NAMES[0])

    def test_each_sequence_is_the_only_one_that_works_when_the_kernel_wants_it(self):
        for wanted in ('segments-only', 'first-before-insert', 'height-revolution-rebuild'):
            with self.subTest(wanted=wanted):
                row, probes, app = self.probes(variable_helix_needs_sequence=wanted)
                good = {'segments-only': HELIX_NAMES[0], 'first-before-insert': HELIX_NAMES[1],
                        'height-revolution-rebuild': HELIX_NAMES[2]}[wanted]
                self.assertEqual([n for n, p in probes.items() if p['ok']], [good])

    def test_call_order_and_arguments(self):
        row, probes, app = self.probes(variable_helix_needs_sequence='first-before-insert')
        names = [c[0] for c in app.calls if c[0] in ('InsertVariablePitchHelix', 'AddVariablePitchHelixFirstPitchAndDiameter',
                                                    'AddVariablePitchHelixSegment', 'EndVariablePitchHelix', 'ForceRebuild3')]
        # candidate 1: Insert, segment 0 (first region), segment 1, End
        self.assertEqual(names[:4], ['InsertVariablePitchHelix', 'AddVariablePitchHelixSegment', 'AddVariablePitchHelixSegment', 'EndVariablePitchHelix'])
        # candidate 2: First before Insert
        self.assertEqual(names[4:8], ['AddVariablePitchHelixFirstPitchAndDiameter', 'InsertVariablePitchHelix', 'AddVariablePitchHelixSegment',
                                     'EndVariablePitchHelix'])
        # candidate 3: Helixdef HeightAndRevolution (1), First, segment, rebuild, End
        third = [c for c in app.calls if c[0] == 'InsertVariablePitchHelix'][2]
        self.assertEqual(third[3], 1)
        self.assertIn('ForceRebuild3', names)
        self.assertEqual(names[names.index('ForceRebuild3') + 1], 'EndVariablePitchHelix')
        segments = [c for c in app.calls if c[0] == 'AddVariablePitchHelixSegment']
        self.assertEqual(segments[0][1], 0.0)

    def test_failure_note_has_every_return_and_the_state_before_end(self):
        row, probes, app = self.probes(variable_helix_needs_sequence='none-of-them')
        self.assertEqual(row['status'], 'failed')
        for name in HELIX_NAMES:
            entry = probes[name]
            self.assertFalse(entry['ok'])
            self.assertIn('EndVariablePitchHelix created no helix or spiral feature', entry['error'])
            note = entry['note']
            self.assertLessEqual(len(note), 300)
            self.assertIn(name + ': Helixdef', note)
            self.assertRegex(note, r'I=T')
            self.assertRegex(note, r'S1=T')
            self.assertIn('sel=1:S0', note)
            self.assertIn('edit=', note)
            self.assertIn('newest=', note)
            self.assertIn('End=none', note)
        self.assertIn('S0=T', probes[HELIX_NAMES[0]]['note'])
        self.assertIn('F=T', probes[HELIX_NAMES[1]]['note'])
        self.assertIn('rebuild=T', probes[HELIX_NAMES[2]]['note'])

    def test_a_false_return_is_recorded_and_not_fatal(self):
        row, probes, app = self.probes(variable_helix_refused=True)
        self.assertIn('I=F', probes[HELIX_NAMES[0]]['note'])
        self.assertTrue(probes[HELIX_NAMES[0]]['ok'])

    def test_vba_twin(self):
        bas = self.artifacts[BAS]
        validate_vba_dispatch(bas)
        self.assertEqual(bare_references(bas), [])
        for name in HELIX_NAMES:
            self.assertIn('"%s"' % name, bas)
        for old in OLD_HELIX:
            self.assertNotIn('"%s"' % old, bas)
        for helper in ('HelixInsertCall', 'HelixFirstCall', 'HelixSegmentCall', 'HelixRebuildCall'):
            self.assertIn('On Error Resume Next', between(bas, 'Private Function %s(' % helper, 'End Function'))
        body = between(bas, 'Private Function BuildVariableHelix(', 'End Function')
        self.assertIn('NoteAdd "End=" & IIf(candidate Is Nothing, "none", "feature")', body)
        self.assertNotIn('ModifyDefinition', body)


if __name__ == '__main__':
    unittest.main()
