"""Round 13: W01h (variable-pitch helix) probe candidates, and the shared helpers of the P04d/e fillet tests (SolidWorks 2026, field run r1232).
The round 13 fillet candidates failed in run r1233 and were replaced in rounds 14 and 15: see test_solidworks_round15_fillet.py.

Field evidence (builder 2026.11.23.4): every round 11 fillet candidate failed (the edge alone selected with mark 1 gave no feature in FeatureFillet3 /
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

HELIX_NAMES = ['segments-only-height-pitch', 'first-pitch-before-insert', 'height-revolution-rebuild']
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
