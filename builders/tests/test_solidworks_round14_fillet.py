"""Round 14: P04d/e (variable fillet) probe candidates after field run r1233 (SolidWorks 2026).

Field evidence: the four round 13 candidates (edge plus both end vertices at mark 1 or 0, FeatureFillet3 / FeatureFillet / IModelDoc2.FeatureFillet3
with options 193) returned no feature; the feature data held one EDGE item. The new candidates vary what no earlier round did: the VarRadiusType
option bit (4), real placeholder arrays instead of Nothing, control-point selections at mark 256 with PointRadiusArray, and building the feature from
feature data with IFeatureManager.CreateFeature (SetRadius on the end vertices). The mock accepts exactly one of them per run (variable_fillet_wants);
what SolidWorks does is only known from the next field run, which is why every probe keeps a diagnostic note, failed or not.
"""
import unittest

from builders.tests.test_solidworks_api import validate_vba_dispatch
from builders.tests.test_solidworks_round13_fillet import BAS, PY, FilletBase, between
from builders.tests.test_solidworks_vba_lint import bare_references

NAMES = ['fillet3-edge-only-var-flag', 'fillet3-edge-zero-arrays', 'fillet3-control-points-mark256', 'createfeature-vertex-radii']
WANTS = dict(zip(NAMES, ['edge-var-flag', 'zero-arrays', 'control-points', 'createfeature']))
DROPPED = ['fillet3-edge-vertices-mark1', 'featurefillet-edge-vertices-mark1', 'fillet3-edge-vertices-mark0',
           'modeldoc-fillet3-edge-vertices-mark1', 'legacy-routes']


class Round14Candidates(FilletBase):
    def test_order_and_dropped_candidates(self):
        row, probes, app = self.probes(variable_fillet_wants='createfeature')
        self.assertEqual(self.scope['VARIABLE_FILLET_CANDIDATES'], NAMES)
        self.assertEqual(list(probes), NAMES)
        self.assertLessEqual(len(NAMES), 4)
        for name in DROPPED:
            self.assertNotIn(name, probes)

    def test_each_route_is_the_only_one_that_works_when_the_kernel_wants_it(self):
        for name, wants in WANTS.items():
            with self.subTest(wants=wants):
                row, probes, app = self.probes(variable_fillet_wants=wants)
                self.assertEqual([n for n, p in probes.items() if p['ok']], [name], {n: p.get('error') for n, p in probes.items()})
                self.assertEqual(row['status'], 'ok', row.get('error'))
                self.assertEqual(row['probe_kept'], name)

    def test_p04e_runs_the_same_candidates(self):
        rows, app, entries = self.build(['P04d', 'P04e'], '34.4.0', variable_fillet_wants='zero-arrays')
        self.assertEqual([p['name'] for p in rows['P04e']['probes']], NAMES)
        self.assertEqual(rows['P04e']['probe_kept'], NAMES[1])

    def test_feature_fillet3_arguments(self):
        row, probes, app = self.probes(variable_fillet_wants='control-points')
        calls = [c for c in app.calls if c[0] == 'FeatureFillet3']
        self.assertEqual(len(calls), 3)
        for call in calls:
            self.assertEqual(call[5], 1)  # Ftyp = variable radius
            self.assertFalse(call[1] & 2)  # UniformRadius clear
            self.assertEqual(call[2], call[3])  # R2 = R1
            self.assertEqual(call[8].__class__, tuple) if call[8] is not None else None
        self.assertEqual([bool(c[1] & 4) for c in calls], [True, False, True])
        # candidate 1 passes Nothing arrays, 2 passes real ones, 3 gives PointRadiusArray the two radii
        self.assertIsNone(calls[0][9])
        self.assertIsNotNone(calls[1][9])
        self.assertEqual(len(calls[2][12]), 2)
        marks = [c[3] for c in app.calls if c[0] == 'Select4' and c[1] == 'Vertex']
        self.assertEqual(marks, [256, 256])

    def test_createfeature_route_sets_radii_on_the_end_vertices(self):
        row, probes, app = self.probes(variable_fillet_wants='createfeature')
        radii = [c for c in app.calls if c[0] == 'SetRadius']
        self.assertEqual([c[1] for c in radii], ['Vertex', 'Vertex'])
        self.assertEqual(sorted(round(c[2], 6) for c in radii), [0.001, 0.003])
        self.assertIn('CreateFeature', [c[0] for c in app.calls])
        self.assertFalse([c for c in app.calls if c[0] in ('AccessSelections', 'ModifyDefinition')])
        note = probes['createfeature-vertex-radii']['note']
        self.assertRegex(note, r'r0=ok r1=ok rb=(3/1|1/3)')
        self.assertTrue(note.endswith('ret=feature'), note)

    def test_failure_keeps_a_note_with_every_return(self):
        row, probes, app = self.probes(variable_fillet_calls_return_nothing=True, fillet_featuredata_nothing=True)
        self.assertEqual(row['status'], 'failed')
        for name in NAMES:
            entry = probes[name]
            self.assertFalse(entry['ok'])
            note = entry['note']
            self.assertLessEqual(len(note), 300)
            self.assertIn(name, note)
            self.assertIn('v0=(', note)
            self.assertTrue(note.endswith('ret=none'), note)
        self.assertIn('before call sel=1:E1', probes[NAMES[0]]['note'])
        self.assertIn('before call sel=3:E1,V256,V256', probes[NAMES[2]]['note'])
        self.assertIn('init=T mr=ok', probes[NAMES[3]]['note'])

    def test_old_route_without_probing_is_unchanged(self):
        self.probe_variable_fillet = False
        rows, app, entries = self.build(['P04d'], '34.4.0')
        self.assertEqual(rows['P04d']['status'], 'ok', rows['P04d'].get('error'))
        self.assertNotIn('probes', rows['P04d'])


class Round14Code(FilletBase):
    def test_no_modify_definition_or_access_selections_in_any_fillet_code(self):
        python = self.artifacts[PY]
        bas = self.artifacts[BAS]
        pieces = [between(python, '    def variable_fillet_candidate(', '    def fillet_data_counts('),
                  between(bas, 'Private Sub FilletStepNote(', 'Private Function YesNo(')]
        for piece in pieces:
            code = '\n'.join(line for line in piece.splitlines() if not line.strip().startswith(('#', "'", '"""')))
            for banned in ('ModifyDefinition', 'AccessSelections'):
                self.assertNotIn(banned, code)
        # CreateFeature is only in the one route that builds from feature data
        self.assertEqual(between(bas, 'Private Function VariableFilletCandidate(', 'End Function').count('CreateFeature('), 0)
        self.assertIn('doc.FeatureManager.CreateFeature(filletData)', between(bas, 'Private Function FilletCreateFeatureRoute(', 'End Function'))

    def test_vba_obeys_dispatch_and_lint_rules(self):
        bas = self.artifacts[BAS]
        validate_vba_dispatch(bas)
        self.assertEqual(bare_references(bas), [])
        for name in NAMES:
            self.assertIn('"%s"' % name, bas)
            self.assertIn("'%s'" % name, self.artifacts[PY])
        for old in DROPPED[:4]:
            self.assertNotIn('"%s"' % old, bas)
        self.assertIn('Pick vertices(i), True, 256', bas)
        self.assertIn('radii, zero, zero, zero, radii, zero, zero)', bas)
        self.assertIn('If Not IsFilletCandidate(probeCandidate) Then', bas)

    def test_every_new_vba_call_is_guarded(self):
        bas = self.artifacts[BAS]
        for helper in ('FilletStepNote(ByRef', 'FilletCreateFeatureRoute('):
            kind = 'Sub' if helper.startswith('FilletStepNote') else 'Function'
            body = between(bas, 'Private %s %s' % (kind, helper), 'End %s' % kind)
            self.assertIn('Err.Clear', body)
        self.assertIn('On Error Resume Next', between(bas, 'Private Function FilletCreateFeatureRoute(', 'End Function'))


if __name__ == '__main__':
    unittest.main()
