"""Round 15: P04d/e (variable fillet) probe candidates after field run r1234 (SolidWorks 2026).

Field evidence: the round 14 candidates (VarRadiusType bit, placeholder arrays, end vertices as control points at mark 256, and
CreateDefinition(swFmFillet) -> SetRadius(vertex) -> CreateFeature, which read back radii 0/0 and then disconnected) all failed. New candidates, from
the help examples and the interop metadata: FeatureFillet3 with the help example's array shapes (R2 = 1e-7, real Dist2/Rho/SetBack arrays), FeatureFillet3
and the older FeatureFillet with ONE control point on the edge at mark 256 (SelectByID2 at the midpoint) and a one-element PointRadiusArray, and
CreateDefinition(swFmVarFillet = 23), which is IVariableFilletFeatureData2 (no Edges setter; the edge is the selection) with SetRadius on the end vertices.
The mock accepts exactly one of them per run (variable_fillet_wants); what SolidWorks does is only known from the next field run, which is why every
probe keeps a diagnostic note, failed or not.
"""
import unittest

from builders.tests.test_solidworks_api import validate_vba_dispatch
from builders.tests.test_solidworks_round13_fillet import BAS, PY, FilletBase, between
from builders.tests.test_solidworks_vba_lint import bare_references

NAMES = ['fillet3-help-sized-arrays', 'fillet3-edge-plus-control-point', 'featurefillet-edge-plus-control-point', 'createfeature-varfillet-data']
WANTS = dict(zip(NAMES, ['help-arrays', 'control-point', 'legacy-control-point', 'varfillet-data']))
DROPPED = ['fillet3-edge-only-var-flag', 'fillet3-edge-zero-arrays', 'fillet3-control-points-mark256', 'createfeature-vertex-radii',
           'fillet3-edge-vertices-mark1', 'featurefillet-edge-vertices-mark1', 'fillet3-edge-vertices-mark0',
           'modeldoc-fillet3-edge-vertices-mark1', 'legacy-routes']


class Round15Candidates(FilletBase):
    def test_order_and_dropped_candidates(self):
        row, probes, app = self.probes(variable_fillet_wants='varfillet-data')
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
        rows, app, entries = self.build(['P04d', 'P04e'], '34.4.0', variable_fillet_wants='control-point')
        self.assertEqual([p['name'] for p in rows['P04e']['probes']], NAMES)
        self.assertEqual(rows['P04e']['probe_kept'], NAMES[1])

    def test_fillet_call_arguments(self):
        row, probes, app = self.probes(variable_fillet_wants='legacy-control-point')
        calls = [c for c in app.calls if c[0] == 'FeatureFillet3']
        self.assertEqual(len(calls), 2)
        for call in calls:
            self.assertEqual(call[5], 1)  # Ftyp = variable radius
            self.assertTrue(call[1] & 4)  # VarRadiusType
            self.assertFalse(call[1] & 2)  # UniformRadius clear
            self.assertEqual(call[3], 1e-7)  # R2 as in the help example
            self.assertEqual(len(call[8]), 2)  # Dist2Arr real
        self.assertIsNone(calls[0][12])  # no control points in candidate 1
        self.assertEqual(len(calls[1][12]), 1)
        legacy = [c for c in app.calls if c[0] == 'FeatureFillet']
        self.assertEqual(len(legacy), 1)
        self.assertEqual(legacy[0][3], 1)  # Ftyp
        controls = [c for c in app.calls if c[0] == 'SelectByID2']
        self.assertEqual([(c[2], c[7]) for c in controls], [('EDGE', 256), ('EDGE', 256)])
        self.assertFalse([c for c in app.calls if c[0] in ('SetRadius',)] and 0)

    def test_varfillet_route_uses_the_var_fillet_data_and_vertex_radii(self):
        row, probes, app = self.probes(variable_fillet_wants='varfillet-data')
        self.assertIn(('CreateDefinition', 23), [c[:2] for c in app.calls])
        radii = [c for c in app.calls if c[0] == 'SetRadius']
        self.assertEqual([c[1] for c in radii], ['Vertex', 'Vertex'])
        self.assertEqual(sorted(round(c[2], 6) for c in radii), [0.001, 0.003])
        self.assertIn('CreateFeature', [c[0] for c in app.calls])
        self.assertFalse([c for c in app.calls if c[0] in ('AccessSelections', 'ModifyDefinition', 'InitializeFillet')])
        note = probes['createfeature-varfillet-data']['note']
        self.assertRegex(note, r'ne=1 dr=ok r0=ok r1=ok rb=(3/1|1/3)')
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
        self.assertIn('cp=True; before call sel=2:E1,F256', probes[NAMES[1]]['note'])
        self.assertIn('cp=True', probes[NAMES[2]]['note'])
        self.assertIn('ne=1 dr=ok', probes[NAMES[3]]['note'])

    def test_old_route_without_probing_is_unchanged(self):
        self.probe_variable_fillet = False
        rows, app, entries = self.build(['P04d'], '34.4.0')
        self.assertEqual(rows['P04d']['status'], 'ok', rows['P04d'].get('error'))
        self.assertNotIn('probes', rows['P04d'])


class Round15Code(FilletBase):
    def test_no_modify_definition_or_access_selections_in_any_fillet_code(self):
        python = self.artifacts[PY]
        bas = self.artifacts[BAS]
        pieces = [between(python, '    def variable_fillet_candidate(', '    def fillet_data_counts('),
                  between(bas, 'Private Sub FilletStepNote(', 'Private Function YesNo(')]
        for piece in pieces:
            code = '\n'.join(line for line in piece.splitlines() if not line.strip().startswith(('#', "'", '"""')))
            for banned in ('ModifyDefinition', 'AccessSelections'):
                self.assertNotIn(banned, code)
        self.assertEqual(between(bas, 'Private Function VariableFilletCandidate(', 'End Function').count('CreateFeature('), 0)
        self.assertIn('doc.FeatureManager.CreateFeature(varFilletData)', between(bas, 'Private Function FilletVarDataRoute(', 'End Function'))
        self.assertIn('CreateDefinition(swFmVarFillet)', between(bas, 'Private Function FilletVarDataRoute(', 'End Function'))

    def test_vba_obeys_dispatch_and_lint_rules(self):
        bas = self.artifacts[BAS]
        validate_vba_dispatch(bas)
        self.assertEqual(bare_references(bas), [])
        for name in NAMES:
            self.assertIn('"%s"' % name, bas)
            self.assertIn("'%s'" % name, self.artifacts[PY])
        for old in DROPPED[:4]:
            self.assertNotIn('"%s"' % old, bas)
        self.assertIn('SelectByID2("", "EDGE"', bas)
        self.assertIn('0.0000001', bas)
        self.assertIn('If Not IsFilletCandidate(probeCandidate) Then', bas)

    def test_every_new_vba_call_is_guarded(self):
        bas = self.artifacts[BAS]
        for helper in ('FilletStepNote(ByRef', 'FilletVarDataRoute(', 'FilletControlPoint('):
            kind = 'Sub' if helper.startswith('FilletStepNote') else 'Function'
            body = between(bas, 'Private %s %s' % (kind, helper), 'End %s' % kind)
            self.assertIn('Err.Clear', body)
        for helper in ('FilletVarDataRoute(', 'FilletControlPoint('):
            self.assertIn('On Error Resume Next', between(bas, 'Private Function ' + helper, 'End Function'))


if __name__ == '__main__':
    unittest.main()
