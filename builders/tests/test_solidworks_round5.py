# F42 adds one design; counts and explicit gaps retain the existing coverage contract.
"""Round 5: base-flange fallback chain, variable-fillet feature data, Corner Relief,
chamfer reference face, equations, and the AddMate5 success value.

Run with TMPDIR set to a scratch directory; no CAD or pywin32 needed. The recording
mock checks dispatch signatures, enums and call order. It is not a kernel: where a test
needs SolidWorks to misbehave (return Nothing, put the chamfer on the wrong face,
ignore an equation) it injects exactly that.
"""
from builders.gen.emit_solidworks import BUILDER_VERSION
import math
import unittest
from unittest.mock import patch

from builders.mock import solidworks_com as sw
from builders.mock.solidworks_signatures import METHODS, PROPERTIES, validate_call
from builders.tests.test_solidworks_api import validate_vba_dispatch
from builders.tests.test_solidworks import lint_vba
from builders.tests.test_solidworks_round4 import Round4Base

CORNER = ('S03a', 'S03b', 'S03c', 'S03d', 'S03e', 'S03f', 'S05a')


class MateSuccessTests(Round4Base):
    def test_add_mate5_success_is_swAddMateError_NoError_equal_one(self):
        ids = ('P01a', 'P02a', 'A02a')
        rows, app, entries = self.build(ids, mate_error=1)
        self.assertEqual(rows['A02a']['status'], 'ok', rows['A02a'])
        for errors in (0, 4):
            rows, app, entries = self.build(ids, mate_error=errors)
            self.assertEqual(rows['A02a']['status'], 'failed')
            self.assertIn('AddMate5 error %d' % errors, rows['A02a']['error'])


class BaseFlangeChainTests(Round4Base):
    def flange_calls(self, app):
        return self.calls(app, 'InsertSheetMetalBaseFlange2')

    def test_first_call_is_the_corrected_nineteen_arguments(self):
        rows, app, entries = self.build(('S01a',), '34.4.0')
        self.assertEqual(rows['S01a']['status'], 'ok', rows['S01a'])
        (call,) = self.flange_calls(app)
        self.assertEqual(len(call), 20)
        # Thickness, ThickenDir, Radius, ExtrudeDist1, ExtrudeDist2, FlipExtruDir, EndCondition1/2 (Blind),
        # DirToUse 1, allowance, UseDefaultRelief True, Rectangular, ..., Merge True, FeatScope/AutoSelect False.
        self.assertEqual(call[1:10], (.002, False, .001, .01, 0.0, False, 0, 0, 1))
        self.assertEqual(call[10], ('KFactor', 2, .44))
        self.assertEqual(call[11:13], (True, 1))
        self.assertEqual(call[16:20], (True, True, False, False))  # UseReliefRatio, Merge, UseFeatScope, UseAutoSelect
        self.assertFalse([m for m in rows['S01a']['mitigations'] if m.startswith('baseflange')])

    def test_nothing_then_the_doc_example_shape_then_k_factor_by_modify_definition(self):
        rows, app, entries = self.build(('S01a',), '34.4.0', baseflange_nothing_calls=1)
        self.assertEqual(rows['S01a']['status'], 'ok', rows['S01a'])
        first, second = self.flange_calls(app)
        self.assertEqual(second[9], 0)               # DirToUse of the example
        self.assertEqual(second[10], None)           # no allowance object: Nothing
        self.assertEqual(second[11:13], (True, 1))
        self.assertEqual(second[16:20], (False, True, False, False))
        self.assertIn(('ModifyDefinition', 'SheetMetal', 'SheetMetalFeatureData'), app.calls)
        self.assertEqual(rows['S01a']['mitigations']['baseflange-doc-example'],
                         {'count': 1, 'primary_failed': 1, 'fallback_ok': 1})
        check = next(e for e in entries if e['step'] == 'expect check')
        self.assertIn('k_factor=0.44', check['Err.Description'])

    def test_doc_example_without_the_k_factor_fails_instead_of_passing_a_wrong_sheet(self):
        rows, app, entries = self.build(('S01a',), '34.4.0', baseflange_nothing_calls=1, modify_definition_fails=True)
        self.assertEqual(rows['S01a']['status'], 'failed')
        # Round 21: judged by the read-back, with every rung named.
        self.assertIn('the K-factor 0.44 did not take on the Sheet-Metal feature after the doc-example base flange', rows['S01a']['error'])
        self.assertIn('members of the Sheet-Metal data: ModifyDefinition returned False, read back Type=1 KFactor=0.5', rows['S01a']['error'])

    def test_two_nothings_reach_the_feature_data_route(self):
        rows, app, entries = self.build(('S01a',), '34.4.0', baseflange_nothing_calls=2)
        self.assertEqual(rows['S01a']['status'], 'ok', rows['S01a'])
        self.assertIn(('CreateDefinition', 34), app.calls)
        create = next(c for c in app.calls if c[0] == 'CreateFeature' and c[1] == 'BaseFlangeFeatureData')
        self.assertEqual(dict(create[2]), {'BendRadius': .001, 'ReverseThickness': False, 'Thickness': .002, 'UseGaugeTable': False})
        self.assertIn(('InitializeBaseFlange', False, True, 1, 0.5), app.calls)
        self.assertEqual(rows['S01a']['mitigations']['baseflange-featuredata'],
                         {'count': 1, 'primary_failed': 1, 'fallback_ok': 1})
        self.assertEqual(rows['S01a']['mitigations']['baseflange-doc-example'],
                         {'count': 1, 'primary_failed': 1, 'fallback_ok': 0})
        check = next(e for e in entries if e['step'] == 'expect check')
        self.assertIn('k_factor=0.44', check['Err.Description'])

    def test_all_three_failing_reports_every_attempt(self):
        rows, app, entries = self.build(('S01a',), '34.4.0', baseflange_nothing_calls=9, basefeature_nothing=True)
        self.assertEqual(rows['S01a']['status'], 'failed')
        error = rows['S01a']['error']
        for text in ('corrected call', 'doc-example shape', 'CreateFeature(IBaseFlangeFeatureData) returned no feature',
                     'Thickness(m)=0.002', 'Radius(m)=0.001', 'KFactor=0.44', 'DirToUse=1', 'DirToUse=0'):
            self.assertIn(text, error)
        self.assertEqual(rows['S01a']['files'], [])

    def test_wrong_thickness_side_retry_still_works_after_a_fallback(self):
        rows, app, entries = self.build(('S01a',), '34.4.0', baseflange_nothing_calls=1, thicken_wrong_first=True)
        self.assertEqual(rows['S01a']['status'], 'ok', rows['S01a'])
        self.assertEqual([c[2] for c in self.flange_calls(app)], [False, False, True])
        self.assertEqual(self.calls(app, 'EditUndo2'), [('EditUndo2', 1)])

    def test_vba_has_the_same_three_attempts(self):
        # Round 20b moved the feature-data attempt and the K-factor step into BaseFlangeByData and SetSheetKFactor (and added a fourth attempt); round 21 moved the ModifyDefinition into ModifySheetK.
        macro = self.artifacts['builders/dist/solidworks/FixtureBuilder.bas']
        body = ''.join(macro.split('Private %s' % name, 1)[1].split('End ' + name.split()[0], 1)[0]
                       for name in ('Function BaseFlangeFeature(', 'Function BaseFlangeByData(', 'Sub SetSheetKFactor(', 'Function ModifySheetK('))
        for text in ('RecordMitigation "baseflange-doc-example", True, True', 'RecordMitigation "baseflange-featuredata", True, True',
                     'InsertSheetMetalBaseFlange2(thickness, reverseSide, radius, 0.01, 0#, False, swEndCondBlind, swEndCondBlind, 1, allowance, True',
                     'swEndCondBlind, swEndCondBlind, 0, Nothing, True', 'CreateDefinition(swFmBaseFlange)',
                     'sheet.ModifyDefinition(sheetData, doc, Nothing)', 'Base flange failed " & ways & " ways: "'):
            self.assertIn(text, body)


class VariableFilletFeatureDataTests(Round4Base):
    def nothing(self, *args):
        return None

    def test_feature_data_route_when_both_fillet3_shapes_return_nothing(self):
        with patch.object(sw.FeatureManager, 'FeatureFillet3', self.nothing):
            rows, app, entries = self.build(('P04d',), '34.4.0')
        self.assertEqual(rows['P04d']['status'], 'ok', rows['P04d'])
        self.assertIn(('CreateDefinition', 1), app.calls)
        self.assertIn(('InitializeFillet', 1), app.calls)
        self.assertEqual([c[2] for c in self.calls(app, 'SetRadius')], [.001, .003])
        self.assertEqual(rows['P04d']['mitigations']['fillet-variable-featuredata'],
                         {'count': 1, 'primary_failed': 1, 'fallback_ok': 1})

    def test_failure_names_all_three_attempts(self):
        with patch.object(sw.FeatureManager, 'FeatureFillet3', self.nothing):
            rows, app, entries = self.build(('P04d',), '34.4.0', fillet_featuredata_nothing=True)
        error = rows['P04d']['error']
        self.assertEqual(rows['P04d']['status'], 'failed')
        for text in ('first call: options=33', 'doc-example retry (options 195, arrays 0)', 'featuredata: Type=VariableRadius',
                     'CreateFeature(ISimpleFilletFeatureData2) returned no feature'):
            self.assertIn(text, error)

    def test_an_item_that_is_not_a_vertex_is_refused_not_guessed(self):
        with patch.object(sw.FeatureManager, 'FeatureFillet3', self.nothing), \
             patch.object(sw.SimpleFilletFeatureData2, 'GetFilletItemAtIndex', lambda self, i: sw.Face(self.app)):
            rows, app, entries = self.build(('P04d',), '34.4.0')
        self.assertEqual(rows['P04d']['status'], 'failed')
        self.assertIn('is not a vertex', rows['P04d']['error'])
        self.assertEqual(self.calls(app, 'SetRadius'), [])

    def test_wrong_item_count_is_refused(self):
        with patch.object(sw.FeatureManager, 'FeatureFillet3', self.nothing), \
             patch.object(sw.SimpleFilletFeatureData2, 'FilletItemsCount', property(lambda self: 3)):
            rows, app, entries = self.build(('P04d',), '34.4.0')
        self.assertEqual(rows['P04d']['status'], 'failed')
        self.assertIn('reports 3 fillet items for one edge', rows['P04d']['error'])

    def test_vba_route(self):
        macro = self.artifacts['builders/dist/solidworks/FixtureBuilder.bas']
        body = macro.split('Private Function VariableFilletFeatureData(', 1)[1].split('End Function', 1)[0]
        for text in ('RecordMitigation "fillet-variable-featuredata", True, True', 'CreateDefinition(swFmFillet)',
                     'Initialize(swFeatureFilletType_VariableRadius)', 'filletData.SetRadius filletItem',
                     'is not a vertex'):
            self.assertIn(text, body)
        self.assertIn('If feature Is Nothing Then Set feature = VariableFilletFeatureData(segment, radii, ', macro)


class CornerReliefTests(Round4Base):
    def test_every_recipe_builds_on_2022_and_later(self):
        for revision in ('30.0.0', '34.4.0'):
            rows, app, entries = self.build(CORNER, revision)
            for design_id in CORNER:
                self.assertEqual(rows[design_id]['status'], 'ok', (revision, rows[design_id]))
            self.assertEqual(len(self.calls(app, 'CollectAllCorners')), 28)  # four candidates each (round 10)

    def test_flange_corner_gap_relief_type_and_size(self):
        rows, app, entries = self.build(('S03a', 'S03b', 'S03c', 'S03d', 'S03e'), '34.4.0')
        calls = [c for c in app.calls if c[0] in ('AddEdges', 'CollectAllCorners', 'InitializeCornerRelief')]
        self.assertEqual([c for c in calls if c[0] == 'CollectAllCorners'],
                         [('CollectAllCorners', t) for t in (0, 1, 3, 0, 0) for _ in range(4)])  # round, square, tear, round, round
        self.assertEqual([c for c in calls if c[0] == 'InitializeCornerRelief'], [('InitializeCornerRelief', 0)] * 20)
        self.assertEqual({c[1:] for c in calls if c[0] == 'AddEdges'}, {(2, 2)})
        puts = [(m, a[0]) for o, m, a, access in app.dispatch_calls if access == 'put' and o in ('IEdgeFlangeFeatureData', 'ISMCornerReliefData')]
        gaps = [v for m, v in puts if m == 'GapDistance']
        self.assertEqual(gaps, [g for g in (.0005, .0005, .0005, .0005, .0008) for _ in range(4)])  # four candidates each
        # Round 10: one slot dimension per relief type: round SlotWidth, square SlotLength, tear none.
        self.assertEqual([v for m, v in puts if m == 'SlotWidth'], [v for v in (.004, .005, .004) for _ in range(4)])
        self.assertEqual([v for m, v in puts if m == 'SlotLength'], [.004] * 4)
        self.assertEqual([v for m, v in puts if m == 'RatioToThickness'], [False] * 16)
        relief_call = [c for c in app.calls if c[0] == 'CreateFeature' and c[1] == 'CornerReliefFeatureData']
        self.assertEqual(len(relief_call), 20)
        notes = [e['Err.Description'] for e in entries if e['step'] == 'option' and 'corner relief' in e['Err.Description']]
        self.assertEqual(len(notes), 20)
        self.assertIn('SlotWidth of each corner', notes[0])
        self.assertIn('SlotLength of each corner', notes[4])
        self.assertIn('tear relief has no size', notes[8])

    def test_bend_relief_and_flat_pattern_variants(self):
        rows, app, entries = self.build(('S03f', 'S05a'), '34.4.0')
        self.assertEqual(rows['S05a']['status'], 'ok')
        # S03f's obround bend relief goes to the edge flange as before.
        flange = next(c for c in app.calls if c[0] == 'CreateFeature' and c[1] == 'EdgeFlangeFeatureData')
        self.assertEqual(dict(flange[2])['AutoReliefType'], 3)

    def test_older_than_2022_is_not_scripted_with_the_reason_and_no_document(self):
        rows, app, entries = self.build(CORNER, '29.0.0')
        for design_id in CORNER:
            self.assertEqual(rows[design_id]['status'], 'not_scripted')
            self.assertIn('Corner Relief feature (ICornerReliefFeatureData) needs SolidWorks 2022 (revision 30) or newer; this is revision 29',
                          rows[design_id]['error'])
        self.assertEqual(self.calls(app, 'NewDocument'), [])
        macro = self.artifacts['builders/dist/solidworks/FixtureBuilder.bas']
        self.assertIn('Case %d: If major < 30 Then VersionGate = ' % [d['id'] for d in self.designs].index('S03a'), macro)

    def test_corner_collection_error_is_named(self):
        rows, app, entries = self.build(('S03a',), '34.4.0', corner_relief_error=3)
        self.assertEqual(rows['S03a']['status'], 'failed')
        self.assertIn('CollectAllCorners returned swCornerReliefError_e 3', rows['S03a']['error'])
        self.assertIn('ReliefType=0', rows['S03a']['error'])

    def test_no_corners_and_no_feature_fail(self):
        rows, app, entries = self.build(('S03a',), '34.4.0', corner_relief_nothing=True)
        self.assertEqual(rows['S03a']['status'], 'failed')
        self.assertIn('CreateFeature(corner relief) returned no feature', rows['S03a']['error'])
        with patch.object(sw.CornerReliefFeatureData, 'CollectAllCorners', lambda self, t, c: (setattr(c, 'value', ()) or 0)):
            rows, app, entries = self.build(('S03a',), '34.4.0')
        self.assertEqual(rows['S03a']['status'], 'failed')
        self.assertIn('found no corners', rows['S03a']['error'])

    def test_a_size_that_did_not_stick_fails(self):
        def fresh(self, relief_type, corners):
            self.app.record('CollectAllCorners', relief_type)
            corners.value = tuple(sw.SMCornerReliefData(self.app, i, relief_type) for i in range(self.app.flange_corner_count))
            self.corners = list(corners.value)
            for corner in corners.value:
                corner.__class__ = type('Stuck', (sw.SMCornerReliefData,), {'SlotWidth': property(lambda s: 0.0, lambda s, v: None)})
            return 0
        with patch.object(sw.CornerReliefFeatureData, 'CollectAllCorners', fresh):
            rows, app, entries = self.build(('S03a',), '34.4.0')
        self.assertEqual(rows['S03a']['status'], 'failed')
        self.assertIn('kept SlotWidth=0, not the requested 0.004', rows['S03a']['error'])

    def test_preflight_refuses_what_is_not_mapped(self):
        by_id = {d['id']: d for d in self.designs}
        flange = next(o for o in by_id['S03a']['ops'] if o.get('action') == 'flange')
        for change, text in (({'width_type': 'width'}, 'part-width flanges'), ({'corner_relief': 'square2'}, 'corner relief shape'),
                             ({'corner_gap': 'default'}, 'corner_gap must be a number')):
            design = dict(by_id['S03a'], ops=[o if o is not flange else dict(o, app=dict(o['app'], **change)) for o in by_id['S03a']['ops']])
            with self.subTest(change=change), self.assertRaisesRegex(self.scope['NotScripted'], text):
                self.scope['preflight'](design)

    def test_vba_calls(self):
        macro = self.artifacts['builders/dist/solidworks/FixtureBuilder.bas']
        body = macro.split('Private Function CornerReliefFeature(', 1)[1].split('End Function', 1)[0]
        for text in ('CreateDefinition(swFmCornerRelief)', 'Initialize(swCornerReliefBendType_TwoBend)',
                     'CollectAllCorners(reliefType, corners)', 'CheckCornerSize cornerItem',
                     'cornerItem.SlotWidth = sizeValue', 'cornerItem.SlotLength = sizeValue'):
            self.assertIn(text, body)
        self.assertIn('kept " & memberName', macro)
        self.assertIn('flangeData.GapDistance = cornerGap', macro)
        build = macro.split('Private Sub Build%d()' % [d['id'] for d in self.designs].index('S03a'), 1)[1].split('End Sub', 1)[0]
        self.assertIn('FlangeFeature(2, ', build)
        self.assertIn('MultiEdgeLength(0.02#, 0.002#, True)', build)
        self.assertIn('CornerReliefFeature(0, 0.004#, "round", 0.0005#)', build)


class ChamferReferenceFaceTests(Round4Base):
    def test_distance_runs_along_the_reference_face_and_flip_moves_it(self):
        rows, app, entries = self.build(('P05e', 'P05f'), '34.4.0')
        self.assertEqual({k: v['status'] for k, v in rows.items()}, {'P05e': 'ok', 'P05f': 'ok'}, rows)
        chamfers = self.calls(app, 'InsertFeatureChamfer')
        self.assertEqual(len(chamfers), 2)
        self.assertEqual([c[1:4] for c in chamfers], [(4, 1, .002), (5, 1, .002)])
        self.assertAlmostEqual(chamfers[0][4], math.radians(30))
        self.assertNotIn('chamfer-ref-face-flip-retry', rows['P05e']['mitigations'])

    def test_a_chamfer_on_the_wrong_face_is_deleted_and_rebuilt_flipped(self):
        rows, app, entries = self.build(('P05e',), '34.4.0', chamfer_flip_inverted=True)
        self.assertEqual(rows['P05e']['status'], 'ok', rows['P05e'])
        self.assertEqual([c[1] for c in self.calls(app, 'InsertFeatureChamfer')], [4, 5])
        self.assertEqual(len(self.calls(app, 'DeleteSelection2')), 1)
        self.assertEqual(rows['P05e']['mitigations']['chamfer-ref-face-flip-retry'],
                         {'count': 1, 'primary_failed': 1, 'fallback_ok': 1})

    def test_a_measurement_that_matches_neither_orientation_fails(self):
        original = sw.Face.GetClosestPointOn
        def off_by_half_a_millimetre(face, x, y, z):
            # Only the old-edge probe is wrong; the selector lookups of the face stay exact.
            return (x, y - 0.0005, z, 0, 0) if abs(y - 0.015) < 1e-9 else original(face, x, y, z)
        with patch.object(sw.Face, 'GetClosestPointOn', off_by_half_a_millimetre):
            rows, app, entries = self.build(('P05e',), '34.4.0')
        self.assertEqual(rows['P05e']['status'], 'failed')
        self.assertIn('the reference face is 0.0005 m from the chamfered edge, expected 0.002 m', rows['P05e']['error'])
        self.assertEqual(len(self.calls(app, 'InsertFeatureChamfer')), 1)

    def test_other_chamfer_modes_do_not_take_a_reference_face(self):
        design = dict(id='x', scripted=True, ops=[dict(kind='chamfer', edge={'edge': {'through': [0, 0, 0], 'dir': 'X'}},
                      ref_face={'face': {'contains': [0, 0, 0], 'normal': '+Z'}}, mode='two_distances', d1=1, d2=2)])
        with self.assertRaisesRegex(self.scope['NotScripted'], 'only implemented for the distance_angle mode'):
            self.scope['preflight'](design)
        design['ops'][0].update(mode='distance_angle', angle=30, ref_face={'face': {'contains': [0, 0, 5], 'normal': '+Z'}})
        with self.assertRaisesRegex(self.scope['NotScripted'], 'does not contain the chamfer edge'):
            self.scope['preflight'](design)

    def test_vba(self):
        macro = self.artifacts['builders/dist/solidworks/FixtureBuilder.bas']
        body = macro.split('Private Function ChamferByReferenceFace(', 1)[1].split('End Function', 1)[0]
        for text in ('swChamferAngleDistance', 'RecordMitigation "chamfer-ref-face-flip-retry", True, True',
                     'DeleteSelection2(0)', 'face.GetClosestPointOn(ex, ey, ez)'):
            self.assertIn(text, body)


class EquationTests(Round4Base):
    def test_global_variable_and_driven_dimensions(self):
        rows, app, entries = self.build(('P12a', 'P12b'), '34.4.0')
        self.assertEqual({k: v['status'] for k, v in rows.items()}, {'P12a': 'ok', 'P12b': 'ok'}, rows)
        equations = [(c[2], c[3]) for c in app.calls if c[0] == 'AddEquation']
        self.assertEqual([e[0] for e in equations[:3]], ['"plate_w" = 20.0mm', '"D1@Sketch1" = "plate_w"', '"D1@Boss-Extrude1" = "plate_w"/2'])
        self.assertEqual(equations[3][0], '"plate_w" = 25.0mm')
        self.assertTrue(all(solve is True for _, solve in equations))
        self.assertTrue(all(c[1] == i % 3 for i, c in enumerate(c for c in app.calls if c[0] == 'AddEquation')))

    def test_a_rejected_equation_fails(self):
        rows, app, entries = self.build(('P12a',), '34.4.0', equation_rejected='Boss-Extrude1')
        self.assertEqual(rows['P12a']['status'], 'failed')
        self.assertIn('IEquationMgr.Add2 rejected the equation "D1@Boss-Extrude1" = "plate_w"', rows['P12a']['error'])

    def test_an_equation_that_does_not_drive_its_dimension_fails(self):
        rows, app, entries = self.build(('P12b',), '34.4.0', equations_not_applied=True)
        self.assertEqual(rows['P12b']['status'], 'failed')
        self.assertIn('equation did not drive its dimension: extrude depth', rows['P12b']['error'])
        self.assertIn('dimension is 0 m, expected 0.0125 m', rows['P12b']['error'])

    def test_preflight_refuses_unknown_names_and_other_expression_keys(self):
        parameter = dict(kind='app_specific', app='solidworks', op='parameter', params=dict(name='w', value=20, units='mm'))
        sketch = dict(kind='sketch', plane='XY', entities=[dict(type='rect_center', c=[0, 0, 0], w=20, h=30)], dims=True)
        for key, expression, text in (('width_expression', 'other', 'undefined parameter other'),
                                      ('width_expression', 'w; 1', 'characters other than'),
                                      ('radius_expression', 'w', 'only width_expression on a rectangle sketch')):
            design = dict(id='x', scripted=True, ops=[parameter, dict(sketch, **{key: expression})])
            with self.subTest(key=key, expression=expression), self.assertRaisesRegex(self.scope['NotScripted'], text):
                self.scope['preflight'](design)
        bad = dict(parameter, params=dict(name='w', value=20, units='in'))
        with self.assertRaisesRegex(self.scope['NotScripted'], 'units mm'):
            self.scope['preflight'](dict(id='x', scripted=True, ops=[bad]))

    def test_vba(self):
        macro = self.artifacts['builders/dist/solidworks/FixtureBuilder.bas']
        build = macro.split('Private Sub Build%d()' % [d['id'] for d in self.designs].index('P12a'), 1)[1].split('End Sub', 1)[0]
        self.assertIn('AddEquation "\\"plate_w\\" = 20.0mm"'.replace('\\"', '""'), build)
        self.assertIn('DriveDimension widthDimension, """plate_w""", 0.02#, "sketch width"', build)
        self.assertIn('DriveDimension display.GetDimension2(0), """plate_w""/2", 0.01#, "extrude depth"', build)
        self.assertIn('equations.Add2(equations.GetCount(), text, True)', macro)
        self.assertIn('    VerifyEquations\n', macro)


class SignaturesAndRegressionTests(Round4Base):
    def test_every_round5_call_the_mock_saw_is_in_the_independent_table(self):
        ids = ('S01a', 'P04d', 'P05f', 'P12a') + CORNER
        dispatched = []
        for nothing in (1, 2):  # 1: the doc-example shape + ModifyDefinition; 2: the feature-data route
            with patch.object(sw.FeatureManager, 'FeatureFillet3', lambda self, *a: None):
                rows, app, entries = self.build(ids, '34.4.0', baseflange_nothing_calls=nothing)
            for design_id in ids:
                self.assertEqual(rows[design_id]['status'], 'ok', rows[design_id])
            dispatched += app.dispatch_calls
        seen = {(o, m) for o, m, a, access in dispatched}
        for owner, member in (('IFeature', 'ModifyDefinition'), ('IFeatureManager', 'CreateDefinition'),
                              ('IBaseFlangeFeatureData', 'Initialize'), ('ISimpleFilletFeatureData2', 'Initialize'),
                              ('ISimpleFilletFeatureData2', 'SetRadius'), ('ISimpleFilletFeatureData2', 'GetFilletItemAtIndex'),
                              ('ICornerReliefFeatureData', 'Initialize'), ('ICornerReliefFeatureData', 'CollectAllCorners'),
                              ('IEquationMgr', 'Add2'),
                              ('IEquationMgr', 'GetCount'), ('IModelDoc2', 'GetEquationMgr'), ('IFeature', 'GetFirstDisplayDimension')):
            self.assertIn((owner, member), seen)
        for owner, member, args, access in dispatched:
            if access == 'method':
                validate_call(owner, member, args)
        for owner, name in (('IBaseFlangeFeatureData', 'ReverseThickness'), ('ISMCornerReliefData', 'SlotLength'),
                            ('IEdgeFlangeFeatureData', 'GapDistance'), ('ISimpleFilletFeatureData2', 'Edges'),
                            ('ISheetMetalFeatureData', 'KFactor'), ('IDimension', 'FullName')):
            self.assertIn(name, PROPERTIES[owner])

    def test_vba_lint_and_independent_dispatch(self):
        macro = self.artifacts['builders/dist/solidworks/FixtureBuilder.bas']
        lint_vba(macro)
        validate_vba_dispatch(macro)
        self.assertIn(f'Private Const BUILDER_VERSION As String = "{BUILDER_VERSION}"', macro)

    def test_everything_scripted_before_round_5_still_builds(self):
        rows, app, entries = self.build([d['id'] for d in self.designs], '34.4.0')
        ok = {i for i, r in rows.items() if r['status'] == 'ok'}
        self.assertEqual(len(ok), 189)  # A27a/b add two scripted designs.  # P04f-h scripted.
        self.assertEqual(len(ok - set(CORNER) - {'P05e', 'P05f', 'P12a', 'P12b', 'W07a'}), 177)  # A27a/b remain scripted.  # W07a: construction sketch, added after round 5  # P04f-h scripted.
        self.assertFalse([r for r in rows.values() if r['status'] == 'failed'])
        still = {i for i, r in rows.items() if r['status'] == 'not_scripted'}
        # Round 9 scripted W01a to W01h (helix and spiral); four sheet-metal recipes remain.
        # Round 19b scripted A20 to A24 and A26 (15 designs), so only the four sheet-metal recipes remain.
        # P17a-f remain not scripted: the thread adapters are not implemented.
        # P04f, P04g and P04h moved to scripted feature suppression.
        self.assertEqual(still, {'P33a', 'P17a', 'P17b', 'P17c', 'P17d', 'P17e', 'P17f', 'F42a', 'S02i', 'S04c', 'S04d', 'S04e', 'D10a', 'D11a', 'D12a', 'D13a', 'D14a', 'D15a', 'D16a', 'D17a', 'D18a', 'D19a'})


if __name__ == '__main__':
    unittest.main()
