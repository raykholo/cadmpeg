"""Round 21: the field run of 2026.11.24.4 on SolidWorks 2021 (revision 29): 110 recipes ok, 31 failed, 11 not scripted.

The base flange now builds on 2021 (IBaseFlangeFeatureData has no Initialize: the members are set directly). What was left, and the field facts
the mock now models (so the builder as it was fails these tests):
  1. K-FACTOR (S01a/b, S02h, S06a-d, S07a-c, S13a-d): "sheet k_factor 0.5, expected 0.44". ModifyDefinition on the Sheet-Metal feature with
     BendAllowanceType and KFactor set returned and changed nothing, and nothing was logged (flag sw2021_sheet_metal; app.kfactor_takes names the one
     place a K-factor can be put: 'allowance_object', 'data', 'baseflange_modify' or 'none').
  2. EDGE FLANGE (S02a-g, S02j, S04a/b/f/g): CreateFeature(edge flange) returned no feature (sw2021_sheet_metal; app.edgeflange_data_nothing counts
     the CreateFeature calls that answer Nothing, app.edgeflange_legacy_nothing makes InsertSheetMetalEdgeFlange2 answer Nothing too).
  3. A20 MIRROR: "A20a: Name2 Err 9 Subscript out of range", mitigations none, nothing else in the log (app.mirror_dangling_handles: a component handle
     whose Name2 raises is in the answer and in the top-level list).
  4. A24 FLEXIBLE DRAG: the pin handle that was moved belongs to the subassembly document's own tree: it reads the local transform and box and moving
     it moves nothing in the top assembly (app.subassembly_child_handles).
"""
import re
import unittest
from unittest.mock import patch

from builders.mock import solidworks_com as sw
from builders.mock.solidworks_signatures import METHODS, VOID_METHODS, validate_call
from builders.tests.test_solidworks import lint_vba
from builders.tests.test_solidworks_api import validate_vba_dispatch
from builders.tests.test_solidworks_round19b_asm import Round19bBase
from builders.tests.test_solidworks_round4 import Round4Base

REVISION = '29.1.0'
RADIANS_90 = 1.5707963267948966


def vba_body(macro, name):
    return re.split(r'\bEnd (?:Function|Sub)\b', macro.split('Private ' + name, 1)[1], maxsplit=1)[0]


class KFactor2021(Round4Base):
    def lines(self, entries, step, recipe='S01a'):
        return [e['Err.Description'] for e in entries if e['recipe'] == recipe and e['step'] == step]

    def test_the_old_members_only_route_leaves_the_default_in_the_mock_as_in_the_field(self):
        # The code as it stood: BendAllowanceType and KFactor on the Sheet-Metal data, ModifyDefinition (True), no read-back, nothing logged.
        def members_only(builder, k, what):
            sheet = sw_find(builder.doc, 'SheetMetal')
            data = sheet.GetDefinition()
            data.AccessSelections(builder.doc, None)
            data.BendAllowanceType = 2
            data.KFactor = k
            modified = sheet.ModifyDefinition(data, builder.doc, None)
            data.ReleaseSelectionAccess()
            self.assertTrue(modified)

        def sw_find(doc, wanted):
            feature = doc.FirstFeature()
            while feature is not None and feature.GetTypeName2() != wanted:
                feature = feature.GetNextFeature()
            return feature

        with patch.object(self.scope['Builder'], 'set_sheet_k_factor', members_only):
            rows, app, entries = self.build(('S01a',), REVISION, sw2021_sheet_metal=True)
        self.assertEqual(rows['S01a']['status'], 'failed')
        self.assertIn('Result differs from expect.json'.lower(), rows['S01a']['error'].lower())
        self.assertIn('sheet k_factor 0.5, expected 0.44', rows['S01a']['error'])
        # and nothing logged about the Sheet-Metal feature (the field's other complaint): only the two refused calls on the base flange data
        # Round 23: two lines more, the OverrideKFactor and KFactor members tried on the data (the patched ladder still runs KFactorOnData).
        self.assertEqual(len(self.lines(entries, 'k-factor')), 4)

    def test_the_allowance_object_route_takes_it_and_every_step_is_logged_with_its_read_back(self):
        rows, app, entries = self.build(('S01a',), REVISION, sw2021_sheet_metal=True)
        self.assertEqual(rows['S01a']['status'], 'ok', rows['S01a'])
        mitigations = rows['S01a']['mitigations']
        self.assertEqual(mitigations['baseflange-kfactor-on-data'], {'count': 1, 'primary_failed': 1, 'fallback_ok': 0})
        self.assertEqual(mitigations['sheetmetal-kfactor-allowance-object'], {'count': 1, 'primary_failed': 1, 'fallback_ok': 1})
        self.assertNotIn('baseflange-kfactor-modify', mitigations)
        self.assertIn('k_factor=0.44', next(e for e in entries if e['step'] == 'expect check')['Err.Description'])
        lines = self.lines(entries, 'k-factor')
        self.assertEqual(lines, [
            "IBaseFlangeFeatureData.SetCustomBendAllowance raised AttributeError: Object doesn't support this property or method: SetCustomBendAllowance",
            "IBaseFlangeFeatureData.GetCustomBendAllowance raised AttributeError: Object doesn't support this property or method: GetCustomBendAllowance",
            # Round 23: the pre-2022 members of the base flange data are tried after the two allowance calls (both exist on the mock).
            'IBaseFlangeFeatureData.OverrideKFactor returned None',
            'IBaseFlangeFeatureData.KFactor returned None',
            'base flange built without Initialize: the Sheet-Metal feature reads Type=1 KFactor=0.5, wanted K-factor 0.44',
            'members of the Sheet-Metal data: AccessSelections returned True',
            'members of the Sheet-Metal data: ModifyDefinition returned True',
            'members of the Sheet-Metal data: read back Type=1 KFactor=0.5',
            'sheetmetal-kfactor-allowance-object: AccessSelections returned True',
            'sheetmetal-kfactor-allowance-object: allowance object set to Type=2 KFactor=0.44',
            'sheetmetal-kfactor-allowance-object: ModifyDefinition returned True',
            'sheetmetal-kfactor-allowance-object: read back Type=2 KFactor=0.44'])
        # The members were tried first (the mock ignored them), then the allowance object put back with SetCustomBendAllowance.
        self.assertIn(('SheetMetalMember', 'KFactor', 0.44), app.calls)
        self.assertEqual(self.calls(app, 'SetSheetBendAllowance'), [('SetSheetBendAllowance', 2, 0.44)])

    def test_rung_a_the_allowance_on_the_base_flange_data_before_createfeature(self):
        rows, app, entries = self.build(('S01a',), REVISION, sw2021_sheet_metal=True, kfactor_takes='data')
        self.assertEqual(rows['S01a']['status'], 'ok', rows['S01a'])
        mitigations = rows['S01a']['mitigations']
        self.assertEqual(mitigations['baseflange-kfactor-on-data'], {'count': 1, 'primary_failed': 1, 'fallback_ok': 1})
        self.assertNotIn('sheetmetal-kfactor-allowance-object', mitigations)
        self.assertNotIn(('ModifyDefinition', 'SheetMetal', 'SheetMetalFeatureData'), app.calls)
        lines = self.lines(entries, 'k-factor')
        self.assertEqual(lines[0], 'IBaseFlangeFeatureData.SetCustomBendAllowance returned None')
        self.assertEqual(lines[1], 'IBaseFlangeFeatureData.GetCustomBendAllowance returned Type=2 KFactor=0.44')
        # Round 23: the pre-2022 members are tried right after the two allowance calls, so the verdict line moves from index 2 to 4.
        self.assertEqual(lines[2], 'IBaseFlangeFeatureData.OverrideKFactor returned None')
        self.assertEqual(lines[3], 'IBaseFlangeFeatureData.KFactor returned None')
        self.assertEqual(lines[4], 'base flange built without Initialize: the K-factor 0.44 was taken from the allowance put on the feature data')

    def test_rung_c_the_base_flange_features_own_definition(self):
        rows, app, entries = self.build(('S01a',), REVISION, sw2021_sheet_metal=True, kfactor_takes='baseflange_modify')
        self.assertEqual(rows['S01a']['status'], 'ok', rows['S01a'])
        mitigations = rows['S01a']['mitigations']
        self.assertEqual(mitigations['baseflange-kfactor-on-data'], {'count': 1, 'primary_failed': 1, 'fallback_ok': 0})
        self.assertEqual(mitigations['sheetmetal-kfactor-allowance-object'], {'count': 1, 'primary_failed': 1, 'fallback_ok': 0})
        self.assertEqual(mitigations['baseflange-kfactor-modify'], {'count': 1, 'primary_failed': 1, 'fallback_ok': 1})
        self.assertIn(('ModifyDefinition', 'SMBaseFlange', 'BaseFlangeFeatureData'), app.calls)
        lines = self.lines(entries, 'k-factor')
        self.assertIn('sheetmetal-kfactor-allowance-object: read back Type=1 KFactor=0.5', lines)
        self.assertIn('baseflange-kfactor-modify: SetCustomBendAllowance returned None', lines)
        self.assertEqual(lines[-1], 'baseflange-kfactor-modify: read back Type=2 KFactor=0.44')

    def default_k(self):
        for design in self.designs:
            if design['id'] == 'S01a':
                design['expect']['solidworks_sheet']['k_factor'] = 0.5
                design['ops'][1]['app']['k_factor'] = 0.5

    def test_a_k_factor_equal_to_the_default_is_not_credited_to_rung_a(self):
        # 0.5 is what the Sheet-Metal feature holds anyway: the read-back after a SetCustomBendAllowance that was accepted proves nothing.
        self.default_k()
        rows, app, entries = self.build(('S01a',), REVISION, sw2021_sheet_metal=True, kfactor_takes='data')
        self.assertEqual(rows['S01a']['status'], 'ok', rows['S01a'])
        self.assertEqual(rows['S01a']['mitigations']['baseflange-kfactor-on-data'], {'count': 1, 'primary_failed': 1, 'fallback_ok': 0})
        self.assertIn('base flange built without Initialize: the K-factor 0.5 reads right but is unverified (k equals the default 0.5)', self.lines(entries, 'k-factor'))

    def test_rung_a_is_not_credited_when_the_call_on_the_data_raised(self):
        self.default_k()
        for design in self.designs:
            if design['id'] == 'S01a':
                design['expect']['solidworks_sheet']['k_factor'] = 0.44
                design['ops'][1]['app']['k_factor'] = 0.44
        # kfactor_takes 'allowance_object': the call on the data raises (no such member), the Sheet-Metal route takes it; no credit to rung a.
        rows, app, entries = self.build(('S01a',), REVISION, sw2021_sheet_metal=True)
        self.assertEqual(rows['S01a']['mitigations']['baseflange-kfactor-on-data']['fallback_ok'], 0)

    def test_when_every_rung_fails_the_error_says_which_were_tried_and_what_each_read_back(self):
        rows, app, entries = self.build(('S01a',), REVISION, sw2021_sheet_metal=True, kfactor_takes='none')
        self.assertEqual(rows['S01a']['status'], 'failed')
        error = rows['S01a']['error']
        for text in ('the K-factor 0.44 did not take on the Sheet-Metal feature after the base flange built without Initialize',
                     'members of the Sheet-Metal data: ModifyDefinition returned True, read back Type=1 KFactor=0.5',
                     'sheetmetal-kfactor-allowance-object: ModifyDefinition returned True, read back Type=1 KFactor=0.5',
                     'baseflange-kfactor-modify: SetCustomBendAllowance refused, ModifyDefinition returned True, read back Type=1 KFactor=0.5',
                     "baseflange-kfactor-modify: SetCustomBendAllowance raised AttributeError: Object doesn't support"):
            self.assertIn(text, error)
        for name in ('baseflange-kfactor-on-data', 'sheetmetal-kfactor-allowance-object', 'baseflange-kfactor-modify'):
            self.assertEqual(rows['S01a']['mitigations'][name], {'count': 1, 'primary_failed': 1, 'fallback_ok': 0}, name)
        self.assertEqual(rows['S01a']['files'], [])

    def test_a_good_revision_is_untouched(self):
        rows, app, entries = self.build(('S01a',), '34.4.0')
        self.assertEqual(rows['S01a']['status'], 'ok', rows['S01a'])
        self.assertEqual(self.lines(entries, 'k-factor'), [])
        self.assertFalse([m for m in rows['S01a']['mitigations'] if 'kfactor' in m])

    def test_every_recipe_that_failed_in_the_field_on_the_k_factor_now_passes(self):
        ids = ('S01a', 'S01b', 'S02h', 'S06a', 'S06b', 'S06c', 'S06d', 'S07a', 'S07b', 'S07c', 'S13a', 'S13b', 'S13c', 'S13d')
        by_id = {d['id']: d for d in self.designs}
        wanted = tuple(i for i in ids if i in by_id and by_id[i]['scripted'])
        self.assertGreaterEqual(len(wanted), 12)
        rows, app, entries = self.build(wanted, REVISION, sw2021_sheet_metal=True, edgeflange_legacy_nothing=False)
        for design_id in wanted:
            with self.subTest(design=design_id):
                self.assertEqual(rows[design_id]['status'], 'ok', rows[design_id])


class EdgeFlange2021(Round4Base):
    def lines(self, entries, recipe='S02a'):
        return [e['Err.Description'] for e in entries if e['recipe'] == recipe and e['step'] == 'edge flange']

    def test_when_the_data_route_answers_nothing_twice_the_older_insert_makes_the_flange(self):
        rows, app, entries = self.build(('S02a',), REVISION, sw2021_sheet_metal=True)
        self.assertEqual(rows['S02a']['status'], 'ok', rows['S02a'])
        mitigations = rows['S02a']['mitigations']
        self.assertEqual(mitigations['edgeflange-featuredata-no-initialize'], {'count': 1, 'primary_failed': 1, 'fallback_ok': 0})
        self.assertEqual(mitigations['edgeflange-legacy-insert'], {'count': 1, 'primary_failed': 1, 'fallback_ok': 1})
        self.assertEqual(len([c for c in app.calls if c[0] == 'CreateFeature' and c[1] == 'EdgeFlangeFeatureData']), 2)
        (call,) = self.calls(app, 'InsertSheetMetalEdgeFlange2')
        # FlangeEdges, SketchFeats, BooleanOptions (UseDefaultRadius 0x1 + UseDefaultRelief 0x80), FlangeAngle, FlangeRadius, BendPosition,
        # FlangeOffsetDist, ReliefType, FlangeReliefRatio, width, depth, FlangeSharpType, CustomBendAllowance (Nothing: the parent bend's).
        self.assertEqual(call[:4], ('InsertSheetMetalEdgeFlange2', 1, 1, 129))
        self.assertAlmostEqual(call[4], RADIANS_90)
        self.assertEqual(call[5:7], (0.0, 1))
        self.assertAlmostEqual(call[7], 0.02)
        self.assertEqual(call[8:], (1, 0.5, 0.0, 0.0, 1, None))
        for owner, member, args, access in app.dispatch_calls:
            if access == 'method':
                validate_call(owner, member, args)

    def test_every_attempt_and_the_data_setup_are_logged_as_they_happen(self):
        rows, app, entries = self.build(('S02a',), REVISION, sw2021_sheet_metal=True)
        lines = self.lines(entries)
        self.assertEqual(lines[0], 'IEdgeFlangeFeatureData.AddEdges returned 0 for 1 edge(s)')
        self.assertTrue(lines[1].startswith('attempt failed: CreateFeature(edge flange) returned no feature: OffsetDistance(m)=0.02 BendAngle(rad)=1.5708'), lines[1])
        self.assertIn('OffsetDimType=1 PositionType=1', lines[1])
        self.assertEqual(lines[2], 'EditRebuild3 returned True before the second try')
        self.assertEqual(lines[3], 'IEdgeFlangeFeatureData.AddEdges returned 0 for 1 edge(s)')
        self.assertTrue(lines[4].startswith('attempt failed: CreateFeature(edge flange, members set directly in the API Help example order) returned no feature:'), lines[4])
        self.assertEqual(len(lines), 5)

    def test_the_second_data_try_in_the_example_order_can_be_the_one_that_works(self):
        rows, app, entries = self.build(('S02a',), REVISION, sw2021_sheet_metal=True, edgeflange_data_nothing=1)
        self.assertEqual(rows['S02a']['status'], 'ok', rows['S02a'])
        mitigations = rows['S02a']['mitigations']
        self.assertEqual(mitigations['edgeflange-featuredata-no-initialize'], {'count': 1, 'primary_failed': 1, 'fallback_ok': 1})
        self.assertNotIn('edgeflange-legacy-insert', mitigations)
        self.assertEqual(self.calls(app, 'InsertSheetMetalEdgeFlange2'), [])
        creates = [c for c in app.calls if c[0] == 'CreateFeature' and c[1] == 'EdgeFlangeFeatureData']
        self.assertEqual(len(creates), 2)
        self.assertEqual(creates[0][2], creates[1][2])      # the same members, in the other order

    def test_when_every_way_answers_nothing_the_error_starts_as_the_field_log_did_and_names_all_three(self):
        rows, app, entries = self.build(('S02a',), REVISION, sw2021_sheet_metal=True, edgeflange_legacy_nothing=True)
        self.assertEqual(rows['S02a']['status'], 'failed')
        error = rows['S02a']['error']
        self.assertIn('CreateFeature(edge flange) returned no feature: OffsetDistance(m)=0.02 BendAngle(rad)=1.5708 OffsetDimType=1 PositionType=1', error)
        for text in ('CreateFeature(edge flange, members set directly in the API Help example order) returned no feature',
                     'InsertSheetMetalEdgeFlange2 returned no feature', 'InsertSheetMetalEdgeFlange2 options=129'):
            self.assertIn(text, error)
        self.assertEqual(rows['S02a']['mitigations']['edgeflange-legacy-insert'], {'count': 1, 'primary_failed': 1, 'fallback_ok': 0})

    def test_the_flanges_own_k_factor_and_radius_go_through_the_older_insert_and_are_read_back(self):
        rows, app, entries = self.build(('S02j',), REVISION, sw2021_sheet_metal=True)
        self.assertEqual(rows['S02j']['status'], 'ok', rows['S02j'])
        (call,) = self.calls(app, 'InsertSheetMetalEdgeFlange2')
        self.assertEqual(call[3], 128)                         # the radius is the flange's own (no 0x1); the relief is the default (0x80)
        self.assertAlmostEqual(call[5], 0.002)
        self.assertEqual(call[-1], ('KFactor', 2, 0.3))
        notes = [e['Err.Description'] for e in entries if e['recipe'] == 'S02j' and e['step'] == 'option' and 'bend read-back' in e['Err.Description']]
        self.assertEqual(notes, ['edge flange bend read-back: UseDefaultBendRadius=False BendRadius=2 mm; UseDefaultBendAllowance=False allowance type=2 KFactor=0.3'])

    def test_a_member_that_raises_is_logged_and_the_build_carries_on(self):
        def refuses(self, value):
            raise AttributeError("Object doesn't support this property or method: UsePositionOffset")
        with patch.object(sw.EdgeFlangeFeatureData, 'UsePositionOffset', property(lambda self: None, refuses)):
            rows, app, entries = self.build(('S02a',), '34.4.0')
        self.assertEqual(rows['S02a']['status'], 'ok', rows['S02a'])
        self.assertIn("IEdgeFlangeFeatureData.UsePositionOffset raised AttributeError: Object doesn't support this property or method: UsePositionOffset", self.lines(entries))

    def test_a_good_revision_is_untouched_by_the_ladder(self):
        rows, app, entries = self.build(('S02a',), '34.4.0')
        self.assertEqual(rows['S02a']['status'], 'ok', rows['S02a'])
        self.assertEqual(self.lines(entries), ['IEdgeFlangeFeatureData.AddEdges returned 0 for 1 edge(s)'])
        self.assertFalse([m for m in rows['S02a']['mitigations'] if m.startswith('edgeflange')])
        self.assertEqual(self.calls(app, 'InsertSheetMetalEdgeFlange2'), [])

    def test_the_documented_argument_list_is_in_the_signatures(self):
        # help.solidworks.com, InsertSheetMetalEdgeFlange2 Method (IFeatureManager): 13 arguments, FlangeEdges first, CustomBendAllowance last.
        self.assertEqual(METHODS['IFeatureManager']['InsertSheetMetalEdgeFlange2'], 'OOIDDIDIDDDIO')

    def test_every_recipe_that_failed_in_the_field_on_the_edge_flange_now_passes(self):
        ids = ('S02a', 'S02b', 'S02c', 'S02d', 'S02e', 'S02f', 'S02g', 'S02j', 'S04a', 'S04b', 'S04f', 'S04g')
        by_id = {d['id']: d for d in self.designs}
        wanted = tuple(i for i in ids if i in by_id and by_id[i]['scripted'])
        self.assertGreaterEqual(len(wanted), 10)
        rows, app, entries = self.build(wanted, REVISION, sw2021_sheet_metal=True)
        for design_id in wanted:
            with self.subTest(design=design_id):
                self.assertEqual(rows[design_id]['status'], 'ok', rows[design_id])


class Mirror2021(Round19bBase):
    def test_the_old_name_read_ends_the_recipe_as_in_the_field(self):
        # The names-before snapshot as it was: every top-level handle's Name2 read at once. On 2021 one of them raised Err 9.
        def old(builder, assembly):
            return {str(c.Name2): c for c in (assembly.GetComponents(True) or ())}, []
        with patch.object(self.scope['Builder'], 'component_names', old):
            rows, app, entries = self.build_asm(('A20a',), mirror_dangling_handles=True)
        self.assertEqual(rows['A20a']['status'], 'failed')
        self.assertIn('Subscript out of range', rows['A20a']['error'])

    def test_a_handle_with_no_readable_name_is_skipped_and_logged_and_the_mirror_is_made(self):
        rows, app, entries = self.build_asm(('A20a', 'A20b', 'A20c'), mirror_dangling_handles=True)
        for design_id in ('A20a', 'A20b', 'A20c'):
            with self.subTest(design=design_id):
                self.assertEqual(rows[design_id]['status'], 'ok', rows[design_id])
                texts = self.options(entries, design_id)
                self.assertIn('1 top-level component handle(s) have no readable Name2: unreadable (RuntimeError: Subscript out of range)', texts)
                self.assertIn('MirrorComponents3 answered an item whose Name2 cannot be read: unreadable (RuntimeError: Subscript out of range)', texts)
                self.assertTrue(any(re.match(r'MirrorComponents3 form 0 \(empty arrays, orientation \d\) returned an array of 2 item\(s\), 1 object\(s\); made ', t) for t in texts), texts)

    def test_an_empty_component_list_is_an_empty_assembly_not_an_error(self):
        builder_class = self.scope['Builder']
        notes = []
        fake = type('Fake', (), {'name2_of': staticmethod(builder_class.name2_of), 'note_option': lambda self, text: notes.append(text)})()

        class Assembly:
            def __init__(self, answer):
                self.answer = answer

            def GetComponents(self, top_level_only):
                return self.answer
        for answer in (None, (), [], sw.EMPTY_VARIANT.value if hasattr(sw.EMPTY_VARIANT, 'value') else ()):
            names, unreadable = builder_class.component_names(fake, Assembly(answer))
            self.assertEqual((names, unreadable), ({}, []))
        self.assertEqual(notes, [])
        self.assertEqual(builder_class.mirror_result_text(fake, ()), 'an array of 0 item(s), 0 object(s)')

    def test_a_good_revision_is_untouched(self):
        rows, app, entries = self.build_asm(('A20a',))
        self.assertEqual(rows['A20a']['status'], 'ok', rows['A20a'])
        self.assertFalse([t for t in self.options(entries, 'A20a') if 'Name2' in t])

    def test_vba_has_the_same_guards(self):
        macro = self.artifacts['builders/dist/solidworks/FixtureBuilder.bas']
        for name in ('Function ComponentNames()', 'Function NewComponents(', 'Function MirrorMade(', 'Function MirrorResultText('):
            body = vba_body(macro, name)
            self.assertNotIn('For Each', body, name)
            self.assertIn('ArrayItems(', body, name)
        self.assertIn('ReadName2(', vba_body(macro, 'Function ComponentNames()'))
        self.assertIn('ReadName2(', vba_body(macro, 'Function NewComponents('))
        self.assertIn('ItemAt(result, i, entry, nameText)', vba_body(macro, 'Function MirrorMade('))      # round 22: the element is read inside a guard
        self.assertIn('ReadName2(entry, nameText)', vba_body(macro, 'Function MirrorMade('))
        self.assertIn('ReadName2(component, text)', vba_body(macro, 'Function InstanceSuffix('))
        self.assertIn('MirrorComponents3 answered an item whose Name2 cannot be read: ', vba_body(macro, 'Function MirrorMade('))
        guard = vba_body(macro, 'Function ArrayItems(')
        for text in ('On Error Resume Next', 'lower = LBound(value)', 'upper = UBound(value)', 'ArrayItems = (upper >= lower)'):
            self.assertIn(text, guard)
        self.assertIn('summary = "made " & madeName', vba_body(macro, 'Function MirrorCall('))
        self.assertNotIn('CStr(madeComponent.Name2)', vba_body(macro, 'Function MirrorCall('))


class FlexibleChild2021(Round19bBase):
    def locates(self, entries, recipe='A24a'):
        return [t for t in self.options(entries, recipe) if t.startswith('locate ') and 'before the move' in t]

    def test_the_old_single_route_moves_the_subassemblys_own_pin_and_nothing_in_the_top_assembly(self):
        # The code as it stood: the pin from GetChildren of the instance, nothing else. The field's three tries and its error.
        original = self.scope['CHILD_ROUTES']
        with patch.dict(self.scope, {'CHILD_ROUTES': original[:1]}):
            rows, app, entries = self.build_asm(('A24a',), subassembly_child_handles=True)
        self.assertEqual(rows['A24a']['status'], 'failed')
        self.assertIn('did not move by [6, 0, 0] mm: GetDragOperator returned Nothing; the temporary Concentric mate left the part at (50,0,10); SetTransformAndSolve2 returned True with the world transform and True with the local transform', rows['A24a']['error'])
        moves = [t for t in self.options(entries, 'A24a') if t.startswith('move ')]
        self.assertEqual(len(moves), 5)         # round 23: the temporary Concentric mate rung (it moves nothing in this mock) is one more try
        for text in moves:
            self.assertIn('wanted (56,0,10); the box says not moved', text)

    def test_the_pin_is_found_through_the_top_assembly_read_before_the_move_and_moved(self):
        rows, app, entries = self.build_asm(('A24a',), subassembly_child_handles=True)
        self.assertEqual(rows['A24a']['status'], 'ok', rows['A24a'])
        self.assertTrue(rows['A24a']['placements'].startswith('pass'), rows['A24a']['placements'])
        lines = self.locates(entries)
        self.assertEqual(len(lines), 3, lines)
        for text in lines[:2]:
            self.assertIn('found the part before the move: GetTotalTransform (0,0,10) mm, Transform2 (0,0,10) mm, box center (0,0,20) mm, '
                          'carried by its instance it should read (50,0,10) mm: the wrong handle: it reads the subassembly document\'s own coordinates', text)
        self.assertTrue(lines[0].startswith('locate pair2/pin: GetChildren of the instance from the build found'), lines[0])
        self.assertTrue(lines[1].startswith('locate pair2/pin: GetChildren of the top-level instance found again by name found'), lines[1])
        self.assertEqual(lines[2], 'locate pair2/pin: GetComponentByName with the path form found the part before the move: GetTotalTransform (50,0,10) mm, '
                                   'Transform2 (0,0,10) mm, box center (50,0,20) mm, carried by its instance it should read (50,0,10) mm: it is the part in the top assembly')
        self.assertEqual(rows['A24a']['mitigations']['flexible-child-from-top-instance'], {'count': 1, 'primary_failed': 1, 'fallback_ok': 1})
        # The world transform moved the part found by the path form: one SetTransformAndSolve2, X 50 + 6.
        calls = self.calls(app, 'SetTransformAndSolve2')
        self.assertEqual([(round(c[2][9], 6), round(c[2][11], 6)) for c in calls], [(.056, .01)])

    def test_a_good_handle_from_the_first_route_is_moved_at_once_with_no_mitigation(self):
        rows, app, entries = self.build_asm(('A24a',))
        self.assertEqual(rows['A24a']['status'], 'ok', rows['A24a'])
        lines = self.locates(entries)
        self.assertEqual(len(lines), 1)
        self.assertIn('GetChildren of the instance from the build found the part before the move', lines[0])
        self.assertIn('it is the part in the top assembly', lines[0])
        self.assertNotIn('flexible-child-from-top-instance', rows['A24a']['mitigations'])

    def test_both_drags_of_a24b_are_found_through_the_top_assembly(self):
        rows, app, entries = self.build_asm(('A24b',), subassembly_child_handles=True)
        self.assertEqual(rows['A24b']['status'], 'ok', rows['A24b'])
        self.assertEqual(rows['A24b']['mitigations']['flexible-child-from-top-instance'], {'count': 3, 'primary_failed': 3, 'fallback_ok': 2})  # pair2 at X=50: one try (path form); pair1 at the origin: the local handles read right, so two routes fail first

    def test_a_part_whose_transform_solve_is_ignored_still_moves_by_the_path_form_handle_and_transform2(self):
        rows, app, entries = self.build_asm(('A24a',), subassembly_child_handles=True, set_transform_ignored=True)
        self.assertEqual(rows['A24a']['status'], 'ok', rows['A24a'])
        self.assertEqual(rows['A24a']['mitigations']['flexible-child-from-top-instance'], {'count': 1, 'primary_failed': 1, 'fallback_ok': 1})

    def test_vba_has_the_same_routes_and_reads_before_the_move(self):
        macro = self.artifacts['builders/dist/solidworks/FixtureBuilder.bas']
        move = vba_body(macro, 'Sub MoveComponent(')
        for text in ('RouteHandle(path, route, ok, text, totalNow, expectedNow)', 'found the part before the move: ', 'DragOnRoute path, route, shiftX, shiftY, shiftZ, notes', 'DragOnRoute path, firstFound, shiftX, shiftY, shiftZ, notes'):
            self.assertIn(text, move)
        route = vba_body(macro, 'Sub DragOnRoute(')
        self.assertIn('RecordMitigation "flexible-child-from-top-instance", True, True', route)
        self.assertIn('fallbackSuccesses("flexible-child-from-top-instance")', route)
        find = vba_body(macro, 'Function FindChild(')
        for text in ('GetComponentByName(parentName & "/" & localName)', 'GetComponentByName(parentName)', 'GetComponents(False)', 'component.GetChildren()'):
            self.assertIn(text, find)
        self.assertIn('LocateComponent(path, route)', vba_body(macro, 'Function RouteHandle('))
        self.assertIn('the wrong handle: it reads the subassembly document\'s own coordinates', vba_body(macro, 'Function ChildCheck('))
        for text in ('GetChildren of the instance from the build', 'GetChildren of the top-level instance found again by name',
                     'GetComponentByName with the path form', "the top assembly's component tree"):
            self.assertIn(text, vba_body(macro, 'Function RouteText('))
            self.assertIn(text, self.artifacts['builders/dist/solidworks/build_solidworks.py'])


class FlexibleChildRoutes2021(Round19bBase):
    def located(self, entries, recipe='A24a'):
        return [t for t in self.options(entries, recipe) if t.startswith('locate ') and 'found the part before the move' in t]

    def test_route_1_is_taken_when_the_instance_found_by_name_gives_top_assembly_children(self):
        rows, app, entries = self.build_asm(('A24a',), subassembly_child_handles=True, top_instance_children=True)
        self.assertEqual(rows['A24a']['status'], 'ok', rows['A24a'])
        lines = self.located(entries)
        self.assertEqual([l.split(' found the part')[0] for l in lines], ['locate pair2/pin: GetChildren of the instance from the build',
                                                                 'locate pair2/pin: GetChildren of the top-level instance found again by name'])
        self.assertIn('it is the part in the top assembly', lines[1])
        self.assertEqual(rows['A24a']['mitigations']['flexible-child-from-top-instance'], {'count': 1, 'primary_failed': 1, 'fallback_ok': 1})
        self.assertEqual(self.calls(app, 'GetComponentByName')[0][1], 'A24-pair-2')

    def test_route_3_is_taken_when_the_path_form_answers_nothing_and_route_2_is_told_from_it(self):
        rows, app, entries = self.build_asm(('A24a',), subassembly_child_handles=True, path_form_unavailable=True)
        self.assertEqual(rows['A24a']['status'], 'ok', rows['A24a'])
        texts = [t for t in self.options(entries, 'A24a') if t.startswith('locate pair2/pin')]
        self.assertTrue(any(t.startswith('locate pair2/pin: GetComponentByName with the path form found no part') for t in texts), texts)
        self.assertTrue(any(t.startswith("locate pair2/pin: the top assembly's component tree found the part before the move") and 'it is the part in the top assembly' in t for t in texts), texts)
        self.assertEqual(rows['A24a']['mitigations']['flexible-child-from-top-instance'], {'count': 1, 'primary_failed': 1, 'fallback_ok': 1})

    def test_a_part_whose_origin_is_at_a_corner_is_judged_by_the_pose_alone(self):
        # The box center of such a part is not over its origin; the first reading by pose still separates X=0 (the local handle) from X=50.
        rows, app, entries = self.build_asm(('A24a',), subassembly_child_handles=True, pin_corner_origin=True)
        self.assertEqual(rows['A24a']['status'], 'ok', rows['A24a'])
        lines = self.located(entries)
        self.assertEqual(len(lines), 3, lines)
        self.assertIn('box center (52.5,2.5,20) mm', lines[2])
        self.assertIn('it is the part in the top assembly', lines[2])
        self.assertEqual(rows['A24a']['mitigations']['flexible-child-from-top-instance'], {'count': 1, 'primary_failed': 1, 'fallback_ok': 1})

    def test_the_parent_of_a_deep_path_is_found_by_the_route_being_tested(self):
        seen = []
        original = self.scope['Builder'].check_placements

        def probe(builder, expected):
            result = original(builder, expected)
            for route in range(4):
                child = builder.locate('mid2/pair/block', route)
                seen.append((route, builder.child_check('mid2/pair/block', child, route)[0]))
            return result
        with patch.object(self.scope['Builder'], 'check_placements', probe):
            rows, app, entries = self.build_asm(('A13b',), subassembly_child_handles=True)
        # Route 0 hands out the subassembly document's own handles (local); routes 2 and 3 hand out the top assembly's, whose parent
        # (mid/pair) must be found the same way, or its transform is the local one and the real part reads wrong.
        self.assertEqual(seen, [(0, False), (1, False), (2, True), (3, True)])


class Vba2021(Round4Base):
    def test_the_k_factor_ladder_in_the_macro(self):
        macro = self.artifacts['builders/dist/solidworks/FixtureBuilder.bas']
        ladder = vba_body(macro, 'Sub SetSheetKFactor(')
        for text in ('ReadSheetK(kFactor, text)', 'ModifySheetK(tried, "members of the Sheet-Metal data", kFactor, False)',
                     'RecordMitigation "sheetmetal-kfactor-allowance-object", True, True', 'ModifySheetK(tried, "sheetmetal-kfactor-allowance-object", kFactor, True)',
                     'RecordMitigation "baseflange-kfactor-modify", True, True', 'ModifyFlangeK(tried, "baseflange-kfactor-modify", kFactor)',
                     'did not take on the Sheet-Metal feature after the '):
            self.assertIn(text, ladder)
        step = vba_body(macro, 'Function ModifySheetK(')
        for text in ('sheetData.AccessSelections(doc, Nothing)', 'sheetData.GetCustomBendAllowance()', 'sheetData.SetCustomBendAllowance allowance',
                     'sheet.ModifyDefinition(sheetData, doc, Nothing)', 'ModifyDefinition returned ', 'read back '):
            self.assertIn(text, step)
        on_data = vba_body(macro, 'Function KFactorOnData(')
        for text in ('baseData.SetCustomBendAllowance allowance', 'baseData.GetCustomBendAllowance()'):
            self.assertIn(text, on_data)
        by_data = vba_body(macro, 'Function BaseFlangeByData(')
        self.assertIn('RecordMitigation "baseflange-kfactor-on-data", True, True', by_data)
        self.assertLess(by_data.index('baseData.UseGaugeTable = False'), by_data.index('onDataOk = KFactorOnData(baseData, allowance, kFactor)'))
        self.assertLess(by_data.index('onDataOk = KFactorOnData(baseData, allowance, kFactor)'), by_data.index('CreateFeature(baseData)'))

    def test_the_edge_flange_ladder_in_the_macro(self):
        macro = self.artifacts['builders/dist/solidworks/FixtureBuilder.bas']
        flange = vba_body(macro, 'Function FlangeFeature(')
        for text in ('RecordMitigation "edgeflange-featuredata-no-initialize", True, True', 'RecordMitigation "edgeflange-legacy-insert", True, True',
                     'InsertSheetMetalEdgeFlange2((edgeList), (sketchList), options, angle, radius, positionType, height, reliefType, 0.5, reliefWidth, reliefDepth, dimType, flangeAllowance)',
                     'If radius <= 0# Then options = options + 1', 'If reliefMode = 0 Then options = options + 128', 'If reliefMode = 1 Then options = options + 64',
                     'CreateFeature(edge flange) returned no feature: '):
            self.assertIn(text, flange)
        for name in ('Sub FlangeSizeSteps(', 'Sub FlangeAllowanceSteps(', 'Sub FlangeRadiusSteps(', 'Sub FlangeReliefSteps(', 'Sub FlangeGapStep('):
            self.assertIn('On Error Resume Next', vba_body(macro, name), name)
        self.assertIn('IEdgeFlangeFeatureData.AddEdges returned ', vba_body(macro, 'Function BuildFlangeData('))

    def test_the_macro_still_lints_and_dispatches(self):
        macro = self.artifacts['builders/dist/solidworks/FixtureBuilder.bas']
        lint_vba(macro)
        validate_vba_dispatch(macro)

    def test_the_new_members_are_in_the_signatures(self):
        self.assertEqual(METHODS['ISheetMetalFeatureData']['SetCustomBendAllowance'], 'O')
        self.assertEqual((METHODS['IBaseFlangeFeatureData']['SetCustomBendAllowance'], METHODS['IBaseFlangeFeatureData']['GetCustomBendAllowance']), ('O', ''))
        self.assertIn(('ISheetMetalFeatureData', 'SetCustomBendAllowance'), VOID_METHODS)
        self.assertIn(('IBaseFlangeFeatureData', 'SetCustomBendAllowance'), VOID_METHODS)


if __name__ == '__main__':
    unittest.main()
