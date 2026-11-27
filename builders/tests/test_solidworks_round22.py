"""Round 22: the field run of 2026.11.24.6 on SolidWorks 2023 (revision 31): 142 recipes ok, 6 failed (A05a, A20a-c, A24a-b).

What the run showed, and what the mock now models (so the builder as it was fails these tests):
  1. A24 FLEXIBLE DRAG (a, b). The handle of the pin found through the top assembly reads GetTotalTransform (50,0,10), Transform2 (50,0,10) and box center
     (50,0,20): its Transform2 is already the WORLD pose (app.child_transform2_world). The check carried the instance (X=50) onto that Transform2 and
     expected (100,0,10), so every handle was called the wrong one. SetTransformAndSolve2 (world and local transform) and a Transform2 put answered True
     and moved nothing (app.flexible_solve_ignored); the assembly's drag operator moves it (app.drag_operator_available).
  2. A20 MIRROR (a, b, c). "A20a: Name2 Err 9 Subscript out of range" with Erl at the caller and no mirror line in the log (app.mirror_empty_variant_one_based).
  3. A05a. AddMate5 error 5 for the edge Coincident mate with Align 1 (app.edge_coincident_align1_error).
"""
import re
import unittest
from unittest.mock import patch

from builders.mock import solidworks_com as sw
from builders.mock.solidworks_signatures import validate_call
from builders.tests.test_solidworks_api import validate_vba_dispatch
from builders.tests.test_solidworks_round19b_asm import Round19bBase
from builders.tests.test_solidworks_round21_sm2021 import vba_body

FIELD = dict(child_transform2_world=True, flexible_solve_ignored=True, drag_operator_available=True)


class FlexibleDrag2023(Round19bBase):
    def moves(self, entries, recipe='A24a'):
        return [t for t in self.options(entries, recipe) if t.startswith('move ')]

    def locates(self, entries, recipe='A24a'):
        return [t for t in self.options(entries, recipe) if t.startswith('locate ') and 'before the move' in t]

    def test_the_expected_pose_is_the_instance_carried_onto_the_inserted_pose_not_onto_the_handles_transform2(self):
        # The field: GetTotalTransform (50,0,10), Transform2 (50,0,10), the instance at X=50: (100,0,10) was expected and the handle called wrong.
        rows, app, entries = self.build_asm(('A24a',), revision='31.1.0', child_transform2_world=True)
        self.assertEqual(rows['A24a']['status'], 'ok', rows['A24a'])
        lines = self.locates(entries)
        self.assertEqual(len(lines), 1, lines)
        self.assertEqual(lines[0], 'locate pair2/pin: GetChildren of the instance from the build found the part before the move: GetTotalTransform (50,0,10) mm, '
                                   'Transform2 (50,0,10) mm, box center (50,0,20) mm, carried by its instance it should read (50,0,10) mm: it is the part in the top assembly')
        self.assertNotIn('flexible-child-from-top-instance', rows['A24a']['mitigations'])

    def test_the_old_expected_pose_counted_the_instance_twice(self):
        # The code as it stood: no inserted pose known, so the handle's own Transform2 is carried onto the instance.
        with patch.object(self.scope['Builder'], 'inserted_poses', lambda builder, path: None):
            rows, app, entries = self.build_asm(('A24a',), revision='31.1.0', child_transform2_world=True)
        self.assertIn('carried by its instance it should read (100,0,10) mm: the wrong handle', self.locates(entries)[0])
        self.assertEqual(rows['A24a']['status'], 'ok', rows['A24a'])       # it was dragged all the same (the first handle found), where the field's ladder then failed

    def test_the_inserted_pose_of_a_part_is_kept_with_its_subassembly(self):
        seen = {}
        original = self.scope['Builder'].check_placements
        def spy(builder, expected):
            seen['poses'] = builder.inserted_poses('pair2/pin')
            seen['none'] = builder.inserted_poses('pair2/nothing')
            return original(builder, expected)
        with patch.object(self.scope['Builder'], 'check_placements', spy):
            rows, app, entries = self.build_asm(('A24a',), revision='31.1.0')
        self.assertEqual(rows['A24a']['status'], 'ok', rows['A24a'])
        self.assertEqual(len(seen['poses']), 1)
        self.assertEqual([round(v * 1000, 6) for v in seen['poses'][0][9:12]], [0.0, 0.0, 10.0])
        self.assertIsNone(seen['none'])

    def test_the_drag_operator_moves_a_part_that_every_transform_call_leaves_where_it_was(self):
        rows, app, entries = self.build_asm(('A24a', 'A24b'), revision='31.1.0', **FIELD)
        for design_id in ('A24a', 'A24b'):
            with self.subTest(design=design_id):
                self.assertEqual(rows[design_id]['status'], 'ok', rows[design_id])
                self.assertTrue(rows[design_id]['placements'].startswith('pass'), rows[design_id]['placements'])
        # One count of the new first rung, no other rung was needed.
        self.assertEqual(rows['A24a']['mitigations'], {'flexible-move-drag-operator': {'count': 1}})
        self.assertEqual(rows['A24b']['mitigations']['flexible-move-drag-operator'], {'count': 2})
        self.assertNotIn('flexible-move-world-transform', rows['A24b']['mitigations'])
        self.assertEqual(self.calls(app, 'SetTransformAndSolve2'), [])
        # The calls, in order: AddComponent(pin, False), BeginDrag after DragMode 0 (minimum move), TransformType 0 (translation) and the collision check off,
        # Drag with the translation (+6 mm in X for pair2), EndDrag.
        names = [c[0] for c in app.calls if c[0].startswith('DragOperator')][:4]
        self.assertEqual(names, ['DragOperatorAddComponent', 'DragOperatorBeginDrag', 'DragOperatorDrag', 'DragOperatorEndDrag'])
        (begin,) = [c for c in app.calls if c[0] == 'DragOperatorBeginDrag'][:1]
        self.assertEqual(begin[1:], (0, 0, False))
        (drag,) = [c for c in app.calls if c[0] == 'DragOperatorDrag'][:1]
        self.assertEqual([round(v, 6) for v in drag[1]], [.006, 0.0, 0.0])
        for owner, member, args, access in app.dispatch_calls:
            if access == 'method':
                validate_call(owner, member, args)

    def test_every_rung_is_judged_from_a_part_found_again_and_logged(self):
        rows, app, entries = self.build_asm(('A24a',), revision='31.1.0', **FIELD)
        (text,) = self.moves(entries)
        self.assertEqual(text, 'move pair2/pin by [6, 0, 0] mm, IDragOperator: AddComponent returned True, CollisionDetectionEnabled = False, '
                               'BeginDrag returned True, Drag returned True, EndDrag called: Transform2 (56,0,10), GetTotalTransform (56,0,10), '
                               'box center (56,0,20), wanted (56,0,10); the box says moved')
        kept = [t for t in self.options(entries, 'A24a') if t.startswith('kept handle of pair2/pin after IDragOperator')]
        self.assertEqual(len(kept), 1, kept)

    def test_the_handle_kept_from_before_the_move_is_never_the_judge(self):
        # The field: the kept handle read (0,0,10) after the move while the part had moved (or the reverse). Here the handle the single route finds is the
        # subassembly document's own (it never moves); the operator moves the real part, which a part found again through the top assembly shows.
        original = self.scope['CHILD_ROUTES']
        with patch.dict(self.scope, {'CHILD_ROUTES': original[:1]}):
            rows, app, entries = self.build_asm(('A24a',), revision='31.1.0', subassembly_child_handles=True, **FIELD)
        # (The placement check after the recipe reads through the same one wrong route of this contrived single-route run, so only the move is judged here.)
        self.assertNotIn('did not move', rows['A24a'].get('error', ''))
        (text,) = self.moves(entries)
        self.assertIn('wanted (56,0,10); the box says moved', text)
        kept = [t for t in self.options(entries, 'A24a') if t.startswith('kept handle of pair2/pin after')]
        self.assertIn('GetTotalTransform (0,0,10), box center (0,0,20)', kept[0])        # the kept handle reads the old pose

    def test_a_handle_of_the_subassembly_documents_own_tree_given_to_the_operator_drags_nothing(self):
        # Review: the operator was given the route's handle, which can be the subassembly document's own. It must get the part found through the top assembly.
        # Round 23: it is now given the component the selection manager answers for the pin selected by its path (a part of the top assembly whatever handle
        # the route found), so the refusal of the document's own handle shows only where that selection fails too (component_select_by_path_fails).
        original = self.scope['CHILD_ROUTES']
        with patch.object(self.scope['Builder'], 'fresh_child', lambda builder, path: builder.locate(path)):
            with patch.dict(self.scope, {'CHILD_ROUTES': original[:1]}):
                rows, app, entries = self.build_asm(('A24a',), revision='31.1.0', subassembly_child_handles=True, component_select_by_path_fails=True, **FIELD)
        first = self.moves(entries)[0]
        self.assertIn('IDragOperator: AddComponent returned False, CollisionDetectionEnabled = False, BeginDrag returned False', first)
        self.assertEqual([c for c in app.calls if c[0] == 'DragOperatorDrag'], [])
        # given the part found through the top assembly (the builder as it is now), the same run moves it
        with patch.dict(self.scope, {'CHILD_ROUTES': original[:1]}):
            rows, app, entries = self.build_asm(('A24a',), revision='31.1.0', subassembly_child_handles=True, **FIELD)
        self.assertIn('AddComponent returned True', self.moves(entries)[0])
        self.assertTrue(self.moves(entries)[0].endswith('the box says moved'))

    def test_a_rigid_subassembly_is_not_moved_by_the_operator_and_the_error_still_asks_if_it_is_flexible(self):
        with patch.object(self.scope['Builder'], 'set_solving', lambda builder, component, flexible: None):
            rows, app, entries = self.build_asm(('A24a',), revision='31.1.0', **FIELD)
        self.assertEqual(rows['A24a']['status'], 'failed')
        self.assertIn('is its subassembly flexible?', rows['A24a']['error'])
        self.assertIn('Drag returned False', self.moves(entries)[0])
        self.assertTrue(self.moves(entries)[0].endswith('the box says not moved'))

    def test_the_inserted_poses_are_all_or_nothing_along_a_path(self):
        seen = {}
        original = self.scope['Builder'].check_placements
        def spy(builder, expected):
            path = [i['path'] for i in expected['instances'] if i['path'].count('/') == 2][0]
            seen['path'] = path
            seen['all'] = builder.inserted_poses(path)
            file = builder.files[path.split('/')[0]]
            label = path.split('/')[1]
            saved = builder.trees[file][label]
            builder.trees[file][label] = (saved[0], saved[1], None)         # one level has no recorded pose
            seen['one_missing'] = builder.inserted_poses(path)
            builder.trees[file][label] = (saved[0], None, saved[2])         # one level has no subassembly file
            seen['no_file'] = builder.inserted_poses(path)
            builder.trees[file][label] = saved
            return original(builder, expected)
        with patch.object(self.scope['Builder'], 'check_placements', spy):
            rows, app, entries = self.build_asm(('A13a',), revision='31.1.0')
        self.assertEqual(rows['A13a']['status'], 'ok', rows['A13a'])
        self.assertEqual(len(seen['all']), 2, seen)
        self.assertIsNone(seen['one_missing'])
        self.assertIsNone(seen['no_file'])
        macro = self.artifacts['builders/dist/solidworks/FixtureBuilder.bas']
        check = vba_body(macro, 'Function ChildCheck(')
        for text in ('useInserted = True', 'If Len(scanFile) = 0 Then', 'ElseIf Not poses.Exists(key) Then', 'If useInserted Then'):
            self.assertIn(text, check)
        self.assertLess(check.index('useInserted = False'), check.index('If useInserted Then'))
        self.assertNotIn('If poses.Exists(key) Then', check)

    def test_the_ladder_without_the_drag_operator_fails_on_this_part_as_in_the_field(self):
        with patch.object(self.scope['Builder'], 'drag_operator_move', lambda builder, child, translation: 'GetDragOperator returned Nothing'):
            rows, app, entries = self.build_asm(('A24a',), revision='31.1.0', **FIELD)
        self.assertEqual(rows['A24a']['status'], 'failed')
        self.assertIn('did not move by [6, 0, 0] mm: GetDragOperator returned Nothing; the temporary Concentric mate left the part at (50,0,10); SetTransformAndSolve2 returned True with the world transform and True with the local transform',
                      rows['A24a']['error'])
        self.assertEqual(len(self.moves(entries)), 20)           # four routes, five rungs each (round 21's three, the operator, and round 23's temporary Concentric mate that moves nothing here)

    def test_a_drag_that_moves_nothing_or_answers_false_falls_through_to_the_earlier_rungs(self):
        for flag in ('drag_operator_ignored', 'drag_operator_collision'):
            with self.subTest(flag=flag):
                rows, app, entries = self.build_asm(('A24a',), revision='31.1.0', drag_operator_available=True, **{flag: True})
                self.assertEqual(rows['A24a']['status'], 'ok', rows['A24a'])
                self.assertEqual(rows['A24a']['mitigations']['flexible-move-drag-operator'], {'count': 1})
                self.assertEqual(rows['A24a']['mitigations']['flexible-move-world-transform'], {'count': 1})
                first, mate, second = self.moves(entries)[:3]          # round 23: the temporary Concentric mate rung is between the operator and the transforms
                self.assertIn('IDragOperator: AddComponent returned True', first)
                self.assertTrue(first.endswith('the box says not moved'), first)
                self.assertIn('temporary Concentric mate to the axis', mate)
                self.assertIn('with the world transform returned True', second)

    def test_a_drag_operator_that_raises_is_logged_and_the_next_rung_runs(self):
        with patch.object(sw.DragOperator, 'BeginDrag', side_effect=RuntimeError('no drag here')):
            rows, app, entries = self.build_asm(('A24a',), revision='31.1.0', drag_operator_available=True)
        self.assertEqual(rows['A24a']['status'], 'ok', rows['A24a'])
        self.assertIn('IDragOperator: AddComponent returned True, CollisionDetectionEnabled = False, raised (', self.moves(entries)[0])
        self.assertIn('no drag here', self.moves(entries)[0])

    def test_a_collision_detection_property_that_is_not_there_is_logged_and_the_drag_goes_on(self):
        original = sw.DragOperator.__setattr__
        def refuse(operator, name, value):
            if name == 'CollisionDetectionEnabled' and operator.__dict__.get('components'):
                raise AttributeError('Object does not support this property: CollisionDetectionEnabled')
            original(operator, name, value)
        with patch.object(sw.DragOperator, '__setattr__', refuse):
            rows, app, entries = self.build_asm(('A24a',), revision='31.1.0', **FIELD)
        self.assertEqual(rows['A24a']['status'], 'ok', rows['A24a'])
        self.assertIn('CollisionDetectionEnabled raised (', self.moves(entries)[0])
        self.assertIn('BeginDrag returned True, Drag returned True, EndDrag called', self.moves(entries)[0])

    def test_without_a_drag_operator_the_log_says_so_and_the_earlier_ladder_is_unchanged(self):
        rows, app, entries = self.build_asm(('A24a',), revision='31.1.0')
        self.assertEqual(rows['A24a']['status'], 'ok', rows['A24a'])
        self.assertIn('move pair2/pin by [6, 0, 0] mm, GetDragOperator returned Nothing: ', self.moves(entries)[0])
        self.assertEqual(rows['A24a']['mitigations'], {'flexible-move-drag-operator': {'count': 1}, 'flexible-move-temporary-mate': {'count': 1, 'primary_failed': 1, 'fallback_ok': 0}, 'flexible-move-world-transform': {'count': 1}})

    def test_the_macro_has_the_same_first_rung_the_same_expected_pose_and_judges_from_a_fresh_part(self):
        macro = self.artifacts['builders/dist/solidworks/FixtureBuilder.bas']
        drag = vba_body(macro, 'Sub DragComponent(')
        self.assertLess(drag.index('RecordMitigation "flexible-move-drag-operator"'), drag.index('DragOperatorMove(start, shiftX, shiftY, shiftZ)'))
        self.assertLess(drag.index('DragOperatorMove(start'), drag.index('RecordMitigation "flexible-move-world-transform"'))
        self.assertIn('& dragText & "; SetTransformAndSolve2 returned "', drag)
        operator = vba_body(macro, 'Function DragOperatorMove(')
        order = ['AssemblyDocument(doc).GetDragOperator()', 'dragOperator.AddComponent(component, False)', 'dragOperator.CollisionDetectionEnabled = False',
                 'dragOperator.DragMode = swDragModeMinimumMove', 'dragOperator.TransformType = swDragTransformTranslation', 'dragOperator.BeginDrag()',
                 'dragOperator.Drag(translation)', 'dragOperator.EndDrag']
        self.assertEqual([operator.index(t) for t in order], sorted(operator.index(t) for t in order))
        self.assertIn('Private Const swDragModeMinimumMove As Long = 0', macro)
        self.assertIn('Private Const swDragTransformTranslation As Long = 0', macro)
        self.assertIn('Set fresh = FreshChild(path)', vba_body(macro, 'Function MoveRead('))
        self.assertIn('LocateComponent(path, 3)', vba_body(macro, 'Function FreshChild('))
        check = vba_body(macro, 'Function ChildCheck(')
        self.assertIn('poses.Exists(key)', check)
        self.assertIn('stepValues = poses(key)', check)
        self.assertIn('fileOfLabel("|" & topLabel)', check)
        checked = validate_vba_dispatch(macro)
        for member in ('GetDragOperator', ):
            self.assertIn(('IAssemblyDoc', member), checked)
        for member in ('AddComponent', 'BeginDrag', 'Drag', 'EndDrag'):
            self.assertIn(('IDragOperator', member), checked)
        python = self.artifacts['builders/dist/solidworks/build_solidworks.py']
        self.assertIn("record_mitigation('flexible-move-drag-operator')", python)
        self.assertIn('def fresh_child(self, path):', python)
        self.assertIn('def inserted_poses(self, path):', python)


class Mirror2023(Round19bBase):
    def log(self, entries, recipe):
        return self.options(entries, recipe)

    def test_a_mirror_whose_answer_is_an_empty_variant_array_and_whose_list_is_one_based_is_made_and_logged_from_its_first_step(self):
        rows, app, entries = self.build_asm(('A20a', 'A20b', 'A20c'), revision='31.1.0', mirror_empty_variant_one_based=True)
        for design_id in ('A20a', 'A20b', 'A20c'):
            with self.subTest(design=design_id):
                self.assertEqual(rows[design_id]['status'], 'ok', rows[design_id])
                texts = self.log(entries, design_id)
                self.assertTrue(any(re.fullmatch(r'mirror \w+: \w+ about [XYZ] = \d+ mm, 1 top-level component\(s\) before, \d orientation\(s\) to try', t) for t in texts), texts)
                self.assertTrue(any(re.fullmatch(r'MirrorComponents3 form 0 \(empty arrays, orientation \d\): calling', t) for t in texts), texts)
                self.assertTrue(any(re.match(r'MirrorComponents3 form 0 \(empty arrays, orientation \d\) returned an array of 0 item\(s\), 0 object\(s\); made ', t) for t in texts), texts)
        calls = [c for c in app.calls if c[0] == 'GetComponents' and c[1]]
        self.assertTrue(calls)

    def test_the_mock_array_is_one_based_for_an_index_and_not_for_iteration(self):
        array = sw.OneBasedArray(('a', 'b'))
        self.assertEqual(list(array), ['a', 'b'])
        self.assertEqual((array[1], array[2]), ('a', 'b'))
        with self.assertRaises(IndexError):
            array[0]

    def test_a_one_based_cylinder_and_transform_answer_does_not_end_the_fillet_axis_read(self):
        # Review: FilletAxis counted with ArrayItems but still read params(0..5) and total(0..12), so a 1-based array raised Err 9 in the macro.
        macro = self.artifacts['builders/dist/solidworks/FixtureBuilder.bas']
        fillet = vba_body(macro, 'Function FilletAxis(')
        self.assertNotRegex(fillet, r'params\(\d\)')
        self.assertNotRegex(fillet, r'total\((?!total)')
        for text in ('params(paramLower + 5)', 'total(totalLower + 12)', 'total(totalLower + 9 + j)', 'total(totalLower + 6 + j)'):
            self.assertIn(text, fillet)
        # The twin reads the arrays by iteration: a 1-based answer from both calls makes the same mirror.
        real_init = sw.Surface.__init__
        def one_based(surface, *args, **kwargs):
            real_init(surface, *args, **kwargs)
            if getattr(surface, 'CylinderParams', None):
                object.__setattr__(surface, 'CylinderParams', sw.OneBasedArray(surface.CylinderParams))
        with patch.object(sw.Surface, '__init__', one_based):
            rows, app, entries = self.build_asm(('A20a',), revision='31.1.0')
        self.assertEqual(rows['A20a']['status'], 'ok', rows['A20a'])

    def test_the_label_of_a_failing_step_names_the_procedure_so_a_subscript_error_has_a_place(self):
        # The field: "A20a: Name2 Err 9 Subscript out of range", and a dozen procedures set the label Name2.
        with patch.object(sw.Document, 'GetComponents', side_effect=IndexError('Subscript out of range')):
            rows, app, entries = self.build_asm(('A20a',), revision='31.1.0')
        self.assertEqual(rows['A20a']['status'], 'failed')
        self.assertTrue(rows['A20a']['error'].startswith('A20a: component_names GetComponents: '), rows['A20a']['error'])
        with patch.object(sw.Document, 'MirrorComponents3', side_effect=IndexError('Subscript out of range')):
            rows, app, entries = self.build_asm(('A20a',), revision='31.1.0')
        self.assertTrue(rows['A20a']['error'].startswith('A20a: mirror_call MirrorComponents3: '), rows['A20a']['error'])

    def test_the_macro_has_no_zero_length_redim_and_reads_every_array_element_inside_a_guard(self):
        macro = self.artifacts['builders/dist/solidworks/FixtureBuilder.bas']
        # ReDim x(0 To -1) raises Err 9 in VBA: it was in MirrorCall, the first statements after ComponentNames set the label Name2, before any log line.
        self.assertFalse([l for l in macro.splitlines() if re.search(r'\bReDim\b.*\(0 To -1\)', l.split("'", 1)[0])])      # (comments may name it)
        self.assertNotIn('ReDim emptyObjects', macro)
        call = vba_body(macro, 'Function MirrorCall(')
        for text in ('emptyObjects = TypedEmpty(0)', 'emptyLongs = TypedEmpty(1)', 'emptyStrings = TypedEmpty(2)', '"): calling"'):
            self.assertIn(text, call)
        empty = vba_body(macro, 'Function TypedEmpty(')
        for text in ('On Error Resume Next', 'Split("")', 'TypedEmpty = Array()', 'could not be made'):
            self.assertIn(text, empty)
        item = vba_body(macro, 'Function ItemAt(')
        for text in ('Set entry = list(index)', 'On Error Resume Next', 'Err.Clear'):
            self.assertIn(text, item)
        for name in ('Function ComponentNames()', 'Function NewComponents(', 'Function MirrorMade(', 'Function MirrorResultText('):
            body = vba_body(macro, name)
            self.assertIn('ItemAt(', body, name)
            self.assertNotRegex(body, r'\bResult\(i\)|\ball\(i\)', name)
        self.assertIn('ItemAt(fresh, lower, entry, nameText)', vba_body(macro, 'Function MirrorMade('))
        mirror = vba_body(macro, 'Sub MirrorComponent(')
        for text in ('ArrayItems(corner, cornerLower, cornerUpper)', 'ArrayItems(orientationList, orientLower, orientUpper)', 'CDbl(corner(cornerLower + c))',
                     'CLng(orientationList(orientLower + number))', 'top-level component(s) before'):
            self.assertIn(text, mirror)
        # Round 25: the corner test moved into MirrorCheck (the loop and the ladder share it); its transform read is guarded the same way.
        check = vba_body(macro, 'Function MirrorCheck(')
        for text in ('ArrayItems(values, valueLower, valueUpper)', 'CDbl(corner(cornerLower + c))', 'values(valueLower + 9 + r)'):
            self.assertIn(text, check)
        self.assertNotIn('UBound(orientationList)', mirror)
        fillet = vba_body(macro, 'Function FilletAxis(')
        for text in ('ArrayItems(params, paramLower, paramUpper)', 'ArrayItems(total, totalLower, totalUpper)'):
            self.assertIn(text, fillet)
        # every step line says which procedure it is in
        self.assertIn('stepLabel = currentIdentity & ": ComponentNames GetComponents"', macro)
        self.assertIn('stepLabel = currentIdentity & ": ReadName2 Name2"', macro)
        self.assertIn('stepLabel = currentIdentity & ": MirrorCall MirrorComponents3"', macro)
        self.assertNotRegex(macro, r'stepLabel = currentIdentity & ": (Name2|GetComponents|MirrorComponents3)"')


class EdgeCoincident2023(Round19bBase):
    IDS = ('P03a', 'P16a', 'A05a', 'A05b')

    def test_the_refused_alignment_is_asked_again_as_closest_and_then_aligned_with_both_entities_selected_each_time(self):
        rows, app, entries = self.build(self.IDS, revision='31.1.0', edge_coincident_align1_error=5)
        self.assertEqual(rows['A05a']['status'], 'ok', rows['A05a'])
        self.assertEqual(rows['A05a']['mitigations']['mate-align-retry'], {'count': 1, 'primary_failed': 1, 'fallback_ok': 1})
        self.assertEqual(app.edge_coincident_refusals, 1)
        coincident = [c for c in self.calls(app, 'AddMate5') if c[1] == 0]
        self.assertEqual([c[2] for c in coincident], [1, 2])           # Align 1 was refused (error 5), Closest (2) was taken
        # Both entities are selected again before the retry: Select4 of two edges, the second appended, three times in all (the first try and the retry).
        picks = [c for c in app.calls if c[0] == 'Select4' and c[1] == 'Edge']
        self.assertTrue(len(picks) >= 4, picks)
        texts = self.options(entries, 'A05a')
        self.assertIn('mate-align-retry: AddMate5 with Align 2 answered error 1', texts)

    def test_every_answer_is_logged_when_closest_is_refused_too_and_aligned_makes_the_mate(self):
        original = sw.Document.AddMate5
        def refuse_closest(document, typ, align, *rest):
            if typ == 0 and align == 2:
                rest[-1].value = 5
                return None
            return original(document, typ, align, *rest)
        with patch.object(sw.Document, 'AddMate5', refuse_closest):
            rows, app, entries = self.build(self.IDS, revision='31.1.0', edge_coincident_align1_error=5)
        self.assertEqual(rows['A05a']['status'], 'ok', rows['A05a'])
        texts = [t for t in self.options(entries, 'A05a') if t.startswith('mate-align-retry')]
        self.assertEqual(texts, ['mate-align-retry: AddMate5 with Align 2 answered error 5', 'mate-align-retry: AddMate5 with Align 0 answered error 1'])
        self.assertEqual(rows['A05a']['mitigations']['mate-align-retry'], {'count': 1, 'primary_failed': 1, 'fallback_ok': 1})

    def test_when_every_alignment_is_refused_the_error_says_what_each_answered(self):
        original = sw.Document.AddMate5
        def refuse(document, typ, align, *rest):
            if typ == 0:
                rest[-1].value = 5
                return None
            return original(document, typ, align, *rest)
        with patch.object(sw.Document, 'AddMate5', refuse):
            rows, app, entries = self.build(self.IDS, revision='31.1.0')
        self.assertEqual(rows['A05a']['status'], 'failed')
        self.assertIn('SolidWorks AddMate5 error 5', rows['A05a']['error'])
        self.assertIn('; Align 2 answered error 5; Align 0 answered error 5', rows['A05a']['error'])
        self.assertEqual(rows['A05a']['mitigations']['mate-align-retry'], {'count': 1, 'primary_failed': 1, 'fallback_ok': 0})

    def test_without_the_ladder_the_field_error_ends_the_recipe(self):
        # The code as it stood: the first answer is the verdict.
        with patch.dict(self.scope, {'swMateCOINCIDENT': -1}):
            rows, app, entries = self.build(self.IDS, revision='31.1.0', edge_coincident_align1_error=5)
        self.assertEqual(rows['A05a']['status'], 'failed')
        self.assertIn('SolidWorks AddMate5 error 5', rows['A05a']['error'])
        self.assertNotIn('mate-align-retry', rows['A05a']['mitigations'])

    def test_a_good_revision_and_other_mates_are_untouched(self):
        rows, app, entries = self.build(self.IDS, revision='34.4.0')
        self.assertEqual(rows['A05a']['status'], 'ok', rows['A05a'])
        self.assertNotIn('mate-align-retry', rows['A05a']['mitigations'])
        self.assertEqual(rows['A05b']['status'], 'ok', rows['A05b'])

    def test_the_macro_has_the_same_ladder_and_remembers_the_picks_to_select_them_again(self):
        macro = self.artifacts['builders/dist/solidworks/FixtureBuilder.bas']
        create = vba_body(macro, 'Function CreateMate(')
        for text in ('kind = swMateCOINCIDENT And (errors = 3 Or errors = 4 Or errors = 5)', 'Array(swMateAlignCLOSEST, swMateAlignALIGNED)', 'If alignNow <> alignment Then',
                     'RecordMitigation "mate-align-retry", True, True', 'If Not ReplayPicks() Then Exit For', 'mate-align-retry: AddMate5 with Align ',
                     'fallbackSuccesses("mate-align-retry")', '"; Align " & CStr(alignNow) & " answered error " & CStr(errors)'):
            self.assertIn(text, create)
        self.assertLess(create.index('swMateCOINCIDENT And'), create.index('If errors <> swAddMateError_NoError Then Err.Raise'))
        pick = vba_body(macro, 'Sub Pick(')
        self.assertIn('If Not replayingPicks Then RememberPick entity, appendSelection, mark', pick)
        replay = vba_body(macro, 'Function ReplayPicks(')
        for text in ('doc.ClearSelection2 True', 'Pick pickEntities(i), pickAppends(i), pickMarks(i)', 'replayingPicks = False'):
            self.assertIn(text, replay)
        self.assertIn('pickCount = -1', vba_body(macro, 'Sub PickReference('))
        self.assertIn('Private Const swMateAlignCLOSEST As Long = 2', macro)
        self.assertIn('Private Const swMateAlignALIGNED As Long = 0', macro)
        python = self.artifacts['builders/dist/solidworks/build_solidworks.py']
        self.assertIn("record_mitigation('mate-align-retry', primary_failed=True, always=True)", python)


if __name__ == '__main__':
    unittest.main()
