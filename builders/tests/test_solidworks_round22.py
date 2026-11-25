"""Round 22: the field run of 2026.11.24.6 on SolidWorks 2023 (revision 31): 142 recipes ok, 6 failed (A05a, A20a-c, A24a-b).

What the run showed, and what the mock now models (so the builder as it was fails these tests):
  1. A24 FLEXIBLE DRAG (a, b). The handle of the pin found through the top assembly reads GetTotalTransform (50,0,10), Transform2 (50,0,10) and box centre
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
                                   'Transform2 (50,0,10) mm, box centre (50,0,20) mm, carried by its instance it should read (50,0,10) mm: it is the part in the top assembly')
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
                               'box centre (56,0,20), wanted (56,0,10); the box says moved')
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
        self.assertIn('GetTotalTransform (0,0,10), box centre (0,0,20)', kept[0])        # the kept handle reads the old pose

    def test_the_ladder_without_the_drag_operator_fails_on_this_part_as_in_the_field(self):
        with patch.object(self.scope['Builder'], 'drag_operator_move', lambda builder, child, translation: 'GetDragOperator returned Nothing'):
            rows, app, entries = self.build_asm(('A24a',), revision='31.1.0', **FIELD)
        self.assertEqual(rows['A24a']['status'], 'failed')
        self.assertIn('did not move by [6, 0, 0] mm: GetDragOperator returned Nothing; SetTransformAndSolve2 returned True with the world transform and True with the local transform',
                      rows['A24a']['error'])
        self.assertEqual(len(self.moves(entries)), 16)           # four routes, four rungs each (round 21's three plus the operator)

    def test_a_drag_that_moves_nothing_or_answers_false_falls_through_to_the_earlier_rungs(self):
        for flag in ('drag_operator_ignored', 'drag_operator_collision'):
            with self.subTest(flag=flag):
                rows, app, entries = self.build_asm(('A24a',), revision='31.1.0', drag_operator_available=True, **{flag: True})
                self.assertEqual(rows['A24a']['status'], 'ok', rows['A24a'])
                self.assertEqual(rows['A24a']['mitigations']['flexible-move-drag-operator'], {'count': 1})
                self.assertEqual(rows['A24a']['mitigations']['flexible-move-world-transform'], {'count': 1})
                first, second = self.moves(entries)[:2]
                self.assertIn('IDragOperator: AddComponent returned True', first)
                self.assertTrue(first.endswith('the box says not moved'), first)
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
        self.assertEqual(rows['A24a']['mitigations'], {'flexible-move-drag-operator': {'count': 1}, 'flexible-move-world-transform': {'count': 1}})

    def test_the_macro_has_the_same_first_rung_the_same_expected_pose_and_judges_from_a_fresh_part(self):
        macro = self.artifacts['builders/dist/solidworks/FixtureBuilder.bas']
        drag = vba_body(macro, 'Sub DragComponent(')
        self.assertLess(drag.index('RecordMitigation "flexible-move-drag-operator"'), drag.index('DragOperatorMove(component, shiftX, shiftY, shiftZ)'))
        self.assertLess(drag.index('DragOperatorMove(component'), drag.index('RecordMitigation "flexible-move-world-transform"'))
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


if __name__ == '__main__':
    unittest.main()
