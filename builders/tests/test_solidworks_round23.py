"""Round 23: the field run of 2026.11.25.1 on SolidWorks 2026 (a volunteer): 143 recipes ok, 5 failed (A20a-c, A24a-b).

A20 MIRROR (a, b, c). The zero-length ReDim of round 22 is gone and MirrorComponents3 now runs, but every form made nothing: "returned an array
(UBound -1, 0 object(s)); no new component; last feature MateGroup", and form 4 "the plane feature gave no IRefPlane". The mirror plane was taken
as the NEWEST feature after InsertRefPlane, and in an assembly that is the Mates folder (MateGroup): the reference plane goes above it. The same
run built A21c, whose pattern axis (a 3D sketch line, InsertAxis2) is also taken as the newest feature, so an axis goes below the Mates folder.
The mock now models both; the builder takes the newest RefPlane instead.

A24 (a, b), the same run. The drag operator (rung 0) answered False from AddComponent for the pin found through the top assembly: "AddComponent
returned False, CollisionDetectionEnabled = False, BeginDrag returned True, Drag returned False, EndDrag called", nothing moved. SetTransformAndSolve2
(world, then local) and a Transform2 put + rebuild answered True and put EVERY handle of the pin (fresh from the top instance's GetChildren, from the
component tree) at the pose it has in its own subassembly: Transform2 (0,0,10), GetTotalTransform (0,0,10), box center (0,0,20); wanted (56,0,10). The
mock now models those (drag_operator_refuses_non_selected, flexible_stas2_resets_child) and the two things the builder does about them: rung 0 is given
the component ISelectionMgr.GetSelectedObjectsComponent4 answers for the pin selected by its full path, and before SetTransformAndSolve2 the pin is moved by a
TEMPORARY Concentric mate (AddMate5) to a reference axis through the wanted place (deleted afterwards, with the axis and its 3D sketch).
"""
import unittest
from unittest.mock import patch

from builders.mock import solidworks_com as sw
from builders.mock.solidworks_signatures import validate_call
from builders.tests.test_solidworks_api import validate_vba_dispatch
from builders.tests.test_solidworks_round19b_asm import Round19bBase
from builders.tests.test_solidworks_round21_sm2021 import vba_body


class MirrorPlaneIsTheNewPlane(Round19bBase):
    def test_every_mirror_builds_on_the_new_reference_plane(self):
        rows, app, entries = self.build_asm(('A20a', 'A20b', 'A20c'))
        for design_id in ('A20a', 'A20b', 'A20c'):
            self.assertEqual(rows[design_id]['status'], 'ok', rows[design_id])
            lines = [t for t in self.options(entries, design_id) if t.startswith('reference plane ')]
            self.assertEqual(len(lines), 1, lines)
            self.assertRegex(lines[0], r'^reference plane \d+ mm from (YZ|XZ): RefPlane\d+ \(RefPlane\)$')

    def test_the_newest_feature_as_the_plane_fails_as_in_the_field(self):
        # The builder as it was: the newest feature after InsertRefPlane, which in an assembly is the Mates folder.
        with patch.dict(self.scope, {'newest_of_type': lambda doc, wanted: self.scope['newest_feature'](doc)}):
            rows, app, entries = self.build_asm(('A20a',))
        self.assertEqual(rows['A20a']['status'], 'failed', rows['A20a'])
        self.assertIn('MirrorComponents3 made no component in any of its forms', rows['A20a']['error'])
        self.assertIn('last feature MateGroup', rows['A20a']['error'])
        self.assertRegex(self.options(entries, 'A20a')[0], r'^reference plane 20 mm from YZ: MateGroup\d+ \(MateGroup\)$')
        self.assertIn('the plane feature gave no IRefPlane', self.options(entries, 'A20a')[-1])

    def test_the_mock_keeps_a_new_plane_above_the_mates_folder_and_a_new_axis_below_it(self):
        app = sw.Application()
        doc = app.NewDocument('assembly', 0, 0.0, 0.0)
        doc.mate_box['assembly'] = True
        plane = sw.Feature(app, 'RefPlane')
        doc.latest = plane
        self.assertEqual(doc.FeatureByPositionReverse(0).GetTypeName2(), 'MateGroup')
        self.assertIs(doc.FeatureByPositionReverse(1), plane)
        axis = sw.Feature(app, 'RefAxis')
        doc.latest = axis
        self.assertIs(doc.FeatureByPositionReverse(0), axis)

    def test_the_macro_takes_the_newest_refplane_and_logs_it(self):
        macro = self.artifacts['builders/dist/solidworks/FixtureBuilder.bas']
        body = vba_body(macro, 'Function ReferencePlaneAt(')
        self.assertIn('Set feature = NewestOfType("RefPlane")', body)
        self.assertNotIn('NewestFeature()', body)
        self.assertIn('NoteOption "reference plane "', body)
        newest = vba_body(macro, 'Function NewestOfType(')
        self.assertIn('If feature.GetTypeName2() = wanted Then Set NewestOfType = feature', newest)


# The field of 2026.11.25.1: the operator refuses a handle that did not come from the selection manager, SetTransformAndSolve2 resets the child to its
# subassembly-local pose, and (what is not known from the field) no selection form of a component path gives a component.
FIELD = dict(drag_operator_available=True, drag_operator_refuses_non_selected=True, flexible_stas2_resets_child=True, component_select_by_path_fails=True,
             child_transform2_world=True, concentric_mate_moves_flexible_child=True)


class FlexibleMoveTemporaryMate(Round19bBase):
    def moves(self, entries, recipe='A24a'):
        return [t for t in self.options(entries, recipe) if t.startswith('move ')]

    def run_spied(self, ids=('A24a', 'A24b'), **flags):
        """build_asm, with what the temporary-mate rung leaves behind (mates, features, the pin's pose) read after every call of it."""
        seen = []
        original = self.scope['Builder'].move_by_temporary_mate
        def spy(builder, path, start, wanted, read):
            before = (builder.mate_count(), sorted(builder.feature_names()))
            result = original(builder, path, start, wanted, read)
            pin = builder.fresh_child(path)
            seen.append(dict(path=path, result=result, before=before, after=(builder.mate_count(), sorted(builder.feature_names())),
                             pose=[round(v * 1000, 6) for v in pin.GetTotalTransform(True).ArrayData[9:12]], mates=len(builder.doc.mates),
                             sketch_open=builder.doc.SketchManager.open_3d))
            return result
        with patch.object(self.scope['Builder'], 'move_by_temporary_mate', spy):
            rows, app, entries = self.build_asm(ids, revision='26.1.0', **flags)
        return rows, app, entries, seen

    def test_the_field_ladder_as_it_was_leaves_the_pin_at_its_subassembly_pose(self):
        # Rung 0 with the handle found through the top assembly (refused), then SetTransformAndSolve2 twice and a Transform2 put: (0,0,10), as in the field.
        with patch.object(self.scope['Builder'], 'selected_component', lambda builder, component: (None, 'not tried')), \
                patch.object(self.scope['Builder'], 'move_by_temporary_mate', lambda builder, path, start, wanted, read: (False, 'not tried')):
            rows, app, entries = self.build_asm(('A24a',), revision='26.1.0', **FIELD)
        self.assertEqual(rows['A24a']['status'], 'failed', rows['A24a'])
        self.assertIn('did not move by [6, 0, 0] mm', rows['A24a']['error'])
        self.assertIn('IDragOperator: AddComponent returned False, CollisionDetectionEnabled = False, BeginDrag returned False', rows['A24a']['error'])
        lines = self.moves(entries)
        self.assertEqual(len(lines), 4, lines)
        self.assertTrue(lines[0].startswith('move pair2/pin by [6, 0, 0] mm, IDragOperator: AddComponent returned False'), lines[0])
        for text in lines[1:]:
            self.assertIn('Transform2 (0,0,10), GetTotalTransform (0,0,10), box center (0,0,20), wanted (56,0,10); the box says not moved', text)
        self.assertIn('SetTransformAndSolve2 with the world transform returned True', lines[1])
        self.assertIn('SetTransformAndSolve2 with the local transform returned True', lines[2])
        self.assertIn('Transform2 put and the assembly rebuilt', lines[3])

    def test_the_pin_is_moved_by_a_temporary_concentric_mate_and_nothing_is_left_behind(self):
        rows, app, entries, seen = self.run_spied(**FIELD)
        for design_id in ('A24a', 'A24b'):
            with self.subTest(design=design_id):
                self.assertEqual(rows[design_id]['status'], 'ok', rows[design_id])
                self.assertTrue(rows[design_id]['placements'].startswith('pass'), rows[design_id]['placements'])
        self.assertEqual(rows['A24a']['mitigations'], {'flexible-move-drag-operator': {'count': 1},
                                                      'flexible-move-temporary-mate': {'count': 1, 'primary_failed': 1, 'fallback_ok': 1}})
        self.assertEqual(rows['A24b']['mitigations']['flexible-move-temporary-mate'], {'count': 2, 'primary_failed': 2, 'fallback_ok': 2})
        self.assertNotIn('flexible-move-world-transform', rows['A24b']['mitigations'])
        self.assertEqual(self.calls(app, 'SetTransformAndSolve2'), [])
        self.assertEqual(len(seen), 3)
        for item in seen:
            self.assertEqual(item['result'], (True, 'temporary Concentric mate moved the part'))
            # no mate, no axis, no 3D sketch left: the same features and the same mate count as before; the pin is where it was moved to, and stays there
            self.assertEqual(item['before'], item['after'])
            self.assertEqual((item['before'][0], item['mates']), (0, 0))
        self.assertEqual([item['pose'] for item in seen], [[56.0, 0.0, 10.0], [56.0, 0.0, 10.0], [-6.0, 0.0, 10.0]])
        # the calls: one axis (3D sketch line + InsertAxis2) through the wanted place, one Concentric (swMateCONCENTRIC 1, Closest 2) mate, three deletions
        mates = [c for c in app.calls if c[0] == 'AddMate5']
        self.assertEqual([c[1:3] for c in mates if c[1] == 1], [(1, 2)] * 3)
        lines = [c for c in app.calls if c[0] == 'CreateLine' and tuple(c[1:4]) != (0, 0, 0)]      # (not the axes through the origin of other recipes)
        self.assertEqual([[round(v * 1000, 6) for v in c[1:4]] for c in lines], [[56.0, 0.0, 10.0], [56.0, 0.0, 10.0], [-6.0, 0.0, 10.0]])
        self.assertEqual(len([c for c in app.calls if c[0] == 'InsertAxis2']), len([c for c in app.calls if c[0] == 'CreateLine']))
        # per run: the mate, the axis and the one 3D sketch (the mock makes one feature per 3D sketch, as SolidWorks does)
        self.assertEqual(len([c for c in app.calls if c[0] == 'DeleteSelection2']), 3 * 3)
        for owner, member, args, access in app.dispatch_calls:
            if access == 'method':
                validate_call(owner, member, args)

    def test_every_step_is_logged_one_move_line_per_reading(self):
        rows, app, entries, seen = self.run_spied(('A24a',), **FIELD)
        lines = self.moves(entries)
        self.assertEqual(len(lines), 3, lines)
        self.assertIn('IDragOperator: AddComponent returned False, CollisionDetectionEnabled = False, BeginDrag returned False', lines[0])
        self.assertEqual(lines[1], 'move pair2/pin by [6, 0, 0] mm, temporary Concentric mate to the axis (axis through (56,0,10) mm along (0,0,1); '
                                   'AddMate5 Concentric: Align 2 answered error 1; mates 0 -> 1): Transform2 (56,0,10), GetTotalTransform (56,0,10), '
                                   'box center (56,0,20), wanted (56,0,10); the box says moved')
        self.assertEqual(lines[2], 'move pair2/pin by [6, 0, 0] mm, temporary mate, axis and 3D sketch deleted and the assembly rebuilt: Transform2 (56,0,10), '
                                   'GetTotalTransform (56,0,10), box center (56,0,20), wanted (56,0,10); the box says moved')
        handle = [t for t in self.options(entries, 'A24a') if t.startswith('drag handle of ')]
        self.assertEqual(len(handle), 1, handle)
        self.assertIn('no selection gave a component (', handle[0])
        self.assertEqual(handle[0].count('SelectByID2 returned False, 0 selected, GetSelectedObjectsComponent4 gave nothing'), 3)

    def test_the_operator_given_the_selected_handle_moves_the_pin_and_no_later_rung_runs(self):
        flags = dict(drag_operator_available=True, drag_operator_refuses_non_selected=True, child_transform2_world=True)
        rows, app, entries, seen = self.run_spied(**flags)
        for design_id in ('A24a', 'A24b'):
            self.assertEqual(rows[design_id]['status'], 'ok', rows[design_id])
        self.assertEqual(rows['A24a']['mitigations'], {'flexible-move-drag-operator': {'count': 1}})
        self.assertEqual(seen, [])
        (text,) = self.moves(entries)
        self.assertEqual(text, 'move pair2/pin by [6, 0, 0] mm, IDragOperator: AddComponent returned True, CollisionDetectionEnabled = False, '
                               'BeginDrag returned True, Drag returned True, EndDrag called: Transform2 (56,0,10), GetTotalTransform (56,0,10), '
                               'box center (56,0,20), wanted (56,0,10); the box says moved')
        (note,) = [t for t in self.options(entries, 'A24a') if t.startswith('drag handle of ')]
        self.assertRegex(note, r'^drag handle of \S+: selected as \S+@\S+: SelectByID2 returned True, 1 selected, GetSelectedObjectsComponent4 gave a component$')
        self.assertEqual([c[0] for c in app.calls if c[0] in ('GetSelectedObjectsComponent4', 'DragOperatorAddComponent')][:2],
                         ['GetSelectedObjectsComponent4', 'DragOperatorAddComponent'])
        self.assertEqual(self.calls(app, 'SetTransformAndSolve2'), [])
        for owner, member, args, access in app.dispatch_calls:
            if access == 'method':
                validate_call(owner, member, args)

    def test_a_selected_handle_the_operator_refuses_falls_back_to_the_current_handle(self):
        class Refusing(sw.DragOperator):
            def AddComponent(self, component, rigid):
                self.app.record('DragOperatorAddComponent', component.name, rigid)
                if isinstance(component, sw.SelectedHandle):
                    return False
                self.components.append(component)
                return True
        with patch.object(sw, 'DragOperator', Refusing):
            rows, app, entries = self.build_asm(('A24a',), revision='26.1.0', drag_operator_available=True)
        self.assertEqual(rows['A24a']['status'], 'ok', rows['A24a'])
        self.assertIn('IDragOperator: AddComponent returned False (selected handle) and True (current handle), CollisionDetectionEnabled = False', self.moves(entries)[0])

    def test_a_pin_that_goes_back_when_the_mate_is_deleted_fails_with_both_readings(self):
        rows, app, entries, seen = self.run_spied(('A24a',), mate_delete_snaps_back=True, **FIELD)
        self.assertEqual(rows['A24a']['status'], 'failed', rows['A24a'])
        self.assertIn('the part pair2/pin went back when the temporary Concentric mate was deleted: it read (56,0,10) mm with the mate and (50,0,10) mm after '
                      'the mate, its axis and its 3D sketch were deleted and the assembly rebuilt, wanted (56,0,10) mm; the mate is not kept', rows['A24a']['error'])
        lines = self.moves(entries)[:3]      # (the other routes to the part are then tried, as for any failed ladder)
        self.assertTrue(lines[1].startswith('move pair2/pin by [6, 0, 0] mm, temporary Concentric mate to the axis'), lines[1])
        self.assertTrue(lines[2].startswith('move pair2/pin by [6, 0, 0] mm, temporary mate, axis and 3D sketch deleted'), lines[2])
        self.assertTrue(lines[2].endswith('Transform2 (50,0,10), GetTotalTransform (50,0,10), box center (50,0,20), wanted (56,0,10); the box says not moved'), lines[2])

    def test_a_mate_that_does_not_move_the_pin_is_cleaned_up_and_the_next_rungs_run(self):
        # A Concentric mate that answers no mate (error 0 for every alignment): nothing is left, the transform rungs follow (and fail as in the field).
        original = sw.Document.AddMate5
        def refuse(doc, typ, *rest):
            if typ == 1:
                rest[-1].value = 0
                return None
            return original(doc, typ, *rest)
        with patch.object(sw.Document, 'AddMate5', refuse):
            rows, app, entries, seen = self.run_spied(('A24a',), **FIELD)
        self.assertEqual(rows['A24a']['status'], 'failed', rows['A24a'])
        self.assertEqual(seen[0]['result'][0], False)
        self.assertIn('AddMate5 Concentric made no mate (Align 2 answered error 0, Align 0 answered error 0, Align 1 answered error 0)', seen[0]['result'][1])
        self.assertEqual(seen[0]['before'], seen[0]['after'])
        self.assertIn('did not move by [6, 0, 0] mm', rows['A24a']['error'])
        self.assertEqual(rows['A24a']['mitigations']['flexible-move-temporary-mate'], {'count': 1, 'primary_failed': 1, 'fallback_ok': 0})

    def delete_failing(self, **flags):
        return self.run_spied(('A24a',), delete_selection_fails_kinds={'MateFeature'}, **flags)

    def test_a_rung_that_cannot_clean_up_stops_the_recipe_on_every_path(self):
        # Path 1: the mate moved the pin and cannot be deleted. Path 2: the mate did not move the pin (the mock's default) and cannot be deleted.
        for label, flags in (('moved', FIELD), ('not moved', dict(FIELD, concentric_mate_moves_flexible_child=False))):
            with self.subTest(path=label):
                rows, app, entries, seen = self.delete_failing(**flags)
                self.assertEqual(rows['A24a']['status'], 'failed', rows['A24a'])
                self.assertIn('the temporary Concentric mate rung for pair2/pin left mates ', rows['A24a']['error'])
                self.assertIn('no later rung runs on it', rows['A24a']['error'])
                self.assertEqual(self.calls(app, 'SetTransformAndSolve2'), [])       # a later rung never ran on the stray mate

    def test_a_failing_rung_that_cleaned_up_falls_through_and_the_assembly_has_the_mates_it_had(self):
        rows, app, entries, seen = self.run_spied(('A24a',), **dict(FIELD, concentric_mate_moves_flexible_child=False))
        self.assertEqual(rows['A24a']['status'], 'failed', rows['A24a'])
        self.assertEqual(seen[0]['result'][0], False)
        self.assertEqual((seen[0]['before'], seen[0]['mates']), (seen[0]['after'], 0))
        self.assertGreater(len(self.calls(app, 'SetTransformAndSolve2')), 0)

    def test_the_new_mate_is_found_by_comparing_the_mate_group_not_as_the_newest(self):
        def broken(builder):
            raise RuntimeError('newest_mate must not be needed')
        with patch.object(self.scope['Builder'], 'newest_mate', broken):
            rows, app, entries, seen = self.run_spied(('A24a',), **FIELD)
        self.assertEqual(rows['A24a']['status'], 'ok', rows['A24a'])
        self.assertEqual((seen[0]['before'], seen[0]['mates']), (seen[0]['after'], 0))

    def test_the_mate_rung_selects_its_own_handle_where_the_drag_operator_never_ran(self):
        flags = dict(FIELD, drag_operator_available=False, component_select_by_path_fails=False)
        rows, app, entries, seen = self.run_spied(('A24a',), **flags)
        self.assertEqual(rows['A24a']['status'], 'ok', rows['A24a'])
        texts = self.options(entries, 'A24a')
        self.assertTrue([t for t in texts if t.startswith('temporary mate handle of ') and 'selected as' in t], texts)
        self.assertIn('temporary mate: the face is mapped through the handle selected for the mate', texts)
        self.assertIn('GetSelectedObjectsComponent4', [c[0] for c in app.calls])
        # where no selection gives a component the handle of the route is used, and the log says so
        rows, app, entries, seen = self.run_spied(('A24a',), **dict(flags, component_select_by_path_fails=True))
        self.assertIn('temporary mate: the face is mapped through the handle found by the route (no selected handle)', self.options(entries, 'A24a'))

    def test_the_mate_rung_does_not_select_again_after_the_operator_tried(self):
        rows, app, entries, seen = self.run_spied(('A24a',), **dict(FIELD, drag_operator_available=True))
        texts = self.options(entries, 'A24a')
        self.assertEqual(len([t for t in texts if t.startswith('drag handle of ')]), 1)
        self.assertEqual([t for t in texts if t.startswith('temporary mate handle of ')], [])
        self.assertIn('temporary mate: the face is mapped through the handle found by the route (no selected handle)', texts)

    def test_an_axis_that_is_not_new_is_never_mated_to(self):
        rows, app, entries, seen = self.run_spied(('A24a',), **dict(FIELD, insert_axis_makes_nothing=True))
        self.assertEqual(rows['A24a']['status'], 'failed', rows['A24a'])
        self.assertEqual(seen[0]['result'][0], False)
        self.assertIn('InsertAxis2 made no axis', seen[0]['result'][1])
        self.assertEqual([c for c in app.calls if c[0] == 'AddMate5' and c[1] == 1], [])
        self.assertEqual((seen[0]['before'], seen[0]['sketch_open']), (seen[0]['after'], False))

    def test_a_3d_sketch_left_open_by_an_error_is_closed_and_deleted(self):
        real = sw.SketchManager.CreateLine
        def fails(manager, x1, y1, z1, x2, y2, z2):
            if x1:
                raise RuntimeError('CreateLine refused')
            return real(manager, x1, y1, z1, x2, y2, z2)
        with patch.object(sw.SketchManager, 'CreateLine', fails):
            rows, app, entries, seen = self.run_spied(('A24a',), **FIELD)
        self.assertEqual(seen[0]['result'][0], False)
        self.assertIn('CreateLine refused', seen[0]['result'][1])
        self.assertEqual(seen[0]['sketch_open'], False)
        self.assertEqual(seen[0]['before'], seen[0]['after'])
        self.assertEqual(len([c for c in app.calls if c[0] == 'Insert3DSketch']) % 2, 0)       # every open has its close

    def test_the_mock_makes_a_3d_sketch_one_feature(self):
        app = sw.Application(revision='26.1.0')
        doc = app.NewDocument('assembly', 0, 0.0, 0.0)
        doc.SketchManager.Insert3DSketch(True)
        doc.SketchManager.Insert3DSketch(True)
        self.assertEqual([f.kind for f in doc.tree], ['Sketch'])

    def test_the_mock_moves_a_child_by_a_top_level_concentric_mate_and_keeps_it_where_the_delete_leaves_it(self):
        app = sw.Application(revision='26.1.0')
        app.concentric_mate_moves_flexible_child = True
        doc = app.NewDocument('assembly', 0, 0.0, 0.0)
        pair = sw.Component(app, 'pair', None, doc.state)
        pair._solving = 1
        pin = sw.Component(app, 'P16a', sw.pin_model(app), doc.state)
        pin.parent = pair
        pair.children.append(pin)
        pair.transform = sw.MathTransform(app, (1.0, 0, 0, 0, 1.0, 0, 0, 0, 1.0, 0.05, 0, 0, 1.0, 0, 0, 0))
        pin.transform = sw.MathTransform(app, (1.0, 0, 0, 0, 1.0, 0, 0, 0, 1.0, 0, 0, 0.01, 1.0, 0, 0, 0))
        axis = sw.Feature(app, 'RefAxis')
        axis.axis_origin, axis.direction = (0.056, 0.0, 0.0), (0.0, 0.0, 1.0)
        entity = pin.GetCorrespondingEntity(pin.model.part_bodies[0].faces[0])
        app.selections = [(entity, 1), (axis, 1)]
        errors = type('E', (), {'value': 0})()
        self.assertIsNotNone(self.scope['api_interface'](doc, 'AssemblyDoc').AddMate5(1, 2, False, 0, 0, 0, 1, 1, 0, 0, 0, False, False, 0, errors))
        self.assertEqual([round(v * 1000, 6) for v in pin.total()[9:12]], [56.0, 0.0, 10.0])
        (entry,) = doc.mate_group().subfeatures
        app.selections = [(entry, 0)]
        self.assertTrue(doc.Extension.DeleteSelection2(0))
        self.assertEqual((doc.mates, doc.mate_group().subfeatures), ([], []))
        self.assertEqual([round(v * 1000, 6) for v in pin.total()[9:12]], [56.0, 0.0, 10.0])

    def test_the_old_handle_is_refused_and_the_selected_one_accepted_by_the_mock_operator(self):
        app = sw.Application(revision='26.1.0')
        app.drag_operator_refuses_non_selected = True
        doc = app.NewDocument('assembly', 0, 0.0, 0.0)
        pair = sw.Component(app, 'pair', None, doc.state)
        pair._solving = 1
        pin = sw.Component(app, 'P16a', None, doc.state)
        pin.parent = pair
        pair.children.append(pin)
        operator = sw.DragOperator(app, doc.state)
        self.assertFalse(operator.AddComponent(pin, False))
        app.selections = [(pin, 0)]
        self.assertTrue(operator.AddComponent(doc.SelectionManager.GetSelectedObjectsComponent4(1, -1), False))
        self.assertIsNone(doc.SelectionManager.GetSelectedObjectsComponent4(2, -1))

    def test_the_macro_has_the_selected_handle_and_the_temporary_mate_rung(self):
        macro = self.artifacts['builders/dist/solidworks/FixtureBuilder.bas']
        drag = vba_body(macro, 'Sub DragComponent(')
        self.assertLess(drag.index('DragOperatorMove(start'), drag.index('TemporaryMateMove(path, start'))
        self.assertLess(drag.index('TemporaryMateMove(path, start'), drag.index('RecordMitigation "flexible-move-world-transform"'))
        self.assertIn('dragText = dragText & "; " & mateText', drag)
        operator = vba_body(macro, 'Function DragOperatorMove(')
        self.assertLess(operator.index('Set selected = SelectedComponent(component, selectionNote)'), operator.index('dragOperator.AddComponent(selected, False)'))
        self.assertIn('(selected handle) and', operator)
        self.assertIn('dragOperator.AddComponent(component, False)', operator)
        selecting = vba_body(macro, 'Function SelectedComponent(')
        self.assertIn('doc.Extension.SelectByID2(forms(i), "COMPONENT", 0#, 0#, 0#, False, 0, Nothing, 0)', selecting)
        self.assertIn('doc.SelectionManager.GetSelectedObjectsComponent4(1, -1)', selecting)
        mate = vba_body(macro, 'Function TemporaryMateMove(')
        order = ['RecordMitigation "flexible-move-temporary-mate", True, True', 'Set mateNamesBefore = MateNames()', 'SelectedComponent(start, selectionNote)', 'component.GetModelDoc2()',
                 'surface.IsCylinder()', 'AxisThrough(', 'component.GetCorrespondingEntity(face)',
                 'AssemblyDocument(doc).AddMate5(swMateCONCENTRIC, alignNow,', 'MoveRead(path, "temporary Concentric mate to the axis (',
                 'CleanUpTemporary(namesBefore, mateNamesBefore)', 'doc.EditRebuild3', 'MoveRead(path, "temporary mate, axis and 3D sketch deleted and the assembly rebuilt"',
                 'TemporaryLeftovers(namesBefore, mateNamesBefore)', 'went back when the temporary Concentric mate was deleted', 'fallbackSuccesses("flexible-move-temporary-mate")']
        self.assertEqual([mate.index(t) for t in order], sorted(mate.index(t) for t in order))
        self.assertNotIn('NewestMate()', mate)       # the new mate is found by comparing the MateGroup before and after, not as the newest
        self.assertIn('(CDbl(wanted(j)) - CDbl(totalValues(9 + j)) * 1000#) * 0.001', mate)       # the axis target as the Python twin has it
        axis = vba_body(macro, 'Function AxisThrough(')
        self.assertIn('InsertAxis2 made no axis', axis)
        self.assertLess(axis.index('sketch3dOpen = True'), axis.index('sketch3dOpen = False'))
        self.assertIn('If sketch3dOpen Then', vba_body(macro, 'Function CleanUpTemporary('))
        self.assertIn('NewestOfType("RefPlane")', vba_body(macro, 'Function ReferencePlane('))
        self.assertIn('Private Const swMateCONCENTRIC As Long = 1', macro)
        self.assertIn('Set made = NewestOfType("RefAxis")', vba_body(macro, 'Function AxisThrough('))
        deleting = vba_body(macro, 'Function DeleteFeatureNow(')
        self.assertIn('feature.Select2(False, 0)', deleting)
        self.assertIn('doc.Extension.DeleteSelection2(0)', deleting)
        checked = validate_vba_dispatch(macro)
        self.assertIn(('ISelectionMgr', 'GetSelectedObjectsComponent4'), checked)
        python = self.artifacts['builders/dist/solidworks/build_solidworks.py']
        self.assertIn("record_mitigation('flexible-move-temporary-mate', primary_failed=True, always=True)", python)
        self.assertIn('def move_by_temporary_mate(self, path, start, wanted, read):', python)
        self.assertIn('def selected_component(self, component):', python)


if __name__ == '__main__':
    unittest.main()
