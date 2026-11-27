"""Round 28: the field run of 2026.11.26.2 on SolidWorks 2023, A20b (mirror an instance about Y = 40).

EditUndo2(1) does not remove a MirrorComponents3 result on SolidWorks 2023. The orientation loop tried 3, 0, 2, 1; every try left its copy in the
assembly, and because the made component was the first name not in the ORIGINAL snapshot, every try was judged on the first try's copy (P04a-2: the
same corner every time). Then the restore raised "left 4 new component(s)". The mock models it (app.mirror_undo_does_nothing).

  1. mirror_restore deletes what the try made when undo did not (the new MirrorCompFeat, then any new top-level component): mirror-cleanup-delete.
  2. The orientation loop restores between every try (it used a bare EditUndo2).
  3. The component judged is the one THIS call made (a snapshot taken right before it); two new components fail the try.
"""
import re
import unittest
from unittest.mock import patch

from builders.mock import solidworks_com as sw
from builders.tests.test_solidworks_round19b_asm import Round19bBase
from builders.tests.test_solidworks_round21_sm2021 import vba_body

OLD_MESSAGE = re.compile(r'left \d+ new component\(s\)')


class FieldBase(Round19bBase):
    # Y plane: the orientations are tried 3, 0, 2, 1. With the enum shifted by one the right one is 0, the second try (the field's order of events).
    FIELD = dict(revision='31.5.0', mirror_undo_does_nothing=True, mirror_orientation_shift=1)

    def build_b(self, ids=('A20b',), **flags):
        return self.build_asm(ids, **{**self.FIELD, **flags})

    def texts(self, entries, recipe='A20b'):
        return self.options(entries, recipe)


class UndoDoesNothingField(FieldBase):
    def test_a20b_passes_when_undo_leaves_the_mirror_and_the_second_orientation_is_right(self):
        rows, app, entries = self.build_b()
        self.assertEqual(rows['A20b']['status'], 'ok', rows['A20b'])
        self.assertTrue(rows['A20b']['placements'].startswith('pass'), rows['A20b']['placements'])
        self.assertNotRegex(rows['A20b'].get('error', ''), OLD_MESSAGE)
        # the first copy was deleted, so the second try's copy has the same instance name again (without the delete it would be P04a-3)
        made = [m for t in self.texts(entries) for m in re.findall(r'made (P04a-\d+)', t)]
        self.assertEqual(made, ['P04a-2', 'P04a-2'], made)

    def test_each_try_is_judged_on_its_own_copy_so_the_corners_differ_between_orientations(self):
        rows, app, entries = self.build_b()
        puts = [t.split(' puts ')[1] for t in self.texts(entries) if t.startswith('mirror orientation') and ' puts the rounded corner at ' in t]
        self.assertEqual(len(puts), 2, puts)
        self.assertNotEqual(puts[0], puts[1], 'the field showed the same corner for every try: each try was judged on the first copy')
        self.assertNotIn('wanted', puts[1])

    def test_the_cleanup_by_delete_is_logged_and_the_mitigation_counted(self):
        rows, app, entries = self.build_b()
        texts = self.texts(entries)
        self.assertTrue(any(t.startswith('mirror cleanup after the orientation loop: EditUndo2 left ') for t in texts), texts)
        self.assertTrue(any(t.startswith('mirror cleanup: feature ') and 'DeleteSelection2 returned True' in t for t in texts), texts)
        self.assertTrue(any('the assembly is back to its snapshot' in t for t in texts), texts)
        self.assertEqual(rows['A20b']['mitigations']['mirror-cleanup-delete'], {'count': 1, 'primary_failed': 1, 'fallback_ok': 1})
        self.assertEqual(rows['A20b']['mitigations']['mirror-orientation-next'], {'count': 1, 'primary_failed': 1, 'fallback_ok': 1})
        deletes = [c for c in app.calls if c[0] == 'DeleteSelection2']
        self.assertTrue(deletes)
        self.assertEqual({c[1] for c in deletes}, {3})          # swDelete_Children (1) + swDelete_Absorbed (2)

    def test_every_try_goes_through_the_restore_not_a_bare_undo(self):
        seen = []
        real = self.scope['Builder'].mirror_restore

        def spy(builder, assembly, rung, before, tree_before):
            seen.append(rung)
            return real(builder, assembly, rung, before, tree_before)
        with patch.object(self.scope['Builder'], 'mirror_restore', spy):
            rows, app, entries = self.build_b()
        self.assertEqual(rows['A20b']['status'], 'ok', rows['A20b'])
        self.assertEqual(seen, ['the orientation loop'])

    def test_with_the_old_undo_only_restore_the_field_failure_is_the_old_message(self):
        def undo_only(builder, assembly, rung, before, tree_before):
            for _ in range(4):
                if not builder.mirror_left(assembly, before, tree_before):
                    return
                builder.doc.EditUndo2(1)
            left = builder.mirror_left(assembly, before, tree_before)
            if left:
                raise RuntimeError('the mirror rung %s left %s in the assembly' % (rung, left))
        with patch.object(self.scope['Builder'], 'mirror_restore', undo_only):
            rows, app, entries = self.build_b()
        self.assertEqual(rows['A20b']['status'], 'failed')
        self.assertRegex(rows['A20b']['error'], OLD_MESSAGE)

    def test_the_ladder_also_cleans_up_by_delete_when_the_whole_loop_fails(self):
        rows, app, entries = self.build_b(mirror_orientation_works_with='int_array', mirror_orientation_shift=0)
        self.assertEqual(rows['A20b']['status'], 'ok', rows['A20b'])
        self.assertEqual(rows['A20b']['mitigations']['mirror-orientation-int-array']['fallback_ok'], 1)
        self.assertNotRegex(rows['A20b'].get('error', ''), OLD_MESSAGE)
        counts = rows['A20b']['mitigations']['mirror-cleanup-delete']
        self.assertGreaterEqual(counts['count'], 4)
        self.assertEqual(counts['fallback_ok'], counts['count'])


class CleanupCannotClear(FieldBase):
    def test_a_delete_that_deletes_nothing_raises_naming_what_was_left(self):
        with patch.object(sw.Extension, 'DeleteSelection2', lambda ext, options: False):
            rows, app, entries = self.build_b()
        self.assertEqual(rows['A20b']['status'], 'failed')
        error = rows['A20b']['error']
        self.assertRegex(error, r'^A20b: mirror_restore the assembly after the try: the mirror rung the orientation loop left 1 new component\(s\) \(P04a-2\), a changed feature tree \(MirrorCompFeat:\w+.*\) in the assembly '
                                r'\(EditUndo2 left 1 new component\(s\) \(P04a-2\), a changed feature tree \(MirrorCompFeat:\w+.*\); deleting the mirror feature and components did not clear it\)')
        self.assertEqual(rows['A20b']['mitigations']['mirror-cleanup-delete'], {'count': 1, 'primary_failed': 1, 'fallback_ok': 0})
        texts = self.texts(entries)
        self.assertTrue(any(t.startswith('mirror cleanup: feature ') and 'DeleteSelection2 returned False' in t for t in texts), texts)
        self.assertTrue(any(t.startswith('mirror cleanup: component P04a-2, ') for t in texts), texts)

    def test_a_delete_that_raises_is_logged_and_the_failure_is_the_same_precise_one(self):
        def raises(ext, options):
            raise RuntimeError('Automation error')
        with patch.object(sw.Extension, 'DeleteSelection2', raises):
            rows, app, entries = self.build_b()
        self.assertEqual(rows['A20b']['status'], 'failed')
        self.assertIn('deleting the mirror feature and components did not clear it', rows['A20b']['error'])
        self.assertTrue(any('mirror cleanup: feature ' in t and 'raised' in t and 'Automation error' in t for t in self.texts(entries)))

    def test_two_new_components_fail_the_try_instead_of_picking_one(self):
        original = sw.Document.MirrorComponents3

        def makes_two(document, *args):
            first = original(document, *args)
            second = original(document, *args)
            document.app.mirror_double = (first, second)
            return ()          # an empty answer: the made component has to be found by the diff
        with patch.object(sw.Document, 'MirrorComponents3', makes_two):
            rows, app, entries = self.build_b(mirror_undo_does_nothing=False, mirror_orientation_shift=0)
        self.assertEqual(rows['A20b']['status'], 'failed')
        self.assertRegex(rows['A20b']['error'], r'MirrorComponents3 form \d \(orientation 3\) made 2 new components \(P04a-2, P04a-3\) where one was expected')


class ReviewFixes(FieldBase):
    """Review of the cleanup: no useless undo chain, no copies left by a raised try, and the judged component is this call's."""

    def spy(self):
        seen, real = [], self.scope['Builder'].mirror_restore

        def wrapped(builder, assembly, rung, before, tree_before):
            undos = lambda: sum(1 for c in builder.doc.app.calls if c[0] == 'EditUndo2')
            start = undos()
            try:
                return real(builder, assembly, rung, before, tree_before)
            finally:
                seen.append((rung, undos() - start))
        return seen, wrapped

    def test_one_useless_undo_per_restore_when_undo_does_nothing(self):
        seen, wrapped = self.spy()
        with patch.object(self.scope['Builder'], 'mirror_restore', wrapped):
            rows, app, entries = self.build_b()
        self.assertEqual(rows['A20b']['status'], 'ok', rows['A20b'])
        self.assertEqual(seen, [('the orientation loop', 1)])

    def test_the_ladder_restores_use_one_undo_each_too(self):
        seen, wrapped = self.spy()
        with patch.object(self.scope['Builder'], 'mirror_restore', wrapped):
            rows, app, entries = self.build_b(mirror_orientation_works_with='int_array', mirror_orientation_shift=0)
        self.assertEqual(rows['A20b']['status'], 'ok', rows['A20b'])
        self.assertGreaterEqual(len(seen), 4)
        self.assertEqual({n for _, n in seen}, {1})

    def test_an_undo_that_takes_another_feature_is_not_repeated(self):
        seen, wrapped = self.spy()
        with patch.object(self.scope['Builder'], 'mirror_restore', wrapped):
            rows, app, entries = self.build_b(mirror_undo_takes_other=True)
        self.assertTrue(seen)
        self.assertEqual({n for _, n in seen}, {1}, seen)
        # one feature lost per restore at most (the field's worry was up to four per try)
        self.assertLessEqual(len(app.undone_other), len(seen))
        self.assertTrue(any('mirror cleanup after the orientation loop: EditUndo2 left ' in t for t in self.texts(entries)))

    def test_a_try_that_raises_after_the_mirror_ran_is_restored_and_the_error_is_kept(self):
        original = sw.Document.MirrorComponents3

        def makes_two(document, *args):
            original(document, *args)
            original(document, *args)
            return ()
        rungs = []
        real = self.scope['Builder'].mirror_restore

        def spy(builder, assembly, rung, before, tree_before):
            rungs.append(rung)
            return real(builder, assembly, rung, before, tree_before)
        with patch.object(sw.Document, 'MirrorComponents3', makes_two), patch.object(self.scope['Builder'], 'mirror_restore', spy):
            rows, app, entries = self.build_b(mirror_undo_does_nothing=False, mirror_orientation_shift=0)
        self.assertEqual(rows['A20b']['status'], 'failed')
        self.assertRegex(rows['A20b']['error'], r'made 2 new components \(P04a-2, P04a-3\) where one was expected')
        self.assertEqual(rungs, ['the orientation loop (orientation 3 raised)'])
        self.assertEqual(rows['A20b']['mitigations'].get('mirror-cleanup-delete'), None)       # undo worked, so no delete was needed

    def test_with_the_restore_a_no_op_the_second_try_is_not_judged_on_the_first_copy(self):
        for empty in (False, True):
            with self.subTest(empty_answer=empty), patch.object(self.scope['Builder'], 'mirror_restore', lambda *a: None):
                rows, app, entries = self.build_b(mirror_empty_variant_one_based=empty)
                made = [m for t in self.texts(entries) for m in re.findall(r'made (P04a-\d+)', t)]
                self.assertGreaterEqual(len(made), 2, made)
                self.assertEqual(made[0], 'P04a-2')
                self.assertNotEqual(made[1], 'P04a-2', 'the second try was judged on the first try\'s copy')
                if empty:
                    self.assertEqual(rows['A20b']['status'], 'ok', rows['A20b'])

    def test_an_answered_component_that_stood_before_the_call_is_ignored_and_the_new_one_is_found(self):
        original = sw.Document.MirrorComponents3

        def answers_an_old_one(document, *args):
            original(document, *args)
            return (next(c for c in document.state.components if c.Name2 == 'P04a-1'),)
        with patch.object(sw.Document, 'MirrorComponents3', answers_an_old_one):
            rows, app, entries = self.build_b(mirror_undo_does_nothing=False, mirror_orientation_shift=0)
        self.assertEqual(rows['A20b']['status'], 'ok', rows['A20b'])
        texts = self.texts(entries)
        self.assertTrue(any('MirrorComponents3 answered P04a-1, which stood in the assembly before this call' in t for t in texts), texts)
        self.assertTrue(any('made P04a-2' in t for t in texts), texts)

    def test_the_macro_stops_undoing_restores_after_a_raised_try_and_guards_the_delete(self):
        macro = self.artifacts['builders/dist/solidworks/FixtureBuilder.bas']
        restore = vba_body(macro, 'Sub MirrorRestore(')
        self.assertIn('If remainsAfter = remains Then Exit For', restore)
        loop = vba_body(macro, 'Sub MirrorComponent(')
        self.assertLess(loop.index('Set madeComponent = MirrorCall('), loop.index('raised)", before, treeBefore'))
        self.assertIn('Err.Raise raisedNumber, , raisedText', loop)
        delete = vba_body(macro, 'Sub MirrorDeleteMade(')
        self.assertIn('If Err.Number = 0 Then deleted = doc.Extension.DeleteSelection2(swDelete_Children + swDelete_Absorbed)', delete)
        self.assertEqual(delete.count('If Err.Number = 0 Then deleted ='), 2)
        twin = self.artifacts['builders/dist/solidworks/build_solidworks.py']
        self.assertIn('if after == left:', twin)
        self.assertIn('raised)', twin)


class Unchanged(FieldBase):
    def test_a20a_and_a20c_are_unchanged(self):
        rows, app, entries = self.build_asm(('A20a', 'A20b', 'A20c'), revision='31.5.0')
        for design in ('A20a', 'A20b', 'A20c'):
            with self.subTest(design=design):
                self.assertEqual(rows[design]['status'], 'ok', rows[design])
                self.assertTrue(rows[design]['placements'].startswith('pass'), rows[design]['placements'])
                self.assertNotIn('mirror-cleanup-delete', rows[design]['mitigations'])

    def test_a20a_and_a20c_pass_when_undo_does_nothing_too(self):
        rows, app, entries = self.build_asm(('A20a', 'A20c'), revision='31.5.0', mirror_undo_does_nothing=True)
        for design in ('A20a', 'A20c'):
            with self.subTest(design=design):
                self.assertEqual(rows[design]['status'], 'ok', rows[design])
                self.assertNotIn('mirror-cleanup-delete', rows[design]['mitigations'])

    def test_where_undo_works_the_restore_never_deletes(self):
        rows, app, entries = self.build_asm(('A20b',), revision='31.5.0', mirror_orientation_shift=1)
        self.assertEqual(rows['A20b']['status'], 'ok', rows['A20b'])
        self.assertNotIn('mirror-cleanup-delete', rows['A20b']['mitigations'])
        self.assertFalse([c for c in app.calls if c[0] == 'DeleteSelection2'])


class SignaturesAndParity(Round19bBase):
    def setUp(self):
        super().setUp()
        self.macro = self.artifacts['builders/dist/solidworks/FixtureBuilder.bas']
        self.twin = self.artifacts['builders/dist/solidworks/build_solidworks.py']

    def test_the_delete_calls_are_real_signatures(self):
        from builders.mock.solidworks_signatures import METHODS
        self.assertEqual(METHODS['IModelDocExtension']['DeleteSelection2'], 'I')
        self.assertEqual(METHODS['IFeature']['Select2'], 'BI')
        self.assertEqual(METHODS['IComponent2']['Select4'], 'BOB')
        self.assertEqual(sw.ENUMS['swDeleteSelectionOptions_e'], {'swDelete_Children': 1, 'swDelete_Absorbed': 2})

    def test_the_macro_restores_between_every_try_deletes_when_undo_did_not_and_judges_this_calls_component(self):
        loop = vba_body(self.macro, 'Sub MirrorComponent(')
        self.assertNotIn('doc.EditUndo2 1', loop)
        self.assertIn('MirrorRestore "the orientation loop", before, treeBefore', loop)
        restore = vba_body(self.macro, 'Sub MirrorRestore(')
        for text in ('RecordMitigation "mirror-cleanup-delete", True, True', 'MirrorDeleteMade before, treeBefore', 'EditUndo2 left ',
                     'deleting the mirror feature and components did not clear it', 'fallbackSuccesses("mirror-cleanup-delete")'):
            self.assertIn(text, restore)
        self.assertLess(restore.index('doc.EditUndo2 1'), restore.index('MirrorDeleteMade'))
        delete = vba_body(self.macro, 'Sub MirrorDeleteMade(')
        for text in ('"MirrorCompFeat"', 'item.Select2(False, 0)', 'doc.Extension.DeleteSelection2(swDelete_Children + swDelete_Absorbed)',
                     'entry.Select4(False, Nothing, False)', 'mirror cleanup: feature ', 'mirror cleanup: component '):
            self.assertIn(text, delete)
        self.assertLess(delete.index('item.Select2'), delete.index('entry.Select4'))
        call = vba_body(self.macro, 'Function MirrorCall(')
        self.assertIn('Set standing = ComponentNames()', call)
        self.assertIn('MirrorMade(result, standing)', call)
        self.assertNotIn('MirrorMade(result, before)', call)
        made = vba_body(self.macro, 'Function MirrorMade(')
        self.assertIn('new components where one was expected', made)
        self.assertIn('which stood in the assembly before this call', made)
        self.assertIn('Private Const swDelete_Children As Long = 1', self.macro)
        self.assertIn('Private Const swDelete_Absorbed As Long = 2', self.macro)

    def test_the_twin_and_the_macro_carry_the_same_logs_and_mitigation(self):
        for text in ('mirror-cleanup-delete', 'mirror cleanup: feature ', 'mirror cleanup: component ', 'EditUndo2 left ',
                     'deleting the mirror feature and components did not clear it', 'the assembly is back to its snapshot',
                     'which stood in the assembly before this call', 'where one was expected'):
            with self.subTest(text=text):
                self.assertIn(text, self.twin)
                self.assertIn(text, self.macro)


if __name__ == '__main__':
    unittest.main()
