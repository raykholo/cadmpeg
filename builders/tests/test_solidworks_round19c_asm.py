"""Round 19c: the review findings of the assembly recipes A11 to A26 (booklet v1.80) in the SolidWorks builder.

Each test here fails on the builder as it was at 2026.11.24.3 (or on a mock that does not model the behaviour), and passes now:
  1. A23c's edited source part is saved by the builder (the assembly's SaveAs does not write a changed part it references) and the saved
     file is read back; a part closed with unsaved changes loses them in the mock. A26's copy is saved after the Tall configuration is added.
  2. A limit mate that SolidWorks refuses makes NO plain mate (it would lock the motion); the row says the limits are not stored.
  3. A component of a closed document raises in the mock; the subassembly's instance names are read before it is closed.
  4. A wrong pose after a mate (translation or turn), wrong pattern instances, or a failed placement check never leave the row "ok".
  5. A20c's new mirrored part is held to the same geometry test as an instance.
  6. No folder or user name reaches results.json or the log.
  7. The divergences between the macro and the Python twin.
  8. Every joint of A14 to A19, with the part inserted away from its pose, is solved onto the pose by the mock's mate solver.
"""
import copy
import json
import math
import re
import unittest
from unittest.mock import patch

from builders.mock import solidworks_com as sw
from builders.tests.test_solidworks_round19_asm import ANSWERS, Round19Base
from builders.tests.test_solidworks_round19b_asm import FREE_MOTION_DESIGNS, Round19bBase


def design_of(test, design_id):
    return next(d for d in test.designs if d['id'] == design_id)


class SourcePartSaved(Round19bBase):
    def test_a23c_saves_the_edited_part_before_the_assembly_and_reads_the_file_back(self):
        rows, app, entries = self.build_asm(('A23c',))
        self.assertEqual(rows['A23c']['status'], 'ok', rows['A23c'])
        self.assertEqual(app.lost_changes, [])
        # The part's own SaveAs (the copy is made first, the edit saved second), both before the assembly's.
        saves = [c[1] for c in app.calls if c[0] == 'SaveAs' and c[1].startswith(('A23c-P01a', 'A23c.sldasm'))]
        self.assertEqual(saves, ['A23c-P01a.sldprt', 'A23c-P01a.sldprt', 'A23c.sldasm'])
        self.assertEqual(app.saved_parts['A23c-P01a.sldprt']['by_config'], {'Default': 0.012})
        self.assertTrue(any('part A23c-P01a.sldprt read back from the file: depth Default=0.012 m' in t for t in self.checks(entries, 'A23c')), self.checks(entries, 'A23c'))

    def checks(self, entries, recipe):
        return [e['Err.Description'] for e in entries if e['recipe'] == recipe and e['step'] == 'saved-file check']

    def skip_the_second_part_save(self):
        """The builder as it was: the part is changed and rebuilt, never saved; the assembly is."""
        real = self.scope['save']
        seen = []
        def save(doc, path):
            if path.name == 'A23c-P01a.sldprt':
                seen.append(path.name)
                if len(seen) > 1:
                    return None
            return real(doc, path)
        return patch.dict(self.scope, {'save': save})

    def test_without_the_save_the_dirty_part_is_caught_and_a_closed_dirty_part_loses_the_change(self):
        with self.skip_the_second_part_save():
            rows, app, entries = self.build_asm(('A23c',))
        self.assertEqual(rows['A23c']['status'], 'failed')
        self.assertIn('A23c-P01a.sldprt still has unsaved changes after SaveAs', rows['A23c']['error'])
        self.assertEqual(app.lost_changes, ['A23c-P01a.sldprt'])           # the cleanup closed it unsaved

    def test_without_the_save_the_file_read_back_says_the_change_is_not_in_it(self):
        with self.skip_the_second_part_save(), patch.object(sw.Document, 'GetSaveFlag', lambda document: False):
            rows, app, entries = self.build_asm(('A23c',))
        self.assertEqual(rows['A23c']['status'], 'failed')
        self.assertIn('the depth in configuration', rows['A23c']['error'])
        self.assertIn('the change was not saved', rows['A23c']['error'])

    def test_a26_saves_the_copy_after_the_tall_configuration_and_reads_it_back(self):
        rows, app, entries = self.build_asm(('A26a',))
        self.assertEqual(rows['A26a']['status'], 'ok', rows['A26a'])
        saved = app.saved_parts['A26a-P01a.sldprt']
        self.assertEqual(saved['configs'], ['Default', 'Tall'])
        self.assertEqual((saved['by_config']['Tall'], saved['by_config'].get('Default', saved['base'])), (0.012, 0.01))
        self.assertTrue(any('A26a-P01a.sldprt read back from the file: depth Tall=0.012 m, Default=0.01 m' in t for t in self.checks(entries, 'A26a')), self.checks(entries, 'A26a'))

    def test_a26_without_the_last_save_the_read_back_finds_one_configuration(self):
        real = self.scope['save']
        seen = []
        def save(doc, path):
            if path.name == 'A26a-P01a.sldprt':
                seen.append(path.name)
                if len(seen) > 1:
                    return None          # the copy made first is the only save: no Tall in the file
            return real(doc, path)
        with patch.dict(self.scope, {'save': save}), patch.object(sw.Document, 'GetSaveFlag', lambda document: False):
            rows, app, entries = self.build_asm(('A26a',))
        self.assertEqual(rows['A26a']['status'], 'failed')
        self.assertIn("'Tall'", rows['A26a']['error'])          # the block cannot be placed in a configuration the file does not have

    def test_a26_default_means_the_parts_own_default_configuration(self):
        original = sw.AssemblyState.__init__
        def renamed(state):
            original(state)
            state.configs, state.active = ['Standard'], 'Standard'
        design = design_of(self, 'A26a')
        for op in design['ops']:
            if 'part_configuration' in op:
                op['part_configuration']['active'] = 'Default'
        with patch.object(sw.AssemblyState, '__init__', renamed):
            rows, app, entries = self.build_asm(('A26a',))
        self.assertEqual(rows['A26a']['status'], 'ok', rows['A26a'])
        self.assertEqual(app.saved_parts['A26a-P01a.sldprt']['active'], 'Standard')


class LimitsNotStored(Round19Base):
    def mate_calls(self, app):
        return self.calls(app, 'AddMate5')

    def test_a_refused_limit_makes_no_plain_mate_and_the_row_is_degraded(self):
        rows, app, entries = self.build_asm(('A16b', 'A15c', 'A18c'), limit_mate_error=True)
        for design_id in ('A16b', 'A15c', 'A18c'):
            with self.subTest(design=design_id):
                row = rows[design_id]
                self.assertEqual(row['status'], 'ok', row)
                self.assertTrue(row['degraded'], row)
                self.assertIn('not stored', row['limits'])
                self.assertIn('no limit', row['limits'])
                counts = row['mitigations']['limit-mate-plain']
                self.assertEqual((counts['count'], counts['primary_failed'], counts['fallback_ok']), (counts['count'], counts['count'], 0))
                # The free motion stays free at the saved pose: the pose still reads back right.
                self.assertEqual(row['placements'][:4], 'pass', row)
        # Every Distance / Angle mate that was asked for is a limit mate (Upper != Lower): no plain one (Upper = Lower = 0 or = value) follows it.
        asked = [c for c in self.mate_calls(app) if c[1] in (5, 6)]
        self.assertTrue(asked)
        for call in asked:
            limits = (call[5], call[6]) if call[1] == 5 else (call[10], call[11])
            self.assertNotEqual(limits[0], limits[1], call)
        self.assertTrue(any('limits not stored' in e['Err.Description'] for e in entries if e['recipe'] == 'A16b'))
        # A16b: two plain coincident mates stay, the limit one was asked for once and refused; nothing locks the slide.
        rows, app, entries = self.build_asm(('A16b',), limit_mate_error=True)
        self.assertEqual([c[1] for c in self.mate_calls(app)], [0, 0, 5])
        self.assertTrue(any(e['step'] == 'summary' and 'degraded' in e['Err.Description'] and 'A16b' in e['Err.Description'] for e in entries), entries[-8:])

    def test_the_limits_the_mate_stored_are_read_back_onto_the_row(self):
        rows, app, entries = self.build_asm(('A16b', 'A15c'))
        self.assertNotIn('degraded', rows['A16b'])
        self.assertEqual(rows['A16b']['limits'], 'block2-slider-3: limits -20..20 mm stored (read back relative to the pose 20 mm)')
        self.assertEqual(rows['A15c']['limits'], 'block-revolute-3: limits 0..180 deg stored (read back relative to the pose 90 deg)')

    def test_where_the_api_gives_no_limits_the_row_says_they_were_not_read_back(self):
        rows, app, entries = self.build_asm(('A16b',), mate_variation_unreadable=True)
        self.assertEqual(rows['A16b']['status'], 'ok')
        self.assertEqual(rows['A16b']['limits'], 'block2-slider-3: limits -20..20 mm requested, limits not read back')
        self.assertNotIn('degraded', rows['A16b'])

    def test_the_macro_makes_no_plain_mate_for_a_limit_and_reports_it(self):
        macro = self.artifacts['builders/dist/solidworks/FixtureBuilder.bas']
        body = macro[macro.index('Private Sub Build%d()' % next(i for i, d in enumerate(self.designs) if d['id'] == 'A16b')):]
        body = body[:body.index('End Sub')]
        self.assertNotIn('plain, limits not stored', body)
        self.assertIn('LimitNotStored "block2-slider-3", "-20..20 mm"', body)
        self.assertIn('ReadBackLimits "block2-slider-3", False, -20.0#, 20.0#, "-20..20 mm"', body)
        self.assertIn('If feature Is Nothing Then Set feature = doc', body)
        self.assertIn('""degraded"":true', macro)
        self.assertIn('Quote(CleanError(limitNotes))', macro)


class ClosedDocuments(Round19Base):
    def test_a_component_of_a_closed_document_raises_in_the_mock(self):
        app = sw.Application()
        document = app.NewDocument(app.GetUserPreferenceStringValue(8), 0, 0.0, 0.0)
        component = sw.Component(app, 'P01a', None, document.state)
        self.assertEqual(component.Name2, 'P01a-1')
        app.CloseDoc(document.GetTitle())
        for read in (lambda: component.Name2, lambda: component.GetBox(False, False), lambda: component.GetTotalTransform(True), lambda: component.Transform2):
            with self.assertRaisesRegex(RuntimeError, 'closed document'):
                read()

    def test_the_nested_subassemblies_instance_names_are_read_before_it_is_closed(self):
        rows, app, entries = self.build_asm(('A12a', 'A13b'))
        for design_id in ('A12a', 'A13b'):
            self.assertEqual(rows[design_id]['status'], 'ok', rows[design_id])
            self.assertEqual(rows[design_id]['placements'][:4], 'pass')
        # The builder as it was read Name2 after the CloseDoc of the subassembly.
        source = self.artifacts['builders/dist/solidworks/build_solidworks.py']
        subassembly = source[source.index('    def subassembly(self, p):'):source.index('    def reference_names(self, model):')]
        self.assertLess(subassembly.index('tree = {label:'), subassembly.index('self.app.CloseDoc(title)'))


class OffPoseJoints(Round19bBase):
    """A14 to A19 with the moving part inserted AWAY from its saved pose: the mock's mate solver must carry it onto the pose, where the builder
    inserts it exactly there and the mates then keep it. The offsets are along the translations the mates fix (a free translation is not moved:
    where it is the part stays, and the answer key's `free` says so); the part's turn is the saved one (a free turn stays as it was inserted)."""
    OFFSET_MM = (3.0, -4.0, 5.0)

    def moving(self, design):
        return next(o['constraint']['moving'] for o in design['ops'] if o['kind'] == 'assembly' and 'constraint' in o)

    def move_insertion(self, design_id):
        design = design_of(self, design_id)
        label = self.moving(design)
        free = ANSWERS[design_id]['free'].get(label, {'trans': [], 'rot': []})['trans']
        delta = [0.0 if 'XYZ'[i] in free else self.OFFSET_MM[i] for i in range(3)]
        for op in design['ops']:
            if op['kind'] == 'assembly' and op.get('insert', {}).get('name') == label:
                op['insert']['at'] = [a + d for a, d in zip(op['insert'].get('at', [0, 0, 0]), delta)]
        return label, delta

    def test_every_joint_is_solved_onto_its_pose_from_a_part_inserted_off_it(self):
        for design_id in FREE_MOTION_DESIGNS:
            with self.subTest(design=design_id):
                label, delta = self.move_insertion(design_id)
                rows, app, entries = self.build_asm((design_id,))
                self.assertEqual(rows[design_id]['status'], 'ok', rows[design_id])
                self.assertEqual(rows[design_id]['placements'][:4], 'pass', rows[design_id])
                # It was really inserted away: the Transform2 of the insertion differs from the pose the answer key has.
                inserted = [c for c in app.calls if c[0] == 'Transform2' and c[1] == design_of(self, design_id)['ops'][1]['insert']['recipe']]
                self.assertTrue(inserted)
                if any(delta):
                    key = next(i for i in ANSWERS[design_id]['instances'] if i['path'] == label)
                    wanted = [v * 0.001 for v in key['t']]
                    put = [list(c[2][9:12]) for c in app.calls if c[0] == 'Transform2' and c[1] in ('P01a',)]
                    self.assertTrue(any(max(abs(a - b) for a, b in zip(p, wanted)) > 1e-6 for p in put), (design_id, put, wanted))

    def test_a_joint_that_is_inserted_off_its_pose_and_not_solved_is_caught_by_the_read_back(self):
        # Without a solver the part stays where it was put: the builder's pose check after the last mate says so, and the recipe fails.
        label, delta = self.move_insertion('A14a')
        with patch.object(sw.Document, 'solve_mate', lambda document, *args: None):
            rows, app, entries = self.build_asm(('A14a',))
        self.assertEqual(rows['A14a']['status'], 'failed')
        self.assertIn('off its pose with both alignments', rows['A14a']['error'])


class WrongResultsAreNotOk(Round19bBase):
    def mate_calls(self, app):
        return self.calls(app, 'AddMate5')

    def test_a_distance_that_is_wrong_with_both_flips_is_undone_and_fails_the_recipe(self):
        original = sw.Document.solve_mate
        def off(document, *args):
            moved = original(document, *args)
            component = next(c for c in document.state.components if not c.grounded)
            values = list(component.transform.ArrayData)
            values[11] += 0.001
            component.transform = sw.MathTransform(document.app, tuple(values))
            return moved
        with patch.object(sw.Document, 'solve_mate', off):
            rows, app, entries = self.build_asm(('A16b',))
        row = rows['A16b']
        self.assertEqual(row['status'], 'failed')
        self.assertIn('puts block2 off its pose with both alignments', row['error'])
        self.assertIn('first at (', row['error'])
        self.assertEqual(row['files'], [])
        # Made, checked, undone, made again flipped, checked, undone: both mates undone, nothing left behind.
        self.assertEqual(len(self.calls(app, 'EditUndo2')), 2)

    def test_an_angle_mate_that_goes_the_other_way_is_undone_and_made_again_with_flip(self):
        rows, app, entries = self.build_asm(('A15b', 'A17b', 'A18b', 'A18c'), angle_mate_flipped=True)
        for design_id in ('A15b', 'A18c'):
            with self.subTest(design=design_id):
                self.assertEqual(rows[design_id]['status'], 'ok', rows[design_id])
                self.assertEqual(rows[design_id]['placements'][:4], 'pass', rows[design_id])
                counts = rows[design_id]['mitigations']['mate-flip-retry']
                self.assertEqual((counts['count'], counts['primary_failed'], counts['fallback_ok']), (1, 1, 1))
        flips = [c[3] for c in self.mate_calls(app) if c[1] == 6]
        self.assertEqual(flips[:2], [False, True])
        for design_id in ('A17b', 'A18b'):          # no angle mate in those twins: the flag changes nothing there
            self.assertEqual(rows[design_id]['status'], 'ok', rows[design_id])

    def test_a_coincident_mate_that_turns_the_part_over_is_made_again_with_the_other_alignment(self):
        rows, app, entries = self.build_asm(('A14a',), coincident_align_inverted=True)
        row = rows['A14a']
        self.assertEqual(row['status'], 'ok', row)
        self.assertEqual(row['placements'][:4], 'pass')
        self.assertEqual(row['mitigations']['mate-flip-retry']['count'], 3)          # the three mates of the rigid joint, each once
        aligns = [c[2] for c in self.mate_calls(app)]
        self.assertEqual(aligns, [1, 0, 0, 1, 0, 1])                  # each mate as asked, then with the other alignment: anti, aligned | aligned, anti | aligned, anti

    def test_a_coincident_mate_wrong_with_both_alignments_fails_the_recipe(self):
        original = sw.Document.solve_mate
        def off(document, *args):
            moved = original(document, *args)
            component = next(c for c in document.state.components if not c.grounded)
            values = list(component.transform.ArrayData)
            values[9] += 0.002
            component.transform = sw.MathTransform(document.app, tuple(values))
            return moved
        with patch.object(sw.Document, 'solve_mate', off):
            rows, app, entries = self.build_asm(('A14a',))
        self.assertEqual(rows['A14a']['status'], 'failed')
        self.assertIn('off its pose with both alignments', rows['A14a']['error'])

    def test_a_linear_pattern_that_goes_the_other_way_is_undone_and_made_again_reversed(self):
        rows, app, entries = self.build_asm(('A21c', 'A21a'), pattern_reversed=True)
        for design_id in ('A21c', 'A21a'):
            with self.subTest(design=design_id):
                self.assertEqual(rows[design_id]['status'], 'ok', rows[design_id])
                self.assertEqual(rows[design_id]['placements'][:4], 'pass', rows[design_id])
                counts = rows[design_id]['mitigations']['pattern-direction-reversed']
                self.assertEqual((counts['count'], counts['primary_failed'], counts['fallback_ok']), (1, 1, 1))
        patterns = self.calls(app, 'FeatureLinearPattern3')
        self.assertEqual([c[5] for c in patterns], [False, True, False, True])         # the Dir1 flip of each call
        self.assertEqual(len(self.calls(app, 'EditUndo2')), 2)

    def test_a_circular_pattern_whose_instances_come_out_swapped_is_made_again_reversed(self):
        rows, app, entries = self.build_asm(('A22a', 'A22b'), pattern_reversed=True)
        self.assertEqual(rows['A22a']['status'], 'ok', rows['A22a'])
        self.assertEqual(rows['A22a']['placements'][:4], 'pass')
        counts = rows['A22a']['mitigations']['pattern-direction-reversed']
        self.assertEqual((counts['count'], counts['primary_failed'], counts['fallback_ok']), (1, 1, 1))
        # Two instances half a turn apart are the same either way: A22b needs no retry.
        self.assertEqual(rows['A22b']['status'], 'ok', rows['A22b'])
        self.assertNotIn('pattern-direction-reversed', rows['A22b']['mitigations'])
        self.assertEqual([c[3] for c in self.calls(app, 'FeatureCircularPattern5')], [False, True, False])

    def test_a_pattern_wrong_in_both_directions_fails_the_recipe(self):
        original = self.scope['Builder'].pattern_expected
        def elsewhere(builder, seed, pattern):
            return [([t[0] + 7.0, t[1], t[2]], r) for t, r in original(builder, seed, pattern)]
        with patch.object(self.scope['Builder'], 'pattern_expected', elsewhere):
            rows, app, entries = self.build_asm(('A21c',))
        self.assertEqual(rows['A21c']['status'], 'failed')
        self.assertIn('in the wrong places in both directions', rows['A21c']['error'])

    def test_a_failed_placement_check_keeps_its_files_in_the_zip_and_is_not_ok(self):
        original = self.scope['Builder'].check_placements
        def nudge(builder, expected):
            component = builder.components['block2']
            values = list(component.transform.ArrayData)
            values[9] += 0.001
            component.transform = sw.MathTransform(component.app, tuple(values))
            return original(builder, expected)
        archives = []
        real_zip = self.scope['zipfile'].ZipFile
        class Spy(real_zip):
            def __init__(self, path, *args, **kwargs):
                super().__init__(path, *args, **kwargs)
                archives.append(self)
        with patch.object(self.scope['Builder'], 'check_placements', nudge), patch.object(self.scope['zipfile'], 'ZipFile', Spy):
            rows, app, entries = self.build_asm(('A14a', 'A14b'))
        self.assertEqual(rows['A14a']['status'], 'failed')
        self.assertEqual(rows['A14a']['files'], ['A14a.sldasm', 'A14a.step'])
        self.assertEqual(rows['A14b']['status'], 'failed')          # the same nudge, its own row
        names = [n for archive in archives for n in archive.namelist()] if archives else []
        self.assertTrue(any(n.endswith('/A14a.sldasm') for n in names), names)
        self.assertTrue(any(e['step'] == 'summary' and '2 failed' in e['Err.Description'] for e in entries) or any('failed' in e['Err.Description'] for e in entries))

    def test_the_macro_reports_a_failed_check_the_same_way(self):
        macro = self.artifacts['builders/dist/solidworks/FixtureBuilder.bas']
        self.assertIn('If Left$(placementReport, 4) = "fail" Then', macro)
        self.assertIn('keepFiles = True', macro)
        self.assertIn('If status <> "ok" And Not keepFiles Then', macro)
        self.assertIn('placementReport = "fail (" & CStr(placementProblemCount) & " of " & CStr(placementChecked)', macro)
        python = self.artifacts['builders/dist/solidworks/build_solidworks.py']
        self.assertIn("'fail (%d of %d): %s' % (len(problems), checked, '; '.join(problems))", python)


class MirroredPartGeometry(Round19bBase):
    def test_a_new_mirrored_part_is_checked_against_the_geometry_like_an_instance(self):
        rows, app, entries = self.build_asm(('A20c', 'A20a'))
        for design_id in ('A20c', 'A20a'):
            self.assertEqual(rows[design_id]['status'], 'ok', rows[design_id])
        texts = self.options(entries, 'A20c')
        self.assertTrue(any(t.startswith('new part P04a-mirrored.sldprt: the rounded corner (the fillet axis read from its own geometry)') for t in texts), texts)
        # The geometry is read from the part document (its solid body's cylindrical face), not from the transform alone.
        self.assertTrue(any(c[0] == 'GetBodies2' for c in app.calls))

    def test_an_unmirrored_copy_named_mirrored_fails_the_recipe(self):
        rows, app, entries = self.build_asm(('A20c',), mirror_part_unmirrored=True)
        row = rows['A20c']
        self.assertEqual(row['status'], 'failed')
        self.assertIn('the new mirrored part P04a-mirrored.sldprt does not have the rounded corner at its mirror image', row['error'])
        self.assertIn('is at (', row['error'])

    def test_the_geometry_is_read_again_after_the_part_was_saved_from_its_document(self):
        # mirror-part-saved: the file was not written, the builder saves the document; a document that is not the mirror image then fails.
        real = self.scope['save']
        def save(doc, path):
            result = real(doc, path)
            if path.name == 'P04a-mirrored.sldprt':
                doc.part_bodies = [sw.Body(faces=(sw.Face(doc.app, (0.008, 0.013, 0.0), (0.0, 0.0, 1.0), cylinder=((0.008, 0.013, 0.0), (0.0, 0.0, 1.0), 0.002)),))]
            return result
        with patch.dict(self.scope, {'save': save}):
            rows, app, entries = self.build_asm(('A20c',), mirror_part_not_saved=True)
        self.assertEqual(rows['A20c']['status'], 'failed')
        self.assertIn('after saving the mirrored part P04a-mirrored.sldprt', rows['A20c']['error'])
        ok_rows, app, entries = self.build_asm(('A20c',), mirror_part_not_saved=True)
        self.assertEqual(ok_rows['A20c']['status'], 'ok', ok_rows['A20c'])
        self.assertEqual(ok_rows['A20c']['mitigations']['mirror-part-saved']['fallback_ok'], 1)

    def test_a_mirror_that_returns_the_one_new_component_not_an_array_works(self):
        rows, app, entries = self.build_asm(('A20c', 'A20a'), mirror_returns_single_object=True)
        for design_id in ('A20c', 'A20a'):
            self.assertEqual(rows[design_id]['status'], 'ok', rows[design_id])
        macro = self.artifacts['builders/dist/solidworks/FixtureBuilder.bas']
        # Round 20: an answer is a success only if it yields a component; MirrorMade reads the one object (or the first of an array) from it.
        self.assertNotIn('If IsArray(result) Or IsObject(result) Then', macro)
        self.assertRegex(macro, r'ElseIf IsObject\(result\) Then\n(\d+ +)?\s*Set found = result')
        self.assertIn('problem = MirrorGeometryProblem(madeComponent, sourceComponent, axisIndex, offset)', macro)

    def options(self, entries, recipe):
        return [e['Err.Description'] for e in entries if e['recipe'] == recipe and e['step'] == 'option']


class NoFolderOrUserInResults(Round19bBase):
    PATH = 'C:\\Users\\jdoe\\Documents\\FixtureBuilder\\Other.sldprt'

    def everything_written(self, rows, entries):
        return json.dumps(rows) + json.dumps(entries)

    def test_a_path_in_a_state_problem_is_reported_by_file_name_only(self):
        with patch.object(sw.Component, 'GetPathName', lambda component: self.PATH):
            rows, app, entries = self.build_asm(('A20c', 'A23a'))
        text = self.everything_written(rows, entries)
        self.assertNotIn('jdoe', text)
        self.assertNotIn('Users', text)
        self.assertNotIn('Documents', text)
        self.assertIn('made from Other.sldprt, expected the new part P04a-mirrored', rows['A20c']['placements'])
        self.assertEqual(rows['A20c']['status'], 'failed')
        self.assertIn('Other.sldprt', rows['A20c']['error'])
        self.assertNotIn('jdoe', rows['A20c']['error'])

    def test_a_linked_part_that_is_not_a_part_file_names_the_file(self):
        with patch.object(sw.Component, 'GetPathName', lambda component: '/home/jdoe/work/block.txt'):
            rows, app, entries = self.build_asm(('A23a',))
        text = self.everything_written(rows, entries)
        self.assertNotIn('jdoe', text)
        self.assertIn('file block.txt is not a part file', rows['A23a']['placements'])

    def test_a_folder_that_a_placement_text_carries_is_scrubbed_whatever_put_it_there(self):
        original = self.scope['Builder'].state_problems
        def leaky(builder, item):
            return original(builder, item) + ['%s: cannot read C:\\Users\\jdoe\\x.sldprt and /home/jdoe/y.sldprt' % item['path']]
        with patch.object(self.scope['Builder'], 'state_problems', leaky):
            rows, app, entries = self.build_asm(('A23a',))
        text = self.everything_written(rows, entries)
        self.assertNotIn('jdoe', text)
        self.assertIn('<path>', rows['A23a']['placements'])

    def test_safe_error_keeps_an_instance_path_and_scrubs_real_paths(self):
        safe = self.scope['safe_error']
        self.assertEqual(safe('mid2/pair/block: t = (1,2,3) mm'), 'mid2/pair/block: t = (1,2,3) mm')
        self.assertEqual(safe('pair#2/pin: R differs'), 'pair#2/pin: R differs')
        self.assertEqual(safe('cannot read /home/jdoe/a.sldprt now'), 'cannot read <path> now')
        # Privacy round (#437 review): after a user-folder head the scrub swallows to the end of the line (a path may hold spaces).
        self.assertEqual(safe('open (/Users/jdoe/a.sldprt failed'), 'open (<path>')
        self.assertEqual(safe('C:\\Users\\jdoe\\a.sldprt: bad'), '<path> bad')
        self.assertEqual(safe('\\\\server\\share\\a.sldprt failed'), '<path> failed')

    def test_the_macro_reports_file_names_and_cleans_every_text_it_writes(self):
        macro = self.artifacts['builders/dist/solidworks/FixtureBuilder.bas']
        self.assertIn('FileLeaf(CStr(component.GetPathName()))', macro)
        self.assertNotIn('" & CStr(component.GetPathName()) & "', macro)
        self.assertIn('Quote(CleanError(placementReport))', macro)
        self.assertIn('placementReport = CleanError(placementReport)', macro)
        self.assertIn('regex.Pattern = "(^|[\\s""\'(\\[=,;:])/[^\\s""\']+"', macro)


class MacroAndTwinAgree(Round19bBase):
    def test_a_suppressed_component_is_left_out_of_the_box_in_both(self):
        macro = self.artifacts['builders/dist/solidworks/FixtureBuilder.bas']
        check_box = macro[macro.index('Private Sub CheckBox('):]
        check_box = check_box[:check_box.index('End Sub')]
        self.assertIn('If Not component.IsSuppressed() Then', check_box)
        python = self.artifacts['builders/dist/solidworks/build_solidworks.py']
        self.assertIn('for c in self.components.values() if not c.IsSuppressed()]', python)

    def test_the_n_of_m_counts_are_one_problem_each_of_the_instances_read_in_both(self):
        macro = self.artifacts['builders/dist/solidworks/FixtureBuilder.bas']
        self.assertIn('AddPlacementProblem', macro)
        self.assertNotIn('UBound(Split(placementProblems', macro)
        original = self.scope['Builder'].check_placements
        def two_problems(builder, expected):
            for label in ('block', 'block2'):
                values = list(builder.components[label].transform.ArrayData)
                values[9] += 0.002
                builder.components[label].transform = sw.MathTransform(builder.app, tuple(values))
            return original(builder, expected)
        with patch.object(self.scope['Builder'], 'check_placements', two_problems):
            rows, app, entries = self.build_asm(('A14a',))
        self.assertTrue(rows['A14a']['placements'].startswith('fail (2 of 2): '), rows['A14a']['placements'])

    def test_a_missing_pose_is_guarded_in_both(self):
        macro = self.artifacts['builders/dist/solidworks/FixtureBuilder.bas']
        self.assertNotIn('PoseError', macro)
        check = macro[macro.index('Private Function MateOffPose('):]
        check = check[:check.index('End Function')]
        self.assertIn('If Not poses.Exists(key) Then Exit Function', check)
        self.assertIn('If Not components.Exists(label) Then Exit Function', check)
        builder = self.scope['Builder'](sw.Application(), None, None)
        self.assertIsNone(builder.pose_deviation('nothing'))
        self.assertFalse(builder.pose_wrong('nothing', True))
