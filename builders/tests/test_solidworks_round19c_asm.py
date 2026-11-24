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
        self.assertEqual(rows['A16b']['limits'], 'block2-slider-3: limits -20..20 mm stored (read back)')
        self.assertEqual(rows['A15c']['limits'], 'block-revolute-3: limits 0..180 deg stored (read back)')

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
