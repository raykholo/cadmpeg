"""Round 25: the field run of 2026.11.25.3 on SolidWorks 2023 (revision 31.5.0), A20b.

  1. The row read "A20b: PrivacyScrub Replace (line 971)": a log note written just before the Err.Raise ran the privacy scrub, and the scrub's own
     step labels replaced the real failing step (MirrorComponent). Whatever runs while an error is logged or reported sets no step label now.
  2. A20b (mirror instance about Y = 40): the orientation argument of MirrorComponents3 did not reach SolidWorks in the array form; all four
     orientations gave the same corner. The mock models it (app.mirror_orientation_works_with), and the ladder after the orientation loop
     (mirror-orientation-int-array, -definition, -center-of-mass-off) is tested here.
"""
import pathlib
import re
import unittest
from unittest.mock import patch

from builders.gen import solidworks_diagnostics as diagnostics
from builders.mock import solidworks_com as sw
from builders.tests.test_solidworks_round19b_asm import Round19bBase
from builders.tests.test_solidworks_round21_sm2021 import vba_body

PRIVACY_HELPERS = ('PrivacyScrub', 'ScrubNeedle', 'CleanError', 'AppendLog', 'NoteOption', 'EnvText', 'LeafOf', 'RootPattern', 'PrivacySweep',
                   'SweepText', 'SweepRead', 'SweepWrite', 'SweepFile', 'SweepFolder', 'ZipErrorHead')


class StepLabel(Round19bBase):
    def test_no_privacy_or_logging_helper_sets_a_step_label_in_either_macro(self):
        root = pathlib.Path(__file__).resolve().parents[1] / 'dist' / 'solidworks'
        for name in ('FixtureBuilder.bas', 'FixtureDrawings.bas'):
            macro = (root / name).read_text(encoding='utf-8')
            found = 0
            for helper in PRIVACY_HELPERS:
                match = re.search(r'^Private (Function|Sub) %s\(' % helper, macro, re.M)
                if not match:
                    continue
                found += 1
                with self.subTest(macro=name, helper=helper):
                    self.assertNotIn('stepLabel =', vba_body(macro, '%s %s(' % (match[1], helper)))
            self.assertGreaterEqual(found, 5, name)

    def test_the_vba_instrumenter_leaves_the_reporting_helpers_without_labels_and_keeps_them_for_the_rest(self):
        source = ('Private Function PrivacyScrub(ByVal text As String) As String\n    result = regex.Replace(text, "x")\nEnd Function\n'
                  'Private Sub Build()\n    x = doc.Extension.SaveAs("a")\nEnd Sub\n')
        out = diagnostics.instrument_vba(source)
        self.assertNotIn('PrivacyScrub Replace', out)
        self.assertIn('step = currentIdentity & ": Build SaveAs"', out)

    def test_the_twin_instrumenter_sets_no_step_in_the_reporting_functions(self):
        out = diagnostics.instrument_python('def scrub_text(t):\n    return t.Replace("a")\ndef other(t):\n    return t.Replace("a")\n')
        self.assertEqual(out.count('set_step'), 1, out)
        self.assertIn("set_step('Replace', 'other')", out)

    def test_a_failure_after_a_logged_note_still_names_the_step_that_failed_in_the_twin(self):
        # The twin's own failure path: a note is logged (it scrubs), then the error is raised; the row names the step, not a helper.
        original = self.scope['Builder'].mirror_geometry_problem
        def always_wrong(builder, *args):
            builder.note_option('a note that is scrubbed')
            return 'forced'
        with patch.object(self.scope['Builder'], 'mirror_geometry_problem', always_wrong):
            rows, app, entries = self.build_asm(('A20b',), revision='31.5.0')
        self.assertEqual(rows['A20b']['status'], 'failed')
        self.assertIsNotNone(original)
        self.assertTrue(rows['A20b']['error'].startswith('A20b: mirror orientation ladder exhausted: '), rows['A20b']['error'][:120])
        self.assertNotIn('Scrub', rows['A20b']['error'].split(':')[1])

    def test_the_macro_reads_the_step_before_anything_else_in_every_handler(self):
        macro = self.artifacts['builders/dist/solidworks/FixtureBuilder.bas']
        self.assertGreaterEqual(len(re.findall(r'failureLine = Erl: failureNumber = Err\.Number: failureDescription = Err\.Description: failureStep = stepLabel', macro)), 3)


class MirrorOrientationLadder(Round19bBase):
    FIELD = dict(revision='31.5.0')

    def build_b(self, works_with, **flags):
        return self.build_asm(('A20a', 'A20b'), mirror_orientation_works_with=works_with, **self.FIELD, **flags)

    def texts(self, entries, recipe='A20b'):
        return self.options(entries, recipe)

    def test_the_field_the_array_form_ignores_the_orientation_so_a20a_passes_and_a20b_fails_with_every_rung_in_the_text(self):
        rows, app, entries = self.build_b('none')
        self.assertEqual(rows['A20a']['status'], 'ok', rows['A20a'])
        self.assertEqual(rows['A20b']['status'], 'failed')
        error = rows['A20b']['error']
        self.assertTrue(error.startswith('A20b: mirror orientation ladder exhausted: '), error)
        # the real step, not a privacy helper
        self.assertNotIn('Scrub', error)
        self.assertRegex(error, r'(?i)no component orientation of MirrorComponents3 puts the rounded corner at its mirror image about Y = 40(\.0)? mm')
        for text in ('mirror-orientation-int-array (Integer array), orientation 3', 'mirror-orientation-int-array (Variant array), orientation 0',
                     'mirror-orientation-definition (definition), orientation 2', 'mirror-orientation-center-of-mass-off (OrientAboutCenterOfMass False), orientation 1'):
            self.assertIn(text, error)
        # the same corner every time, as the field's log: the four orientations of the loop all put it at the same wrong place
        puts = [t for t in self.texts(entries) if t.startswith('mirror orientation') and ' puts the rounded corner at ' in t]
        self.assertEqual(len(puts), 4, puts)
        self.assertEqual(len({t.split(' puts ')[1] for t in puts}), 1, puts)
        counts = rows['A20b']['mitigations']
        self.assertEqual(counts['mirror-orientation-next']['count'], 3)
        for name in ('mirror-orientation-int-array', 'mirror-orientation-definition', 'mirror-orientation-center-of-mass-off'):
            self.assertEqual(counts[name], {'count': 1, 'primary_failed': 1, 'fallback_ok': 0}, name)

    def test_the_old_loop_alone_fails_as_in_the_field(self):
        with patch.object(self.scope['Builder'], 'mirror_orientation_ladder', lambda builder, *a: (None, 'ladder removed', [])):
            rows, app, entries = self.build_b('none')
        self.assertEqual(rows['A20b']['status'], 'failed')
        self.assertEqual(rows['A20a']['status'], 'ok')

    def test_the_orientation_loop_still_comes_first_and_a20a_needs_no_rung(self):
        rows, app, entries = self.build_b('none')
        self.assertNotIn('mirror-orientation-int-array', rows['A20a']['mitigations'])
        rows, app, entries = self.build_b('any')
        self.assertEqual(rows['A20b']['status'], 'ok', rows['A20b'])
        self.assertNotIn('mirror-orientation-int-array', rows['A20b']['mitigations'])

    def test_an_integer_array_reaches_solidworks_and_is_the_first_rung_that_works(self):
        rows, app, entries = self.build_b('int_array')
        self.assertEqual(rows['A20b']['status'], 'ok', rows['A20b'])
        counts = rows['A20b']['mitigations']
        self.assertEqual(counts['mirror-orientation-int-array'], {'count': 1, 'primary_failed': 1, 'fallback_ok': 1})
        self.assertNotIn('mirror-orientation-definition', counts)
        self.assertNotIn('mirror-orientation-center-of-mass-off', counts)
        texts = self.texts(entries)
        self.assertTrue(any('Integer array' in t and 'calling' in t for t in texts), texts)
        self.assertFalse(any('Variant array' in t for t in texts), texts)

    def test_a_variant_array_is_tried_after_the_integer_array_and_works_where_the_integer_array_does_not(self):
        rows, app, entries = self.build_b('variant_array')
        self.assertEqual(rows['A20b']['status'], 'ok', rows['A20b'])
        texts = self.texts(entries)
        first_integer = next(i for i, t in enumerate(texts) if 'Integer array' in t)
        first_variant = next(i for i, t in enumerate(texts) if 'Variant array' in t)
        self.assertLess(first_integer, first_variant)
        self.assertEqual(rows['A20b']['mitigations']['mirror-orientation-int-array']['fallback_ok'], 1)

    def test_the_feature_definition_sets_the_orientation_when_the_call_cannot(self):
        rows, app, entries = self.build_b('definition')
        self.assertEqual(rows['A20b']['status'], 'ok', rows['A20b'])
        counts = rows['A20b']['mitigations']
        self.assertEqual(counts['mirror-orientation-definition'], {'count': 1, 'primary_failed': 1, 'fallback_ok': 1})
        self.assertNotIn('mirror-orientation-center-of-mass-off', counts)
        names = [(c[0], c[1:]) for c in app.calls if c[0] in ('GetDefinition', 'AccessSelections', 'ModifyDefinition', 'ReleaseSelectionAccess')]
        order = [n for n, a in names if a and a[0] in ('MirrorCompFeat', 'MirrorComponent')]
        self.assertEqual(order[:4], ['GetDefinition', 'AccessSelections', 'ModifyDefinition', 'ReleaseSelectionAccess'])
        # every orientation is tried that way, in the recipe's order, until the right one (Y plane: 3, 0, 2, 1; 3 is right)
        self.assertEqual(sum(1 for n, a in names if n == 'ModifyDefinition' and a and a[0] == 'MirrorCompFeat'), 1)
        self.assertTrue(any(t.startswith('mirror rung mirror-orientation-definition (definition), orientation 3') for t in self.texts(entries)))

    def test_orientation_about_the_center_of_mass_off_is_the_last_rung(self):
        rows, app, entries = self.build_b('center_of_mass_off')
        self.assertEqual(rows['A20b']['status'], 'ok', rows['A20b'])
        counts = rows['A20b']['mitigations']
        self.assertEqual(counts['mirror-orientation-center-of-mass-off'], {'count': 1, 'primary_failed': 1, 'fallback_ok': 1})
        self.assertEqual(counts['mirror-orientation-definition']['fallback_ok'], 0)
        calls = [c for c in app.calls if c[0] == 'MirrorComponents3']
        self.assertIs(calls[-1][4], False)         # OrientAboutCenterOfMass

    def test_a_definition_that_is_refused_is_logged_and_the_next_rung_runs(self):
        original = sw.Feature.ModifyDefinition
        def refuse(feature, data, doc, component):
            if feature.kind == 'MirrorCompFeat':
                return False
            return original(feature, data, doc, component)
        with patch.object(sw.Feature, 'ModifyDefinition', refuse):
            rows, app, entries = self.build_b('center_of_mass_off')
        self.assertEqual(rows['A20b']['status'], 'ok', rows['A20b'])
        self.assertTrue(any('ModifyDefinition answered False' in t for t in self.texts(entries)))


    def test_the_new_api_names_are_real_signatures(self):
        from builders.mock.solidworks_signatures import METHODS, PROPERTIES
        self.assertEqual(METHODS['IMirrorComponentFeatureData'], {'AccessSelections': 'OO', 'ReleaseSelectionAccess': ''})
        self.assertIn('ComponentOrientationsAlignToComponentOrigin', PROPERTIES['IMirrorComponentFeatureData'])


class MirrorLadderCleanup(Round19bBase):
    """Review: what a try leaves in the assembly is judged by a diff against a snapshot, not by an undo count."""
    def build_b(self, works_with, **flags):
        return self.build_asm(('A20a', 'A20b'), mirror_orientation_works_with=works_with, revision='31.5.0', **flags)

    def components(self, app):
        return [c.Name2 for c in app.currentdoc.state.components if c.Name2.startswith('P04a')] if hasattr(app, 'currentdoc') else []

    def spy_restore(self, replacement=None):
        """Wrap Builder.mirror_restore: record what each call left behind (mirror_left after it)."""
        leftovers, real = [], self.scope['Builder'].mirror_restore

        def wrapped(builder, assembly, rung, before, tree_before):
            (replacement or real)(builder, assembly, rung, before, tree_before)
            leftovers.append((rung, builder.mirror_left(assembly, before, tree_before)))
        return leftovers, wrapped

    def test_a_modify_that_took_adds_an_undo_entry_and_the_next_try_still_starts_from_the_snapshot(self):
        # The definition is accepted on every orientation but does not turn the component (works_with center of mass off), so each definition try is
        # modify-then-fail: two undo entries per try. One EditUndo2 would leave the mirror and the next call would make a second.
        leftovers, wrapped = self.spy_restore()
        with patch.object(self.scope['Builder'], 'mirror_restore', wrapped):
            rows, app, entries = self.build_b('center_of_mass_off')
        self.assertEqual(rows['A20b']['status'], 'ok', rows['A20b'])
        self.assertTrue(rows['A20b']['placements'].startswith('pass'), rows['A20b']['placements'])
        self.assertEqual(rows['A20b']['mitigations']['mirror-orientation-definition'], {'count': 1, 'primary_failed': 1, 'fallback_ok': 0})
        self.assertEqual(rows['A20b']['mitigations']['mirror-orientation-center-of-mass-off']['fallback_ok'], 1)
        modifies = [c for c in app.calls if c[0] == 'ModifyDefinition' and c[1] == 'MirrorCompFeat']
        self.assertEqual(len(modifies), 4)         # every orientation, each accepted
        self.assertTrue(leftovers)
        self.assertEqual([x for x in leftovers if x[1]], [])

    def test_with_one_undo_per_try_the_modify_leaves_a_mirror_behind(self):
        def one_undo(builder, assembly, rung, before, tree_before):
            if builder.mirror_left(assembly, before, tree_before):
                builder.doc.EditUndo2(1)
        leftovers, wrapped = self.spy_restore(one_undo)
        with patch.object(self.scope['Builder'], 'mirror_restore', wrapped):
            self.build_b('center_of_mass_off')
        # the code as it was: the modify's own undo entry takes the one undo, and the mirror stays in the assembly
        self.assertTrue([x for x in leftovers if x[0] == 'mirror-orientation-definition' and x[1]], leftovers)

    def test_a_restore_that_cannot_put_the_assembly_back_raises_naming_the_rung_and_stops_the_ladder(self):
        def stuck(builder, assembly, rung, before, tree_before):
            raise RuntimeError('the mirror rung %s left 1 new component(s) in the assembly' % rung)
        with patch.object(self.scope['Builder'], 'mirror_restore', stuck):
            rows, app, entries = self.build_b('none')
        self.assertEqual(rows['A20b']['status'], 'failed')
        self.assertIn('the mirror rung the orientation loop left', rows['A20b']['error'])

    def test_the_real_restore_deletes_what_undo_cannot_remove_so_the_ladder_is_reached(self):
        # Round 28: EditUndo2 that removes nothing (SolidWorks 2023) no longer ends the recipe in the restore: the mirror feature and components are deleted.
        with patch.object(sw.Document, 'EditUndo2', lambda doc, steps: None):
            rows, app, entries = self.build_b('none')
        self.assertEqual(rows['A20b']['status'], 'failed')
        self.assertTrue(rows['A20b']['error'].startswith('A20b: mirror orientation ladder exhausted: '), rows['A20b']['error'][:120])
        self.assertNotIn('left 4 new component', rows['A20b']['error'])
        self.assertEqual(rows['A20b']['mitigations']['mirror-cleanup-delete']['primary_failed'], rows['A20b']['mitigations']['mirror-cleanup-delete']['count'])

    def test_a_call_that_fails_inside_the_ladder_is_cleaned_like_one_that_made_something(self):
        original = sw.Document.MirrorComponents3
        calls = []
        def fails_after_making(document, *args):
            made = original(document, *args)
            calls.append(len(calls))
            if len(calls) == 6:                      # A20a made one; the loop's four tries are 2 to 5: the first ladder call makes the mirror and then raises
                raise RuntimeError('Automation error')
            return made
        with patch.object(sw.Document, 'MirrorComponents3', fails_after_making):
            rows, app, entries = self.build_b('center_of_mass_off')
        self.assertEqual(rows['A20b']['status'], 'ok', rows['A20b'])
        self.assertTrue(rows['A20b']['placements'].startswith('pass'), rows['A20b']['placements'])

    def test_an_error_in_the_definition_steps_is_that_rungs_reason_and_the_ladder_goes_on(self):
        def tree_walk_raises(builder):
            raise RuntimeError('Automation error in the tree walk')
        original = sw.Feature.GetDefinition

        def definition_raises(feature):
            if feature.kind == 'MirrorCompFeat':
                raise RuntimeError('Automation error in GetDefinition')
            return original(feature)
        for patched, name, replacement, text in ((self.scope['Builder'], 'mirror_feature', tree_walk_raises, 'tree walk'),
                                                 (sw.Feature, 'GetDefinition', definition_raises, 'GetDefinition')):
            with self.subTest(step=text), patch.object(patched, name, replacement):
                rows, app, entries = self.build_b('center_of_mass_off')
                self.assertEqual(rows['A20b']['status'], 'ok', rows['A20b'])
                self.assertEqual(rows['A20b']['mitigations']['mirror-orientation-center-of-mass-off']['fallback_ok'], 1)
                self.assertTrue(any('mirror-orientation-definition (definition)' in t and 'raised' in t and text in t for t in self.options(entries, 'A20b')), text)

    def test_the_twin_catches_every_exception_from_a_ladder_call_as_that_tries_reason(self):
        original = sw.Document.MirrorComponents3
        seen = []
        def odd(document, *args):
            seen.append(1)
            if len(seen) == 6:
                raise KeyError('odd')
            return original(document, *args)
        with patch.object(sw.Document, 'MirrorComponents3', odd):
            rows, app, entries = self.build_b('center_of_mass_off')
        self.assertEqual(rows['A20b']['status'], 'ok', rows['A20b'])
        self.assertTrue(any('odd' in t for t in self.options(entries, 'A20b')))

    def test_a_definition_that_refuses_the_long_array_and_one_that_raises_are_both_reported(self):
        rows, app, entries = self.build_b('center_of_mass_off', mirror_definition_needs_integer=True)
        self.assertEqual(rows['A20b']['status'], 'ok', rows['A20b'])
        self.assertTrue(any('mirror-orientation-definition (definition), orientation 3: ModifyDefinition answered False' in t for t in self.options(entries, 'A20b')))
        rows, app, entries = self.build_b('none', mirror_definition_raises=True)
        self.assertEqual(rows['A20b']['status'], 'failed')
        self.assertIn('mirror-orientation-definition (definition), orientation 3: the definition route raised: ', rows['A20b']['error'])
        self.assertIn('Automation error', rows['A20b']['error'])
        # and ReleaseSelectionAccess is still called after a raise (AccessSelections answered True)
        self.assertTrue([c for c in app.calls if c[0] == 'ReleaseSelectionAccess'])

    def test_the_macro_snapshots_restores_by_diff_guards_the_definition_and_releases_only_after_a_true_access(self):
        macro = self.artifacts['builders/dist/solidworks/FixtureBuilder.bas']
        component = vba_body(macro, 'Sub MirrorComponent(')
        self.assertLess(component.index('treeBefore = TreeText()'), component.index('MirrorCall('))
        ladder = vba_body(macro, 'Function MirrorLadder(')
        self.assertLess(ladder.index('MirrorRestore "the orientation loop"'), ladder.index('For rung = 0 To 3'))
        self.assertLess(ladder.index('ladder = ladder & "; "'), ladder.index('MirrorRestore rungName, before, treeBefore'))
        self.assertNotIn('doc.EditUndo2 1', ladder)
        restore = vba_body(macro, 'Sub MirrorRestore(')
        for text in ('For attempt = 1 To 4', 'MirrorLeft(before, treeBefore)', 'doc.EditUndo2 1', '"the mirror rung " & rungName & " left " & remainsAfter & " in the assembly'):
            self.assertIn(text, restore)
        left = vba_body(macro, 'Function MirrorLeft(')
        for text in ('NewComponents(before)', 'TreeText()', 'new component(s)'):
            self.assertIn(text, left)
        define = vba_body(macro, 'Function MirrorDefine(')
        for text in ('Set feature = MirrorFeature()', 'the feature tree walk raised', 'GetDefinition raised', 'If accessed Then mirrorData.ReleaseSelectionAccess'):
            self.assertIn(text, define)
        self.assertLess(define.index('On Error Resume Next'), define.index('Set feature = MirrorFeature()'))


class MirroredPartFrame(Round19bBase):
    """A20c: SolidWorks gives a new mirrored part a half turn as its own frame; the answer key (R_scored false on the mirrored instance) does not
    compare it. The key is baked into the generated macro and twin, so the test sets it on the design before the build."""
    def build_c(self, scored, **flags):
        by_id = {d['id']: d for d in self.designs}
        item = by_id['A20c']['placements']['instances'][1]
        self.assertFalse(item.get('R_scored', True), 'the key in expect.json: R of the mirrored part is not scored')
        before = item.get('R_scored')
        if scored:
            item['R_scored'] = True
        try:
            return self.build_asm(('A20c',), mirror_part_half_turn=True, **flags)
        finally:
            if before is None:
                item.pop('R_scored', None)
            else:
                item['R_scored'] = before

    def test_with_the_new_key_a_half_turned_mirrored_part_passes(self):
        rows, app, entries = self.build_c(False)
        self.assertEqual(rows['A20c']['status'], 'ok', rows['A20c'])
        self.assertTrue(rows['A20c']['placements'].startswith('pass'), rows['A20c']['placements'])

    def test_with_r_scored_as_before_the_same_part_fails_on_r(self):
        rows, app, entries = self.build_c(True)
        self.assertEqual(rows['A20c']['status'], 'failed', rows['A20c'])
        self.assertIn('fillet_m: R = -1,0,0,0,-1,0,0,0,1, expected 1,0,0,0,1,0,0,0,1', rows['A20c']['error'])

    def test_without_the_half_turn_the_part_passes_either_way(self):
        rows, app, entries = self.build_asm(('A20c',))
        self.assertEqual(rows['A20c']['status'], 'ok', rows['A20c'])


class MirrorMacro(Round19bBase):
    def setUp(self):
        super().setUp()
        self.macro = self.artifacts['builders/dist/solidworks/FixtureBuilder.bas']

    def test_the_orientation_loop_comes_first_and_the_ladder_after_it_with_every_rungs_result_in_the_error(self):
        body = vba_body(self.macro, 'Sub MirrorComponent(')
        self.assertLess(body.index('Next number'), body.index('MirrorLadder('))
        self.assertIn('RecordMitigation "mirror-orientation-next", True, True', body)
        for text in ('orientation given another way:', 'Mid$(ladderText, 2)', 'orientation ladder exhausted', 'No component orientation of MirrorComponents3 puts'):
            self.assertIn(text, body)
        # the failing step is named before the raise, whatever the helpers ran last
        self.assertIn('stepLabel = currentIdentity & ": MirrorComponent orientation ladder exhausted"', self.macro)
        self.assertLess(body.index('orientation ladder exhausted'), body.index('Err.Raise 5, , "No component orientation'))

    def test_the_ladder_has_the_three_rungs_in_order_each_logged_and_judged_by_the_same_corner_check(self):
        body = vba_body(self.macro, 'Function MirrorLadder(')
        order = [body.index(t) for t in ('"mirror-orientation-int-array"', '"mirror-orientation-definition"', '"mirror-orientation-center-of-mass-off"')]
        self.assertEqual(order, sorted(order))
        for text in ('"Integer array"', '"Variant array"', '"definition"', '"OrientAboutCenterOfMass False"', 'RecordMitigation rungName, True, True',
                     'MirrorCheck(madeComponent, sourceComponent, axisIndex, offset, corner, wanted, True, label)', 'MirrorDefine(orientation)',
                     'fallbackSuccesses(rungName) = fallbackSuccesses(rungName) + 1', 'MirrorRestore rungName, before, treeBefore', 'NewComponents(before)', 'mirror rung '):
            self.assertIn(text, body)
        self.assertNotIn('ReDim', body)
        # the same corner check as the loop
        self.assertIn('MirrorCheck(', vba_body(self.macro, 'Sub MirrorComponent('))
        self.assertIn('MirrorGeometryProblem(', vba_body(self.macro, 'Function MirrorCheck('))

    def test_the_definition_route_gets_the_definition_accesses_selections_sets_the_orientation_modifies_and_releases(self):
        body = vba_body(self.macro, 'Function MirrorDefine(')
        order = [body.index(t) for t in ('feature.GetDefinition()', 'mirrorData.AccessSelections(doc, Nothing)', 'mirrorData.ComponentOrientationsAlignToComponentOrigin = LongArray1(orientation)',
                                         'feature.ModifyDefinition(mirrorData, doc, Nothing)', 'mirrorData.ReleaseSelectionAccess')]
        self.assertEqual(order, sorted(order))
        self.assertIn('"MirrorCompFeat"', vba_body(self.macro, 'Function MirrorFeature('))

    def test_the_arrays_are_an_integer_array_and_a_variant_array_and_the_call_picks_them_by_kind(self):
        self.assertIn('Dim values(0) As Integer', vba_body(self.macro, 'Function IntegerArray1('))
        self.assertIn('Dim values(0) As Variant', vba_body(self.macro, 'Function VariantArray1('))
        call = vba_body(self.macro, 'Function MirrorCall(')
        for text in ('orientations = IntegerArray1(orientation)', 'orientations = VariantArray1(orientation)', 'orientations = LongArray1(orientation)',
                     'If centerMode = 0 Then aboutCenter = False'):
            self.assertIn(text, call)
        self.assertIn('Private Function MirrorCall(', self.macro)

    def test_the_twin_and_the_macro_name_the_same_rungs_and_logs(self):
        twin = self.artifacts['builders/dist/solidworks/build_solidworks.py']
        for text in ('mirror-orientation-int-array', 'mirror-orientation-definition', 'mirror-orientation-center-of-mass-off', 'ComponentOrientationsAlignToComponentOrigin',
                     'Integer array', 'Variant array', 'OrientAboutCenterOfMass False', 'mirror rung '):
            self.assertIn(text, twin)
            self.assertIn(text, self.macro)


if __name__ == '__main__':
    unittest.main()
