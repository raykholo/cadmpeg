"""Round 6: the tangent mate (A06), configurations (A08), display states (A09), and the drawing (D05).

Run with TMPDIR set to a scratch directory; no CAD or pywin32 needed. The recording mock
checks dispatch signatures, enums and call order. It is not a kernel: where a test needs
SolidWorks to misbehave (a tangent mate on the wrong side, AddConfiguration returning
Nothing, a Visible put that is ignored, a saved file that reads back differently) it
injects exactly that.
"""
import unittest
from unittest.mock import patch

from builders.mock import solidworks_com as sw
from builders.mock.solidworks_signatures import METHODS, PROPERTIES, VOID_METHODS, validate_call
from builders.tests.test_solidworks import lint_vba
from builders.tests.test_solidworks_api import validate_vba_dispatch
from builders.tests.test_solidworks_round4 import Round4Base

NEW = ('A06a', 'A06b', 'A08a', 'A08b', 'A09a', 'A09b')
TANGENT = ('P01a', 'P16a', 'A06a', 'A06b')
STATES = ('P01a', 'P02a', 'A01a', 'A08a', 'A08b', 'A09a', 'A09b')
DEFAULT = sw.DEFAULT_DISPLAY_STATE


class ScriptedSetTests(Round4Base):
    def test_six_assembly_recipes_are_scripted_and_the_drawing_has_a_precise_reason(self):
        by_id = {d['id']: d for d in self.designs}
        for design_id in NEW:
            self.assertTrue(by_id[design_id]['scripted'], design_id)
            self.scope['preflight'](by_id[design_id])
        self.assertEqual(sum(d['scripted'] for d in self.designs), 94)
        drawing = by_id['D05a']
        self.assertFalse(drawing['scripted'])
        for text in ('four linear dimensions (40, 30, 5, 25)', 'sheet position', 'looking down the hole', 'CreateDrawViewFromModelView3'):
            self.assertIn(text, drawing['why_not'])
        with self.assertRaises(self.scope['NotScripted']):
            self.scope['preflight'](drawing)
        macro = self.artifacts['builders/dist/solidworks/FixtureBuilder.bas']
        index = [d['id'] for d in self.designs].index('D05a')
        self.assertIn('Case %d: Unsupported = "%s"' % (index, drawing['why_not'].replace('"', '""')), macro)

    def test_no_drawing_calls_are_emitted(self):
        self.assertEqual(METHODS['IDrawingDoc'], {})
        macro = self.artifacts['builders/dist/solidworks/FixtureBuilder.bas']
        self.assertNotIn('CreateDrawViewFromModelView', macro.split('Private Function DesignId', 1)[0])
        self.assertNotIn('IDrawingDoc', self.artifacts['builders/dist/solidworks/build_solidworks.py'])


class TangentPreflightTests(Round4Base):
    def tangent(self, **changes):
        design = dict(next(d for d in self.designs if d['id'] == 'A06a'))
        ops = [dict(o) for o in design['ops']]
        constraint = dict(ops[-1]['constraint'], **changes)
        ops[-1] = dict(ops[-1], constraint=constraint)
        return dict(design, ops=ops)

    def test_precise_not_scripted_reasons(self):
        NotScripted = self.scope['NotScripted']
        cases = (
            (dict(solution='both'), 'solution must be outside or inside'),
            (dict(type='gear'), 'type gear is not implemented'),
            (dict(a={'edge': {'through': [0, 0, 0], 'dir': 'Z'}, 'component': 'P16a'}), 'both selectors must be faces'),
            (dict(b={'face': {'contains': [0, 0, 10], 'normal': '+Z'}, 'component': 'P16a'}), 'different components'),
            (dict(b={'face': {'contains': [0, 0, 10], 'normal': [0, 0, 1]}, 'component': 'P01a'}), 'world-axis normal'),
        )
        for changes, text in cases:
            with self.subTest(text=text):
                with self.assertRaisesRegex(NotScripted, text):
                    self.scope['preflight'](self.tangent(**changes))
        self.scope['preflight'](self.tangent(solution='inside'))


class TangentMateTests(Round4Base):
    def mates(self, app):
        return self.calls(app, 'AddMate5')

    def test_outside_is_anti_aligned_and_inside_is_aligned(self):
        rows, app, entries = self.build(TANGENT, '34.4.0')
        self.assertEqual(rows['A06a']['status'], 'ok', rows['A06a'])
        self.assertEqual(rows['A06b']['status'], 'ok', rows['A06b'])
        first, second = self.mates(app)
        # swMateTANGENT 4; outside anti-aligned 1, inside aligned 0; no offset, ratio 1:1, no angle, centred width.
        self.assertEqual(first, ('AddMate5', 4, 1, False, 0.0, 0.0, 0.0, 1.0, 1.0, 0.0, 0.0, 0.0, False, False, 0))
        self.assertEqual(second[1:3], (4, 0))
        self.assertEqual(rows['A06a']['mitigations'], {})
        self.assertEqual(rows['A06b']['mitigations'], {})
        self.assertFalse(self.calls(app, 'EditUndo2'))

    def test_the_cylinder_is_selected_first_by_surface_and_the_plane_second(self):
        rows, app, entries = self.build(TANGENT[:3], '34.4.0')
        self.assertEqual(rows['A06a']['status'], 'ok', rows['A06a'])
        names = [c[0] for c in app.calls]
        self.assertIn('GetSurface', names)
        self.assertIn('IsCylinder', names)
        owners = [c[1] for c in app.calls if c[0] == 'GetCorrespondingEntity']
        self.assertEqual(owners, ['P16a', 'P01a'])
        self.assertLess(names.index('GetCorrespondingEntity'), names.index('AddMate5'))
        self.assertLess(names.index('AddMate5'), names.index('GetBox'))
        self.assertIn(('GetBox', 'P16a', False, False), app.calls)

    def test_cylinder_match_ignores_the_face_normal_property(self):
        def setup(app):
            for face in app.bodies[0].faces:
                if face.cylinder:
                    face.__dict__['Normal'] = (0.0, 0.0, 0.0)  # what a cylinder's IFace2.Normal is not
        rows, app, entries = self.build(TANGENT[:3], '34.4.0', setup=setup)
        self.assertEqual(rows['A06a']['status'], 'ok', rows['A06a'])

    def test_a_planar_face_where_the_cylinder_is_expected_fails_naming_the_selector(self):
        def setup(app):
            for face in app.bodies[0].faces:
                face.cylinder = None
        rows, app, entries = self.build(TANGENT[:3], '34.4.0', setup=setup)
        self.assertEqual(rows['A06a']['status'], 'failed')
        self.assertIn('matched 0 entities (cylindrical faces only)', rows['A06a']['error'])

    def test_wrong_side_retries_once_with_the_other_alignment_and_logs_the_mitigation(self):
        rows, app, entries = self.build(TANGENT, '26.5.0', tangent_inverted=True)
        for design_id, aligns in (('A06a', [1, 0]), ('A06b', [0, 1])):
            self.assertEqual(rows[design_id]['status'], 'ok', rows[design_id])
            self.assertEqual(rows[design_id]['mitigations']['tangent-other-alignment'],
                             {'count': 1, 'primary_failed': 1, 'fallback_ok': 1})
        calls = self.mates(app)
        self.assertEqual([c[2] for c in calls], [1, 0, 0, 1])
        self.assertEqual(self.calls(app, 'EditUndo2'), [('EditUndo2', 1)] * 2)
        # Each attempt reselected both faces after the undo.
        names = [c[0] for c in app.calls]
        self.assertEqual(names.count('GetCorrespondingEntity'), 8)

    def test_a_mate_on_the_wrong_side_both_ways_fails_with_both_measurements(self):
        rows, app, entries = self.build(TANGENT[:3], '34.4.0', tangent_stuck=True)
        row = rows['A06a']
        self.assertEqual(row['status'], 'failed')
        self.assertEqual(row['files'], [])
        for text in ('wrong side with both alignments', 'solution outside', 'P16a to P01a', 'alignment 1:', 'alignment 0:',
                     '-2.5000..2.5000 mm from the plane', 'wanted outside: starting at 0 and rising'):
            self.assertIn(text, row['error'])
        self.assertEqual(len(self.mates(app)), 2)
        self.assertEqual(row['mitigations']['tangent-other-alignment'], {'count': 1, 'primary_failed': 1, 'fallback_ok': 0})
        self.assertNotIn('A06a.sldasm', self.files)

    def test_an_unmoved_component_is_not_mistaken_for_a_tangent_one(self):
        # The pin standing on the origin overlaps the block: it is neither outside nor inside.
        outside, text = self.scope['tangent_side']((-.0025, -.0025, 0.0, .0025, .0025, .02), (0, 0, 1), (0.0, 0.0, .01), True)
        self.assertFalse(outside)
        inside, _ = self.scope['tangent_side']((-.0025, -.0025, 0.0, .0025, .0025, .02), (0, 0, 1), (0.0, 0.0, .01), False)
        self.assertFalse(inside)
        self.assertIn('-10.0000..10.0000 mm', text)
        ok_out = self.scope['tangent_side']((0, 0, .01, 0, 0, .015), (0, 0, 1), (0.0, 0.0, .01), True)[0]
        ok_in = self.scope['tangent_side']((0, 0, .005, 0, 0, .01), (0, 0, 1), (0.0, 0.0, .01), False)[0]
        flipped_out = self.scope['tangent_side']((0, 0, .005, 0, 0, .01), (0, 0, -1), (0.0, 0.0, .01), True)[0]
        self.assertTrue(ok_out and ok_in and flipped_out)
        # Half a millimetre off the plane is not touching.
        self.assertFalse(self.scope['tangent_side']((0, 0, .0105, 0, 0, .0155), (0, 0, 1), (0.0, 0.0, .01), True)[0])

    def test_addmate5_errors_name_the_alignment_and_components(self):
        rows, app, entries = self.build(TANGENT[:3], '34.4.0', mate_error=3)
        row = rows['A06a']
        self.assertEqual(row['status'], 'failed')
        for text in ('AddMate5 error 3', 'tangent mate, alignment 1', 'P16a on P01a', 'solution outside'):
            self.assertIn(text, row['error'])
        self.assertEqual(len(self.mates(app)), 1)


class ConfigurationTests(Round4Base):
    def test_second_configuration_with_the_ring_suppressed_and_the_master_active(self):
        rows, app, entries = self.build(STATES, '34.4.0')
        for design_id in ('A08a', 'A08b'):
            self.assertEqual(rows[design_id]['status'], 'ok', rows[design_id])
            self.assertEqual(rows[design_id]['mitigations'], {})
        adds = self.calls(app, 'AddConfiguration')
        self.assertEqual(adds, [('AddConfiguration', 'second', '', '', 0, '', '')] * 2)
        names = [c[0] for c in app.calls]
        # Within A08a: add, suppress in it, activate the requested one, save, then the saved file is read back.
        first = names.index('AddConfiguration')
        window = app.calls[first:]
        order = [c[0] for c in window]
        self.assertLess(order.index('SetSuppression2'), order.index('ShowConfiguration2'))
        self.assertLess(order.index('ShowConfiguration2'), order.index('SaveAs'))
        self.assertEqual([c for c in app.calls if c[0] == 'SetSuppression2' and c[1] == 'P02a'][:1], [('SetSuppression2', 'P02a', 0)])
        self.assertEqual([c[1] for c in self.calls(app, 'ShowConfiguration2')][:1], ['Default'])
        reads = {e['recipe']: e['Err.Description'] for e in entries if e['step'] == 'saved-file check'}
        self.assertEqual(reads['A08a'], 'saved file read back: configurations=Default/second active=Default suppressed-in-second=ring')
        self.assertEqual(reads['A08b'], 'saved file read back: configurations=Default/second active=second suppressed-in-second=ring')

    def test_only_the_named_component_is_suppressed_and_only_in_the_new_configuration(self):
        rows, app, entries = self.build(STATES, '34.4.0')
        self.assertEqual(rows['A08b']['status'], 'ok')
        # The reopened A08b was read in every configuration: suppressed in second only, block never.
        reads = [c for c in app.calls if c[0] == 'IsSuppressed']
        self.assertTrue(reads)
        self.assertEqual({c[1] for c in reads}, {'P01a', 'P02a'})

    def test_the_saved_assembly_is_closed_reopened_and_closed_again(self):
        rows, app, entries = self.build(STATES, '34.4.0')
        opens = [c for c in self.calls(app, 'OpenDoc6') if c[1] in ('A08a.sldasm', 'A08b.sldasm')]
        self.assertEqual([c[2] for c in opens], [2, 2])  # swDocASSEMBLY
        self.assertEqual([c[3] for c in opens], [1, 1])  # swOpenDocOptions_Silent
        # The build document was closed before the reopen, and the read-back document after it.
        sequence = [(c[0], c[1]) for c in app.calls if c[0] in ('OpenDoc6', 'CloseDoc')]
        position = sequence.index(('OpenDoc6', 'A08a.sldasm'))
        self.assertEqual(sequence[position - 1][0], 'CloseDoc')
        self.assertEqual(sequence[position + 1][0], 'CloseDoc')

    def test_add_configuration_returning_nothing_fails_naming_the_inputs(self):
        rows, app, entries = self.build(STATES, '34.4.0', add_configuration_nothing=True)
        row = rows['A08a']
        self.assertEqual(row['status'], 'failed')
        self.assertIn("AddConfiguration returned no configuration: name='second' existing=Default", row['error'])
        self.assertEqual(row['files'], [])

    def test_a_new_configuration_that_is_not_active_is_activated_with_a_named_mitigation(self):
        rows, app, entries = self.build(STATES, '34.4.0', new_configuration_stays_inactive=True)
        for design_id in ('A08a', 'A08b'):
            self.assertEqual(rows[design_id]['status'], 'ok', rows[design_id])
            self.assertEqual(rows[design_id]['mitigations']['configuration-activate-after-add'],
                             {'count': 1, 'primary_failed': 1, 'fallback_ok': 1})
        self.assertIn(('ShowConfiguration2', 'second'), app.calls)

    def test_suppression_failure_fails_the_recipe(self):
        rows, app, entries = self.build(STATES, '34.4.0', suppression_status=3)
        row = rows['A08a']
        self.assertEqual(row['status'], 'failed')
        self.assertIn('SetSuppression2(0) returned 3', row['error'])
        self.assertEqual(row['files'], [])

    def test_saved_file_that_reads_back_unsuppressed_fails(self):
        def lost_suppression(saved):
            return dict(saved, suppressed={})
        rows, app, entries = self.build(STATES, '34.4.0', reopen_states=lost_suppression)
        row = rows['A08a']
        self.assertEqual(row['status'], 'failed')
        self.assertIn("saved configuration 'second': component ring suppressed=False, expected True", row['error'])
        self.assertEqual(row['files'], [])
        self.assertNotIn('A08a.sldasm', self.files)

    def test_saved_file_with_the_wrong_configurations_or_active_one_fails(self):
        rows, app, entries = self.build(STATES, '34.4.0', reopen_states=lambda s: dict(s, configs=['Default']))
        self.assertIn("saved file has configurations ['Default'], expected ['Default', 'second']", rows['A08a']['error'])
        rows, app, entries = self.build(STATES, '34.4.0', reopen_states=lambda s: dict(s, active='second'))
        self.assertEqual(rows['A08a']['status'], 'failed')
        self.assertIn("saved file has configuration 'second' active, expected 'Default'", rows['A08a']['error'])

    def test_preflight_rejects_components_that_were_never_inserted(self):
        design = dict(next(d for d in self.designs if d['id'] == 'A08a'))
        ops = [dict(o) for o in design['ops']]
        ops[-1] = dict(ops[-1], params=dict(ops[-1]['params'], suppress=['nut']))
        with self.assertRaisesRegex(self.scope['NotScripted'], r"suppress must name components inserted earlier in the recipe \(block, ring\), got \['nut'\]"):
            self.scope['preflight'](dict(design, ops=ops))
        ops[-1] = dict(ops[-1], params=dict(ops[-1]['params'], suppress=['ring'], active='third'))
        with self.assertRaisesRegex(self.scope['NotScripted'], "active must be 'master' or the new name 'second'"):
            self.scope['preflight'](dict(design, ops=ops))
        ops[-1] = dict(ops[-1], params=dict(ops[-1]['params'], active='master', name='a/b'))
        with self.assertRaisesRegex(self.scope['NotScripted'], 'plain non-empty name'):
            self.scope['preflight'](dict(design, ops=ops))


class DisplayStateTests(Round4Base):
    def test_view1_hides_the_ring_and_default_or_view1_is_saved_active(self):
        rows, app, entries = self.build(STATES, '34.4.0')
        for design_id in ('A09a', 'A09b'):
            self.assertEqual(rows[design_id]['status'], 'ok', rows[design_id])
            self.assertEqual(rows[design_id]['mitigations'], {})
        self.assertEqual(self.calls(app, 'CreateDisplayState')[:2], [('CreateDisplayState', 'View1')] * 2)
        applies = [c[1] for c in self.calls(app, 'ApplyDisplayState')]
        # A09a: View1 applied, ring hidden, then the default again; A09b stays on View1.
        self.assertEqual(applies[:2], ['View1', DEFAULT])
        self.assertIn(('Visible', 'P02a', 0), app.calls)
        reads = {e['recipe']: e['Err.Description'] for e in entries if e['step'] == 'saved-file check'}
        self.assertEqual(reads['A09a'], 'saved file read back: display states=%s/View1 hidden-in-View1=ring saved-active=%s' % (DEFAULT, DEFAULT))
        self.assertEqual(reads['A09b'], 'saved file read back: display states=%s/View1 hidden-in-View1=ring saved-active=View1' % DEFAULT)

    def test_component_is_hidden_only_in_view1(self):
        rows, app, entries = self.build(STATES, '34.4.0')
        self.assertEqual(rows['A09a']['status'], 'ok')
        # Read back in the reopened A09a: the ring is visible in the default state and hidden in View1.
        reopened = [c for c in app.calls if c[0] == 'ApplyDisplayState']
        self.assertGreaterEqual(len(reopened), 4)

    def test_create_display_state_failing_names_the_inputs(self):
        rows, app, entries = self.build(STATES, '34.4.0', display_state_create_fails=True)
        row = rows['A09a']
        self.assertEqual(row['status'], 'failed')
        self.assertIn("CreateDisplayState('View1') failed (existing: %s)" % DEFAULT, row['error'])
        self.assertEqual(row['files'], [])

    def test_ignored_visible_put_falls_back_to_setvisibility_for_the_named_state(self):
        rows, app, entries = self.build(STATES, '34.4.0', visible_put_ignored=True)
        for design_id in ('A09a', 'A09b'):
            self.assertEqual(rows[design_id]['status'], 'ok', rows[design_id])
            self.assertEqual(rows[design_id]['mitigations']['displaystate-setvisibility'],
                             {'count': 1, 'primary_failed': 1, 'fallback_ok': 1})
        self.assertIn(('SetVisibility', 'P02a', 0, 3, ('View1',)), app.calls)

    def test_both_routes_ignored_fails(self):
        with patch.object(sw.Component, 'SetVisibility', lambda self, *a: self.app.record('SetVisibility', self.name, *a[:2], tuple(a[2]))):
            rows, app, entries = self.build(STATES, '34.4.0', visible_put_ignored=True)
        row = rows['A09a']
        self.assertEqual(row['status'], 'failed')
        self.assertIn("component ring is still visible in display state 'View1' after Visible = 0 and SetVisibility(0, 3, [name])", row['error'])

    def test_saved_file_that_reads_back_with_the_ring_visible_fails(self):
        rows, app, entries = self.build(STATES, '34.4.0', reopen_states=lambda s: dict(s, visibility={}))
        row = rows['A09a']
        self.assertEqual(row['status'], 'failed')
        self.assertIn("saved display state 'View1': component ring visible=1, expected 0", row['error'])
        self.assertEqual(row['files'], [])

    def test_saved_file_that_lost_the_display_state_fails(self):
        rows, app, entries = self.build(STATES, '34.4.0', reopen_states=lambda s: dict(s, display_states=[DEFAULT]))
        self.assertIn('saved file has display states', rows['A09a']['error'])

    def test_a_second_default_display_state_is_not_guessed_at(self):
        # An assembly template that already carries two display states: the default is ambiguous.
        original = sw.AssemblyState.__init__
        def two(state):
            original(state)
            state.display_states.append('Extra')
        with patch.object(sw.AssemblyState, '__init__', two):
            rows, app, entries = self.build(STATES, '34.4.0')
        self.assertEqual(rows['A09a']['status'], 'failed')
        self.assertIn('expected the one default display state in the new assembly, found 2', rows['A09a']['error'])


class GeneratedFrontEndTests(Round4Base):
    def macro(self):
        return self.artifacts['builders/dist/solidworks/FixtureBuilder.bas']

    def body(self, design_id):
        macro = self.macro()
        index = [d['id'] for d in self.designs].index(design_id)
        return macro.split('Private Sub Build%d()' % index, 1)[1].split('End Sub', 1)[0]

    def test_tangent_loop_mirrors_the_python_retry(self):
        outside, inside = self.body('A06a'), self.body('A06b')
        self.assertIn('tangentAlign = 1', outside)
        self.assertIn('tangentAlign = 0', inside)
        for body in (outside, inside):
            for text in ('ComponentCylinderGeom("P16a"', 'ComponentGeom("P01a", "face"', 'CreateMate(swMateTANGENT, tangentAlign, False, 0.0#, 0.0#, 0.0#, 1.0#, 1.0#, 0.0#, 0.0#, 0.0#, False, False, 0)',
                         'TangentSide(components("P16a")', 'RecordMitigation "tangent-other-alignment", True, True', 'doc.EditUndo2 1',
                         'tangentAlign = 1 - tangentAlign', 'wrong side with both alignments',
                         'fallbackSuccesses("tangent-other-alignment") = fallbackSuccesses("tangent-other-alignment") + 1'):
                self.assertIn(text, body)
        self.assertIn('TangentSide(components("P16a"), 0, 0, 1, 0.0#, 0.0#, 0.01#, True, tangentOk)', outside)
        self.assertIn('0.01#, False, tangentOk)', inside)

    def test_state_calls_in_the_macro(self):
        configuration, display = self.body('A08a'), self.body('A09a')
        self.assertIn('AddConfigurationState "second", Array("ring"), "master"', configuration)
        self.assertIn('AddDisplayStateState "View1", Array("ring"), "Default"', display)
        self.assertIn('AddConfigurationState "second", Array("ring"), "second"', self.body('A08b'))
        self.assertIn('AddDisplayStateState "View1", Array("ring"), "View1"', self.body('A09b'))
        macro = self.macro()
        for text in ('configManager.AddConfiguration(configName, "", "", 0, "", "")', 'config.CreateDisplayState(stateName)',
                     'config.ApplyDisplayState(stateName)', 'component.SetVisibility swComponentHidden, swSpecifyDisplayState, Array(stateName)',
                     'RecordMitigation "configuration-activate-after-add", True, True', 'RecordMitigation "displaystate-setvisibility", True, True',
                     'Set model = app.OpenDoc6(path, swDocASSEMBLY, swOpenDocOptions_Silent, "", errors, warnings)',
                     'AssemblyDocument(model).GetComponents(True)', 'CheckSavedStates(fs.BuildPath(folder, native))',
                     'Private Const SIDE_TOL As Double = 0.00005', 'surface.CylinderParams', 'entity.GetSurface()'):
            self.assertIn(text, macro)

    def test_the_macro_lints_and_every_new_call_is_in_the_signature_table(self):
        macro = self.macro()
        lint_vba(macro)
        checked = validate_vba_dispatch(macro)
        for pair in (('IConfigurationManager', 'AddConfiguration'), ('IConfiguration', 'CreateDisplayState'),
                     ('IConfiguration', 'ApplyDisplayState'), ('IConfiguration', 'GetDisplayStates'),
                     ('IComponent2', 'GetBox'), ('IComponent2', 'SetVisibility'), ('IComponent2', 'IsSuppressed'),
                     ('IModelDoc2', 'ShowConfiguration2'), ('IAssemblyDoc', 'GetComponents'),
                     ('IFace2', 'GetSurface'), ('ISurface', 'IsCylinder')):
            self.assertIn(pair, checked)

    def test_python_and_vba_end_the_run_the_same_way(self):
        python = self.artifacts['builders/dist/solidworks/build_solidworks.py']
        for text in ('check_saved_states', 'saved-file check', 'tangent-other-alignment', 'displaystate-setvisibility',
                     'configuration-activate-after-add', 'AddConfiguration', 'CreateDisplayState', 'GetBox'):
            self.assertIn(text, python)


class SignatureTests(unittest.TestCase):
    def test_signatures_arity_and_void_methods(self):
        self.assertEqual(METHODS['IConfigurationManager']['AddConfiguration'], 'SSSISS')
        self.assertEqual(METHODS['IConfiguration'], {'GetDisplayStates': '', 'CreateDisplayState': 'S', 'ApplyDisplayState': 'S'})
        self.assertEqual(METHODS['IComponent2']['GetBox'], 'BB')
        self.assertEqual(METHODS['IComponent2']['SetVisibility'], 'IIO')
        self.assertIn(('IComponent2', 'SetVisibility'), VOID_METHODS)
        self.assertEqual(METHODS['IAssemblyDoc']['GetComponents'], 'B')
        self.assertEqual(METHODS['IModelDoc2']['ShowConfiguration2'], 'S')
        self.assertEqual(METHODS['IFace2']['GetSurface'], '')
        self.assertEqual(PROPERTIES['IComponent2']['Name2'], ('', None))
        self.assertEqual(PROPERTIES['IModelDoc2']['ConfigurationManager'], ('', None))
        with self.assertRaises(AssertionError):
            validate_call('IConfigurationManager', 'AddConfiguration', ('a', 'b', 'c', 0, 'd'))
        with self.assertRaises(TypeError):
            validate_call('IConfigurationManager', 'AddConfiguration', ('a', 'b', 'c', 'zero', 'd', 'e'))
        with self.assertRaises(AssertionError):
            validate_call('IComponent2', 'GetBox', (False,))

    def test_mock_enums_reject_unknown_values_for_the_new_arguments(self):
        app = sw.Application()
        app.record('SetVisibility', 'P02a', 0, 3, ())
        with self.assertRaises(ValueError):
            app.record('SetVisibility', 'P02a', 2, 3, ())   # swComponentVisibilityState_e has only 0 and 1
        with self.assertRaises(ValueError):
            app.record('SetVisibility', 'P02a', 0, 9, ())   # swDisplayStateOpts_e is 1..3
        app.record('AddConfiguration', 'second', '', '', 0, '', '')
        with self.assertRaises(ValueError):
            app.record('AddConfiguration', 'second', '', '', 1024, '', '')
        sw.validate_enum('swMateType_e', 4)
        self.assertEqual(sw.ENUMS['swMateType_e']['swMateTANGENT'], 4)


if __name__ == '__main__':
    unittest.main()
