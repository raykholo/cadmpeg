"""Round 7: the drawing (D05a) and the recipes that stay NotScripted (S04c, S04d, S04e, S02i).

Run with TMPDIR set to a scratch directory; no CAD or pywin32 needed. The recording mock checks dispatch
signatures, enums and call order and keeps a small wire model of the drawn part (see
builders/mock/solidworks_com.py, "Round 7"). It is not a kernel: where a test needs SolidWorks to
misbehave (a dimension to the circle's tangent, a DXF with no data, an extra dimension, a Select4 that
returns False, entities in view coordinates) it injects exactly that.
"""
from builders.gen.emit_solidworks import BUILDER_VERSION
import json
import math
import os
from pathlib import Path
import re
import tempfile
import unittest
import zipfile
from unittest.mock import patch

from builders.mock import solidworks_com as sw
from builders.mock.solidworks_signatures import METHODS, PROPERTIES, VOID_METHODS, validate_call
from builders.tests.test_solidworks import lint_vba
from builders.tests.test_solidworks_api import validate_vba_dispatch
from builders.tests.test_solidworks_round4 import Round4Base

BUILT = ('D04a', 'D05a')
STILL_NOT = ('S02i', 'S04c', 'S04d', 'S04e') + tuple('P17' + v for v in 'abcdef') + tuple('P04' + v for v in 'fgh') + ('P33a',)    # P33a: no split-face path; P04f-h (booklet 1.90): the suppressed fillet has no route yet
COMPANIONS = ('D10a', 'D11a', 'D12a', 'D13a', 'D14a', 'D15a', 'D16a', 'D17a', 'D18a', 'D19a')    # drawing companions: the drawing is not made here yet
AUDIT = Path(__file__).resolve().parents[1] / 'solidworks-api-audit.md'
NEW_MEMBERS = {
    'IDrawingDoc': ('GetCurrentSheet', 'CreateDrawViewFromModelView3', 'CreateUnfoldedViewAt3', 'ActivateView', 'GetFirstView'),
    'ISheet': ('SetScale',),
    'IView': ('GetName2', 'GetVisibleEntities2', 'GetOutline', 'SelectEntity', 'GetFirstDisplayDimension5', 'GetNextView'),
    'IModelDocExtension': ('SelectByID2',),
    'IDisplayDimension': ('GetNext3',),
    'ICurve': ('IsLine', 'IsCircle'),
}
NEW_PROPERTIES = {'IView': ('ModelToViewTransform', 'ScaleDecimal', 'UseSheetScale'), 'ICurve': ('CircleParams',),
                  'ISelectData': ('View',)}


class ScopeTests(Round4Base):
    def test_the_drawing_is_scripted_and_the_four_others_have_exact_reasons(self):
        by_id = {d['id']: d for d in self.designs}
        self.assertTrue(by_id['D05a']['scripted'])
        self.scope['preflight'](by_id['D05a'])
        # Round 19: 29 assembly designs (A11 to A19, A25) are scripted (104 + 29); round 19b scripts the other 15 (A20 to A24, A26): 148.
        self.assertEqual(sum(d['scripted'] for d in self.designs), 186)  # A27a/b add two scripted designs.
        self.assertEqual(sorted(d['id'] for d in self.designs if not d['scripted']), sorted(STILL_NOT + COMPANIONS + ('F42a',)))
        for design_id in COMPANIONS:
            with self.subTest(design=design_id), self.assertRaises(self.scope['NotScripted']):
                self.scope['preflight'](by_id[design_id])
        macro = self.artifacts['builders/dist/solidworks/FixtureBuilder.bas']
        for design_id in STILL_NOT:
            design = by_id[design_id]
            with self.subTest(design=design_id), self.assertRaises(self.scope['NotScripted']):
                self.scope['preflight'](design)
            index = self.designs.index(design)
            import builders.gen.emit_solidworks as emitter
            self.assertIn('Case %d: Unsupported = %s' % (index, emitter._vb(design['why_not'])), macro)       # 2026.11.27.2: long text in joined pieces

    def test_hem_reason_names_the_enum_that_has_no_hem_member(self):
        by_id = {d['id']: d for d in self.designs}
        # S04c is skipped in SolidWorks (round 17): its reason says no file is needed.
        for design_id, kind in (('S04d', 'teardrop'), ('S04e', 'rolled')):
            reason = by_id[design_id]['why_not']
            with self.subTest(design=design_id):
                self.assertIn('sheetmetal hem ' + kind, reason)
                for text in ('CreateDefinition', 'swFmCrossBreak = 86', 'swFmMateController = 127', 'swFmBaseFlange = 34',
                             'swFmEdgeFlange = 37', 'IHemFeatureData', 'IFeature.GetDefinition', 'InsertSheetMetalHem2', 'not guessed'):
                    self.assertIn(text, reason)
        # The enum the mock carries (read from the interop) has no hem member, and no hem feature data is created.
        self.assertFalse([k for k in sw.ENUMS['swFeatureNameID_e'] if 'hem' in k.lower()])
        for text in self.artifacts.values():
            self.assertNotIn('swFmHem', text)
            self.assertNotIn('CreateDefinition(swFmHem', text)

    def test_the_bend_transition_reason_records_what_the_interop_has(self):
        reason = next(d['why_not'] for d in self.designs if d['id'] == 'S02i')
        for text in ('no bend-transition member', '26 members', 'sldworks 25.5.0 / SolidWorks 2017', '30 in 32.1.0 / 2024',
                     'AngleReference', 'LockAngle', 'PerpendicularToFace', 'NormalToFlangePlane'):
            self.assertIn(text, reason)

    def test_single_hems_still_build_through_the_documented_call(self):
        rows, app, entries = self.build(('S01a', 'S02a', 'S04a', 'S04b', 'S04c', 'S04d', 'S04e'))
        self.assertEqual(rows['S04a']['status'], 'ok', rows['S04a'])
        self.assertEqual(rows['S04b']['status'], 'ok', rows['S04b'])
        for design_id in ('S04c', 'S04d', 'S04e'):
            self.assertEqual(rows[design_id]['status'], 'not_scripted')
            self.assertEqual(rows[design_id]['files'], [])
        self.assertEqual(len(self.calls(app, 'InsertSheetMetalHem2')), 8)  # four candidates each (round 9 probe mode)
        self.assertNotIn(('CreateDefinition', 0), app.calls)

    def test_version_is_the_one_being_published(self):
        import builders.gen.emit_solidworks as emitter
        self.assertEqual(self.scope['BUILDER_VERSION'], emitter.BUILDER_VERSION)
        # The version being built is the one after the last published (version_guard.next_version): 2026.12.10.1 follows 2026.12.07.2 two days on.
        import datetime
        self.assertEqual(emitter.next_version(emitter.LAST_PUBLISHED, datetime.date(2026, 12, 10)), emitter.BUILDER_VERSION)
        macro = self.artifacts['builders/dist/solidworks/FixtureBuilder.bas']
        self.assertIn(f'Private Const BUILDER_VERSION As String = "{BUILDER_VERSION}"', macro)


class DrawingBuildTests(Round4Base):
    def drawing(self, revision='26.5.0', **flags):
        rows, app, entries = self.build(BUILT, revision, **flags)
        self.assertEqual(rows['D04a']['status'], 'ok', rows['D04a'])
        return rows, app, [e for e in entries if e['recipe'] == 'D05a']

    # D05a's selections as the builder made them on origin/main (1c282ba, before the drawings package changed the plan code), recorded by running it:
    # every Select4 and AddDimension2 of the drawing, in order, and the log line of each dimension (view, edge kinds, measured value).
    D05A_SELECTIONS = [['Select4', 'Line', False, 0], ['AddDimension2', 0.04, 0.0, 0.0], ['Select4', 'Line', False, 0], ['AddDimension2', 0.04, -0.005, 0.0], ['Select4', 'Line', False, 0], ['AddDimension2', 0.005, -0.005, 0.0], ['Select4', 'Line', False, 0], ['AddDimension2', 0.005, -0.03, 0.0], ['Select4', 'Line', False, 0], ['AddDimension2', 0.0, -0.03, 0.0], ['Select4', 'Line', False, 0], ['AddDimension2', 0.0, 0.0, 0.0], ['Select4', 'Edge', False, 0], ['AddDimension2', 0.112, 0.177, 0.0], ['Select4', 'Edge', False, 0], ['AddDimension2', 0.124, 0.18899999999999997, 0.0], ['Select4', 'Edge', False, 0], ['AddDimension2', 0.136, 0.20099999999999998, 0.0], ['Select4', 'Edge', False, 0], ['Select4', 'Edge', True, 0], ['AddDimension2', 0.14800000000000002, 0.153, 0.0]]
    D05A_DIMENSIONS = ['drawing dimension 40: base view Drawing View1, line, entity coordinates were model coordinates, measured 40.000000 mm', 'drawing dimension 30: base view Drawing View1, line, entity coordinates were model coordinates, measured 30.000000 mm', 'drawing dimension 5: base view Drawing View1, line, entity coordinates were model coordinates, measured 5.000000 mm', 'drawing dimension 25: vertical view Drawing View2, line + circle, entity coordinates were model coordinates, measured 25.000000 mm']

    def test_d05a_makes_exactly_the_selections_it_made_before_and_whatever_circleparams_axis_solidworks_reports(self):
        # CircleParams[3:6] (the circle's axis) has never been checked in the field: D05a's hole-center dimension (25) must not depend on it. The new
        # plan forms (a diameter, edge-on circles) run only after D05a's own plan finds nothing, and an axis that is zero or not a unit vector is unknown.
        for flags in ({}, {'circle_axis_mode': 'zero'}, {'circle_axis_mode': 'scaled'}, {'circle_axis_mode': 'view'},
                      {'circle_axis_mode': 'view', 'view_space_entities': True}, {'circle_axis_mode': 'zero', 'view_space_entities': True}):
            with self.subTest(flags=flags):
                rows, app, entries = self.drawing(**flags)
                self.assertEqual(rows['D05a']['status'], 'ok', rows['D05a'])
                self.assertEqual(rows['D05a']['mitigations'].keys() & {'drawing-dimension-circle-diameter', 'drawing-dimension-edge-on-circles'}, set())
                self.assertEqual([list(c) for c in app.calls if c[0] in ('Select4', 'SelectEntity', 'AddDimension2')], self.D05A_SELECTIONS)
                self.assertEqual([e['Err.Description'] for e in entries if 'drawing dimension' in e['Err.Description']],
                                 [l if not flags.get('view_space_entities') else l.replace('model coordinates', 'view coordinates') for l in self.D05A_DIMENSIONS])

    def test_the_drawing_builds_with_the_documented_call_sequence(self):
        rows, app, entries = self.drawing()
        row = rows['D05a']
        self.assertEqual(row['status'], 'ok', row)
        self.assertEqual(row['files'], ['D05a.slddrw', 'D05a.dxf'])
        self.assertEqual(row['mitigations'], {})
        self.assertIn('D05a.slddrw', self.files)
        self.assertIn('D05a.dxf', self.files)
        names = [c[0] for c in app.calls]
        start = names.index('OpenDoc6', names.index('SaveAs', names.index('SaveAs') + 1))
        order = ('OpenDoc6', 'NewDocument', 'SetScale', 'CreateDrawViewFromModelView3', 'SelectByID2', 'CreateUnfoldedViewAt3',
                 'SelectByID2', 'CreateUnfoldedViewAt3', 'GetVisibleEntities2', 'ActivateView', 'AddDimension2')
        position = start
        for member in order:
            position = names.index(member, position) + 1
        # The model is opened (part, silent) before the drawing is created.
        self.assertEqual(app.calls[start][1:], ('D04a.sldprt', 1, 1, ''))
        self.assertLess(start, names.index('NewDocument', start))
        self.assertIn(('SetScale', 1.0, 1.0, False, False), app.calls)
        self.assertIn(('CreateDrawViewFromModelView3', 'D04a.sldprt', '*Top', 0.08, 0.15, 0.0), app.calls)
        self.assertEqual([c[1:3] for c in self.calls(app, 'SelectByID2')], [('Drawing View1', 'DRAWINGVIEW')] * 2)
        self.assertEqual([c[1:] for c in self.calls(app, 'CreateUnfoldedViewAt3')],
                         [(0.08, 0.09, 0.0, False), (0.16, 0.15, 0.0, False)])
        # SetScale before any view; the views before the dimensions; both saves after the last dimension.
        drawing_calls = names[start:]
        self.assertLess(drawing_calls.index('SetScale'), drawing_calls.index('CreateDrawViewFromModelView3'))
        self.assertLess(len(drawing_calls) - 1 - drawing_calls[::-1].index('AddDimension2'), drawing_calls.index('SaveAs'))
        self.assertEqual([c[1] for c in app.calls[start:] if c[0] == 'SaveAs'], ['D05a.slddrw', 'D05a.dxf'])
        for owner, member, args, access in app.dispatch_calls:
            if access == 'method':
                validate_call(owner, member, args)

    def test_each_dimension_is_on_the_edges_its_points_project_to(self):
        rows, app, entries = self.drawing()
        self.assertEqual(rows['D05a']['status'], 'ok', rows['D05a'])
        views = app.currentdoc.views
        self.assertEqual([v.orientation for v in views[1:]], ['*Top', '*Front', '*Right'])
        by_view = {v.orientation: [round(d.value_m * 1000, 6) for d in v.dimensions] for v in views}
        # 40, 30 and 5 are lengths of the L's own edges in the Top view; 25 is a line and the hole circle in the Front view.
        self.assertEqual(by_view['*Top'], [40.0, 30.0, 5.0])
        self.assertEqual(by_view['*Front'], [25.0])
        self.assertEqual(by_view['*Right'], [])
        selected = [c for c in app.calls if c[0] == 'Select4' and c[1] == 'Edge']
        self.assertGreaterEqual(len(selected), 5)
        log = [e['Err.Description'] for e in entries if e['step'] == 'option']
        self.assertIn('drawing dimension 25: vertical view Drawing View2, line + circle, entity coordinates were model coordinates, '
                      'measured 25.000000 mm', log)
        self.assertIn('drawing read-back: Drawing View1 40 mm, Drawing View1 30 mm, Drawing View1 5 mm, Drawing View2 25 mm', log)

    def test_the_dxf_is_r2000_checked_and_the_preference_is_restored(self):
        rows, app, entries = self.drawing()
        self.assertEqual(app.dxf_version_at_save, 3)
        sets = [c for c in app.calls if c[0] == 'SetUserPreferenceIntegerValue' and c[1] == 0]
        self.assertEqual([c[2] for c in sets], [3, 7])
        self.assertEqual(app.preferences[0], 7)
        log = next(e['Err.Description'] for e in entries if 'drawing DXF' in e['Err.Description'])
        self.assertIn('D05a.dxf, 23 bytes, DXF version R2000 (3), previous setting 7 restored', log)
        self.assertIn('left at the user defaults', log)

    def test_properties_are_blanked_before_the_drawing_is_saved(self):
        rows, app, entries = self.drawing()
        names = [c[0] for c in app.calls]
        last_save = len(names) - 1 - names[::-1].index('SaveAs') - 1
        first = names.index('NewDocument', names.index('SaveAs', names.index('SaveAs') + 1))
        window = [c for c in app.calls[first:last_save + 1]]
        self.assertEqual([c[1:] for c in window if c[0] == 'SummaryInfo'], [(2, 'Fixture Builder'), (3, ''), (4, ''), (5, 'Fixture Builder')])   # the neutral name in author and saved-by (2026.11.25.3)

    def test_the_first_angle_projection_and_view_space_entities_both_work(self):
        for flags, space in ((dict(first_angle=True), 'model'), (dict(view_space_entities=True), 'view'),
                             (dict(first_angle=True, view_space_entities=True), 'view')):
            with self.subTest(flags=flags):
                rows, app, entries = self.drawing(**flags)
                self.assertEqual(rows['D05a']['status'], 'ok', rows['D05a'])
                views = app.currentdoc.views
                self.assertEqual(views[2].orientation, '*Back' if flags.get('first_angle') else '*Front')
                self.assertEqual(views[3].orientation, '*Left' if flags.get('first_angle') else '*Right')
                log = ' '.join(e['Err.Description'] for e in entries)
                self.assertIn('entity coordinates were %s coordinates' % space, log)
                self.assertEqual([round(d.value_m * 1000, 6) for v in views for d in v.dimensions], [40.0, 30.0, 5.0, 25.0])

    def test_the_drawing_is_built_on_every_revision_from_the_2018_floor(self):
        for revision in ('26.5.0', '32.4.0', '34.4.0'):
            with self.subTest(revision=revision):
                rows, app, entries = self.drawing(revision)
                self.assertEqual(rows['D05a']['status'], 'ok', rows['D05a'])


class DrawingFailureTests(Round4Base):
    def failed(self, text, files=True, revision='26.5.0', setup=None, **flags):
        rows, app, entries = self.build(BUILT, revision, setup=setup, **flags)
        self.assertEqual(rows['D04a']['status'], 'ok', rows['D04a'])
        row = rows['D05a']
        self.assertEqual(row['status'], 'failed', row)
        self.assertRegex(row['error'], text)
        self.assertEqual(row['files'], [])
        # A failed drawing leaves no drawing and no DXF behind; the model it was built from stays.
        self.assertNotIn('D05a.slddrw', self.files)
        self.assertNotIn('D05a.dxf', self.files)
        self.assertIn('D04a.sldprt', self.files)
        return row, app, entries

    def test_a_dimension_that_measures_differently_fails_with_both_numbers(self):
        row, app, entries = self.failed(r'measured 22\.000000 mm, not 25 mm: dimension 4 view=Drawing View2 edges=\[.line., .circle.\]',
                                        circle_tangent=True)
        self.assertEqual(len(app.currentdoc.views[2].dimensions), 1)

    def test_every_dimension_value_is_checked_not_only_the_last(self):
        self.failed(r'measured 40\.001000 mm, not 40 mm', dimension_value_offset=1e-6)

    def test_an_extra_dimension_in_the_drawing_fails_the_read_back(self):
        self.failed(r"the drawing holds the dimensions \[5\.0, 25\.0, 30\.0, 40\.0, 123\.0\] mm, not the recipe's \[5\.0, 25\.0, 30\.0, 40\.0\] mm",
                    extra_drawing_dimension=True)

    def test_adddimension2_returning_nothing_names_its_inputs(self):
        self.failed(r"AddDimension2 returned no dimension: dimension 1 view=Drawing View1 edges=\['line'\] text\(m\)=0\.112,0\.177 expected\(mm\)=40$",
                    dimension_returns_nothing=True)

    def test_a_view_without_visible_entities_fails_naming_the_view(self):
        self.failed(r'Drawing View1: GetVisibleEntities2 returned no edges', no_visible_entities=True)

    def test_entities_that_fit_the_model_in_neither_space_fail_naming_both(self):
        def setup(app):
            original = sw.DrawingView.visible_edges
            def shifted(view):
                edges = original(view)
                for edge in edges:
                    edge.vertices = [sw.Vertex(app, tuple(c + 7.0 for c in v.point)) for v in edge.vertices]
                    edge.point = edge.vertices[0].point
                return edges
            sw.DrawingView.visible_edges = shifted
            self.addCleanup(setattr, sw.DrawingView, 'visible_edges', original)
        self.failed(r'Drawing View1: the visible edge points lie outside the model box \[\[0, 0, 0\], \[40, 30, 30\]\] mm as model '
                    r'coordinates and as view coordinates', setup=setup)

    def test_a_missing_or_empty_dxf_fails_and_removes_the_drawing(self):
        for flag in ('dxf_missing', 'dxf_empty'):
            with self.subTest(flag=flag):
                self.failed(r'D05a: DXF file check: the DXF export wrote no data to D05a\.dxf', **{flag: True})

    def test_the_dxf_version_is_restored_when_the_export_fails(self):
        original = sw.Extension.SaveAs
        def save_as(extension, path, version, options, export, errors, warnings):
            if str(path).endswith('.dxf'):
                errors.value = 5
                return False
            return original(extension, path, version, options, export, errors, warnings)
        with patch.object(sw.Extension, 'SaveAs', save_as):
            row, app, entries = self.failed(r'D05a: save SaveAs: SolidWorks SaveAs error 5')
        self.assertEqual(app.preferences[0], 7)
        self.assertEqual([c[2] for c in app.calls if c[0] == 'SetUserPreferenceIntegerValue' and c[1] == 0], [3, 7])

    def test_a_view_that_is_not_1_to_1_is_set_explicitly_and_logged(self):
        rows, app, entries = self.build(BUILT, '26.5.0', view_scale_wrong=True)
        self.assertEqual(rows['D05a']['status'], 'ok', rows['D05a'])
        self.assertEqual(rows['D05a']['mitigations']['drawing-view-scale-explicit'],
                         {'count': 3, 'primary_failed': 3, 'fallback_ok': 3})
        self.assertTrue(all(v.ScaleDecimal == 1.0 for v in app.currentdoc.views))

    def test_a_view_scale_that_cannot_be_set_fails(self):
        self.failed(r'the base view scale is 0\.5, not 1:1, after setting it: model=D04a\.sldprt view=\*Top at\(m\)=0\.08,0\.15,0',
                    view_scale_wrong=True, view_scale_stuck=True)

    def test_when_select4_fails_the_view_selects_the_entity(self):
        rows, app, entries = self.build(BUILT, '26.5.0', select4_fails_for_views=True)
        self.assertEqual(rows['D05a']['status'], 'ok', rows['D05a'])
        self.assertEqual(rows['D05a']['mitigations']['drawing-select-entity-via-view'],
                         {'count': 5, 'primary_failed': 5, 'fallback_ok': 5})
        self.assertEqual(len(self.calls(app, 'SelectEntity')), 5)

    def test_when_the_model_was_not_built_the_drawing_is_not_scripted(self):
        original = sw.Document.EditRebuild3
        def rebuild(document):
            return False if self.scope['current_identity'] == 'D04a' else original(document)
        with patch.object(sw.Document, 'EditRebuild3', rebuild):
            rows, app, entries = self.build(BUILT)
        self.assertEqual(rows['D04a']['status'], 'failed')
        self.assertEqual(rows['D05a']['status'], 'not_scripted')
        self.assertEqual(rows['D05a']['error'], 'drawing: the model D04a was not built successfully')
        self.assertEqual(rows['D05a']['files'], [])
        self.assertNotIn(('OpenDoc6', 'D04a.sldprt', 1, 1, ''), app.calls)

    def test_a_model_that_cannot_be_opened_fails(self):
        def setup(app):
            original = sw.Application.OpenDoc6
            def refuse(self, path, typ, options, config, errors, warnings):
                if Path(path).name == 'D04a.sldprt' and typ == 1 and options == 1 and getattr(self, 'allow_open', False):
                    errors.value = 2
                    return None
                return original(self, path, typ, options, config, errors, warnings)
            sw.Application.OpenDoc6 = refuse
            self.addCleanup(setattr, sw.Application, 'OpenDoc6', original)
            app.allow_open = True
        self.failed(r'SolidWorks OpenDoc6 error 2 opening the drawing model', setup=setup)


class PreflightTests(Round4Base):
    def drawing(self, **changes):
        design = next(d for d in self.designs if d['id'] == 'D05a')
        op = dict(design['ops'][0], **changes)
        return dict(design, ops=[op])

    def test_precise_reasons_when_the_recipe_asks_for_something_else(self):
        dimensions = self.drawing()['ops'][0]['dimensions']
        cases = (
            (dict(model='D99z'), "the model 'D99z' is not a scripted recipe"),
            (dict(model='S02i'), "the model 'S02i' is not a scripted recipe"),
            (dict(template='custom'), 'only the default drawing template'),
            (dict(title_block='none'), 'only the default drawing template'),
            (dict(views=[{'type': 'base', 'orientation': 'show_L', 'scale': '1:2'}]), 'only a base view that shows the L at 1:1'),
            (dict(dims=False), 'asks for dimensions and lists none'),
            (dict(dimensions=[]), 'asks for dimensions and lists none'),
            (dict(dimensions=[dict(dimensions[0], type='angular')]), 'only linear dimensions'),
            (dict(dimensions=[dict(dimensions[0], value=0)]), 'only linear dimensions'),
            (dict(dimensions=[dict(dimensions[0], between=[[0, 0, 0]])]), 'only linear dimensions'),
            (dict(dimensions=[dict(dimensions[0], between=[[0, 0, 0], [99, 0, 0]])]), 'is outside the model box'),
            (dict(export={'format': 'DWG'}), "only DXF is implemented, got 'DWG'"),
        )
        for changes, text in cases:
            with self.subTest(text=text, changes=sorted(changes)), self.assertRaisesRegex(self.scope['NotScripted'], text):
                self.scope['preflight'](self.drawing(**changes))
        self.scope['preflight'](self.drawing())

    def test_the_model_needs_a_complete_box(self):
        design = self.drawing()
        model = next(d for d in self.scope['DESIGNS'] if d['id'] == 'D04a')
        saved = model['expect']
        model['expect'] = dict(saved, bbox=[[0, 0, 0], [40, None, 30]])
        try:
            with self.assertRaisesRegex(self.scope['NotScripted'], 'has no complete bounding box'):
                self.scope['preflight'](design)
        finally:
            model['expect'] = saved


class GeometryHelperTests(Round4Base):
    @staticmethod
    def line(a, b):
        return dict(kind='line', entity=object(), flat=[a, b])

    @staticmethod
    def circle(c):
        return dict(kind='circle', entity=object(), flat=[c])

    def test_a_line_between_the_two_points_is_dimensioned_alone(self):
        side = self.line((0, 0), (0.04, 0))
        plan = self.scope['dimension_plan']([self.line((0, 0), (0, 0.03)), side], (0.04, 0), (0, 0))
        self.assertEqual(plan, [side])

    def test_two_references_are_a_perpendicular_line_and_a_circle_centre(self):
        wall, hole = self.line((0, 0), (0, 0.03)), self.circle((0.025, 0.015))
        floor = self.line((0, 0), (0.04, 0))
        plan = self.scope['dimension_plan']([floor, wall, hole], (0, 0.015), (0.025, 0.015))
        self.assertEqual(plan, [wall, hole])
        # A line parallel to the measuring direction is no reference for a point on it.
        self.assertIsNone(self.scope['dimension_plan']([floor, wall], (0, 0.015), (0.025, 0.015)))
        self.assertIsNone(self.scope['dimension_plan']([wall, hole], (0.01, 0.015), (0.025, 0.015)))

    def test_one_edge_cannot_be_both_references_and_coincident_points_are_an_error(self):
        wall = self.line((0, 0), (0, 0.03))
        self.assertIsNone(self.scope['dimension_plan']([wall], (0, 0.01), (0, 0.02)))
        with self.assertRaisesRegex(RuntimeError, 'coincide'):
            self.scope['dimension_plan']([wall], (0, 0.01), (0, 0.01))

    def test_the_view_axis_comes_from_the_z_column_and_row_of_the_rotation(self):
        axis = self.scope['drawing_axis']
        for name, expected in (('*Front', 2), ('*Back', 2), ('*Top', 1), ('*Right', 0), ('*Left', 0)):
            columns = sw.VIEW_COLUMNS[name]
            matrix = tuple(float(columns[j][i]) for i in range(3) for j in range(3)) + (0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0)
            self.assertEqual(axis(matrix), expected, name)
        # Round 8: a tilt about the view axis is no longer accepted (only signed axis permutations are).
        tilted = (math.cos(.5), math.sin(.5), 0.0, -math.sin(.5), math.cos(.5), 0.0, 0.0, 0.0, 1.0, 0, 0, 0, 1.0, 0, 0, 0)
        with self.assertRaisesRegex(RuntimeError, 'not an axis-aligned view'):
            axis(tilted)
        oblique = (1.0, 0, 0, 0, math.cos(.5), -math.sin(.5), 0, math.sin(.5), math.cos(.5), 0, 0, 0, 1.0, 0, 0, 0)
        with self.assertRaisesRegex(RuntimeError, 'not an axis-aligned view'):
            axis(oblique)
        with self.assertRaisesRegex(RuntimeError, 'is not a rotation'):
            axis((2.0,) * 16)

    def test_view_coordinates_are_converted_back_to_model_coordinates(self):
        columns = sw.VIEW_COLUMNS['*Top']
        matrix = tuple(float(columns[j][i]) for i in range(3) for j in range(3)) + sw.VIEW_ORIGIN_OFFSET + (1.0, 0.0, 0.0, 0.0)
        point = (0.01, 0.02, 0.03)
        view = tuple(sum(point[i] * matrix[3 * i + j] for i in range(3)) + matrix[9 + j] for j in range(3))
        for got, want in zip(self.scope['view_to_model'](matrix, view), point):
            self.assertAlmostEqual(got, want)
        self.assertEqual(self.scope['flat']((1, 2, 3), 1), (1, 3))


class SignatureAndSourceTests(Round4Base):
    def test_every_new_call_has_a_signature_and_the_audit_names_it(self):
        audit = AUDIT.read_text(encoding='utf-8')
        self.assertIn('## Round 7', audit)
        section = audit.split('## Round 7', 1)[1]
        for interface, members in NEW_MEMBERS.items():
            for member in members:
                with self.subTest(member=interface + '.' + member):
                    self.assertIn(member, METHODS[interface])
                    self.assertIn(member, section)
        for interface, members in NEW_PROPERTIES.items():
            for member in members:
                with self.subTest(member=interface + '.' + member):
                    self.assertIn(member, PROPERTIES[interface])
                    self.assertIn(member, section)
        for text in ('25.5.0', '32.1.0', 'swFmCrossBreak', 'IHemFeatureData', 'swDxfFormat_R2018', 'drawing-view-scale-explicit',
                     'drawing-select-entity-via-view', 'What the volunteer'):
            self.assertIn(text, section)

    def test_signatures_match_the_interop_argument_counts(self):
        counts = {('IDrawingDoc', 'CreateDrawViewFromModelView3'): 5, ('IDrawingDoc', 'CreateUnfoldedViewAt3'): 4,
                  ('ISheet', 'SetScale'): 4, ('IView', 'GetVisibleEntities2'): 2, ('IView', 'SelectEntity'): 2,
                  ('IModelDocExtension', 'SelectByID2'): 9}
        for (interface, member), count in counts.items():
            self.assertEqual(len(METHODS[interface][member]), count, member)
        self.assertEqual(METHODS['IModelDocExtension']['SelectByID2'], 'SSDDDBIOI')

    def test_the_mock_rejects_calls_outside_the_signatures(self):
        app = sw.Application('26.5.0')
        with self.assertRaises(ValueError):
            app.record('SetUserPreferenceIntegerValue', 0, 8)  # swDxfFormat_R2018 does not exist in SolidWorks 2017
        app.record('SetUserPreferenceIntegerValue', 0, 3)
        with self.assertRaises(ValueError):
            app.record('GetVisibleEntities2', None, 9)
        with self.assertRaises(AssertionError):
            validate_call('IView', 'GetVisibleEntities2', (None,))
        with self.assertRaises(TypeError):
            validate_call('ISheet', 'SetScale', (1, 1, 'no', False))

    def test_the_new_receivers_are_checked_in_the_macro(self):
        macro = self.artifacts['builders/dist/solidworks/FixtureBuilder.bas']
        lint_vba(macro)
        checked = validate_vba_dispatch(macro)
        for interface, members in NEW_MEMBERS.items():
            for member in members:
                self.assertIn((interface, member), checked)


class MacroTests(Round4Base):
    def setUp(self):
        super().setUp()
        self.macro = self.artifacts['builders/dist/solidworks/FixtureBuilder.bas']
        self.python = self.artifacts['builders/dist/solidworks/build_solidworks.py']

    def procedure(self, name):
        return re.search(r'Private (?:Sub|Function) %s\(.*?\nEnd (?:Sub|Function)' % name, self.macro, re.S)[0]

    def test_the_macro_builds_the_same_drawing_in_the_same_order(self):
        build = self.procedure('BuildDrawing')
        order = ('SetScale(1#, 1#, False, False)', 'DrawingView(', '"*Top"', 'ViewDrop(', 'DrawingEdges(', 'DimensionPlan(',
                 'AddDrawingDimension(', 'DrawingReadBack(expected)')
        positions = [build.index(text) for text in order]
        self.assertEqual(positions, sorted(positions))
        view = self.procedure('DrawingView')
        self.assertLess(view.index('SelectByID2('), view.index('CreateUnfoldedViewAt3('))
        self.assertIn('"DRAWINGVIEW"', view)
        add = self.procedure('AddDrawingDimension')
        for text in ('ActivateView(', 'AddDimension2(', 'GetDimension2(0)', 'SelectEntity(', 'drawing-select-entity-via-view'):
            self.assertIn(text, add)
        run = self.procedure('AttemptDesign')
        self.assertLess(run.index('OpenDoc6('), run.index('NewFromTemplate(template)'))
        self.assertLess(run.index('SaveFile fs.BuildPath(folder, native)'), run.index('ExportDrawing'))
        self.assertIn('".slddrw"', run)
        self.assertIn('".dxf"', run)
        export = self.procedure('ExportDrawing')
        self.assertLess(export.index('SetUserPreferenceIntegerValue swDxfVersion, previous'), export.index('Err.Raise failureNumber'))

    def test_the_macro_and_python_share_the_constants_and_the_error_text(self):
        for text in ('Private Const swDxfFormat_R2000 As Long = 3', 'Private Const swDxfVersion As Long = 0',
                     'Private Const swViewEntityType_Edge As Long = 1', 'Private Const swDocPART As Long = 1'):
            self.assertIn(text, self.macro)
        for text in ('The drawing is missing the dimension', 'The drawing holds more dimensions than the recipe',
                     'The DXF export wrote an empty file', 'GetVisibleEntities2 returned no edges',
                     'the visible edge points lie outside the model box as model coordinates and as view coordinates',
                     'The views look along the wrong axes', 'AddDimension2 returned no dimension: ',
                     'The drawing dimension measured '):
            self.assertIn(text, self.macro)
        for text in ('the drawing holds the dimensions', 'the DXF export wrote no data', 'AddDimension2 returned no dimension: ',
                     'the drawing dimension measured', 'GetVisibleEntities2 returned no edges'):
            self.assertIn(text, self.python)

    def test_the_macro_calls_for_the_four_dimensions(self):
        build = re.search(r'BuildDrawing "D04a", Array\(.*', self.macro)[0]
        self.assertIn('Array(40.0#, Array(0.0#, 0.0#, 0.0#), Array(0.04#, 0.0#, 0.0#))', build)
        self.assertIn('Array(30.0#, Array(0.0#, 0.0#, 0.0#), Array(0.0#, 0.0#, 0.03#))', build)
        self.assertIn('Array(5.0#, Array(0.04#, 0.0#, 0.0#), Array(0.04#, 0.0#, 0.005#))', build)
        self.assertIn('Array(25.0#, Array(0.0#, 0.015#, 0.005#), Array(0.025#, 0.015#, 0.005#))', build)
        self.assertIn('Array(0.0#, 0.0#, 0.0#), Array(0.04#, 0.03#, 0.03#)', build)

    def test_the_macro_gives_drawings_their_own_files_and_dependency(self):
        for text in ('Private Function IsDrawing(', 'Private Function DrawingModel(', 'Case %d: DrawingModel = "D04a"'
                     % [d['id'] for d in self.designs].index('D05a'), 'MissingDependency = "drawing: the model D04a was not built successfully"'):
            self.assertIn(text, self.macro)
        run = self.procedure('RunDesign')
        self.assertIn('identity & ".slddrw"', run)
        self.assertIn('identity & ".dxf"', run)


VERSION = BUILDER_VERSION
FOLDER = 'FixtureBuilder-SolidWorks-' + VERSION
DOCS = Path(__file__).resolve().parents[1] / 'docs' / 'solidworks.md'


class OutputFolderTests(Round4Base):
    """Our rule: the macro picks its own NEW folder, FixtureBuilder-SolidWorks-<version>, then -2, -3 ...
    A folder is never deleted or reused."""

    def run_once(self, output, revision='34.4.0'):
        self.scope['DESIGNS'] = [d for d in self.designs if d['id'] == 'P02a']
        app = sw.Application(revision)
        sw.prepare_topology(self.scope, app)
        return self.scope['run'](app, output)

    def test_a_fresh_parent_gets_the_version_named_folder_and_a_zip_named_after_it(self):
        with tempfile.TemporaryDirectory(dir=os.environ['TMPDIR']) as output:
            rows = self.run_once(output)
            self.assertEqual(sorted(p.name for p in Path(output).iterdir()), [FOLDER, FOLDER + '.zip'])
            with zipfile.ZipFile(Path(output) / (FOLDER + '.zip')) as bundle:
                self.assertTrue(all(n.startswith(FOLDER + '/') for n in bundle.namelist()))
            first = json.loads((Path(output) / FOLDER / 'FixtureBuilder.log').read_text().splitlines()[0])
        self.assertEqual(rows[0]['status'], 'ok', rows[0])
        self.assertEqual(first['step'], 'setup')
        self.assertIn('SolidWorks revision 34.4.0; output folder ', first['Err.Description'])
        # The setup line now closes with the personal-path check (2026.11.25.3), after the folder it names.
        self.assertTrue(first['Err.Description'].endswith(FOLDER + '; personal-path check: passed'))

    def test_earlier_runs_are_kept_and_the_next_free_number_is_used(self):
        with tempfile.TemporaryDirectory(dir=os.environ['TMPDIR']) as output:
            before = {}
            for expected in (FOLDER, FOLDER + '-2', FOLDER + '-3'):
                self.run_once(output)
                names = sorted(p.name for p in Path(output).iterdir() if p.is_dir())
                self.assertIn(expected, names)
                for name, listing in before.items():
                    # Nothing from an earlier run was deleted, changed or reused.
                    self.assertEqual(listing, sorted(q.name for q in (Path(output) / name).iterdir()))
                before = {n: sorted(q.name for q in (Path(output) / n).iterdir()) for n in names}
            self.assertEqual(names, [FOLDER, FOLDER + '-2', FOLDER + '-3'])
            self.assertEqual(sorted(p.name for p in Path(output).glob('*.zip')), sorted(n + '.zip' for n in names))
            for name in names:
                log = (Path(output) / name / 'FixtureBuilder.log').read_text().splitlines()
                self.assertTrue(json.loads(log[0])['Err.Description'].endswith(name + '; personal-path check: passed'))

    def test_an_existing_folder_with_the_users_files_is_not_touched(self):
        with tempfile.TemporaryDirectory(dir=os.environ['TMPDIR']) as output:
            taken = Path(output) / FOLDER
            taken.mkdir()
            (taken / 'keep.txt').write_text('mine')
            self.run_once(output)
            self.assertEqual(sorted(p.name for p in taken.iterdir()), ['keep.txt'])
            self.assertEqual((taken / 'keep.txt').read_text(), 'mine')
            self.assertTrue((Path(output) / (FOLDER + '-2') / 'results.json').exists())

    def test_the_helper_never_returns_an_existing_folder(self):
        with tempfile.TemporaryDirectory(dir=os.environ['TMPDIR']) as output:
            made = [self.scope['new_output_folder'](output).name for _ in range(3)]
        self.assertEqual(made, [FOLDER, FOLDER + '-2', FOLDER + '-3'])

    def test_the_macro_picks_a_new_folder_and_never_refuses_or_deletes(self):
        macro = self.artifacts['builders/dist/solidworks/FixtureBuilder.bas']
        for text in ('root = "FixtureBuilder-SolidWorks-" & BUILDER_VERSION', 'Do While fs.FolderExists(folder) Or fs.FileExists(folder & ".zip")',
                     'root = "FixtureBuilder-SolidWorks-" & BUILDER_VERSION & PartSuffix() & "-" & CStr(attempt)',
                     '"SolidWorks revision " & revision & "; output folder " & folder'):
            self.assertIn(text, macro)
        self.assertNotIn('Output folder already exists', macro)
        self.assertNotIn('DeleteFolder', macro)
        self.assertNotIn('"SolidWorks-" & version', macro)

    def test_the_volunteer_page_no_longer_asks_for_a_fresh_folder(self):
        text = DOCS.read_text()
        self.assertNotIn('Always choose a fresh location', text)
        self.assertNotIn('new folder of your choice', text)
        self.assertIn('FixtureBuilder-SolidWorks-<version>', text)
        self.assertIn('-2', text)


class BaseFlangeSideTests(Round4Base):
    """Round 7 field: the feature-data base flange built on the wrong side whatever ReverseThickness said."""

    def flange_rows(self, mode, **flags):
        return self.build(('S01a',), '34.4.0', baseflange_nothing_calls=99, featuredata_side=mode, **flags)

    def test_the_reverse_direction_member_is_tried_after_the_thickness_flag_fails(self):
        rows, app, entries = self.flange_rows('direction')
        row = rows['S01a']
        self.assertEqual(row['status'], 'ok', row)
        created = [dict(c[2]) for c in app.calls if c[0] == 'CreateFeature']
        self.assertEqual([c.get('ReverseThickness') for c in created], [False, True, False])
        self.assertEqual([c.get('ReverseDirection') for c in created], [None, None, True])
        self.assertEqual(self.calls(app, 'EditUndo2'), [('EditUndo2', 1)] * 2)
        self.assertEqual(row['mitigations']['baseflange-thicken-reverse'], {'count': 1, 'primary_failed': 1, 'fallback_ok': 0})
        self.assertEqual(row['mitigations']['baseflange-reverse-direction'], {'count': 1, 'primary_failed': 1, 'fallback_ok': 1})
        self.assertNotIn('baseflange-modify-reverse', row['mitigations'])

    def test_a_flag_that_only_works_after_the_feature_is_built_is_toggled_with_modifydefinition(self):
        for mode, modifies in (('modify_thickness', 1), ('modify_direction', 3)):
            with self.subTest(mode=mode):
                rows, app, entries = self.flange_rows(mode)
                row = rows['S01a']
                self.assertEqual(row['status'], 'ok', row)
                self.assertEqual(row['mitigations']['baseflange-modify-reverse'], {'count': 1, 'primary_failed': 1, 'fallback_ok': 1})
                names = [c[0] for c in app.calls]
                self.assertLess(names.index('GetDefinition'), names.index('ModifyDefinition'))
                self.assertEqual(len([c for c in app.calls if c[0] == 'ModifyDefinition']), modifies)
                self.assertEqual(self.calls(app, 'EditUndo2'), [('EditUndo2', 1)] * 3)

    def test_a_base_flange_that_stays_on_the_wrong_side_fails_and_is_never_accepted(self):
        rows, app, entries = self.flange_rows('ignore')
        row = rows['S01a']
        self.assertEqual(row['status'], 'failed')
        self.assertEqual(row['files'], [])
        for text in ('stays on the wrong side of its sketch', 'ModifyDefinition toggle of each',
                     'ReverseThickness True -> False', 'ReverseDirection False -> True'):
            self.assertIn(text, row['error'])
        self.assertEqual(row['mitigations']['baseflange-modify-reverse'], {'count': 1, 'primary_failed': 1, 'fallback_ok': 0})
        self.assertNotIn('S01a.sldprt', self.files)

    def test_the_insert_route_keeps_its_two_step_retry_and_never_uses_the_new_members(self):
        rows, app, entries = self.build(('S01a',), '34.4.0', thicken_wrong_first=True)
        self.assertEqual(rows['S01a']['status'], 'ok')
        self.assertNotIn('baseflange-reverse-direction', rows['S01a']['mitigations'])
        self.assertNotIn('ModifyDefinition', [c[0] for c in app.calls])

    def test_the_macro_has_the_same_steps(self):
        macro = self.artifacts['builders/dist/solidworks/FixtureBuilder.bas']
        for text in ('RecordMitigation "baseflange-thicken-reverse", True, True', 'RecordMitigation "baseflange-reverse-direction", True, True',
                     'RecordMitigation "baseflange-modify-reverse", True, True', 'baseData.ReverseDirection = reverseSide',
                     'baseFlangeData.ReverseDirection = Not before', 'baseFlangeData.ReverseThickness = Not before',
                     'flange.ModifyDefinition(baseFlangeData, doc, Nothing)', 'baseFlangeData.AccessSelections(doc, Nothing)',
                     'baseFlangeData.ReleaseSelectionAccess', 'FindFeature("SMBaseFlange")', 'stays on the wrong side of its sketch'):
            self.assertIn(text, macro)
        self.assertIn('Private Function BaseFlangeSide(', macro)
        python = self.artifacts['builders/dist/solidworks/build_solidworks.py']
        for text in ('baseflange-modify-reverse', 'baseflange-reverse-direction', "find_feature(doc, 'SMBaseFlange')", 'ModifyDefinition(data, doc, None)'):
            self.assertIn(text, python)


class TangentCentreTests(Round4Base):
    def test_the_field_boxes_judge_by_the_centre(self):
        side = self.scope['tangent_side']
        # revision 34.4.0: alignment 1 gave -0.4401..5.4401 mm along the normal, alignment 0 -5.44..0.44 mm; radius 2.5 mm.
        outside_box = (0, 0, .01 - .0004401, 0, 0, .01 + .0054401)
        inside_box = (0, 0, .01 - .00544, 0, 0, .01 + .00044)
        for box, wanted_outside, expected in ((outside_box, True, True), (outside_box, False, False),
                                              (inside_box, False, True), (inside_box, True, False)):
            ok, text = side(box, (0, 0, 1), (0.0, 0.0, .01), wanted_outside, .0025)
            self.assertEqual(ok, expected, text)
        ok, text = side(outside_box, (0, 0, 1), (0.0, 0.0, .01), True, .0025)
        for part in ('-0.4401..5.4401 mm', 'center 2.5000 mm', 'cylinder radius 2.5000 mm', 'wanted outside'):
            self.assertIn(part, text)

    def test_the_tolerance_is_five_hundredths_of_a_millimetre(self):
        side = self.scope['tangent_side']
        wide = lambda centre: (0, 0, .01 + centre - .003, 0, 0, .01 + centre + .003)
        self.assertTrue(side(wide(.0025 + 4.9e-5), (0, 0, 1), (0.0, 0.0, .01), True, .0025)[0])
        self.assertFalse(side(wide(.0025 + 6e-5), (0, 0, 1), (0.0, 0.0, .01), True, .0025)[0])
        self.assertTrue(side(wide(-.0025 - 4.9e-5), (0, 0, 1), (0.0, 0.0, .01), False, .0025)[0])
        self.assertFalse(side(wide(-.0025 - 6e-5), (0, 0, 1), (0.0, 0.0, .01), False, .0025)[0])

    def test_a06b_inside_picks_alignment_zero_first_time_with_a_padded_box(self):
        rows, app, entries = self.build(('P01a', 'P16a', 'A06a', 'A06b'), '34.4.0')
        for design_id in ('A06a', 'A06b'):
            self.assertEqual(rows[design_id]['status'], 'ok', rows[design_id])
            self.assertNotIn('tangent-other-alignment', rows[design_id]['mitigations'])
        self.assertEqual([c[2] for c in self.calls(app, 'AddMate5')], [1, 0])
        sides = [e['Err.Description'] for e in entries if e['Err.Description'].startswith('tangent mate side check')]
        self.assertEqual(len(sides), 2)
        self.assertIn('alignment 1: component box along the plane normal +Z is -0.4400..5.4400 mm', sides[0])
        self.assertIn('center 2.5000 mm', sides[0])
        self.assertIn('alignment 0', sides[1])
        self.assertIn('center -2.5000 mm', sides[1])

    def test_the_macro_judges_by_the_centre_and_reads_the_radius(self):
        macro = self.artifacts['builders/dist/solidworks/FixtureBuilder.bas']
        for text in ('centre = (low + high) / 2', 'sideOk = Abs(centre - radius) <= SIDE_TOL', 'sideOk = Abs(centre + radius) <= SIDE_TOL',
                     'Private Function CylinderRadius(', 'CDbl(params(6))', 'tangentRadius = CylinderRadius(ComponentCylinderGeom("P16a"',
                     'tangentRadius, tangentOk)', 'tangent mate side check: '):
            self.assertIn(text, macro)


class ConfigurationSuppressionTests(Round4Base):
    STATES = ('P01a', 'P02a', 'A01a', 'A08a', 'A08b')

    def test_the_component_is_fetched_again_after_the_switch(self):
        rows, app, entries = self.build(self.STATES, '34.4.0', stale_components_after_add=True)
        for design_id in ('A08a', 'A08b'):
            self.assertEqual(rows[design_id]['status'], 'ok', rows[design_id])
            self.assertNotIn('configuration-suppress-rebuild', rows[design_id]['mitigations'])
        self.assertEqual(len(self.calls(app, 'GetComponentByName')), 2)
        names = [c[0] for c in app.calls]
        self.assertLess(names.index('GetComponentByName'), names.index('SetSuppression2'))
        logged = [e['Err.Description'] for e in entries if e['Err.Description'].startswith('configuration suppression')]
        self.assertIn("in configuration 'second' returned 2", logged[0])

    def test_a_rebuild_is_the_second_try_and_is_logged(self):
        rows, app, entries = self.build(self.STATES, '34.4.0', suppress_needs_rebuild=True)
        row = rows['A08a']
        self.assertEqual(row['status'], 'ok', row)
        self.assertEqual(row['mitigations']['configuration-suppress-rebuild'], {'count': 1, 'primary_failed': 1, 'fallback_ok': 1})
        names = [c[0] for c in app.calls]
        start = names.index('GetComponentByName')
        self.assertLess(names.index('SetSuppression2', start), names.index('EditRebuild3', start))
        text = next(e['Err.Description'] for e in entries if e['recipe'] == 'A08a' and e['Err.Description'].startswith('configuration suppression'))
        for part in ('returned 3', 'EditRebuild3 returned True', 'returned 2'):
            self.assertIn(part, text)

    def test_two_failures_keep_every_return_value(self):
        rows, app, entries = self.build(self.STATES, '34.4.0', suppression_status=3)
        row = rows['A08a']
        self.assertEqual(row['status'], 'failed')
        self.assertEqual(row['error'].count('returned 3'), 2)
        self.assertIn('EditRebuild3 returned True', row['error'])
        self.assertEqual(row['mitigations']['configuration-suppress-rebuild'], {'count': 1, 'primary_failed': 1, 'fallback_ok': 0})

    def test_active_still_decides_which_configuration_is_saved_active(self):
        rows, app, entries = self.build(self.STATES, '34.4.0', stale_components_after_add=True)
        self.assertEqual(rows['A08a']['status'], 'ok')
        self.assertEqual(rows['A08b']['status'], 'ok')
        shown = [c[1] for c in app.calls if c[0] == 'ShowConfiguration2']
        self.assertEqual(shown[-1], 'second')  # A08b saves with the second configuration active
        self.assertIn('Default', shown)

    def test_the_macro_refetches_and_rebuilds(self):
        macro = self.artifacts['builders/dist/solidworks/FixtureBuilder.bas']
        for text in ('AssemblyDocument(doc).GetComponentByName(instance)', 'Set components(CStr(item)) = component',
                     'status = component.SetSuppression2(0)', 'RecordMitigation "configuration-suppress-rebuild", True, True',
                     'doc.EditRebuild3()', 'returned " & CStr(status)'):
            self.assertIn(text, macro)
        self.assertNotIn('did not return swSuppressionChangeOk (2) for', macro)


class MateErrorTextTests(Round4Base):
    def test_an_addmate5_error_names_every_argument_and_both_selections(self):
        rows, app, entries = self.build(('P03a', 'P16a', 'A05a', 'A05b'), '34.4.0', mate_error=0)
        for design_id in ('A05a', 'A05b'):
            error = rows[design_id]['error']
            self.assertEqual(rows[design_id]['status'], 'failed')
            for text in ('AddMate5 error 0', 'insert mate', 'concentric=True', 'WidthType', '"component": "P16a"', '"component": "P03a"',
                         '"through": [2.5, 0, 0]', '"through": [2.5, 0, 10]', '(selected='):
                self.assertIn(text, error)

    def test_the_distance_variant_differs_from_a05a_only_by_the_distance_mate(self):
        designs = {d['id']: d for d in self.designs}
        a, b = (next(o['constraint'] for o in designs[i]['ops'] if o.get('constraint')) for i in ('A05a', 'A05b'))
        self.assertEqual((a['offset'], b['offset']), (0, 2))
        arguments = self.scope['mate_arguments']
        self.assertEqual(arguments(a, False)[0], 0)
        self.assertEqual(arguments(b, False)[0], 5)  # swMateDISTANCE
        self.assertEqual(arguments(b, False)[3:6], (0.002, 0.002, 0.002))

    def test_the_macro_error_carries_arguments_selector_and_selection_counts(self):
        macro = self.artifacts['builders/dist/solidworks/FixtureBuilder.bas']
        for text in ('"SolidWorks AddMate5 error " & CStr(errors) & " (arguments (Type, Align, Flip, Dist,', '& callInputs & SelectionSummary()',
                     'callInputs = "mate insert concentric a='):
            self.assertIn(text, macro)


class VariableFilletItemsTests(Round4Base):
    def nothing(self, *args):
        return None

    def test_access_selections_gives_the_fillet_items(self):
        with patch.object(sw.FeatureManager, 'FeatureFillet3', self.nothing):
            rows, app, entries = self.build(('P04d', 'P04e'), '34.4.0', fillet_items_need_access=True)
        for design_id in ('P04d', 'P04e'):
            self.assertEqual(rows[design_id]['status'], 'ok', rows[design_id])
            self.assertEqual(rows[design_id]['mitigations']['fillet-variable-access-selections'],
                             {'count': 1, 'primary_failed': 1, 'fallback_ok': 1})
        names = [c[0] for c in app.calls]
        self.assertLess(names.index('AccessSelections'), names.index('GetFilletItemAtIndex'))
        self.assertLess(names.index('ReleaseSelectionAccess'), names.index('CreateFeature'))

    def test_a_count_that_stays_wrong_names_both_values(self):
        with patch.object(sw.FeatureManager, 'FeatureFillet3', self.nothing), \
             patch.object(sw.SimpleFilletFeatureData2, 'FilletItemsCount', property(lambda self: -1)):
            rows, app, entries = self.build(('P04d',), '34.4.0')
        error = rows['P04d']['error']
        self.assertEqual(rows['P04d']['status'], 'failed')
        for text in ('reports -1 fillet items for one edge (-1 before AccessSelections)', 'AccessSelections returned True',
                     'FilletItemsCount=-1 right after Edges'):
            self.assertIn(text, error)

    def test_the_macro_does_the_same(self):
        macro = self.artifacts['builders/dist/solidworks/FixtureBuilder.bas']
        for text in ('RecordMitigation "fillet-variable-access-selections", True, True', 'filletData.AccessSelections(doc, Nothing)',
                     'filletData.ReleaseSelectionAccess', 'before AccessSelections'):
            self.assertIn(text, macro)


class AuditSectionTests(unittest.TestCase):
    def test_the_audit_records_the_round_7_field_results_and_every_new_mitigation(self):
        text = AUDIT.read_text()
        section = text[text.index('Round 7'):]
        for name in ('FixtureBuilder-SolidWorks-', 'baseflange-reverse-direction', 'baseflange-modify-reverse',
                     'configuration-suppress-rebuild', 'fillet-variable-access-selections', '55 ok / 39 failed / 5 not scripted',
                     'IBaseFlangeFeatureData.ReverseDirection', 'GetComponentByName', 'ISimpleFilletFeatureData2.AccessSelections'):
            self.assertIn(name, section)


if __name__ == '__main__':
    unittest.main()
