"""2016 compatibility and metric-template regressions; no CAD kernel implied."""
from pathlib import Path
import tempfile
import unittest

if __package__:
    from .test_inventor import emitter, generated, mock, SAMPLE, REAL, LANE_TMP, InventorAssemblyV2Tests
else:
    from test_inventor import emitter, generated, mock, SAMPLE, REAL, LANE_TMP, InventorAssemblyV2Tests


class Inventor2016Tests(unittest.TestCase):
    def test_python_supported_versions_use_metric_parts_and_assemblies(self):
        module = generated(SAMPLE)
        for major in (20, 21, 22, 30):
            for assembly in (False, True):
                with self.subTest(major=major, assembly=assembly):
                    design = dict(id='Metric', scripted=True, ops=[
                        {'type': 'assembly', 'insert': {'recipe': 'Part', 'at': [0, 0, 0]}}
                    ] if assembly else module.DESIGNS[0]['ops'])
                    app = mock.Application(design, major=major)
                    # The default really is inch, even on a metric-capable install.
                    default = app.FileManager.GetTemplateFile(12290)
                    doc = app.Documents.Add(12290, default, True)
                    self.assertEqual(doc.UnitsOfMeasure.LengthUnits, 'in')
                    app.calls.clear()
                    with tempfile.TemporaryDirectory(dir=LANE_TMP) as directory:
                        mock.prepare_design(app, design, directory, module)
                        row = module.run(app, directory, [design])[0]
                    self.assertEqual(row['status'], 'ok', row['error'])
                    self.assertIn(('FileManager.GetTemplateFile', 12291 if assembly else 12290, 8962), app.calls)
                    self.assertEqual(app.last_document.UnitsOfMeasure.LengthUnits, 'mm')
                    self.assertFalse(any(c[0] == 'Type.InvokeMember' for c in app.calls))

    def run_without_metric_template(self, module, major, assembly, failure, configure=None):
        design = dict(id='Missing', scripted=True, ops=[
            {'type': 'assembly', 'insert': {'recipe': 'Part', 'at': [0, 0, 0]}}] if assembly else module.DESIGNS[0]['ops'])
        app = mock.Application(design, major=major, metric_templates=False)
        if failure == 'missing':
            app.FileManager.GetTemplateFile = lambda *args: str(LANE_TMP / 'absent-template.ipt')
        elif failure == 'exception':
            def unavailable(*args):
                raise RuntimeError('template lookup failed')
            app.FileManager.GetTemplateFile = unavailable
        if configure:
            configure(app)
        with tempfile.TemporaryDirectory(dir=LANE_TMP) as directory:
            mock.prepare_design(app, design, directory, module)
            app.calls.clear()
            return app, module.run(app, directory, [design])[0]

    def test_a_missing_metric_template_falls_back_to_the_default_template_set_to_millimeters(self):
        module = generated(SAMPLE)
        constants = mock.DRAWING_CONSTANTS
        for major in (20, 22):
            for assembly in (False, True):
                for failure in ('empty', 'missing', 'exception'):
                    with self.subTest(major=major, assembly=assembly, failure=failure):
                        app, row = self.run_without_metric_template(module, major, assembly, failure)
                        self.assertEqual(row['status'], 'ok', row['error'])
                        self.assertIn(module.FALLBACK_NOTE, row['notes'])
                        adds = [c for c in app.calls if c[0] == 'Documents.Add']
                        # a default that is not even a file reaches the API's blank document: one test document (made hidden and closed
                        # again by the preflight) and the recipe's own; 'empty' is the default template, which preflight trusts
                        self.assertEqual(len(adds), 1 if failure == 'empty' else 2)
                        if failure != 'empty':
                            self.assertEqual((adds[0][2], adds[0][3]), ('', False))
                        units = app.last_document.UnitsOfMeasure
                        self.assertEqual((units.LengthUnits, units.AngleUnits, units.MassUnits),
                                         (constants['kMillimeterLengthUnits'], constants['kDegreeAngleUnits'], constants['kKilogramMassUnits']))

    def test_a_default_template_that_cannot_make_a_document_stops_the_run_once_with_the_exact_instruction(self):
        module = generated(SAMPLE)
        for assembly in (False, True):
            with self.subTest(assembly=assembly):
                def refuse(app):
                    app.fail_default_template_documents = True
                design = dict(id='Missing', scripted=True, ops=[
                    {'type': 'assembly', 'insert': {'recipe': 'Part', 'at': [0, 0, 0]}}] if assembly else module.DESIGNS[0]['ops'])
                app = mock.Application(design, major=22, metric_templates=False)
                refuse(app)
                with tempfile.TemporaryDirectory(dir=LANE_TMP) as directory:
                    mock.prepare_design(app, design, directory, module)
                    app.calls.clear()
                    with self.assertRaises(module.PreflightStop) as stop:
                        module.run(app, directory, [design, dict(design, id='Second')])
                self.assertIn('no %s template that makes a document' % ('assembly' if assembly else 'part'), str(stop.exception))
                self.assertIn('Modify', str(stop.exception))
                self.assertEqual(str(stop.exception).count('Inventor has no'), 1)
                self.assertFalse(any(c[0] in ('Document.SaveAs', 'STEP.SaveCopyAs') for c in app.calls))

    def test_units_that_cannot_be_set_on_the_default_template_document_fail_clearly(self):
        module = generated(SAMPLE)
        app = mock.Application(major=22, metric_templates=False)
        original = app.add_document
        doc = original(12290, 'x-inch', True)
        doc.UnitsOfMeasure = None   # setting a unit on None raises
        app.Documents.Add = lambda *args: doc
        with self.assertRaisesRegex(RuntimeError, 'Could not set millimeters'):
            module.add_template_document(app, 12290, True, [])

    def test_mock_refuses_vb_binder_but_accepts_invoke_member(self):
        app = mock.Application(major=20, reject_vb_late_binding=True)
        for collection, name, args in (
                ('DimensionConstraints', 'AddTwoPointDistance', (None, None, 19201, None)),
                ('GeometricConstraints', 'AddGround', (None,))):
            target = mock.Methods(app, collection)
            with self.assertRaisesRegex(RuntimeError, 'DISP_E_MEMBERNOTFOUND'):
                getattr(target, name)(*args)
            app.invoke_member(target, name, *args)
            self.assertEqual(app.calls[-1][0], collection + '.' + name)
        app.reject_vb_late_binding = False
        mock.Methods(app, 'GeometricConstraints').AddGround(None)

    def test_points_fetch_current_geometry(self):
        module = generated(SAMPLE)
        app = mock.Application(major=20)
        builder = module.Builder(app, mock.Document(app))
        # A previously cached geometry object must no longer be touched.
        class StaleGeometry:
            def __getattr__(self, name):
                raise AssertionError('stale geometry used')
        builder.tg = StaleGeometry()
        app.TransientGeometry = mock.Geometry()
        self.assertEqual(builder.p([10, 20, 30]).Z, 3)
        self.assertEqual(builder.p2([10, 20]).Y, 2)

    def test_emitted_vb_uses_conditional_proven_proxy_and_output_array(self):
        vb = emitter.emit(SAMPLE)['builders/dist/inventor/build_inventor.vb']
        self.assertIn('Dim major As Integer = CInt(ThisApplication.SoftwareVersion.Major)', vb)
        self.assertIn('app = If(major < 22, ComProxy.Wrap(ThisApplication), ThisApplication)', vb)
        self.assertIn('If major < 20 Then', vb)
        self.assertIn('Dim normals(2) As Double', vb)
        self.assertNotIn('Dim normals() As Double = Nothing', vb)
        self.assertIn('Return app.TransientGeometry.CreatePoint(', vb)
        self.assertIn('Return app.TransientGeometry.CreatePoint2d(', vb)
        self.assertIn('tg = app.TransientGeometry\n            cd = doc.ComponentDefinition', vb)
        self.assertIn('GetTemplateFile(docType, kMetricSystemOfMeasure)', vb)
        self.assertIn('AddTemplateDocument(docType, templateNotes)', vb)
        self.assertIn('Case "kKilogramMassUnits"\n            Return 11283', vb)
        self.assertIn('used the default template (no standard metric template found); units set to millimeters', vb)
        self.assertIn('Const kMetricSystemOfMeasure As Integer = 8962', vb)
        # Adapter invariants: identity, default members, ByRef output and copy-back handling.
        for fragment in ('ConditionalWeakTable(Of Object, ComProxy)', 'TypeOf raw(i) Is Array',
                         'values(i) = Wrap(raw(i))', 'Default Public Property Item',
                         'Public Class BoundMethod', 'If SameAsCurrent(binder.Name, raw)',
                         'If com IsNot Nothing AndAlso com.ErrorCode = &H80020003 Then Return',
                         'first Or second'):
            self.assertIn(fragment, vb)

    def test_newer_feature_gate_is_preserved(self):
        import json
        module = generated(json.loads(REAL.read_text()))
        designs = [d for d in module.DESIGNS if any(o.get('op') == 'model_state' for o in d['ops'])]
        self.assertTrue(designs)
        for major in (20, 22):
            app = mock.Application(major=major)
            with tempfile.TemporaryDirectory(dir=LANE_TMP) as directory:
                rows = module.run(app, directory, designs)
            self.assertTrue(all(r['status'] == 'not_scripted' and '2022+' in r['error'] for r in rows))
            self.assertEqual([c for c in app.calls if c[0] not in ('Application.SilentOperation', 'GeneralOptions.UserName')], [])   # Inventor's user name is neutral for the run

    def real(self, did, major):
        import json
        module = generated(json.loads(REAL.read_text()))
        design = next(d for d in module.DESIGNS if d['id'] == did)
        app = mock.Application(design, major=major)
        with tempfile.TemporaryDirectory(dir=LANE_TMP) as directory:
            mock.prepare_design(app, design, directory, module)
            row = module.run(app, directory, [design])[0]
        self.assertEqual(row['status'], 'ok', row['error'])
        return module, app

    def test_patterns_use_legacy_add_before_2018(self):
        for major in (20, 22, 30):
            for did, family in (('P07a', 'Rectangular'), ('P08a', 'Circular'),
                                ('X12b', 'Rectangular'), ('S13b', 'Rectangular')):
                with self.subTest(major=major, design=did):
                    _, app = self.real(did, major)
                    calls = [c for c in app.calls if c[0].startswith(family + 'PatternFeatures.')]
                    self.assertEqual(calls[-1][0], family + 'PatternFeatures.' + ('Add' if major < 22 else 'AddByDefinition'))
                    if major < 22:
                        self.assertFalse(any(c[0].endswith('CreateDefinition') for c in calls))
                    if did == 'X12b' and major == 20:
                        # 2016's two-direction call builds one direction only (measured on P07a): the X row, then the row and the feature along Y
                        self.assertIs(calls[0][3], False)
                        self.assertEqual(len(calls[0]), 6)
                        self.assertEqual(calls[1][2:], ('Y', True, 2, 1.0))
        app = mock.Application(major=20)
        for family in ('Rectangular', 'Circular'):
            with self.assertRaisesRegex(RuntimeError, 'DISP_E_UNKNOWNNAME'):
                mock.Methods(app, family + 'PatternFeatures').CreateDefinition()

    def test_constraint_requires_occurrence_proxy_and_variant_scalar(self):
        for major in (20, 22):
            _, app = self.real('A02a', major)
            call = next(c for c in app.calls if c[0] == 'AssemblyConstraints.AddMateConstraint')
            self.assertTrue(call[1].is_geometry_proxy)
            self.assertTrue(call[2].is_geometry_proxy)
            self.assertIs(type(call[3]), float)
            if major == 20:
                method = mock.Methods(app, 'AssemblyConstraints').AddMateConstraint
                with self.assertRaisesRegex(RuntimeError, 'DISP_E_TYPEMISMATCH'):
                    method(call[1].native_entity, call[2], 0.0)
                with self.assertRaisesRegex(RuntimeError, 'Double or expression'):
                    method(call[1], call[2], 0)
        for did in ('A03a', 'A04a', 'A05a'):
            self.real(did, 20)

    def test_profile_replacement_disconnects_only_2016_objects(self):
        for major in (20, 22):
            app = mock.Application(major=major)
            sketch = mock.Sketch(app, 'XY')
            sketch.SketchLines.AddAsTwoPointRectangle(mock.Point(), mock.Point(1, 1))
            old = sketch.Profiles.AddForSolid(False)
            path = old.Item(1)
            current = sketch.Profiles.AddForSolid(False)
            self.assertEqual(current.Count, 1)
            if major == 20:
                with self.assertRaisesRegex(RuntimeError, 'RPC_E_DISCONNECTED'):
                    _ = old.Count
                with self.assertRaisesRegex(RuntimeError, 'RPC_E_DISCONNECTED'):
                    _ = path.Count
            else:
                self.assertEqual(old.Count, 1)
                self.assertEqual(path.Count, 4)
            for did in ('X02a', 'X02b', 'X02c'):
                self.real(did, major)

    def test_arc_midpoint_precedes_endpoint(self):
        for major in (20, 22):
            _, app = self.real('X06b', major)
            call = next(c for c in app.calls if c[0] == 'SketchArcs.AddByThreePoints')
            self.assertEqual([(getattr(p, 'Geometry', p).X, getattr(p, 'Geometry', p).Y) for p in call[1:]], [(-1, 0), (0, 1), (1, 0)])

    def test_taper_is_variant_and_world_y_reverses_native_xz(self):
        for major in (20, 22):
            _, app = self.real('E01f', major)
            self.assertIn(('Definition.TaperAngle', '-5 deg'), app.calls)
            definition = mock.Definition(app, 'ExtrudeFeatures.CreateExtrudeDefinition', ())
            self.assertIs(type(definition.TaperAngle), float)
            with self.assertRaises(AttributeError):
                definition.TaperAngle.Expression = '-5 deg'
            _, app = self.real('D04a', major)
            self.assertIn(('ExtrudeDefinition.SetDistanceExtent', 3.0, 20994), app.calls)

    def test_unfold_refold_uses_retained_face_despite_ambiguous_selector(self):
        for major in (20, 22):
            for did in ('S11b', 'S12a'):
                module, app = self.real(did, major)
                unfold = next(c for c in app.calls if c[0] == 'UnfoldFeatures.Add')
                refold = next(c for c in app.calls if c[0] == 'RefoldFeatures.Add')
                self.assertIs(unfold[1], refold[1])
                if major == 20:
                    builder = module.Builder(app, app.last_document)
                    with self.assertRaisesRegex(ValueError, 'matched 3'):
                        builder.select({'face': {'contains': [50, 30, 2], 'normal': '+Z'}})

    def test_path_membership_excludes_points_and_construction(self):
        import types
        module = generated(SAMPLE)
        for major in (20, 22):
            app = mock.Application(major=major)
            doc = mock.Document(app)
            builder = module.Builder(app, doc)
            sketch = mock.Sketch(app, 'XY')
            line = sketch.SketchLines.AddByTwoPoints(mock.Point(), mock.Point(1, 0))
            construction = sketch.SketchLines.AddByTwoPoints(mock.Point(), mock.Point(0, 1))
            construction.Construction = True
            sketch.SketchPoints.Add(mock.Point(), True)
            path = builder.sketch_curves(sketch)
            self.assertEqual(path.values, [line])
            with self.assertRaisesRegex(RuntimeError, 'sketch point'):
                doc.ComponentDefinition.Features.CreateSpecifiedPath(mock.Collection([types.SimpleNamespace(Type=83896576)]))
            for did in ('P10a', 'P10b', 'S08a'):
                _, app = self.real(did, major)
                self.assertTrue(any(c[0] == 'Features.CreateSpecifiedPath' for c in app.calls))

    def test_solver_and_mirror_failures_are_exercised(self):
        for major in (20, 22):
            _, app = self.real('X09a', major)
            ground = [c for c in app.calls if c[0] == 'GeometricConstraints.AddGround']
            self.assertEqual(len(ground), 1)
            self.assertEqual(ground[0][1].name, 'SketchSpline')
            if major == 20:
                with self.assertRaisesRegex(RuntimeError, 'E_FAIL'):
                    mock.Methods(app, 'GeometricConstraints').AddGround(ground[0][1].FitPoint(1))
            for did in ('P09a', 'X14a', 'X04a', 'X04b', 'S10a'):
                _, app = self.real(did, major)
                mirrors = [c for c in app.calls if c[0] == 'MirrorFeatures.Add']
                for call in mirrors:
                    self.assertEqual(call[3:], (False, 47361))

    def test_vb_optional_lookup_and_byref_calls_preserve_outputs(self):
        vb = emitter.emit(SAMPLE)['builders/dist/inventor/build_inventor.vb']
        for text in ('If binder.Name = "AddForSolid" Then',
                     'CType(occurrence, ComProxy).InvokeNamed("CreateGeometryProxy", proxyArgs)',
                     'Return proxyArgs(1)',
                     'CType(entity.Evaluator, ComProxy).InvokeNamed("GetNormalAtPoint", normalArgs)',
                     'normals = CType(normalArgs(1), Double())',
                     'result.Item(i + 1).Delete()', 'result.Item(index + 1).AddsMaterial',
                     'face = refs("stationary_face")', 'System.Reflection.Missing.Value'):
            self.assertIn(text, vb)

    def test_deferred_topology_is_updated_before_selection(self):
        for major in (20, 22):
            module, app = self.real('S10a', major)
            builder = module.Builder(app, app.last_document)
            app.geometry_dirty = True
            point = builder.p([50, 60, 2])
            if major == 20:
                with self.assertRaisesRegex(RuntimeError, 'deferred topology'):
                    app.MeasureTools.GetMinimumDistance(app.edges[0], point)
            edge = builder.select({'edge': {'through': [50, 60, 2], 'dir': 'X'}})
            self.assertEqual(edge.kind, 'edge')
            if major == 20:
                self.assertFalse(app.geometry_dirty)


class Inventor2016AssemblyV2Tests(unittest.TestCase):
    """A11 and up on 2016: constraints take geometry proxies and a float offset, patterns use the 2016 signatures."""
    def test_constraints_joints_and_patterns_build_on_2016(self):
        helper = InventorAssemblyV2Tests('test_the_spec_has_every_design_and_the_expectations_match_it')
        helper.setUpClass()
        for did in ('A24a', 'A25d', 'A26a', 'A22a', 'A21b', 'A16b', 'A14c'):
            with self.subTest(design=did):
                app, row, root = helper.run_design(did, major=20)
                self.assertEqual(row['status'], 'ok', row['error'])
                mates = [c for c in app.calls if c[0] == 'AssemblyConstraints.AddMateConstraint']
                self.assertTrue(all(isinstance(c[3], float) for c in mates))
                self.assertEqual(app.SoftwareVersion.Major, 20)
        self.assertEqual(helper.run_design('A19c', major=20)[1]['status'], 'ok')

    def test_projected_edge_is_cast_before_its_end_points_are_read(self):
        # Sketch.AddByProjectingEntity hands back a generic SketchEntity; 2016 joins lines to its end points, so it must be cast first.
        helper = InventorAssemblyV2Tests('test_the_spec_has_every_design_and_the_expectations_match_it')
        helper.setUpClass()
        app, row, _ = helper.run_design(None, major=20, design=next(d for d in helper.designs.values() if d['id'].startswith('X04')))
        self.assertEqual(row['status'], 'ok', row['error'])
        names = [c[0] for c in app.calls]
        at = names.index('Sketch.AddByProjectingEntity')
        self.assertIn(('CastTo', 'SketchLine'), app.calls[at:at + 3])


class InventorSilentRunTests(unittest.TestCase):
    """A run must never wait on an Inventor modal dialog (11-22 incident: Level of Detail save prompt)."""

    def run_design(self, major, assembly, designs=None):
        module = generated(SAMPLE)
        design = dict(id='Run1', scripted=True, ops=[
            {'type': 'assembly', 'insert': {'recipe': 'Part', 'at': [0, 0, 0]}}] if assembly else module.DESIGNS[0]['ops'])
        app = mock.Application(design, major=major)
        with tempfile.TemporaryDirectory(dir=LANE_TMP) as directory:
            mock.prepare_design(app, design, directory, module)
            row = module.run(app, directory, [design])[0]
            log = next(Path(directory).glob('*/run.log')).read_text().splitlines()
        self.assertEqual(row['status'], 'ok', row['error'])
        return app, log

    def test_silent_operation_wraps_the_whole_run(self):
        for major in (20, 25, 26, 30):
            with self.subTest(major=major):
                app, _ = self.run_design(major, False)
                names = [c[0] for c in app.calls]
                self.assertEqual(app.calls[0], ('Application.SilentOperation', True))
                self.assertEqual(app.calls[-1], ('Application.SilentOperation', False))
                self.assertLess(names.index('Application.SilentOperation'), names.index('Documents.Add'))
                self.assertGreater(len(names) - 1 - names[::-1].index('Application.SilentOperation'), names.index('Document.Close'))
                self.assertFalse(app.SilentOperation)

    def test_silent_operation_is_restored_when_the_run_fails(self):
        module = generated(SAMPLE)
        app = mock.Application(major=20)
        app.SilentOperation = True  # the user already had it on
        app.calls.clear()
        def explode(*args):
            raise KeyboardInterrupt()
        app.Documents.Add = explode
        design = dict(id='Boom', scripted=True, ops=[])
        with tempfile.TemporaryDirectory(dir=LANE_TMP) as directory:
            with self.assertRaises(KeyboardInterrupt):
                module.run(app, directory, [design])
        self.assertEqual(app.calls[-1], ('Application.SilentOperation', True))
        self.assertTrue(app.SilentOperation)

    def test_master_level_of_detail_is_active_before_assembly_save(self):
        for major in (20, 21, 25):
            with self.subTest(major=major):
                app, _ = self.run_design(major, True)
                names = [c[0] for c in app.calls]
                self.assertIn('LevelOfDetailRepresentation.Activate', names)
                self.assertEqual(app.calls[names.index('LevelOfDetailRepresentation.Activate')][1], 1)
                last_activate = len(names) - 1 - names[::-1].index('LevelOfDetailRepresentation.Activate')
                self.assertLess(last_activate, names.index('Document.SaveAs'))
                self.assertLess(names.index('Documents.Add'), names.index('LevelOfDetailRepresentation.Activate'))

    def test_no_level_of_detail_for_parts_or_model_state_versions(self):
        app, _ = self.run_design(26, True)
        self.assertNotIn('LevelOfDetailRepresentation.Activate', [c[0] for c in app.calls])
        app, _ = self.run_design(20, False)
        self.assertNotIn('LevelOfDetailRepresentation.Activate', [c[0] for c in app.calls])

    def test_missing_level_of_detail_support_does_not_fail_the_run(self):
        module = generated(SAMPLE)
        design = dict(id='Run1', scripted=True, ops=[{'type': 'assembly', 'insert': {'recipe': 'Part', 'at': [0, 0, 0]}}])
        app = mock.Application(design, major=20)
        original = app.add_document
        def without_lod(*args):
            doc = original(*args)
            del doc._inner.ComponentDefinition.RepresentationsManager.LevelOfDetailRepresentations
            return doc
        app.Documents.Add = without_lod
        with tempfile.TemporaryDirectory(dir=LANE_TMP) as directory:
            mock.prepare_design(app, design, directory, module)
            row = module.run(app, directory, [design])[0]
        self.assertEqual(row['status'], 'ok', row['error'])

    def test_every_close_skips_the_save_prompt_and_the_fixture_is_still_saved(self):
        for assembly in (False, True):
            app, _ = self.run_design(20, assembly)
            closes = [c for c in app.calls if c[0] == 'Document.Close']
            self.assertTrue(closes)
            self.assertTrue(all(c[1] is True for c in closes))
            saves = [c for c in app.calls if c[0] == 'Document.SaveAs']
            self.assertEqual(len(saves), 1)
            self.assertEqual(saves[0][1], 'Run1.iam' if assembly else 'Run1.ipt')
            self.assertEqual([c[0] for c in app.calls].count('STEP.SaveCopyAs'), 1)

    def test_failed_recipe_is_closed_without_saving(self):
        module = generated(SAMPLE)
        app = mock.Application(major=20)
        design = dict(id='Bad', scripted=True, ops=[{'type': 'assembly', 'insert': {'recipe': 'Missing', 'at': [0, 0, 0]}}])
        with tempfile.TemporaryDirectory(dir=LANE_TMP) as directory:
            row = module.run(app, directory, [design])[0]
        self.assertNotEqual(row['status'], 'ok')
        closes = [c for c in app.calls if c[0] == 'Document.Close']
        self.assertEqual(closes, [('Document.Close', True)])
        self.assertFalse(any(c[0] == 'Document.SaveAs' for c in app.calls))

    def test_run_log_has_a_heartbeat_per_recipe(self):
        _, log = self.run_design(20, False)
        starts = [line for line in log if ' START ' in line]
        self.assertEqual(len(starts), 1)
        self.assertRegex(starts[0], r'^\d{4}-\d\d-\d\dT\d\d:\d\d:\d\dZ START Run1$')
        self.assertLess(log.index(starts[0]), next(i for i, line in enumerate(log) if line.endswith(' Run1 ok')))

    def test_emitted_vb_sets_and_restores_silent_operation(self):
        vb = emitter.emit(SAMPLE)['builders/dist/inventor/build_inventor.vb']
        for fragment in ('app.SilentOperation = True', 'app.SilentOperation = previousSilent',
                         'RunRecipes(major, output)', 'ActivateMasterLod(doc, major)',
                         'If major >= 26 Then', 'Stamp() & " START "', 'doc.Close(True)'):
            self.assertIn(fragment, vb)
        self.assertLess(vb.index('app.SilentOperation = True'), vb.index('RunRecipes(major, output)'))
        self.assertLess(vb.index('Finally\n        If silentChanged'), vb.index('app.SilentOperation = previousSilent'))
        # Inventor documents close without a save prompt. An Excel workbook (the iPart table) is not an Inventor document:
        # Close(False) there discards an unsaved table after an error, which is what we want.
        self.assertNotRegex(vb, r'(?<!book)\.Close\((?!True)')


class Inventor2016Round3Tests(unittest.TestCase):
    """Fixes for the 35 recipes that failed in the 2026-11-22 real run on Inventor 2016 (builder 2026.11.22.1)."""

    real = Inventor2016Tests.real

    def test_contour_flange_sketch_has_no_line_dimensions_on_2016_to_2021(self):
        # A dimension on every line of the open path left Inventor 2016 refusing the sheet metal style edit and the contour
        # flange itself with E_FAIL (S08, S09; the Python mock runs S08 only); the lines are positioned by their points. Newer versions keep the dimensions.
        for did in ('S08a', 'S08b'):
            for major, dimensioned in ((20, False), (21, False), (22, True), (30, True)):
                with self.subTest(design=did, major=major):
                    _, app = self.real(did, major)
                    names = [c[0] for c in app.calls]
                    self.assertEqual(any(n == 'DimensionConstraints.AddTwoPointDistance' for n in names), dimensioned)
        self.assertIn('Not (Legacy() AndAlso openPathSketches.Contains(opIndex))', self.vb())

    def test_surface_extrude_then_split_by_that_surface(self):
        # Measured on 2016: AddForSurface profile + kSurfaceOperation (20484) extrude; SplitBody takes the part's WorkSurface.
        for major in (20, 22, 30):
            with self.subTest(major=major):
                _, app = self.real('E03e', major)
                names = [c[0] for c in app.calls]
                self.assertIn('Profiles.AddForSurface', names)
                extrudes = [c for c in app.calls if c[0] == 'ExtrudeFeatures.CreateExtrudeDefinition']
                self.assertEqual([c[2] for c in extrudes], [20485, 20484])
                split = next(c for c in app.calls if c[0] == 'SplitFeatures.SplitBody')
                self.assertEqual(split[1].Name, 'Surface1')
                self.assertIs(split[1].Visible, False)  # only the two solids stay in the export
        vb = self.vb()
        self.assertIn('lastProfile.Profiles.AddForSurface()', vb)
        self.assertIn('cd.WorkSurfaces.Item(cd.WorkSurfaces.Count)', vb)
        self.assertIn('splitTool.Visible = False', vb)

    def vb(self):
        return emitter.emit(SAMPLE)['builders/dist/inventor/build_inventor.vb']

    def test_vb_patterns_send_integer_counts_through_invoke_named(self):
        # A Double count (CDbl) made every Add on 2016 fail with E_FAIL (P07, P08, X12, S13b-d).
        vb = self.vb()
        rect = vb[vb.index('Function LegacyRectPattern'):vb.index('Function LegacyCircPattern')]
        circ = vb[vb.index('Function LegacyCircPattern'):vb.index('Function LegacyGeometryProxy')]
        for body in (rect, circ):
            self.assertIn('CInt(', body)
            self.assertNotIn('CDbl(d1("count"))', body)
            self.assertNotIn('CDbl(o("count"))', body)
            self.assertIn('InvokeNamed("Add", args)', body)
            self.assertIn('refused in every form', body)
        self.assertIn('33537, System.Reflection.Missing.Value', rect)  # second direction keeps the legacy argument order
        self.assertIn('gap1 = CStr(CDbl(d1("spacing"))) & " mm"', rect)  # the expression-string retry
        self.assertIn('LegacyRectPattern(pattern_rect_features, o)', vb)
        self.assertIn('LegacyCircPattern(Collection(', vb)
        self.assertNotIn('f.CircularPatternFeatures.Add(', vb)

    def test_vb_geometry_proxy_gets_a_typed_null_for_its_byref_output(self):
        # A bare Nothing arrives as an untyped variant: DISP_E_TYPEMISMATCH on every assembly constraint (A02-A06).
        vb = self.vb()
        body = vb[vb.index('Function LegacyGeometryProxy'):vb.index('Function LegacyConstraint')]
        self.assertIn('New System.Runtime.InteropServices.DispatchWrapper(Nothing)', body)
        self.assertIn('InvokeNamed("CreateGeometryProxy", proxyArgs)', body)
        self.assertIn('proxy = LegacyGeometryProxy(occurrence, matches(0))', vb)
        # The adapter must hand that argument to Inventor by reference.
        self.assertIn('TypeOf raw(i) Is System.Runtime.InteropServices.DispatchWrapper Then m(i) = True', vb)

    def test_vb_assembly_constraints_retry_with_expression_offsets(self):
        vb = self.vb()
        body = vb[vb.index('Function LegacyConstraint'):vb.index('Function Relief')]
        self.assertIn('distance = CStr(offset*10) & " mm"', body)
        for call in ('AddMateConstraint(a, b, distance)', 'AddFlushConstraint(a, b, distance)',
                     'AddInsertConstraint(a, b, ', 'AddAngleConstraint(a, b, ', 'AddTangentConstraint(a, b, '):
            self.assertIn(call, body)
        self.assertIn('If Legacy() Then\n            Return LegacyConstraint(constraint, a, b, offset)', vb)

    def test_vb_sketch_joins_lines_and_arcs_on_2016_to_2021_only(self):
        vb = self.vb()
        self.assertIn('Function JoinPoint(a As Object)', vb)
        self.assertIn('sk.SketchLines.AddByTwoPoints(JoinPoint(sketch_entity("a")), JoinPoint(sketch_entity("b")))', vb)
        self.assertIn('sk.SketchArcs.AddByThreePoints(JoinPoint(sketch_entity("a")), P2(sketch_entity("through")), JoinPoint(sketch_entity("b")))', vb)
        join = vb[vb.index('Function JoinPoint'):vb.index('Sub RememberPoints')]
        self.assertIn('If Legacy() Then', join)
        self.assertTrue(join.rstrip().endswith('End Function'))
        self.assertIn('Return P2(a)', join)
        self.assertIn('Catch ex As Exception When Legacy()', vb)
        self.assertIn('sk.GeometricConstraints.AddCoincident(point, edge)', vb)

    def test_vb_outline_reads_each_curve_once_and_recipes_have_a_clock(self):
        vb = self.vb()
        outline = vb[vb.index('Function Outline'):vb.index('Function Inside')]
        self.assertIn('Dim radius As Double = CDbl(geometry.Radius)', outline)
        self.assertEqual(outline.count('geometry.Center'), 2)  # X and Y, once per curve
        self.assertNotIn('geometry.Center.X+', outline)
        self.assertIn('CheckClock()', outline)
        self.assertIn('Private Const RecipeSeconds As Integer = 120', vb)
        self.assertIn('recipeWatch = watch', vb)
        self.assertIn('Throw New TimeoutException("skipped: stopped after "', vb)

    def test_vb_selector_failure_says_what_was_looked_for(self):
        vb = self.vb()
        self.assertIn('"Geometric selector matched " & matches.Count & " entities; expected exactly one ("', vb)
        self.assertIn('nearest', vb)
        self.assertIn('Function SelectorWhy', vb)

    def test_vb_failing_step_goes_to_run_log_and_error_text_is_unchanged(self):
        vb = self.vb()
        self.assertIn('" failing step " & CStr(opIndex + 1)', vb)
        self.assertIn('                    Throw\n                End Try', vb)

    def test_python_failing_step_goes_to_run_log_and_error_context(self):
        module = generated(SAMPLE)
        design = {'id': 'FAIL', 'ops': module.DESIGNS[0]['ops'][:2]}
        app = mock.Application(design, major=20)
        app.fail_method = 'ExtrudeFeatures.Add'
        with tempfile.TemporaryDirectory(dir=LANE_TMP) as directory:
            row = module.run(app, directory, [design])[0]
            log = next(Path(directory).glob('*/run.log')).read_text()
        self.assertIn('fixture application error', row['error'])
        self.assertIn('(at Add)', row['error'])
        self.assertIn(' FAIL failing step 2 extrude.new', log)

    def test_python_joins_connected_lines_only_before_2018(self):
        import json
        for did in ('D06a', 'X06c'):
            for major in (20, 21, 22, 30):
                with self.subTest(design=did, major=major):
                    _, app = self.real(did, major)
                    lines = [c for c in app.calls if c[0] == 'SketchLines.AddByTwoPoints']
                    arcs = [c for c in app.calls if c[0].startswith('SketchArcs.')]
                    second_start, first_end = lines[1][1], lines[0][2]
                    if major < 22:
                        self.assertTrue(hasattr(second_start, 'Geometry'))  # an existing SketchPoint, so the outline is connected
                        if did == 'D06a':
                            self.assertIs(second_start.Geometry, first_end)
                    else:
                        self.assertFalse(hasattr(second_start, 'Geometry'))  # a plain Point2d, as before
        _, app = self.real('X06c', 20)
        arcs = [c for c in app.calls if c[0] == 'SketchArcs.AddByThreePoints']
        self.assertTrue(hasattr(arcs[0][1], 'Geometry'))  # starts on the first line's end point
        self.assertFalse(hasattr(arcs[0][3], 'Geometry'))  # its end does not exist yet
        self.assertTrue(hasattr(arcs[1][1], 'Geometry') and hasattr(arcs[1][3], 'Geometry'))  # closes between two lines

    def test_python_outline_reads_a_circle_once(self):
        module = generated(SAMPLE)
        reads = []
        class Curve:
            def __getattr__(self, name):
                if name not in ('Radius', 'Center'):
                    raise AttributeError(name)
                reads.append(name)
                return {'Radius': 0.5, 'Center': type('P', (), {'X': 0.0, 'Y': 0.0})()}[name]
        class Path:
            Count = 1
            def Item(self, index):
                return type('E', (), {'Curve': Curve()})()
        points = module.Builder.outline(Path())
        self.assertGreater(len(points), 6000)
        self.assertLessEqual(len(reads), 8)
