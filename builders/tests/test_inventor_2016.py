"""2016 compatibility and metric-template regressions; no CAD kernel implied."""
from pathlib import Path
import tempfile
import unittest

from test_inventor import emitter, generated, mock, SAMPLE, REAL, LANE_TMP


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
                        root = Path(directory) / ('Inventor-%s-Build-171' % (major + 1996))
                        root.mkdir()
                        (root / 'Part.ipt').write_text('dependency')
                        row = module.run(app, directory, [design])[0]
                    self.assertEqual(row['status'], 'ok', row['error'])
                    self.assertIn(('FileManager.GetTemplateFile', 12291 if assembly else 12290, 8962), app.calls)
                    self.assertEqual(app.last_document.UnitsOfMeasure.LengthUnits, 'mm')
                    self.assertFalse(any(c[0] == 'Type.InvokeMember' for c in app.calls))

    def test_missing_metric_template_fails_without_document_or_save(self):
        module = generated(SAMPLE)
        for major in (20, 22):
            for kind in (12290, 12291):
                for failure in ('empty', 'missing', 'exception'):
                    with self.subTest(major=major, kind=kind, failure=failure):
                        app = mock.Application(major=major, metric_templates=False)
                        if failure == 'missing':
                            app.FileManager.GetTemplateFile = lambda *args: str(LANE_TMP / 'absent-template.ipt')
                        elif failure == 'exception':
                            def unavailable(*args):
                                raise RuntimeError('template lookup failed')
                            app.FileManager.GetTemplateFile = unavailable
                        design = dict(id='Missing', scripted=True, ops=[] if kind == 12290 else [
                            {'type': 'assembly', 'insert': {'recipe': 'Part', 'at': [0, 0, 0]}}])
                        with tempfile.TemporaryDirectory(dir=LANE_TMP) as directory:
                            row = module.run(app, directory, [design])[0]
                        self.assertEqual(row['status'], 'failed')
                        self.assertEqual(row['files'], [])
                        self.assertIn('Metric template unavailable', row['error'])
                        self.assertFalse(any(c[0] in ('Documents.Add', 'Document.SaveAs', 'STEP.SaveCopyAs') for c in app.calls))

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
            self.assertEqual(app.calls, [])

    def real(self, did, major):
        import json
        module = generated(json.loads(REAL.read_text()))
        design = next(d for d in module.DESIGNS if d['id'] == did)
        app = mock.Application(design, major=major)
        with tempfile.TemporaryDirectory(dir=LANE_TMP) as directory:
            mock.prepare_design(app, design, directory)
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
                        self.assertIs(calls[0][3], False)
                        self.assertEqual(calls[0][6:8], (33537, None))  # Windows uses pythoncom.Missing.
                        self.assertEqual(calls[0][8:], ('Y', True, 2, 1.0))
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
            self.assertEqual([(p.X, p.Y) for p in call[1:]], [(-1, 0), (0, 1), (1, 0)])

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
                     'proxy = proxyArgs(1)',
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
