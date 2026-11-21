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
