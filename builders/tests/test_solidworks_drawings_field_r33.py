"""Anonymous metadata-stream regressions for the November 30 release."""
from builders.tests.test_solidworks_drawings_package import PackageBase
from builders.tests import test_solidworks_drawings_field_r32 as r32


class Metadata(PackageBase):
    def test_plain_metadata_stream_and_info_are_scrubbed_in_place(self):
        text = '<dc:creator><rdf:Seq><rdf:li>jdoe</rdf:li></rdf:Seq></dc:creator>'
        extra = '\n<< /Type /Met#61data /Subtype /XML /Length %d >>\nstream\n%s\nendstream\n' % (len(text), text)
        extra += '<< /Author (jdoe) /Author <FEFF006A0064006F0065> >>'
        rows, app, out, entries, run = self.run_package(pdf_extra=extra)
        self.assertEqual(rows[0]['status'], 'ok', rows)
        self.assertFalse(rows[0].get('private'))
        self.assertIn('pdf-metadata-scrubbed', rows[0]['mitigations'])
        data = (out/'D11a.pdf').read_bytes()
        self.assertEqual(len(data), len(('recording fake PDF file'+extra).encode()))
        self.assertFalse(self.scope['pdf_inspect'](data)[1])
        self.assertTrue(any('pdf dc:creator held user name' in e['Err.Description'] and
                            'replaced in place' in e['Err.Description'] for e in entries))
        self.assertNotIn('jdoe', (out/'FixtureDrawings.log').read_text())

    def test_unknown_child_cannot_borrow_creator_allowlist(self):
        scope = self.twin()
        text = b'<dc:creator><other>jdoe</other></dc:creator>'
        data = b'<< /Type /Metadata /Length ' + str(len(text)).encode() + b' >>\nstream\n' + text + b'\nendstream'
        cleaned, notes, unsafe = scope['pdf_inspect'](data)
        self.assertTrue(unsafe)
        self.assertIn(b'jdoe', cleaned)

    def test_unknown_metadata_node_stays_held(self):
        text = '<x:xmpmeta><other>jdoe</other></x:xmpmeta>'
        extra = '\n<< /Type /Metadata /Length %d >>\nstream\n%s\nendstream' % (len(text), text)
        rows, app, out, entries, run = self.run_package(pdf_extra=extra)
        self.assertTrue(rows[0]['private'])
        self.assertTrue(any('stream /Type /Metadata no filter' in e['Err.Description'] and
                            'decode helper not run' in e['Err.Description'] for e in entries))


class Compressed(r32.CompressedPrivacy):
    def test_object_stream_author_keeps_field_and_kind_but_is_unsafe(self):
        data = self.pdf(b'2 0 << /Author (jdoe) >>', b'/Type /ObjStm /N 1 /First 4')
        cleaned, notes, unsafe = self.runtime['pdf_inspect'](data)
        self.assertTrue(unsafe)
        self.assertIn(('/Author', 'user name / profile folder'), notes)
        self.assertEqual(cleaned, data)
        self.assertIn("in the PDF's author field", self.runtime['plain_place']('/Author held user name'))
        from pathlib import Path
        path = Path(self.temp.name)/'object.pdf'
        path.write_bytes(data)
        reason = self.runtime['pdf_guard'](path)
        self.assertIn('/Author held user name', reason)
        self.assertEqual(path.read_bytes(), data)
        log = (path.parent/'FixtureDrawings.log').read_text()
        self.assertIn('stream /Type /ObjStm /FlateDecode /Author', log)
        self.assertIn('decode helper ok', log)
        self.assertNotIn('jdoe', log)


from builders.tests import test_solidworks_f10_d19 as f10

class Assembly(f10.DrawingRun):
    def test_seating_rim_and_instance_prefix_with_part_coordinates(self):
        rows, app, out, entries, run = self.run_d19(assembly_seating_rim_hidden=True,
            assembly_view_name_form='instance', assembly_edges_part_space=True)
        self.assertEqual(rows[0]['status'], 'ok', rows)
        self.assertIn('drawing-assembly-hidden-edges', rows[0]['mitigations'])
        values = [float(e['Err.Description'].split('drawing dimension ')[1].split(':')[0])
                  for e in entries if e['Err.Description'].startswith('drawing dimension ')]
        self.assertEqual(values, [20, 30, 10, 20, 5])


class MissingEdges(PackageBase):
    def test_each_failed_view_logs_model_mm_before_error(self):
        from types import SimpleNamespace
        scope = self.twin()
        builder = scope['PackageBuilder'](None, None, None, 'block.sldprt', ((0, 0, 0), (20, 20, 20)))
        logs = []
        builder.log = logs.append
        builder.search = ['base', 'right']
        class Vertex:
            def __init__(self, point): self.point = point
            def GetPoint(self): return self.point
        edge = SimpleNamespace(GetCurve=lambda: SimpleNamespace(IsLine=lambda: True),
            GetStartVertex=lambda: Vertex((0, 0, 0)),
            GetEndVertex=lambda: Vertex((0.001, 0, 0)))
        for label in builder.search:
            builder.views[label] = SimpleNamespace(GetName2=lambda label=label: label,
                ModelToViewTransform=SimpleNamespace(ArrayData=(1,0,0,0,1,0,0,0,1,0,0,0,1,0,0,0)),
                GetVisibleEntities2=lambda component, kind: [edge])
        with self.assertRaisesRegex(RuntimeError, 'no view shows'):
            builder.step_dimension(20, (0, 0, 0), (20, 0, 0))
        self.assertEqual(len(logs), 2)
        for label, line in zip(builder.search, logs):
            self.assertIn('drawing: miss 20: ' + label, line)
            self.assertIn('1 edges, frame identity: 0,0,0-1,0,0', line)

    def test_vba_miss_diagnostic_precedes_raise(self):
        text = self.emitted()[f10.BAS]
        self.assertIn('DrawingMiss(packageViews(key), packageRecords(key), valueMm)', text)
        self.assertIn('sampled < 8', text)
        self.assertIn('record("model0")', text)
        self.assertIn('record("askedComponent") = CStr(component.Name2)', text)
