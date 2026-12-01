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
        # Since 2026.12.01.1 the pin's top rim is mapped through the component's real transform (z 30, not 20), so the block's top line and that rim
        # are enough and the hidden seating rim is not needed (test_solidworks_drawings_field_r36 keeps the hidden-edges rung covered).
        self.assertIn('drawing-assembly-edges-part-space', rows[0]['mitigations'])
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
                GetVisibleEntities2=lambda component, kind: [edge] if kind == 1 else [])
        with self.assertRaisesRegex(RuntimeError, 'no view shows'):
            builder.step_dimension(20, (0, 0, 0), (20, 0, 0))
        misses = [line for line in logs if line.startswith('drawing: miss')]
        self.assertEqual(len(misses), 2)
        self.assertEqual(len(logs), 4)          # and the silhouette lines read (none) for each view before it gave up
        for label, line in zip(builder.search, misses):
            self.assertIn('drawing: miss 20: ' + label, line)
            self.assertIn('1 edges, frame identity: 0,0,0-1,0,0', line)

    def test_vba_miss_diagnostic_precedes_raise(self):
        text = self.emitted()[f10.BAS]
        self.assertIn('DrawingMiss(packageViews(key), packageRecords(key), valueMm)', text)
        self.assertIn('sampled < 8', text)
        self.assertIn('record("model0")', text)
        self.assertIn('record("askedComponent") = CStr(component.Name2)', text)


class XmlReferences(r32.CompressedPrivacy):
    def test_reference_hits_in_every_xmp_scan_location(self):
        inspect = self.runtime['pdf_inspect']
        for spelling in (b'&#x6A;doe', b'&#106;doe', b'&#x6a;d&#111;e'):
            for field, unsafe_plain in ((b'dc:creator', False), (b'other', True)):
                text = b'<x:xmpmeta><' + field + b'>' + spelling + b'</' + field + b'></x:xmpmeta>'
                plain = b'<< /Type /Metadata /Length ' + str(len(text)).encode() + b' >>\nstream\n' + text + b'\nendstream'
                for data, unsafe_expected in ((text, unsafe_plain), (plain, unsafe_plain),
                                              (self.pdf(text, b'/Type /Metadata'), True)):
                    with self.subTest(spelling=spelling, field=field, compressed=data[:25]):
                        cleaned, notes, unsafe = inspect(data)
                        self.assertTrue(notes)
                        self.assertEqual(unsafe, unsafe_expected)
                        self.assertEqual(len(cleaned), len(data))
                        if not unsafe:
                            self.assertNotIn(spelling, cleaned)
                            self.assertFalse(inspect(cleaned)[1])
                        else:
                            self.assertEqual(cleaned, data)

    def test_malformed_unknown_and_invalid_xml_references_hold(self):
        for ref in (b'&#xZZ;', b'&#106', b'&unknown;', b'&', b'&#0;', b'&#xD800;', b'&#1114112;'):
            text = b'<x:xmpmeta><dc:creator>' + ref + b'</dc:creator></x:xmpmeta>'
            plain = b'<< /Type /Metadata /Length ' + str(len(text)).encode() + b' >>\nstream\n' + text + b'\nendstream'
            for data in (text, plain, self.pdf(text, b'/Type /Metadata')):
                with self.subTest(ref=ref):
                    cleaned, notes, unsafe = self.runtime['pdf_inspect'](data)
                    self.assertTrue(unsafe)
                    self.assertTrue(notes)
                    self.assertEqual(cleaned, data)

    def test_predefined_entities_unicode_and_single_decode(self):
        decode = self.runtime['pdf_xmp_decoded']
        self.assertEqual(decode(b'&amp;&lt;&gt;&quot;&apos;'), b'&<>"\'')
        self.assertEqual(decode(b'&amp;#106;'), b'&#106;')
        self.assertEqual(decode(b'&#x1F600;'), '\U0001f600'.encode())
        self.assertFalse(self.runtime['pdf_inspect'](b'<dc:creator>&amp;&lt;&gt;&quot;&apos;</dc:creator>')[1])

    def test_reference_attributes_and_unknown_children_hold(self):
        for text in (b'<dc:creator label="&#106;doe">safe</dc:creator>',
                     b'<dc:creator><other>&#106;doe</other></dc:creator>',
                     b'<x:xmpmeta><dc:creator/><other>&#106;doe</other></x:xmpmeta>'):
            cleaned, notes, unsafe = self.runtime['pdf_inspect'](text)
            self.assertTrue(unsafe)
            self.assertTrue(notes)
            self.assertEqual(cleaned, text)

    def test_held_notes_report_actual_helper_status(self):
        from pathlib import Path
        path = Path(self.temp.name)/'status.pdf'
        for data, status in ((b'<x:xmpmeta><other>&#106;doe</other></x:xmpmeta>', 'not run'),
                             (self.pdf(b'<dc:creator>&#106;doe</dc:creator>', b'/Type /Metadata'), 'ok'),
                             (b'<< /Filter /Unknown /Length 1 >>\nstream\nx\nendstream', 'held:unreadable')):
            log = path.parent/'FixtureDrawings.log'
            if log.exists(): log.unlink()
            path.write_bytes(data)
            self.assertTrue(self.runtime['pdf_guard'](path))
            self.assertEqual(path.read_bytes(), data)
            text = log.read_text()
            self.assertIn('decode helper ' + status, text)
            if status != 'not run': self.assertNotIn('decode helper not run', text)
            self.assertNotIn('jdoe', text)

    def test_vba_reference_decoder_and_status_parity(self):
        from builders.gen import emit_solidworks as emitter
        vb = emitter.VB_RUNTIME
        self.assertIn('PdfKind(PdfXmpDecoded(value, invalidReference))', vb)
        self.assertIn('If invalidReference Then', vb)
        for entity in ('amp', 'lt', 'gt', 'quot', 'apos'):
            self.assertIn('Case "' + entity + '"', vb)
        self.assertIn('Mid$(cleaned, pos, Len(value)) = String$(Len(value), "x")', vb)
        self.assertNotIn('; decode helper not run"', vb)
        guard = vb[vb.index('Private Function PdfGuard'):vb.index('Private Function SummaryStatus')]
        self.assertNotIn('; decode helper ok"', guard)
        for status in ('timeout', 'held:unreadable', 'ok', 'not run'):
            self.assertIn('scanHelperStatus = "' + status + '"', vb)

    def test_helper_timeout_is_reported_without_document_values(self):
        from pathlib import Path
        from unittest.mock import patch
        path = Path(self.temp.name)/'timeout.pdf'
        data = self.pdf(b'jdoe', b'/Type /Metadata')
        path.write_bytes(data)
        with patch('zlib.decompressobj', side_effect=TimeoutError):
            self.assertTrue(self.runtime['pdf_guard'](path))
        self.assertEqual(path.read_bytes(), data)
        log = (path.parent/'FixtureDrawings.log').read_text()
        self.assertIn('decode helper timeout', log)
        self.assertNotIn('decode helper not run', log)
        self.assertNotIn('jdoe', log)

    def test_named_and_unicode_references_match_identity_before_scrub(self):
        from unittest.mock import patch
        for identity, spelling in (('j&doe', b'j&amp;doe'), ('j<doe', b'j&lt;doe'),
                                   ('j>doe', b'j&gt;doe'), ('j"doe', b'j&quot;doe'),
                                   ("j'doe", b'j&apos;doe'), ('j\u00e9doe', b'j&#xE9;doe')):
            with self.subTest(identity=identity), patch.dict(self.runtime, environment_value=lambda name: identity if name == 'USERNAME' else ''):
                data = b'<dc:creator>' + spelling + b'</dc:creator>'
                cleaned, notes, unsafe = self.runtime['pdf_inspect'](data)
                self.assertIn(('dc:creator', 'user name'), notes)
                self.assertFalse(unsafe)
                self.assertEqual(len(cleaned), len(data))
                self.assertFalse(self.runtime['pdf_inspect'](cleaned)[1])
