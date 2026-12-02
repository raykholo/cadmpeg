"""Anonymous r32 field regressions and the final per-run consent decision."""
import json
import re
import zipfile
from pathlib import Path
from unittest.mock import patch

from builders.tests.test_solidworks_drawings_package import PackageBase, BAS, OUT_NAME
from builders.tests.test_solidworks_f10_d19 import DrawingRun
from builders.gen import emit_solidworks as emitter


class Components(DrawingRun):
    def test_own_assembly_instance_prefix(self):
        rows, app, out, entries, run = self.run_d19(assembly_view_name_form='instance')
        self.assertEqual(rows[0]['status'], 'ok', rows)
        label = self.scope['view_component_label']
        for name, expected in [('F10a-1/block-1','block'), ('f10a-2/PIN-1@F10a','PIN')]:
            self.assertEqual(label(name,'F10a'), expected)
        for name in ('sub-1/pin-1', 'F10a-1x/block-1'):
            self.assertIn('/',label(name,'F10a'))


class Privacy(PackageBase):
    def assert_clean_public_text(self, out):
        for name in ('FixtureDrawings.log', 'results.json'):
            self.assertNotIn('jdoe',(out/name).read_text().lower())

    def test_metadata_forms_scrub_keep_and_preserve_offsets(self):
        forms = ['<< /Author (jdoe) >>', '<< /Title <FEFF006A0064006F0065> >>',
                 '<x:xmpmeta><dc:creator><rdf:Seq><rdf:li>jdoe</rdf:li></rdf:Seq></dc:creator></x:xmpmeta>']
        for form, where in zip(forms,('/Author','/Title','dc:creator')):
            with self.subTest(where=where):
                extra = form + '\nxref\n0 1\n0000000000 65535 f\nstartxref\n99\n%%EOF'
                rows, app, out, entries, run = self.run_package(pdf_extra=extra)
                self.assertEqual(rows[0]['status'],'ok',rows)
                self.assertFalse(rows[0].get('private'))
                data = (out/'D11a.pdf').read_bytes()
                original = ('recording fake PDF file'+extra).encode()
                self.assertEqual(len(data),len(original))
                self.assertEqual(data[data.index(b'\nxref'):],original[original.index(b'\nxref'):])
                self.assertFalse(self.scope['pdf_inspect'](data)[1])
                self.assertIn('pdf-metadata-scrubbed',rows[0]['mitigations'])
                self.assertTrue(any(where in e['Err.Description'] and 're-checked clean' in e['Err.Description'] for e in entries))
                self.assertFalse(self.calls(app,'NameOptIn'))
                self.assert_clean_public_text(out)

    def test_stream_hit_defaults_private_with_one_final_box(self):
        rows, app, out, entries, run = self.run_package(pdf_extra='\nstream\njdoe\nendstream')
        self.assertEqual(rows[0]['status'],'ok',rows)
        self.assertTrue(rows[0]['private'])
        private = out.parent/(out.name+'-private')
        self.assertEqual(sorted(p.suffix for p in private.iterdir()),['.dxf','.pdf','.slddrw'])
        self.assertIn('jdoe',(private/'D11a.pdf').read_text())
        boxes = self.calls(app,'NameOptIn')
        self.assertEqual(len(boxes),1)
        self.assertIn('D11a.pdf: jdoe (elsewhere in the PDF: your name and your profile folder name; printed inside the drawing: your name and your profile folder name)',boxes[0][1])
        self.assertIn('jdoe',boxes[0][1])
        self.assertLess(next(i for i,c in enumerate(app.calls) if c[0]=='SaveAs' and str(c[1]).endswith('.dxf')),
                        next(i for i,c in enumerate(app.calls) if c[0]=='NameOptIn'))
        with zipfile.ZipFile(str(out)+'.zip') as archive:
            self.assertFalse(any(n.endswith('.pdf') for n in archive.namelist()))
        self.assert_clean_public_text(out)

    def test_write_failure_defaults_private(self):
        real = Path.write_bytes
        def fail(path,data):
            if path.suffix == '.pdf': raise PermissionError('synthetic refusal')
            return real(path,data)
        rows, app, out, entries, run = self.run_package(pdf_extra='<< /Author (jdoe) >>', patches=[(Path,'write_bytes',fail)])
        self.assertEqual(rows[0]['status'],'ok',rows)
        self.assertTrue(rows[0]['private'])
        self.assertTrue(any('/Author held user name' in e['Err.Description'] for e in entries))
        self.assert_clean_public_text(out)

    def test_opt_in_keeps_stream_file_and_text_stays_clean(self):
        rows, app, out, entries, run = self.run_package(pdf_extra='\nstream\njdoe\nendstream', name_opt_in=True)
        self.assertEqual(rows[0]['status'],'ok',rows)
        self.assertFalse(rows[0].get('private'))
        self.assertIn('name-allowed',rows[0]['mitigations'])
        self.assertIn('jdoe',(out/'D11a.pdf').read_text())
        saved = json.loads((out/'results.json').read_text())
        self.assertTrue(saved[0]['setup']['name_opt_in'])
        with zipfile.ZipFile(str(out)+'.zip') as archive:
            self.assertTrue(any(n.endswith('.pdf') for n in archive.namelist()))
        self.assert_clean_public_text(out)

    def test_vba_shares_guard_and_has_default_cancel_final_prompt(self):
        vb = self.emitted()[BAS]
        for text in ('PdfPlan', 'PdfDecoded', 'PdfWrite', 'NameFinish folder', 'vbDefaultButton2', 'pdf privacy check', 'Resume NameNextRow', 'NameCleanupFailed'):
            self.assertIn(text,vb)
        self.assertIn('NameFinish folder',emitter.VB_RUNTIME)
        self.assertNotIn('GetSetting',vb[vb.index('Private Sub NameFinish'):vb.index('Private Sub NameFinish')+6500])

    def test_plain_places_and_box_lines(self):
        scope = self.twin()
        cases = [
            ('/Author held user name', "in the PDF's author field"),
            ('dc:creator held user name', "in the PDF's author field"),
            ('inside a content stream held user name / computer name',
             'printed inside the drawing: your name and computer name'),
            ('run folder held user name / profile folder',
             'in the saved file path (your run folder): your name and your profile folder name'),
            ('elsewhere held domain / logon server', 'elsewhere in the PDF: domain name and logon server name'),
            ('unknown held user name', 'elsewhere in the PDF'),
            ('/Author held user name; dc:creator held user name', "in the PDF's author field"),
            ('/Title held user name; /Subject held computer name',
             "in the PDF's title field; in the PDF's subject field: computer name"),
            ('/Keywords held user name / profile folder / computer name',
             "in the PDF's keywords field: your name, your profile folder name and computer name"),
        ]
        for where, alias, field in [('/Title','dc:title','title'),('/Subject','dc:description','subject'),
                                    ('/Keywords','pdf:Keywords','keywords'),('/Creator','xmp:CreatorTool','creator'),
                                    ('/Producer','pdf:Producer','producer')]:
            for key in (where, alias): cases.append((key+' held user name', "in the PDF's "+field+" field"))
        for reason, expected in cases:
            with self.subTest(reason=reason):
                self.assertEqual(scope['plain_place'](reason), expected)
                folder = Path(self.temp.name)
                (folder/'choice.pdf').write_text('fixture')
                scope['name_holds'].clear()
                scope['name_holds']['choice.pdf'] = reason
                scope['name_found']['choice.pdf'] = ['Jane Example']
                app = sw.Application('26.5.0')
                app.name_opt_in = True
                scope['finish_name_choice'](app, folder, [dict(id='D11a', status='ok', files=['choice.pdf'], mitigations={})])
                box = self.calls(app, 'NameOptIn')[0][1]
                self.assertIn('choice.pdf: Jane Example ('+expected+')', box)
                self.assertNotIn(' held ', box)
                self.assertIn(reason, (folder/'FixtureDrawings.log').read_text())

    def test_vba_box_uses_plain_place_and_log_keeps_reason(self):
        vb = self.emitted()[BAS]
        finish = vb[vb.index('Private Sub NameFinish'):vb.index('Private Sub NameFinish')+10000]
        self.assertIn('PlainPlace(CStr(nameHolds(key)))', finish)
        self.assertIn('& CStr(nameHolds(key))', finish)
        self.assertIn('volunteer allowed their name (pdf " & reason', finish)
        shipped = (Path(__file__).resolve().parents[2]/BAS).read_text()
        helper = shipped[shipped.index('Private Function PlainPlace'):shipped.index('Private Sub NameFinish')]
        self.assertIn("in the PDF's author field", helper)
        for line in helper.splitlines():
            self.assertLessEqual(len(line), 1023)
            self.assertEqual(line.count('"') % 2, 0)
        self.assertRegex(helper, r'(?m)^\d+ +PlainPlace = result$')

    def test_final_list_cap_and_exact_wording(self):
        text = self.twin()['name_choice_text'](['D%02d.pdf: Jane Example (Author field)' % i for i in range(18)])
        self.assertIn('+3 more',text)
        self.assertTrue(text.startswith('These files still contain your name as SolidWorks wrote it:\n'))
        self.assertTrue(text.endswith('Cancel: keep them out of the zip, in the -private folder next to it (not deleted).'))

from builders.tests.test_solidworks_drawings_personal_run import PersonalRun as PersonalBase
from builders.tests.test_solidworks_round4 import Round4Base
from builders.mock import solidworks_com as sw


class PersonalOptIn(PersonalBase):
    def test_final_ok_for_personal_run_keeps_drawings_in_zip(self):
        rows, boxes, app, base, log = self.go(True, name_opt_in=True)
        self.assertEqual(rows[0]['status'], 'ok')
        self.assertFalse(rows[0].get('private'))
        self.assertTrue((base / OUT_NAME / 'D11a.slddrw').exists())
        self.assertFalse((base / (OUT_NAME+'-private')).exists())
        self.assertEqual(len(self.calls(app,'NameOptIn')),1)
        with zipfile.ZipFile(base / (OUT_NAME+'.zip')) as archive:
            self.assertTrue(any(n.endswith('.slddrw') for n in archive.namelist()))
        self.assertNotIn('jdoe','\n'.join(log)+(base/OUT_NAME/'results.json').read_text())


class BuilderPdf(Round4Base):
    def check_pdf(self, extra, allowed):
        # D05a currently exports DXF only. Exercise the shared builder save guard with a PDF output.
        self.scope['environment_value'] = sw.Environment(USERPROFILE='C:\\Users\\jdoe', USERNAME='jdoe', PUBLIC='C:\\Users\\Public')
        folder = Path(__import__('tempfile').mkdtemp(dir=__import__('os').environ['TMPDIR']))
        self.addCleanup(__import__('shutil').rmtree,folder)
        path = folder/'D05a.pdf'
        path.write_text(extra)
        self.scope['export_guard'](path)
        row = dict(id='D05a',status='ok',files=[path.name],mitigations=self.scope['mitigations'])
        app = sw.Application('26.5.0')
        app.name_opt_in = allowed
        self.scope['finish_name_choice'](app,folder,[row])
        return row, app, folder

    def test_builder_shared_guard_defers_to_final_choice(self):
        row, app, folder = self.check_pdf('stream\njdoe\nendstream',True)
        self.assertIn('name-allowed',row['mitigations'])
        self.assertIn('jdoe',(folder/'D05a.pdf').read_text())
        self.assertEqual(len(self.calls(app,'NameOptIn')),1)
        self.assertNotIn('jdoe',(folder/'results.json').read_text())

    def test_builder_metadata_and_private_default(self):
        row, app, folder = self.check_pdf('<< /Title <FEFF006A0064006F0065> >>',False)
        self.assertIn('pdf-metadata-scrubbed',row['mitigations'])
        self.assertFalse(self.calls(app,'NameOptIn'))
        row, app, folder = self.check_pdf('stream\njdoe\nendstream',False)
        self.assertTrue(row['private'])
        self.assertFalse((folder/'D05a.pdf').exists())
        __import__('shutil').rmtree(str(folder)+'-private')


class ExtraPrivacy(Privacy):
    def test_read_failure_and_dirty_recheck_stay_private(self):
        real = Path.read_bytes
        for mode in ('unreadable','dirty'):
            reads = []
            def read(path):
                if path.suffix == '.pdf':
                    reads.append(path)
                    if mode == 'unreadable': raise PermissionError('synthetic refusal')
                    if len(reads) > 1: return b'<< /Author (jdoe) >>'
                return real(path)
            rows, app, out, entries, run = self.run_package(pdf_extra='<< /Author (jdoe) >>', patches=[(Path,'read_bytes',read)])
            self.assertEqual(rows[0]['status'],'ok',rows)
            self.assertTrue(rows[0]['private'])
            if mode == 'unreadable': self.assertFalse(self.calls(app,'NameOptIn'))
            self.assert_clean_public_text(out)

    def test_neutral_run_move_and_removal_failure_blocks_zip(self):
        original, unlink = Path.replace, Path.unlink
        def replace(path,target):
            if Path(target).parent.name.endswith('-private'): raise PermissionError('synthetic refusal')
            return original(path,target)
        def remove(path,missing_ok=False):
            if path.suffix == '.pdf': raise PermissionError('synthetic refusal')
            return unlink(path,missing_ok=missing_ok)
        rows, app, out, entries, run = self.run_package(pdf_extra='\nstream\njdoe\nendstream',patches=[(Path,'replace',replace),(Path,'unlink',remove)])
        self.assertEqual(rows[0]['status'],'failed')
        self.assertTrue(any('inside a content stream held user name' in e['Err.Description'] for e in entries))
        self.assertFalse(Path(str(out)+'.zip').exists())

    def test_failed_drawing_with_a_locked_held_pdf_blocks_zip(self):
        real = Path.unlink
        def locked(path,missing_ok=False):
            if path.suffix == '.pdf': raise PermissionError('synthetic refusal')
            return real(path,missing_ok=missing_ok)
        rows, app, out, entries, run = self.run_package(pdf_extra='\nstream\njdoe\nendstream',dxf_missing=True,patches=[(Path,'unlink',locked)])
        self.assertEqual(rows[0]['status'],'failed')
        self.assertTrue(any('inside a content stream held user name' in e['Err.Description'] for e in entries))
        self.assertFalse(Path(str(out)+'.zip').exists())

    def test_failed_private_transfer_does_not_discard_later_drawings(self):
        real = Path.replace
        def move(path,target):
            if path.name == 'D11a.slddrw' and Path(target).parent.name.endswith('-private'):
                raise PermissionError('synthetic refusal')
            return real(path,target)
        rows, app, out, entries, run = self.run_package(steps='spec',parts=('D04a','P03a'),pdf_extra='\nstream\njdoe\nendstream',patches=[(Path,'replace',move)])
        by_id = {row['id']:row for row in rows}
        self.assertEqual(by_id['D11a']['status'],'failed')
        self.assertTrue(by_id['D13a']['private'])
        self.assertFalse(Path(str(out)+'.zip').exists())
        self.assertTrue((out/'D11a.pdf').exists())
        self.assertTrue(any(e['recipe']=='D13a' and 'kept private' in e['Err.Description'] for e in entries))
        self.assertTrue(any('summary: ok=1 failed=1' in e['Err.Description'] for e in entries))

    def test_escaped_literals_and_unknown_hex_fields(self):
        scope = self.twin()
        for data, safe in [(b'<< /Author (j\\144oe) >>',True), (b'<< /Other <6a646f65> >>',False),
                           (b'<< /Author <6a646f65> >>',True), (b'(jdoe)',False)]:
            cleaned, notes, unsafe = scope['pdf_inspect'](data)
            self.assertTrue(notes)
            self.assertEqual(not unsafe,safe)
            self.assertEqual(len(cleaned),len(data))
        self.assertEqual(scope['personal_name_list']('C:/Users/ExamplePerson/run'),['ExamplePerson'])

    def test_text_files_are_scrubbed_even_with_consent(self):
        scope = self.twin()
        scope['names_allowed'].append(True)
        path = Path(self.temp.name)/'notes.txt'
        path.write_text('jdoe')
        scope['sweep_file'](path)
        self.assertNotIn('jdoe',path.read_text())

class CompressedPrivacy(PackageBase):
    def setUp(self):
        super().setUp()
        self.runtime = self.twin()
        self.runtime['environment_value'] = sw.Environment(USERNAME='jdoe', USERPROFILE='C:\\Users\\jdoe')

    def pdf(self, payload, dictionary=b'', filter=b'/FlateDecode', corrupt=False):
        import zlib
        raw = zlib.compress(payload) if not corrupt else b'broken zlib'
        return (b'1 0 obj\n<< /Length ' + str(len(raw)).encode() + b' /Filter ' + filter + b' ' + dictionary +
                b' >>\nstream\n' + raw + b'\nendstream\nendobj')

    def test_decoded_streams_and_strings_held(self):
        for payload, dictionary, where in [
            (b'BT (jdoe) Tj ET', b'', 'inside a content stream'),
            (b'<x:xmpmeta><dc:creator>jdoe</dc:creator></x:xmpmeta>', b'/Type /Metadata', 'in compressed metadata'),
            (b'2 0 << /Author (j\\144oe) >>', b'/Type /ObjStm /N 1 /First 4', '/Author'),
            (b'BT <FEFF006A0064006F0065> Tj', b'', 'inside a content stream')]:
            with self.subTest(payload=payload):
                _, notes, unsafe = self.runtime['pdf_inspect'](self.pdf(payload, dictionary))
                self.assertTrue(unsafe)
                self.assertTrue(any(w == where and 'user name' in k for w,k in notes), notes)

    def test_clean_and_unreadable_streams(self):
        self.assertFalse(self.runtime['pdf_inspect'](self.pdf(b'BT (anonymous) Tj'))[1])
        cases = [self.pdf(b'abc', filter=b'/DCTDecode'), self.pdf(b'abc', corrupt=True),
                 self.pdf(b'abc', dictionary=b'/DecodeParms << /Predictor 12 >>'),
                 self.pdf(b'abc', filter=b'[/FlateDecode /ASCII85Decode]'),
                 self.pdf(b'abc').replace(b'/Length ', b'/Length 99'), self.pdf(b'abc')[:-20]]
        for pdf in cases:
            _, notes, unsafe = self.runtime['pdf_inspect'](pdf)
            self.assertTrue(unsafe)
            self.assertIn('a compressed part it could not read', str(notes))

    def test_info_scrub_cannot_clear_compressed_hit(self):
        pdf = b'<< /Author (jdoe) >>\n' + self.pdf(b'(jdoe)')
        cleaned, notes, unsafe = self.runtime['pdf_inspect'](pdf)
        self.assertTrue(unsafe)
        self.assertIn(b'/Author (xxxx)', cleaned)
        self.assertTrue(self.runtime['pdf_inspect'](cleaned)[2])
        for info in [b'(j\\144oe)', b'<6a646f65>', b'<FEFF006A0064006F0065>']:
            cleaned, notes, unsafe = self.runtime['pdf_inspect'](b'<< /Author '+info+b' >>')
            self.assertTrue(notes)
            self.assertFalse(unsafe)
            self.assertFalse(self.runtime['pdf_inspect'](cleaned)[1])

    def test_escaped_names_in_stream_dictionaries_are_read(self):
        for payload, dictionary, filter in [
            (b'BT (jdoe) Tj ET', b'', b'/FlateDecode'),
            (b'2 0 << /Author (jdoe) >>', b'/Type /Obj#53tm /N 1 /First 4', b'/FlateDecode'),
            (b'<x:xmpmeta><dc:creator>jdoe</dc:creator></x:xmpmeta>', b'/Type /Met#61data', b'/FlateDecode')]:
            with self.subTest(dictionary=dictionary):
                pdf = self.pdf(payload, dictionary).replace(b'/Filter', b'/F#69lter').replace(b'/FlateDecode', b'/Fl#61teDecode')
                self.assertIn(b'/F#69lter', pdf)
                _, notes, unsafe = self.runtime['pdf_inspect'](pdf)
                self.assertTrue(unsafe)
                self.assertTrue(any('user name' in k and 'could not read' not in w for w, k in notes), notes)
        escaped = self.pdf(b'BT (jdoe) Tj ET').replace(b'/Length', b'/Le#6Egth')
        self.assertTrue(any('user name' in k for _, k in self.runtime['pdf_inspect'](escaped)[1]))

    def test_invalid_name_escape_or_unparsable_dictionary_is_held(self):
        for pdf in (self.pdf(b'BT (anonymous) Tj', b'/Ty#zz /ObjStm'), self.pdf(b'abc', b'/X#4'),
                    self.pdf(b'abc').replace(b'<< ', b'', 1)):
            with self.subTest(pdf=pdf[:40]):
                _, notes, unsafe = self.runtime['pdf_inspect'](pdf)
                self.assertTrue(unsafe)
                self.assertIn('a compressed part it could not read', str(notes))

    def test_escaped_info_key_is_found_and_scrubbed(self):
        cleaned, notes, unsafe = self.runtime['pdf_inspect'](b'<< /Au#74hor (jdoe) >>')
        self.assertEqual([w for w, _ in notes], ['/Author'])
        self.assertIn('user name', notes[0][1])
        self.assertFalse(unsafe)
        self.assertEqual(cleaned, b'<< /Au#74hor (xxxx) >>')
        self.assertFalse(self.runtime['pdf_inspect'](cleaned)[1])

    def test_nested_and_escaped_parentheses_in_literals(self):
        for info in (b'(a (b) jdoe)', b'(a \\( jdoe)', b'(a \\) (b) jdoe)', b'(((x))j\\144oe)'):
            with self.subTest(info=info):
                cleaned, notes, unsafe = self.runtime['pdf_inspect'](b'<< /Author ' + info + b' >>')
                self.assertEqual([w for w, _ in notes], ['/Author'])
                self.assertIn('user name', notes[0][1])
                self.assertFalse(unsafe)
                self.assertEqual(len(cleaned), len(b'<< /Author ' + info + b' >>'))
                self.assertFalse(self.runtime['pdf_inspect'](cleaned)[1])
        _, notes, unsafe = self.runtime['pdf_inspect'](self.pdf(b'BT (a (b) jdoe) Tj ET'))
        self.assertTrue(unsafe)
        self.assertTrue(any('user name' in k for _, k in notes), notes)
        _, notes, unsafe = self.runtime['pdf_inspect'](self.pdf(b'BT (a \\( jdoe) Tj ET'))
        self.assertTrue(unsafe)
        self.assertTrue(any('user name' in k for _, k in notes), notes)

    def test_unterminated_literal_is_held(self):
        for pdf in (b'<< /Author (jdoe >>', b'<< /Title (a (b) c >>', self.pdf(b'BT (jdoe Tj ET')):
            with self.subTest(pdf=pdf[:30]):
                _, notes, unsafe = self.runtime['pdf_inspect'](pdf)
                self.assertTrue(unsafe)
                self.assertTrue(notes)

    def test_clean_pdf_with_escaped_names_and_nested_parentheses_passes(self):
        pdf = (b'<< /Au#74hor (anon (nested) ok) >>\n' +
               self.pdf(b'BT (a (b (c)) d \\( e) Tj ET', b'/Ty#70e /Obj#53tm').replace(b'/Filter', b'/F#69lter'))
        _, notes, unsafe = self.runtime['pdf_inspect'](pdf)
        self.assertEqual(notes, [])
        self.assertFalse(unsafe)

    def test_vba_and_powershell_twins_normalize_names_and_scan_literals(self):
        vba = Path(BAS).read_text(encoding='utf-8')
        decode = vba[vba.index('Private Function PdfDecode('):vba.index('End Function', vba.index('Private Function PdfDecode('))]      # the decode step is VBA (no PowerShell)
        self.assertIn('rxName.Test(dict)', decode)
        self.assertLess(decode.index('PdfNamesDecoded(Mid$(prefix'), decode.index('rxLength.Execute'))
        self.assertLess(decode.index('rxName.Test(dict)'), decode.index('rxFilter.Test(dict)'))
        self.assertIn('ChrW(CLng("&H"', vba)
        for text in (Path(BAS).read_text(encoding='utf-8'),):
            self.assertIn('Function PdfNameDecoded', text)
            self.assertIn('Function PdfLiteralEnd', text)
            self.assertIn('([A-Za-z0-9#]+)', text)
            self.assertNotIn('(\\\\[\\s\\S]|[^()\\\\])*\\)', text)
            self.assertNotIn('DeleteFolder', text)

    def test_cancel_move_failures_keep_all_originals(self):
        for failure in ('mkdir', 'first', 'later'):
            folder = Path(self.temp.name)/failure
            folder.mkdir()
            for name in ('D11a.pdf','D11a.dxf'): (folder/name).write_text('original')
            self.runtime['name_holds'].clear()
            self.runtime['private_stuck'].clear()
            self.runtime['name_holds']['D11a.pdf'] = 'inside a content stream held user name'
            rows = [dict(id='D11a', status='ok', error='', files=['D11a.pdf','D11a.dxf'])]
            real_mkdir, real_replace = Path.mkdir, Path.replace
            def mkdir(path, *a, **kw):
                if failure == 'mkdir' and path.name.endswith('-private'): raise PermissionError('synthetic mkdir')
                return real_mkdir(path,*a,**kw)
            def move(path, target):
                if path.parent == folder and ((failure == 'first' and path.suffix == '.pdf') or (failure == 'later' and path.suffix == '.dxf')):
                    raise PermissionError('synthetic move')
                return real_replace(path,target)
            with patch.object(Path,'mkdir',mkdir), patch.object(Path,'replace',move):
                app=sw.Application('26.5.0'); app.name_opt_in=False
                self.runtime['finish_name_choice'](app,folder,rows)
            self.assertTrue(all((folder/n).read_text() == 'original' for n in ('D11a.pdf','D11a.dxf')))
            self.assertIn('kept in place, not zipped',rows[0]['error'])
            self.assertFalse(self.runtime['make_zip'](app,folder,rows,Path(str(folder)+'.zip')))

    def test_private_collision_is_unique(self):
        folder=Path(self.temp.name)/'collision';folder.mkdir()
        target=Path(str(folder)+'-private');target.mkdir()
        (target/'D11a.pdf').write_text('old');(folder/'D11a.pdf').write_text('new')
        self.runtime['name_holds']['D11a.pdf']='inside a content stream held user name'
        rows=[dict(id='D11a',status='ok',files=['D11a.pdf'])]
        app=sw.Application('26.5.0');app.name_opt_in=False
        self.runtime['finish_name_choice'](app,folder,rows)
        self.assertEqual((target/'D11a.pdf').read_text(),'old')
        self.assertEqual((target/'D11a (2).pdf').read_text(),'new')
        self.assertIn('D11a (2).pdf',rows[0]['files'][0])

    def test_scan_leftover_blocks_zip(self):
        folder=Path(self.temp.name)
        (folder/'FixtureScan-decoded.bin').write_bytes(b'private')
        self.runtime['sweep_file'](folder/'FixtureScan-decoded.bin', [])
        self.assertEqual((folder/'FixtureScan-decoded.bin').read_bytes(),b'private')
        self.assertFalse(self.runtime['make_zip'](None,folder,[],folder/'out.zip'))
        self.assertFalse((folder/'out.zip').exists())

    def test_vba_scan_and_timeout_contract(self):
        vb=self.emitted()[BAS]
        for text in ('Private Sub ZlibInflate(','If elapsed > 60 Then','held:unreadable','FixtureScan-',
                     'fs.GetSpecialFolder(2)', 'ScanTempRemove tempDir', 'ScanTempInFolder(folder)',
                     '.Popup(', '120, "SolidWorks fixtures"', 'answer = -1',
                     'name opt-in: no answer in 120 s, kept private'):
            self.assertIn(text,vb)
        self.assertNotIn('Environ$("SESSIONNAME")', vb)
        cleanup=vb[vb.index('Private Function NameCleanupFailed'):vb.index('Private Sub NamePrivateCount')]
        self.assertNotIn('SweepDelete',cleanup)

    def test_failed_drawing_keeps_held_pdf_without_delete_attempt(self):
        rows, app, out, entries, run = self.run_package(pdf_extra='\nstream\njdoe\nendstream',dxf_missing=True)
        self.assertEqual(rows[0]['status'],'failed')
        self.assertTrue((out/'D11a.pdf').exists())
        self.assertFalse(Path(str(out)+'.zip').exists())
