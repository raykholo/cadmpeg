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
        self.assertIn('D11a.pdf: jdoe (printed inside the drawing: your name and your profile folder name)',boxes[0][1])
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
        self.assertTrue(Path(str(out)+'.zip').exists())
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
