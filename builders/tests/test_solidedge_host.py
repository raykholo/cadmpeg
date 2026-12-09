"""Run host of the Solid Edge builder: parts that never split a family of variants, the template chain and the neutral
template copy (volunteer-builder lessons of 2026-12-01). The mock's twins are checked against the real recipe list, and the
generated VB is checked to hold the same rules, so the two stay in step."""
import re
import sys
import unittest
from pathlib import Path

ROOT=Path(__file__).resolve().parents[2]
sys.path.insert(0,str(ROOT))
from builders.gen import core
from builders.gen.emit_solidedge import designs,module_source
from builders.mock import solidedge_com as m

PART='SolidEdge.PartDocument';SHEET='SolidEdge.SheetMetalDocument';DRAFT='SolidEdge.DraftDocument'
HOST=(ROOT/'builders/gen/solidedge_host.vb').read_text(encoding='utf-8')


class SolidEdgeHostTests(unittest.TestCase):
    @classmethod
    def setUpClass(cls):
        cls.spec=core.load_spec('solidedge')
        cls.designs=designs(cls.spec)
        cls.source=module_source(cls.spec)

    # ---- parts
    def test_parts_never_split_a_family_and_every_variant_meets_its_base(self):
        groups=m.part_groups(self.designs)
        self.assertEqual([d['id'] for g in groups for d in g],[d['id'] for d in self.designs])   # builder order, nothing lost
        self.assertGreater(len(groups),5)
        for k in range(1,len(groups)):
            self.assertNotEqual(m.recipe_family(groups[k-1][-1]['id']),m.recipe_family(groups[k][0]['id']),k)
        for g in groups:
            self.assertLessEqual(len(g),m.PART_SIZE+10)                             # "about 20": a family adds at most a few
            ids={d['id'] for d in g}
            for d in g:
                expect=d.get('expect') or {}
                if 'differs_from' in expect:
                    self.assertIn(d['id'][:-1]+str(expect['differs_from']),ids,d['id'])
        # plain slices of 20 would split families (P07a | P07b on the real list): the reason for the rule
        flat=[d['id'] for d in self.designs]
        self.assertTrue(any(m.recipe_family(flat[k-1])==m.recipe_family(flat[k]) for k in range(20,len(flat),20)))
        self.assertEqual(len(m.part_groups(self.designs,1)),len({m.recipe_family(i) for i in flat}))   # size 1: one family a part

    def test_the_vb_parts_are_the_twins(self):
        groups=HOST[HOST.index('Public Function PartGroups('):HOST.index('    End Function',HOST.index('Public Function PartGroups('))]
        self.assertIn('If current.Count >= Math.Max(1, PartSize) AndAlso family <> last Then',groups)
        self.assertIn('Regex.Match(id, "^[A-Z]+[0-9]+").Value',HOST)
        self.assertIn('Return PartGroups(PayloadDesigns(payload)).Count',HOST)
        self.assertIn('serializer.Serialize(groups(part - 1).ToArray())',HOST)
        self.assertEqual(m.PART_SIZE,int(re.search(r'Public PartSize As Integer = (\d+)',HOST).group(1)))

    def test_byte_scan_names_follow_the_shared_rule(self):
        # The byte scan matches private words as builders/gen/privacy_runtime.py does: a short ASCII name only with printable
        # text around it. Measured on Solid Edge 2026: D01e.pdf's FlateDecode stream held the 3-letter user name by chance on
        # every export, and the whole-word rule removed the PDF each run. The VB literal runs here as a Python regex.
        rule=re.search(r'Public Const ShortNameRule As String = "([^"]+)"',HOST).group(1)
        body=HOST[HOST.index('Public Function BytesNamePattern()'):HOST.index('    End Function',HOST.index('Public Function BytesNamePattern()'))]
        self.assertIn('ElseIf w.Length >= 4 Then',body)
        self.assertIn('parts.Add(ShortNameRule.Replace("NAME", e))',body)
        self.assertIn('PrivateInBytes(bytes, BytesNamePattern())',HOST)
        self.assertNotIn('PrivateInBytes(bytes, NamePattern())',HOST)        # logs and messages keep the stricter NamePattern
        shared=(ROOT/'builders/gen/privacy_runtime.py').read_text(encoding='utf-8')
        self.assertIn(r"rb'(?<=[\x20-\x7e]{3})(?<![A-Za-z0-9])' + re.escape(u) + rb'(?![A-Za-z0-9])(?=[\x20-\x7e\0\r\n])'",shared)
        short=lambda name:re.compile(('(?i)'+rule.replace('NAME',re.escape(name))).encode())
        python=lambda name:re.compile(rb'(?<=[\x20-\x7e]{3})(?<![A-Za-z0-9])'+re.escape(name.encode())+rb'(?![A-Za-z0-9])(?=[\x20-\x7e\0\r\n])',re.I)
        whole=lambda name:re.compile(rb'(?i)(?<![a-z0-9])'+re.escape(name.encode())+rb'(?![a-z0-9])')   # the rule before
        # the real 90 bytes around the hit in D01e.pdf, the 3 name bytes replaced by a made-up name
        d01e=bytes.fromhex('336cdef872a5c82365d5add6dc03ed606a35817edd7592337b6512da4ec98fd7e414919ea7be9806866ae000c5b16758383e838d9edb5d5bdb3892ce'
                           '4a646f3cf6a6f865799f2a5fdc39848af6e192573db05f5d3500d4906490644322')
        cases=[(b'saved by Jdo\r\n',True),(b'Author: jdo',False),(b'by JDO\x00x',True),(b'\x92\xceJdo<\xf6',False),(d01e,False),(b'xjdoy abc',False)]
        for data,hit in cases:
            with self.subTest(data=data[:24]):
                self.assertEqual(bool(short('Jdo').search(data)),hit)
                self.assertEqual(bool(python('Jdo').search(data)),hit)       # the same answer as the shared rule
        self.assertTrue(whole('Jdo').search(d01e))                            # what the old rule wrongly flagged
        for data in (b'\x00\x06jdoezz',b'jdoezz wrote',b'\x92\xcejdoezz<'):   # 4 or more letters: a whole word anywhere, as before
            with self.subTest(data=data):
                self.assertTrue(re.search(rb'(?i)(?<![a-z0-9])jdoezz(?![a-z0-9])',data))

    def test_a_sheet_dxf_zip_is_rewritten_from_the_scrubbed_sheets(self):
        # Live on the test machine (2026-12-04, D07a, 2 sheets): the zip made while the recipe ran could not be checked and was removed.
        sweep=HOST[HOST.index('Public Sub PrivacySweep('):HOST.index('    End Sub',HOST.index('For Each full As String In sheetZips'))]
        order=['If ext = ".zip" AndAlso Directory.Exists(SheetFolderOf(full)) Then','sheetZips.Add(full)','Continue For',
               'SolidEdgeFixtureBuilder.PrivateInBytes(','For Each full As String In sheetZips','If Dropped.ContainsKey(sheet) Then Throw',
               'System.IO.File.Delete(full)','ZipFileExtensions.CreateEntryFromFile(archive, sheet, Path.GetFileName(sheet)']
        self.assertEqual([sweep.index(t) for t in order],sorted(sweep.index(t) for t in order))
        self.assertIn('RemovePrivateFile(full)',sweep[sweep.index('For Each full As String In sheetZips'):])     # a removed sheet removes the zip
        self.assertIn('Path.GetFileNameWithoutExtension(zip) & "-dxf"',HOST)
        draft=(ROOT/'builders/gen/solidedge_draft.vb').read_text(encoding='utf-8')
        self.assertIn('Path.Combine(RunFolder, id & "-dxf")',draft)                  # the folder the draft writes is the one the sweep finds
        self.assertIn('Path.Combine(RunFolder, id & ".zip")',draft)

    # ---- templates
    def test_template_chain_order(self):
        refuse_default=lambda t:t!=''
        self.assertEqual(m.resolve_template(PART,lambda t:True)[0],'')                                   # Solid Edge's default
        self.assertEqual(m.resolve_template(PART,lambda t:True,override='D:\\Kit\\my.par',files={'D:\\Kit\\my.par'})[0],'D:\\Kit\\my.par')   # named first
        missing=m.resolve_template(PART,lambda t:True,override='D:\\Kit\\gone.par')                    # a named file that is not there
        self.assertEqual(missing,('',['']))
        draft='C:\\SE\\Template\\ISO Metric\\iso metric draft.dft'
        self.assertEqual(m.resolve_template(DRAFT,lambda t:True,iso_draft=draft)[0],draft)              # drafts: ISO Metric first
        self.assertEqual(m.resolve_template(DRAFT,lambda t:t!=draft,iso_draft=draft),('',[draft,'']))   # then the default
        kept='C:\\Users\\Public\\FixtureOut\\keep.par'
        self.assertEqual(m.resolve_template(PART,refuse_default,remembered=kept,files={kept},found=['C:\\SE\\Template\\iso metric part.par'])[0],kept)
        found=['C:\\Data\\normal.par','C:\\SE\\Template\\ANSI Inch\\ansi inch part.par','C:\\SE\\Template\\ISO Metric\\iso metric part.par','C:\\SE\\Template\\x.psm']
        self.assertEqual(m.resolve_template(PART,refuse_default,found=found)[0],'C:\\SE\\Template\\ISO Metric\\iso metric part.par')
        template,tests=m.resolve_template(SHEET,lambda t:t=='E:\\T\\sheet.psm',found=['C:\\SE\\Template\\%d.psm'%i for i in range(9)],picker=lambda:'E:\\T\\sheet.psm')
        self.assertEqual((template,len(tests)),('E:\\T\\sheet.psm',7))                                   # default, five found, the pick
        with self.assertRaises(m.TemplateStop):m.resolve_template(SHEET,lambda t:False,found=found)
        self.assertLess(m.template_rank(draft,DRAFT),m.template_rank('C:\\SE\\Template\\ANSI Metric\\ansi metric draft.dft',DRAFT))
        self.assertLess(m.template_rank('C:\\SE\\Template\\normal.par',PART),m.template_rank('C:\\Data\\iso metric part.par',PART))

    def test_a_template_under_a_user_folder_is_used_from_a_neutral_copy(self):
        user='C:\\Users\\jdoe\\Documents\\Templates\\iso metric part.par'
        self.assertEqual(m.resolve_template(PART,lambda t:t!='',found=[user])[0],'C:\\Users\\Public\\FixtureOut\\templates\\iso metric part.par')
        self.assertEqual(m.resolve_template(PART,lambda t:t!='',picker=lambda:user)[0],'C:\\Users\\Public\\FixtureOut\\templates\\iso metric part.par')
        self.assertEqual(m.neutral_template('C:\\Users\\Public\\T\\a.par'),'C:\\Users\\Public\\T\\a.par')

    def test_the_vb_template_chain_is_the_twin(self):
        src=self.source
        resolve=src[src.index('Private Function ResolveTemplate('):src.index('Private Function KindSwitch(')]
        order=['TemplateOverrides.ContainsKey(progid)','NeutralTemplate(given)','"iso metric draft.dft"','TryTemplate(app, progid, preferred)',
               'RememberedTemplates()','TemplateCandidates(app, progid)','If tests > 5 Then Exit For','NeutralTemplate(candidate)',
               'TemplatePicker(kind, KindSuffix(progid))','picked = NeutralTemplate(picked)','run the Solid Edge installer > Modify and add the templates']
        self.assertEqual([resolve.index(t) for t in order],sorted(resolve.index(t) for t in order))
        rank=src[src.index('Public Function TemplateRank('):src.index('End Function',src.index('Public Function TemplateRank('))]
        for text in ('If lower.IndexOf("\\template\\") < 0 Then rank += 100','name.IndexOf("iso metric") >= 0 Then Return rank + 1',
                     'name.IndexOf("ansi metric") >= 0 Then Return rank + 2','name.IndexOf("metric") >= 0 Then Return rank + 3','name.StartsWith("normal") Then Return rank + 4'):
            self.assertIn(text,rank)
        neutral=src[src.index('Public Function NeutralTemplate('):src.index('End Function',src.index('Public Function NeutralTemplate('))]
        self.assertIn('If template = "" OrElse Not PrivatePattern().IsMatch(template) Then Return template',neutral)
        self.assertIn('If Not File.Exists(copy) Then File.Copy(template, copy)',neutral)
        folders=src[src.index('Private Function TemplateFolders('):src.index('End Function',src.index('Private Function TemplateFolders('))]
        for text in ('ApiType("ApplicationGlobalConstants")','name.IndexOf("Template", StringComparison.OrdinalIgnoreCase) < 0','app.GetGlobalParameter(',
                     'Path.Combine(install, "Template")','Environment.SpecialFolder.CommonApplicationData','Environment.SpecialFolder.ProgramFiles'):
            self.assertIn(text,folders)


if __name__=='__main__':unittest.main()
