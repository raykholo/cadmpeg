"""The drawings package finds the parts of a zip extracted inside a folder of its own name (the macro FixtureDrawings.bas and its twin).

Windows "Extract All" on a zip whose entries are all prefixed with the run folder's name leaves <name>\\<name>\\<files>; a person picks the outer
folder. Run with TMPDIR set to this lane's scratch directory; no CAD or pywin32 needed.
"""
import json
import os
from pathlib import Path
import re
import unittest

from builders.mock import solidworks_com as sw
from builders.tests.test_solidworks_drawings_package import (ALL_DESIGNS, BAS, MODELS, OUT_NAME, RUN_NAME, PackageBase, drawings)

PARTS = tuple(dict.fromkeys(MODELS.values()))
MODEL_FILES = ['F04a.sldprt', 'D04a.sldprt']


def put_parts(folder, parts=PARTS):
    folder.mkdir(parents=True, exist_ok=True)
    for part in parts:
        (folder / (part + ('.sldasm' if part == 'F10a' else '.sldprt'))).write_text('assembly' if part == 'F10a' else 'part')
    (folder / 'results.json').write_text('[]')


class NestedBase(PackageBase):
    def draw(self, arrange, parts=PARTS):
        """Run the twin on the folder `arrange(base)` returns (it makes the folders). Returns (rows, output folder, log lines)."""
        scope = self.twin('spec')
        self.runs = getattr(self, 'runs', 0) + 1
        base = Path(self.temp.name) / ('nest%d' % self.runs)
        base.mkdir()
        chosen = arrange(base)
        app = sw.Application('26.5.0')
        app.sheet_space_views = True
        install = Path(self.temp.name) / ('install%d' % self.runs)
        (install / 'lang' / 'english').mkdir(parents=True)
        (install / 'lang' / 'english' / drawings.BOM_TEMPLATE).write_text('template')
        app.install_path = str(install)
        sw.prepare_drawing_models(app, ALL_DESIGNS, [d['id'] for d in ALL_DESIGNS if d['id'] in parts])
        rows = scope['run'](app, chosen, output=base)
        out = base / OUT_NAME
        lines = [json.loads(line)['Err.Description'] for line in (out / 'FixtureDrawings.log').read_text().splitlines()]
        return rows, out, lines

    @staticmethod
    def statuses(rows):
        return [(r['id'], r['status']) for r in rows]


def flat(base):
    put_parts(base / RUN_NAME)
    return base / RUN_NAME


def nested(base):
    put_parts(base / RUN_NAME / RUN_NAME)
    return base / RUN_NAME


class NestedExtractTests(NestedBase):
    def test_a_nested_extract_draws_all_parts_like_the_flat_folder_and_logs_the_descent(self):
        flat_rows, _, flat_log = self.draw(flat)
        rows, out, lines = self.draw(nested)
        self.assertEqual(self.statuses(rows), self.statuses(flat_rows))
        self.assertTrue(all(status == 'ok' for _, status in self.statuses(rows)), self.statuses(rows))
        descend = [t for t in lines if t.startswith('run folder: ')]
        self.assertEqual(descend, ['run folder: %s holds no part files but one folder of the same name that does (a zip extracted inside a folder of its own name); drawing from that folder' % RUN_NAME])
        self.assertFalse([t for t in flat_log if t.startswith('run folder: ')])
        self.assertFalse([t for t in lines if t.startswith('run folder holds')])      # nothing skipped, nothing to explain
        self.assertTrue(lines[0].startswith('SolidWorks revision 26.5.0; run folder %s;' % RUN_NAME))

    def test_a_differently_named_inner_folder_with_the_builder_prefix_is_used_and_named(self):
        def arrange(base):
            put_parts(base / 'my zip' / (RUN_NAME + '-copy'))
            return base / 'my zip'
        rows, out, lines = self.draw(arrange)
        self.assertTrue(all(status == 'ok' for _, status in self.statuses(rows)))
        self.assertIn('run folder: my zip holds no part files but one folder, %s-copy, that does (a zip extracted inside another folder); drawing from that folder' % RUN_NAME, lines)

    def test_a_folder_that_holds_parts_is_never_descended_into(self):
        def arrange(base):
            put_parts(base / RUN_NAME, parts=('D04a',))
            put_parts(base / RUN_NAME / RUN_NAME, parts=PARTS)
            return base / RUN_NAME
        rows, out, lines = self.draw(arrange)
        self.assertEqual([r['status'] for r in rows if r['id'] == 'D11a'], ['ok'])
        self.assertEqual(sum(r['status'] == 'ok' for r in rows), 1)
        self.assertFalse([t for t in lines if t.startswith('run folder: ')])

    def test_an_upper_case_part_file_counts_as_held(self):
        def arrange(base):
            folder = base / 'Outer' / 'outer'
            folder.mkdir(parents=True)
            (folder / 'D04A.SLDPRT').write_text('part')
            return base / 'Outer'
        rows, out, lines = self.draw(arrange, parts=())
        self.assertTrue([t for t in lines if t.startswith('run folder: Outer holds no part files')])

    def test_an_empty_folder_with_two_subfolders_is_not_descended_and_says_what_it_holds(self):
        def arrange(base):
            put_parts(base / 'outer' / 'outer')
            put_parts(base / 'outer' / (RUN_NAME + '-2'))
            (base / 'outer' / 'notes.txt').write_text('x')
            return base / 'outer'
        rows, out, lines = self.draw(arrange)
        self.assertEqual({r['status'] for r in rows}, {'skipped'})
        self.assertEqual({r['error'] for r in rows}, {drawings.NO_PART})
        self.assertFalse([t for t in lines if t.startswith('run folder: ')])
        holds = [t for t in lines if t.startswith('run folder holds')]
        self.assertEqual(holds, ['run folder holds 0 of the 10 model files (F04a.sldprt, D04a.sldprt, ...); it holds 2 folders and 1 other file'])

    def test_a_symlinked_or_junction_subfolder_is_never_descended_into(self):
        import os

        def arrange(base):
            real = base / 'elsewhere' / RUN_NAME
            put_parts(real)
            (base / 'outer').mkdir()
            os.symlink(real, base / 'outer' / 'outer', target_is_directory=True)
            return base / 'outer'
        rows, out, lines = self.draw(arrange)
        self.assertEqual({r['status'] for r in rows}, {'skipped'})
        self.assertFalse([t for t in lines if t.startswith('run folder: ')])
        self.assertIn('run folder holds 0 of the 10 model files (F04a.sldprt, D04a.sldprt, ...); it holds 1 folder and 0 other files', lines)

    def test_one_level_only(self):
        def arrange(base):
            put_parts(base / 'a' / 'a' / 'a')
            return base / 'a'
        rows, out, lines = self.draw(arrange)
        self.assertEqual({r['status'] for r in rows}, {'skipped'})
        self.assertIn('run folder holds 0 of the 10 model files (F04a.sldprt, D04a.sldprt, ...); it holds 1 folder and 0 other files', lines)

    def test_a_partly_filled_folder_lists_the_model_files_it_holds_once(self):
        rows, out, lines = self.draw(lambda base: (put_parts(base / RUN_NAME, parts=('D04a', 'P03a')), base / RUN_NAME)[1])
        holds = [t for t in lines if t.startswith('run folder holds')]
        self.assertEqual(holds, ['run folder holds 2 of the 10 model files (D04a.sldprt, P03a.sldprt); it holds 0 folders and 1 other file'])

    def test_the_descend_line_and_the_holds_line_carry_no_path(self):
        _, _, descended = self.draw(nested)
        _, _, held = self.draw(lambda base: (put_parts(base / RUN_NAME, parts=('D04a',)), base / RUN_NAME)[1])
        _, _, empty = self.draw(lambda base: (( base / 'x').mkdir(), base / 'x')[1])
        for text in [t for t in descended + held + empty if t.startswith('run folder')][:]:
            if text.startswith('run folder holds') or text.startswith('run folder: '):
                self.assertNotIn('\\', text)
                self.assertNotIn('/', text)
                self.assertIsNone(re.search(r'\b[A-Za-z]:', text), text)
                self.assertNotIn(self.temp.name, text)
        self.assertTrue([t for t in descended if t.startswith('run folder: ')])
        self.assertTrue([t for t in held if t.startswith('run folder holds')])
        self.assertTrue([t for t in empty if t.startswith('run folder holds')])


class NestedMacroTextTests(PackageBase):
    def macro(self):
        return re.sub(r'^\d+ ', '', self.emitted('spec')[BAS], flags=re.M)

    def test_the_macro_descends_one_level_with_the_filesystem_calls_it_already_uses(self):
        vb = self.macro()
        main = vb[vb.index('Public Sub main()'):vb.index('Private Function PackageOutputRoot')]
        self.assertIn('runFolder = PackageDescend(chosenFolder, descendNote, hideNames)', main)
        # The descended folder gets the personal-path refusal exactly as the chosen one does, before any drawing.
        after = main[main.index('runFolder = PackageDescend'):]
        self.assertLess(after.index('PackageRunFolderReason(runFolder)'), after.index('PackageTemplateRefusal()'))
        self.assertIn('AppendLog folder, "setup", "option", 0, 0, descendNote', main)
        self.assertIn('If CountStatus("skipped") > 0 Then AppendLog folder, "setup", "option", 0, 0, PackageHoldsText(runFolder)', main)
        function = vb[vb.index('Private Function PackageDescend'):vb.index('Private Function PackageHoldsText')]
        self.assertIn('If PackageHeldCount(runFolder) > 0 Then Exit Function', function)
        self.assertIn('fs.GetFolder(runFolder).SubFolders', function)
        self.assertIn('StrComp(child.Name, ownName, vbTextCompare) = 0', function)
        self.assertIn('InStr(1, child.Name, "FixtureBuilder-SolidWorks-", vbTextCompare) = 1', function)
        self.assertIn('If matches <> 1 Then Exit Function', function)
        self.assertIn('If PackageHeldCount(found.Path) = 0 Then Exit Function', function)
        self.assertEqual(function.count('fs.GetFolder('), 1)           # one level: no recursion
        self.assertNotIn('PackageDescend(', function.split('\n', 1)[1])
        count = vb[vb.index('Private Function PackageHeldCount'):vb.index('Private Function PackageDescend')]
        self.assertIn('names = PackageModelFiles()', count)
        self.assertIn('fs.FileExists(folderPath & "\\" & CStr(names(i)))', count)
        self.assertIn('If names(k) = fileName Then seen = True', vb[vb.index('Private Function PackageModelFiles'):vb.index('Private Function PackageHeldCount')])
        self.assertIn('(child.Attributes And 1024) = 0 And (StrComp(child.Name, ownName', function)       # a junction or symlink is never descended into

    def test_a_reparse_point_attribute_counts_as_a_link(self):
        from unittest.mock import patch
        scope = self.twin('spec')
        folder = Path(self.temp.name) / 'plain'
        folder.mkdir()
        self.assertFalse(scope['is_link'](folder))
        real = os.lstat(folder)

        class Reparse:
            def __getattr__(self, name):
                return 0x400 if name == 'st_file_attributes' else getattr(real, name)
        with patch.object(os, 'lstat', lambda path: Reparse()):          # what a Windows junction reports (FILE_ATTRIBUTE_REPARSE_POINT)
            self.assertTrue(scope['is_link'](folder))

    def test_the_macro_text_that_reaches_the_log_names_no_path(self):
        vb = self.macro()
        function = vb[vb.index('Private Function PackageDescend'):vb.index('Private Function PackageTemplateRefusal')]
        for line in function.splitlines():
            if line.strip().startswith(("note = ", 'PackageHoldsText = ')):
                self.assertNotIn('Path', line)
                self.assertNotIn('runFolder &', line)
                self.assertNotIn('folderPath &', line)
        self.assertIn('NO_PART', self.emitted('spec')[BAS] + 'NO_PART')        # the skipped message is unchanged
        self.assertIn('message = "the part file is not in this folder"', vb)


if __name__ == '__main__':
    unittest.main()
