"""Field run of the drawings package (f15sim, SolidWorks 2026): D19a's component names as the view writes them, and a failed drawing whose files
cannot be removed (the row keeps the original failure; the drawing is closed before its files are removed)."""
from pathlib import Path
import re
import unittest

from builders.tests import test_solidworks_f10_d19 as d19
from builders.tests.test_solidworks_drawings_package import BAS, PackageBase
from builders.tests.test_solidworks_round21_sm2021 import vba_body


class ComponentNames(d19.DrawingRun):
    def test_other_forms_of_the_name_still_match_and_the_names_are_logged_once(self):
        for form, shown in (('upper', 'BLOCK-1, PIN-1'), ('prefix', 'F10a/block-1, F10a/pin-1'), ('suffix', 'block-1@F10a, pin-1@F10a')):
            with self.subTest(form=form):
                rows, app, out, entries, run = self.run_d19(assembly_view_name_form=form)
                self.assertEqual(rows[0]['status'], 'ok', rows[0])
                shows = [t for t in self.options(entries) if ' shows ' in t and t.startswith('drawing: view ')]
                self.assertTrue(shows)
                self.assertEqual(len(shows), len(set(shows)) , shows)
                self.assertTrue(all(t.endswith(' shows 2 components: ' + shown) for t in shows), shows)
                self.assertNotIn('\\', ''.join(shows))
                self.assertEqual(sorted(set(c[1] for c in self.calls(app, 'GetVisibleEntities2'))), ['block', 'pin'])

    def test_the_plain_form_logs_the_names_too(self):
        rows, app, out, entries, run = self.run_d19()
        self.assertEqual(rows[0]['status'], 'ok')
        self.assertTrue([t for t in self.options(entries) if t.endswith(' shows 2 components: block-1, pin-1')])

    def test_an_unmatched_component_lists_the_names_the_view_showed(self):
        rows, app, out, entries, run = self.run_d19(assembly_view_name_form='renamed')
        self.assertEqual(rows[0]['status'], 'failed')
        self.assertIn('the view shows no edges of the component block, pin; the view showed: ghost-block-1, ghost-pin-1', rows[0]['error'])

    def test_the_view_label_rule(self):
        label = self.twin(d19.D19_STEPS)['view_component_label']
        self.assertEqual([label(n, 'F10a') for n in ('block-1', 'F10a/block-12', 'f10a/Block-1@F10a', 'block-1@F10a', 'BLOCK-1', 'block')],
                         ['block', 'block', 'Block', 'block', 'BLOCK', 'block'])
        # Only the assembly's own name is a removable prefix: a component under any other prefix is not top-level and keeps its "/".
        for name in ('sub-1/pin-1', 'F10a/sub-1/pin-1', 'other/pin-1'):
            self.assertIn('/', label(name, 'F10a'))
            self.assertNotEqual(label(name, 'F10a').lower(), 'pin')
        self.assertIn('/', label('F10a/block-1'))            # no assembly name known: nothing is removed

    def test_a_component_under_another_prefix_does_not_match(self):
        rows, app, out, entries, run = self.run_d19(assembly_view_name_form='subassembly')
        self.assertEqual(rows[0]['status'], 'failed')
        self.assertIn('the view shows no edges of the component block, pin; the view showed: sub-1/block-1, sub-1/pin-1', rows[0]['error'])

    def test_the_macro_matches_the_same_way(self):
        vb = re.sub(r'^\d+ ', '', self.emitted(d19.D19_STEPS)[BAS], flags=re.M)
        body = vba_body(vb, 'Sub AddAssemblyEdges')
        self.assertIn('If InStr(label, "@") > 0 Then label = Left$(label, InStr(label, "@") - 1)', body)
        self.assertIn('If StrComp(Left$(label, InStr(label, "/") - 1), assemblyName, vbTextCompare) = 0 And InStr(InStr(label, "/") + 1, label, "/") = 0 Then label = Mid$(label, InStr(label, "/") + 1)', body)
        self.assertIn('packageComponents, PackageModelName())', vb)          # the assembly's own name, passed to DrawingEdges
        self.assertIn('If StrComp(CStr(components(k)(0)), label, vbTextCompare) = 0 Then which = k', body)
        self.assertIn('"; the view showed: " & shownNames', body)
        self.assertIn('"drawing: view " & viewName & " shows " & CStr(shownCount) & " component"', body)
        self.assertEqual(body.count('AppendLog currentFolder, currentIdentity, "option"'), 1)           # once per view, not per component


class RemovalFailures(PackageBase):
    def lock(self, rule):
        """Patches for run_package: Path.unlink fails with Permission denied where rule(path, app) says so."""
        holder = []
        original = Path.unlink

        def unlink(path, missing_ok=False):
            if holder and rule(path, holder[0]):
                raise PermissionError('Permission denied')
            return original(path, missing_ok=missing_ok)
        return holder, [(Path, 'unlink', unlink)]

    def test_a_removal_that_fails_is_added_after_the_original_error_never_in_its_place(self):
        base_rows = self.run_package(dxf_missing=True)[0]
        self.assertEqual(base_rows[0]['status'], 'failed')
        holder, patches = self.lock(lambda path, app: path.suffix == '.pdf')
        rows, app, out, entries, run = self.run_package(dxf_missing=True, before=holder.append, patches=patches)
        self.assertEqual(rows[0]['status'], 'failed')
        self.assertEqual(rows[0]['error'], base_rows[0]['error'] + '; then removing the files failed: Permission denied (D11a.pdf)')
        self.assertEqual(rows[0]['files'], [])
        self.assertNotIn('\\', rows[0]['error'])

    def test_the_drawing_is_closed_before_its_files_are_removed(self):
        base_rows = self.run_package(dxf_missing=True)[0]

        def locked(path, app):
            # SolidWorks holds the drawing's files while the drawing is open: every document opened must have been closed.
            opened = len(self.calls(app, 'OpenDoc6')) + len(self.calls(app, 'NewDocument'))
            return path.suffix in ('.slddrw', '.pdf', '.dxf') and len(self.calls(app, 'CloseDoc')) < opened
        holder, patches = self.lock(locked)
        rows, app, out, entries, run = self.run_package(dxf_missing=True, before=holder.append, patches=patches)
        self.assertEqual(rows[0]['error'], base_rows[0]['error'])
        self.assertEqual(sorted(p.name for p in out.iterdir() if p.suffix in ('.pdf', '.slddrw', '.dxf')), [])

    def test_a_close_failure_is_added_after_the_original_error_never_in_its_place(self):
        base_rows = self.run_package(dxf_missing=True)[0]
        original = None

        def close_fails(app):
            real = app.CloseDoc

            def close(title):
                real(title)
                raise RuntimeError('close refused')
            app.CloseDoc = close
        rows, app, out, entries, run = self.run_package(dxf_missing=True, before=close_fails)
        self.assertEqual(rows[0]['status'], 'failed')
        self.assertTrue(rows[0]['error'].startswith(base_rows[0]['error'] + '; then closing failed: '), rows[0]['error'])
        self.assertIn('close refused', rows[0]['error'])

    def test_the_macro_closes_before_removing_and_appends_a_removal_failure(self):
        vb = re.sub(r'^\d+ ', '', self.emitted()[BAS], flags=re.M)
        body = vba_body(vb, 'Sub RunPackage')
        self.assertLess(body.index('app.CloseDoc doc.GetTitle()'), body.index('removeFailed = PackageRemoveFiles(folder, identity)'))
        self.assertLess(body.index('app.CloseDoc CStr(title)'), body.index('removeFailed = PackageRemoveFiles(folder, identity)'))
        self.assertIn('message = message & "removing the files failed: " & removeFailed', body)
        remove = vba_body(vb, 'Function PackageRemoveFiles')
        self.assertIn('Err.Description & " (" & identity & CStr(extension) & ")"', remove)
        self.assertNotIn('fs.BuildPath(folder, identity & CStr(extension)) &', remove)


if __name__ == '__main__':
    unittest.main()
