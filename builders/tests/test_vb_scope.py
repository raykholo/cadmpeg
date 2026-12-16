"""Lexical regression checks independent of the recipe-plan mock."""
from pathlib import Path
import contextlib
import io
import tempfile
import unittest
from builders.tools.vb_scope import check_source, main


class VBScopeTests(unittest.TestCase):
    def check(self, body):
        return check_source('Sub Example(ByVal arg As Object)\n' + body + '\nEnd Sub')

    def test_generated_builder(self):
        path = Path(__file__).resolve().parents[1] / 'dist/solidedge/FixtureBuilder-SolidEdge.vb'
        self.assertEqual([], check_source(path.read_text(encoding='utf-8-sig')))

    def test_bc30451(self):
        errors = self.check('Try\nDim result As Object = arg\nCatch ex As Exception\nEnd Try\nReturn result')
        self.assertTrue(any('local result used outside' in e for e in errors), errors)

    def test_duplicate_and_shadow(self):
        for body in ('Dim value As Object\nDim VALUE As Object',
                     'If True Then\nDim arg As Object\nEnd If',
                     'If True Then\nDim value As Object\nEnd If\nDim value As Object'):
            with self.subTest(body=body):
                self.assertTrue(any('duplicate or shadowing' in e for e in self.check(body)))

    def test_blocks(self):
        for opening, closing in [('Try', 'End Try'), ('If True Then', 'End If'), ('If True', 'End If'),
                                 ('For i As Integer = 0 To 1', 'Next'),
                                 ('For Each i As Object In arg', 'Next'),
                                 ('While True', 'End While'), ('Do', 'Loop Until True'),
                                 ('Using resource As Object = arg', 'End Using'),
                                 ('With arg', 'End With'), ('Select Case arg\nCase 1', 'End Select'),
                                 ('SyncLock arg', 'End SyncLock')]:
            with self.subTest(opening=opening):
                self.assertEqual([], self.check(opening + '\nDim value As Object\narg = value\n' + closing))
                self.assertTrue(any('local value used outside' in e for e in
                                    self.check(opening + '\nDim value As Object\n' + closing + '\narg = value')))
                self.assertTrue(any('unbalanced' in e for e in self.check(opening)))
        self.assertTrue(any('unbalanced' in e for e in self.check('End While')))

    def test_branches(self):
        for body in ('Try\nDim hidden As Object\nCatch ex As Exception\narg = hidden\nEnd Try',
                     'If True Then\nDim hidden As Object\nElse\narg = hidden\nEnd If',
                     'Select Case arg\nCase 1\nDim hidden As Object\nCase Else\narg = hidden\nEnd Select'):
            self.assertTrue(any('local hidden used outside' in e for e in self.check(body)))

    def test_lexing(self):
        self.assertEqual([], self.check('''10: Dim value As _
Object = "Try : ' End If "" quote" ' comment
20 If True Then arg = value : arg = "End Try"
30 arg = value : REM End While
If True Then
Dim inside As Object
arg.Member = inside
End If
arg.inside = value
'''))
        self.assertTrue(any('local hidden used outside' in e for e in
                            self.check('If True Then Dim hidden As Object : arg = hidden\narg = hidden')))

    def test_sibling_names_and_procedures(self):
        self.assertEqual([], self.check('If True Then\nDim value As Object\nElse\nDim VALUE As Object\nEnd If'))
        self.assertEqual([], check_source('Sub A()\nDim x As Object\nEnd Sub\nSub B()\nx = 1\nEnd Sub'))

    def test_inferred_loop_and_existing_using(self):
        self.assertEqual([], self.check('Using arg\narg.Close()\nEnd Using'))
        self.assertTrue(any('local item used outside' in e for e in
                            self.check('For Each item In arg\narg = item\nNext\narg = item')))
        self.assertEqual([], self.check('Dim i As Integer\nFor i = 0 To 2\nNext\narg = i'))

    def test_handler_lifetime(self):
        errors = self.check('Try\nCatch ex As Exception\narg = ex\nFinally\narg = ex\nEnd Try')
        self.assertTrue(any('local ex used outside' in e for e in errors), errors)
        self.assertEqual([], self.check('Dim result As Object\nTry\nresult = arg\nFinally\narg = result\nEnd Try\narg = result'))

    def test_lambda_parameter_scope(self):
        self.assertEqual([], self.check('For Each m As Object In arg\nNext\narg = arg.Select(Function(m As Object) m.Value)'))
        self.assertTrue(any('local m used outside' in e for e in self.check('For Each m As Object In arg\nNext\narg = arg.Select(Function(m) m.Value) + m')))

    def test_single_line_else(self):
        self.assertEqual([], self.check('If True Then Dim x As Object Else Dim x As Object'))
        self.assertTrue(any('local x used outside' in e for e in self.check('If True Then Dim x As Object Else arg = x')))

    def test_command_line_reports_and_fails(self):
        bad = 'Sub A()\nTry\nDim q As Integer = 1\nFinally\nEnd Try\nConsole.WriteLine(q)\nEnd Sub'
        with tempfile.TemporaryDirectory() as folder:
            path = Path(folder) / 'bad.vb'
            for text, code, shown in ((bad, 1, 'local q used outside'), ('Sub A()\nEnd Sub', 0, '0 problem(s)')):
                path.write_text(text)
                with contextlib.redirect_stdout(io.StringIO()) as out:
                    self.assertEqual(main([str(path)]), code)
                self.assertIn(shown, out.getvalue())
            with contextlib.redirect_stdout(io.StringIO()):
                self.assertEqual(main([]), 2)
