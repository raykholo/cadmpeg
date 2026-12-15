"""Every Fixture Builder ends with a message that says what happened and what to do next (counts, next step, zip path)."""
import contextlib
import types
import copy
import io
import json
import os
import re
import sys
import unittest
from pathlib import Path
from unittest import mock as umock

HERE = Path(__file__).resolve().parent
ROOT = HERE.parents[1]
sys.path.insert(0, str(HERE))
sys.path.insert(0, str(ROOT / 'builders/gen'))

import test_fusion as fusion_base  # noqa: E402
import test_inventor as inventor_base  # noqa: E402
import core  # noqa: E402
import emit_freecad  # noqa: E402
import emit_onshape  # noqa: E402

NEXT = 'Next: send this zip to Dutchy in a Discord direct message:'
ATTACH = 'Attach this file in the DM:'   # Inventor ends on it (volunteer lessons, 2026-12-01)
MIXED = [{'status': 'ok'}] * 9 + [{'status': 'failed'}] + []


def home_relative(path):
    home = str(Path.home())
    return '~' + str(path)[len(home):] if str(path).startswith(home + os.sep) else str(path)


def expected(total, built, failed, skipped, log, zip_path, noun='zip', tilde=False, attach=False):
    zip_path = home_relative(zip_path) if tilde else zip_path
    return ('%d recipe%s: %d built, %d failed, %d not scripted (details in %s).\n'
            '%s\n%s'
            % (total, '' if total == 1 else 's', built, failed, skipped, log,
               ATTACH if attach else 'Next: send this %s to Dutchy in a Discord direct message:' % noun, zip_path))


class FusionFinish(unittest.TestCase):
    setUp = fusion_base.FusionTests.setUp
    def run_main(self, dialog, env=None):
        spec = json.loads(fusion_base.SAMPLE.read_text())
        shown, revealed = [], []
        api, app, design, log = fusion_base.mock.make_api()
        app.userInterface.messageBox = shown.append
        app.log = lambda text: shown.append('LOG ' + text)
        outputs = fusion_base.emitter.emit(spec, common=False)
        key = 'builders/dist/fusion/FixtureBuilder/FixtureBuilder.py'
        ns = {'__name__': 'test', 'adsk': api, 'app': app, 'FIXTURE_OUTPUT': self.tmp.name}
        if dialog:
            ns['SHOW_RESULT_DIALOG'] = True
        exec(compile(outputs[key], key, 'exec'), ns)
        self.desktop = Path(self.tmp.name) / 'a-desktop'
        self.desktop.mkdir()
        ns['ho_desktop'] = lambda: self.desktop    # the stand-in Desktop: a test never writes to the real one
        self.ns = ns
        with umock.patch.dict(os.environ, env or {}), umock.patch('subprocess.Popen', lambda cmd, *a, **k: revealed.append(cmd)):
            rows = ns['main'](app, api)
        zip_path = next(p for p in Path(self.tmp.name).rglob('*.zip') if p.parent != self.desktop)
        return rows, shown, revealed, zip_path

    def test_dialog_says_outcome_attach_line_and_full_desktop_path_and_shows_the_zip(self):
        rows, shown, revealed, zip_path = self.run_main(dialog=True)
        on_desktop = self.desktop / zip_path.name
        self.assertTrue(on_desktop.is_file())
        text = self.ns['ho_finish_message'](rows, on_desktop, 0, 1, '', 'FixtureBuilder.log')
        self.assertTrue(text.startswith('%d recipe' % len(rows)))
        self.assertTrue(text.endswith('Attach this file in the DM:\n' + str(on_desktop)))
        self.assertIn(text, shown)                                           # the box has the full path
        logged = self.ns['ho_finish_message'](rows, on_desktop.name, 0, 1, '', 'FixtureBuilder.log')
        self.assertIn('LOG ' + logged, shown)                                # Fusion's log has the file name, not the Desktop path
        self.assertNotIn(str(self.desktop), logged)
        self.assertEqual(len(revealed), 1)
        self.assertIn(str(on_desktop.parent if sys.platform.startswith('linux') else on_desktop), ' '.join(revealed[0]))

    def test_unattended_run_logs_only_and_never_reveals_or_shows_a_box(self):
        rows, shown, revealed, zip_path = self.run_main(dialog=False)
        self.assertEqual(shown, ['LOG ' + expected(len(rows), len(rows), 0, 0, 'FixtureBuilder.log', zip_path, tilde=True)])
        self.assertEqual(revealed, [])

    def test_fixture_unattended_beats_the_dialog(self):
        rows, shown, revealed, zip_path = self.run_main(dialog=True, env={'FIXTURE_UNATTENDED': '1'})
        self.assertEqual(shown, ['LOG ' + expected(len(rows), len(rows), 0, 0, 'FixtureBuilder.log', zip_path, tilde=True)])
        self.assertEqual(revealed, [])

    def test_a_zip_under_the_home_folder_is_shown_home_relative(self):
        ns = {'__name__': 'x'}
        src = fusion_base.emitter.emit({'recipes': []}, common=False)['builders/dist/fusion/fixture_job.py']
        exec(compile(src, 'job', 'exec'), ns)
        home = Path.home()
        zip_path = home / 'FixtureBuilder' / 'out' / 'FixtureBuilder-Fusion-1' / 'Fusion-1-2.zip'
        text = ns['finish_message']([{'status': 'ok'}], zip_path)
        self.assertTrue(text.endswith('\n~' + os.sep + os.sep.join(['FixtureBuilder', 'out', 'FixtureBuilder-Fusion-1', 'Fusion-1-2.zip'])))
        self.assertNotIn(str(home), text)

    def test_zip_under_home_is_shown_home_relative(self):
        ns = {'__name__': 'x'}
        src = fusion_base.emitter.emit({'recipes': []}, common=False)['builders/dist/fusion/fixture_job.py']
        exec(compile(src, 'job', 'exec'), ns)
        home = str(Path.home())
        self.assertTrue(ns['finish_message']([], Path(home) / 'FixtureBuilder/out/F/a.zip').endswith('\n~/FixtureBuilder/out/F/a.zip'))
        self.assertTrue(ns['finish_message']([], '/elsewhere/a.zip').endswith('\n/elsewhere/a.zip'))

    def test_counts_and_plural(self):
        ns = {'__name__': 'x'}
        src = fusion_base.emitter.emit({'recipes': []}, common=False)['builders/dist/fusion/fixture_job.py']
        exec(compile(src, 'job', 'exec'), ns)
        rows = MIXED + [{'status': 'not_scripted'}] * 0
        self.assertEqual(ns['finish_message'](rows, '/z/a.zip'), expected(10, 9, 1, 0, 'FixtureBuilder.log', '/z/a.zip', tilde=True))
        self.assertEqual(ns['finish_message']([{'status': 'ok'}], '/z/a.zip'), expected(1, 1, 0, 0, 'FixtureBuilder.log', '/z/a.zip', tilde=True))


class InventorFinish(unittest.TestCase):
    def test_python_runner_prints_outcome_next_step_and_path(self):
        module = inventor_base.generated(inventor_base.SAMPLE)
        design = {'id': 'FAIL', 'ops': copy.deepcopy(module.DESIGNS[0]['ops'][:2])}
        app = inventor_base.mock.Application(design)
        app.fail_method = 'ExtrudeFeatures.Add'
        revealed = []
        with __import__('tempfile').TemporaryDirectory(dir=inventor_base.LANE_TMP) as directory:
            out = io.StringIO()
            with contextlib.redirect_stdout(out), umock.patch('subprocess.Popen', lambda *a, **k: revealed.append(a)):
                module.run(app, directory, [design, {'id': 'NEXT', 'scripted': False, 'why_not': 'x', 'ops': []}])
            zip_path = next(Path(directory).rglob('*.zip'))
        text = expected(2, 0, 1, 1, 'run.log', zip_path, attach=True)
        self.assertIn(text, out.getvalue())
        self.assertEqual(revealed, [])  # redirected output: unattended, so no Explorer window

    def test_unattended_detection(self):
        module = inventor_base.generated(inventor_base.SAMPLE)
        with umock.patch.dict(os.environ, {'FIXTURE_UNATTENDED': '1'}), umock.patch('sys.stdout.isatty', create=True, return_value=True):
            self.assertTrue(module.unattended())
        with umock.patch.dict(os.environ, {'FIXTURE_UNATTENDED': ''}):
            self.assertTrue(module.unattended(True))
            with umock.patch('sys.stdout', types.SimpleNamespace(isatty=lambda: True)):
                self.assertFalse(module.unattended())
            with umock.patch('sys.stdout', types.SimpleNamespace(isatty=lambda: False)):
                self.assertTrue(module.unattended())

    def start_inventor(self, running, unattended):
        script = next(t for p, t in inventor_base.emitter.emit(inventor_base.SAMPLE).items() if p.endswith('.py'))
        script = script.replace('def run(app, output, designs=None):', 'def run(app, output, designs=None):\n    return None\ndef _unused(app, output, designs=None):', 1)
        app = types.SimpleNamespace(Visible='untouched')
        def active(name):
            if running:
                return app
            raise OSError('not running')
        client = types.SimpleNamespace(GetActiveObject=active, Dispatch=lambda name: app,
                                       gencache=types.SimpleNamespace(EnsureDispatch=lambda a: a))
        modules = {'win32com': types.SimpleNamespace(client=client), 'win32com.client': client}
        with umock.patch.dict(sys.modules, modules), umock.patch.dict(os.environ, {'FIXTURE_UNATTENDED': '1' if unattended else ''}), \
                umock.patch('sys.argv', ['x']), umock.patch('sys.stdout', types.SimpleNamespace(isatty=lambda: True, write=lambda t: 0, flush=lambda: None)):
            exec(compile(script, 'build_inventor.py', 'exec'), {'__name__': '__main__'})
        return app.Visible

    def test_inventor_started_by_the_script_is_hidden_only_when_unattended(self):
        self.assertIs(self.start_inventor(running=False, unattended=True), False)
        self.assertIs(self.start_inventor(running=False, unattended=False), True)

    def test_a_running_inventor_is_never_touched(self):
        self.assertEqual(self.start_inventor(running=True, unattended=True), 'untouched')
        self.assertEqual(self.start_inventor(running=True, unattended=False), 'untouched')

    def test_vb_rule_keeps_msgbox_call_shape_and_gates_the_reveal(self):
        vb = next(t for p, t in inventor_base.emitter.emit(inventor_base.SAMPLE).items() if p.endswith('.vb'))
        self.assertIn('MsgBox(finishText, MsgBoxStyle.Information, "Inventor fixtures")', vb)
        self.assertIn('" recipe" & If(total = 1, "", "s") & ": " & CStr(built) & " built, " & CStr(failed) & " failed, " '
                      '& CStr(notScripted) & " not scripted (details in run.log)." & vbLf & If(extra <> "", extra & vbLf, "") '
                      '& "Attach this file in the DM:" & vbLf & zipPath', vb)
        reveal = vb.index('Process.Start("explorer.exe"')
        self.assertIn('If Not unattended Then', vb[reveal - 700:reveal])
        self.assertIn('Dim unattended As Boolean = sharedFolder OrElse (If(System.Environment.GetEnvironmentVariable("FIXTURE_UNATTENDED"), "").Trim() = "1")', vb)
        self.assertLess(reveal, vb.index('MsgBox(finishText'))
        self.assertLess(vb.index('MsgBox(finishText'), vb.index('End Sub', reveal))  # the box sits inside the same gate
        self.assertEqual(vb[vb.index('MsgBox(finishText'):].split('End If')[0].count('End If'), 0)


class FreeCADFinish(unittest.TestCase):
    def test_message_and_headless_run_has_no_reveal(self):
        source = emit_freecad.emit(core.load_specs())['builders/dist/freecad/build_freecad.py']
        scope = {'FIXTURE_NO_MAIN': True, '__name__': 'fc_runtime'}
        exec(compile(source, 'build_freecad.py', 'exec'), scope)
        rows = [{'status': 'ok'}] * 9 + [{'status': 'failed'}]
        self.assertEqual(scope['finish_message'](rows, Path('/o/FreeCAD-1-2.zip')),
                         expected(10, 9, 1, 0, 'run.log', '/o/FreeCAD-1-2.zip'))
        # A person who ran it gets the Desktop hand-off; an unattended run only the plain message (see test_handoff_python).
        self.assertIn("finish_message(results, zip_path)", source)
        self.assertIn("Attach this file in the DM:", source)


class OnshapeFinish(unittest.TestCase):
    def test_message_names_results_json(self):
        source = (ROOT / 'builders/dist/onshape/build_onshape.py').read_text()
        scope = {'__name__': 'x'}
        exec(compile(source, 'build_onshape.py', 'exec'), scope)
        rows = [{'status': 'ok'}, {'status': 'not_scripted'}]
        self.assertEqual(scope['finish_message'](rows, Path('/o/results.json')),
                         '2 recipes: 1 built, 0 failed, 1 not scripted (details in run.log).\n'
                         'Next: send this file to Dutchy in a Discord direct message:\n/o/results.json')


class SolidEdgeFinish(unittest.TestCase):
    def test_powershell_prints_outcome_next_step_zip_and_gates_the_reveal(self):
        # The console script and the exe share the VB host (builders/gen/solidedge_host.vb): it counts the rows, names the
        # zip and selects it in Explorer for a person only. The console shows the zip path with user folders hidden.
        ps = (ROOT / 'builders/dist/solidedge/build_solidedge.ps1').read_text()
        host = (ROOT / 'builders/gen/solidedge_host.vb').read_text()
        self.assertIn(host, ps)
        self.assertIn('" built, " & CStr(rows.Length - built - notScripted) & " failed, " & CStr(notScripted) & " not scripted (details in FixtureBuilder.log)."', host)
        for text in ("Write-Output 'Next: attach this zip in your Discord direct message to Dutchy:'",
                     'Write-Output (Hide-PrivatePath ([SolidEdgeFixtureHost]::HandedOver))'):
            self.assertIn(text, ps)
        self.assertIn('System.Diagnostics.Process.Start("explorer.exe", "/select,""" & HandedOver & """")', host)
        self.assertIn('Environment.GetEnvironmentVariable("FIXTURE_UNATTENDED") = "1"', host)
        self.assertLess(host.index('If Unattended() OrElse HandedOver = "" Then Return'), host.index('Process.Start("explorer.exe"'))
        # it attaches to the Solid Edge the person started: never starts, shows or hides it
        self.assertNotRegex(host + ps[ps.index('[SolidEdgeFixtureHost]::Launch('):], r'(?i)\.Visible|CreateObject\("SolidEdge|Start-Process -FilePath .SolidEdge')
        # a redirected console (a scheduled operator run on a shared PC) counts as unattended before anything is copied or shown
        gate = ps.index('[SolidEdgeFixtureHost]::ShowZip()')
        unattended = ps.index("if ($Unattended -or [Console]::IsOutputRedirected -or [Console]::IsInputRedirected) { $env:FIXTURE_UNATTENDED = '1' }")
        self.assertLess(unattended, ps.index('[SolidEdgeFixtureHost]::Launch('))
        self.assertLess(ps.index('Write-Output (Hide-PrivatePath ([SolidEdgeFixtureHost]::HandedOver))'), gate)

if __name__ == '__main__':
    unittest.main()
