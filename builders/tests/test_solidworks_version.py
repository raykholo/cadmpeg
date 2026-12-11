"""The SolidWorks builder version carries the real build date, never a future one (our rule, 2026-11-21)."""
import datetime
import pathlib
import sys
import unittest

sys.path.insert(0, str(pathlib.Path(__file__).resolve().parents[1] / 'gen'))
import emit_solidworks as sw  # noqa: E402

DIST = pathlib.Path(__file__).resolve().parents[1] / 'dist' / 'solidworks'


class VersionDateTests(unittest.TestCase):
    def test_current_version_is_not_dated_in_the_future(self):
        sw.check_version_date()

    def test_future_date_is_refused(self):
        with self.assertRaisesRegex(ValueError, 'dated in the future'):
            sw.check_version_date('2026.12.01.1', today=datetime.date(2026, 11, 30), last_published='2026.11.30.1')

    def test_today_and_past_are_accepted(self):
        today = datetime.date(2026, 11, 30)
        self.assertEqual(sw.check_version_date('2026.11.30.4', today=today, last_published='2026.11.29.2'), today)
        sw.check_version_date('2026.11.29.2', today=today, last_published='2026.11.29.2')

    def test_the_date_published_ahead_stays_allowed_so_versions_never_go_backwards(self):
        sw.check_version_date('2026.11.22.3', today=datetime.date(2026, 11, 21), last_published='2026.11.22.2')
        with self.assertRaisesRegex(ValueError, 'dated in the future'):
            sw.check_version_date('2026.11.23.1', today=datetime.date(2026, 11, 21), last_published='2026.11.22.2')
        with self.assertRaisesRegex(ValueError, 'goes backwards'):
            sw.check_version_date('2026.11.21.4', today=datetime.date(2026, 11, 21), last_published='2026.11.22.2')

    def test_next_version_continues_on_the_last_published_date(self):
        # Still 11-21, and tomorrow (11-22) itself: continue from .2, never restart at .1.
        self.assertEqual(sw.next_version('2026.11.22.2', today=datetime.date(2026, 11, 21)), '2026.11.22.3')
        self.assertEqual(sw.next_version('2026.11.22.2', today=datetime.date(2026, 11, 22)), '2026.11.22.3')

    def test_next_version_restarts_at_one_on_a_later_date(self):
        self.assertEqual(sw.next_version('2026.11.22.5', today=datetime.date(2026, 11, 23)), '2026.11.23.1')

    def test_malformed_version_is_refused(self):
        for bad in ('2026.11.22', '2026.11.22.x', 'v1'):
            with self.assertRaises(ValueError):
                sw.check_version_date(bad, today=datetime.date(2026, 11, 22), last_published='2026.11.22.2')

    def test_cli_prints_the_next_version(self):
        import subprocess
        out = subprocess.run([sys.executable, str(pathlib.Path(sw.__file__)), '--next-version'], capture_output=True, text=True, check=True)
        self.assertEqual(out.stdout.strip(), sw.next_version())

    def test_one_version_in_every_artifact(self):
        self.assertNotIn('@@BUILDER_VERSION@@', (DIST / 'FixtureBuilder.bas').read_text(encoding='utf-8'))
        self.assertIn('BUILDER_VERSION As String = "%s"' % sw.BUILDER_VERSION, (DIST / 'FixtureBuilder.bas').read_text(encoding='utf-8'))
        self.assertIn("BUILDER_VERSION = '%s'" % sw.BUILDER_VERSION, (DIST / 'build_solidworks.py').read_text(encoding='utf-8'))
        self.assertNotIn('@@BUILDER_VERSION@@', (DIST / 'build_solidworks.py').read_text(encoding='utf-8'))


if __name__ == '__main__':
    unittest.main()


class VersionPin(unittest.TestCase):
    def test_release_follows_last_published(self):
        self.assertGreater(tuple(map(int, sw.BUILDER_VERSION.split('.'))),
                           tuple(map(int, sw.LAST_PUBLISHED.split('.'))))



class TempFolderNotice(unittest.TestCase):
    NOTICE = "SolidWorks also records its Windows temp folder (under your user profile) in each native file; we keep native files private and publish only STEP and files we've checked clean."

    def test_every_run_logs_the_notice_and_no_option_is_touched(self):
        root = pathlib.Path(__file__).resolve().parents[1]
        for path in ('gen/emit_solidworks.py', 'gen/emit_solidworks_drawings.py', 'dist/solidworks/FixtureBuilder.bas', 'dist/solidworks/FixtureDrawings.bas',
                     'dist/solidworks/build_solidworks.py', 'dist/solidworks/build_solidworks_drawings.py'):
            text = (root / path).read_text(encoding='utf-8')
            self.assertIn(self.NOTICE, text, path)
            self.assertNotIn('SetUserPreferenceStringValue', text, path)
            self.assertNotIn('_swtemp', text, path)
        self.assertIn(self.NOTICE, (root / 'docs' / 'solidworks.md').read_text(encoding='utf-8'))


class MergeMainTests(unittest.TestCase):
    """Exercise real local merges without fetching from a network remote."""

    def scenario(self, handwritten):
        import os
        import subprocess
        import tempfile
        from unittest.mock import patch
        from builders.tools import merge_main as helper

        scratch = pathlib.Path(__file__).resolve().parents[2] / '.lane'
        scratch.mkdir(exist_ok=True)
        with tempfile.TemporaryDirectory(dir=scratch) as folder:
            root = pathlib.Path(folder)
            env = dict(os.environ, GIT_CONFIG_NOSYSTEM='1',
                       GIT_AUTHOR_NAME='Test', GIT_AUTHOR_EMAIL='test@example.invalid',
                       GIT_COMMITTER_NAME='Test', GIT_COMMITTER_EMAIL='test@example.invalid')

            def git(*args):
                return subprocess.run(['git', *args], cwd=root, env=env, check=True,
                                      capture_output=True, text=True)

            git('init', '-b', 'main')
            git('config', 'commit.gpgsign', 'false')
            target = root / ('source.txt' if handwritten else 'builders/COVERAGE.md')
            target.parent.mkdir(parents=True, exist_ok=True)
            target.write_text('base\n')
            git('add', '.')
            git('commit', '-m', 'base')
            git('branch', 'builder')
            target.write_text('main\n')
            git('commit', '-am', 'main change')
            git('remote', 'add', 'origin', str(root))
            git('checkout', 'builder')
            target.write_text('builder\n')
            git('commit', '-am', 'builder change')
            head = git('rev-parse', 'HEAD').stdout
            original_run = subprocess.run

            def run(command, **kwargs):
                if command[:2] == [sys.executable, 'builders/gen/generate.py']:
                    target.write_text('regenerated\n')
                    return subprocess.CompletedProcess(command, 0)
                return original_run(command, **kwargs)

            with patch.dict(os.environ, env), \
                    patch.object(helper.subprocess, 'run', side_effect=run), \
                    patch.object(helper, 'report') as report:
                result = helper.merge_main(root)
            self.assertEqual(result, int(handwritten))
            self.assertEqual(bool(helper.paths(root, 'diff', '--name-only', '--diff-filter=U', '-z')),
                             handwritten)
            self.assertEqual(git('rev-parse', 'HEAD').stdout, head)
            if handwritten:
                report.assert_not_called()
            else:
                report.assert_called_once_with(root)
                self.assertEqual(git('show', ':builders/COVERAGE.md').stdout, 'regenerated\n')

    def test_generated_conflict_is_regenerated_and_staged(self):
        self.scenario(False)

    def test_handwritten_conflict_stops(self):
        self.scenario(True)

    def test_release_report_checks_vb_source(self):
        import contextlib
        import io
        from unittest.mock import patch
        from builders.tools import merge_main as helper
        from builders.gen import core
        emitter = core.load_emitter('solidedge')
        changed = ['builders/dist/solidedge/FixtureBuilder.vb']
        output = io.StringIO()
        with patch.object(helper, 'paths', return_value=changed), \
                contextlib.redirect_stdout(output):
            helper.report(pathlib.Path('.'))
        self.assertIn('BUILDER_VERSION=' + emitter.BUILDER_VERSION, output.getvalue())
        self.assertIn('next_version()=' + emitter.next_version(), output.getvalue())
        self.assertIn('required (.vb source changed)', output.getvalue())
        output = io.StringIO()
        with patch.object(helper, 'paths', return_value=[]), \
                contextlib.redirect_stdout(output):
            helper.report(pathlib.Path('.'))
        self.assertIn('not required', output.getvalue())
