"""One version rule for every Fixture Builder (our rule, 2026-11-21): the date is real, never in the future."""
import datetime
import pathlib
import re
import sys
import unittest

ROOT = pathlib.Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT / 'gen'))
import emit_fusion  # noqa: E402
import emit_inventor  # noqa: E402
import version_guard as vg  # noqa: E402

D = datetime.date


class VersionGuardTests(unittest.TestCase):
    def test_future_date_is_refused(self):
        with self.assertRaisesRegex(ValueError, 'dated in the future'):
            vg.check_version_date('2026.12.01.1', '2026.11.30.1', today=D(2026, 11, 30))

    def test_behind_last_published_is_refused(self):
        with self.assertRaisesRegex(ValueError, 'goes backwards'):
            vg.check_version_date('2026.11.30.1', '2026.11.30.3', today=D(2026, 11, 30))
        with self.assertRaisesRegex(ValueError, 'goes backwards'):
            vg.check_version_date('2026.11.29.9', '2026.11.30.1', today=D(2026, 11, 30))

    def test_same_day_counter_plus_one(self):
        self.assertEqual(vg.next_version('2026.11.21.1', today=D(2026, 11, 21)), '2026.11.21.2')

    def test_later_day_restarts_at_one(self):
        self.assertEqual(vg.next_version('2026.11.21.4', today=D(2026, 11, 22)), '2026.11.22.1')

    def test_last_published_ahead_of_today_wins(self):
        self.assertEqual(vg.next_version('2026.11.22.3', today=D(2026, 11, 21)), '2026.11.22.4')
        vg.check_version_date('2026.11.22.3', '2026.11.22.3', today=D(2026, 11, 21))

    def test_today_utc_is_used(self):
        self.assertEqual(vg.today_utc(), datetime.datetime.now(datetime.timezone.utc).date())
        self.assertEqual(vg.next_version('2000.01.01.1'), vg.today_utc().strftime('%Y.%m.%d') + '.1')

    def test_malformed_version_is_refused(self):
        with self.assertRaisesRegex(ValueError, 'YYYY.MM.DD.N'):
            vg.parse_version('2026.11.21')


class CommittedVersionTests(unittest.TestCase):
    def check_case(self, changed, bumped, app='fusion', strict=True):
        import subprocess
        import tempfile
        lane = ROOT.parent / '.lane'
        lane.mkdir(exist_ok=True)
        with tempfile.TemporaryDirectory(dir=lane) as directory:
            repo = pathlib.Path(directory)

            def git(*args):
                return subprocess.check_output(['git', '-C', directory, *args], stderr=subprocess.DEVNULL).decode().strip()

            git('init', '-q')
            git('config', 'user.email', 'test@example.invalid')
            git('config', 'user.name', 'Version test')
            git('config', 'commit.gpgsign', 'false')
            today = vg.today_utc()
            published = today.strftime('%Y.%m.%d') + '.1'
            base_version = published if app in ('solidworks', 'solidedge') and strict else vg.next_version(published, today)
            head_version = vg.next_version(base_version, today) if bumped else base_version
            generator = repo / 'builders/gen' / ('emit_' + app + '.py')
            generator.parent.mkdir(parents=True)
            dist = repo / 'builders/dist' / app / 'builder.txt'
            dist.parent.mkdir(parents=True)
            generator.write_text(f'BUILDER_VERSION = {base_version!r}\nLAST_PUBLISHED = {published!r}\n')
            dist.write_text('base')
            git('add', '.')
            git('commit', '-qm', 'base')
            base = git('rev-parse', 'HEAD')
            if changed:
                dist.write_text('changed')
            # A strict builder must use exactly the version after LAST_PUBLISHED.
            generator.write_text(f'BUILDER_VERSION = {head_version!r}\nLAST_PUBLISHED = {published!r}\n')
            git('add', '.')
            git('commit', '--allow-empty', '-qm', 'head')
            errors = vg.check_committed_dist(repo, base, today=today)
            if errors:
                self.assertIn(app, errors[0])
                self.assertIn(base_version, errors[0])
                self.assertIn(head_version, errors[0])
                self.assertIn('next_version()', errors[0])
            return errors

    def test_changed_same_version_fails(self):
        for app in ('fusion', 'solidworks', 'solidedge'):
            with self.subTest(app=app):
                self.assertTrue(self.check_case(True, False, app))

    def test_changed_bumped_version_passes(self):
        for app in ('fusion', 'solidworks', 'solidedge'):
            with self.subTest(app=app):
                self.assertFalse(self.check_case(True, True, app))

    def test_unchanged_passes(self):
        self.assertFalse(self.check_case(False, False))

    def test_strict_publication_rule_is_preserved(self):
        for app in ('solidworks', 'solidedge'):
            with self.subTest(app=app):
                self.assertTrue(self.check_case(True, True, app, strict=False))

    def test_missing_base_skips(self):
        import contextlib
        import io
        output = io.StringIO()
        with contextlib.redirect_stdout(output):
            self.assertEqual(vg.check_committed_dist(ROOT.parent, 'refs/heads/missing-version-test-base'), [])
        self.assertIn('skipped; no base commit', output.getvalue())


class GeneratedBuilderTests(unittest.TestCase):
    def read(self, relative):
        return (ROOT / 'dist' / relative).read_text(encoding='utf-8')

    def test_fusion_dist_carries_generator_version(self):
        version = emit_fusion.BUILDER_VERSION
        vg.check_version_date(version, emit_fusion.LAST_PUBLISHED)
        for name in ('fusion/fixture_job.py', 'fusion/FixtureBuilder/FixtureBuilder.py'):
            self.assertIn("BUILDER_VERSION = '%s'" % version, self.read(name))
            self.assertNotIn('@@BUILDER_VERSION@@', self.read(name))

    def test_inventor_dist_carries_generator_version(self):
        version = emit_inventor.BUILDER_VERSION
        vg.check_version_date(version, emit_inventor.LAST_PUBLISHED)
        self.assertIn('BUILDER_VERSION = "%s"' % version, self.read('inventor/build_inventor.py'))
        self.assertIn('Private Const BuilderVersion As String = "%s"' % version, self.read('inventor/build_inventor.vb'))
        for name in ('inventor/build_inventor.py', 'inventor/build_inventor.vb'):
            self.assertNotIn('@@BUILDER_VERSION@@', self.read(name))

    def test_generators_refuse_a_future_version(self):
        for module in (emit_fusion, emit_inventor):
            saved = module.BUILDER_VERSION
            module.BUILDER_VERSION = '2999.01.01.1'
            try:
                with self.assertRaisesRegex(ValueError, 'dated in the future'):
                    module.emit([])
            finally:
                module.BUILDER_VERSION = saved

    def test_no_dist_file_is_dated_in_the_future(self):
        today = vg.today_utc()
        for path in (ROOT / 'dist').rglob('*'):
            if path.suffix in ('.py', '.vb'):
                for found in re.findall(r"BUILDER_VERSION = ['\"](\d{4}\.\d\d\.\d\d\.\d+)", path.read_text(encoding='utf-8')):
                    vg.check_version_date(found, found, today=today)


if __name__ == '__main__':
    unittest.main()
