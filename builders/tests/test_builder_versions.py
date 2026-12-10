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
