"""The one-zip Inventor builder package: pins, zip layout, reproducibility, Run.bat content. No network, no Windows."""
import hashlib
import io
import re
import sys
import tempfile
import unittest
import zipfile
from pathlib import Path
from unittest.mock import patch

ROOT = Path(__file__).resolve().parents[2]
sys.path.insert(0, str(ROOT / 'builders/package'))
import inventor_bundle as bundle  # noqa: E402

VERSION = '2026.11.24.3'


def fake_python_zip():
    buffer = io.BytesIO()
    with zipfile.ZipFile(buffer, 'w') as archive:
        archive.writestr('python.exe', b'MZ python')
        archive.writestr('python312.dll', b'dll')
        archive.writestr('python312._pth', b'python312.zip\n.\n#import site\n')
        archive.writestr('LICENSE.txt', b'PSF licence text')
    return buffer.getvalue()


def fake_wheel():
    buffer = io.BytesIO()
    with zipfile.ZipFile(buffer, 'w') as archive:
        archive.writestr('win32/win32api.pyd', b'pyd')
        archive.writestr('win32com/client/__init__.py', b'')
        archive.writestr('pywin32_system32/pythoncom312.dll', b'com')
        archive.writestr('pywin32_system32/pywintypes312.dll', b'types')
        archive.writestr('__pycache__/x.cpython-312.pyc', b'skipped')
        for source, _ in bundle.WHEEL_LICENCES:
            archive.writestr(source, b'licence ' + source.encode())
    return buffer.getvalue()


def assembled(run_bat='@echo off\nexit /b\n'):
    return bundle.assemble(fake_python_zip(), fake_wheel(), 'BUILDER_VERSION = "%s"\n' % VERSION, run_bat, VERSION)


class PinTests(unittest.TestCase):
    def test_pins_are_exact(self):
        self.assertEqual(bundle.PYTHON['version'], '3.12.10')
        self.assertEqual(bundle.PYWIN32['version'], '312')
        for pin in bundle.PINS:
            self.assertRegex(pin['sha256'], r'\A[0-9a-f]{64}\Z')
            self.assertTrue(pin['url'].startswith('https://'))
            self.assertTrue(pin['url'].endswith('/' + pin['file']))
        self.assertIn('cp312-cp312-win_amd64', bundle.PYWIN32['file'])
        self.assertIn('embed-amd64', bundle.PYTHON['file'])

    def test_download_with_the_wrong_hash_is_refused_and_not_cached(self):
        pin = dict(bundle.PYTHON)

        class Response(io.BytesIO):
            def __enter__(self):
                return self

            def __exit__(self, *args):
                return False

        with tempfile.TemporaryDirectory() as cache, patch.object(bundle.urllib.request, 'urlopen', return_value=Response(b'tampered')):
            with self.assertRaisesRegex(ValueError, 'sha256'):
                bundle.fetch(pin, cache)
            self.assertEqual(list(Path(cache).iterdir()), [])

    def test_good_download_is_cached_and_reused_and_a_damaged_cache_is_refetched(self):
        data = b'pinned bytes'
        pin = dict(bundle.PYTHON, sha256=hashlib.sha256(data).hexdigest())
        calls = []

        class Response(io.BytesIO):
            def __enter__(self):
                return self

            def __exit__(self, *args):
                return False

        def opener(*args, **kwargs):
            calls.append(args)
            return Response(data)

        with tempfile.TemporaryDirectory() as cache, patch.object(bundle.urllib.request, 'urlopen', side_effect=opener):
            self.assertEqual(bundle.fetch(pin, cache), data)
            self.assertEqual(bundle.fetch(pin, cache), data)
            self.assertEqual(len(calls), 1, 'second call must come from the cache')
            (next(Path(cache).iterdir())).write_bytes(b'damaged')
            self.assertEqual(bundle.fetch(pin, cache), data)
            self.assertEqual(len(calls), 2)

    def test_builder_version_is_read_from_the_shipped_script(self):
        self.assertRegex(bundle.builder_version(), r'\A\d{4}\.\d{2}\.\d{2}\.\d+\Z')
        self.assertTrue(bundle.BUILDER.is_file())


class LayoutTests(unittest.TestCase):
    def setUp(self):
        self.data = assembled()
        self.archive = zipfile.ZipFile(io.BytesIO(self.data))
        self.names = self.archive.namelist()

    def test_top_level_is_run_bat_builder_python_and_licences(self):
        self.assertEqual(sorted({name.split('/')[0] for name in self.names}),
                         ['LICENSES', 'README.txt', 'Run.bat', 'build_inventor.py', 'python'])

    def test_python_has_pywin32_preinstalled_and_a_pth_that_finds_it(self):
        for name in ('python/python.exe', 'python/python312.dll', 'python/Lib/site-packages/win32/win32api.pyd',
                     'python/Lib/site-packages/win32com/client/__init__.py',
                     'python/pythoncom312.dll', 'python/pywintypes312.dll'):
            self.assertIn(name, self.names)
        self.assertFalse([name for name in self.names if name.endswith('.pyc')])
        # the COM wrapper cache lives inside the folder, not in %TEMP%
        self.assertIn('python/Lib/site-packages/win32com/gen_py/__init__.py', self.names)
        pth = self.archive.read('python/python312._pth').decode('ascii').split('\r\n')
        for line in (r'Lib\site-packages', r'Lib\site-packages\win32', r'Lib\site-packages\win32\lib', 'import site'):
            self.assertIn(line, pth)
        self.assertNotIn('#import site', pth)

    def test_licences_and_notice_ship_inside(self):
        for name in ('LICENSES/Python-LICENSE.txt', 'LICENSES/NOTICE.txt', 'LICENSES/pywin32-License.txt'):
            self.assertIn(name, self.names)
        notice = self.archive.read('LICENSES/NOTICE.txt').decode()
        for pin in bundle.PINS:
            self.assertIn(pin['sha256'], notice)
            self.assertIn(pin['file'], notice)
            self.assertIn(pin['url'], notice)

    def test_reproducible(self):
        self.assertEqual(self.data, assembled())
        for info in self.archive.infolist():
            self.assertEqual(info.date_time, (1980, 1, 1, 0, 0, 0))
        self.assertEqual(self.names, sorted(self.names))

    def test_run_bat_is_crlf_ascii(self):
        raw = self.archive.read('Run.bat')
        raw.decode('ascii')
        self.assertNotRegex(raw.decode(), r'(?<!\r)\n')


class FilesInTheRepoTests(unittest.TestCase):
    def setUp(self):
        self.bat = bundle.RUN_BAT.read_text(encoding='ascii')

    def test_run_bat_checks_inventor_first_and_says_so_plainly(self):
        self.assertIn('Start Inventor first, then run this again.', self.bat)
        check = self.bat.index('tasklist /FI "IMAGENAME eq Inventor.exe"')
        self.assertLess(check, self.bat.index('"%PYEXE%" -B'))
        self.assertIn('pause', self.bat)

    def test_run_bat_runs_the_bundled_python_with_results_next_to_it(self):
        self.assertIn(r'set "PYEXE=%HERE%python\python.exe"', self.bat)
        self.assertIn(r'set "OUT=%HERE%results"', self.bat)
        self.assertIn('"%PYEXE%" -B -X utf8 "%SCRIPT%" "%OUT%"', self.bat)
        self.assertRegex(self.bat, r'cd /d "%~dp0"')

    def test_run_bat_opens_explorer_on_the_zip_the_builder_reports(self):
        self.assertIn('explorer /select,"%LAST%"', self.bat)
        self.assertIn('.zip', self.bat)
        self.assertIn('if not exist "%LAST%" goto :failed', self.bat)

    def test_run_bat_needs_no_admin_and_writes_nothing_outside_the_folder(self):
        lowered = self.bat.lower()
        for word in ('runas', 'reg add', 'setx', 'pip ', 'curl', 'bitsadmin', 'invoke-webrequest', '%temp%', '%appdata%', '%userprofile%'):
            self.assertNotIn(word, lowered)
        # every file it writes is under %HERE%
        for target in re.findall(r'> "([^"]+)"|mkdir "([^"]+)"', self.bat):
            self.assertTrue(any(part.startswith(('%NOTE%', '%OUT%')) for part in target if part), target)

    def test_run_bat_is_ascii_only(self):
        self.bat.encode('ascii')

    def test_repo_run_bat_ships_unchanged_in_the_zip(self):
        packed = zipfile.ZipFile(io.BytesIO(assembled(self.bat))).read('Run.bat').decode('ascii')
        self.assertEqual(packed.replace('\r\n', '\n'), self.bat.replace('\r\n', '\n'))

    def test_the_guide_has_the_download_unzip_run_route_and_keeps_the_others(self):
        guide = (ROOT / 'builders/docs/inventor.md').read_text()
        self.assertIn('https://fixtures.dutchmancad.xyz/builders/inventor/Inventor-builder-latest.zip', guide)
        self.assertIn('Run.bat', guide)
        self.assertIn('build_inventor.vb', guide)
        self.assertIn('build_inventor.py', guide)

    def test_third_party_notice_lists_the_pins(self):
        notice = (ROOT / 'builders/package/THIRD-PARTY.md').read_text()
        for pin in bundle.PINS:
            self.assertIn(pin['sha256'], notice)
            self.assertIn(pin['url'], notice)

    def test_deploy_builds_serves_and_smoke_checks_the_zip(self):
        deploy = (ROOT / 'portal/deploy/deploy.sh').read_text()
        self.assertIn('builders/package/inventor_bundle.py', deploy)
        self.assertIn('inventor-bundle', deploy)  # the download cache on the deploy host
        self.assertIn("--exclude '/inventor/Inventor-builder-*.zip'", deploy)
        smoke = (ROOT / 'portal/deploy/smoke-public.sh').read_text()
        self.assertIn('/builders/inventor/Inventor-builder-latest.zip', smoke)


if __name__ == '__main__':
    unittest.main()
