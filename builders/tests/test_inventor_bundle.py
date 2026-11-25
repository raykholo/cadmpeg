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

VERSION = '2026.11.25.1'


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
        for name in ('win32/License.txt', 'pythonwin/Scintilla/License.txt', 'adodbapi/license.txt',
                     'com/win32comext/mapi/src/MAPIStubLibrary/LICENSE', 'pythonwin/pywin/idle/LICENSE.txt'):
            archive.writestr('pywin32-312.dist-info/licenses/' + name, b'licence ' + name.encode())
        archive.writestr('win32comext/mapi/NOTICE.md', b'mapi notice')
    return buffer.getvalue()


def assembled(run_bat='@echo off\nexit /b\n'):
    return bundle.assemble(fake_python_zip(), fake_wheel(), b'third party licences', 'BUILDER_VERSION = "%s"\n' % VERSION, run_bat, VERSION)


class PinTests(unittest.TestCase):
    def test_pins_are_exact(self):
        self.assertEqual(bundle.PYTHON['version'], '3.12.10')
        self.assertEqual(bundle.PYWIN32['version'], '312')
        for pin in bundle.PINS:
            self.assertRegex(pin['sha256'], r'\A[0-9a-f]{64}\Z')
            self.assertTrue(pin['url'].startswith('https://'))
            self.assertIn(pin['url'].rsplit('/', 1)[1], pin['file'])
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
        for name in ('LICENSES/Python-LICENSE.txt', 'LICENSES/Python-third-party-licenses.rst', 'LICENSES/NOTICE.txt',
                     'LICENSES/pywin32/win32/License.txt', 'LICENSES/pywin32/adodbapi/license.txt',
                     'LICENSES/pywin32/pythonwin/Scintilla/License.txt', 'LICENSES/pywin32/win32comext/mapi/NOTICE.md'):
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


class CacheTests(unittest.TestCase):
    def test_a_failed_write_leaves_no_temporary_file(self):
        data = b'pinned bytes'
        pin = dict(bundle.PYTHON, sha256=hashlib.sha256(data).hexdigest())

        class Response(io.BytesIO):
            def __enter__(self):
                return self

            def __exit__(self, *args):
                return False

        with tempfile.TemporaryDirectory() as cache, patch.object(bundle.urllib.request, 'urlopen', return_value=Response(data)), \
                patch.object(bundle.os, 'replace', side_effect=OSError('disk full')):
            with self.assertRaises(OSError):
                bundle.fetch(pin, cache)
            self.assertEqual(list(Path(cache).iterdir()), [])


class RealArchiveTests(unittest.TestCase):
    """Builds against the real cached downloads when they are there (the deploy host's cache), else skips."""

    def setUp(self):
        import os
        cache = Path(os.environ.get('FIXTURES_BUILD_CACHE', Path.home() / '.cache/fixtures-build')) / 'inventor-bundle'
        self.blobs = []
        for pin in bundle.PINS:
            found = list(cache.glob(pin['sha256'][:12] + '-' + pin['file']))
            if not found or bundle.sha256_of(found[0].read_bytes()) != pin['sha256']:
                self.skipTest('pinned downloads are not in ' + str(cache))
            self.blobs.append(found[0].read_bytes())

    def test_every_licence_path_the_notice_names_exists_and_every_dll_is_named(self):
        data = bundle.assemble(*self.blobs, 'BUILDER_VERSION = "%s"\n' % VERSION, bundle.RUN_BAT.read_text(encoding='ascii'), VERSION)
        archive = zipfile.ZipFile(io.BytesIO(data))
        names = set(archive.namelist())
        notice = archive.read('LICENSES/NOTICE.txt').decode()
        paths = re.findall(r'LICENSES/[A-Za-z0-9_./-]+', ' '.join(line for line in notice.splitlines() if line.strip().startswith('texts:')))
        self.assertTrue(paths)
        for path in paths:
            self.assertIn(path, names)
        # every top-level DLL of the Python package (and pywin32's two) is covered by a named library
        for name in sorted(names):
            parts = name.split('/')
            if len(parts) == 2 and parts[0] == 'python' and parts[1].endswith('.dll'):
                stem = parts[1][:-4]
                self.assertIn(stem, notice, name)
        for library in ('OpenSSL', 'libffi', 'sqlite', 'SQLite', 'expat', 'zlib', 'libmpdec', 'bzip2', 'Scintilla', 'MAPI'):
            self.assertIn(library, notice)
        for pin in bundle.PINS:
            self.assertIn(pin['sha256'], notice)


class FilesInTheRepoTests(unittest.TestCase):
    def setUp(self):
        self.bat = bundle.RUN_BAT.read_text(encoding='ascii')

    def test_run_bat_checks_inventor_first_and_says_so_plainly(self):
        self.assertIn('Start Inventor first, then run this again.', self.bat)
        check = self.bat.index('tasklist /FI "IMAGENAME eq Inventor.exe"')
        self.assertLess(check, self.bat.index('"%PYEXE%" -B'))
        self.assertIn('pause', self.bat)

    def test_run_bat_runs_the_bundled_python_with_results_in_the_public_folder(self):
        self.assertIn(r'set "PYEXE=%HERE%python\python.exe"', self.bat)
        self.assertIn(r'set "OUT=%PUBLIC%\FixtureOut"', self.bat)   # outside the user profile: the builder refuses a folder with the user's name in it
        self.assertIn('"%PYEXE%" -B -X utf8 "%SCRIPT%" "%OUT%"', self.bat)
        self.assertIn('pushd "%~dp0"', self.bat)  # works on a UNC path too
        self.assertNotIn('cd /d', self.bat)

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

    def test_run_bat_survives_a_folder_with_a_space_and_ampersand(self):
        folder = 'C:\\Users\\a b & c ^ d\\'
        variables = {'HERE': folder}
        for line in self.bat.splitlines():
            found = re.match(r'set "(\w+)=(.*)"$', line)
            if found:
                variables[found.group(1)] = re.sub(r'%(\w+)%', lambda m: variables.get(m.group(1), m.group(0)), found.group(2).replace('%~dp0', folder))
        for line in self.bat.splitlines():
            if line.lower().startswith(('rem ', 'set "', ':')):
                continue
            expanded = re.sub(r'%(\w+)%', lambda m: variables.get(m.group(1), m.group(0)), line.replace('%~dp0', folder))
            # whatever the path put into the line must sit inside double quotes, never loose where cmd reads & or ^
            unquoted = re.sub(r'"[^"]*"', '', expanded).replace('2>&1', '')  # 2>&1 is the redirect, not the path
            self.assertNotIn('& c', unquoted, line)
            self.assertNotIn('^ d', unquoted, line)
            self.assertNotIn('a b', unquoted, line)
        for var in ('HERE', 'NOTE', 'OUT', 'SCRIPT', 'PYEXE', 'LAST'):
            self.assertNotRegex(self.bat, r'(?im)^\s*echo[^\n]*%' + var + '%')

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

    def test_deploy_copies_only_the_zips_with_explicit_modes(self):
        deploy = (ROOT / 'portal/deploy/deploy.sh').read_text()
        # copying the mktemp folder itself would put its 0700 on builders/inventor/ and the portal could not read the downloads
        self.assertNotIn('rsync -a "$bundle/"', deploy)
        self.assertNotRegex(deploy, r'rsync [^\n]*"\$bundle/?" ')
        self.assertIn('rsync -rt --chmod=D755,F644 "$bundle"/*.zip', deploy)
        self.assertIn('''trap "rm -rf '$bundle'" EXIT''', deploy)

    def test_portal_builders_page_offers_the_zip_first(self):
        web = (ROOT / 'portal/src/web.rs').read_text()
        self.assertIn('&["Inventor-builder-latest.zip", "build_inventor.vb", "build_inventor.py"]', web)


if __name__ == '__main__':
    unittest.main()
