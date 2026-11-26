"""Onshape Fixture Builder privacy: no user profile path reaches a kept file, the log, the results or the console."""
import contextlib
import importlib.util
import io
import json
import os
import stat
import sys
import tempfile
import unittest
import zipfile
import zlib
from pathlib import Path
from unittest import mock

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT / 'gen'))
sys.path.insert(0, str(ROOT / 'mock'))

from emit_onshape import designs  # noqa: E402
from onshape_com import Application  # noqa: E402

_spec = importlib.util.spec_from_file_location('build_onshape_privacy', ROOT / 'dist' / 'onshape' / 'build_onshape.py')
runtime = importlib.util.module_from_spec(_spec)
_spec.loader.exec_module(runtime)

SPEC = json.loads((ROOT / 'spec' / 'recipes' / 'onshape.json').read_text(encoding='utf-8'))
STEP = b'ISO-10303-21;\nHEADER;\nFILE_NAME(\'part.step\',\'\',(\'\'),(\'\'),\'\',\'\',\'\');\nENDSEC;\nEND-ISO-10303-21;\n'
PAD = b' neutral padding text for the stream ' * 4


def design(design_id='P01a'):
    return next(d for d in designs(SPEC) if d['id'] == design_id)


def as_alex(test):
    """The user is the made-up alex on a posix machine."""
    def wrapped(self):
        with mock.patch.object(runtime, 'home_dir', lambda: '/home/alex'), \
                mock.patch.object(runtime.getpass, 'getuser', return_value='alex'):
            return test(self)
    wrapped.__name__ = test.__name__
    return wrapped


def raw_deflate(data):
    comp = zlib.compressobj(9, zlib.DEFLATED, -15)
    return comp.compress(data) + comp.flush()


def bundle_bytes(extra_members=()):
    out = io.BytesIO()
    with zipfile.ZipFile(out, 'w', zipfile.ZIP_STORED) as z:
        z.writestr('model/export.step', STEP)
        for name, data in extra_members:
            z.writestr(name, data)
    return out.getvalue()


def fake_dutchman(folder, bundle=None, stderr='', partial=False):
    """An executable that stands in for `dutchman onshape fetch URL --out FILE`; `partial` writes the file, then fails."""
    script = Path(folder) / 'fake-dutchman'
    payload = (Path(folder) / 'fake-bundle.bin')
    if bundle is not None:
        payload.write_bytes(bundle)
    script.write_text(
        '#!%s\nimport sys, shutil\nout = sys.argv[sys.argv.index("--out") + 1]\n%s\n'
        % (sys.executable,
           ('shutil.copyfile(%r, out)\n%sprint("{\\"calls\\": 1}")' % (str(payload), 'sys.stderr.write("cut off")\nsys.exit(1)\n' if partial else ''))
           if bundle is not None else ('sys.stderr.write(%r + " " + " ".join(sys.argv))\nsys.exit(1)' % stderr)),
        encoding='utf-8')
    script.chmod(script.stat().st_mode | stat.S_IXUSR)
    return str(script)


def run_with(bundle=None, stderr='', output_in=None, around=None, client=None, partial=False):
    d = design()
    client = client or Application(d)
    with tempfile.TemporaryDirectory() as tmp:
        out = Path(tmp) / 'out'
        dutchman = fake_dutchman(tmp, bundle, stderr, partial)
        console = io.StringIO()
        with contextlib.redirect_stdout(console), (around or contextlib.nullcontext()):
            [row] = runtime.run(client, out, designs=[d], dutchman=dutchman)
        folder = out / row['output']
        files = {p.name: p.read_bytes() for p in folder.iterdir()}
        return row, files, console.getvalue(), str(out)


class DefaultFolderTest(unittest.TestCase):
    def test_default_per_platform(self):
        for platform, expected in (('win32', 'C:\\Users\\Public\\FixtureOut'), ('darwin', '/Users/Shared/FixtureOut'),
                                   ('linux', '/var/tmp/FixtureOut'), ('freebsd13', '/var/tmp/FixtureOut')):
            with mock.patch.object(runtime.sys, 'platform', platform):
                self.assertEqual(runtime.default_output(), expected, platform)

    def test_default_is_outside_the_profile(self):
        for platform in ('win32', 'darwin', 'linux'):
            for home in ('C:\\Users\\alex', '/Users/alex', '/home/alex'):
                with mock.patch.object(runtime.sys, 'platform', platform), mock.patch.object(runtime, 'home_dir', lambda: home), \
                        mock.patch.object(runtime.getpass, 'getuser', return_value='alex'):
                    self.assertEqual(runtime.output_refusal(runtime.default_output()), '', (platform, home))


class RefusalTest(unittest.TestCase):
    @as_alex
    def test_home_folder(self):
        for out in ('/home/alex', '/home/alex/fixtures', '/home/alex/a/b/'):
            self.assertIn('home folder', runtime.output_refusal(out), out)

    @as_alex
    def test_user_name_component(self):
        self.assertIn('user name', runtime.output_refusal('/srv/alex/fixtures'))
        self.assertIn('user name', runtime.output_refusal('/srv/ALEX/fixtures'))

    def test_last_home_component_counts_as_a_name(self):
        with mock.patch.object(runtime, 'home_dir', lambda: '/home/alexandra'), \
                mock.patch.object(runtime.getpass, 'getuser', return_value='login'):
            self.assertIn('user name', runtime.output_refusal('/srv/alexandra/x'))
            self.assertIn('user name', runtime.output_refusal('/srv/login/x'))

    @as_alex
    def test_onedrive(self):
        for out in ('/srv/OneDrive/x', '/srv/onedrive - Contoso/x', 'D:\\OneDrive\\fx'):
            self.assertIn('OneDrive', runtime.output_refusal(out), out)

    @as_alex
    def test_windows_home(self):
        with mock.patch.object(runtime, 'home_dir', lambda: 'C:\\Users\\alex'):
            self.assertIn('home folder', runtime.output_refusal('c:\\users\\ALEX\\Documents\\fx'))
            self.assertEqual(runtime.output_refusal('C:\\Users\\Public\\FixtureOut'), '')

    @as_alex
    def test_outside_folders_pass(self):
        for out in ('/var/tmp/FixtureOut', '/srv/data/fixtures', '/home/carol/x'):
            self.assertEqual(runtime.output_refusal(out), '', out)

    @as_alex
    def test_run_refuses_before_any_call(self):
        class Boom(Application):
            def call(self, *a, **k):
                raise AssertionError('API call made')
        with tempfile.TemporaryDirectory() as tmp:
            with self.assertRaises(ValueError) as caught:
                runtime.run(Boom(design()), '/home/alex/fx', designs=[design()])
            self.assertNotIn('alex', str(caught.exception))
            self.assertIn(runtime.default_output(), str(caught.exception))

    @as_alex
    def test_main_exits_before_keys_and_calls(self):
        err = io.StringIO()
        with mock.patch.object(runtime, 'OnshapeClient', side_effect=AssertionError('client made')), \
                mock.patch.dict(os.environ, {'ONSHAPE_ACCESS_KEY': 'a', 'ONSHAPE_SECRET_KEY': 'b'}), \
                contextlib.redirect_stderr(err):
            with self.assertRaises(SystemExit) as caught:
                runtime.main(['/home/alex/onshape-fixtures'])
        self.assertEqual(caught.exception.code, 2)
        self.assertNotIn('alex', err.getvalue())
        self.assertIn('home folder', err.getvalue())


class ScanTest(unittest.TestCase):
    @as_alex
    def test_kinds(self):
        cases = {
            'home-path': b'x /home/alex/file y',
            'user-name': b'x /tmp/alex/file y',
            'windows-users-path': b'x D:\\Users\\bob\\file y',
            'posix-home-path': b'x /Users/bob/file y',
            'onedrive': b'x ONEDRIVE y',
            'unc-path': b'x \\\\fileserver\\share y',
        }
        for kind, data in cases.items():
            self.assertIn(kind, runtime.privacy_kinds(data), kind)
        self.assertEqual(runtime.privacy_kinds(b'path /Users/Shared/FixtureOut/x and /usr/lib/y'), set())

    @as_alex
    def test_utf16_both_alignments(self):
        text = 'C:\\Users\\bob\\x'.encode('utf-16-le')
        self.assertIn('windows-users-path', runtime.privacy_kinds(b'\x01\x02' + text))
        self.assertIn('windows-users-path', runtime.privacy_kinds(b'\x01' + text))

    @as_alex
    def test_driveless_users_path_at_an_odd_utf16_offset_raw_and_inflated(self):
        # a path stored as UTF-16 text at an odd byte offset, without a drive letter, as some CAD files keep it
        text = '\\Users\\bob\\Documents\\part.sldprt'.encode('utf-16-le')
        odd = b'\x07' + text + b'\x00'
        self.assertIn('windows-users-path', runtime.privacy_kinds(odd))
        self.assertIn('windows-users-path', runtime.privacy_kinds(b'\x00' * 40 + zlib.compress(PAD + odd + PAD) + b'\x00' * 40))
        self.assertIn('windows-users-path', runtime.privacy_kinds('/Users/bob/x'.replace('/', '\\').encode('ascii')))

    @as_alex
    def test_shared_profile_folders_are_not_a_person(self):
        for folder in ('Public', 'Default', 'All Users', 'Shared'):
            for form in ('C:\\Users\\%s\\Documents\\x' % folder, '\\Users\\%s\\x' % folder):
                self.assertNotIn('windows-users-path', runtime.privacy_kinds(form.encode('utf-16-le')), form)
                self.assertNotIn('windows-users-path', runtime.privacy_kinds(b'\x07' + form.encode('utf-16-le')), form)
        self.assertEqual(runtime.scrub('see C:\\Users\\Default\\x and \\Users\\All Users\\y'),
                         'see C:\\Users\\Default\\x and \\Users\\All Users\\y')

    @as_alex
    def test_zlib_and_raw_deflate_streams(self):
        blob = PAD + b'/home/alex/secret.cfg' + PAD
        self.assertIn('home-path', runtime.privacy_kinds(b'\x00' * 40 + zlib.compress(blob) + b'\x00' * 40))
        self.assertIn('home-path', runtime.privacy_kinds(b'\x00' * 40 + raw_deflate(blob) + b'\x00' * 40))

    @as_alex
    def test_nested_zip_member_and_member_name(self):
        inner = bundle_bytes([('a.bin', zlib.compress(PAD + b'C:\\Users\\bob\\x' + PAD))])
        self.assertIn('windows-users-path', runtime.privacy_kinds(bundle_bytes([('inner.zip', inner)])))
        self.assertIn('home-path', runtime.privacy_kinds(bundle_bytes([('home/alex/x.txt', b'x')])))
        self.assertEqual(runtime.privacy_kinds(bundle_bytes([('model/x.txt', b'x')])), set())

    @as_alex
    def test_limit_fails_closed(self):
        with mock.patch.object(runtime, 'SCAN_MAX_TOTAL', 100):
            self.assertEqual(runtime.privacy_kinds(b'a' * 1000), {'scan-limit'})


class KeptFileTest(unittest.TestCase):
    @as_alex
    def test_clean_bundle_passes(self):
        row, files, _, _ = run_with(bundle_bytes([('model/info.json', b'{"name": "part"}')]))
        self.assertEqual(row['status'], 'ok', row['error'])
        self.assertEqual(sorted(row['files']), ['P01a.onshape-bundle', 'P01a.step'])
        self.assertIn('P01a.onshape-bundle', files)
        self.assertIn('P01a.step', files)

    def hit(self, member, kind):
        row, files, console, _ = run_with(bundle_bytes([('model/info.bin', member)]))
        self.assertEqual(row['status'], 'failed')
        self.assertRegex(row['error'], r'^privacy: bundle holds a user path \(.*%s.*\)$' % kind)
        self.assertNotIn('alex', row['error'])
        self.assertNotIn('P01a.onshape-bundle', files)
        self.assertNotIn('P01a.step', files)  # never extracted from a dirty bundle
        self.assertEqual(row['files'], [])

    @as_alex
    def test_zlib_member_is_deleted(self):
        self.hit(zlib.compress(PAD + b'/home/alex/secret' + PAD), 'home-path')

    @as_alex
    def test_raw_deflate_member_is_deleted(self):
        self.hit(raw_deflate(PAD + b'C:\\Users\\alex\\x' + PAD), 'windows-users-path')

    @as_alex
    def test_utf16_member_is_deleted(self):
        self.hit('/home/alex/secret'.encode('utf-16-le'), 'home-path')

    @as_alex
    def test_deflated_zip_member_is_deleted(self):
        out = io.BytesIO()
        with zipfile.ZipFile(out, 'w', zipfile.ZIP_DEFLATED) as z:
            z.writestr('model/export.step', STEP)
            z.writestr('model/log.txt', b'saved to /Users/bob/Documents/x\n' * 3)
        row, files, _, _ = run_with(out.getvalue())
        self.assertEqual(row['status'], 'failed')
        self.assertIn('posix-home-path', row['error'])
        self.assertNotIn('P01a.onshape-bundle', files)

    @as_alex
    def test_step_with_a_path_is_deleted_and_bundle_kept_out(self):
        out = io.BytesIO()
        with zipfile.ZipFile(out, 'w') as z:
            z.writestr('model/export.step', STEP + b"/* /home/other/x */\n")
        row, files, _, _ = run_with(out.getvalue())
        self.assertEqual(row['status'], 'failed')
        self.assertRegex(row['error'], r'^privacy: bundle holds a user path \(posix-home-path\)$')


class RedactionTest(unittest.TestCase):
    @as_alex
    def test_files_and_console_carry_no_home_path(self):
        # a long stderr: the 300-character tail the error keeps may begin inside a path, so every byte is checked
        pad = 'x' * 260
        row, files, console, out = run_with(None, stderr=pad + ' cannot read /home/alex/.cfg and C:\\Users\\alex\\key ')
        self.assertEqual(row['status'], 'failed')
        everything = console + json.dumps(row) + ''.join(data.decode('utf-8') for data in files.values())
        self.assertNotIn('alex', everything.casefold())
        for name in ('results.json', 'trace.json'):
            self.assertNotIn(out, files[name].decode(), name)
        self.assertIn('~', files['results.json'].decode())
        self.assertEqual(row['output'], 'build_onshape-Onshape-' + runtime.BUILDER_VERSION)
        self.assertNotIn('/', row['output'])

    @as_alex
    def test_scrub_forms(self):
        self.assertEqual(runtime.scrub('open /home/alex/out/a.json now'), 'open ~/out/a.json now')
        self.assertEqual(runtime.scrub('/srv/alex/x and /home/alexander/y'), '/srv/~/x and <user folder>/y')
        self.assertEqual(runtime.scrub('/Users/alex/x'), '~/x')
        self.assertEqual(runtime.scrub('"C:\\\\Users\\\\alex\\\\x"'), '"~\\\\x"')

    def test_windows_home_uses_userprofile(self):
        with mock.patch.object(runtime, 'home_dir', lambda: 'C:\\Users\\alex'), \
                mock.patch.object(runtime.getpass, 'getuser', return_value='alex'):
            self.assertEqual(runtime.scrub('C:\\Users\\alex\\Docs\\r.json'), '%USERPROFILE%\\Docs\\r.json')
            self.assertEqual(runtime.scrub('c:/users/ALEX/Docs'), '%USERPROFILE%/Docs')
            self.assertEqual(runtime.scrub('{"p": "C:\\\\Users\\\\alex\\\\Docs"}'), '{"p": "%USERPROFILE%\\\\Docs"}')
            text = runtime.finish_message([{'status': 'ok'}], Path('C:\\Users\\alex\\out\\results.json'))
            self.assertNotIn('alex', text)
            self.assertIn('%USERPROFILE%', text)

    @as_alex
    def test_finish_message(self):
        text = runtime.finish_message([{'status': 'failed'}], Path('/home/alex/out/results.json'))
        self.assertNotIn('alex', text)
        self.assertIn('~/out/results.json', text)

    @as_alex
    def test_local_free_names_folders(self):
        self.assertEqual(runtime.local_free('x /srv/o/run/a failed in /srv/o', Path('/srv/o/run'), Path('/srv/o')),
                         'x <run folder>/a failed in <output folder>')
        self.assertEqual(runtime.local_free('a . b', Path('/srv/o/run'), '.'), 'a . b')


def step_bytes(author="''", org="''"):
    return ("ISO-10303-21;\nHEADER;\nFILE_NAME('part.step','',(%s),(%s),'','','');\nENDSEC;\nEND-ISO-10303-21;\n" % (author, org)).encode()


def bundle_with_step(step, extra=()):
    out = io.BytesIO()
    with zipfile.ZipFile(out, 'w', zipfile.ZIP_STORED) as z:
        z.writestr('model/export.step', step)
        for name, data in extra:
            z.writestr(name, data)
    return out.getvalue()


class Boom(Application):
    def call(self, *a, **k):
        raise RuntimeError('boom at /home/alex/work')


class NoSession(Application):
    def call(self, method, path, *a, **k):
        if path == '/users/sessioninfo':
            return 500, {'message': 'no'}
        return super().call(method, path, *a, **k)


class ScrubAndRefusalTest(unittest.TestCase):
    @as_alex
    def test_names_inside_a_longer_component_are_refused(self):
        for out in ('/Volumes/alex-ssd/out', '/srv/alex_work/o', 'D:\\alex-work\\out', '/srv/MyALEX/o'):
            self.assertIn('user name', runtime.output_refusal(out), out)

    def test_short_and_generic_names_are_not_patterns(self):
        for user in ('al', 'admin', 'Public', 'ab'):
            with mock.patch.object(runtime, 'home_dir', lambda: '/home/' + user), \
                    mock.patch.object(runtime.getpass, 'getuser', return_value=user):
                self.assertEqual(runtime.output_refusal('/srv/%sx/o' % user), '', user)
                patterns = runtime.privacy_patterns()
                self.assertNotIn('user-name', patterns, user)
                self.assertIn('home-path', patterns, user)
                self.assertIn('home folder', runtime.output_refusal('/home/%s/o' % user), user)

    @as_alex
    def test_scrub_any_users_folder(self):
        cases = {
            'C:\\Users\\JOSEPE~1\\Docs': '<user folder>\\Docs',
            'D:\\Users\\bob smith\\x': '<user folder>\\x',
            'c:/users/carol/x': '<user folder>/x',
            'C:\\Users\\Public\\FixtureOut': 'C:\\Users\\Public\\FixtureOut',
            '/Users/Shared/x': '/Users/Shared/x',
            'see /Users/bob.': 'see <user folder>.',
            'in /home/bob, then': 'in <user folder>, then',
            'in /home/alex, then': 'in ~, then',
            'at /Users/alex.': 'at ~.',
            '/Volumes/alex-ssd/out': '/Volumes/<user folder>/out',
            '"D:\\\\Users\\\\bob\\\\x"': '"<user folder>\\\\x"',
        }
        for text, expected in cases.items():
            self.assertEqual(runtime.scrub(text), expected, text)

    @as_alex
    def test_scanner_users_paths(self):
        for data in (b'at C:\\Users\\JOSEPE~1\\x', b'at Z:/Users/bob/x', b'end /Users/bob.', b'end /home/bob'):
            self.assertTrue(runtime.privacy_kinds(data), data)
        for data in (b'C:\\Users\\Public\\x', b'/Users/Shared/x', b'/Users/Shared'):
            self.assertEqual(runtime.privacy_kinds(data), set(), data)


class ScannerTest(unittest.TestCase):
    @as_alex
    def test_short_streams_are_scanned(self):
        for blob in (b'/home/alex/', b'C:\\Users\\b\\'):
            self.assertTrue(runtime.privacy_kinds(b'\x00' * 20 + zlib.compress(blob) + b'\x00' * 20), blob)
            self.assertTrue(runtime.privacy_kinds(b'\x00' * 20 + raw_deflate(blob) + b'\x00' * 20), blob)

    @as_alex
    def test_a_cut_off_zip_is_scanned_through_its_local_headers(self):
        out = io.BytesIO()
        with zipfile.ZipFile(out, 'w', zipfile.ZIP_DEFLATED) as z:
            z.writestr('model/log.txt', b'saved to /Users/bob/Documents/x\n' * 3)
        whole = out.getvalue()
        cut = whole[:whole.index(b'PK\x01\x02')]  # no central directory
        self.assertIn('posix-home-path', runtime.privacy_kinds(cut))

    @as_alex
    def test_gzip_stream(self):
        import gzip
        self.assertIn('home-path', runtime.privacy_kinds(b'xx' + gzip.compress(PAD + b'/home/alex/x' + PAD)))

    @as_alex
    def test_time_limit_fails_closed(self):
        ticks = iter(range(0, 10 ** 7, 1000))
        with mock.patch.object(runtime.time, 'monotonic', lambda: next(ticks)):
            self.assertEqual(runtime.privacy_kinds(b'a' * 100), {'scan-limit'})
        with tempfile.TemporaryDirectory() as tmp:
            (Path(tmp) / 'a.bin').write_bytes(b'clean')
            ticks = iter(range(0, 10 ** 7, 1000))
            with mock.patch.object(runtime.time, 'monotonic', lambda: next(ticks)):
                with self.assertRaises(runtime.PrivacyError) as caught:
                    runtime.privacy_check_files(tmp, ['a.bin'])
            self.assertIn('could not be scanned clean (scan-limit)', str(caught.exception))
            self.assertFalse((Path(tmp) / 'a.bin').exists())

    @as_alex
    def test_scanner_memory_error_removes_the_file(self):
        with mock.patch.object(runtime.PrivacyScan, 'scan', side_effect=MemoryError):
            self.assertEqual(runtime.privacy_kinds(b'x'), {'scan-error'})
            row, files, console, _ = run_with(bundle_bytes())
        self.assertEqual(row['status'], 'failed')
        self.assertIn('could not be scanned clean (scan-error)', row['error'])
        self.assertNotIn('P01a.onshape-bundle', files)
        self.assertNotIn('P01a.step', files)

    @as_alex
    def test_scan_speed_floor(self):
        import random
        rnd = random.Random(5)
        data = bytes(rnd.getrandbits(8) for _ in range(1 << 16)) * 8  # 512 KiB, no pattern
        import time as clock
        start = clock.perf_counter()
        self.assertEqual(runtime.privacy_kinds(data), set())
        self.assertLess(clock.perf_counter() - start, 5.0)


class RemovalTest(unittest.TestCase):
    @as_alex
    def test_unlink_failure_leaves_no_dirty_bytes(self):
        around = mock.patch.object(runtime.os, 'unlink', side_effect=PermissionError('locked'))
        row, files, console, _ = run_with(bundle_bytes([('model/info.bin', b'/home/alex/secret')]), around=around)
        self.assertEqual(row['status'], 'failed')
        self.assertRegex(row['error'], r'could not be deleted and was emptied')
        self.assertNotIn(b'alex', files.get('P01a.onshape-bundle', b''))
        self.assertEqual(files.get('P01a.onshape-bundle', b''), b'')
        self.assertNotIn('P01a.step', files)

    def test_overwrite_when_truncation_fails_too(self):
        import builtins
        real = builtins.open

        def picky(file, mode='r', *a, **k):
            if mode == 'wb':
                raise PermissionError('no truncate')
            return real(file, mode, *a, **k)
        with tempfile.TemporaryDirectory() as tmp:
            path = Path(tmp) / 'f.bin'
            path.write_bytes(b'/home/alex/secret' * 10)
            with mock.patch.object(runtime.os, 'unlink', side_effect=PermissionError), \
                    mock.patch.object(builtins, 'open', picky):
                self.assertEqual(runtime.remove_file(path), 'overwritten')
            self.assertEqual(path.read_bytes(), b'\0' * 170)

    @as_alex
    def test_every_file_is_handled_whatever_happens_to_one(self):
        with tempfile.TemporaryDirectory() as tmp:
            for name in ('a.bin', 'b.bin', 'c.bin'):
                (Path(tmp) / name).write_bytes(b'/home/alex/x')
            real = os.unlink

            def flaky(path):
                if str(path).endswith('a.bin'):
                    raise PermissionError
                return real(path)
            with mock.patch.object(runtime.os, 'unlink', flaky):
                with self.assertRaises(runtime.PrivacyError):
                    runtime.privacy_check_files(tmp, ['a.bin', 'b.bin', 'c.bin'])
            self.assertEqual((Path(tmp) / 'a.bin').read_bytes(), b'')
            self.assertFalse((Path(tmp) / 'b.bin').exists())
            self.assertFalse((Path(tmp) / 'c.bin').exists())

    @as_alex
    def test_partial_bundle_after_a_failed_fetch_is_swept(self):
        row, files, console, _ = run_with(bundle_bytes([('model/info.bin', b'/home/alex/secret')]), partial=True)
        self.assertEqual(row['status'], 'failed')
        self.assertIn('dutchman onshape fetch failed', row['error'])
        self.assertNotIn('P01a.onshape-bundle', files)
        self.assertIn('privacy: bundle holds a user path (account-identity, home-path, posix-home-path, user-name)', console)
        self.assertNotIn('alex', console)

    @as_alex
    def test_sweep_folder(self):
        with tempfile.TemporaryDirectory() as tmp:
            root = Path(tmp)
            (root / 'sub').mkdir()
            (root / 'sub' / 'stray.bin').write_bytes(b'x /home/alex/y')
            (root / 'clean.bin').write_bytes(b'nothing')
            (root / 'run.log').write_bytes(b'/home/alex/x')  # the text outputs are scanned later, not swept
            problems, removed = runtime.sweep_folder(root)
            self.assertEqual(removed, ['sub/stray.bin'])
            self.assertEqual(len(problems), 1)
            self.assertTrue((root / 'clean.bin').exists())
            self.assertTrue((root / 'run.log').exists())
            self.assertFalse((root / 'sub' / 'stray.bin').exists())


class DrawingScanTest(unittest.TestCase):
    def dirty_run(self, patch_target, patch_value):
        d = next(x for x in designs(SPEC) if x['id'] == 'D13a')
        client = Application(d)
        with tempfile.TemporaryDirectory() as tmp, mock.patch.object(runtime.Drawing, patch_target, patch_value):
            with contextlib.redirect_stdout(io.StringIO()):
                [row] = runtime.run(client, Path(tmp) / 'out', designs=[d])
            folder = Path(tmp) / 'out' / row['output']
            return row, sorted(p.name for p in folder.iterdir())

    @as_alex
    def test_dirty_exports_fail_the_drawing_row(self):
        original = runtime.Drawing.exports
        for ext, label in (('PDF', 'PDF'), ('DXF', 'DXF')):
            def dirty(self, ext=ext):
                files = original(self)
                files[ext] = files[ext] + b' /home/alex/x '
                return files
            row, names = self.dirty_run('exports', dirty)
            self.assertEqual(row['status'], 'failed', ext)
            self.assertRegex(row['error'], r'%s holds a user path \(.*home-path' % label)
            self.assertNotIn('D13a.' + ext.lower(), names)
            self.assertNotIn('alex', row['error'])

    @as_alex
    def test_dirty_drawing_json_fails_the_row(self):
        original = runtime.Drawing.check_json

        def dirty(self, views):
            return original(self, views) + b' C:\\Users\\bob\\x'
        row, names = self.dirty_run('check_json', dirty)
        self.assertEqual(row['status'], 'failed')
        self.assertRegex(row['error'], r'drawing JSON holds a user path \(windows-users-path')
        self.assertNotIn('D13a.drawing.json', names)


class ConsoleTest(unittest.TestCase):
    def main_with(self, client_class, out):
        err = io.StringIO()
        with mock.patch.object(runtime, 'OnshapeClient', lambda a, s, m: client_class(design())), \
                mock.patch.dict(os.environ, {'ONSHAPE_ACCESS_KEY': 'a', 'ONSHAPE_SECRET_KEY': 'b'}), \
                contextlib.redirect_stderr(err), contextlib.redirect_stdout(io.StringIO()):
            code = runtime.main([str(out), '--only', 'P01a'])
        return code, err.getvalue()

    @as_alex
    def test_uncaught_exception_prints_a_scrubbed_traceback_and_writes_results(self):
        with tempfile.TemporaryDirectory() as tmp:
            code, err = self.main_with(Boom, Path(tmp) / 'out')
            self.assertEqual(code, 1)
            self.assertTrue(err.startswith('error: '))
            self.assertIn('Traceback', err)
            self.assertIn('RuntimeError', err)
            self.assertNotIn('alex', err)
            [folder] = list((Path(tmp) / 'out').iterdir())
            rows = json.loads((folder / 'results.json').read_text())
            self.assertEqual(rows[0]['status'], 'failed')
            self.assertNotIn('alex', (folder / 'results.json').read_text())

    @as_alex
    def test_output_folder_permission_error_names_no_path(self):
        with tempfile.TemporaryDirectory() as tmp, mock.patch.object(Path, 'mkdir', side_effect=PermissionError(13, 'denied', tmp)):
            code, err = self.main_with(Application, Path(tmp) / 'out')
        self.assertEqual(code, 1)
        self.assertIn('permission denied', err)
        self.assertNotIn(tmp, err)
        self.assertNotIn('Traceback', err)


class TextOutputScanTest(unittest.TestCase):
    @as_alex
    def test_results_and_log_with_a_leak_are_replaced(self):
        # the account name is not a path: scrub() leaves it, the byte scan must catch it
        row, files, console, _ = run_with(None, stderr='owner Alex Example')
        self.assertEqual(row['status'], 'failed')
        for name in ('results.json', 'run.log'):
            self.assertEqual(files[name], runtime.NOTICE.encode(), name)
        self.assertIn('privacy: results.json removed by the privacy scan (account-identity)', console)
        self.assertIn('privacy: run.log removed by the privacy scan (account-identity)', console)
        self.assertNotIn('Example', console)
        self.assertIn('do not send it', console)

    @as_alex
    def test_trace_with_a_leak_is_replaced(self):
        with tempfile.TemporaryDirectory() as tmp:
            path = Path(tmp) / 'trace.json'
            path.write_text('[{"x": "C:\\\\Users\\\\bob\\\\x"}]')
            kinds = runtime.scan_text_output(path)
            self.assertIn('windows-users-path', kinds)
            self.assertEqual(path.read_text(), runtime.NOTICE)
            path.write_text('[]')
            self.assertEqual(runtime.scan_text_output(path), set())
            self.assertEqual(path.read_text(), '[]')


class IdentityTest(unittest.TestCase):
    def test_identity_strings(self):
        info = {'name': 'Alex Example', 'firstName': 'Alex', 'lastName': 'Example', 'email': 'alex.example@example.com'}
        self.assertEqual(runtime.identity_strings(info),
                         ['Alex Example', 'Alex', 'Example', 'alex.example@example.com', 'alex.example'])
        self.assertEqual(runtime.identity_strings({'name': 'Admin', 'firstName': 'Al', 'email': ''}), [])
        self.assertEqual(runtime.identity_strings('nope'), [])

    def test_letter_bounded(self):
        with mock.patch.object(runtime, 'ACCOUNT_STRINGS', ('ari',)):
            self.assertEqual(runtime.privacy_kinds(b'a variable here, ariel too'), set())
            self.assertEqual(runtime.privacy_kinds(b'owner: Ari.'), {'account-identity'})
            self.assertEqual(runtime.privacy_kinds('owner:ARI'.encode('utf-16-le')), {'account-identity'})

    @as_alex
    def test_one_sessioninfo_call_is_counted_and_account_in_a_bundle_fails(self):
        client = Application(design())
        row, files, console, _ = run_with(bundle_bytes([('model/features.json', b'{"owner": "Alex Example"}')]), client=client)
        self.assertEqual(row['status'], 'failed')
        self.assertRegex(row['error'], r'^privacy: bundle holds a user path \(account-identity\)$')
        self.assertNotIn('P01a.onshape-bundle', files)
        self.assertNotIn('P01a.step', files)
        self.assertEqual(client.log.count(('GET', '/users/sessioninfo')), 1)
        self.assertEqual(client.log[0 if client.log[0][1] == '/users/sessioninfo' else 1], ('GET', '/users/sessioninfo'))
        self.assertNotIn('Example', console + files['run.log'].decode() + files['results.json'].decode())

    @as_alex
    def test_failed_sessioninfo_keeps_the_os_user_patterns(self):
        row, files, _, _ = run_with(bundle_bytes(), client=NoSession(design()))
        self.assertEqual(row['status'], 'ok', row['error'])
        self.assertIn('identity patterns: OS user only', files['run.log'].decode())
        row, files, _, _ = run_with(bundle_bytes([('model/info.bin', b'/home/alex/x')]), client=NoSession(design()))
        self.assertIn('home-path', row['error'])

    @as_alex
    def test_account_is_not_kept_after_the_run(self):
        run_with(bundle_bytes())
        self.assertEqual(runtime.ACCOUNT_STRINGS, ())


class StepAuthorTest(unittest.TestCase):
    def test_header_cases(self):
        ok = [step_bytes(), step_bytes("('Fixture Builder')".strip('()')), step_bytes("'Fixture Builder','' ", "'Fixture Builder'"),
              step_bytes("", ""), STEP]
        for data in ok:
            self.assertFalse(runtime.step_author_problem(data), data)
        bad = [step_bytes("'Dana Roe'"), step_bytes("''", "'Roe Works'"), step_bytes("'','Dana'"),
               step_bytes("'Fixture Builder Dana'"), step_bytes("'it''s Dana'"),
               b"HEADER;\nFILE_NAME('p','',('Dana'", b"HEADER;\nFILE_NAME('p');\n"]
        for data in bad:
            self.assertTrue(runtime.step_author_problem(data), data)
        self.assertFalse(runtime.step_author_problem(b'no header here'))

    @as_alex
    def test_bundle_with_a_step_author_fails(self):
        row, files, _, _ = run_with(bundle_with_step(step_bytes("'Dana Roe'")))
        self.assertEqual(row['status'], 'failed')
        self.assertRegex(row['error'], r'^privacy: bundle holds a user path \(step-author\)$')
        self.assertNotIn('Dana', row['error'])
        self.assertNotIn('P01a.onshape-bundle', files)
        self.assertNotIn('P01a.step', files)

    @as_alex
    def test_clean_step_passes_and_a_loose_step_is_checked(self):
        row, files, _, _ = run_with(bundle_with_step(step_bytes("'Fixture Builder'", "'Fixture Builder'")))
        self.assertEqual(row['status'], 'ok', row['error'])
        self.assertIn('P01a.step', files)
        with tempfile.TemporaryDirectory() as tmp:
            (Path(tmp) / 'x.step').write_bytes(step_bytes("'Dana Roe'"))
            with self.assertRaises(runtime.PrivacyError) as caught:
                runtime.privacy_check_files(tmp, ['x.step'])
            self.assertIn('STEP holds a user path (step-author)', str(caught.exception))
            self.assertFalse((Path(tmp) / 'x.step').exists())


if __name__ == '__main__':
    unittest.main()
