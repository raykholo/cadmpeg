"""Onshape Fixture Builder privacy: no user profile path reaches a kept file, the log, the results or the console."""
import contextlib
import importlib.util
import io
import json
import os
import random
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


def neutral_tmp():
    """A temp folder whose path holds no home folder, whatever TMPDIR says: the mocked user is /home/alex, and a real path
    under /home/<x> or /Users/<x> would be scrubbed or flagged like a leak."""
    for base in ('/tmp', '/var/tmp', tempfile.gettempdir()):
        parts = {part.casefold() for part in Path(base).parts}
        if os.path.isdir(base) and not parts & {'home', 'users'}:
            return tempfile.TemporaryDirectory(dir=base)
    return tempfile.TemporaryDirectory()


def design(design_id='P01a'):
    return next(d for d in designs(SPEC) if d['id'] == design_id)


def as_alex(test):
    """The user is the made-up alex on a posix machine."""
    def wrapped(self):
        with mock.patch.object(runtime, 'home_dir', lambda: '/home/alex'), \
                mock.patch.object(runtime.getpass, 'getuser', return_value='alex'), \
                mock.patch.object(runtime, 'machine_names', lambda: []):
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
    with neutral_tmp() as tmp:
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
        with neutral_tmp() as tmp:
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


class SkipCoveredTest(unittest.TestCase):
    """A stream covers (and lets the scan skip) its input bytes only when it inflated to at least
    SKIP_COVERED_MIN_OUTPUT bytes: a few random bytes can form a valid tiny deflate block that ends past the start of
    a real stream."""

    @as_alex
    def test_a_tiny_stream_spanning_a_real_one_does_not_hide_it(self):
        blob = b'\x00' * 16 + zlib.compress(PAD + b'/home/alex/secret.cfg' + PAD) + b'\x00' * 16
        original = runtime.PrivacyScan.inflate

        def tiny_at_zero(self, view, size, offset, mode):
            if offset == 0 and size == len(blob):  # only in the outer data, not again inside its own output
                return b'ab', 40, True  # a valid 2-byte block whose end lies inside the real stream
            return original(self, view, size, offset, mode)
        with mock.patch.object(runtime.PrivacyScan, 'inflate', tiny_at_zero):
            self.assertIn('home-path', runtime.privacy_kinds(blob))

    @as_alex
    def test_a_large_stream_still_covers_its_bytes(self):
        self.assertGreaterEqual(runtime.SKIP_COVERED_MIN_OUTPUT, 1024)
        big = zlib.compress(PAD * 64 + b'/home/alex/secret.cfg')
        self.assertIn('home-path', runtime.privacy_kinds(b'\x00' * 8 + big))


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
        self.assertEqual(runtime.scrub('open /home/alex/out/a.json now'), 'open ~')
        self.assertEqual(runtime.scrub('/srv/alex/x and /home/alexander/y'), '/srv/~/x and <user folder>')
        self.assertEqual(runtime.scrub('/Users/alex/x'), '~')
        self.assertEqual(runtime.scrub('"C:\\\\Users\\\\alex\\\\x"'), '"~"')

    def test_windows_home_uses_userprofile(self):
        with mock.patch.object(runtime, 'home_dir', lambda: 'C:\\Users\\alex'), \
                mock.patch.object(runtime.getpass, 'getuser', return_value='alex'):
            self.assertEqual(runtime.scrub('C:\\Users\\alex\\Docs\\r.json'), '%USERPROFILE%')
            self.assertEqual(runtime.scrub('c:/users/ALEX/Docs'), '%USERPROFILE%')
            self.assertEqual(runtime.scrub('{"p": "C:\\\\Users\\\\alex\\\\Docs"}'), '{"p": "%USERPROFILE%"}')
            text = runtime.finish_message([{'status': 'ok'}], Path('C:\\Users\\alex\\out\\results.json'))
            self.assertNotIn('alex', text)
            self.assertIn('%USERPROFILE%', text)

    @as_alex
    def test_finish_message(self):
        text = runtime.finish_message([{'status': 'failed'}], Path('/home/alex/out/results.json'))
        self.assertNotIn('alex', text)
        self.assertIn('~', text)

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
            'C:\\Users\\JOSEPE~1\\Docs': '<user folder>',
            'D:\\Users\\bob smith\\x': '<user folder>',
            'c:/users/carol/x': '<user folder>',
            'C:\\Users\\Public\\FixtureOut': 'C:\\Users\\Public\\FixtureOut',
            '/Users/Shared/x': '/Users/Shared/x',
            'see /Users/bob.': 'see <user folder>',
            'in /home/bob, then': 'in <user folder>',
            'in /home/alex, then': 'in ~',
            'at /Users/alex.': 'at ~',
            '/Volumes/alex-ssd/out': '/Volumes/<user folder>/out',
            '"D:\\\\Users\\\\bob\\\\x"': '"<user folder>"',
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
        with neutral_tmp() as tmp:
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
        with neutral_tmp() as tmp:
            path = Path(tmp) / 'f.bin'
            path.write_bytes(b'/home/alex/secret' * 10)
            with mock.patch.object(runtime.os, 'unlink', side_effect=PermissionError), \
                    mock.patch.object(builtins, 'open', picky):
                self.assertEqual(runtime.remove_file(path), 'overwritten')
            self.assertEqual(path.read_bytes(), b'\0' * 170)

    @as_alex
    def test_every_file_is_handled_whatever_happens_to_one(self):
        with neutral_tmp() as tmp:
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
        with neutral_tmp() as tmp:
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
        with neutral_tmp() as tmp, mock.patch.object(runtime.Drawing, patch_target, patch_value):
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
        with neutral_tmp() as tmp:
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
        with neutral_tmp() as tmp, mock.patch.object(Path, 'mkdir', side_effect=PermissionError(13, 'denied', tmp)):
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
        with neutral_tmp() as tmp:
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
        self.assertRegex(row['error'], r'^privacy: bundle holds a user path \(account-identity(, user-name)?\)$')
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
    def test_bundle_with_a_step_author_is_rewritten(self):
        row, files, _, _ = run_with(bundle_with_step(step_bytes("'Dana Roe'", "'Roe Works'")))
        self.assertEqual(row['status'], 'ok', row['error'])
        self.assertFalse(runtime.step_author_problem(files['P01a.step']))
        self.assertNotIn(b'Dana', files['P01a.step'] + files['P01a.onshape-bundle'])
        self.assertNotIn(b'Roe', files['P01a.step'] + files['P01a.onshape-bundle'])
        with zipfile.ZipFile(io.BytesIO(files['P01a.onshape-bundle'])) as z:
            self.assertEqual(z.read('model/export.step'), files['P01a.step'])

    @as_alex
    def test_bundle_with_an_unrewritable_step_fails(self):
        bad = b"ISO-10303-21;\nHEADER;\nFILE_NAME('p','',('Dana'"
        row, files, _, _ = run_with(bundle_with_step(bad))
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
        with neutral_tmp() as tmp:
            (Path(tmp) / 'x.step').write_bytes(b"ISO-10303-21;\nHEADER;\nFILE_NAME('p','',('Dana'")
            with self.assertRaises(runtime.PrivacyError) as caught:
                runtime.privacy_check_files(tmp, ['x.step'])
            self.assertIn('STEP holds a user path (step-author)', str(caught.exception))
            self.assertFalse((Path(tmp) / 'x.step').exists())

    def test_every_step_extension_is_checked(self):
        for name in ('a.step', 'a.stp', 'a.STEP', 'a.STP', 'a.Step'):
            self.assertEqual(runtime.step_kinds(name, step_bytes("'Dana Roe'")), {'step-author'}, name)
            self.assertEqual(runtime.step_kinds(name, step_bytes()), set(), name)

    def test_the_whole_header_is_read(self):
        filler = b"/* " + b'x' * (300 * 1024) + b" */\n"
        late = b"ISO-10303-21;\nHEADER;\n" + filler + b"FILE_NAME('p','',('Dana Roe'),(''),'','','');\nENDSEC;\nDATA;\n"
        self.assertTrue(runtime.step_author_problem(late))
        clean = b"ISO-10303-21;\nHEADER;\n" + filler + b"FILE_NAME('p','',(''),(''),'','','');\nENDSEC;\nDATA;\n"
        self.assertFalse(runtime.step_author_problem(clean))

    def test_an_unterminated_header_fails_closed(self):
        head = b"ISO-10303-21;\nHEADER;\nFILE_NAME('p','',(''),(''),'','','');\n"
        self.assertTrue(runtime.step_author_problem(head + b'x' * 100))
        with mock.patch.object(runtime, 'STEP_HEADER_MAX', 1024):
            far = head + b'/*' + b'x' * 4000 + b'*/ENDSEC;'
            self.assertTrue(runtime.step_author_problem(far))
            self.assertFalse(runtime.step_author_problem(head + b'ENDSEC;'))
        self.assertIsNone(runtime.step_rewrite_header(head))

    def test_file_name_path_is_cut_to_the_basename(self):
        for given in ('C:\\\\Users\\\\alex\\\\out\\\\X.step', 'C:\\Users\\alex\\out\\X.step', '/home/alex/out/X.step'):
            data = ("ISO-10303-21;\nHEADER;\nFILE_DESCRIPTION((''),'2;1');\nFILE_NAME('%s','2024-01-01T00:00:00',('Dana'),('Roe Works'),"
                    "'pp','sys','');\nENDSEC;\nDATA;\n#1=X;\nENDSEC;\nEND-ISO-10303-21;\n" % given).encode('latin-1')
            self.assertTrue(runtime.step_author_problem(data), given)
            with neutral_tmp() as tmp:
                path = Path(tmp) / 'x.step'
                path.write_bytes(data)
                self.assertEqual(runtime.privacy_check_files(tmp, ['x.step']), ['x.step'])
                out = path.read_bytes()
            self.assertIn(b"FILE_NAME('X.step','2024-01-01T00:00:00',(''),(''),'pp','sys','');", out, given)
            self.assertNotIn(b'alex', out)
            self.assertTrue(out.endswith(b"DATA;\n#1=X;\nENDSEC;\nEND-ISO-10303-21;\n"))
            self.assertIn(b"FILE_DESCRIPTION((''),'2;1');", out)
            self.assertEqual(runtime.privacy_kinds(out) | runtime.step_kinds('x.step', out), set())

    def test_step_escapes_are_not_separators_and_odd_names_fail_closed(self):
        data = "HEADER;\nFILE_NAME('d\\\\\\X2\\00E9\\X0\\.step','',(''),(''),'','','');\nENDSEC;\n".encode()
        out = runtime.step_rewrite_header(data)
        self.assertIn(b"FILE_NAME('\\X2\\00E9\\X0\\.step'", out)
        for bad in ("FILE_NAME('C:\\\\dir\\\\','',(''),(''),'','','');", "FILE_NAME($,'',('Dana'),(''),'','','');"):
            self.assertIsNone(runtime.step_rewrite_header(("HEADER;\n" + bad + "\nENDSEC;\n").encode()), bad)


class ScanBudgetTest(unittest.TestCase):
    """Garbage that looks like a deflate header does not use up the scan budget."""

    @staticmethod
    def noise(size=6 * 1024 * 1024):
        return random.Random(7).randbytes(size)

    @as_alex
    def test_random_zip_member_is_scanned_to_the_end(self):
        with mock.patch.object(runtime, 'SCAN_MAX_TOTAL', 64 * 1024 * 1024):
            self.assertEqual(runtime.privacy_kinds(bundle_bytes([('model/noise.bin', self.noise())])), set())

    @as_alex
    def test_real_path_in_random_file_is_found(self):
        data = bytearray(self.noise())
        data[3000000:3000000] = b'/home/alex/secret.cfg'
        with mock.patch.object(runtime, 'SCAN_MAX_TOTAL', 64 * 1024 * 1024):
            kinds = runtime.privacy_kinds(bytes(data))
        self.assertIn('home-path', kinds)
        self.assertNotIn('scan-limit', kinds)

    @as_alex
    def test_bad_candidates_are_not_counted(self):
        scan = runtime.PrivacyScan()
        data = self.noise(1024 * 1024)
        self.assertEqual(scan.scan(data), set())
        self.assertLess(scan.total, 2 * len(data))


class ForwardSlashUsersTest(unittest.TestCase):
    @as_alex
    def test_shared_profiles_with_forward_slashes_are_not_a_person(self):
        for folder in ('Public', 'Default', 'All Users', 'Shared'):
            for text in ('C:/Users/%s/Documents/x' % folder, 'c:/users/%s' % folder, '/Users/%s/x' % folder):
                self.assertEqual(runtime.privacy_kinds(text.encode()), set(), text)
                self.assertEqual(runtime.privacy_kinds(text.encode('utf-16-le')), set(), text)

    @as_alex
    def test_a_person_with_forward_slashes_is_flagged(self):
        kinds = runtime.privacy_kinds(b'x C:/Users/bob/Documents y')
        self.assertIn('windows-users-path', kinds)
        self.assertIn('windows-users-path', runtime.privacy_kinds('C:/Users/bob/x'.encode('utf-16-le')))
        self.assertIn('windows-users-path', runtime.privacy_kinds(b'C:/Users/Publicity/x'))


class InterruptTest(unittest.TestCase):
    def main_with(self, run_patch, out):
        err = io.StringIO()
        with mock.patch.object(runtime, 'OnshapeClient', lambda a, s, m: Application(design())), \
                mock.patch.dict(os.environ, {'ONSHAPE_ACCESS_KEY': 'a', 'ONSHAPE_SECRET_KEY': 'b'}), \
                contextlib.redirect_stderr(err), contextlib.redirect_stdout(io.StringIO()), run_patch:
            code = runtime.main([str(out), '--only', 'P01a'])
        return code, err.getvalue()

    @as_alex
    def test_interrupt_in_run_is_one_scrubbed_line_and_130(self):
        with neutral_tmp() as tmp, mock.patch.object(runtime, 'run', side_effect=KeyboardInterrupt('/home/alex/x')):
            err = io.StringIO()
            with mock.patch.object(runtime, 'OnshapeClient', lambda a, s, m: Application(design())), \
                    mock.patch.dict(os.environ, {'ONSHAPE_ACCESS_KEY': 'a', 'ONSHAPE_SECRET_KEY': 'b'}), \
                    contextlib.redirect_stderr(err):
                code = runtime.main([str(Path(tmp) / 'out'), '--only', 'P01a'])
        self.assertEqual(code, 130)
        self.assertEqual(err.getvalue().strip(), 'interrupted')

    @as_alex
    def test_interrupt_during_a_call_still_writes_results(self):
        class Stop(Application):
            def call(self, method, path, *a, **k):
                if path == '/users/sessioninfo':
                    raise KeyboardInterrupt()
                return super().call(method, path, *a, **k)
        with neutral_tmp() as tmp:
            err = io.StringIO()
            with mock.patch.object(runtime, 'OnshapeClient', lambda a, s, m: Stop(design())), \
                    mock.patch.dict(os.environ, {'ONSHAPE_ACCESS_KEY': 'a', 'ONSHAPE_SECRET_KEY': 'b'}), \
                    contextlib.redirect_stderr(err), contextlib.redirect_stdout(io.StringIO()):
                code = runtime.main([str(Path(tmp) / 'out'), '--only', 'P01a'])
            self.assertEqual(code, 130)
            [folder] = list((Path(tmp) / 'out').iterdir())
            rows = json.loads((folder / 'results.json').read_text())
            self.assertEqual(rows[0]['status'], 'failed')
            self.assertIn('KeyboardInterrupt', rows[0]['error'])

    @as_alex
    def test_other_base_exception_prints_a_scrubbed_traceback(self):
        with neutral_tmp() as tmp, mock.patch.object(runtime, 'run', side_effect=GeneratorExit('/home/alex/x')):
            err = io.StringIO()
            with mock.patch.object(runtime, 'OnshapeClient', lambda a, s, m: Application(design())), \
                    mock.patch.dict(os.environ, {'ONSHAPE_ACCESS_KEY': 'a', 'ONSHAPE_SECRET_KEY': 'b'}), \
                    contextlib.redirect_stderr(err):
                code = runtime.main([str(Path(tmp) / 'out'), '--only', 'P01a'])
        self.assertEqual(code, 1)
        self.assertTrue(err.getvalue().startswith('error: '))
        self.assertNotIn('alex', err.getvalue())


def as_person(home, user, account=()):
    """A made-up non-Latin user: user name, home folder and account strings."""
    def decorate(test):
        def wrapped(self):
            with mock.patch.object(runtime, 'home_dir', lambda: home), mock.patch.object(runtime.getpass, 'getuser', return_value=user), \
                    mock.patch.object(runtime, 'machine_names', lambda: []), mock.patch.object(runtime, 'ACCOUNT_STRINGS', tuple(account)):
                return test(self)
        wrapped.__name__ = test.__name__
        return wrapped
    return decorate


class NonLatinTest(unittest.TestCase):
    CASES = (('Алекс', '/home/Алекс', 'user-name', '/srv/Алекс/x', ()),
             ('山田', '/home/山田', 'user-name', '/srv/山田/x', ()),
             ('山田', '/home/山田', 'home-path', '/home/山田/x', ()),
             ('Алекс', '/home/Алекс', 'home-path', '/home/Алекс/x', ()),
             ('nobody', '/home/nobody', 'account-identity', 'owner 山田 太郎 here', ('山田 太郎',)))

    def forms(self, text):
        return {'utf-8': text.encode('utf-8'), 'utf-16 even': text.encode('utf-16-le'), 'utf-16 odd': b'\x07' + text.encode('utf-16-le'),
                'zlib': b'\x00' * 40 + zlib.compress(PAD + text.encode('utf-8') + PAD) + b'\x00' * 40,
                'zlib utf-16': b'\x00' * 40 + zlib.compress(PAD + b'\x07' + text.encode('utf-16-le') + PAD) + b'\x00' * 40}

    def test_hits_in_every_form(self):
        for user, home, kind, text, account in self.CASES:
            with mock.patch.object(runtime, 'home_dir', lambda: home), mock.patch.object(runtime.getpass, 'getuser', return_value=user), \
                    mock.patch.object(runtime, 'ACCOUNT_STRINGS', tuple(account)):
                self.assertIn(kind, runtime.privacy_patterns(), (user, kind))
                for form, data in self.forms(text).items():
                    self.assertIn(kind, runtime.privacy_kinds(data), (user, kind, form))

    def test_no_pattern_is_skipped_and_clean_text_passes(self):
        with mock.patch.object(runtime, 'home_dir', lambda: '/home/Алекс'), mock.patch.object(runtime.getpass, 'getuser', return_value='山田'):
            self.assertEqual(sorted(runtime.pattern_names()), sorted(['山田', 'Алекс']))
            for data in (b'nothing here', 'Привет 日本 /srv/x'.encode('utf-8'), 'Привет 日本'.encode('utf-16-le')):
                self.assertEqual(runtime.privacy_kinds(data), set())

    def test_scrub_replaces_them(self):
        with mock.patch.object(runtime, 'home_dir', lambda: '/home/Алекс'), mock.patch.object(runtime.getpass, 'getuser', return_value='山田'):
            self.assertEqual(runtime.scrub('open /home/Алекс/out/a and /srv/山田/b'), 'open ~')
            self.assertNotIn('Алекс', runtime.scrub('/Users/Алекс/x /srv/my-Алекс-disk/y'))

    def test_identity_strings_keep_non_latin_names(self):
        self.assertIn('山田 太郎', runtime.identity_strings({'name': '山田 太郎'}))
        self.assertIn('山田', runtime.identity_strings({'firstName': '山田'}))


class ScanCapTest(unittest.TestCase):
    """Every cap in the scanner is a hit: scan-limit, never clean."""

    @as_alex
    def test_depth(self):
        data = b'/home/ok/x'
        for _ in range(runtime.SCAN_MAX_DEPTH + 2):
            data = bundle_bytes([('inner.zip', data)])
        self.assertEqual(runtime.privacy_kinds(data), {'scan-limit'})

    @as_alex
    def test_total_bytes(self):
        with mock.patch.object(runtime, 'SCAN_MAX_TOTAL', 100):
            self.assertEqual(runtime.privacy_kinds(b'a' * 1000), {'scan-limit'})
            self.assertEqual(runtime.privacy_kinds(bundle_bytes([('a.bin', b'b' * 1000)])), {'scan-limit'})

    @as_alex
    def test_bytes_of_one_file_and_member(self):
        with mock.patch.object(runtime, 'SCAN_MAX_BYTES', 500):
            self.assertEqual(runtime.privacy_kinds(b'a' * 1000), {'scan-limit'})
            self.assertEqual(runtime.privacy_kinds(bundle_bytes([('a.bin', b'b' * 1000)])), {'scan-limit'})

    @as_alex
    def test_inflated_bytes_of_one_stream(self):
        with mock.patch.object(runtime, 'SCAN_MAX_BYTES', 5000):
            self.assertEqual(runtime.privacy_kinds(b'\x00' * 40 + zlib.compress(b'a' * 20000) + b'\x00' * 40), {'scan-limit'})
            self.assertEqual(runtime.privacy_kinds(b'\x00' * 40 + raw_deflate(b'a' * 20000) + b'\x00' * 40), {'scan-limit'})

    @as_alex
    def test_time(self):
        with mock.patch.object(runtime, 'SCAN_MAX_SECONDS', -1.0):
            self.assertEqual(runtime.privacy_kinds(b'a' * 100), {'scan-limit'})
            self.assertEqual(runtime.privacy_kinds(b'\x00' * 40 + zlib.compress(PAD) + b'\x00' * 40), {'scan-limit'})

    @as_alex
    def test_member_that_cannot_be_read(self):
        encrypted = bundle_bytes([('a.bin', b'x' * 50)])
        flagged = bytearray(encrypted)
        flagged[6] |= 1  # general purpose bit 0 of the local header: encrypted
        index = flagged.index(b'PK\x01\x02')
        flagged[index + 8] |= 1
        self.assertEqual(runtime.privacy_kinds(bytes(flagged)), {'scan-limit'})

    @as_alex
    def test_step_member_too_large_or_unreadable(self):
        with mock.patch.object(runtime, 'SCAN_MAX_BYTES', 50):
            self.assertEqual(runtime.step_kinds('b.onshape-bundle', bundle_bytes()), {'scan-limit'})
        self.assertEqual(runtime.step_kinds('b.onshape-bundle', b'PK\x03\x04' + b'x' * 40), {'scan-error'})

    def test_unlistable_run_folder_is_a_problem(self):
        with neutral_tmp() as tmp:
            with mock.patch.object(runtime.os, 'walk', side_effect=OSError('denied')):
                problems, _ = runtime.sweep_folder(tmp)
            self.assertEqual(problems, ['the run folder could not be listed'])

    def test_step_header_cap(self):
        with mock.patch.object(runtime, 'STEP_HEADER_MAX', 64):
            self.assertTrue(runtime.step_author_problem(b'HEADER;' + b' ' * 200 + b'ENDSEC;'))


if __name__ == '__main__':
    unittest.main()


def as_machine(test):
    """Made-up computer KESTREL-07 in domain ACMECORP on a posix machine, user alex."""
    def wrapped(self):
        env = {'COMPUTERNAME': 'KESTREL-07', 'USERDOMAIN': 'ACMECORP', 'LOGONSERVER': '\\\\ACMEDC01'}
        with mock.patch.object(runtime, 'home_dir', lambda: '/home/alex'), mock.patch.object(runtime.getpass, 'getuser', return_value='alex'), \
                mock.patch.object(runtime.socket, 'gethostname', return_value='kestrel-07.corp.example'), \
                mock.patch.dict(os.environ, env):
            return test(self)
    wrapped.__name__ = test.__name__
    return wrapped


class MachineNameTest(unittest.TestCase):
    @as_machine
    def test_needles(self):
        self.assertEqual(runtime.machine_names(), ['kestrel-07.corp.example', 'kestrel-07', 'ACMECORP', 'ACMEDC01'])

    def test_generic_and_short_names_are_not_needles(self):
        env = {'COMPUTERNAME': 'localhost', 'USERDOMAIN': 'WORKGROUP', 'LOGONSERVER': '\\\\ab'}
        with mock.patch.object(runtime.socket, 'gethostname', return_value='localhost.localdomain'), mock.patch.dict(os.environ, env):
            self.assertEqual(runtime.machine_names(), [])
            with mock.patch.object(runtime, 'home_dir', lambda: '/home/alex'), mock.patch.object(runtime.getpass, 'getuser', return_value='alex'):
                self.assertNotIn('machine-name', runtime.privacy_patterns())

    @as_machine
    def test_found_in_every_form(self):
        self.assertIn('machine-name', runtime.privacy_patterns())
        text = 'exported on KESTREL-07 today'
        forms = {'utf-8': text.encode(), 'utf-16 even': text.encode('utf-16-le'), 'utf-16 odd': b'\x07' + text.encode('utf-16-le'),
                 'zlib': b'\x00' * 40 + zlib.compress(PAD + text.encode() + PAD) + b'\x00' * 40,
                 'zlib utf-16 odd': b'\x00' * 40 + zlib.compress(PAD + b'\x07' + text.encode('utf-16-le') + PAD) + b'\x00' * 40,
                 'bundle member': bundle_bytes([('model/meta.txt', text.encode('utf-16-le'))]),
                 'domain': b'user@acmecorp.example'}
        for form, data in forms.items():
            self.assertIn('machine-name', runtime.privacy_kinds(data), form)
        self.assertEqual(runtime.privacy_kinds(b'Kestrel-070 and xkestrel-07 and kestrel-07x'), set())

    @as_machine
    def test_scrub(self):
        self.assertEqual(runtime.scrub('built on KESTREL-07 and kestrel-07.corp.example by ACMECORP\\ACMEDC01'),
                         'built on <machine> and <machine> by <machine>\\<machine>')
        self.assertEqual(runtime.scrub('Kestrel-070 stays'), 'Kestrel-070 stays')

    @as_alex
    def test_unc_prefix(self):
        self.assertEqual(runtime.scrub('read \\\\fileserver\\projects\\fixtures\\a.step now'), 'read <share>')
        self.assertEqual(runtime.scrub('{"p": "\\\\\\\\fileserver\\\\projects\\\\a.step"}'), '{"p": "<share>"}')
        self.assertEqual(runtime.scrub('C:\\\\Users\\\\Public\\\\x'), 'C:\\\\Users\\\\Public\\\\x')
        self.assertEqual(runtime.scrub('a\\nb \\\\ and \\\\x'), 'a\\nb \\\\ and \\\\x')

    @as_machine
    def test_run_removes_a_file_with_the_machine_name(self):
        bundle = bundle_bytes([('model/info.txt', 'written by KESTREL-07'.encode('utf-16-le'))])
        row, files, console, _out = run_with(bundle)
        self.assertEqual(row['status'], 'failed')
        self.assertIn('machine-name', row['error'])
        self.assertNotIn('KESTREL', row['error'] + console + ''.join(d.decode('utf-8', 'replace') for d in files.values()))


class UserFolderTailTest(unittest.TestCase):
    @as_alex
    def test_whole_tail_after_a_user_folder(self):
        cases = {
            'C:\\Users\\bob\\Dropbox (Acme Corp)\\x': '<user folder>',
            'C:\\Users\\John Smith\\x': '<user folder>',
            'open "C:\\Users\\bob\\Dropbox (Acme Corp)\\x" now': 'open "<user folder>" now',
            "open 'C:\\Users\\John Smith\\My Docs\\a b.step' now": "open '<user folder>' now",
            '<C:\\Users\\bob\\Dropbox (Acme Corp)>': '<<user folder>>',
            'C:\\Users\\bob\\Dropbox (Acme Corp)': '<user folder>',
            'at C:\\Users\\bob\\x.step, then': 'at <user folder>',
            '/Users/John Smith/Dropbox (Acme Corp)/x': '<user folder>',
            '/home/bob/Dropbox (Acme Corp)/x/y.step': '<user folder>',
            '{"p": "C:\\\\Users\\\\bob\\\\Dropbox (Acme Corp)\\\\x"}': '{"p": "<user folder>"}',
            'a\nC:\\Users\\bob\\Acme Corp\\x\nb': 'a\n<user folder>\nb',
            'C:\\Users\\Public\\Documents\\x': 'C:\\Users\\Public\\Documents\\x',
        }
        for text, expected in cases.items():
            out = runtime.scrub(text)
            self.assertEqual(out, expected, text)
            self.assertNotIn('Acme', out)
            self.assertNotIn(' Smith', out)

    @as_alex
    def test_home_path_takes_its_tail_too(self):
        self.assertEqual(runtime.scrub('/home/alex/Dropbox (Acme Corp)/x'), '~')
        self.assertEqual(runtime.scrub('see "/home/alex/Acme Corp/x.step" now'), 'see "~" now')
        self.assertEqual(runtime.scrub('/home/alex.'), '~')
        with mock.patch.object(runtime, 'home_dir', lambda: 'C:\\Users\\alex'):
            self.assertEqual(runtime.scrub('C:\\Users\\alex\\Dropbox (Acme Corp)\\x'), '%USERPROFILE%')


class ProfileLeafTest(unittest.TestCase):
    def person(self, test):
        with mock.patch.object(runtime, 'home_dir', lambda: 'C:\\Users\\jsmith.ACME'), \
                mock.patch.object(runtime.getpass, 'getuser', return_value='jsmith'), \
                mock.patch.object(runtime, 'machine_names', lambda: []):
            return test()

    def test_both_forms_are_names(self):
        def check():
            self.assertEqual(runtime.user_names(), ['jsmith', 'jsmith.ACME'])
            for out in ('D:\\jsmith.ACME\\out', 'D:\\jsmith\\out', '/srv/Jsmith.acme/o', '/mnt/x-jsmith.ACME-ssd/o'):
                self.assertIn('user name', runtime.output_refusal(out), out)
            for data in (b'at /jsmith.ACME/x', b'at \\jsmith\\x', '/jsmith.ACME'.encode('utf-16-le'), b'\x07' + '/jsmith'.encode('utf-16-le'),
                         b'\x00' * 40 + zlib.compress(PAD + b'/jsmith.ACME' + PAD)):
                self.assertIn('user-name', runtime.privacy_kinds(data), data)
            self.assertEqual(runtime.privacy_kinds(b'/jsmithy and /srv/ACME'), set())
        self.person(check)

    def test_scrub(self):
        def check():
            self.assertEqual(runtime.scrub('C:\\Users\\jsmith.ACME\\Desktop\\x'), '%USERPROFILE%')
            self.assertEqual(runtime.scrub('D:\\Users\\jsmith\\x'), '%USERPROFILE%')
            self.assertEqual(runtime.scrub('/srv/jsmith.ACME-backup/x'), '/srv/<user folder>/x')
            self.assertEqual(runtime.scrub('/srv/jsmith/x'), '/srv/%USERPROFILE%/x')
        self.person(check)


class AccountFolderTest(unittest.TestCase):
    ENV = {'OneDrive': 'C:\\Users\\jsmith.ACME\\OneDrive', 'OneDriveCommercial': 'D:\\AcmeSync\\OneDrive - Acme Corp',
           'OneDriveConsumer': 'F:\\Personal Sync'}
    DOCS = 'E:\\Redirected\\jsmith-docs'

    def person(self, test):
        with mock.patch.object(runtime, 'home_dir', lambda: 'C:\\Users\\jsmith.ACME'), \
                mock.patch.object(runtime.getpass, 'getuser', return_value='jsmith'), \
                mock.patch.object(runtime, 'machine_names', lambda: []), \
                mock.patch.object(runtime, 'shell_documents', lambda: self.DOCS), \
                mock.patch.dict(os.environ, self.ENV):
            return test()

    def test_folders_and_leaves(self):
        def check():
            folders = dict(runtime.account_folders())
            self.assertEqual(folders, {'C:\\Users\\jsmith.ACME\\OneDrive': '', 'D:\\AcmeSync\\OneDrive - Acme Corp': 'OneDrive - Acme Corp',
                                       'F:\\Personal Sync': 'Personal Sync', self.DOCS: 'jsmith-docs'})
        self.person(check)

    def test_refused_as_an_output_parent(self):
        def check():
            for out in ('D:\\AcmeSync\\OneDrive - Acme Corp\\out', 'd:/acmesync/onedrive - acme corp', 'F:\\Personal Sync\\a\\b',
                        'E:\\Redirected\\jsmith-docs\\fixtures', 'G:\\Elsewhere\\Personal Sync\\out'):
                self.assertIn('account', runtime.output_refusal(out), out)
            for out in ('D:\\AcmeSync\\other', 'E:\\Redirected\\others', 'C:\\Users\\Public\\FixtureOut'):
                self.assertEqual(runtime.output_refusal(out), '', out)
            with self.assertRaises(ValueError) as caught:
                runtime.require_output_outside_profile('D:\\AcmeSync\\OneDrive - Acme Corp\\out')
            self.assertNotIn('Acme', str(caught.exception))
            self.assertNotIn('jsmith', str(caught.exception))
        self.person(check)

    def test_scrubbed_as_user_folder(self):
        def check():
            cases = {'in D:\\AcmeSync\\OneDrive - Acme Corp\\Projects\\x.step now': 'in <user folder>',
                     'E:\\Redirected\\jsmith-docs\\a\\b': '<user folder>',
                     '{"p": "D:\\\\AcmeSync\\\\OneDrive - Acme Corp\\\\x"}': '{"p": "<user folder>"}',
                     '/Volumes/Personal Sync/x/y': '/Volumes/<user folder>',
                     'D:\\AcmeSync\\other': 'D:\\AcmeSync\\other'}
            for text, expected in cases.items():
                self.assertEqual(runtime.scrub(text), expected, text)
        self.person(check)

    def test_scanned(self):
        def check():
            for text in ('at D:\\AcmeSync\\OneDrive - Acme Corp\\x', 'at E:/Redirected/jsmith-docs/x', 'at /Volumes/Personal Sync/x'):
                for form, data in {'utf-8': text.encode(), 'utf-16 odd': b'\x07' + text.encode('utf-16-le'),
                                   'zlib': b'\x00' * 40 + zlib.compress(PAD + text.encode() + PAD)}.items():
                    kinds = runtime.privacy_kinds(data)
                    self.assertTrue({'user-folder', 'onedrive'} & kinds, (text, form))
            self.assertEqual(runtime.privacy_kinds(b'at D:\\AcmeSync\\other and E:\\Redirected\\others'), set())
        self.person(check)

    def test_onedrive_commercial_in_a_run(self):
        def check():
            with neutral_tmp() as tmp:
                with self.assertRaises(ValueError):
                    runtime.run(Application(design()), 'D:\\AcmeSync\\OneDrive - Acme Corp\\out', designs=[design()])
                self.assertEqual(list(Path(tmp).iterdir()), [])
            bundle = bundle_bytes([('model/info.txt', b'saved in E:\\Redirected\\jsmith-docs\\x')])
            row, files, console, _out = run_with(bundle)
            self.assertEqual(row['status'], 'failed')
            self.assertIn('user-folder', row['error'])
            self.assertNotIn('jsmith-docs', row['error'] + console + ''.join(d.decode('utf-8', 'replace') for d in files.values()))
        self.person(check)

    def test_documents_key_is_read_on_windows_only(self):
        class Key:
            def __enter__(self):
                return self

            def __exit__(self, *a):
                return False
        fake = mock.Mock(HKEY_CURRENT_USER=1)
        fake.OpenKey.return_value = Key()
        fake.QueryValueEx.return_value = ('E:\\Redirected\\%USERNAME%-docs', 1)
        with mock.patch.dict(sys.modules, {'winreg': fake}), mock.patch.dict(os.environ, {'USERNAME': 'zed'}):
            with mock.patch.object(runtime.sys, 'platform', 'win32'):
                self.assertEqual(runtime.shell_documents(), 'E:\\Redirected\\zed-docs')
                fake.OpenKey.side_effect = OSError('no key')
                self.assertEqual(runtime.shell_documents(), '')
            fake.OpenKey.side_effect = None
            with mock.patch.object(runtime.sys, 'platform', 'linux'):
                self.assertEqual(runtime.shell_documents(), '')


class CrashSweepTest(unittest.TestCase):
    """A crash anywhere, the run's own end included, leaves no raw file in the run folder."""

    DIRTY = b'saved in /home/alex/secret/x'

    def crash(self, patches, via_main=False):
        d = design()
        folders = []
        real = runtime.new_output_folder

        def spy(parent, base):
            folder = real(parent, base)
            folders.append(folder)
            return folder

        def finish_crash(client, output, root, log, state, verified):
            (Path(root) / 'results.json').write_bytes(self.DIRTY)  # written, then the end of the run fails
            raise RuntimeError('finish_run failed')
        with neutral_tmp() as tmp, mock.patch.object(runtime, 'new_output_folder', spy), \
                mock.patch.object(runtime, 'finish_run', finish_crash), contextlib.ExitStack() as stack:
            for patch in patches(lambda: folders[0]):
                stack.enter_context(patch)
            out = Path(tmp) / 'out'
            err = io.StringIO()
            with contextlib.redirect_stdout(io.StringIO()), contextlib.redirect_stderr(err):
                if via_main:
                    with mock.patch.object(runtime, 'OnshapeClient', lambda a, s, m: Application(d)), \
                            mock.patch.dict(os.environ, {'ONSHAPE_ACCESS_KEY': 'a', 'ONSHAPE_SECRET_KEY': 'b'}):
                        code = runtime.main([str(out), '--only', 'P01a', '--dutchman', 'unused'])
                    self.assertEqual(code, 1)
                else:
                    with self.assertRaises(BaseException):
                        runtime.run(Application(d), out, designs=[d], dutchman='unused')
            [folder] = folders
            return {p.relative_to(folder).as_posix(): p.read_bytes() for p in folder.rglob('*') if p.is_file()}, err.getvalue()

    def assert_clean(self, files):
        for name, data in files.items():
            self.assertNotIn(b'alex', data, name)
            self.assertNotIn('alex'.encode('utf-16-le'), data, name)
        self.assertEqual(files.get('results.json', runtime.NOTICE.encode()), runtime.NOTICE.encode())

    @as_alex
    def test_crash_mid_design(self):
        def patches(root):
            def stop(self, op):
                (root() / 'half.step').write_bytes(self.DIRTY)
                (root() / 'half.pdf').write_bytes('x /home/alex/y'.encode('utf-16-le'))
                raise KeyboardInterrupt()
            return [mock.patch.object(runtime.Builder, 'run', lambda builder, op, stop=stop: stop(builder, op))]
        CrashSweepTest.DIRTY = self.DIRTY
        files, _err = self.crash(patches)
        self.assertNotIn('half.step', files)
        self.assertNotIn('half.pdf', files)
        self.assert_clean(files)

    @as_alex
    def test_crash_mid_export(self):
        def patches(root):
            def fetch(dutchman, url, folder, design_id):
                (Path(folder) / (design_id + '.onshape-bundle')).write_bytes(bundle_bytes([('model/info.txt', self.DIRTY)]))
                raise RuntimeError('cut off at /home/alex/x')
            return [mock.patch.object(runtime, 'fetch_bundle', fetch)]
        files, _err = self.crash(patches)
        self.assertNotIn('P01a.onshape-bundle', files)
        self.assert_clean(files)

    @as_alex
    def test_crash_with_a_system_exit_and_through_main(self):
        def patches(root):
            def fetch(dutchman, url, folder, design_id):
                (Path(folder) / (design_id + '.step')).write_bytes(self.DIRTY)
                raise GeneratorExit('/home/alex/x')
            return [mock.patch.object(runtime, 'fetch_bundle', fetch)]
        files, err = self.crash(patches, via_main=True)
        self.assertNotIn('P01a.step', files)
        self.assert_clean(files)
        self.assertNotIn('alex', err)

    @as_alex
    def test_crash_before_the_first_design(self):
        def patches(root):
            return [mock.patch.object(runtime, 'run_designs', side_effect=MemoryError('/home/alex/x'))]
        files, _err = self.crash(patches)
        self.assert_clean(files)

    @as_alex
    def test_main_sweeps_the_active_run_on_a_crash(self):
        with neutral_tmp() as tmp:
            root = Path(tmp) / 'run'
            root.mkdir()
            (root / 'late.step').write_bytes(self.DIRTY)
            (root / 'run.log').write_bytes(self.DIRTY)
            with mock.patch.object(runtime, 'ACTIVE_RUN', (root, {})), mock.patch.object(runtime, '_main', side_effect=OSError('/home/alex/x')), \
                    contextlib.redirect_stderr(io.StringIO()):
                self.assertEqual(runtime.main([]), 1)
            self.assertFalse((root / 'late.step').exists())
            self.assertEqual((root / 'run.log').read_bytes(), runtime.NOTICE.encode())


class SwallowToEndTest(unittest.TestCase):
    """After the head of a user-folder, home or network path everything up to the end of the line, a quote, < > or | goes."""

    @as_machine
    def test_spaces_and_dots_in_the_last_segment(self):
        cases = {
            'C:\\Users\\bob\\Dropbox (Acme Corp). next': '<user folder>',
            'C:\\Users\\bob\\My Part.x': '<user folder>',
            'at C:\\Users\\bob\\My Part.x\nnext line': 'at <user folder>\nnext line',
            'x /Users/John Smith/My Part.x. then <b>': 'x <user folder><b>',
            '/home/bob/Acme Corp.old': '<user folder>',
            '/home/alex/My Part.x and more': '~',
            '"/home/alex/My Part.x" and more': '"~" and more',
            "'/home/alex/My Part.x' and more": "'~' and more",
            'a|/home/bob/x y|b': 'a|<user folder>|b',
            'read \\\\fileserver\\projects\\My Part.x. now': 'read <share>',
        }
        for text, expected in cases.items():
            out = runtime.scrub(text)
            self.assertEqual(out, expected, text)
            for leak in ('Acme', 'Part.x', ' Smith', ' and more' if 'alex' in text and '"' not in text and "'" not in text else 'zzzz'):
                self.assertNotIn(leak, out, text)

    def test_needles_swallow_too(self):
        env = {'OneDriveCommercial': 'D:\\AcmeSync\\OneDrive - Acme Corp'}
        with mock.patch.object(runtime, 'home_dir', lambda: 'C:\\Users\\jsmith.ACME'), mock.patch.object(runtime.getpass, 'getuser', return_value='jsmith'), \
                mock.patch.object(runtime, 'machine_names', lambda: []), mock.patch.object(runtime, 'shell_documents', lambda: 'E:\\Docs\\jsmith-docs'), \
                mock.patch.dict(os.environ, env):
            for text, expected in {'D:\\AcmeSync\\OneDrive - Acme Corp\\My Part.x. end': '<user folder>',
                                   'E:\\Docs\\jsmith-docs\\My Part.x': '<user folder>',
                                   'V:/OneDrive - Acme Corp/My Part.x ok': 'V:/<user folder>',
                                   'C:\\Users\\jsmith.ACME\\My Part.x. end': '%USERPROFILE%'}.items():
                self.assertEqual(runtime.scrub(text), expected, text)


class SharedFolderNameTest(unittest.TestCase):
    @as_alex
    def test_only_the_exact_names_are_exempt(self):
        for text in ('C:\\Users\\Public\\x', 'C:\\Users\\Default\\x', 'C:\\Users\\All Users\\x', '/Users/Shared/x', '/Users/Shared',
                     'c:/users/public/FixtureOut'):
            self.assertEqual(runtime.scrub(text), text, text)
            self.assertEqual(runtime.privacy_kinds(text.encode()), set(), text)
        for text in ('C:\\Users\\Public.ACME\\x', '/Users/Shared.old/x', '/home/Default.x/y', 'C:\\Users\\All Users.old\\x',
                     'C:\\Users\\Public-1\\x', '/Users/Shared2'):
            self.assertEqual(runtime.scrub(text), '<user folder>', text)
            self.assertTrue(runtime.privacy_kinds(text.encode()), text)
            self.assertTrue(runtime.privacy_kinds(text.encode('utf-16-le')), text)


class WordBorderTest(unittest.TestCase):
    """The user name, the profile leaf, the machine name and the account name are found as words: whatever is not a letter
    or a digit borders them, a length byte and the start of the data included."""

    POSITIONS = ('{}', '{}\nrest', 'first\n{}\nlast', 'a\t{}', '["{}"]', '\x05{}', '{}, rest', '{}:')

    def person(self, test):
        env = {'COMPUTERNAME': 'KESTREL-07', 'USERDOMAIN': '', 'LOGONSERVER': ''}
        with mock.patch.object(runtime, 'home_dir', lambda: '/home/jsmith.ACME'), mock.patch.object(runtime.getpass, 'getuser', return_value='alexander'), \
                mock.patch.object(runtime.socket, 'gethostname', return_value='kestrel-07'), mock.patch.dict(os.environ, env), \
                mock.patch.object(runtime, 'ACCOUNT_STRINGS', ('Ariadne Wells',)):
            return test()

    def forms(self, text):
        raw = text.encode('utf-16-le')
        return {'utf-8': text.encode(), 'utf-16 even': raw, 'utf-16 odd': b'\x07' + raw, 'utf-16 after a length byte': b'\x05' + raw,
                'zlib': b'\x00' * 40 + zlib.compress(PAD + text.encode() + PAD) + b'\x00' * 40}

    def test_every_position_and_encoding(self):
        needles = (('alexander', 'user-name'), ('jsmith.ACME', 'user-name'), ('jsmith', 'user-name'), ('Kestrel-07', 'machine-name'),
                   ('ariadne  wells', 'account-identity'))

        def check():
            for needle, kind in needles:
                for position in self.POSITIONS:
                    for form, data in self.forms(position.format(needle)).items():
                        self.assertIn(kind, runtime.privacy_kinds(data), (needle, position, form))
        self.person(check)

    def test_a_letter_or_digit_next_to_it_is_not_a_hit(self):
        def check():
            for text in ('xalexander', 'alexander9', 'alexandrine', 'ajsmith', 'kestrel-070', 'xkestrel-07', 'ariadnewells', 'Ariadne Wellsx'):
                for form, data in self.forms('{ ' + text + ' }').items():
                    self.assertEqual(runtime.privacy_kinds(data), set(), (text, form))
        self.person(check)

    def test_short_names_keep_the_path_rule_only(self):
        with mock.patch.object(runtime, 'home_dir', lambda: '/home/bob'), mock.patch.object(runtime.getpass, 'getuser', return_value='bob'), \
                mock.patch.object(runtime, 'machine_names', lambda: []):
            self.assertEqual(runtime.privacy_kinds(b'a bob here'), set())
            self.assertIn('user-name', runtime.privacy_kinds(b'/srv/bob'))

    def test_scrub_replaces_the_bare_name(self):
        def check():
            self.assertEqual(runtime.scrub('hello\talexander,\nKESTREL-07'), 'hello\t~,\n<machine>')
        self.person(check)


class StrayFileSweepTest(unittest.TestCase):
    @as_alex
    def test_any_extension_and_none(self):
        dirty = b'copied from /home/alex/secret'
        with neutral_tmp() as tmp:
            root = Path(tmp)
            names = ['stray.tmp', 'noext', 'a.b.c', '.hidden', 'x.PART', 'data.bin', 'sub/deep/y.dat', 'sub/zzz']
            for name in names:
                (root / name).parent.mkdir(parents=True, exist_ok=True)
                (root / name).write_bytes(dirty)
            (root / 'clean.tmp').write_bytes(b'nothing')
            problems, removed = runtime.sweep_folder(root, {})
            self.assertEqual(sorted(removed), sorted(names))
            self.assertEqual(len(problems), len(names))
            self.assertEqual(sorted(p.name for p in root.rglob('*') if p.is_file()), ['clean.tmp'])

    @as_alex
    def test_run_sweeps_a_stray_tmp_and_extensionless_file(self):
        def stop(self, op):
            for name in ('late.tmp', 'late'):
                (CrashSweepTest.root / name).write_bytes(b'x /home/alex/y')
            raise KeyboardInterrupt()
        d = design()
        with neutral_tmp() as tmp, mock.patch.object(runtime.Builder, 'run', stop), contextlib.redirect_stdout(io.StringIO()):
            real = runtime.new_output_folder

            def spy(parent, base):
                CrashSweepTest.root = real(parent, base)
                return CrashSweepTest.root
            with mock.patch.object(runtime, 'new_output_folder', spy), self.assertRaises(KeyboardInterrupt):
                runtime.run(Application(d), Path(tmp) / 'out', designs=[d])
            self.assertEqual(sorted(p.name for p in CrashSweepTest.root.iterdir()), ['results.json', 'run.log', 'trace.json'])
