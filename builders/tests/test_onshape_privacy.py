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


def fake_dutchman(folder, bundle=None, stderr=''):
    """An executable that stands in for `dutchman onshape fetch URL --out FILE`."""
    script = Path(folder) / 'fake-dutchman'
    payload = (Path(folder) / 'fake-bundle.bin')
    if bundle is not None:
        payload.write_bytes(bundle)
    script.write_text(
        '#!%s\nimport sys, shutil\nout = sys.argv[sys.argv.index("--out") + 1]\n%s\n'
        % (sys.executable,
           ('shutil.copyfile(%r, out)\nprint("{\\"calls\\": 1}")' % str(payload)) if bundle is not None
           else ('sys.stderr.write(%r + " " + " ".join(sys.argv))\nsys.exit(1)' % stderr)),
        encoding='utf-8')
    script.chmod(script.stat().st_mode | stat.S_IXUSR)
    return str(script)


def run_with(bundle=None, stderr='', output_in=None):
    d = design()
    client = Application(d)
    with tempfile.TemporaryDirectory() as tmp:
        out = Path(tmp) / 'out'
        dutchman = fake_dutchman(tmp, bundle, stderr)
        console = io.StringIO()
        with contextlib.redirect_stdout(console):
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
        for out in ('/var/tmp/FixtureOut', '/srv/data/fixtures', '/home/alexander/x'):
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
        row, files, console, out = run_with(None, stderr='cannot read /home/alex/.cfg and C:\\Users\\alex\\key')
        self.assertEqual(row['status'], 'failed')
        for name in ('run.log', 'results.json', 'trace.json'):
            text = files[name].decode('utf-8')
            self.assertNotIn('alex', text, name)
            if name != 'run.log':  # run.log opens with the run folder's full path, as documented
                self.assertNotIn(out, text, name)
        self.assertNotIn('alex', console)
        self.assertIn('~', files['results.json'].decode())
        self.assertNotIn(out, files['results.json'].decode())
        self.assertEqual(row['output'], 'build_onshape-Onshape-' + runtime.BUILDER_VERSION)
        self.assertNotIn('/', row['output'])

    @as_alex
    def test_scrub_forms(self):
        self.assertEqual(runtime.scrub('open /home/alex/out/a.json now'), 'open ~/out/a.json now')
        self.assertEqual(runtime.scrub('/srv/alex/x and /home/alexander/y'), '/srv/~/x and /home/alexander/y')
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


if __name__ == '__main__':
    unittest.main()
