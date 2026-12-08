"""tools/booklet_pdf.py: the version line, the files a render reads, the stamp digest, the PDF naming and title
checks, the Chromium lookup, and one render-then-check of the real recipes.html (with a stand-in Chromium)."""
import contextlib
import importlib.util
import io
import json
import os
import re
import shutil
import stat
import sys
import tempfile
import unittest
from pathlib import Path
from unittest import mock as umock

HERE = Path(__file__).resolve().parent
REPO = HERE.parents[1]

spec = importlib.util.spec_from_file_location('booklet_pdf', REPO / 'tools/booklet_pdf.py')
bp = importlib.util.module_from_spec(spec)
spec.loader.exec_module(bp)


def page(ver='1.2', title_ver=None, css=''):
    return (f'<html><head><title>CAD Fixture Recipes v{title_ver or ver}</title><style>{css}</style></head>'
            f'<body><div class="ver">Version {ver} · 2026-01-01</div></body></html>')


def pdf_bytes(title, size=20000):
    body = b'%PDF-1.4\n1 0 obj\n<< /Title (' + title.encode('latin-1') + b') >>\nendobj\n'
    return body + b'0' * max(0, size - len(body))


def run_exit(fn, *args):
    """Call fn; return (exit message or None, stdout)."""
    out = io.StringIO()
    msg = None
    with contextlib.redirect_stdout(out):
        try:
            fn(*args)
        except SystemExit as e:
            msg = str(e.code)
    return msg, out.getvalue()


class Sandbox(unittest.TestCase):
    """A scratch repository root the module is pointed at."""

    def setUp(self):
        self.tmp = tempfile.TemporaryDirectory(dir=os.environ.get('TMPDIR'))
        self.addCleanup(self.tmp.cleanup)
        self.root = Path(self.tmp.name)
        for name, value in (('ROOT', self.root), ('SOURCE', self.root / 'recipes.html'),
                            ('STAMP', self.root / 'booklet-pdf.stamp')):
            p = umock.patch.object(bp, name, value)
            p.start()
            self.addCleanup(p.stop)

    def write_html(self, html):
        (self.root / 'recipes.html').write_text(html, encoding='utf-8')


class VersionTests(unittest.TestCase):
    def test_version_line_and_title_agree(self):
        self.assertEqual(bp.version(page('1.86')), '1.86')

    def test_missing_version_line_exits(self):
        with self.assertRaises(SystemExit) as c:
            bp.version('<title>CAD Fixture Recipes v1.2</title>')
        self.assertIn('no version line', str(c.exception))

    def test_missing_title_exits(self):
        with self.assertRaises(SystemExit) as c:
            bp.version('<div class="ver">Version 1.2 · x</div><title>Other</title>')
        self.assertIn('no version line or no versioned <title>', str(c.exception))

    def test_disagreeing_title_names_both_versions(self):
        with self.assertRaises(SystemExit) as c:
            bp.version(page('1.2', title_ver='1.3'))
        self.assertIn('1.2', str(c.exception))
        self.assertIn('1.3', str(c.exception))

    def test_version_needs_major_dot_minor(self):
        with self.assertRaises(SystemExit):
            bp.version(page('12'))


class InputsTests(Sandbox):
    def font(self, rel, data=b'font'):
        p = self.root / rel
        p.parent.mkdir(parents=True, exist_ok=True)
        p.write_bytes(data)

    def test_no_urls_means_only_the_page(self):
        self.assertEqual(bp.inputs(page()), ['recipes.html'])

    def test_local_files_sorted_and_deduplicated(self):
        self.font('f/b.woff2')
        self.font('f/a.woff2')
        css = '@font-face{src:url(f/b.woff2)} @font-face{src:url(f/a.woff2)} .x{src:url(f/b.woff2)}'
        self.assertEqual(bp.inputs(page(css=css)), ['recipes.html', 'f/a.woff2', 'f/b.woff2'])

    def test_fragment_and_remote_and_data_urls_are_not_files(self):
        css = ('.a{marker-end:url(#arrow)} .b{src:url(https://example.invalid/x.woff2)} '
               '.c{src:url(data:font/woff2;base64,AAAA)}')
        self.assertEqual(bp.inputs(page(css=css)), ['recipes.html'])

    def test_missing_file_is_named(self):
        msg, _ = run_exit(bp.inputs, page(css='.a{src:url(f/gone.woff2)}'))
        self.assertIn('f/gone.woff2', msg)

    def test_quoted_urls_resolve_to_the_file(self):
        self.font('f/q.woff2')
        css = '.a{src:url("f/q.woff2")} .b{src:url(\'f/q.woff2\')}'
        self.assertEqual(bp.inputs(page(css=css)), ['recipes.html', 'f/q.woff2'])


class DigestTests(Sandbox):
    def test_digest_is_stable_and_covers_content(self):
        self.write_html('a')
        d1 = bp.digest(['recipes.html'])
        self.assertEqual(d1, bp.digest(['recipes.html']))
        self.write_html('b')
        self.assertNotEqual(d1, bp.digest(['recipes.html']))

    def test_digest_covers_file_names_not_just_bytes(self):
        (self.root / 'x').write_bytes(b'same')
        (self.root / 'y').write_bytes(b'same')
        self.assertNotEqual(bp.digest(['x']), bp.digest(['y']))

    def test_digest_does_not_run_files_together(self):
        (self.root / 'a').write_bytes(b'12')
        (self.root / 'b').write_bytes(b'3')
        (self.root / 'c').write_bytes(b'1')
        (self.root / 'd').write_bytes(b'23')
        self.assertNotEqual(bp.digest(['a', 'b']), bp.digest(['c', 'd']))


class PdfFileTests(Sandbox):
    def test_pdfs_lists_only_prefixed_pdfs_sorted(self):
        for n in ('cad-fixture-recipes-v1.2.pdf', 'cad-fixture-recipes-v1.10.pdf', 'other.pdf',
                  'cad-fixture-recipes-v1.2.txt'):
            (self.root / n).write_bytes(b'x')
        self.assertEqual(bp.pdfs(), ['cad-fixture-recipes-v1.10.pdf', 'cad-fixture-recipes-v1.2.pdf'])

    def test_pdf_title_reads_the_info_title(self):
        p = self.root / 't.pdf'
        p.write_bytes(pdf_bytes('CAD Fixture Recipes v1.2'))
        self.assertEqual(bp.pdf_title(p), 'CAD Fixture Recipes v1.2')

    def test_pdf_title_none_without_title(self):
        p = self.root / 't.pdf'
        p.write_bytes(b'%PDF-1.4\n')
        self.assertIsNone(bp.pdf_title(p))


class CheckTests(Sandbox):
    VER = '1.2'

    def good_repo(self, html=None):
        """A repository that passes check: page, matching PDF, matching stamp."""
        html = html or page(self.VER)
        self.write_html(html)
        (self.root / f'{bp.PREFIX}{self.VER}.pdf').write_bytes(pdf_bytes(f'CAD Fixture Recipes v{self.VER}'))
        files = bp.inputs(html)
        bp.STAMP.write_text(json.dumps(dict(version=self.VER, sha256=bp.digest(files), inputs=files)))

    def test_current_pdf_passes(self):
        self.good_repo()
        msg, out = run_exit(bp.check)
        self.assertIsNone(msg)
        self.assertIn(f'booklet PDF matches booklet v{self.VER}', out)

    def test_edited_page_is_stale(self):
        self.good_repo()
        self.write_html(page(self.VER, css='.new{}'))
        msg, _ = run_exit(bp.check)
        self.assertIn('booklet PDF is stale', msg)
        self.assertIn('changed since the PDF was rendered', msg)
        self.assertIn('Run: python3 tools/booklet_pdf.py render', msg)

    def test_edited_font_is_stale(self):
        font = self.root / 'f.woff2'
        font.write_bytes(b'one')
        self.good_repo(page(self.VER, css='.a{src:url(f.woff2)}'))
        font.write_bytes(b'two')
        msg, _ = run_exit(bp.check)
        self.assertIn('changed since the PDF was rendered', msg)

    def test_version_bump_without_render_is_stale(self):
        self.good_repo()
        self.write_html(page('1.3'))
        msg, _ = run_exit(bp.check)
        self.assertIn('should hold exactly cad-fixture-recipes-v1.3.pdf', msg)
        self.assertIn('cad-fixture-recipes-v1.2.pdf', msg)

    def test_no_pdf_is_reported(self):
        self.good_repo()
        (self.root / f'{bp.PREFIX}{self.VER}.pdf').unlink()
        msg, _ = run_exit(bp.check)
        self.assertIn('it holds no PDF', msg)

    def test_two_pdfs_fail(self):
        self.good_repo()
        (self.root / f'{bp.PREFIX}1.1.pdf').write_bytes(pdf_bytes('CAD Fixture Recipes v1.1'))
        msg, _ = run_exit(bp.check)
        self.assertIn('should hold exactly', msg)

    def test_wrong_title_fails(self):
        self.good_repo()
        (self.root / f'{bp.PREFIX}{self.VER}.pdf').write_bytes(pdf_bytes('CAD Fixture Recipes v1.1'))
        msg, _ = run_exit(bp.check)
        self.assertIn("has the title 'CAD Fixture Recipes v1.1'", msg)

    def test_missing_title_fails(self):
        self.good_repo()
        (self.root / f'{bp.PREFIX}{self.VER}.pdf').write_bytes(b'%PDF-1.4\n')
        msg, _ = run_exit(bp.check)
        self.assertIn('has the title None', msg)

    def test_missing_or_garbled_stamp_is_stale_not_a_crash(self):
        self.good_repo()
        bp.STAMP.write_text('not json')
        msg, _ = run_exit(bp.check)
        self.assertIn('changed since the PDF was rendered', msg)
        bp.STAMP.unlink()
        msg, _ = run_exit(bp.check)
        self.assertIn('changed since the PDF was rendered', msg)

    def test_stamp_that_is_not_an_object_is_stale_not_a_crash(self):
        self.good_repo()
        bp.STAMP.write_text('[1, 2]')
        msg, _ = run_exit(bp.check)
        self.assertIn('booklet PDF is stale', msg or '')

    def test_several_problems_are_joined(self):
        self.good_repo()
        (self.root / f'{bp.PREFIX}{self.VER}.pdf').unlink()
        bp.STAMP.unlink()
        msg, _ = run_exit(bp.check)
        self.assertIn('no PDF; recipes.html or its fonts changed', msg)


class ChromeTests(unittest.TestCase):
    def setUp(self):
        self.tmp = tempfile.TemporaryDirectory(dir=os.environ.get('TMPDIR'))
        self.addCleanup(self.tmp.cleanup)
        self.home = Path(self.tmp.name)

    def env(self, **kw):
        base = {k: v for k, v in os.environ.items() if k not in ('CHROME', 'HOME')}
        base['HOME'] = str(self.home)
        base.update(kw)
        return umock.patch.dict(os.environ, base, clear=True)

    def playwright(self, n):
        p = self.home / f'.cache/ms-playwright/chromium-{n}/chrome-linux/chrome'
        p.parent.mkdir(parents=True)
        p.write_text('')

    def test_chrome_variable_wins(self):
        self.playwright(1000)
        with self.env(CHROME='/x/chrome'):
            self.assertEqual(bp.chrome(), '/x/chrome')

    def test_newest_playwright_build_by_number_not_text(self):
        self.playwright(999)
        self.playwright(1200)
        with self.env():
            self.assertIn('chromium-1200', bp.chrome())

    def test_falls_back_to_path(self):
        with self.env(), umock.patch.object(bp.shutil, 'which',
                                            lambda n: '/usr/bin/google-chrome' if n == 'google-chrome' else None):
            self.assertEqual(bp.chrome(), '/usr/bin/google-chrome')

    def test_no_chromium_exits_with_instructions(self):
        with self.env(), umock.patch.object(bp.shutil, 'which', lambda n: None):
            msg, _ = run_exit(bp.chrome)
        self.assertIn('no Chromium: set CHROME', msg)


class RenderTests(Sandbox):
    """render() against a stand-in Chromium script that writes the --print-to-pdf file."""

    def fake_chrome(self, title_from_page=True, size=20000, code=0):
        script = self.root / 'fake-chrome'
        script.write_text(
            '#!/usr/bin/env python3\n'
            'import sys\n'
            'out = [a.split("=", 1)[1] for a in sys.argv if a.startswith("--print-to-pdf=")][0]\n'
            'html = open(sys.argv[-1].replace("file://", ""), encoding="utf-8").read()\n'
            'import re\n'
            'title = re.search(r"<title>(.*?)</title>", html).group(1)\n'
            f'open(out, "wb").write(b"%PDF-1.4\\n<< /Title (" + title.encode() + b") >>\\n" + b"0" * {size})\n'
            f'sys.stderr.write("fake chrome says no")\n'
            f'sys.exit({code})\n')
        script.chmod(script.stat().st_mode | stat.S_IXUSR)
        return str(script)

    def test_render_writes_pdf_stamp_and_passes_check(self):
        self.write_html(page('1.2'))
        with umock.patch.dict(os.environ, {'CHROME': self.fake_chrome()}):
            msg, out = run_exit(bp.render)
        self.assertIsNone(msg)
        self.assertIn('rendered cad-fixture-recipes-v1.2.pdf', out)
        self.assertIn('booklet PDF matches booklet v1.2', out)
        stamp = json.loads(bp.STAMP.read_text())
        self.assertEqual(stamp['version'], '1.2')
        self.assertEqual(stamp['inputs'], ['recipes.html'])
        self.assertEqual(stamp['sha256'], bp.digest(['recipes.html']))
        self.assertFalse(list(self.root.glob('*.tmp')))

    def test_render_removes_older_pdfs(self):
        self.write_html(page('1.3'))
        (self.root / f'{bp.PREFIX}1.2.pdf').write_bytes(b'old')
        with umock.patch.dict(os.environ, {'CHROME': self.fake_chrome()}):
            msg, _ = run_exit(bp.render)
        self.assertIsNone(msg)
        self.assertEqual(bp.pdfs(), ['cad-fixture-recipes-v1.3.pdf'])

    def test_failed_chrome_exits_and_keeps_old_pdf(self):
        self.write_html(page('1.3'))
        old = self.root / f'{bp.PREFIX}1.2.pdf'
        old.write_bytes(b'old')
        with umock.patch.dict(os.environ, {'CHROME': self.fake_chrome(code=1)}):
            msg, _ = run_exit(bp.render)
        self.assertIn('render failed: fake chrome says no', msg)
        self.assertTrue(old.is_file())
        self.assertEqual(bp.pdfs(), ['cad-fixture-recipes-v1.2.pdf'])
        self.assertFalse(list(self.root.glob('*.tmp')))
        self.assertFalse(bp.STAMP.exists())

    def test_tiny_output_is_a_failed_render(self):
        self.write_html(page('1.3'))
        with umock.patch.dict(os.environ, {'CHROME': self.fake_chrome(size=100)}):
            msg, _ = run_exit(bp.render)
        self.assertIn('render failed', msg)
        self.assertEqual(bp.pdfs(), [])
        self.assertFalse(list(self.root.glob('*.tmp')))


class MainTests(unittest.TestCase):
    def run_main(self, *argv):
        with umock.patch.object(sys, 'argv', ['booklet_pdf.py', *argv]):
            src = (REPO / 'tools/booklet_pdf.py').read_text()
            ns = {'__name__': '__main__', '__file__': str(REPO / 'tools/booklet_pdf.py')}
            out = io.StringIO()
            msg = None
            with contextlib.redirect_stdout(out):
                try:
                    exec(compile(src, 'booklet_pdf.py', 'exec'), ns)
                except SystemExit as e:
                    msg = str(e.code)
            return msg, out.getvalue()

    def test_unknown_or_missing_command_prints_usage(self):
        for argv in ((), ('bogus',)):
            msg, _ = self.run_main(*argv)
            self.assertIn('tools/booklet_pdf.py check', msg)
            self.assertIn('tools/booklet_pdf.py render', msg)

    def test_check_command_runs_check(self):
        msg, out = self.run_main('check')
        self.assertIsNone(msg)
        self.assertIn('booklet PDF matches booklet v', out)


class RealBookletTests(Sandbox):
    """The real recipes.html and its fonts, rendered by a stand-in Chromium, then checked."""

    def test_real_booklet_render_then_check_and_stale_after_edit(self):
        html = (REPO / 'recipes.html').read_text(encoding='utf-8')
        self.write_html(html)
        for rel in re.findall(r'url\(([^)#][^)]*)\)', html):
            if rel.startswith(('http', 'data:')):
                continue
            dst = self.root / rel
            dst.parent.mkdir(parents=True, exist_ok=True)
            shutil.copy(REPO / rel, dst)
        ver = bp.version(html)
        fake = RenderTests.fake_chrome(self)
        with umock.patch.dict(os.environ, {'CHROME': fake}):
            msg, out = run_exit(bp.render)
        self.assertIsNone(msg, msg)
        self.assertIn(f'booklet PDF matches booklet v{ver}', out)
        self.assertEqual(bp.pdfs(), [f'{bp.PREFIX}{ver}.pdf'])
        stamp = json.loads(bp.STAMP.read_text())
        self.assertEqual(stamp['inputs'][0], 'recipes.html')
        self.assertGreaterEqual(len(stamp['inputs']), 2)   # the page plus its fonts
        msg, out = run_exit(bp.check)
        self.assertIsNone(msg)
        self.write_html(html + '\n<!-- edited -->')
        msg, _ = run_exit(bp.check)
        self.assertIn('booklet PDF is stale', msg)

    def test_repository_pdf_is_current(self):
        """The committed PDF and stamp match the committed booklet (what CI enforces)."""
        for name in ('recipes.html', 'booklet-pdf.stamp'):
            shutil.copy(REPO / name, self.root / name)
        html = (self.root / 'recipes.html').read_text(encoding='utf-8')
        for rel in json.loads((REPO / 'booklet-pdf.stamp').read_text())['inputs'][1:]:
            (self.root / rel).parent.mkdir(parents=True, exist_ok=True)
            shutil.copy(REPO / rel, self.root / rel)
        for pdf in REPO.glob(bp.PREFIX + '*.pdf'):
            shutil.copy(pdf, self.root / pdf.name)
        msg, out = run_exit(bp.check)
        self.assertIsNone(msg, msg)


if __name__ == '__main__':
    unittest.main()
