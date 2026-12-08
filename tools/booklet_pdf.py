#!/usr/bin/env python3
"""The booklet PDF is rendered from recipes.html and must never fall behind it.

    python3 tools/booklet_pdf.py check    # CI and deploy: fail if the PDF is not the current booklet's
    python3 tools/booklet_pdf.py render   # render cad-fixture-recipes-v<version>.pdf and write the stamp

The PDF is rendered by headless Chromium (Letter, the page's own @page margins, backgrounds on, no header
or footer), so its bytes differ between renders and cannot be compared. Instead, render writes
booklet-pdf.stamp: the booklet version and a SHA-256 over every file the render reads (recipes.html and
the fonts it loads). check recomputes it, so any change to those files without a new render fails, and
it checks that the one PDF in the repository root is named for the booklet's version and carries that
version in its title.

Chromium: $CHROME if set, else Playwright's Chromium (~/.cache/ms-playwright), else chromium or
google-chrome on PATH. In CI: pip install playwright && playwright install --with-deps chromium.
"""
import glob
import hashlib
import json
import os
import re
import shutil
import subprocess
import sys
from pathlib import Path

ROOT = Path(__file__).resolve().parent.parent
SOURCE = ROOT / 'recipes.html'
STAMP = ROOT / 'booklet-pdf.stamp'
PREFIX = 'cad-fixture-recipes-v'


def version(html):
    """The version line ("Version 1.86 · 2026-12-04"); the <title> must say the same."""
    line = re.search(r'<div class="ver">Version (\d+\.\d+) ', html)
    title = re.search(r'<title>CAD Fixture Recipes v(\d+\.\d+)</title>', html)
    if not line or not title:
        sys.exit('recipes.html: no version line or no versioned <title>')
    if line.group(1) != title.group(1):
        sys.exit(f'recipes.html: the version line says {line.group(1)} but the <title> says {title.group(1)}')
    return line.group(1)


def inputs(html):
    """recipes.html plus every local file it loads through url(...) (the fonts), sorted."""
    urls = {u.strip().strip('"\'') for u in re.findall(r'url\(([^)#][^)]*)\)', html)}
    local = sorted(u for u in urls if u and not u.startswith('#') and not re.match(r'[a-z]+:', u))
    missing = [u for u in local if not (ROOT / u).is_file()]
    if missing:
        sys.exit('recipes.html loads files that do not exist: ' + ', '.join(missing))
    return ['recipes.html'] + local


def digest(files):
    h = hashlib.sha256()
    for name in files:
        h.update(name.encode() + b'\0' + (ROOT / name).read_bytes() + b'\0')
    return h.hexdigest()


def pdfs():
    return sorted(p.name for p in ROOT.glob(PREFIX + '*.pdf'))


def pdf_title(path):
    m = re.search(rb'/Title\s*\(([^)]*)\)', path.read_bytes())
    return m.group(1).decode('latin-1') if m else None


def check():
    html = SOURCE.read_text(encoding='utf-8')
    ver = version(html)
    want = f'{PREFIX}{ver}.pdf'
    problems = []
    found = pdfs()
    if found != [want]:
        problems.append(f'the repository root should hold exactly {want}, it holds {", ".join(found) or "no PDF"}')
    elif pdf_title(ROOT / want) != f'CAD Fixture Recipes v{ver}':
        problems.append(f'{want} has the title {pdf_title(ROOT / want)!r}, not this booklet\'s')
    try:
        stamp = json.loads(STAMP.read_text())
    except (OSError, ValueError):
        stamp = {}
    if not isinstance(stamp, dict):
        stamp = {}
    files = inputs(html)
    if stamp.get('version') != ver or stamp.get('sha256') != digest(files):
        problems.append('recipes.html or its fonts changed since the PDF was rendered')
    if problems:
        sys.exit('booklet PDF is stale: ' + '; '.join(problems) + '. Run: python3 tools/booklet_pdf.py render')
    print(f'booklet PDF matches booklet v{ver}')


def chrome():
    if os.environ.get('CHROME'):
        return os.environ['CHROME']
    found = sorted(glob.glob(os.path.expanduser('~/.cache/ms-playwright/chromium-*/chrome-linux*/chrome')),
                   key=lambda p: int(re.search(r'chromium-(\d+)', p).group(1)))
    if found:
        return found[-1]
    for name in ('chromium', 'chromium-browser', 'google-chrome'):
        if shutil.which(name):
            return shutil.which(name)
    sys.exit('no Chromium: set CHROME, or pip install playwright && playwright install chromium')


def render():
    html = SOURCE.read_text(encoding='utf-8')
    ver = version(html)
    out = ROOT / f'{PREFIX}{ver}.pdf'
    tmp = out.with_suffix('.pdf.tmp')
    done = subprocess.run([chrome(), '--headless=new', '--no-sandbox', '--disable-gpu', '--disable-dev-shm-usage',
                           '--no-pdf-header-footer', f'--print-to-pdf={tmp}', SOURCE.as_uri()],
                          capture_output=True, text=True, timeout=600)
    if done.returncode != 0 or not tmp.is_file() or tmp.stat().st_size < 10000:
        tmp.unlink(missing_ok=True)
        sys.exit('render failed: ' + (done.stderr or done.stdout)[-800:])
    tmp.replace(out)
    for old in pdfs():
        if old != out.name:
            (ROOT / old).unlink()
    files = inputs(html)
    STAMP.write_text(json.dumps(dict(version=ver, sha256=digest(files), inputs=files), indent=1) + '\n')
    print(f'rendered {out.name} ({out.stat().st_size} bytes) and wrote {STAMP.name}')
    check()


if __name__ == '__main__':
    {'check': check, 'render': render}.get(sys.argv[1] if len(sys.argv) > 1 else '', lambda: sys.exit(__doc__))()
