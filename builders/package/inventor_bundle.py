#!/usr/bin/env python3
"""Assemble the one-zip, no-install Inventor Fixture Builder for volunteers.

  python3 builders/package/inventor_bundle.py --out-dir DIR [--cache-dir DIR]

Writes Inventor-builder-<builder version>.zip and Inventor-builder-latest.zip (the same bytes) into DIR. The zip holds
the Python embeddable distribution (Windows x64), pywin32 preinstalled into it, the current build_inventor.py and
Run.bat. Nothing big lives in git: the two downloads are pinned below by exact version and sha256, fetched once into
the cache folder (a deploy re-uses them), verified, and the zip is assembled reproducibly (sorted names, fixed
timestamps), so the same inputs always give the same bytes.

Only the standard library is used. Nothing here runs on Windows.
"""
import argparse
import hashlib
import io
import os
import re
import sys
import tempfile
import urllib.request
import zipfile
from pathlib import Path

HERE = Path(__file__).resolve().parent
REPO = HERE.parents[1]
BUILDER = REPO / 'builders/dist/inventor/build_inventor.py'
RUN_BAT = HERE / 'Run.bat'

# Same versions as the portable setup on the XPS 13 test box (CPython 3.12.10, pywin32 312).
PYTHON = dict(
    name='Python embeddable package, Windows x64',
    version='3.12.10',
    file='python-3.12.10-embed-amd64.zip',
    url='https://www.python.org/ftp/python/3.12.10/python-3.12.10-embed-amd64.zip',
    sha256='4acbed6dd1c744b0376e3b1cf57ce906f9dc9e95e68824584c8099a63025a3c3',
    licence='Python Software Foundation License',
)
PYWIN32 = dict(
    name='pywin32',
    version='312',
    file='pywin32-312-cp312-cp312-win_amd64.whl',
    url='https://files.pythonhosted.org/packages/03/d9/77040d3b43df3f3be32ea289433d660d2727f5ba327bc73be835127d9d60/'
        'pywin32-312-cp312-cp312-win_amd64.whl',
    sha256='b457f6d628a47e8a7346ce22acb7e1a46a4a78b52e1d17e1af56871bd19a93bc',
    licence='PSF-style (Python Software Foundation licence); Scintilla and MAPI stub library parts keep their own, shipped alongside',
)
PINS = (PYTHON, PYWIN32)

FIXED_TIME = (1980, 1, 1, 0, 0, 0)
LATEST = 'Inventor-builder-latest.zip'

# The embeddable distribution ignores PYTHONPATH, so the search path is this file (same lines as the XPS 13 setup).
PTH_NAME = 'python/python312._pth'
PTH_TEXT = '\r\n'.join(['python312.zip', '.', 'Lib', r'Lib\site-packages', r'Lib\site-packages\win32',
                        r'Lib\site-packages\win32\lib', r'Lib\site-packages\Pythonwin', 'import site']) + '\r\n'
# pywin32 finds these two DLLs next to python.exe, as on the XPS 13.
GEN_PY = 'python/Lib/site-packages/win32com/gen_py/__init__.py'
ROOT_DLLS = ('pythoncom312.dll', 'pywintypes312.dll')
# Licence texts inside the wheel that go to LICENSES/ as well as staying in place.
WHEEL_LICENCES = (
    ('pywin32-312.dist-info/licenses/win32/License.txt', 'pywin32-License.txt'),
    ('pywin32-312.dist-info/licenses/pythonwin/Scintilla/License.txt', 'pywin32-Scintilla-License.txt'),
    ('pywin32-312.dist-info/licenses/pythonwin/pywin/idle/LICENSE.txt', 'pywin32-idle-LICENSE.txt'),
    ('pywin32-312.dist-info/licenses/com/win32comext/mapi/src/MAPIStubLibrary/LICENSE', 'pywin32-MAPIStubLibrary-LICENSE.txt'),
)


def sha256_of(data):
    return hashlib.sha256(data).hexdigest()


def builder_version(source=None):
    text = Path(source or BUILDER).read_text(encoding='utf-8')
    found = re.search(r'^BUILDER_VERSION = "(\d{4}\.\d{2}\.\d{2}\.\d+)"$', text, re.M)
    if not found:
        raise ValueError('no BUILDER_VERSION in ' + str(source or BUILDER))
    return found.group(1)


def fetch(pin, cache_dir):
    """The pinned file's bytes, from the cache when it is there and still matches, else downloaded and verified."""
    cache = Path(cache_dir)
    cache.mkdir(parents=True, exist_ok=True)
    target = cache / (pin['sha256'][:12] + '-' + pin['file'])
    if target.is_file():
        data = target.read_bytes()
        if sha256_of(data) == pin['sha256']:
            return data
        target.unlink()  # a damaged cache entry is fetched again
    request = urllib.request.Request(pin['url'], headers={'User-Agent': 'cad-fixture-recipes-bundle/1'})
    with urllib.request.urlopen(request, timeout=120) as response:
        data = response.read()
    got = sha256_of(data)
    if got != pin['sha256']:
        raise ValueError('%s: sha256 is %s, expected %s' % (pin['file'], got, pin['sha256']))
    with tempfile.NamedTemporaryFile(dir=cache, delete=False) as handle:
        handle.write(data)
    os.replace(handle.name, target)
    return data


def notice_text(version):
    lines = ['Fixture Builder for Inventor %s: third-party software in this folder' % version, '',
             'The zip carries two unmodified downloads, checked against these sha256 values when it was built:', '']
    for pin in PINS:
        lines += ['* %s %s' % (pin['name'], pin['version']), '  file:    ' + pin['file'], '  source:  ' + pin['url'],
                  '  sha256:  ' + pin['sha256'], '  licence: ' + pin['licence'], '']
    lines += ['Python is unpacked into python\\. pywin32 is unpacked into python\\Lib\\site-packages\\ and its two DLLs are also',
              'copied next to python.exe. The only edit is python\\python312._pth, which lists those folders.',
              'The licence texts are in this LICENSES folder; Python\'s own is also python\\LICENSE.txt.',
              'python\\vcruntime140.dll and vcruntime140_1.dll are the Microsoft Visual C++ runtime files that ship in the',
              'Python embeddable package, redistributed under Python\'s licence terms for that package.',
              '', 'The Fixture Builder itself (build_inventor.py, Run.bat) is original code from the cad-fixture-recipes project.', '']
    return '\r\n'.join(lines)


def readme_text(version):
    return '\r\n'.join([
        'Fixture Builder for Inventor %s' % version, '',
        '1. Start Inventor (with your metric part and assembly templates).',
        '2. Double-click Run.bat in this folder.',
        '3. Wait 10 to 30 minutes and leave Inventor alone. When it is done, Explorer shows the zip',
        '   (named Inventor-<version>-<build>.zip, in the results folder). Send it to Dutchy in a Discord direct message.', '',
        'Nothing is installed and no admin rights are needed. Everything is written in the results folder next to',
        'Run.bat, apart from what Inventor itself writes. Delete this whole folder when you are done.', '',
        'If Windows asks "Do you want to run this file?", choose Run. (Right-click the downloaded zip, Properties,',
        'Unblock, before unzipping, avoids the question.)', '',
        'Guide: https://fixtures.dutchmancad.xyz/builders/inventor/', ''])


def crlf(text):
    return text.replace('\r\n', '\n').replace('\n', '\r\n')


def assemble(python_zip, wheel, builder_text, run_bat_text, version):
    """The bundle's bytes. Files are (path, bytes); the order and the zip metadata are fixed."""
    files = {}
    with zipfile.ZipFile(io.BytesIO(python_zip)) as embedded:
        for info in embedded.infolist():
            if not info.is_dir():
                files['python/' + info.filename] = embedded.read(info)
        python_licence = embedded.read('LICENSE.txt')
    files[PTH_NAME] = PTH_TEXT.encode('ascii')
    with zipfile.ZipFile(io.BytesIO(wheel)) as package:
        for info in package.infolist():
            if info.is_dir() or info.filename.endswith('.pyc'):
                continue
            files['python/Lib/site-packages/' + info.filename] = package.read(info)
        # With this folder present, pywin32 keeps the COM wrappers it generates for Inventor here, inside the unzipped
        # folder, instead of in the user's %TEMP% (it picks %TEMP%\gen_py only when no such folder exists).
        files[GEN_PY] = b'# pywin32 writes the generated COM wrappers for Inventor into this folder.\n'
        for name in ROOT_DLLS:
            files['python/' + name] = package.read('pywin32_system32/' + name)
        licences = {target: package.read(source) for source, target in WHEEL_LICENCES}
    files['LICENSES/Python-LICENSE.txt'] = python_licence
    for name, data in licences.items():
        files['LICENSES/' + name] = data
    files['LICENSES/NOTICE.txt'] = notice_text(version).encode('utf-8')
    files['build_inventor.py'] = builder_text.encode('utf-8')
    files['Run.bat'] = crlf(run_bat_text).encode('ascii')
    files['README.txt'] = readme_text(version).encode('utf-8')
    buffer = io.BytesIO()
    with zipfile.ZipFile(buffer, 'w', compression=zipfile.ZIP_DEFLATED, compresslevel=9) as archive:
        for name in sorted(files):
            info = zipfile.ZipInfo(name, FIXED_TIME)
            info.create_system = 3
            info.external_attr = 0o100644 << 16
            info.compress_type = zipfile.ZIP_DEFLATED
            archive.writestr(info, files[name], compresslevel=9)
    return buffer.getvalue()


def build(out_dir, cache_dir):
    version = builder_version()
    builder_text = BUILDER.read_text(encoding='utf-8')
    data = assemble(fetch(PYTHON, cache_dir), fetch(PYWIN32, cache_dir), builder_text, RUN_BAT.read_text(encoding='ascii'), version)
    out = Path(out_dir)
    out.mkdir(parents=True, exist_ok=True)
    versioned = out / ('Inventor-builder-%s.zip' % version)
    for target in (versioned, out / LATEST):
        with tempfile.NamedTemporaryFile(dir=out, delete=False) as handle:
            handle.write(data)
        os.chmod(handle.name, 0o644)  # readable by whoever serves it
        os.replace(handle.name, target)
    return versioned, data


def main(argv=None):
    parser = argparse.ArgumentParser(description=__doc__.split('\n')[0])
    parser.add_argument('--out-dir', type=Path, required=True)
    parser.add_argument('--cache-dir', type=Path, default=Path(os.environ.get('FIXTURES_BUILD_CACHE', Path.home() / '.cache/fixtures-build')) / 'inventor-bundle')
    args = parser.parse_args(argv)
    versioned, data = build(args.out_dir, args.cache_dir)
    print('%s  %d bytes  sha256 %s' % (versioned, len(data), sha256_of(data)))
    return 0


if __name__ == '__main__':
    sys.exit(main())
