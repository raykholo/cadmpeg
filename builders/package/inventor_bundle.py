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
    licence='PSF-style (Python Software Foundation license); Scintilla and MAPI stub library parts keep their own, shipped alongside',
)
# Upstream license texts for libraries the Python package bundles whose texts are not in its own LICENSE.txt (expat, zlib,
# libmpdec; OpenSSL 3 is Apache-2.0, whose text is in LICENSE.txt too). Pinned by sha256 like the binaries.
CPYTHON_LICENCES = dict(
    name='CPython third-party license notices (Doc/license.rst)',
    version='3.12.10',
    file='cpython-3.12.10-Doc-license.rst',
    url='https://raw.githubusercontent.com/python/cpython/v3.12.10/Doc/license.rst',
    sha256='341832873fd316a37927e79385093fbbfd40a467428480835fe435a80cadf4e5',
    licence='PSF license; documents the licenses of expat (MIT), zlib, libmpdec (BSD-2), OpenSSL (Apache-2.0), libffi (MIT)',
)
PINS = (PYTHON, PYWIN32, CPYTHON_LICENCES)
PYTHON_LICENCE_PATH = 'LICENSES/Python-LICENSE.txt'
CPYTHON_LICENCE_PATH = 'LICENSES/Python-third-party-licenses.rst'
PYWIN32_LICENCE_DIR = 'LICENSES/pywin32/'
# Every library found in the two archives: (name, where it is, license, license text inside the zip or a source for a public-domain one).
LIBRARIES = (
    ('CPython 3.12.10 and its standard library', 'python.exe, python312.dll, python312.zip, *.pyd', 'Python Software Foundation License', PYTHON_LICENCE_PATH),
    ('OpenSSL 3', 'libcrypto-3.dll, libssl-3.dll (_ssl.pyd, _hashlib.pyd)', 'Apache-2.0', PYTHON_LICENCE_PATH + ' (Apache 2.0 text) and ' + CPYTHON_LICENCE_PATH),
    ('libffi 8', 'libffi-8.dll (_ctypes.pyd)', 'MIT', PYTHON_LICENCE_PATH),
    ('bzip2 1.0.8', '_bz2.pyd', 'bzip2 license (BSD-style)', PYTHON_LICENCE_PATH),
    ('expat', 'pyexpat.pyd', 'MIT', CPYTHON_LICENCE_PATH),
    ('zlib', 'python312.dll', 'zlib license', CPYTHON_LICENCE_PATH),
    ('libmpdec', '_decimal.pyd', 'BSD-2-Clause', CPYTHON_LICENCE_PATH),
    ('SQLite', 'sqlite3.dll (_sqlite3.pyd)', 'public domain, no license text needed (https://www.sqlite.org/copyright.html)', ''),
    ('liblzma (XZ Utils)', '_lzma.pyd', 'public domain (https://tukaani.org/xz/)', ''),
    ('Microsoft Visual C++ runtime', 'vcruntime140.dll, vcruntime140_1.dll', 'Microsoft Distributable Code, as python.org ships it', PYTHON_LICENCE_PATH + ' ("Additional Conditions for this Windows binary build")'),
    ('pywin32 312', 'python\\Lib\\site-packages (win32, win32com ...), python\\pythoncom312.dll, python\\pywintypes312.dll', 'PSF-style', PYWIN32_LICENCE_DIR + 'win32/License.txt'),
    ('Scintilla', 'pythonwin\\scintilla.dll', 'Scintilla license (HPND-style)', PYWIN32_LICENCE_DIR + 'pythonwin/Scintilla/License.txt'),
    ('IDLE parts in Pythonwin', 'pythonwin\\pywin\\idle', 'PSF', PYWIN32_LICENCE_DIR + 'pythonwin/pywin/idle/LICENSE.txt'),
    ('MAPI Stub Library', 'mapi.pyd, exchange.pyd', 'MIT', PYWIN32_LICENCE_DIR + 'com/win32comext/mapi/src/MAPIStubLibrary/LICENSE'),
    ('adodbapi (pure Python source, unmodified)', 'adodbapi\\', 'LGPL-2.1: you may replace it by editing the files', PYWIN32_LICENCE_DIR + 'adodbapi/license.txt'),
)

FIXED_TIME = (1980, 1, 1, 0, 0, 0)
LATEST = 'Inventor-builder-latest.zip'

# The embeddable distribution ignores PYTHONPATH, so the search path is this file (same lines as the XPS 13 setup).
PTH_NAME = 'python/python312._pth'
PTH_TEXT = '\r\n'.join(['python312.zip', '.', 'Lib', r'Lib\site-packages', r'Lib\site-packages\win32',
                        r'Lib\site-packages\win32\lib', r'Lib\site-packages\Pythonwin', 'import site']) + '\r\n'
# pywin32 finds these two DLLs next to python.exe, as on the XPS 13.
GEN_PY = 'python/Lib/site-packages/win32com/gen_py/__init__.py'
ROOT_DLLS = ('pythoncom312.dll', 'pywintypes312.dll')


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
    handle = tempfile.NamedTemporaryFile(dir=cache, delete=False)
    try:
        with handle:
            handle.write(data)
        os.replace(handle.name, target)
    finally:
        if os.path.exists(handle.name):
            os.unlink(handle.name)  # a failed write leaves no temporary file behind
    return data


def notice_text(version):
    lines = ['Fixture Builder for Inventor %s: third-party software in this folder' % version, '',
             'The zip carries these unmodified downloads, checked against these sha256 values when it was built:', '']
    for pin in PINS:
        lines += ['* %s %s' % (pin['name'], pin['version']), '  file:    ' + pin['file'], '  source:  ' + pin['url'],
                  '  sha256:  ' + pin['sha256'], '  license: ' + pin['licence'], '']
    lines += ['Libraries inside them, with their licenses (texts: paths inside this zip):', '']
    for name, where, licence, text in LIBRARIES:
        lines += ['* %s' % name, '  files:   ' + where, '  license: ' + licence]
        if text:
            lines.append('  texts:   ' + text)
        lines.append('')
    lines += ['Python is unpacked into python\\. pywin32 is unpacked into python\\Lib\\site-packages\\ and its two DLLs are also',
              'copied next to python.exe. The only edit is python\\python312._pth, which lists those folders; an empty',
              'python\\Lib\\site-packages\\win32com\\gen_py\\__init__.py makes pywin32 keep its generated files inside this folder.',
              'Python\'s own license is also python\\LICENSE.txt.',
              '', 'The Fixture Builder itself (build_inventor.py, Run.bat) is original code from the cad-fixture-recipes project.', '']
    return '\r\n'.join(lines)


def readme_text(version):
    return '\r\n'.join([
        'Fixture Builder for Inventor %s' % version, '',
        '1. Start Inventor (with your metric part and assembly templates).',
        '2. Double-click Run.bat in this folder.',
        '3. Wait 10 to 30 minutes and leave Inventor alone. When it is done, Explorer shows the zip',
        '   (named Inventor-<version>-<build>.zip, in C:\\Users\\Public\\FixtureOut). Send it to Dutchy in a Discord direct message.', '',
        'Nothing is installed and no admin rights are needed. The results go in C:\\Users\\Public\\FixtureOut, outside',
        'your user profile so that no file carries your name. Delete that folder and this one when you are done.', '',
        'If Windows asks "Do you want to run this file?", choose Run. (Right-click the downloaded zip, Properties,',
        'Unblock, before unzipping, avoids the question.)', '',
        'Guide: https://fixtures.dutchmancad.xyz/builders/inventor/', ''])


def crlf(text):
    return text.replace('\r\n', '\n').replace('\n', '\r\n')


def assemble(python_zip, wheel, licence_rst, builder_text, run_bat_text, version):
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
        prefix = 'pywin32-312.dist-info/licenses/'
        for info in package.infolist():
            if info.filename.startswith(prefix) and not info.is_dir():
                files[PYWIN32_LICENCE_DIR + info.filename[len(prefix):]] = package.read(info)
        files[PYWIN32_LICENCE_DIR + 'win32comext/mapi/NOTICE.md'] = package.read('win32comext/mapi/NOTICE.md')
    files[PYTHON_LICENCE_PATH] = python_licence
    files[CPYTHON_LICENCE_PATH] = licence_rst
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
    data = assemble(fetch(PYTHON, cache_dir), fetch(PYWIN32, cache_dir), fetch(CPYTHON_LICENCES, cache_dir), builder_text, RUN_BAT.read_text(encoding='ascii'), version)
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
