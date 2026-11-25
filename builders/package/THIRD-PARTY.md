# Third-party software in the Inventor one-zip builder

`inventor_bundle.py` downloads three files, checks each against the sha256 below, and puts them unmodified (apart from the
one `python312._pth` edit) into `Inventor-builder-<version>.zip`. They are never stored in git; the deploy host keeps
them in `~/.cache/fixtures-build/inventor-bundle`. The licence texts travel inside the zip, in `LICENSES/`, next to a
generated `NOTICE.txt` with this same table. To change a pin, change it in `inventor_bundle.py` and here, and run
`builders/tests/test_inventor_bundle.py`.

| Software | Version | Licence | Source | sha256 |
|---|---|---|---|---|
| Python embeddable package, Windows x64 (CPython) | 3.12.10 | Python Software Foundation License | https://www.python.org/ftp/python/3.12.10/python-3.12.10-embed-amd64.zip | `4acbed6dd1c744b0376e3b1cf57ce906f9dc9e95e68824584c8099a63025a3c3` |
| pywin32 (wheel `cp312-cp312-win_amd64`) | 312 | PSF-style licence; the Scintilla and MAPI stub library parts keep their own licence texts, shipped in `LICENSES/` | https://files.pythonhosted.org/packages/03/d9/77040d3b43df3f3be32ea289433d660d2727f5ba327bc73be835127d9d60/pywin32-312-cp312-cp312-win_amd64.whl | `b457f6d628a47e8a7346ce22acb7e1a46a4a78b52e1d17e1af56871bd19a93bc` |
| CPython third-party licence notices (`Doc/license.rst`, a text file shipped as `LICENSES/Python-third-party-licenses.rst`) | 3.12.10 | PSF licence; documents expat, zlib, libmpdec, OpenSSL and libffi | https://raw.githubusercontent.com/python/cpython/v3.12.10/Doc/license.rst | `341832873fd316a37927e79385093fbbfd40a467428480835fe435a80cadf4e5` |

Notes:

- These are the same versions as the portable setup on the Windows 8.1 test box (CPython 3.12.10, pywin32 312).
- The Python package carries the Microsoft Visual C++ runtime files `vcruntime140.dll` and `vcruntime140_1.dll`; they are
  redistributed exactly as python.org ships them.
- pywin32's two DLLs (`pythoncom312.dll`, `pywintypes312.dll`) are also copied next to `python.exe`, where pywin32 looks for them.
- The wheel's own sha256 is the one PyPI lists for the file; the Python zip's sha256 was computed on download from python.org
  (python.org lists MD5 and a sigstore signature, not sha256).

## Libraries inside the two binaries, and where their licence text is

Listed from the real contents of the pinned archives. Texts are inside the zip under `LICENSES/`; `LICENSES/NOTICE.txt` has the
same table. A test builds against the cached archives and checks that every named text exists and every DLL is named.

| Library | Files | Licence | Text in the zip |
|---|---|---|---|
| CPython 3.12.10 and standard library | `python.exe`, `python312.dll`, `python312.zip`, `*.pyd` | PSF | `Python-LICENSE.txt` |
| OpenSSL 3 | `libcrypto-3.dll`, `libssl-3.dll` | Apache-2.0 | `Python-LICENSE.txt` (Apache text), `Python-third-party-licenses.rst` |
| libffi 8 | `libffi-8.dll` | MIT | `Python-LICENSE.txt` |
| bzip2 1.0.8 | `_bz2.pyd` | bzip2 licence | `Python-LICENSE.txt` |
| expat | `pyexpat.pyd` | MIT | `Python-third-party-licenses.rst` |
| zlib | `python312.dll` | zlib licence | `Python-third-party-licenses.rst` |
| libmpdec | `_decimal.pyd` | BSD-2-Clause | `Python-third-party-licenses.rst` |
| SQLite | `sqlite3.dll` | public domain (https://www.sqlite.org/copyright.html) | none needed |
| liblzma (XZ Utils) | `_lzma.pyd` | public domain (https://tukaani.org/xz/) | none needed |
| Microsoft Visual C++ runtime | `vcruntime140.dll`, `vcruntime140_1.dll` | Microsoft Distributable Code | `Python-LICENSE.txt` ("Additional Conditions for this Windows binary build") |
| pywin32 312 | `win32`, `win32com`, `pythoncom312.dll`, `pywintypes312.dll` ... | PSF-style | `pywin32/win32/License.txt` |
| Scintilla | `pythonwin/scintilla.dll` | Scintilla licence | `pywin32/pythonwin/Scintilla/License.txt` |
| IDLE parts of Pythonwin | `pythonwin/pywin/idle` | PSF | `pywin32/pythonwin/pywin/idle/LICENSE.txt` |
| MAPI Stub Library | `mapi.pyd`, `exchange.pyd` | MIT | `pywin32/com/win32comext/mapi/src/MAPIStubLibrary/LICENSE` |
| adodbapi (pure Python, unmodified) | `adodbapi/` | LGPL-2.1 | `pywin32/adodbapi/license.txt` |

Every other file under the wheel's `dist-info/licenses/` is shipped too, under `LICENSES/pywin32/`.
