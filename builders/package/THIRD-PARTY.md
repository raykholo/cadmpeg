# Third-party software in the Inventor one-zip builder

`inventor_bundle.py` downloads two files, checks each against the sha256 below, and puts them unmodified (apart from the
one `python312._pth` edit) into `Inventor-builder-<version>.zip`. They are never stored in git; the deploy host keeps
them in `~/.cache/fixtures-build/inventor-bundle`. The licence texts travel inside the zip, in `LICENSES/`, next to a
generated `NOTICE.txt` with this same table. To change a pin, change it in `inventor_bundle.py` and here, and run
`builders/tests/test_inventor_bundle.py`.

| Software | Version | Licence | Source | sha256 |
|---|---|---|---|---|
| Python embeddable package, Windows x64 (CPython) | 3.12.10 | Python Software Foundation License | https://www.python.org/ftp/python/3.12.10/python-3.12.10-embed-amd64.zip | `4acbed6dd1c744b0376e3b1cf57ce906f9dc9e95e68824584c8099a63025a3c3` |
| pywin32 (wheel `cp312-cp312-win_amd64`) | 312 | PSF-style licence; the Scintilla and MAPI stub library parts keep their own licence texts, shipped in `LICENSES/` | https://files.pythonhosted.org/packages/03/d9/77040d3b43df3f3be32ea289433d660d2727f5ba327bc73be835127d9d60/pywin32-312-cp312-cp312-win_amd64.whl | `b457f6d628a47e8a7346ce22acb7e1a46a4a78b52e1d17e1af56871bd19a93bc` |

Notes:

- These are the same versions as the portable setup on the Windows 8.1 test box (CPython 3.12.10, pywin32 312).
- The Python package carries the Microsoft Visual C++ runtime files `vcruntime140.dll` and `vcruntime140_1.dll`; they are
  redistributed exactly as python.org ships them.
- pywin32's two DLLs (`pythoncom312.dll`, `pywintypes312.dll`) are also copied next to `python.exe`, where pywin32 looks for them.
- The wheel's own sha256 is the one PyPI lists for the file; the Python zip's sha256 was computed on download from python.org
  (python.org lists MD5 and a sigstore signature, not sha256).
