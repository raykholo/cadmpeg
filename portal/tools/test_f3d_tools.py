"""Run: python3 -m unittest portal/tools/test_f3d_tools.py (Python 3.14, for compression.zstd)."""
import subprocess
import sys
import tempfile
import unittest
import zipfile
import zlib
from pathlib import Path

HERE = Path(__file__).resolve().parent
sys.path.insert(0, str(HERE))
import f3d_strip as strip  # noqa: E402


def scan(path):
    return subprocess.run([sys.executable, str(HERE / 'f3d_privacy_scan.py'), '--no-identity', str(path)],
                          capture_output=True, text=True)


class NoIdentityScan(unittest.TestCase):
    def test_paths_and_emails_fail_and_clean_files_pass(self):
        with tempfile.TemporaryDirectory() as tmp:
            for name, text, code in [('ok', 'nothing here', 0), ('path', 'x /Users/somebody/Library/y', 1),
                                     ('win', r'C:\Users\somebody\Documents', 1), ('mail', 'a b@example.org c', 1)]:
                path = Path(tmp) / (name + '.f3d')
                with zipfile.ZipFile(path, 'w') as z:
                    z.writestr('m', zlib.compress(text.encode()), compress_type=zipfile.ZIP_STORED)
                result = scan(path)
                self.assertEqual(result.returncode, code, (name, result.stdout, result.stderr))
                self.assertNotIn('somebody', result.stdout + result.stderr)

    def test_no_identity_refuses_an_identity_file(self):
        result = subprocess.run([sys.executable, str(HERE / 'f3d_privacy_scan.py'), '--no-identity',
                                 '--identity', '/nonexistent', '/nonexistent.f3d'], capture_output=True, text=True)
        self.assertEqual(result.returncode, 1)


class DeflateGaps(unittest.TestCase):
    def test_deflate_exact_fills_two_to_four_byte_gaps(self):
        # X09a and X15b of the first public run: a 491-byte member whose span left only 2-4 spare bytes.
        data = bytes((n * 113 + n // 13) % 256 for n in range(300)) + b'steel ' * 20
        for mode in (-15, 15):
            for room in (2, 3, 4):
                prefix = zlib.compressobj(6, wbits=mode)
                size = len(prefix.compress(data) + prefix.flush(zlib.Z_SYNC_FLUSH)) + room + (4 if mode == 15 else 0)
                packed = strip.deflate_exact(data, mode, size)
                self.assertEqual(len(packed), size)
                self.assertEqual(zlib.decompress(packed, mode), data)


if __name__ == '__main__':
    unittest.main()
