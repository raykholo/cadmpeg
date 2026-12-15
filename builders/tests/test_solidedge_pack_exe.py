"""Exercise the download packer without a Windows-built executable."""
import os
from pathlib import Path
import re
import tempfile
import unittest
import zipfile

from builders.solidedge import pack_exe


ROOT = Path(__file__).resolve().parents[2]
PREFIX = 'FixtureBuilder-SolidEdge/'
GUIDE = PREFIX + 'RUN-ME-FIRST.txt'
EXE = PREFIX + 'FixtureBuilder-SolidEdge.exe'


class SolidEdgePackExeTests(unittest.TestCase):
    def setUp(self):
        scratch = ROOT / '.lane'
        scratch.mkdir(exist_ok=True)
        self.tmp = tempfile.TemporaryDirectory(dir=scratch)
        self.addCleanup(self.tmp.cleanup)
        self.folder = Path(self.tmp.name)
        self.binary = b'MZ\x00tiny fake executable\xff'
        self.exe = self.folder / 'fake.exe'
        self.exe.write_bytes(self.binary)

    def pack(self, name):
        output = self.folder / name
        pack_exe.pack(self.exe, output)
        return output

    def test_same_exe_produces_identical_bytes_with_fixed_times_and_order(self):
        os.utime(self.exe, (946684800, 946684800))
        first = self.pack('first.zip')
        # Source metadata must not leak into the download. No wall-clock sleep needed.
        os.utime(self.exe, (1700000000, 1700000000))
        second = self.pack('second.zip')
        self.assertEqual(first.read_bytes(), second.read_bytes())
        for output in (first, second):
            with zipfile.ZipFile(output) as archive:
                self.assertEqual(archive.namelist(), [GUIDE, EXE])
                self.assertEqual([entry.date_time for entry in archive.infolist()],
                                 [(2026, 1, 1, 0, 0, 0)] * 2)

    def test_zip_contains_only_exe_and_guide_with_expected_contents(self):
        with zipfile.ZipFile(self.pack('contents.zip')) as archive:
            self.assertCountEqual(archive.namelist(), [EXE, GUIDE])
            self.assertEqual(archive.read(EXE), self.binary)
            self.assertEqual(archive.read(GUIDE), pack_exe.RUN_ME_FIRST.encode('utf-8'))

    def test_guide_options_match_readme(self):
        readme = (ROOT / 'builders/dist/solidedge/README.md').read_text(encoding='utf-8')
        with zipfile.ZipFile(self.pack('guide.zip')) as archive:
            guide = archive.read(GUIDE).decode('utf-8')
        readme_options = re.findall(r'\*\*(Yes|No|Cancel)\*\* ([^;\n]+)', readme)
        guide_options = re.findall(r'^\s+(Yes|No|Cancel)\s+= ([^\r\n]+)', guide, re.M)
        self.assertEqual([label for label, _ in readme_options], ['Yes', 'No', 'Cancel'])
        self.assertEqual([label for label, _ in guide_options], ['Yes', 'No', 'Cancel'])
        # Wording differs between Markdown and plain text; the choices must agree
        # on the action, approximate duration, part size and continuation prompt.
        patterns = [r'builds? every recipe .*about 15 minutes',
                    r'builds? in short parts of about 20 recipes .*about 5 minutes each.*asks which part.*offers the next one',
                    r'stops?\.?$']
        for options in (readme_options, guide_options):
            for (label, description), pattern in zip(options, patterns):
                with self.subTest(option=label, description=description):
                    self.assertRegex(description, pattern)


if __name__ == '__main__':
    unittest.main()
