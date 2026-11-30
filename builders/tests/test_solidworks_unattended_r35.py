"""2026.11.30.2: inside SolidWorks' VBA, SESSIONNAME is empty on a normal desktop (field run of 2026.11.29.1: the
user name notice, the name box and the finish message were all skipped as "unattended"). Only FIXTURE_UNATTENDED=1
may make a run unattended, in both macros and in the Python twin."""
import pathlib
import re
import unittest

DIST = pathlib.Path(__file__).resolve().parents[1] / 'dist' / 'solidworks'


class UnattendedOnlyByFlag(unittest.TestCase):
    def test_vba_reads_only_the_flag(self):
        for name in ('FixtureBuilder.bas', 'FixtureDrawings.bas'):
            text = (DIST / name).read_text(encoding='utf-8', errors='replace')
            body = re.search(r'Private Function IsUnattended\(\) As Boolean\n(.*?)End Function', text, re.S)
            self.assertIsNotNone(body, name)
            code = [line for line in body.group(1).splitlines() if not line.strip().startswith("'")]
            self.assertEqual(len(code), 1, name)
            self.assertIn('Environ$("FIXTURE_UNATTENDED")', code[0])
            self.assertNotIn('SESSIONNAME', code[0])
            self.assertNotIn('Environ$("SESSIONNAME")', text, name)

    def test_python_twin_does_not_read_sessionname(self):
        for name in ('build_solidworks.py', 'build_solidworks_drawings.py'):
            self.assertNotIn('SESSIONNAME', (DIST / name).read_text(encoding='utf-8'), name)


if __name__ == '__main__':
    unittest.main()
