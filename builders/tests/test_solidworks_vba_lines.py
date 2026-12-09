"""The VBA editor's line limits, on every SolidWorks macro we ship.

Field 2026.11.27.1 (a volunteer, SolidWorks 2026): two not-scripted reasons were 1040 and 1038 characters on one line, and the VBA editor's import
broke them inside the string, so the macro did not compile. The editor takes at most 1023 characters on a line and 24 line continuations in
one statement."""
import re
import unittest
from pathlib import Path

from builders.gen import emit_solidworks as sw

ROOT = Path(__file__).resolve().parents[2]
MACROS = ['FixtureBuilder.bas', 'FixtureDrawings.bas', 'FixtureLauncher.bas']


class VbaLineLimits(unittest.TestCase):
    def lines(self, name):
        return (ROOT / 'builders' / 'dist' / 'solidworks' / name).read_text(encoding='utf-8').splitlines()

    def test_no_line_of_any_macro_is_over_1023_characters(self):
        for name in MACROS:
            with self.subTest(name=name):
                long = [(n, len(l)) for n, l in enumerate(self.lines(name), 1) if len(l) > sw.VBA_MAX_LINE]
                self.assertEqual(long, [])

    def test_no_statement_has_more_than_24_continuations(self):
        for name in MACROS:
            run = 0
            for number, line in enumerate(self.lines(name), 1):
                run = run + 1 if line.endswith(' _') else 0
                self.assertLessEqual(run, 24, '%s line %d' % (name, number))

    def test_a_long_string_is_written_in_joined_pieces_that_read_back_as_the_same_text(self):
        text = 'a "quoted" word ' * 120          # 1920 characters, quotes on the piece edges too
        literal = sw._vb(text)
        self.assertTrue(all(len(l) <= sw.VBA_MAX_LINE for l in literal.splitlines()))
        self.assertGreater(len(literal.splitlines()), 1)
        pieces = re.findall(r'"((?:[^"]|"")*)"', literal)
        self.assertEqual(''.join(p.replace('""', '"') for p in pieces), text)
        self.assertEqual(sw._vb('short'), '"short"')

    def test_the_two_field_reasons_are_split(self):
        macro = '\n'.join(self.lines('FixtureBuilder.bas'))
        # Case numbers follow the recipe list, so find each reason by its text.
        for reason in ('Unsupported = "sheetmetal hem teardrop:', 'Unsupported = "sheetmetal hem rolled:'):
            start = re.search(r'Case \d+: ' + re.escape(reason), macro).start()
            self.assertTrue(macro[start:macro.index('\n', start)].endswith('" & _'), reason)


if __name__ == '__main__':
    unittest.main()
