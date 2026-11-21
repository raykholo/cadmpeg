"""VBA mistakes the compile gates miss (2026.11.22.4: FlangeFeature assigned its result to EdgeFlange,
which VBA reads as a call to EdgeFlange without its arguments: "Compile error: Argument not optional")."""
import pathlib
import re
import unittest

MACRO = pathlib.Path(__file__).resolve().parents[1] / 'dist' / 'solidworks' / 'FixtureBuilder.bas'
HEADER = re.compile(r'^(?:Private |Public )?Function (\w+)\(', re.M)
ASSIGN = re.compile(r'^\s*(?:\d+\s+)?(?:Set\s+)?(\w+)\s*=', re.M)


class VbaLintTests(unittest.TestCase):
    def test_a_function_only_assigns_its_own_return_value(self):
        text = MACRO.read_text(encoding='utf-8')
        names = set(HEADER.findall(text))
        problems = []
        for match in HEADER.finditer(text):
            name = match.group(1)
            body = text[match.end():text.index('End Function', match.end())]
            for target in ASSIGN.findall(body):
                if target in names and target != name:
                    problems.append('%s assigns to %s' % (name, target))
        self.assertEqual(problems, [])

    def test_the_lint_catches_the_2026_11_22_4_defect(self):
        bad = ('Private Function EdgeFlange(ByVal a As Long) As Object\n    Set EdgeFlange = FlangeFeature(1)\nEnd Function\n'
               'Private Function FlangeFeature(ByVal n As Long) As Object\n    Set EdgeFlange = feature\nEnd Function\n')
        names = set(HEADER.findall(bad))
        found = []
        for match in HEADER.finditer(bad):
            body = bad[match.end():bad.index('End Function', match.end())]
            found += [t for t in ASSIGN.findall(body) if t in names and t != match.group(1)]
        self.assertEqual(found, ['EdgeFlange'])


if __name__ == '__main__':
    unittest.main()
