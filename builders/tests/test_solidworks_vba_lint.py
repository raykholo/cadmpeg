"""VBA mistakes the compile gates miss (2026.11.22.4: FlangeFeature assigned its result to EdgeFlange,
which VBA reads as a call to EdgeFlange without its arguments: "Compile error: Argument not optional").

Round 8 widens the check: inside a function body, no reference to ANOTHER function that has required parameters
may appear without parentheses, whether it is assigned to or read (``Set Other = x``, ``y = Other``, ``f(Other)``).
Excluded: a call statement of the form ``Name arg, arg`` (a function used as a statement), a function reading or
assigning its OWN name (its return value), a member access (``obj.Name``) and anything inside a string or comment."""
import pathlib
import re
import unittest

MACRO = pathlib.Path(__file__).resolve().parents[1] / 'dist' / 'solidworks' / 'FixtureBuilder.bas'
HEADER = re.compile(r'^(?:Private |Public )?Function (\w+)\(([^)]*)\)', re.M)
ASSIGN = re.compile(r'^\s*(?:\d+\s+)?(?:Set\s+)?(\w+)\s*=', re.M)


def functions(text):
    """{name: (required parameter count, body text)} for every Function in the macro."""
    found = {}
    for match in HEADER.finditer(text):
        parameters = [p.strip() for p in match.group(2).split(',') if p.strip()]
        required = [p for p in parameters if not p.startswith(('Optional', 'ParamArray'))]
        found[match.group(1)] = (len(required), text[match.end():text.index('End Function', match.end())])
    return found


def code_only(line):
    """The line without string literals (kept as "") and without the trailing comment."""
    out, inside, i = [], False, 0
    while i < len(line):
        ch = line[i]
        if ch == '"':
            if inside and line[i + 1:i + 2] == '"':
                i += 2
                continue
            inside = not inside
            out.append('"')
        elif ch == "'" and not inside:
            break
        elif not inside:
            out.append(ch)
        i += 1
    return ''.join(out)


def bare_references(text):
    """Problems: 'Function F refers to G without parentheses' for G another function with required parameters."""
    table = functions(text)
    needing = {name for name, (required, _) in table.items() if required}
    problems = []
    for name, (_, body) in table.items():
        for raw in body.splitlines():
            line = code_only(raw)
            for other in needing:
                if other == name:
                    continue
                for match in re.finditer(r'(?<![\w.])' + other + r'\b(?!\s*\()', line):
                    before, after = line[:match.start()], line[match.end():]
                    statement = re.search(r'(?:^\s*(?:\d+\s+)?|\bThen\s+|\bElse\s+|:\s*)$', before) is not None
                    if statement and re.match(r'\s+[^\s=]', after):
                        continue  # a call statement: Name arg, arg
                    problems.append('%s refers to %s without parentheses: %s' % (name, other, raw.strip()))
    return problems


class VbaLintTests(unittest.TestCase):
    def test_a_function_only_assigns_its_own_return_value(self):
        text = MACRO.read_text(encoding='utf-8')
        names = set(functions(text))
        problems = []
        for name, (_, body) in functions(text).items():
            for target in ASSIGN.findall(body):
                if target in names and target != name:
                    problems.append('%s assigns to %s' % (name, target))
        self.assertEqual(problems, [])

    def test_no_function_refers_to_another_function_that_needs_arguments_without_parentheses(self):
        self.assertEqual(bare_references(MACRO.read_text(encoding='utf-8')), [])

    def test_the_lint_catches_the_2026_11_22_4_defect(self):
        bad = ('Private Function EdgeFlange(ByVal a As Long) As Object\n    Set EdgeFlange = FlangeFeature(1)\nEnd Function\n'
               'Private Function FlangeFeature(ByVal n As Long) As Object\n    Set EdgeFlange = feature\nEnd Function\n')
        found = []
        for name, (_, body) in functions(bad).items():
            found += [t for t in ASSIGN.findall(body) if t in functions(bad) and t != name]
        self.assertEqual(found, ['EdgeFlange'])
        self.assertEqual(bare_references(bad), ['FlangeFeature refers to EdgeFlange without parentheses: Set EdgeFlange = feature'])

    def test_the_widened_lint_flags_reads_and_arguments_and_spares_the_allowed_forms(self):
        template = ('Private Function Other(ByVal a As Long) As Long\n    Other = a\nEnd Function\n'
                    'Private Function Free() As Long\n    Free = 1\nEnd Function\n'
                    'Private Function Host(ByVal a As Long) As Long\n%s\nEnd Function\n')
        flagged = ('    x = Other', '    Set y = Other', '    x = Foo(Other)', '    x = 1 + Other', '    If Other Then x = 2', '    x = Other', '    Other')
        for line in flagged:
            with self.subTest(line=line):
                self.assertEqual(len(bare_references(template % line)), 1, line)
        allowed = ('    x = Other(1)', '    x = Other (1)', '    Other 1, 2', '    If a Then Other 1', '    x = 1: Other 2', '    x = Free',
                   '    Host = 3', '    x = Host', '    x = obj.Other', '    x = "Other"', "    x = 1 ' Other", '    x = "a ""Other"" b"')
        for line in allowed:
            with self.subTest(line=line):
                self.assertEqual(bare_references(template % line), [], line)


if __name__ == '__main__':
    unittest.main()
