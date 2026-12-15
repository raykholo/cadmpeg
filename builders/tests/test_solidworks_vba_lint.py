"""VBA mistakes the compile gates miss (2026.11.22.4: FlangeFeature assigned its result to EdgeFlange,
which VBA reads as a call to EdgeFlange without its arguments: "Compile error: Argument not optional").

Round 8 widens the check: inside a function body, no reference to ANOTHER function that has required parameters
may appear without parentheses, whether it is assigned to or read (``Set Other = x``, ``y = Other``, ``f(Other)``).
Excluded: a call statement of the form ``Name arg, arg`` (a function used as a statement), a function reading or
assigning its OWN name (its return value), a member access (``obj.Name``) and anything inside a string or comment."""
import pathlib
import re
import unittest
from pathlib import Path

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


def undeclared(src):
    """(procedure, name) for every assignment to a name declared nowhere: Option Explicit makes that
    "Compile error: Variable not defined" (2026.11.24.4: zipMade in main)."""
    lines = src.replace(' _\n', ' ').splitlines()
    mod = set(); procs = []; cur = None
    proc_re = re.compile(r'^\s*(?:Public |Private |Friend )?(?:Static )?(Sub|Function|Property (?:Get|Let|Set))\s+(\w+)\s*\((.*)\)', re.I)
    end_re = re.compile(r'^\s*End (Sub|Function|Property)\b', re.I)
    decl_re = re.compile(r'^\s*(?:Dim|Static|Private|Public|Global|Const|Private Const|Public Const)\s+(.*)$', re.I)
    for ln in lines:
        s = re.sub(r'^\d+\s+', '', re.sub(r"'.*$", '', re.sub(r'"[^"]*"', '""', ln)))
        m = proc_re.match(s)
        if m:
            mod.add(m.group(2).lower())
            params = set(re.findall(r'(?:ByVal |ByRef |Optional |ParamArray )*(\w+)(?:\(\))?\s*(?:As\s+\w+)?(?:\s*=\s*[^,]+)?(?:,|$)', m.group(3)))
            cur = {'name': m.group(2), 'decl': {p.lower() for p in params} | {m.group(2).lower()}, 'body': []}
            procs.append(cur); continue
        if cur is not None and end_re.match(s):
            cur = None; continue
        d = decl_re.match(s)
        if d and not re.match(r'^\s*(Private|Public)\s+(Sub|Function|Property|Enum|Type|Declare)\b', s, re.I):
            names = {n.lower() for n in re.findall(r'(?:^|,)\s*(?:WithEvents\s+)?(\w+)', d.group(1))}
            (cur['decl'] if cur else mod).update(names)
            continue
        e = re.match(r'^\s*(?:Private |Public )?Enum\s+\w+', s, re.I)
        if cur is None:
            em = re.match(r'^\s*(\w+)\s*(=|$)', s)
            if em: mod.add(em.group(1).lower())
            continue
        cur['body'].append(s)
    bad = []
    for p in procs:
        for s in p['body']:
            for stmt in s.split(':'):
                m = re.match(r'^\s*(?:Set\s+)?(\w+)\s*=', stmt, re.I)
                if m and m.group(1).lower() not in p['decl'] | mod and not re.match(r'^\s*(If|ElseIf|Do|Loop|While|Case|For|Select)\b', stmt, re.I):
                    bad.append((p['name'], m.group(1)))
    return sorted(set(bad))


LAUNCHER = MACRO.with_name('FixtureLauncher.bas')
DRAWINGS = MACRO.with_name('FixtureDrawings.bas')
# VBA keywords, built-in functions and constants, and the host's globals: names a macro may use undeclared.
VBA_BUILTINS = set("""strptr varptr objptr clngptr 
and as call case const dim do each else elseif empty end erase error exit explicit false for friend function get global gosub goto if
in is let like loop me mod new next not nothing null on option optional or preserve private property public redim rem resume return
select set static step stop sub then to true type typeof until wend while with xor byval byref paramarray withevents line input output
open close print append binary random write lock unlock base compare text attribute declare lib alias
abs array asc atn cbool cbyte ccur cdate cdbl chr cint clng cos csng cstr cvar createobject date dateadd datediff day dir doevents environ
eof erl err exp filelen fix format freefile getobject getsetting hex hour iif instr instrrev int isarray isdate isempty iserror ismissing
isnull isnumeric isobject join kill lbound lcase left len log ltrim mid minute mkdir month msgbox now oct replace rgb right rmdir rnd
round rtrim savesetting second sgn shell sin space split sqr str strcomp strconv string strreverse tan time timer trim typename ubound
ucase val vartype weekday year collection inputbox enum
vbcr vblf vbcrlf vbnewline vbtab vbnullstring vbbinarycompare vbtextcompare vbyes vbno vbyesno vbyesnocancel vbcancel vbok vbokonly
vbokcancel vbquestion vbinformation vbexclamation vbcritical vbdefaultbutton1 vbdefaultbutton2 vbobjecterror vbhide vbnormalfocus
application sldworks
access lof put read ascw chrw seek vbfromunicode
""".split())


def code_lines(src):
    """Each logical line without strings (kept as ""), comments or a leading line number; continuations joined."""
    return [re.sub(r'^\s*\d+\s+', '', code_only(raw)) for raw in src.replace(' _\n', ' ').splitlines()]


def undeclared_reads(src):
    """Every name a macro uses (read or assigned) that is declared neither in its own procedure (Dim, Static, Const,
    parameters, labels) nor at module level, and is not a VBA keyword, built-in or host global: with Option Explicit,
    SolidWorks refuses to compile it ("Variable not defined"; 2026.11.24.4: zipMade in main)."""
    lines = code_lines(src)
    proc = re.compile(r'^\s*(?:Public |Private |Friend )?(?:Static )?(?:Sub|Function|Property (?:Get|Let|Set))\s+(\w+)\s*\((.*)\)', re.I)
    end_proc = re.compile(r'^\s*End (?:Sub|Function|Property)\b', re.I)
    decl = re.compile(r'\b(?:Dim|Static|Const|Private|Public|Global|ReDim)\s+(?:Const\s+|Preserve\s+|WithEvents\s+)?(.*)', re.I)
    module, bodies, current, in_enum = set(VBA_BUILTINS), [], None, False
    for s in lines:
        if re.match(r'^\s*(?:Private |Public )?Enum\s+(\w+)', s, re.I):
            module.add(s.split()[-1].lower()); in_enum = True; continue
        if re.match(r'^\s*End Enum\b', s, re.I):
            in_enum = False; continue
        if in_enum:
            m = re.match(r'^\s*(\w+)', s)
            if m: module.add(m.group(1).lower())
            continue
        t_ = re.match(r'^\s*(?:Private |Public )?Type\s+(\w+)', s, re.I)
        if t_: module.add(t_.group(1).lower())
        dec = re.match(r'^\s*(?:Private |Public )?Declare\s+(?:PtrSafe\s+)?(?:Function|Sub)\s+(\w+)', s, re.I)
        if dec:
            module.add(dec.group(1).lower()); continue
        m = proc.match(s)
        if m:
            module.add(m.group(1).lower())
            names = {n.lower() for n in re.findall(r'(?:ByVal |ByRef |Optional |ParamArray )*(\w+)(?:\(\))?(?:\s+As\s+\w+)?(?:\s*=\s*[^,]+)?', m.group(2))}
            current = (names, [])
            bodies.append(current)
            continue
        if current is not None and end_proc.match(s):
            current = None; continue
        scope = module if current is None else current[0]
        for d in decl.finditer(s):
            scope.update(n.lower() for n in re.findall(r'(?:^|,)\s*(?:WithEvents\s+|Preserve\s+)?(\w+)', d.group(1)))
        label = re.match(r'^\s*(\w+):(?!=)', s)
        if label: scope.add(label.group(1).lower())
        if current is not None:
            current[1].append(s)
    found = set()
    for names, body in bodies:
        for s in body:
            if re.match(r'^\s*(?:Declare|Attribute|Option)\b', s, re.I):
                continue
            s = re.sub(r'"[^"]*"', '', s)
            s = re.sub(r'\bAs\s+(?:New\s+)?\w+(?:\.\w+)?', '', s, flags=re.I)
            s = re.sub(r'&[Hh][0-9A-Fa-f]+&?', '0', s)  # hex literals (&H800C&) are numbers, not names
            for m in re.finditer(r'(?<![\w.!#])([A-Za-z_]\w*)[$%&#!@]?(?!\s*:=)', s):
                if m.group(1).lower() not in module and m.group(1).lower() not in names:
                    found.add(m.group(1))
    return sorted(found)


class VbaLintTests(unittest.TestCase):
    def test_a_function_only_assigns_its_own_return_value(self):
        for path in (MACRO, DRAWINGS):
            text = path.read_text(encoding='utf-8')
            names = set(functions(text))
            problems = []
            for name, (_, body) in functions(text).items():
                for target in ASSIGN.findall(body):
                    if target in names and target != name:
                        problems.append('%s assigns to %s' % (name, target))
            self.assertEqual(problems, [], path.name)

    def test_no_function_refers_to_another_function_that_needs_arguments_without_parentheses(self):
        for path in (MACRO, DRAWINGS):
            self.assertEqual(bare_references(path.read_text(encoding='utf-8')), [], path.name)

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

    def test_every_assigned_variable_is_declared(self):
        for path in (MACRO, DRAWINGS):
            self.assertEqual(undeclared(path.read_text(encoding='utf-8')), [], path.name)

    def test_the_declaration_lint_catches_the_2026_11_24_4_defect(self):
        bad = ('Option Explicit\nPrivate shared As Long\nPublic Sub main()\n    Dim finishText As String\n'
               '299     zipMade = MakeZip("x")\n    shared = 1: finishText = "a"\nEnd Sub\n'
               'Private Function MakeZip(ByVal folder As String) As Boolean\n    MakeZip = True\n    folder = ""\nEnd Function\n')
        self.assertEqual(undeclared(bad), [('main', 'zipMade')])

    def test_every_name_used_in_every_macro_is_declared(self):
        for path in (MACRO, LAUNCHER, DRAWINGS):
            with self.subTest(macro=path.name):
                self.assertEqual(undeclared_reads(path.read_text(encoding='utf-8')), [])

    def test_the_read_lint_flags_undeclared_reads_and_spares_builtins_labels_and_members(self):
        bad = ('Option Explicit\nPrivate Enum Mode\n    modeA = 1\nEnd Enum\nPrivate Const LIMIT As Long = 3\n'
               'Public Sub main()\n    Dim built As Long\n    On Error GoTo Fatal\n'
               '    If zipMade Then built = CLng(Len("ghost")) + LIMIT + modeA\n'
               '    MsgBox CStr(built) & vbCrLf, vbInformation\n    Application.SendMsgToUser2 total, 0, 0\n'
               '    built = obj.Missing: Helper x:=1\nFatal:\n    Exit Sub\nEnd Sub\n'
               'Private Sub Helper(ByVal x As Long)\nEnd Sub\n')
        self.assertEqual(undeclared_reads(bad), ['obj', 'total', 'zipMade'])



class LibreOfficeGateTests(unittest.TestCase):
    """CI compiles every macro with LibreOffice Basic (builders/ci/proof.sh), which refuses a Function with an array return
    type such as "As Byte()" (2026.12.02.1: "expected sentinel, got None" on ZipNameBytes). Return As Variant instead."""

    def test_no_function_returns_an_array_type(self):
        import glob
        for path in sorted(glob.glob(str(Path(__file__).resolve().parents[1] / 'dist' / 'solidworks' / '*.bas'))):
            text = Path(path).read_text(encoding='utf-8', errors='replace')
            with self.subTest(macro=Path(path).name):
                self.assertEqual(re.findall(r'(?m)^\s*(?:Private |Public )?Function \w+\([^)]*\)\s+As\s+\w+\(\)', text), [])


BUILDERS = MACRO.parents[2]


def logical_code(text):
    """Mask VB strings/comments, join continuations, retain source line numbers."""
    pending = ''
    start = 1
    for number, raw in enumerate(text.splitlines(), 1):
        if not pending:
            start = number
        line = code_only(raw)
        if re.match(r'^\s*Rem(?:\s|$)', line, re.I):
            line = ''
        if re.search(r'\s_\s*$', line):
            pending += re.sub(r'\s_\s*$', ' ', line)
            continue
        yield start, pending + line
        pending = ''
    if pending:
        yield start, pending


def inventor_findings(text):
    """Cheap generated-iLogic syntax checks; deliberately not a VB compiler."""
    problems, stack = [], []
    for number, line in logical_code(text):
        if (re.search(r'(?<![\w.])(?:elif|def|None)\b|\bin\s+params\b', line)
                or re.search(r'\bif\b.*:\s*$', line)):
            problems.append((number, 'Python syntax'))
        # Colons separate VB statements, except within the strings already masked.
        for statement in line.split(':'):
            statement = statement.strip()
            end = re.match(r'^(End\s+(If|Try|Function)|Next)\b', statement, re.I)
            if end:
                kind = (end.group(2) or 'For').lower()
                if not stack or stack[-1][0] != kind:
                    problems.append((number, 'unmatched ' + end.group(0)))
                else:
                    stack.pop()
                continue
            kind = None
            if re.match(r'^If\b.*\bThen\s*$', statement, re.I):
                kind = 'if'
            elif re.match(r'^For\b', statement, re.I):
                kind = 'for'
            elif re.fullmatch(r'Try', statement, re.I):
                kind = 'try'
            elif re.match(r'^(?:(?:Public|Private|Friend|Shared|Overloads|Overrides|Async)\s+)*Function\s+\w+', statement, re.I):
                kind = 'function'
            if kind:
                stack.append((kind, number))
    problems.extend((number, 'unclosed ' + kind) for kind, number in stack)
    return problems


def grammar_reserved_names():
    source = (BUILDERS / 'ci' / 'ParseVba.java').read_text(encoding='utf-8')
    declaration = source.split('static final Set<String> RESERVED =', 1)[1].split(').split(', 1)[0]
    words = ''.join(re.findall(r'"([^"\n]*)"', declaration)).split()
    assert 'circle' in words, 'could not read VBA grammar reserved names'
    return set(words)


def declaration_parts(text):
    """Split declaration lists without splitting array bounds or default calls."""
    depth, start = 0, 0
    for i, ch in enumerate(text):
        if ch == '(':
            depth += 1
        elif ch == ')':
            depth -= 1
        elif ch == ',' and depth == 0:
            yield text[start:i]
            start = i + 1
    yield text[start:]


def reserved_declarations(text, reserved):
    problems = []
    for number, line in logical_code(text):
        for statement in line.split(':'):
            dim = re.match(r'^\s*Dim\s+(.*)', statement, re.I)
            proc = re.match(r'^\s*(?:(?:Public|Private|Friend|Static)\s+)*(?:Sub|Function|Property\s+(?:Get|Let|Set))\s+\w+\s*\((.*)\)', statement, re.I)
            declarations = dim.group(1) if dim else proc.group(1) if proc else None
            if declarations is None:
                continue
            for part in declaration_parts(declarations):
                name = re.match(r'\s*(?:(?:Optional|ByVal|ByRef|ParamArray|WithEvents)\s+)*(\w+)', part, re.I)
                if name:
                    word = name.group(1).lower()
                    if word in reserved or word.startswith('vb_'):
                        problems.append((number, word))
    return problems


class GeneratedSyntaxTests(unittest.TestCase):
    def test_generated_inventor(self):
        path = BUILDERS / 'dist' / 'inventor' / 'build_inventor.vb'
        self.assertEqual(inventor_findings(path.read_text(encoding='utf-8')), [])

    def test_python_rules(self):
        for snippet in ('if "x" in params:', 'elif ready:', 'def build():',
                        'value = None', 'value = x in params'):
            with self.subTest(snippet=snippet):
                self.assertTrue(inventor_findings(snippet))
        harmless = ('x = "if x: elif def None in params"\n'
                    "' None\nRem def x():\n"
                    'x = "escaped ""None"""')
        self.assertEqual(inventor_findings(harmless), [])
        self.assertEqual(inventor_findings('x = FileShare.None'), [])

    def test_block_rules(self):
        for opening, closing in (('If ready Then', 'End If'), ('For i = 0 To 1', 'Next'),
                                 ('Try', 'End Try'), ('Function F() As Boolean', 'End Function')):
            with self.subTest(opening=opening):
                self.assertTrue(inventor_findings(opening))
                self.assertTrue(inventor_findings(closing))
                self.assertEqual(inventor_findings(opening + '\n' + closing), [])
        self.assertTrue(inventor_findings('If ready Then\nTry\nEnd If\nEnd Try'))
        self.assertEqual(inventor_findings('If ready Then x = 1\nIf ready Then x = 2: x = 3'), [])

    def test_generated_vba_reserved_names(self):
        reserved = grammar_reserved_names()
        paths = sorted(MACRO.parent.glob('*.bas'))
        self.assertTrue(paths)
        for path in paths:
            with self.subTest(macro=path.name):
                self.assertEqual(reserved_declarations(path.read_text(encoding='utf-8'), reserved), [])

    def test_reserved_name_rules(self):
        reserved = grammar_reserved_names()
        for word in sorted(reserved | {'vb_private'}):
            for snippet in (f'Dim safe As Long, {word} As Object',
                            f'Private Function F(ByVal {word} As Object) As Boolean'):
                with self.subTest(snippet=snippet):
                    self.assertTrue(reserved_declarations(snippet, reserved))
        self.assertEqual(reserved_declarations(
            'Dim safe(1, 2) As Long, other As Object\n'
            'Sub F(Optional ByVal safe As String = "circle, if")\n'
            'obj.circle = "Dim circle As Object" \' Dim circle As Object\n'
            'Rem Dim circle As Object', reserved), [])

if __name__ == '__main__':
    unittest.main()
