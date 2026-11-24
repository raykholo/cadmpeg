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


def own_name_reads(text):
    """Problems: 'Function F reads its own name as the condition of IIf, IIf(F, ...): in a function with required parameters that is a call
    of F without its arguments, "Compile error: Argument not optional" (2026.11.24.6 review: IIf(ChildCheck, ...) inside ChildCheck). Narrower than
    every own-name read on purpose: the shipped macro (which compiled and ran in the field) has 19 other own-name reads (``F = F & x``,
    ``Require F, ...``, ``F.Member``, ``Array(F)``), so only the IIf condition form of the review is flagged."""
    problems = []
    for name, (required, body) in functions(text).items():
        if not required:
            continue
        for raw in body.splitlines():
            line = code_only(re.sub(r'^\s*\d+\s+', '', raw))
            for stmt in line.split(':'):
                stmt = re.sub(r'^\s*(?:(?:If|ElseIf)\b.*?\bThen\s+|Else\s+)?', '', stmt)
                stmt = re.sub(r'^(?:Set\s+)?' + name + r'\s*=(?!=)', '', stmt, flags=re.I)
                if re.search(r'\bIIf\s*\(\s*' + name + r'\s*,', stmt, re.I):
                    problems.append('%s reads its own name: %s' % (name, raw.strip()))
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
# VBA keywords, built-in functions and constants, and the host's globals: names a macro may use undeclared.
VBA_BUILTINS = set("""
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
            for m in re.finditer(r'(?<![\w.!#])([A-Za-z_]\w*)[$%&#!@]?(?!\s*:=)', s):
                if m.group(1).lower() not in module and m.group(1).lower() not in names:
                    found.add(m.group(1))
    return sorted(found)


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

    def test_no_function_with_required_parameters_reads_its_own_name(self):
        self.assertEqual(own_name_reads(MACRO.read_text(encoding='utf-8')), [])

    def test_the_own_name_lint_catches_the_childcheck_defect_that_the_older_lint_misses(self):
        bad = ('Private Function ChildCheck(ByVal path As String, ByRef text As String) As Boolean\n    ChildCheck = (path = "a")\n'
               '    text = "x" & IIf(ChildCheck, "yes", "no")\nEnd Function\n')
        self.assertEqual(bare_references(bad), [])   # the older lint exempts a function reading its own name
        self.assertEqual(own_name_reads(bad), ['ChildCheck reads its own name: text = "x" & IIf(ChildCheck, "yes", "no")'])
        good = bad.replace('IIf(ChildCheck,', 'IIf(path = "a",')
        self.assertEqual(own_name_reads(good), [])
        self.assertEqual(own_name_reads('Private Function F() As Long\n    x = F\nEnd Function\n'), [])   # no required parameters: a plain call

    def test_every_assigned_variable_is_declared(self):
        self.assertEqual(undeclared(MACRO.read_text(encoding='utf-8')), [])

    def test_the_declaration_lint_catches_the_2026_11_24_4_defect(self):
        bad = ('Option Explicit\nPrivate shared As Long\nPublic Sub main()\n    Dim finishText As String\n'
               '299     zipMade = MakeZip("x")\n    shared = 1: finishText = "a"\nEnd Sub\n'
               'Private Function MakeZip(ByVal folder As String) As Boolean\n    MakeZip = True\n    folder = ""\nEnd Function\n')
        self.assertEqual(undeclared(bad), [('main', 'zipMade')])

    def test_every_name_used_in_either_macro_is_declared(self):
        for path in (MACRO, LAUNCHER):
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


if __name__ == '__main__':
    unittest.main()
