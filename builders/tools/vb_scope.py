"""Conservative lexical local-scope check for generated VB (not a type checker).

Unknown identifiers are external names; only names declared in the same procedure
are checked. Diagnostics use physical source lines, independent of VB line labels.
"""
import re
from dataclasses import dataclass, field


@dataclass
class Scope:
    kind: str
    line: int
    parent: object = None
    names: dict = field(default_factory=dict)


def statements(source):
    """Strip literals/comments, join continuations, split statement separators."""
    pending = ''
    first = 1
    depth = 0
    for number, raw in enumerate(source.splitlines(), 1):
        # Doubled quotes escape a quote in VB; apostrophes inside strings are inert.
        code = re.sub(r'"(?:[^"\n]|"")*"[cC]?', ' 0 ', raw)
        code = code.split("'", 1)[0]
        code = re.sub(r'^\s*\d+\s*:?', '', code)
        if not pending:
            first = number
        explicit = bool(re.search(r'\s_\s*$', code))
        code = re.sub(r'\s_\s*$', '', code)
        pending += ' ' + code
        depth += code.count('(') + code.count('{') - code.count(')') - code.count('}')
        if explicit or depth > 0:
            continue
        parts = re.split(r':(?!=)', pending)
        if re.search(r'(?i)\bif\b.*\bthen\s+\S', parts[0]):
            parts = [piece for part in parts
                     for piece in re.split(r'(?i)\b(else)\b', part)]
        for part in parts:
            part = part.strip()
            if re.match(r'(?i)^rem(?:\s|$)', part):
                break
            if part:
                yield first, part.lower()
        yield first, '<eol>'
        pending = ''
    if pending.strip():
        yield first, pending.strip().lower()


def comma_parts(text):
    depth = 0
    start = 0
    for i, char in enumerate(text):
        if char in '({':
            depth += 1
        elif char in ')}':
            depth -= 1
        elif char == ',' and depth == 0:
            yield text[start:i]
            start = i + 1
    yield text[start:]


def check_source(source):
    """Return diagnostic strings for escaped locals, duplicate locals and blocks."""
    errors = []
    stack = []
    declarations = []
    uses = []
    procedure = None

    def push(kind, line):
        scope = Scope(kind, line, stack[-1] if stack else None)
        stack.append(scope)
        return scope

    def close(kind, line):
        if not stack or stack[-1].kind != kind:
            errors.append(f'{line}: unbalanced {kind} terminator')
        else:
            stack.pop()

    def declare(name, line):
        scope = stack[-1]
        declarations.append((procedure, scope, name, line))
        scope.names.setdefault(name, line)

    def record(text, line):
        # Single-expression lambdas introduce parameters up to their enclosing
        # argument separator/closing parenthesis, not into the procedure scope.
        lambdas = []
        for match in re.finditer(r'\bfunction\s*\(([^()]*)\)', text):
            params = {re.sub(r'^\s*(?:byval|byref)\s+', '', p).strip().split()[0]
                      for p in comma_parts(match[1]) if p.strip()}
            depth = 0
            end = len(text)
            for i in range(match.end(), len(text)):
                char = text[i]
                if char == '(':
                    depth += 1
                elif char == ')':
                    if depth == 0:
                        end = i
                        break
                    depth -= 1
                elif char == ',' and depth == 0:
                    end = i
                    break
            lambdas.append((match.start(), end, params))
        for token in re.finditer(r'(?<![\w.])\b[a-z_]\w*\b', text):
            if any(start <= token.start() < end and token.group() in params
                   for start, end, params in lambdas):
                continue
            if text[token.end():].lstrip().startswith(':='):
                continue
            uses.append((procedure, stack[-1], token.group(), line))

    for line, text in statements(source):
        if text == '<eol>':
            if (len(stack) > 1 and stack[-1].kind == 'branch'
                    and stack[-2].kind == 'inline'):
                stack.pop()
            while stack and stack[-1].kind == 'inline':
                stack.pop()
            continue
        start = re.match(r'(?:(?:public|private|friend|protected|shared|overloads|overrides|async|iterator)\s+)*(sub|function)\s+\w+\s*\((.*)\)', text)
        accessor = re.match(r'^(get|set)\b(.*)', text)
        if start or (accessor and procedure is None):
            if stack:
                errors.append(f'{line}: unbalanced procedure start')
                stack.clear()
            kind = start[1] if start else accessor[1]
            procedure = push(kind, line)
            params = start[2] if start else accessor[2].strip('() ')
            for param in comma_parts(params):
                match = re.match(r'\s*(?:(?:byval|byref|optional|paramarray)\s+)*(\w+)\s*(?:\(|as\b)', param)
                if match:
                    declare(match[1], line)
            continue
        end = re.match(r'^end (sub|function|get|set)\b', text)
        if end:
            close(end[1], line)
            if stack:
                errors.append(f'{line}: unbalanced procedure end; open {stack[-1].kind}')
                stack.clear()
            procedure = None
            continue
        if procedure is None:
            continue
        end = re.match(r'^(?:end (try|if|while|using|with|select|synclock)|\b(next)\b|\b(loop)\b)', text)
        if end:
            kind = end[1] or ('for' if end[2] else 'do')
            record(text[end.end():], line)
            # Try/If/Select have a container plus a sibling branch scope.
            if stack[-1].kind == 'branch':
                stack.pop()
            close(kind, line)
            continue
        branch = re.match(r'^(catch|finally|elseif|else|case)\b', text)
        if branch:
            expected = {'catch': 'try', 'finally': 'try', 'elseif': 'if',
                        'else': 'if', 'case': 'select'}[branch[1]]
            if stack[-1].kind == 'branch':
                stack.pop()
            if stack[-1].kind not in (expected, 'inline'):
                errors.append(f'{line}: unbalanced {branch[1]}')
            push('branch', line)
        else:
            block = re.match(r'^(try|if|for|while|do|using|with|select case|synclock)\b', text)
            if block:
                kind = block[1].split()[0]
                if kind == 'if':
                    then = re.search(r'\bthen\b', text)
                    # VB lets a block If leave out Then.
                    record(text[:then.start()] if then else text, line)
                    tail = text[then.end():].strip() if then else ''
                    push('inline' if tail else 'if', line)
                    if not tail:
                        push('branch', line)
                        continue
                    push('branch', line)
                    text = tail
                else:
                    push(kind, line)
                    if kind in ('try', 'select'):
                        push('branch', line)
        if branch and branch[1] == 'else':
            text = text[branch.end():].strip()
        decl = re.match(r'^(?:dim|static|const)\s+(.+)', text)
        if re.match(r'^using\s+\w+\s*(?:as\b|=)', text):
            decl = re.match(r'^using\s+(.+)', text)
        loop = re.match(r'^for\s+(?:each\s+)?(\w+)\s*(?:as\b|in\b|=)', text)
        if loop and not re.match(r'^for\s+(?:each\s+)?\w+\s+as\b', text):
            ancestor = stack[-1].parent
            while ancestor and loop[1] not in ancestor.names:
                ancestor = ancestor.parent
            if ancestor is not None:
                loop = None
        catch = re.match(r'^catch\s+(\w+)\s+as\b', text)
        if decl:
            for item in comma_parts(decl[1]):
                name = re.match(r'\s*(\w+)', item)
                if name:
                    declare(name[1], line)
        if loop or catch:
            declare((loop or catch)[1], line)
        record(text, line)
    for scope in stack:
        errors.append(f'{scope.line}: unbalanced open {scope.kind}')
    # Compare after parsing so an enclosing declaration later in the source also counts.
    seen = {}
    for proc, scope, name, line in declarations:
        ancestor = scope
        duplicate = (id(scope), name) in seen
        ancestor = ancestor.parent
        while ancestor:
            duplicate |= name in ancestor.names
            ancestor = ancestor.parent
        if duplicate:
            errors.append(f'{line}: duplicate or shadowing local {name}')
        seen[id(scope), name] = line
    names = {}
    for proc, scope, name, line in declarations:
        names.setdefault(id(proc), set()).add(name)
    for proc, scope, name, line in uses:
        if name not in names.get(id(proc), ()):
            continue
        ancestor = scope
        while ancestor and name not in ancestor.names:
            ancestor = ancestor.parent
        if ancestor is None:
            errors.append(f'{line}: local {name} used outside declaring block')
    return list(dict.fromkeys(errors))


def main(paths):
    """Check each file; print one line per file and return 1 on any diagnostic."""
    if not paths:
        print('usage: python3 vb_scope.py FILE.vb [FILE.vb ...]')
        return 2
    found = 0
    for path in paths:
        with open(path, encoding='utf-8-sig') as handle:
            errors = check_source(handle.read())
        found += len(errors)
        for error in errors:
            print(f'{path}:{error}')
        print(f'{path}: {len(errors)} problem(s)')
    return 1 if found else 0


if __name__ == '__main__':
    import sys
    sys.exit(main(sys.argv[1:]))
