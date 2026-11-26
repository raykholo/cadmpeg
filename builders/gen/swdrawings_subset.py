"""Cut a self-contained subset out of the SolidWorks builder's Python runtime and VBA runtime.

The drawings package (FixtureDrawings) reuses the builder's own code for everything the builder already does and
the field has proven (template lookup, selection ladders, the drawing edge and dimension code, zip, results, logs).
Nothing is copied by hand: the procedures are taken from the builder's source text by name, with every procedure
and module-level declaration they use, so a fix in the builder reaches the package at the next generation.
"""
import ast
import re

# ---------------------------------------------------------------- Python


def _defined_names(node):
    if isinstance(node, (ast.FunctionDef, ast.ClassDef)):
        return {node.name}
    names = set()
    targets = []
    if isinstance(node, ast.Assign):
        targets = node.targets
    elif isinstance(node, (ast.AnnAssign, ast.AugAssign)):
        targets = [node.target]
    for target in targets:
        for sub in ast.walk(target):
            if isinstance(sub, ast.Name):
                names.add(sub.id)
    if isinstance(node, (ast.Import, ast.ImportFrom)):
        for alias in node.names:
            names.add((alias.asname or alias.name).split('.')[0])
    return names


def _used_names(node):
    used = set()
    for sub in ast.walk(node):
        if isinstance(sub, ast.Name):
            used.add(sub.id)
        elif isinstance(sub, (ast.Global, ast.Nonlocal)):
            used.update(sub.names)
    return used


def python_subset(source, roots, skip=(), methods=None):
    """(statement texts, {(class, method): text}, names used): the top-level statements of `source` that `roots` (names) need, in source
    order, with every statement they use.

    `skip` names are left out even when used (the caller defines them). `methods` is a list of (class name, method name) whose
    source text is returned too (and whose own needs are followed)."""
    tree = ast.parse(source)
    lines = source.splitlines()
    nodes = list(tree.body)
    owner = {}
    for index, node in enumerate(nodes):
        for name in _defined_names(node):
            owner.setdefault(name, []).append(index)
    needed, queue = set(), list(roots)
    method_nodes = {}
    for class_name, method_name in methods or ():
        cls = next(n for n in nodes if isinstance(n, ast.ClassDef) and n.name == class_name)
        method = next(n for n in cls.body if isinstance(n, ast.FunctionDef) and n.name == method_name)
        method_nodes[(class_name, method_name)] = method
        queue += sorted(_used_names(method))
    seen = set()
    while queue:
        name = queue.pop()
        if name in seen or name in skip:
            continue
        seen.add(name)
        for index in owner.get(name, ()):
            if index not in needed:
                needed.add(index)
                queue += sorted(_used_names(nodes[index]))
    out = []
    for index in sorted(needed):
        node = nodes[index]
        start = min([node.lineno] + [d.lineno for d in getattr(node, 'decorator_list', [])]) - 1
        out.append('\n'.join(lines[start:node.end_lineno]))
    texts = {key: '\n'.join(lines[m.lineno - 1:m.end_lineno]) for key, m in method_nodes.items()}
    return out, texts, sorted(seen & set(owner))


# ---------------------------------------------------------------- VBA

PROCEDURE = re.compile(r'^(?:Public |Private )?(Sub|Function) (\w+)\b', re.M)
DECLARATION = re.compile(r'^(?:Private|Public) (?:Const )?(\w+)', re.I)


def _code(line):
    """The line without string literals and comments."""
    text = re.sub(r'"(?:[^"]|"")*"', '""', line)
    return text.split("'", 1)[0]


def vba_split(text):
    """(header lines, {procedure name: its text}, [procedure names in order]); the header is everything before the first procedure."""
    lines = text.split('\n')
    starts = []
    for number, line in enumerate(lines):
        match = PROCEDURE.match(line)
        if match:
            starts.append((number, match.group(2), match.group(1)))
    procedures, order = {}, []
    header = lines
    for k, (number, name, kind) in enumerate(starts):
        end = number
        while not re.match(r'^End %s\b' % kind, lines[end]):
            end += 1
        begin = number
        # Comment lines directly above a procedure belong to it.
        while begin > 0 and lines[begin - 1].startswith("'") and (k == 0 or begin - 1 > starts[k - 1][0]):
            begin -= 1
        if k == 0:
            header = lines[:begin]
        procedures[name] = '\n'.join(lines[begin:end + 1])
        order.append(name)
    return header, procedures, order


def vba_declarations(header):
    """[(name, text with the comment lines above it)] for every module-level declaration of the header."""
    found, comment = [], []
    for line in header:
        if line.startswith("'"):
            comment.append(line)
            continue
        match = DECLARATION.match(line)
        if match:
            found.append((match.group(1), '\n'.join(comment + [line])))
        comment = []
    return found


def vba_subset(text, roots, replace=(), skip=()):
    """(module-level declaration blocks, {procedure: text} in source order, used names) of the VBA module `text` that `roots` need.

    `skip` names are procedures or declarations the caller writes itself. `replace` is a list of (procedure name, old, new) literal
    replacements inside a copied procedure; each `old` must be found, so a changed builder fails the generation instead of silently
    producing a different macro."""
    header, procedures, order = vba_split(text)
    declarations = vba_declarations(header)
    declared = {name.lower(): block for name, block in declarations}
    names = {name.lower(): name for name in procedures}
    skipped = {s.lower() for s in skip}
    wanted, queue, seen = [], list(roots), set()
    while queue:
        name = queue.pop()
        key = name.lower()
        if key in seen or key in skipped:
            continue
        seen.add(key)
        if key in names:
            wanted.append(names[key])
            body = procedures[names[key]]
        elif key in declared:
            body = declared[key]
        else:
            continue
        for line in body.split('\n'):
            for word in re.findall(r'[A-Za-z_]\w*', _code(line)):
                low = word.lower()
                if low not in seen and (low in names or low in declared):
                    queue.append(word)
    copied = {}
    for name in order:
        if name in wanted:
            body = procedures[name]
            for owner, old, new in replace:
                if owner == name:
                    if old not in body:
                        raise ValueError('the builder changed: %r no longer holds %r' % (name, old))
                    body = body.replace(old, new)
            copied[name] = body
    kept = [block for name, block in declarations if name.lower() in seen]
    return kept, copied, seen
