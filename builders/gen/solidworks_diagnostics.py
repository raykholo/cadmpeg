"""Attach step diagnostics to both generated front ends at API statement groups."""
import ast
import re

# Round 25 (field 2026.11.25.3, A20b): the row read "A20b: PrivacyScrub Replace (line 971)". A log note written just before an Err.Raise
# runs the privacy scrub, and the scrub's own step labels replaced the real failing step. Whatever runs while an error is being reported or
# logged (the privacy scrub and sweep, the log writers, the zip error head, the environment reads they make) sets no step label at all.
REPORTING_HELPERS = ('BytesAsLatin1|AnsiAsLatin1|ReadLatin1|StrayHasNeedle|NeedleInBytes|AsciiLower|Pdf\\w*|Name\\w*|AppendLog|CleanError|WriteUtf8|BeginEntity|EndEntity|RecordMitigation|MitigationText|MitigationJson|AppendCountConfirms|'
                     'SelectionSummary|RecoverLocalPoint|TransformValues|NumberList|NoteOption|PrivacyScrub|ScrubNeedle|RootPattern|EnvText|LeafOf|'
                     'PrivacySweep|SweepText|SweepReencodes|SweepRead|SweepWrite|SweepDelete|SweepTruncate|SweepNote|SweepStray|SweepFile|SweepListFailure|SweepFolder|ZipErrorHead|PersonalPath\\w*|NoticeStep|EmptiedLine|'
                     'Zlib\\w*|Budget\\w*|RecordOverBudget|ScanOverBudget|BoxText|FinishLogText|PlaceOnDesktop|CopyToDesktop|DesktopFolder')
REPORTING_PYTHON = frozenset(('pdf_guard', 'pdf_inspect', 'pdf_kind', 'pdf_spot', 'pdf_class', 'pdf_kind_region', 'pdf_fault_text', 'pdf_dictionary_before', 'scrub_text', 'scrub_value', 'scrub_needle', 'root_pattern', 'environment_value', 'identity_roots', 'identity_names',
                              'identity_machines', 'safe_error', 'dump_json', 'log_line', 'scrubbed_traceback', 'diagnostic_error', 'note_option',
                              'budget_begin', 'budget_end', 'budget_check', 'desktop_folder', 'copy_to_desktop', 'finish_log_text', 'over_budget_write', 'scan_over_budget'))


def instrument_python(source):
    tree = ast.parse(source)
    procedures = []

    class Steps(ast.NodeTransformer):
        def visit(self, node):
            named = isinstance(node, (ast.FunctionDef, ast.AsyncFunctionDef))
            if named:
                procedures.append(node.name)
            try:
                node = super().visit(node)
            finally:
                if named:
                    procedures.pop()
            if not isinstance(node, ast.stmt) or isinstance(node, (ast.FunctionDef, ast.ClassDef)):
                return node
            if procedures and procedures[-1] in REPORTING_PYTHON:
                return node
            # Visit only this statement's expressions, not statements in its body.
            attrs = []
            def expressions(value):
                if isinstance(value, ast.stmt):
                    return
                if isinstance(value, ast.Attribute) and value.attr[:1].isupper() and not value.attr.isupper():
                    attrs.append(value.attr)
                if isinstance(value, ast.AST):
                    for child in ast.iter_child_nodes(value):
                        expressions(child)
                elif isinstance(value, list):
                    for child in value:
                        expressions(child)
            for _, value in ast.iter_fields(node):
                expressions(value)
            if not attrs:
                return node
            # Outermost member is the operation, e.g. SaveAs rather than Extension.
            label = attrs[0]
            if label in ('Path', 'ZipFile', 'VARIANT'):
                return node
            # Round 22: the step label carries the procedure it is in, as the macro's does (the same label is set in many procedures).
            arguments = [ast.Constant(label)] + ([ast.Constant(procedures[-1])] if procedures else [])
            step = ast.Expr(ast.Call(ast.Name('set_step', ast.Load()), arguments, []))
            return [ast.copy_location(step, node), node]

    return ast.unparse(ast.fix_missing_locations(Steps().visit(tree))) + '\n'


def instrument_vba(source):
    output = []
    in_procedure = False
    continuation = False
    diagnostic_helper = False
    procedure = ''
    for raw in source.splitlines():
        line = raw.strip()
        if re.match(r'(Public|Private) (Sub|Function) ', line):
            in_procedure = True
            procedure = re.match(r'(?:Public|Private) (?:Sub|Function) (\w+)', line)[1]
            diagnostic_helper = bool(re.match(r'(Public|Private) (Sub|Function) (' + REPORTING_HELPERS + r')\b', line))
        # Ignore strings, comments and continuation lines when finding API statements.
        clean = re.sub(r'"(?:[^"]|"")*"', '""', line).split("'", 1)[0]
        api_text = re.sub(r'\bErr\.\w+', '', clean)
        chain = re.search(r'\b\w+(?:\([^()]*\))?(?:\.\w+(?:\(\))?)+', api_text)
        attrs = re.findall(r'\.([A-Z]\w*)', chain[0]) if chain else []
        executable = in_procedure and bool(clean.strip()) and not re.match(
            r'(Public |Private |Dim |End |Else\b|ElseIf\b|Case\b|Next\b|Loop\b|\w+:$)', clean)
        if executable and not continuation:
            if attrs and not diagnostic_helper:
                # Last member is outermost in VBA's left-to-right notation.
                label = attrs[-1]
                geometric_call = label.startswith(('Create', 'Select', 'InsertSketch', 'Insert3DSketch', 'MultiSelect')) or label in ('ActiveSketch', 'MultiplyTransform')
                details = ' & " " & apiInputs & " " & callInputs' if geometric_call else ''
                # Round 22: the label carries the procedure it is in (the same label is set in many procedures).
                output.append('    step = currentIdentity & ": ' + procedure + ' ' + label + '"' + details)
                # 2026.12.02.1: the recipe's time budget is checked after every step label (a recipe over its budget stops at its next step).
                output.append('    BudgetCheck')
            # Snapshot the original Erl before any numbered handler statement can
            # obscure it. Diagnostic code also must not replace the failing step.
            if re.match(r'(failureLine|fatalLine|lineNumber) = Erl:', clean):
                output.append(raw)
            else:
                output.append(str(len(output) + 1) + ' ' + raw)
        else:
            output.append(raw)
        continuation = clean.rstrip().endswith('_')
        if line in ('End Sub', 'End Function'):
            in_procedure = False
    return '\n'.join(output) + '\n'
