import ast
import contextlib
import importlib.util
import json
import math
import os
import re
import sys
import tempfile
import unittest
import zipfile
from pathlib import Path
from unittest.mock import MagicMock

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT / 'gen'))
sys.path.insert(0, str(ROOT / 'mock'))

import alibre_com  # noqa: E402
import core  # noqa: E402
import emit_alibre  # noqa: E402
import version_guard  # noqa: E402

SPEC = core.load_spec('alibre')
sys.dont_write_bytecode = True   # nothing is written next to the distributed script
os.environ['FIXTURE_IMPORT_ONLY'] = '1'   # import the script without running it (it is IronPython code that also runs on CPython)
_spec = importlib.util.spec_from_file_location('build_alibre_under_test', ROOT / 'dist' / 'alibre' / 'build_alibre.py')
B = importlib.util.module_from_spec(_spec)
_spec.loader.exec_module(B)
SCRIPT = (ROOT / 'dist' / 'alibre' / 'build_alibre.py').read_text(encoding='utf-8')
DESIGNS = {d['id']: d for d in emit_alibre.designs(SPEC)}
MATES = {d['id']: d for d in emit_alibre.mate_designs()}   # the builder's own constraint fixtures (builders/spec/recipes/alibre-mates.json)
SELECTION = {d['id']: d for d in emit_alibre.selection_designs()}   # the selection fixtures (builders/spec/recipes/alibre-selection.json)
SCRIPTED = [i for i, d in DESIGNS.items() if 'not_scripted' not in d]
PARTS = ['P01a', 'P01b', 'P02a', 'P02b', 'P03a', 'P03b', 'P04a', 'P04b', 'P04c', 'P04d', 'P04e', 'P05a', 'P05b', 'P05c', 'P05d', 'P05e', 'P05f',
         'P10a', 'P10b', 'P11a', 'P11b', 'P12a', 'P12b', 'P13a', 'P13b', 'P14a', 'P14b', 'P15a', 'P16a']
ASSEMBLIES = ['A01a', 'A01b', 'A01c', 'A01d', 'A01e', 'A02a', 'A02b', 'A03a', 'A03b', 'A04a', 'A04b', 'A05a', 'A05b', 'A06a', 'A06b', 'A10a', 'A10b',
              'A11a', 'A11b', 'A11c', 'A12a', 'A12b', 'A12c', 'A13a', 'A13b', 'A14a', 'A14b', 'A14c', 'A15a', 'A15b', 'A15c', 'A16a', 'A16b', 'A16c',
              'A17a', 'A17b', 'A18a', 'A18b', 'A18c', 'A19a', 'A19b', 'A19c', 'A20a', 'A20b', 'A20c', 'A23a', 'A23c', 'A25a', 'A25b', 'A25c', 'A25d', 'A26a', 'A26b']
# What the Alibre API cannot make of A11 to A26, and which twins that is (reasons: emit_alibre.R_ASM_*)
ASSEMBLIES_V2_SKIPPED = ['A21a', 'A21b', 'A21c', 'A22a', 'A22b', 'A23b', 'A24a', 'A24b']
KEY = json.loads((ROOT.parent / 'expect.json').read_text(encoding='utf-8'))['assemblies']


def rot(axis, deg):
    """3x3 row-major, counter-clockwise about the axis seen from its positive end (Rodrigues)."""
    n = math.sqrt(sum(a * a for a in axis))
    x, y, z = (a / n for a in axis)
    c, s = math.cos(math.radians(deg)), math.sin(math.radians(deg))
    u = 1 - c
    return [[u*x*x + c, u*x*y - s*z, u*x*z + s*y], [u*x*y + s*z, u*y*y + c, u*y*z - s*x], [u*x*z - s*y, u*y*z + s*x, u*z*z + c]]


def mul(a, b):
    return [[sum(a[i][k] * b[k][j] for k in range(3)) for j in range(3)] for i in range(3)]


def flatten(design):
    """Leaf placements a scripted assembly design asks for, from its spec ops alone: path -> dict(part, t, R, grounded, config, suppressed, R_scored)."""
    subs = {}
    leaves = {}

    def local(i):
        r = rot(i['rotate']['axis'], i['rotate']['deg']) if 'rotate' in i else [[1, 0, 0], [0, 1, 0], [0, 0, 1]]
        return r, ([60, 0, 0] if isinstance(i['at'], str) else list(i['at']))

    def place(i, prefix, pr, pt, pg):
        r0, t0 = local(i)
        r = mul(pr, r0)
        t = [sum(pr[a][k] * t0[k] for k in range(3)) + pt[a] for a in range(3)]
        g = pg and bool(i.get('grounded'))
        path = prefix + i.get('name', i['recipe'])
        if i['recipe'] in subs:
            for child in subs[i['recipe']]:
                place(child, path + '/', r, t, g)
        else:
            leaves[path] = dict(part=i['recipe'], t=t, R=r, grounded=g, config=i.get('config'), R_scored=i.get('R_scored', True))

    top = []
    for op in design['ops']:
        if 'subassembly' in op:
            subs[op['subassembly']['file']] = [q['insert'] for q in op['subassembly']['ops'] if 'insert' in q]
        elif 'insert' in op:
            top.append(op['insert'])
    regrounded = {op['component']: op['grounded'] for op in design['ops'] if 'component' in op and 'grounded' in op}
    for i in top:
        place(dict(i, grounded=regrounded.get(i.get('name', i['recipe']), i.get('grounded'))), '', [[1, 0, 0], [0, 1, 0], [0, 0, 1]], [0, 0, 0], True)
    for op in design['ops']:
        if 'drag' in op:
            g = op['drag']
            for k in range(3):
                leaves[g['component'] + '/' + g['child']]['t'][k] += g['by'][k]
        if 'component' in op and 'suppressed' in op:
            for path, leaf in leaves.items():
                if path.split('/')[0] == op['component']:
                    leaf['suppressed'] = op['suppressed']
    return leaves


def limits_of(design):
    return sorted((c['limit']['min'], c['limit']['max']) for c in (op.get('constraint', {}) for op in design['ops']) if 'limit' in c)


class AlibreBuilderTest(unittest.TestCase):
    def test_committed_script_is_what_the_emitter_makes(self):
        self.assertEqual(SCRIPT, emit_alibre.emit(SPEC)['builders/dist/alibre/build_alibre.py'])
        self.assertEqual(list(emit_alibre.emit(SPEC)), ['builders/dist/alibre/build_alibre.py'])   # one file: no .ps1, no helper script
        self.assertFalse((ROOT / 'dist' / 'alibre' / 'build_alibre.ps1').exists())

    def test_every_design_is_scripted_or_has_a_reason(self):
        self.assertEqual(len(DESIGNS), 151)  # P17 r2 adds six shared thread designs; P04 r6 (booklet 1.90) adds f, g, h.
        for i, d in DESIGNS.items():
            if 'not_scripted' in d:
                self.assertGreater(len(d['not_scripted']), 40, i)
        self.assertEqual(SCRIPTED, PARTS + ASSEMBLIES)
        self.assertEqual([i for i in DESIGNS if i[0] == 'A' and int(i[1:3]) >= 11 and 'not_scripted' in DESIGNS[i]], ASSEMBLIES_V2_SKIPPED)
        self.assertEqual(len([i for i in DESIGNS if i[0] == 'A' and int(i[1:3]) >= 11]), 44)

    def test_a09_is_left_out_with_the_booklets_reason_and_no_inventor_only_recipes(self):
        self.assertIn('no plain equivalent to a named view representation', DESIGNS['A09a']['not_scripted'])
        self.assertFalse([i for i in DESIGNS if i[0] in 'XED'])

    def test_every_call_in_the_script_has_the_real_signature(self):
        counts = alibre_com.argument_counts(SCRIPT)
        for name, n in alibre_com.SIGNATURES.items():
            self.assertEqual(counts.get(name), set(n if isinstance(n, tuple) else (n,)), name)

    def test_every_scripted_plan_uses_known_members_that_the_script_calls(self):
        for i in SCRIPTED:
            for call in alibre_com.plan(DESIGNS[i]):
                self.assertIn(call, alibre_com.SIGNATURES, i)
                self.assertIn('.' + call + '(', SCRIPT, i)

    def test_answer_keys_travel_with_the_designs(self):
        self.assertEqual(DESIGNS['P01a']['expect']['volume'], 6000)
        self.assertEqual(DESIGNS['P02a']['expect']['bbox'], [[-30, -30, 0], [30, 30, 40]])

    def test_not_scripted_groups_name_the_api_fact(self):
        groups = {}
        for i, d in DESIGNS.items():
            if 'not_scripted' in d:
                groups.setdefault(d['not_scripted'], []).append(i)
        by_prefix = {k[:30]: v for k, v in groups.items()}
        self.assertEqual(sum(len(v) for v in groups.values()), len(DESIGNS) - len(SCRIPTED))
        for i in ('S01a', 'S04g'):
            self.assertIn('IsSheetMetalFeature false', DESIGNS[i]['not_scripted'])
        self.assertIn('read-only', DESIGNS['P15b']['not_scripted'])
        self.assertIn('component-pattern', DESIGNS['A07a']['not_scripted'])
        self.assertIn('per configuration', DESIGNS['A08a']['not_scripted'])
        self.assertIn('no mirror-feature call', DESIGNS['P09a']['not_scripted'])
        self.assertTrue(by_prefix)

    def test_sheet_metal_prerequisite_wins_over_later_patterns_and_mirrors(self):
        sheets = {i: d for i, d in DESIGNS.items() if i.startswith('S')}
        self.assertEqual(len(sheets), 36)
        for i, d in sheets.items():
            self.assertEqual(d['not_scripted'], emit_alibre.R_SM, i)
        for i in ('S13b', 'S13c', 'S13d'):
            self.assertTrue(any(op['type'] == 'pattern_rect' for op in sheets[i]['ops']))
        # A standalone part pattern still needs the feature-pattern API.
        self.assertEqual(DESIGNS['P18a']['not_scripted'], emit_alibre.R_PATTERN)

    def test_all_non_sheet_metal_gaps_keep_the_exact_recipe_blocker(self):
        groups = {
            ('P06a', 'P06b'): ('AddShellFeature', 'VALUE_NEGATIVE', 'LOP_OFF_BAD_OFFSET'),
            ('P07a', 'P07b', 'P08a', 'P08b', 'P18a'): ('IADPartFeatures', 'different model tree'),
            ('P09a', 'P09b'): ('IADPartFeatures', 'no mirror-feature call'),
            ('P15b',): ('IADFace.Color', 'read-only'),
            tuple('P17' + v for v in 'abcdef'): ('standard-table Thread', 'AlibreX'),
            ('A07a', 'A07b', 'A21a', 'A21b', 'A21c', 'A22a', 'A22b'): ('IADOccurrences', 'no component-pattern call'),
            ('A08a', 'A08b'): ('IADOccurrence.IsSuppressed', 'all 12', 'per configuration'),
            ('A09a', 'A09b'): ('no plain equivalent to a named view representation', 'visibility'),
            ('A23b',): ('IADOccurrences.AddEmptyPart', 'own part file'),
            ('A24a', 'A24b'): ('IADOccurrence.IsFlexible', 'HasError', 'leave the child where it is'),
            ('P04f', 'P04g', 'P04h'): ('suppressing a feature (left in the tree)',),
        }
        audited = {i for ids in groups for i in ids}
        self.assertEqual(audited, {i for i, d in DESIGNS.items()
                                   if not i.startswith('S') and 'not_scripted' in d})
        self.assertEqual(len(audited), 33)  # +1: P18a; P17 r2 adds six thread blockers; P04 r6 adds the three suppressed twins.
        for ids, facts in groups.items():
            for i in ids:
                for fact in facts:
                    self.assertIn(fact, DESIGNS[i]['not_scripted'], i)

    def test_configuration_and_flexible_gaps_describe_each_twin(self):
        for i, active in (('A08a', 'master'), ('A08b', 'second')):
            self.assertIn('ring suppressed only in second, saved with %s active' % active,
                          DESIGNS[i]['not_scripted'])
        for i in ('A24a', 'A24b'):
            self.assertIn('pair2/pin translated by [6, 0, 0] mm', DESIGNS[i]['not_scripted'])
        self.assertNotIn('pair1/pin translated', DESIGNS['A24a']['not_scripted'])
        self.assertIn('pair1/pin translated by [-6, 0, 0] mm', DESIGNS['A24b']['not_scripted'])

    def test_assemblies_check_their_placements_and_parts_come_first(self):
        self.assertLess(max(SCRIPTED.index(i) for i in PARTS), min(SCRIPTED.index(i) for i in ASSEMBLIES))
        for check in ('placement check failed', 'IsAnchored', 'mate gap is not', 'flush offset is not', 'the pin axis is'):
            self.assertIn(check, SCRIPT)

    def test_script_runs_in_the_alibre_it_is_started_in(self):
        for forbidden in ('GetActiveObject', 'CloseMainWindow', 'taskkill', '.Quit(', 'TerminateAll', 'Terminate()', 'AutomationHook', 'CreateActCtx'):
            self.assertNotIn(forbidden, SCRIPT)
        self.assertIn('AlibreScript.API import Global', SCRIPT)
        self.assertIn('RUN[\'root\'] = Global.Root', SCRIPT)
        self.assertIn('not touched', SCRIPT)
        # the person's own documents are the ones open at the start: only sessions that were not are ever closed
        self.assertIn("RUN['baseline'] = set(str(ss.Item(i).Identifier) for i in range(ss.Count))", SCRIPT)
        self.assertIn("if str(s.Identifier) not in RUN['baseline']:", SCRIPT)

    def test_only_documents_it_made_are_closed(self):
        # a Close in close_doc (the subassembly, part-file, reopen and source-edit sessions), one in the per-design finally and two in the
        # up-front check, all on documents the script made itself
        self.assertEqual(SCRIPT.count('.Close(False)'), 4)
        self.assertEqual(SCRIPT.count('.Close('), 4)
        self.assertEqual(len(re.findall(r'^def close_doc\(s\):\n    s\.Close\(False\)$', SCRIPT, re.M)), 1)
        # no editor window is opened for any of them
        self.assertIn('root().CreateEmptyAssemblyEx(str(name), False)', SCRIPT)
        self.assertIn('root().CreateEmptyPartEx(str(name), False, False)', SCRIPT)
        self.assertIn('root().OpenFileEx(str(path), False)', SCRIPT)
        self.assertNotIn('.CreateEmptyPart(', SCRIPT)
        self.assertNotIn('.OpenFile(', SCRIPT)

    def test_no_personal_data_is_written(self):
        self.assertIn("DesignProperties.Number = ''", SCRIPT)
        # the profile path, user, computer and domain names are read only by the privacy guard (never written): env() of them is called only
        # in init_privacy and private_path_reason (and the self-test)
        tree = ast.parse(SCRIPT)
        reads = []
        for fn in ast.walk(tree):
            if isinstance(fn, ast.FunctionDef):
                for node in ast.walk(fn):
                    if (isinstance(node, ast.Call) and isinstance(node.func, ast.Name) and node.func.id == 'env' and node.args
                            and isinstance(node.args[0], ast.Constant) and node.args[0].value in ('USERPROFILE', 'USERNAME', 'COMPUTERNAME', 'USERDOMAIN', 'LOGONSERVER', 'OneDrive')):
                        reads.append(fn.name)
        self.assertTrue(reads)
        self.assertEqual(sorted(set(reads)), ['init_privacy', 'privacy_selftest', 'private_path_reason'])
        # the user name is never built into a path: the Desktop comes from the system's own answer
        self.assertNotIn("env('USERPROFILE') +", SCRIPT)

    def test_coverage_mock_runs_every_design_in_order(self):
        rows = alibre_com.run([dict(d, expect={}) for d in DESIGNS.values()], alibre_com.Application(), '.')
        self.assertEqual([r['id'] for r in rows], list(DESIGNS))
        self.assertEqual([r['id'] for r in rows if r['status'] == 'ok'], SCRIPTED)

    def test_text_files_have_no_byte_order_mark(self):
        # the portal's JSON reader refuses a BOM: every text file is UTF-8 without one
        with tempfile.TemporaryDirectory() as d:
            p = os.path.join(d, 'results.json')
            B.write_text_utf8(p, json.dumps([{'id': 'P01a'}]))
            self.assertFalse(open(p, 'rb').read().startswith(b'\xef\xbb\xbf'))
            B.append_text_utf8(p, '\n')
            self.assertFalse(open(p, 'rb').read().startswith(b'\xef\xbb\xbf'))
        self.assertIn("write_text_utf8(os.path.join(RUN['folder'], 'results.json'), json.dumps(scrub_obj(rows), indent=2))", SCRIPT)

    def test_skipped_twins_of_a11_to_a26_name_the_api_fact(self):
        for i in ('A21a', 'A21b', 'A21c', 'A22a', 'A22b'):
            self.assertIn('no component-pattern call', DESIGNS[i]['not_scripted'], i)
        self.assertIn('no embedded copy to break the link to', DESIGNS['A23b']['not_scripted'])
        self.assertIn('AddEmptyPart', DESIGNS['A23b']['not_scripted'])
        self.assertNotIn('R_ASM_CONE', SCRIPT)

    def test_a11_to_a26_follow_the_answer_key(self):
        # every placement, grounding, flexible/suppressed flag and limit the spec asks for is the one in expect.json 'assemblies'
        checked = 0
        for i in ASSEMBLIES[ASSEMBLIES.index('A11a'):]:
            key = KEY[i]
            got = flatten(DESIGNS[i])
            self.assertEqual(sorted(got), sorted(k['path'] for k in key['instances']), i)
            for inst in key['instances']:
                leaf = got[inst['path']]
                where = i + ' ' + inst['path']
                if key.get('score_t', True):
                    for k in range(3):
                        self.assertAlmostEqual(leaf['t'][k], inst['t'][k], 4, where)
                if inst.get('R_scored', True) and key.get('score_R', True):
                    for r in range(3):
                        for c in range(3):
                            self.assertAlmostEqual(leaf['R'][r][c], inst['R'][r][c], 5, where)
                elif key.get('score_R', True):
                    # a revolved part's own turn is invisible, but where its Z axis points is checked (the runtime does too)
                    for r in range(3):
                        self.assertAlmostEqual(leaf['R'][r][2], inst['R'][r][2], 5, where)
                self.assertEqual(leaf['R_scored'], inst.get('R_scored', True), where)
                self.assertEqual(leaf['grounded'], inst['grounded'], where)
                if i[:3] != 'A26' and leaf['part'] != 'A23c-block':
                    self.assertEqual(leaf['part'] if leaf['part'] != 'A26-block' else None, inst['part'], where)
                if 'config' in inst:
                    self.assertEqual(leaf['config'], inst['config'], where)
                self.assertEqual(bool(leaf.get('suppressed')), bool(inst.get('suppressed')), where)
                checked += 1
            flex = sorted(q['insert']['name'] for q in DESIGNS[i]['ops'] if 'insert' in q and q['insert'].get('flexible'))
            self.assertEqual(flex, sorted(key.get('flexible_instances', [])), i)
            self.assertEqual(any('suppress_constraint' in q for q in DESIGNS[i]['ops']), bool(key.get('mate_suppressed')), i)
            want = []
            for name, vals in (key.get('limits') or {}).items():
                if isinstance(vals, list):
                    want.append(tuple(vals))
            self.assertEqual(limits_of(DESIGNS[i]), sorted(want), i)
        self.assertGreater(checked, 70)

    def test_a11_to_a26_runtime_reads_every_placement_back(self):
        # rotated inserts: the 16-double CreateTransform layout, read back in full (3x3 and translation) at 1e-6 against the spec
        for part in ('def rot_mat', 'def insert_m', 'def check_pose', 'gf.CreateTransform(ref_of(System.Array, System.Array[System.Double](want)))', 'WorldTransform.Array()', 'def mat_mul4'):
            self.assertIn(part, SCRIPT)
        self.assertIn("check_pose(o, want, True, 1e-6, 1e-6, 'component ' + name)", SCRIPT)
        self.assertIn("check_pose(t['occ'], t['want'], t['r'], 1e-5, 1e-6", SCRIPT)
        self.assertIn('mm(at[0]), mm(at[1]), mm(at[2])', SCRIPT)
        # the rotation helper is the right-hand rule: the same numbers the answer key has, and the script's own function agrees
        self.assertEqual([[round(v, 6) for v in row] for row in rot([0, 0, 1], 90)], [[0, -1, 0], [1, 0, 0], [0, 0, 1]])
        self.assertEqual([[round(v, 6) for v in row] for row in rot([0, 1, 0], 90)], [[0, 0, 1], [0, 1, 0], [-1, 0, 0]])
        self.assertEqual([[round(v, 6) for v in row] for row in rot([1, 0, 0], 180)], [[1, 0, 0], [0, -1, 0], [0, 0, -1]])
        for axis, deg in (([0, 0, 1], 90), ([0, 1, 0], 90), ([1, 0, 0], 180), ([1, 1, 0], 37)):
            flat = B.rot_mat(axis, deg)
            mine = [flat[0:3], flat[3:6], flat[6:9]]
            for r in range(3):
                for c in range(3):
                    self.assertAlmostEqual(mine[r][c], rot(axis, deg)[r][c], 9)
        # a point goes through the first matrix first (row-vector layout)
        t = B.insert_m({'at': [10, 20, 30], 'rotate': {'axis': [0, 0, 1], 'deg': 90}})
        self.assertEqual([round(v, 9) for v in t[12:15]], [1.0, 2.0, 3.0])
        self.assertEqual(B.insert_m({'at': 'off_to_side_default'})[12:15], [6.0, 0.0, 0.0])

    def test_every_constraint_is_checked_for_a_solver_error_and_limits_are_read_back(self):
        counts = {}
        for name, _ in alibre_com.calls_of(SCRIPT):
            counts[name] = counts.get(name, 0) + 1
        self.assertEqual(counts['AddConstraint'], 1)
        self.assertEqual(counts['AddConstraintEx'], 1)
        self.assertEqual(SCRIPT.count('if c.HasError:'), 2)
        for part in ('MinimumOffset.Value', 'MaximumOffset.Value', 'combined limits', 'bool(x.IsSuppressed)', 'SuppressConstraints', 'IsFlexible',
                     'AddConfiguration', 'check_step_content', '.Delete()'):
            self.assertIn(part, SCRIPT)
        # no raw constraint call is left outside the two helpers
        self.assertIsNone(re.search(r'asm\.AssemblyConstraints\.AddConstraint\(', SCRIPT.replace('def add_c', '', 1)[SCRIPT.index('def asm_ops'):]))

    def test_a26_and_a23c_are_checked_on_the_exported_step(self):
        for i, z, no in (('A26a', 12, 10), ('A26b', 10, 12)):
            sc = [op['step_check'] for op in DESIGNS[i]['ops'] if 'step_check' in op][0]
            self.assertEqual((sc['has_z'], sc['no_z']), ([z], [no]))
            self.assertNotIn('box_max', sc)  # an assembly STEP's vertices are in part frames
        sc = [op['step_check'] for op in DESIGNS['A23c']['ops'] if 'step_check' in op][0]
        self.assertEqual((sc['has_z'], sc['no_z']), ([12], [10]))
        self.assertIn("if is_asm and state['step_check']:\n            check_step_content(", SCRIPT)
        # A23c edits a part of its own (a file copy would share P01a's document id), never the P01a the other recipes link
        self.assertEqual(DESIGNS['A23c']['ops'][0]['part_file']['file'], 'A23c-block')
        self.assertNotIn('private_copy', SCRIPT)

    def test_a18_limits_do_not_pair_a_face_align_with_a_turn(self):
        # an Align of two faces keeps them parallel, so it cannot sit next to a turn limit: the X and Y limits hold the block's Z axis against design planes
        kinds = [op['constraint']['type'] for op in DESIGNS['A18a']['ops'] if 'constraint' in op]
        self.assertEqual(kinds, ['mate', 'axis_offset', 'axis_offset', 'angle_limit'])

    def test_first_real_run_fixes(self):
        # constraints of A01 to A10 legitimately move parts: only A11 and up are re-checked against their insert pose
        self.assertIn("state['final'] = bool(re.match(r'^A(1[1-9]|2[0-6])[a-z]$', d['id']))", SCRIPT)
        self.assertIn("if state['final']:\n        asm_final(state)", SCRIPT)
        # an Angle's bounds read back empty: only offsets are read, and a slide keeps the flag unset so the bounds read back as given
        self.assertIn("False, 'TurnLimit', False)", SCRIPT)
        self.assertIn("False, 'Slide', True)", SCRIPT)
        self.assertIn('if read_back:', SCRIPT)
        # a failure names its innermost message, HRESULT when it has one, and the last stage
        for part in ('exc_hresult(e)', "'last stage: '", 'def stage('):
            self.assertIn(part, SCRIPT)
        # FIXTURE_ONLY limits the run to named recipes plus the designs they place
        self.assertIn("only = env('FIXTURE_ONLY').strip()", SCRIPT)
        self.assertIn('FIXTURE_ONLY', (ROOT / 'docs' / 'alibre.md').read_text(encoding='utf-8'))

    def test_second_real_run_fixes(self):
        self.assertNotIn('AddLimitVariants', SCRIPT)
        self.assertNotIn('RestorePose', SCRIPT)
        # a mated child of a flexible instance cannot be moved by any call: A24 is not scripted, and no drag code is left
        self.assertNotIn('ApplyConstrainedTransformations', emit_alibre.RUNTIME.read_text(encoding='utf-8'))
        self.assertNotIn("has(op, 'drag')", SCRIPT)
        for i in ('A24a', 'A24b'):
            self.assertIn('ApplyTransformations(..., false) throws', DESIGNS[i]['not_scripted'])
        # the open session may not show a configuration or an edited source: STEP decides, with the vertex heights in the message
        self.assertIn('vertex heights: ', SCRIPT)
        self.assertNotIn("after the update, not", SCRIPT)
        self.assertEqual(emit_alibre.LAST_PUBLISHED, '2026.12.07.1')
        self.assertGreater(version_guard.parse_version(emit_alibre.BUILDER_VERSION), version_guard.parse_version(emit_alibre.LAST_PUBLISHED))

    def test_alibre_291_object_gone_fixes(self):
        # 29.1 run of 2026.12.07.2: every recipe that reads the part's body, faces or edges failed with 0x8004024C and an empty last stage
        self.assertNotIn('.Bodies.Item(0)', SCRIPT.replace("return ses.Bodies.Item(0)", ''))
        self.assertIn("def body_of(ses, what):", SCRIPT)
        self.assertIn("'step %d of %s: the fillet edges' % (n, d['id'])", SCRIPT)
        self.assertIn("stage('step %d of %s: %s' % (n, d['id'], t))", SCRIPT)
        self.assertIn("mark('face selector: Faces.Item(%d)' % i)", SCRIPT)
        self.assertIn("mark('edge selector: Edges.Item(%d)' % i)", SCRIPT)
        # a subassembly occurrence that lists no components is described in the log and read again after a regenerate
        self.assertIn("lists %d components, the recipe has %d", SCRIPT)
        self.assertIn("state['cur_asm'] = asm", SCRIPT)

    def test_third_real_run_fixes(self):
        # a bounded Angle between (fixed ZX, moving YZ) planes gives the turn 90 - phi: [lo, hi] is stored as [90 - hi, 90 - lo]; a wider range is not stored
        self.assertIn('(90.0 - hi) * PI / 180.0', SCRIPT)
        self.assertIn('no rotation limit stored: an Alibre angle limit bounds at most a 180 degree span', SCRIPT)
        self.assertIn("'plane': 'XZ'", SCRIPT)
        # a file edited on disk is opened fresh only with no session of this run open; configurations are found by enumeration
        self.assertEqual(SCRIPT.count("no_open_sessions('"), 3)
        self.assertIn('def find_config', SCRIPT)
        self.assertNotIn('Configurations.Item(str', SCRIPT)

    def test_fourth_real_run_fixes(self):
        # every session of this run is closed before a reopen
        for part in ('def close_all_sessions', "close_all_sessions()\n            no_open_sessions("):
            self.assertIn(part, SCRIPT)
        self.assertEqual(SCRIPT.count("no_open_sessions('"), 3)
        self.assertGreaterEqual(SCRIPT.count('close_all_sessions()\n'), 3)

    def test_a26_part_files_are_saved_with_the_twins_configuration_active(self):
        files = {}
        for i, active in (('A26a', 'Tall'), ('A26b', 'Default')):
            pf = DESIGNS[i]['ops'][0]['part_file']
            self.assertEqual(pf['active'], active)
            files[i] = pf['file']
            self.assertEqual([q['insert']['recipe'] for q in DESIGNS[i]['ops'] if 'insert' in q][0], pf['file'])
        self.assertEqual(len(set(files.values())), 2)
        # faces are selected by height again, the post-reopen check uses the name Alibre gave ('Config<1>' for Default)
        self.assertNotIn('PlaneFaceByRank', SCRIPT)
        self.assertIn('cfg_name = str(cf.Name)', SCRIPT)
        self.assertIn("if has(pf, 'active') and", SCRIPT)

    def test_fifth_review_fixes(self):
        # slide: faces facing the travel direction, reversed = false, bounds = travel (+ the constant between the faces), no variants
        self.assertIn("False, 'Slide', True)", SCRIPT)
        self.assertIn('the slide faces do not face the travel direction', SCRIPT)
        c = [op['constraint'] for op in DESIGNS['A17a']['ops'] if 'constraint' in op and 'limit' in op['constraint']][0]
        self.assertEqual((c['a']['face']['normal'], c['b']['face']['normal']), ('+Z', '+Z'))
        self.assertNotIn('face_offset', c['limit'])
        # a cone limit is logged, not a skip; a part whose own turn is invisible is still checked for its Z axis
        self.assertIn('no cone limit stored', SCRIPT)
        self.assertIn('if not r_scored and k < 8:', SCRIPT)
        # a row lists the subassembly and part files it places; a failed design removes only what it created
        for part in ('FILE_DEPS', 'def add_extra', "for cn in state['created']:"):
            self.assertIn(part, SCRIPT)
        self.assertEqual(DESIGNS['A19c']['ops'][2]['constraint']['cone_limit'], 45)

    def test_slide_bounds_follow_the_align_offset_convention(self):
        # stored offset = second proxy's face - first proxy's face along the common normal; bounds = offset0 + s * (limit - travel at the pose),
        # s = +1 when the moving part is the second proxy, -1 when it is the first (mirrors the script, which the assertions below pin)
        def bounds(offset0, lo, hi, t_key, moving_is_second):
            s = 1 if moving_is_second else -1
            b = (offset0 + s * (lo - t_key), offset0 + s * (hi - t_key))
            return (min(b), max(b))
        # A16c: moving block2 first; its +X face at 50, the fixed block's at 10, so offset0 = -40 at travel 40
        self.assertEqual(bounds(-40, 0, 40, 40, False), (-40, 0))
        # A17: moving block first (top at z + 10), ring top at 40: offset0 = 30 - z, z in 0..40 gives -10..30 (not -30..10)
        self.assertEqual(bounds(30, 0, 40, 0, False), (-10, 30))
        self.assertEqual(bounds(30 - 35, 0, 40, 35, False), (-10, 30))
        # the other ordering (fixed part first, moving second): offset = + the moving position
        self.assertEqual(bounds(40, 0, 40, 40, True), (0, 40))
        self.assertEqual(bounds(0, -20, 20, 0, True), (-20, 20))
        for part in ("sgn * (mm(c['limit']['min']) - mm(tk))", 'off0 = dot3(sub3(pb[0], pa[0]), pa[1])', "str(c['limit']['moving']) == 'b'", "False, 'Slide', True)"):
            self.assertIn(part, SCRIPT)
        self.assertNotIn('face_offset', emit_alibre.RUNTIME.read_text(encoding='utf-8'))

    def test_a20_rotated_copies_and_the_mirrored_part_match_the_key_geometry(self):
        # P04a: a 20 x 30 x 10 block with its x = +10, y = +15 edge rounded R2; the part P04a-mirrored has that edge at x = -10
        def inside(point, inst, corner):
            r, tt = inst['R'], inst['t']
            d = [point[k] - tt[k] for k in range(3)]
            x, y, z = (sum(r[row][col] * d[row] for row in range(3)) for col in range(3))   # R transposed: world -> local
            if abs(x) > 10 or abs(y) > 15 or not 0 <= z <= 10:
                return False
            sx, sy = corner
            if x * sx > 8 and y * sy > 13:
                return math.hypot(x * sx - 8, y * sy - 13) <= 2
            return True
        for i in ('A20a', 'A20b', 'A20c'):
            leaves = flatten(DESIGNS[i])
            m = leaves['fillet_m']
            corner = (-1, 1) if m['part'] == 'P04a-mirrored' else (1, 1)
            for x, y, z, want in KEY[i]['probes']:
                got = inside([x, y, z], leaves['fillet'], (1, 1)) or inside([x, y, z], m, corner)
                self.assertEqual(got, want == 'in', (i, x, y, z))
            lo = [min(m['t'][k] + sum(m['R'][k][c] * s[c] for c in range(3)) for s in ((a, b, cz) for a in (-10, 10) for b in (-15, 15) for cz in (0, 10))) for k in range(3)]
            hi = [max(m['t'][k] + sum(m['R'][k][c] * s[c] for c in range(3)) for s in ((a, b, cz) for a in (-10, 10) for b in (-15, 15) for cz in (0, 10))) for k in range(3)]
            self.assertAlmostEqual(lo[2], 0, 6)
            self.assertAlmostEqual(hi[2], 10, 6)
            key_box = KEY[i]['bbox']
            self.assertAlmostEqual(max(hi[0], 10), key_box[1][0], 6)
            self.assertAlmostEqual(max(hi[1], 15), key_box[1][1], 6)
        mirrored = [op['part_file'] for op in DESIGNS['A20c']['ops'] if 'part_file' in op][0]
        self.assertEqual((mirrored['file'], mirrored['base'], mirrored['mirror']), ('P04a-mirrored', 'P04a', 'X'))

    def test_output_never_names_the_person_running_it(self):
        # Alibre stores the folder it saves to inside every document: the default folder is public, a user's folder, the
        # profile, a OneDrive folder or a path with the user name as a word is refused before anything is written
        self.assertIn("OUT_ROOT = ntpath.join(PUBLIC, 'FixtureOut')", SCRIPT)
        self.assertNotIn("'FixtureBuilder')", SCRIPT)
        self.assertLess(SCRIPT.index('why = private_path_reason(out)'), SCRIPT.index('os.makedirs(out)'))
        for reason in ('it is inside your user profile', "it is inside a user's folder", 'it is in a OneDrive folder', 'it contains your user name'):
            self.assertIn(reason, SCRIPT)
        # every saved file is scanned once its documents are closed (Alibre holds a saved file open); an unreadable file is a hit
        scan = SCRIPT.index('hits = scan_files(fps)[1]')
        self.assertLess(SCRIPT.index('ses.Close(False)', SCRIPT.index('def build_one')), scan)
        self.assertLess(scan, SCRIPT.index("if row['status'] == 'failed':", scan))
        self.assertIn("return 'something that could not be read (' + type(e).__name__ + ')'", SCRIPT)
        self.assertIn('FileShare.ReadWrite | FileShare.Delete', SCRIPT)
        for piece in ('CfbStreams(f)', '(enc >= 4 ? Encoding.BigEndianUnicode : Encoding.Unicode).GetString(b, a, (b.Length - a) & ~1)', '.Replace("\\r", "").Replace("\\n", "")', 'static bool Plausible(byte[] d, int s)'):
            self.assertIn(piece, SCRIPT)
        # a failed design's files are purged (delete retried with read-only cleared, else emptied), never left readable
        self.assertIn('f.truncate(0)', SCRIPT)
        # the whole run folder is swept twice (after results.json, and after the last log line); a file that stays means no zip
        self.assertEqual(SCRIPT.count("sweep_folder(RUN['folder'], results)"), 2)
        self.assertLess(SCRIPT.index("last = sweep_folder(RUN['folder'], results)"), SCRIPT.index("zpath = make_zip(RUN['folder'])"))
        self.assertIn('Delete the output folder, do not send it.', SCRIPT)
        # everything printed or logged is scrubbed, and an uncaught error is printed scrubbed by main (never a raw traceback)
        self.assertIn("scrub(u'%s' % m)", SCRIPT)
        self.assertLess(SCRIPT.index('def scrub('), SCRIPT.index('def main('))
        self.assertIn("msg = scrub(u'The Alibre Fixture Builder stopped: %s' % exc_text(e))", SCRIPT)
        self.assertNotIn('traceback.print_exc', SCRIPT)
        # the self-test plants every case (run in Alibre with FIXTURE_SELFTEST=1)
        for case in ('removes an unlisted leftover file', "removes a file naming a user's 8.3 folder and fails its row",
                     'removes a file with the user name inside a path component', 'removes a file it cannot read (a scan error fails closed)',
                     'removes a read-only file', 'refuses the user name inside a component', "refuses any user's folder, 8.3 name",
                     'scrubs the profile at a sentence end', 'self-test of the console error path'):
            self.assertIn(case, SCRIPT)

    def test_scrub_pattern_replaces_any_users_folder_but_public(self):
        with fake_machine():
            scrub = B.scrub
            self.assertEqual(scrub(r'at C:\Users\JOSEPE~1\AppData\x'), 'at <private path>')
            self.assertEqual(scrub('saved to C:\\Users\\someone.'), 'saved to <private path>')
            self.assertEqual(scrub('"C:\\\\Users\\\\someone\\\\x"'), '"<private path>"')
            self.assertEqual(scrub(':/Users/someone/Documents/a.AD_PRT'), ':<private path>')
            # the whole tail goes: spaces and company folders after a user's folder name people too
            self.assertEqual(scrub(r'C:\Users\John Smith\Dropbox (Acme Corp)\x'), '<private path>')
            self.assertEqual(scrub(r'C:\Users\All Bob\x'), '<private path>')
            self.assertEqual(scrub(r'C:\Users\Public.bob\x'), '<private path>')
            self.assertNotRegex(scrub(r'\\PC01\C$\Users\bob\x'), 'PC01|bob')
            self.assertEqual(scrub(r'at \\fs01\home$\bob\My Part.x'), 'at <network path>')
            self.assertEqual(scrub(r'C:\Users\bob\Dropbox (Acme Corp). next'), '<private path>')
            self.assertEqual(scrub(r'C:\Users\Shared.bob\x'), '<private path>')
            self.assertEqual(scrub(r'saved D:\OneDrive - Acme\x'), 'saved <private path>')
            self.assertEqual(scrub('see https://example.org/a'), 'see https://example.org/a')
            for keep in (r'C:\Users\Public\FixtureOut\a', r'C:\Users\Default\AppData', r'C:\Users\All Users\x', '/Users/Shared/y', r'C:\Users\Public'):
                self.assertEqual(scrub(keep), keep)
            # the machine's own private folders (profile, Documents, Desktop, OneDrive) and words (user, profile folder, computer, domain, logon server)
            self.assertEqual(scrub('saved to C:\\Users\\zanzibar\\Documents\\x.'), 'saved to <private path>')
            self.assertEqual(scrub('"C:\\\\Users\\\\zanzibar\\\\x"'), '"<private path>"')
            self.assertEqual(scrub('D:\\Docs\\a'), '<private path>')
            self.assertEqual(scrub('host QUOKKA-PC ok'), 'host <name> ok')
            self.assertEqual(scrub('by zanzibar'), 'by <name>')
            self.assertEqual(scrub('zanzibars'), 'zanzibars')   # a word, not a part of one
            self.assertEqual(scrub('see OneDrive'), 'see cloud drive')
            self.assertEqual(B.PRIV['words'], ['zanzibar', 'QUOKKA-PC', 'WOMBATDOM', 'DCSERVER'])
        for piece in ('public static string CheckName(string s)', 'p.Add(w.Length >= 4 ? new Regex("(?<![a-z0-9])" + e + "(?![a-z0-9])")'):
            self.assertIn(piece, SCRIPT)
        # a crash or Ctrl+C still sweeps: main catches everything, run() sweeps in its finally, and the sweep says so
        self.assertIn('        msg = crash_sweep()', SCRIPT)
        self.assertIn('except BaseException as e:', SCRIPT)
        self.assertIn('Delete this folder, do not send it', SCRIPT)
        self.assertLess(SCRIPT.index("RUN['folder'] = new_run_folder(part, parts)"), SCRIPT.index("RUN['log'] = os.path.join(RUN['folder'], 'FixtureBuilder.log')"))
        # the scan's user-folder needle exempts the same folders, and UTF-16 is read at both byte alignments everywhere
        self.assertIn('(?!(?:public|shared|default|default user|all users)(?![a-z0-9._~$ -]))', SCRIPT)
        for case in ('removes UTF-16 text at an odd byte offset', 'removes odd-aligned UTF-16 inside a deflate stream', 'keeps Default, All Users and Shared folders'):
            self.assertIn(case, SCRIPT)
        # UTF-8 is a fourth reading (non-Latin names), a scan cap or a partial compound-file read is a hit, and the STEP header
        # names only the file; the output folder must be inside the neutral FixtureOut folder; the script stays ASCII
        self.assertIn('for (int enc = 0; enc < 6; enc++)', SCRIPT)
        self.assertIn('if (enc == 3) return Encoding.UTF8.GetString(b);', SCRIPT)
        self.assertIn('if (capped) return "a compressed stream too large to check whole" + where;', SCRIPT)
        self.assertIn('if (broken) return "a compound file that could not be read whole";', SCRIPT)
        self.assertEqual(SCRIPT.count('neutral_step_header('), 4)   # the definition, the two exports and the self-test
        self.assertIn('(Alibre writes the output folder into every file it saves)', SCRIPT)
        self.assertTrue(all(ord(c) < 128 for c in SCRIPT))
        for case in ("removes another user's non-Latin folder in UTF-8", "removes another user's non-Latin folder in UTF-16 at an odd offset",
                     'removes a file whose compressed stream is too large to check (a cap is a hit)', 'removes a compound file that cannot be read whole',
                     'rewrites the STEP FILE_NAME to the bare name, author and organization empty', 'refuses a custom folder outside FixtureOut'):
            self.assertIn(case, SCRIPT)
        # a private word counts only when long and uncommon enough
        self.assertIn('return len(w) >= 3 and w.lower() not in PRIV_COMMON', SCRIPT)

    def test_script_is_python_2_and_3_clean(self):
        # AlibreScript is IronPython 2.7: the script must compile there and here, so none of the Python 3 only syntax is used
        tree = ast.parse(SCRIPT)
        banned = tuple(getattr(ast, n) for n in ('JoinedStr', 'NamedExpr', 'AnnAssign', 'Nonlocal', 'AsyncFunctionDef', 'Await', 'YieldFrom', 'MatMult') if hasattr(ast, n))
        for node in ast.walk(tree):
            self.assertNotIsInstance(node, banned)
            if isinstance(node, (ast.FunctionDef, ast.Lambda)):
                self.assertEqual(node.args.kwonlyargs, [])
                if isinstance(node, ast.FunctionDef):
                    self.assertIsNone(node.returns)
                    self.assertTrue(all(a.annotation is None for a in node.args.args))
            if isinstance(node, ast.Raise):
                self.assertIsNone(node.cause)
            if isinstance(node, ast.Constant) and isinstance(node.value, bytes) and any(b > 127 for b in node.value):
                self.fail('a non-ASCII byte string')
        self.assertTrue(SCRIPT.startswith('# Alibre Design Fixture Builder runtime'))
        self.assertIn('from __future__ import print_function\n', SCRIPT)
        for old in ('print "', "print '", 'exec "', 'except Exception, '):
            self.assertNotIn(old, SCRIPT)
        compile(SCRIPT, 'build_alibre.py', 'exec')

    def test_version_rules(self):
        emit_alibre.check_version_date()
        with self.assertRaises(ValueError):
            emit_alibre.check_version_date('2999.01.01.1')
        self.assertEqual(B.BUILDER_VERSION, emit_alibre.BUILDER_VERSION)

class FakeNet:
    """The few pieces of the .NET host the up-front check touches."""
    Object = object
    Array = list
    Double = float


class _Ref:
    def __getitem__(self, t):
        return lambda v=None: [v]


class FakeClr:
    Reference = _Ref()


def reference_scan(paths, names=()):
    """A plain-text stand-in for the C# scanner: the raw bytes, as Latin-1 and UTF-16, against the private words and folders (the tests of the sweep logic)."""
    name_hits, path_hits = [], []
    needles = [w.lower() for w in B.PRIV['words']] + [r.lower() for r in B.PRIV['roots']] + ['/users/someone', '\\users\\someone']
    for k, p in enumerate(paths):
        try:
            data = open(p, 'rb').read().lower()
        except OSError:
            path_hits.append('something that could not be read (OSError)')
            name_hits.append('')
            continue
        texts = [data.replace(b'\\', b'/'), data.decode('latin-1').replace('\\', '/').encode('utf-16-le')]
        hit = ''
        for n in needles:
            n = n.replace('\\', '/')
            for t in texts:
                if n.encode('latin-1') in t or n.encode('utf-16-le') in t:
                    hit = 'a private folder path or your user or computer name'
        path_hits.append(hit)
        nm = names[k].lower() if k < len(names) else ''
        name_hits.append('your user or computer name (in its name)' if any(w.lower() in nm for w in B.PRIV['words']) else '')
    return name_hits, path_hits


@contextlib.contextmanager
def fake_machine(extra=None):
    """A Windows account the tests can name: user zanzibar, computer QUOKKA-PC, domain WOMBATDOM, Documents redirected to D:/Docs."""
    env = {'USERNAME': 'zanzibar', 'USERPROFILE': 'C:\\Users\\zanzibar', 'COMPUTERNAME': 'QUOKKA-PC', 'USERDOMAIN': 'WOMBATDOM', 'LOGONSERVER': '\\\\DCSERVER',
           'PUBLIC': 'C:\\Users\\Public'}
    env.update(extra or {})
    saved = {k: os.environ.get(k) for k in env}
    saved_priv = dict(B.PRIV)
    os.environ.update(env)
    try:
        B.init_privacy(('D:\\Docs',))
        yield
    finally:
        for k, v in saved.items():
            if v is None:
                os.environ.pop(k, None)
            else:
                os.environ[k] = v
        B.PRIV.clear()
        B.PRIV.update(saved_priv)


@contextlib.contextmanager
def patched(**kw):
    missing = object()
    old = {k: getattr(B, k, missing) for k in kw}
    for k, v in kw.items():
        setattr(B, k, v)
    try:
        yield
    finally:
        for k, v in old.items():
            if v is missing:
                delattr(B, k)
            else:
                setattr(B, k, v)


class VolunteerChecklistTest(unittest.TestCase):
    """The checklist from the SolidWorks run on a locked-down VM (2026-12-01), applied to Alibre."""

    # 1. run inside the CAD program only
    def test_nothing_but_alibre_runs_the_script(self):
        low = SCRIPT.lower()
        for forbidden in ('pwsh', 'cmd.exe', 'compress-archive', 'subprocess', 'os.system', 'os.popen', 'shell=true', 'executionpolicy', '.ps1', '.bat', 'start-process'):
            self.assertNotIn(forbidden, low, forbidden)
        # the words appear only to say they are not used
        self.assertEqual(low.count('powershell'), low.count('no powershell') + low.count('separate powershell process'))
        # the only program it starts is Explorer, to show the finished file
        self.assertEqual(re.findall(r"Process\.Start\(([^,)]*)", SCRIPT), ["'explorer.exe'"])
        self.assertIn("'/select,\"' + path + '\"'", SCRIPT)
        # the zip is made in-process
        self.assertIn("zipfile.ZipFile(zpath, 'w', zipfile.ZIP_DEFLATED, True)", SCRIPT)
        self.assertNotIn('ZipFile]::', SCRIPT)
        self.assertEqual(sorted(p.name for p in (ROOT / 'dist' / 'alibre').iterdir()), ['README.md', 'build_alibre.py', 'capability.json'])
        self.assertEqual(emit_alibre.SCRIPT_FILE, 'build_alibre.py')

    def test_run_steps_in_the_readme_name_alibres_own_window(self):
        readme = (ROOT / 'dist' / 'alibre' / 'README.md').read_text(encoding='utf-8')
        self.assertEqual(readme, (ROOT / 'docs' / 'alibre.md').read_text(encoding='utf-8'))
        self.assertIn('Add-Ons > Alibre Script', readme)
        self.assertIn('Run Script', readme)
        self.assertIn('Ctrl+R', readme)
        self.assertNotIn('powershell.exe -NoProfile', readme)
        self.assertNotIn('.ps1', readme)
        self.assertIn('Attach this file in the DM:', readme)

    # 2. templates: Alibre has none to find, so the check is one test document
    def test_no_template_file_is_used_and_a_part_that_cannot_be_made_stops_the_run_once(self):
        self.assertNotIn('.prtdot', SCRIPT)
        self.assertNotIn('template_path', SCRIPT)
        with tempfile.TemporaryDirectory() as d:
            root = MagicMock()
            root.Sessions.Count = 0
            root.CreateEmptyPartEx.side_effect = RuntimeError('no part template could be loaded')
            with fake_machine(), patched(OUT_ROOT=d, scanner_ready=lambda: '', scan_files=lambda p, n=(): ([], []), System=FakeNet, clr=FakeClr()):
                B.RUN['root'] = root
                B.RUN['baseline'] = set()
                with self.assertRaises(B.Stop) as cm:
                    B.check_preconditions(B.DESIGNS)
            text = str(cm.exception)
            self.assertIn('could not create a blank part', text)
            self.assertIn('Nothing was built.', text)
            self.assertEqual(root.CreateEmptyPartEx.call_count, 1)   # one failure, not one per recipe
            self.assertEqual(os.listdir(d), [])   # nothing was left behind

    # 3. the Desktop
    def test_the_finished_zip_is_copied_to_the_desktop_the_system_names(self):
        with tempfile.TemporaryDirectory() as d:
            run = os.path.join(d, 'alibre-1-part1of5')
            os.makedirs(run)
            open(os.path.join(run, 'P01a.step'), 'wb').write(b'x')
            zpath = B.make_zip(run)
            desk = os.path.join(d, 'Desk')
            os.makedirs(desk)
            attach, on_desktop = B.desktop_copy(zpath, desk)
            self.assertEqual((attach, on_desktop), (os.path.join(desk, os.path.basename(zpath)), True))
            self.assertEqual(open(attach, 'rb').read(), open(zpath, 'rb').read())
            self.assertTrue(os.path.exists(zpath))   # the neutral copy stays
            # no Desktop, or one that cannot be written: the zip stays where it is and the box shows that path
            self.assertEqual(B.desktop_copy(zpath, ''), (zpath, False))
            blocked = os.path.join(d, 'blocked')
            open(blocked, 'wb').write(b'a file, not a folder')
            self.assertEqual(B.desktop_copy(zpath, blocked), (zpath, False))
        # as Windows resolves it, in the documented order, never from the profile path
        body = SCRIPT[SCRIPT.index('def desktop_folder'):SCRIPT.index('def desktop_copy')]
        self.assertIn("sh.SpecialFolders('Desktop')", body)
        self.assertIn('sh.Namespace(0).Self.Path', body)
        self.assertLess(body.index('SpecialFolders'), body.index('Namespace(0)'))
        self.assertNotIn('USERPROFILE', body)
        self.assertNotIn('Documents', body)

    def test_the_last_box_says_what_to_attach_and_where(self):
        rows = [{'id': 'P01a', 'status': 'ok'}, {'id': 'P06a', 'status': 'not_scripted'}, {'id': 'A02a', 'status': 'failed', 'error': 'x'}]
        text = B.finish_text(rows, 'C:\\Desk\\run.zip', True, 'C:\\f', 0, 0)
        self.assertIn('3 recipes: 1 built, 1 failed, 1 not scripted', text)
        self.assertTrue(text.endswith('Attach this file in the DM:\nC:\\Desk\\run.zip'))
        part = B.finish_text(rows, 'C:\\Desk\\run.zip', True, 'C:\\f', 2, 5)
        self.assertIn('Part 2 of 5 done. Attach this file in the DM:\nC:\\Desk\\run.zip\nThen run this script again for part 3.', part)
        self.assertTrue(B.finish_text(rows, 'z', True, 'f', 5, 5).endswith('That was the last part.'))
        self.assertIn('Stopped after 120 seconds and skipped: P01a.', B.finish_text([{'id': 'P01a', 'status': 'failed', 'error': 'time budget: over 120 s before step 2'}], 'z', True, 'f', 0, 0))
        broken = B.finish_text(rows, '', False, 'C:\\f', 0, 0, False)
        self.assertIn('Send to > Compressed (zipped) folder', broken)
        self.assertNotIn('Attach this file', broken)
        self.assertIn('could not be removed. Delete the output folder, do not send it.', B.finish_text(rows, '', False, 'f', 0, 0, True, ['a.AD_PRT']))

    def test_the_console_and_log_never_show_the_attach_path(self):
        # the box is the one place the real path is shown: run() hands it to box() once, as the final kind, and prints nothing raw
        run_body = SCRIPT[SCRIPT.index('def run():'):SCRIPT.index('def main():')]
        self.assertEqual(run_body.count("box(text, kind='final')"), 1)
        self.assertNotIn('print(text)', run_body)
        box_body = SCRIPT[SCRIPT.index('def box('):SCRIPT.index('def ask_yes_no')]
        self.assertIn('print(scrub(text))', box_body)

    # 4. short, resumable runs
    def test_the_recipes_are_cut_into_parts_of_about_twenty(self):
        n, chunks = B.part_plan(B.DESIGNS)
        scripted = [d for d in B.DESIGNS if 'not_scripted' not in d]
        self.assertEqual(len(scripted), 101)  # A27a and A27b (nested subassembly placements) moved this from 99
        self.assertEqual(n, 6)   # A27a and A27b moved the part count from 5
        self.assertEqual([len([d for d in c if 'not_scripted' not in d]) for c in chunks], [17, 17, 17, 17, 17, 16])
        self.assertEqual([d['id'] for c in chunks for d in c], [d['id'] for d in B.DESIGNS])   # the list's own order, every row once
        for k in range(1, n + 1):
            todo, added, parts = B.part_designs(B.DESIGNS, k)
            ids = [d['id'] for d in todo]
            for d in todo:
                for need in B.design_needs(dict((x['id'].lower(), x) for x in B.DESIGNS), d):
                    self.assertIn(need, ids, (k, d['id']))   # a part opens its own files from its own folder
                    self.assertLess(ids.index(need), ids.index(d['id']))   # and the file is made before the design that places it
            self.assertEqual(sorted(set(added) & set(d['id'] for d in chunks[k - 1])), [])
        with self.assertRaises(ValueError):
            B.part_designs(B.DESIGNS, 7)

    def test_a_part_names_itself_in_every_row_and_remembers_what_is_done(self):
        with tempfile.TemporaryDirectory() as d, fake_machine():
            nsd = [x for x in B.DESIGNS if 'not_scripted' in x][0]
            with patched(OUT_ROOT=d):
                B.RUN['part'], B.RUN['parts'], B.RUN['version'] = 3, 5, '28.1.1'
                row = B.build_one(nsd, {}, {})
                self.assertEqual((row['part'], row['parts'], row['status']), (3, 5, 'not_scripted'))
                B.RUN['part'] = 0
                self.assertNotIn('part', B.build_one(nsd, {}, {}))
                self.assertEqual(B.next_part(B.load_state(), 5), 1)
                B.mark_part_done(1, 5)
                B.mark_part_done(2, 5)
                self.assertEqual(B.next_part(B.load_state(), 5), 3)
                self.assertEqual(B.parts_done(B.load_state(), 4), [])   # another split is another plan
                json.loads(open(B.state_path()).read())
                self.assertNotIn('zanzibar', open(B.state_path()).read())

    def test_part_choice(self):
        with tempfile.TemporaryDirectory() as d:
            with patched(OUT_ROOT=d):
                saved = dict(os.environ)
                try:
                    os.environ['FIXTURE_PART'] = '4'
                    self.assertEqual(B.choose_part(5), 4)
                    os.environ['FIXTURE_PART'] = 'all'
                    self.assertEqual(B.choose_part(5), 0)
                    os.environ['FIXTURE_PART'] = '9'
                    with patched(UNATTENDED=True):
                        self.assertEqual(B.choose_part(5), 0)
                    os.environ.pop('FIXTURE_PART')
                    with patched(UNATTENDED=False, ask_yes_no=lambda t, title='': False):
                        self.assertEqual(B.choose_part(5), 0)
                    B.mark_part_done(1, 5)
                    asked = []
                    with patched(UNATTENDED=False, ask_yes_no=lambda t, title='': asked.append(t) or True, ask_text=lambda t, default, title='': asked.append(default) or default):
                        self.assertEqual(B.choose_part(5), 2)   # the default is the next part not done
                    self.assertIn('Run in parts?', asked[0])
                    with patched(UNATTENDED=False, ask_yes_no=lambda t, title='': True, ask_text=lambda t, default, title='': '4'):
                        self.assertEqual(B.choose_part(5), 4)
                finally:
                    os.environ.clear()
                    os.environ.update(saved)

    def test_a_recipe_over_its_budget_is_stopped_logged_skipped_and_remembered(self):
        self.assertEqual(B.BUDGET_SECONDS, 120)
        B.budget_begin()
        B.budget_check('a step')   # inside the budget
        B.RUN['recipe_start'] -= 121
        with self.assertRaises(B.OverBudget) as cm:
            B.budget_check('save')
        self.assertIn('time budget: over 120 s before save', str(cm.exception))
        B.budget_end()
        B.budget_check('save')   # not running a recipe: no clock
        # it is checked between the steps of a part and of an assembly, and at every stage
        for where in ("budget_check('step ' + str(n) + ' of ' + d['id'])", "budget_check('an assembly step of ' + str(state['id']))", 'budget_check(m)'):
            self.assertIn(where, SCRIPT)
        # build_one: the row says so, the file remembers it, the session is closed, and the next run skips it
        with tempfile.TemporaryDirectory() as d, fake_machine():
            run = os.path.join(d, 'alibre-x')
            os.makedirs(run)
            ses = MagicMock()
            design = [x for x in B.DESIGNS if 'not_scripted' not in x][0]

            def late(*a):
                raise B.OverBudget('time budget: over 120 s before step 2 of ' + design['id'])
            with patched(OUT_ROOT=d, create_part=lambda n: ses, build_design=late, close_all_sessions=lambda: None, scan_files=reference_scan):
                B.RUN.update(folder=run, log=None, part=0, version='28.1.1')
                row = B.build_one(design, {}, {})
            self.assertEqual(row['status'], 'failed')
            self.assertTrue(row['error'].startswith('time budget: over 120 s before step 2'))
            self.assertIn('skipped and logged', row['error'])
            ses.Close.assert_called_with(False)
            self.assertEqual(open(os.path.join(run, 'overbudget.txt')).read(), design['id'] + '\t-\ttime budget\t28.1.1\n')
            B.RUN['folder'] = os.path.join(d, 'alibre-next')
            with patched(OUT_ROOT=d):
                over = B.over_budget_load('28.1.1')
                self.assertEqual(over, {design['id']: 'alibre-x'})
                self.assertEqual(B.over_budget_load('29.0.0'), {})   # another Alibre version tries it again
                os.environ['FIXTURE_RETRY_OVER_BUDGET'] = '1'
                try:
                    self.assertEqual(B.over_budget_load('28.1.1'), {})
                finally:
                    os.environ.pop('FIXTURE_RETRY_OVER_BUDGET')
                row = B.build_one(design, {}, over)
                self.assertEqual(row['status'], 'failed')
                self.assertIn('went over 120 s in alibre-x', row['error'])

    # 5 and 6. the first failure decides the run
    def check_with(self, root, **kw):
        with tempfile.TemporaryDirectory() as d:
            patches = dict(OUT_ROOT=d, scanner_ready=lambda: '', scan_files=lambda p, n=(): ([], []), System=FakeNet, clr=FakeClr())
            patches.update(kw)
            with fake_machine(), patched(**patches):
                B.RUN['root'] = root
                B.RUN['baseline'] = set()
                B.FEATURES['sketch3d'] = True
                try:
                    B.check_preconditions(B.DESIGNS)
                except B.Stop as e:
                    return str(e), os.listdir(d)
                return '', os.listdir(d)

    def good_root(self):
        root = MagicMock()
        root.Sessions.Count = 0
        ps = MagicMock()
        ps.PhysicalProperties.return_value.Volume = 8.0

        def saveas(dest, name):
            open(os.path.join(dest[0], name + '.AD_PRT'), 'wb').write(b'part')

        def export(path):
            open(path + '.stp', 'wb').write(b'step')
        ps.SaveAs.side_effect = saveas
        ps.ExportAP214.side_effect = export
        root.CreateEmptyPartEx.return_value = ps
        return root, ps

    def test_one_check_passes_on_a_working_alibre_and_leaves_nothing(self):
        root, ps = self.good_root()
        text, left = self.check_with(root)
        self.assertEqual((text, left), ('', []))
        self.assertEqual(root.CreateEmptyAssemblyEx.call_count, 1)
        self.assertEqual(ps.Sketches3D.Add3DSketch.call_count, 1)

    def test_each_broken_precondition_gets_one_clear_box(self):
        root, ps = self.good_root()
        ps.Features.AddExtrudedBoss.side_effect = RuntimeError('licence does not allow it')
        text, left = self.check_with(root)
        self.assertIn('could not sketch and extrude', text)
        self.assertIn('Nothing was built.', text)
        root, ps = self.good_root()
        ps.ExportAP214.side_effect = RuntimeError('no STEP export')
        text, left = self.check_with(root)
        self.assertIn('could not save a part or export a STEP file', text)
        self.assertEqual(left, [])
        root, ps = self.good_root()
        root.CreateEmptyAssemblyEx.side_effect = RuntimeError('no assemblies')
        self.assertIn('could not create a blank assembly', self.check_with(root)[0])
        text, left = self.check_with(self.good_root()[0], scanner_ready=lambda: 'Session does not exist')
        self.assertIn('needs a part or assembly open', text)
        self.assertIn('Nothing was built.', text)
        # every box of this check carries the raw reason, the builder version and how many documents are open
        self.assertIn('Details: Session does not exist', text)
        self.assertIn('Builder %s, documents open: 0.' % B.BUILDER_VERSION, text)
        # a document is open but the scanner fails (Alibre 29.1 answered "Session does not exist" with a part open): the box names the reason
        for why in ('CS0246: type or namespace not found', 'Session does not exist'):
            root = self.good_root()[0]
            root.Sessions.Count = 1
            text, left = self.check_with(root, scanner_ready=lambda: why)
            self.assertNotIn('needs a part or assembly open', text)
            self.assertIn('could not start the builder\'s file check on this Alibre version.', text)
            self.assertIn('Details: %s' % why, text)
            self.assertIn('Builder %s, documents open: 1.' % B.BUILDER_VERSION, text)
            self.assertIn('Nothing was built.', text)
        text, left = self.check_with(self.good_root()[0], folder_ok=lambda: 'access denied')
        self.assertIn('cannot be written (access denied)', text)
        # a document of the person's with a recipe's name
        root, ps = self.good_root()
        mine = MagicMock()
        mine.Name, mine.Identifier = 'P01a', 'G-1'
        root.Sessions.Count = 1
        root.Sessions.Item.return_value = mine
        with tempfile.TemporaryDirectory() as d, fake_machine(), patched(OUT_ROOT=d, scanner_ready=lambda: '', scan_files=lambda p, n=(): ([], []), System=FakeNet, clr=FakeClr()):
            B.RUN['root'] = root
            B.RUN['baseline'] = {'G-1'}
            with self.assertRaises(B.Stop) as cm:
                B.check_preconditions(B.DESIGNS)
            self.assertIn('with the name P01a', str(cm.exception))

    def test_a_missing_3d_sketch_is_one_logged_line_and_skips_only_those_recipes(self):
        root, ps = self.good_root()
        ps.Sketches3D.Add3DSketch.side_effect = RuntimeError('not in this edition')
        with tempfile.TemporaryDirectory() as d, fake_machine(), patched(OUT_ROOT=d, scanner_ready=lambda: '', scan_files=lambda p, n=(): ([], []), System=FakeNet, clr=FakeClr(), say=lambda m: None):
            B.RUN['root'] = root
            B.RUN['baseline'] = set()
            B.check_preconditions(B.DESIGNS)
            self.assertFalse(B.FEATURES['sketch3d'])
            need = [x for x in B.DESIGNS if 'not_scripted' not in x and B.needs_sketch3d(x)]
            self.assertEqual([x['id'] for x in need], ['P14a', 'P14b'])
            B.RUN.update(part=0, version='28.1.1')
            row = B.build_one(need[0], {}, {})
            self.assertEqual(row['status'], 'failed')
            self.assertIn('has no 3D sketch', row['error'])
            B.FEATURES['sketch3d'] = True

    def test_the_check_runs_before_the_output_folder_exists(self):
        run_body = SCRIPT[SCRIPT.index('def run():'):SCRIPT.index('def main():')]
        self.assertLess(run_body.index('check_preconditions(designs)'), run_body.index('new_run_folder(part, parts)'))
        self.assertLess(run_body.index('connect()'), run_body.index('check_preconditions(designs)'))
        # sheet metal is not scripted (all 36 recipes), so there is no edition feature to check for it
        self.assertEqual(len([i for i in DESIGNS if i[0] == 'S' and 'not_scripted' not in DESIGNS[i]]), 0)

    def test_not_in_alibres_script_window_one_box_and_nothing_built(self):
        with patched(connect=B.connect):
            B.RUN['root'] = None
            with patched(HAVE_NET=False):
                pass
        self.assertIn('Add-Ons > Alibre Script', B.NO_HOST)
        self.assertIn('Nothing was built.', B.NO_HOST)
        text = []
        with patched(box=lambda t, title='', kind='': text.append(t), run=lambda: (_ for _ in ()).throw(B.Stop('the one box'))):
            self.assertEqual(B.main(), 1)
        self.assertEqual(text, ['the one box'])

    # IronPython: numbers are not enums
    def test_every_enumeration_argument_goes_through_en(self):
        enum_calls = 0
        for name, args in alibre_com.calls_of(SCRIPT):
            for pos in alibre_com.ENUM_ARGS.get(name, ()):
                arg = args[pos]
                self.assertTrue(isinstance(arg, ast.Call) and isinstance(arg.func, ast.Name) and arg.func.id == 'en', (name, pos, ast.dump(arg)[:80]))
                enum_calls += 1
        self.assertGreaterEqual(enum_calls, 15)
        # and the by-reference arguments (ref in AlibreX) are made with clr.Reference
        for name, args in alibre_com.calls_of(SCRIPT):
            if name in ('SaveAs', 'Occurrences.Add', 'CreateTransform'):
                self.assertTrue(isinstance(args[0], ast.Call) and args[0].func.id == 'ref_of', (name, ast.dump(args[0])[:60]))

    def test_alibre_members_are_the_interfaces_own_not_the_implementation_classes(self):
        # IADDesignPoint.Point exists only on the implementation class: the interface's member is Geometry
        self.assertIn('g = p.Geometry', SCRIPT)
        self.assertNotIn('p.Point', SCRIPT)

    # 7. the API
    def test_the_signature_table_was_read_from_the_installed_library(self):
        self.assertEqual(alibre_com.SIGNATURES['AddConstraintEx'], 10)   # 2026-12-01: the interop interface has 10 arguments; the old late-bound call passed 9
        for name in ('CreateEmptyPartEx', 'CreateEmptyAssemblyEx', 'OpenFileEx'):
            self.assertIn(name, alibre_com.SIGNATURES)

    # 10. privacy
    def test_the_zip_is_checked_and_holds_no_name(self):
        with tempfile.TemporaryDirectory() as d, fake_machine():
            run = os.path.join(d, 'alibre-1')
            os.makedirs(os.path.join(run, 'sub'))
            open(os.path.join(run, 'a.step'), 'wb').write(b'clean')
            open(os.path.join(run, 'sub', 'b.log'), 'wb').write(b'also clean')
            z = B.make_zip(run)
            zf = zipfile.ZipFile(z)
            self.assertEqual(sorted(zf.namelist()), ['alibre-1/a.step', 'alibre-1/sub/b.log'])   # '/', never a backslash
            self.assertIsNone(zf.testzip())
            self.assertEqual(zf.getinfo('alibre-1/a.step').compress_type, zipfile.ZIP_DEFLATED)
            self.assertEqual(reference_scan([z, z])[1], ['', ''])
            zf.close()
            # a zip that differs from its folder is refused
            names = {'alibre-1/a.step': os.path.join(run, 'a.step'), 'alibre-1/sub/b.log': os.path.join(run, 'sub', 'b.log')}
            open(os.path.join(run, 'a.step'), 'wb').write(b'changed after the zip')
            with self.assertRaises(RuntimeError):
                B.check_zip(z, names)
            with self.assertRaises(RuntimeError):
                B.make_zip(run)   # never over a zip that is there

    def test_the_sweep_scrubs_text_and_removes_what_names_the_person(self):
        with tempfile.TemporaryDirectory() as d, fake_machine():
            def put(n, data):
                open(os.path.join(d, n), 'wb').write(data)
            put('notes.txt', b'saved to C:\\Users\\zanzibar\\Documents\\x.')
            put('clean.bin', b'C:/Users/Public/FixtureOut/a')
            put('leak.bin', b'xx zanzibar yy')
            put('leak16.bin', 'C:\\Users\\zanzibar\\x'.encode('utf-16-le'))
            put('P01a.AD_PRT', b'D:/Docs/x')
            rows = [{'id': 'P01a', 'status': 'ok', 'error': '', 'files': ['P01a.AD_PRT']}, {'id': 'P02a', 'status': 'ok', 'error': '', 'files': ['clean.bin']}]
            with patched(scan_files=reference_scan):
                res = B.sweep_folder(d, rows)
            left = sorted(os.listdir(d))
            self.assertEqual(left, ['clean.bin', 'notes.txt'])
            self.assertEqual(open(os.path.join(d, 'notes.txt')).read(), 'saved to <private path>')
            self.assertEqual((rows[0]['status'], rows[1]['status']), ('failed', 'ok'))
            self.assertIn('privacy sweep: P01a.AD_PRT', rows[0]['error'])
            self.assertEqual(len(res['removed']), 3)
            self.assertEqual(res['stuck'], [])

    def test_the_step_header_keeps_only_the_file_name(self):
        with tempfile.TemporaryDirectory() as d:
            p = os.path.join(d, 'x.step')
            open(p, 'wb').write(b"ISO-10303-21;\r\nHEADER;\r\nFILE_NAME(\r\n/* name */ 'D:\\\\Acme\\\\x.step',\r\n/* time_stamp */ '2026-11-25T10:00:00',\r\n"
                                b"/* author */ ('J. Doe'),\r\n/* organization */ ('Acme'),\r\n/* preprocessor_version */ 'x',\r\n'y','');\r\nENDSEC;\r\n")
            B.neutral_step_header(p, 'x.step')
            t = open(p, 'rb').read().decode('latin-1')
            self.assertIn("/* name */ 'x.step',", t)
            self.assertNotRegex(t, 'Acme|Doe')
            self.assertIn('2026-11-25T10:00:00', t)
            open(p, 'wb').write(b'no header')
            with self.assertRaises(RuntimeError):
                B.neutral_step_header(p, 'x.step')

    def test_output_folder_rules(self):
        with fake_machine():
            for bad in ('C:\\Users\\zanzibar\\Documents\\x', 'C:\\Users\\JOSEPE~1\\x', 'C:\\Users\\Public\\FixtureOut\\OneDrive - Org\\x', 'D:\\Fixtures\\Acme Corp\\x',
                        'C:\\Users\\Public\\FixtureOut\\zanzibar-work\\x', 'C:\\Desktop'):
                self.assertNotEqual(B.private_path_reason(bad), '', bad)
            self.assertEqual(B.private_path_reason('C:\\Users\\Public\\FixtureOut\\alibre-1-part1of5'), '')

    def test_the_csharp_scanner_is_one_script_for_alibres_own_csharp_class(self):
        # compiled in Alibre's process by AlibreScript's CSharp class (Roslyn); nothing is written to disk or started
        self.assertIn('from AlibreScript.API import CSharp', SCRIPT)
        self.assertIn('SCANNER[\'cs\'].Run(SCANNER[\'script\'], d)', SCRIPT)
        for need in ('Variables["roots"]', 'Variables["words"]', 'Variables["paths"]', 'Variables["name_hits"]', 'Variables["path_hits"]'):
            self.assertIn(need, B.PRIVACY_CS)
        self.assertNotIn('Add-Type', SCRIPT)
        self.assertNotIn('CSharpCodeProvider', SCRIPT)   # no csc.exe



class ScannerFallbackTest(unittest.TestCase):
    """AlibreScript's CSharp class first; when its Run fails (Alibre Design 29.1's Script window), the same FixturePrivacy class compiled here."""

    def setUp(self):
        self.saved = dict(B.SCANNER)
        B.SCANNER.update({'script': None, 'cs': None, 'mode': '', 'direct': None, 'cs_why': ''})

    def tearDown(self):
        B.SCANNER.clear()
        B.SCANNER.update(self.saved)

    class GoodCs(object):
        def Compile(self, s):
            return 'compiled'

        def Run(self, script, d):
            return {'name_hits': ['' for _ in d['names']], 'path_hits': ['' for _ in d['paths']]}

    class RunFails(GoodCs):
        def Run(self, script, d):
            raise RuntimeError('Session does not exist')

    class Direct(object):
        def __init__(self):
            self.needles = None

        def set_needles(self, roots, words):
            self.needles = (list(roots), list(words))

        def check_name(self, n):
            return 'your user or computer name (in its name)' if 'zanzibar' in n else ''

        def scan(self, p):
            return 'a user\'s folder path' if p.endswith('bad') else ''

    def test_csharp_is_used_when_it_runs(self):
        with patched(HOST_CSHARP=self.GoodCs(), HOST_DIRECT=self.Direct()):
            self.assertEqual(B.scanner_ready(), '')
            self.assertEqual(B.SCANNER['mode'], 'csharp')
            self.assertEqual(B.scan_files(['a'], ['n']), ([''], ['']))
            self.assertEqual(B.scanner_note(), 'privacy scanner: AlibreScript CSharp')

    def test_a_failing_csharp_run_falls_back_to_the_class_compiled_here(self):
        direct = self.Direct()
        with patched(HOST_CSHARP=self.RunFails(), HOST_DIRECT=direct):
            self.assertEqual(B.scanner_ready(), '')
            self.assertEqual(B.SCANNER['mode'], 'direct')
            self.assertIn('CSharp.Run failed: Session does not exist', B.scanner_note())
            names, paths = B.scan_files(['x\\ok', 'x\\bad'], ['zanzibar.AD_PRT', 'P01a.AD_PRT'])
            self.assertEqual(paths, ['', 'a user\'s folder path'])
            self.assertEqual(names, ['your user or computer name (in its name)', ''])
            self.assertEqual(direct.needles, (list(B.PRIV['roots']), list(B.PRIV['words'])))

    def test_both_failing_names_both_reasons(self):
        def no_roslyn():
            raise RuntimeError('Microsoft.CodeAnalysis not found')
        with patched(HOST_CSHARP=self.RunFails(), roslyn_scanner=no_roslyn):
            why = B.scanner_ready()
            self.assertEqual(why, 'CSharp.Run: Session does not exist; in-process compile: Microsoft.CodeAnalysis not found')
            with self.assertRaises(RuntimeError):
                B.scan_files([])

    def test_the_class_compiled_here_is_the_same_csharp(self):
        self.assertEqual(B.PRIVACY_CS.count(B.PRIVACY_CLASS_END), 1)
        cls = B.PRIVACY_CS[:B.PRIVACY_CS.index(B.PRIVACY_CLASS_END)]
        self.assertTrue(cls.rstrip().endswith('}'))
        self.assertNotIn('Variables[', cls)
        for m in ('public static void SetNeedles(', 'public static string CheckName(', 'public static string Scan(', 'public static string Err('):
            self.assertIn(m, cls)
        # in memory only: no csc.exe, no file
        self.assertIn('comp.Emit(ms, cancellationToken=tok)', SCRIPT)
        self.assertIn('Assembly.Load(ms.ToArray())', SCRIPT)
        self.assertNotIn('CSharpCodeProvider', SCRIPT)
        # the Python side reports an unreadable file with FixturePrivacy.Err's own words (fail closed)
        self.assertIn('"something that could not be read ("', B.PRIVACY_CS)
        self.assertIn("'something that could not be read (%s)'", SCRIPT)


class AlibreConstraintFixtureTest(unittest.TestCase):
    """M01 to M05: small assemblies of one constraint each, so a reader of the saved file sees that constraint alone."""

    def constraints(self, i):
        return [op['constraint'] for op in MATES[i]['ops'] if 'constraint' in op]

    def test_ids_order_and_scripting(self):
        self.assertEqual(list(MATES), ['M01a', 'M02a', 'M02b', 'M03a', 'M03b', 'M04a', 'M04b', 'M05a', 'M05b', 'A27b', 'A27a'])  # A27 (nested subassembly placements) moved: its Pin helper A27b is built first
        self.assertFalse(set(MATES) & set(DESIGNS))
        self.assertEqual([i for i, d in MATES.items() if 'not_scripted' in d], ['M05b'])
        # the booklet's own list is untouched: the fixtures are built after every booklet design
        self.assertEqual(len(DESIGNS), 151)  # P17 r2 adds six shared thread designs; P04 r6 (booklet 1.90) adds f, g, h.
        self.assertEqual(emit_alibre.design_ids(SPEC), list(DESIGNS))
        self.assertEqual([d['id'] for d in emit_alibre.all_designs(SPEC)], list(DESIGNS) + list(MATES) + list(SELECTION))
        self.assertEqual(re.findall(r'"id":"(M\d\d[a-z]|A27[ab])"', SCRIPT), list(MATES))

    def test_a27_nested_placements_and_geometry(self):
        leaves = flatten(MATES['A27a'])
        expected = KEY['A27a']
        self.assertEqual(set(leaves), {i['path'] for i in expected['instances']})
        for inst in expected['instances']:
            leaf = leaves[inst['path']]
            self.assertEqual(leaf['part'], 'A27b')
            self.assertTrue(leaf['grounded'])
            for k in range(3):
                self.assertAlmostEqual(leaf['t'][k], inst['t'][k])
                for j in range(3):
                    self.assertAlmostEqual(leaf['R'][k][j], inst['R'][k][j])
        self.assertEqual(MATES['A27a']['expect']['bbox'], expected['bbox'])
        self.assertAlmostEqual(MATES['A27a']['expect']['volume'], 720 * math.pi)
        self.assertAlmostEqual(MATES['A27b']['expect']['volume'], 180 * math.pi)
        plan = alibre_com.plan(MATES['A27a'])
        self.assertEqual(plan.count('Occurrences.Add'), 4)
        self.assertEqual(plan.count('CreateTransform'), 1)
        self.assertEqual(plan.count('CreateEmptyAssemblyEx'), 2)
        self.assertTrue(set(plan) <= set(alibre_com.SIGNATURES))

    def test_each_recipe_carries_the_constraint_it_names(self):
        kinds = {i: [c['type'] for c in self.constraints(i)] for i in MATES if 'not_scripted' not in MATES[i]}
        self.assertEqual(kinds, {'M01a': ['mate'], 'M02a': ['axis_align'], 'M02b': ['insert'], 'M03a': ['mate'], 'M03b': ['mate'],
                                 'M04a': ['angle'], 'M04b': ['angle'], 'M05a': ['mate'],
                                 'A27b': [], 'A27a': []})  # A27 adds placements without constraints.
        self.assertEqual([c['offset'] for c in (self.constraints(i)[0] for i in ('M01a', 'M03a', 'M03b'))], [0, 7.5, 20])
        self.assertEqual([self.constraints(i)[0]['angle'] for i in ('M04a', 'M04b')], [30, 60])
        # the face-to-face Mate is between a face turned away and a face turned toward it
        for i in ('M01a', 'M03a', 'M03b'):
            c = self.constraints(i)[0]
            self.assertEqual((c['a']['face']['normal'], c['b']['face']['normal']), ('-Z', '+Z'), i)
        c = self.constraints('M02a')[0]
        self.assertEqual((c['a'], c['b']), ({'component': 'pin', 'axis': 'Z'}, {'component': 'plate', 'axis': 'Z'}))

    def test_a_mate_start_pose_is_already_the_solved_pose(self):
        # the cap is placed where the Mate puts it, so the solved placement is the recipe's and nothing depends on how the solver moves a part
        for i in ('M01a', 'M03a', 'M03b'):
            c = self.constraints(i)[0]
            leaves = flatten(MATES[i])
            self.assertEqual(leaves['block']['t'], [0, 0, 0])
            self.assertAlmostEqual(leaves['cap']['t'][2], 10 + c['offset'], 9, i)
            self.assertEqual((leaves['block']['grounded'], leaves['cap']['grounded']), (True, False))

    def test_parts_are_the_booklets_own_and_parts_exist(self):
        for i, d in MATES.items():
            for op in d['ops']:
                if 'insert' in op:
                    if op['insert']['recipe'] in ('A27b', 'A27-pair'):   # A27's own helper part and subassembly, built earlier in this spec
                        continue
                    self.assertIn(op['insert']['recipe'], DESIGNS, i)
                    self.assertNotIn('not_scripted', DESIGNS[op['insert']['recipe']], i)

    def test_m05_second_configuration_and_the_api_limit(self):
        ops = [op for op in MATES['M05a']['ops'] if 'configuration' in op]
        self.assertEqual([op['configuration'] for op in ops], [{'name': 'Alt', 'active': 'master'}])
        self.assertTrue(any('reopen' in op for op in MATES['M05a']['ops']))
        why = MATES['M05b']['not_scripted']
        self.assertIn('one flag for the occurrence', why)
        self.assertIn('cannot be made through the API', why)
        for part in ('AddConfiguration', "has(op, 'configuration')", 'is suppressed in the first configuration too', 'configurations after the reopen'):
            self.assertIn(part, SCRIPT)

    def test_axis_align_reads_the_two_design_axes_back(self):
        self.assertIn("design axes are not one line", SCRIPT)
        self.assertIn('wa = world_m(oa)\n                    wb = world_m(ob)', SCRIPT)

    def test_mock_plan_uses_known_members_the_script_calls(self):
        for i, d in MATES.items():
            if 'not_scripted' in d:
                continue
            plan = alibre_com.plan(d)
            for call in plan:
                self.assertIn(call, alibre_com.SIGNATURES, i)
                self.assertIn('.' + call + '(', SCRIPT, i)
        self.assertEqual(alibre_com.plan(MATES['M01a']), ['CreateEmptyAssemblyEx', 'CreateTranslationTransformByXYZ', 'Occurrences.Add',
                         'CreateTranslationTransformByXYZ', 'Occurrences.Add', 'NewTargetProxy', 'NewTargetProxy', 'AddConstraint', 'SaveAs', 'ExportAP214', 'Close'])
        self.assertIn('AddConfiguration', alibre_com.plan(MATES['M05a']))
        rows = alibre_com.run([dict(d, expect={}) for d in MATES.values()], alibre_com.Application(), '.')
        self.assertEqual([r['id'] for r in rows if r['status'] == 'ok'], [i for i in MATES if i != 'M05b'])
        self.assertEqual([r['status'] for r in rows if r['id'] == 'M05b'], ['not_scripted'])

    def test_only_builds_a_fixture_with_the_parts_it_places(self):
        # -Only M02b needs P03a and P16a, found by the recipe names among the design's ops
        self.assertEqual(sorted(set(re.findall(r'"recipe":"(P\d\d[a-z])"', json.dumps(MATES['M02b']['ops'], separators=(',', ':'))))), ['P03a', 'P16a'])
        self.assertIn('(?:recipe|base)', SCRIPT)


class AlibreSelectionFixtureTest(unittest.TestCase):
    """T01 to T05: parts whose features pick a face or an edge, each pick recorded by geometry in the recipe's expect data."""

    def test_ids_order_and_scripting(self):
        self.assertEqual(list(SELECTION), ['T01a', 'T02a', 'T03a', 'T03b', 'T04a', 'T04b', 'T05a', 'T05b', 'T05c'])
        self.assertFalse(set(SELECTION) & (set(DESIGNS) | set(MATES)))
        self.assertEqual([i for i, d in SELECTION.items() if 'not_scripted' in d], [])
        self.assertEqual(len(DESIGNS), 151)   # the booklet's own list is untouched; P17 r2 adds six shared thread designs; P04 r6 adds f, g, h.

    def picks(self, i):
        return SELECTION[i]['expect']['selections']

    def test_every_selection_names_a_feature_of_the_recipe(self):
        for i, d in SELECTION.items():
            ops = d['ops']
            for sel in self.picks(i):
                op = ops[sel['step'] - 1]
                self.assertEqual(sel['feature'], ('Fillet' if op['type'] == 'fillet' else 'Sketch') + str(sel['step']), i)
                self.assertEqual(op['type'], 'fillet' if sel['kind'] == 'fillet_edges' else 'sketch', i)
                if sel['kind'] == 'sketch_face':
                    self.assertEqual(op['on_face']['face'], {'contains': sel['face']['contains'], 'normal': sel['face']['normal']}, i)
                else:
                    self.assertEqual([e['edge'] for e in op['edges']], [{'through': e['through'], 'dir': e['dir']} for e in sel['edges']], i)
                    self.assertEqual(op['r'], sel['r'], i)
            # every fillet and every sketch on a face of the recipe is recorded, none is missing
            self.assertEqual([k + 1 for k, op in enumerate(ops) if op['type'] == 'fillet' or 'on_face' in op], [s['step'] for s in self.picks(i)], i)

    def test_fillet_edges_name_the_two_faces_they_lie_between(self):
        for i in ('T01a', 'T02a', 'T04a', 'T04b'):
            for sel in self.picks(i):
                for e in sel['edges'] if sel['kind'] == 'fillet_edges' else []:
                    x, y, _ = e['through']
                    self.assertEqual([f['normal'] for f in e['faces']], ['+X' if x > 0 else '-X', '+Y' if y > 0 else '-Y'])
                    for f in e['faces']:
                        axis = {'X': 0, 'Y': 1}[f['normal'][1]]
                        self.assertEqual(f['contains'][axis], e['through'][axis])

    def test_two_fillets_two_features_and_one_fillet_several_edges(self):
        self.assertEqual([(s['feature'], len(s['edges'])) for s in self.picks('T01a')], [('Fillet3', 1), ('Fillet4', 1)])
        self.assertNotEqual(self.picks('T01a')[0]['edges'][0]['through'], self.picks('T01a')[1]['edges'][0]['through'])
        self.assertEqual([(s['feature'], len(s['edges'])) for s in self.picks('T02a')], [('Fillet3', 3)])

    def test_sketches_on_two_faces_one_lateral(self):
        for i in ('T03a', 'T03b'):
            top, side = self.picks(i)
            self.assertEqual((top['face']['normal'], top['lateral'], side['lateral']), ('+Z', False, True), i)
            self.assertIn(side['face']['normal'], ('+X', '-X', '+Y', '-Y'), i)
        self.assertEqual([s['face']['normal'] for s in self.picks('T03a')], ['+Z', '+X'])
        self.assertEqual([s['face']['normal'] for s in self.picks('T03b')], ['+Z', '-Y'])

    def test_a_later_cut_trims_or_splits_the_face_an_earlier_sketch_names(self):
        for i, effect in (('T04a', 'trims'), ('T04b', 'splits')):
            e = SELECTION[i]['expect']
            self.assertEqual(e['later_change']['effect'], effect)
            ops = SELECTION[i]['ops']
            cut = ops[e['later_change']['step'] - 1]
            self.assertEqual((cut['type'], cut['op'], cut['direction']), ('extrude', 'cut', '-'))
            named = [s for s in e['selections'] if s['kind'] == 'sketch_face']
            self.assertEqual(named[0]['face'], named[-1]['face'])   # the boss sketch and the cut sketch name the one top face the cut then changes
            self.assertLess(named[0]['step'], e['later_change']['step'])
            self.assertLess(self.picks(i)[0]['step'], e['later_change']['step'])   # the fillet comes first too
        splits = SELECTION['T04b']['expect']['later_change']['faces_after']
        self.assertEqual(len([f for f in splits if f['normal'] == '+Z' and f['z'] == 10]), 2)

    def test_reversed_extrusion_and_its_end_face(self):
        for i, rev, sk in (('T05a', True, '-Z'), ('T05b', False, '+Z'), ('T05c', True, '+Z')):
            e = SELECTION[i]['expect']
            ex = SELECTION[i]['ops'][1]
            self.assertEqual((ex['direction'] == '-', e['reversed']), (rev, rev), i)
            self.assertEqual(e['selections'][0]['face']['normal'], sk, i)
            picked = e[e['selections'][0]['picked']]
            self.assertEqual((picked['normal'], picked['contains']), (e['selections'][0]['face']['normal'], e['selections'][0]['face']['contains']), i)
        # the end face of a reversed extrusion points down and the start face (the sketch plane) points up; not reversed, the other way round
        self.assertEqual([SELECTION['T05a']['expect'][k]['normal'] for k in ('start_face', 'end_face')], ['+Z', '-Z'])
        self.assertEqual([SELECTION['T05b']['expect'][k]['normal'] for k in ('start_face', 'end_face')], ['-Z', '+Z'])
        self.assertEqual(SELECTION['T05c']['expect']['selections'][0]['picked'], 'start_face')

    def test_volumes_follow_from_the_geometry(self):
        k = 1 - math.pi / 4
        self.assertAlmostEqual(SELECTION['T01a']['expect']['volume'], 6000 - k * 10 * (4 + 9), 1)
        self.assertAlmostEqual(SELECTION['T02a']['expect']['volume'], 6000 - 3 * k * 40, 1)
        self.assertAlmostEqual(SELECTION['T03a']['expect']['volume'], 6000 + 2 * math.pi * 9 * 4, 1)
        for i in ('T05a', 'T05b', 'T05c'):
            self.assertAlmostEqual(SELECTION[i]['expect']['volume'], 6000 + math.pi * 16 * 5, 1)

    def test_runtime_orients_a_sketch_on_each_face_and_reverses_what_it_is_told(self):
        for expected in ("'+Z': [p[0], p[1]]", "'-Z': [-p[0], p[1]]", "'+X': [-p[2], p[1]]", "'-X': [p[2], p[1]]", "'+Y': [p[0], -p[2]]", "'-Y': [p[0], p[2]]",
                         "rev = (op['direction'] == '-')", 'AddExtrudedCutout(sketch'):
            self.assertIn(expected, SCRIPT)
        self.assertIn("the recipe records %d selections, the script made %d", SCRIPT)
        # the same table, from the script itself
        self.assertEqual(B.face_uv('+X', [1, 2, 3]), [-3, 2])
        self.assertEqual(B.face_uv('-Y', [1, 2, 3]), [1, 3])

    def test_mock_plan(self):
        for i, d in SELECTION.items():
            for call in alibre_com.plan(d):
                self.assertIn(call, alibre_com.SIGNATURES, i)
                self.assertIn('.' + call + '(', SCRIPT, i)
        self.assertIn('AddExtrudedCutout', alibre_com.plan(SELECTION['T04a']))
        self.assertNotIn('AddExtrudedCutout', alibre_com.plan(SELECTION['T01a']))
        rows = alibre_com.run(list(SELECTION.values()), alibre_com.Application(), '.')
        self.assertEqual([r['status'] for r in rows], ['ok'] * 9)

    def test_only_builds_one_fixture_alone(self):
        self.assertIn("row['selections'] = list(state['selections'])", SCRIPT)

if __name__ == '__main__':
    unittest.main()
