import json
import math
import re
import sys
import unittest
from pathlib import Path

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT / 'gen'))
sys.path.insert(0, str(ROOT / 'mock'))

import alibre_com  # noqa: E402
import core  # noqa: E402
import emit_alibre  # noqa: E402

SPEC = core.load_spec('alibre')
SCRIPT = (ROOT / 'dist' / 'alibre' / 'build_alibre.ps1').read_text(encoding='utf-8')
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


def code_only(src):
    """The script with its strings, here-strings and comments blanked out, line breaks kept."""
    out, i, n = [], 0, len(src)
    blank = lambda s: re.sub(r'[^\n]', ' ', s)
    while i < n:
        c = src[i]
        if src.startswith("@'", i) or src.startswith('@"', i):
            j = src.index(src[i + 1] + '@', i + 2) + 2
            out.append(blank(src[i:j]))
            i = j
        elif c == '#':
            j = src.find('\n', i)
            j = n if j < 0 else j
            out.append(blank(src[i:j]))
            i = j
        elif c in '\'"':
            j = i + 1
            while j < n:
                if c == '"' and src[j] == '`':
                    j += 2
                    continue
                if src[j] == c:
                    if c == "'" and src[j + 1:j + 2] == "'":
                        j += 2
                        continue
                    break
                j += 1
            out.append(blank(src[i:j + 1]))
            i = j + 1
        else:
            out.append(c)
            i += 1
    return ''.join(out)


def limits_of(design):
    return sorted((c['limit']['min'], c['limit']['max']) for c in (op.get('constraint', {}) for op in design['ops']) if 'limit' in c)


class AlibreBuilderTest(unittest.TestCase):
    def test_committed_script_is_what_the_emitter_makes(self):
        self.assertEqual(SCRIPT, emit_alibre.emit(SPEC)['builders/dist/alibre/build_alibre.ps1'])

    def test_every_design_is_scripted_or_has_a_reason(self):
        self.assertEqual(len(DESIGNS), 141)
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

    def test_assemblies_check_their_placements_and_parts_come_first(self):
        self.assertLess(max(SCRIPTED.index(i) for i in PARTS), min(SCRIPTED.index(i) for i in ASSEMBLIES))
        for check in ('placement check failed', 'IsAnchored', 'mate gap is not', 'flush offset is not', 'the pin axis is'):
            self.assertIn(check, SCRIPT)

    def test_script_never_attaches_to_a_running_alibre(self):
        for forbidden in ('GetActiveObject', 'Stop-Process', 'CloseMainWindow', 'taskkill', '.Quit('):
            self.assertNotIn(forbidden, SCRIPT)
        self.assertIn('AlibreX.AutomationHook', SCRIPT)
        self.assertIn('not touched', SCRIPT)

    def test_only_documents_it_made_are_closed(self):
        # one Close in the per-design finally, one in CloseDoc, which only subassembly, part-file, reopen and source-edit sessions go through
        self.assertEqual(SCRIPT.count('.Close($false)'), 2)
        self.assertEqual(SCRIPT.count('.Close('), 2)
        self.assertEqual(len(re.findall(r'^function CloseDoc\(\$s\) \{ \[void\]\$s\.Close\(\$false\) \}$', SCRIPT, re.M)), 1)
        self.assertIn('$Root.CreateEmptyAssembly', SCRIPT)
        self.assertIn('$ses = $Root.CreateEmptyPart', SCRIPT)

    def test_no_personal_data_is_written(self):
        self.assertIn("DesignProperties.Number = ''", SCRIPT)
        # the profile path, user, computer and domain names are read only by the privacy guard (ahead of the run), never written
        guard_end = SCRIPT.index('$script:RunFolder = $OutputFolder\ntry {')
        reads = [m.start() for m in re.finditer(r'\$env:(USERPROFILE|USERNAME|COMPUTERNAME|USERDOMAIN|LOGONSERVER|OneDrive)', SCRIPT)]
        self.assertTrue(reads)
        self.assertTrue(all(i < guard_end for i in reads))

    def test_coverage_mock_runs_every_design_in_order(self):
        rows = alibre_com.run([dict(d, expect={}) for d in DESIGNS.values()], alibre_com.Application(), '.')
        self.assertEqual([r['id'] for r in rows], list(DESIGNS))
        self.assertEqual([r['id'] for r in rows if r['status'] == 'ok'], SCRIPTED)

    def test_text_files_have_no_byte_order_mark(self):
        # Windows PowerShell 5.1 writes a BOM with -Encoding UTF8 and the portal's JSON reader refuses it
        self.assertNotIn('-Encoding UTF8', SCRIPT)
        self.assertIn("function WriteResults() { [IO.File]::WriteAllText($ResultsPath, (Scrub (ConvertTo-Json -InputObject @($results) -Depth 6)), $Utf8) }", SCRIPT)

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
        for part in ('function RotMat', 'function InsertM', 'function CheckPose', '$gf.CreateTransform([ref]$arr)', 'WorldTransform.Array()', 'function MatMul4'):
            self.assertIn(part, SCRIPT)
        self.assertIn("CheckPose $o $want $true 1e-6 1e-6 ('component ' + $name)", SCRIPT)
        self.assertIn('CheckPose $t.occ $t.want $t.r 1e-5 1e-6', SCRIPT)
        self.assertIn('(MM $at[0]), (MM $at[1]), (MM $at[2])', SCRIPT)
        # the rotation helper is the right-hand rule: the same numbers the answer key has
        self.assertEqual([[round(v, 6) for v in row] for row in rot([0, 0, 1], 90)], [[0, -1, 0], [1, 0, 0], [0, 0, 1]])
        self.assertEqual([[round(v, 6) for v in row] for row in rot([0, 1, 0], 90)], [[0, 0, 1], [0, 1, 0], [-1, 0, 0]])
        self.assertEqual([[round(v, 6) for v in row] for row in rot([1, 0, 0], 180)], [[1, 0, 0], [0, -1, 0], [0, 0, -1]])

    def test_every_constraint_is_checked_for_a_solver_error_and_limits_are_read_back(self):
        self.assertEqual(SCRIPT.count('.AddConstraint('), 1)
        self.assertEqual(SCRIPT.count('.AddConstraintEx('), 1)
        self.assertEqual(SCRIPT.count('if ($c.HasError)'), 2)
        for part in ('MinimumOffset.Value', 'MaximumOffset.Value', 'combined limits', 'IsSuppressed -eq $true', 'SuppressConstraints', 'IsFlexible',
                     'AddConfiguration', 'CheckStepContent', '.Delete()'):
            self.assertIn(part, SCRIPT)
        # no raw constraint call is left outside the two helpers
        self.assertIsNone(re.search(r'\$ac\.AddConstraint', SCRIPT))

    def test_a26_and_a23c_are_checked_on_the_exported_step(self):
        for i, z, no in (('A26a', 12, 10), ('A26b', 10, 12)):
            sc = [op['step_check'] for op in DESIGNS[i]['ops'] if 'step_check' in op][0]
            self.assertEqual((sc['has_z'], sc['no_z']), ([z], [no]))
            self.assertNotIn('box_max', sc)  # an assembly STEP's vertices are in part frames
        sc = [op['step_check'] for op in DESIGNS['A23c']['ops'] if 'step_check' in op][0]
        self.assertEqual((sc['has_z'], sc['no_z']), ([12], [10]))
        self.assertIn("if ($isAsm -and $state.step_check) { CheckStepContent", SCRIPT)
        # A23c edits a part of its own (a file copy would share P01a's document id), never the P01a the other recipes link
        self.assertEqual(DESIGNS['A23c']['ops'][0]['part_file']['file'], 'A23c-block')
        self.assertNotIn('private_copy', SCRIPT)

    def test_a18_limits_do_not_pair_a_face_align_with_a_turn(self):
        # an Align of two faces keeps them parallel, so it cannot sit next to a turn limit: the X and Y limits hold the block's Z axis against design planes
        kinds = [op['constraint']['type'] for op in DESIGNS['A18a']['ops'] if 'constraint' in op]
        self.assertEqual(kinds, ['mate', 'axis_offset', 'axis_offset', 'angle_limit'])

    def test_first_real_run_fixes(self):
        # constraints of A01 to A10 legitimately move parts: only A11 and up are re-checked against their insert pose
        self.assertIn("$state.final = ($d.id -match '^A(1[1-9]|2[0-6])[a-z]$')", SCRIPT)
        self.assertIn('if ($state.final) { AsmFinal $state }', SCRIPT)
        # an Angle's bounds read back empty: only offsets are read, and a slide keeps the flag unset so the bounds read back as given
        self.assertIn("$false 'TurnLimit' $false)", SCRIPT)
        self.assertIn("$false 'Slide' $true)", SCRIPT)
        self.assertIn('if ($readBack) {', SCRIPT)
        # a failure names its innermost message, HRESULT, script line and line text, and the last stage
        for part in ("'{0:X8}' -f [int]$e.HResult", 'ScriptLineNumber', 'InvocationInfo.Line', 'last stage: ', 'function Stage('):
            self.assertIn(part, SCRIPT)
        # -Only limits the run to named recipes plus the designs they place
        self.assertIn("param([string]$OutputFolder = '', [string]$Only = '', [switch]$PrivacySelfTest)", SCRIPT)
        self.assertIn('if ($wanted -and -not $wanted.ContainsKey($d.id.ToLower())) { continue }', SCRIPT)
        self.assertIn('-Only', (ROOT / 'docs' / 'alibre.md').read_text(encoding='utf-8'))

    def test_second_real_run_fixes(self):
        self.assertNotIn('AddLimitVariants', SCRIPT)
        self.assertNotIn('RestorePose', SCRIPT)
        # a mated child of a flexible instance cannot be moved by any call: A24 is not scripted, and no drag code is left
        self.assertNotIn('ApplyConstrainedTransformations', emit_alibre.RUNTIME.read_text(encoding='utf-8'))
        self.assertNotIn("Has $op 'drag'", SCRIPT)
        for i in ('A24a', 'A24b'):
            self.assertIn('ApplyTransformations(..., false) throws', DESIGNS[i]['not_scripted'])
        # the open session may not show a configuration or an edited source: STEP decides, with the vertex heights in the message
        self.assertIn('vertex heights: ', SCRIPT)
        self.assertNotIn("after the update, not", SCRIPT)
        self.assertEqual((emit_alibre.BUILDER_VERSION, emit_alibre.LAST_PUBLISHED), ('2026.11.30.2', '2026.11.30.1'))

    def test_third_real_run_fixes(self):
        # a bounded Angle between (fixed ZX, moving YZ) planes gives the turn 90 - phi: [lo, hi] is stored as [90 - hi, 90 - lo]; a wider range is not stored
        self.assertIn('(90.0 - $hi) * [math]::PI / 180.0', SCRIPT)
        self.assertIn('no rotation limit stored: an Alibre angle limit bounds at most a 180 degree span', SCRIPT)
        self.assertIn("plane = 'XZ'", SCRIPT)
        # a file edited on disk is opened fresh only with no session open; configurations are found by enumeration
        self.assertEqual(SCRIPT.count('NoOpenSessions \''), 3)
        self.assertIn('$Root.Sessions.Count', SCRIPT)
        self.assertIn('function FindConfig', SCRIPT)
        self.assertNotIn('Configurations.Item([string]', SCRIPT)

    def test_fourth_real_run_fixes(self):
        # every session is closed before a reopen
        for part in ('function CloseAllSessions', 'CloseAllSessions\n            NoOpenSessions'):
            self.assertIn(part, SCRIPT)
        self.assertEqual(SCRIPT.count('NoOpenSessions \''), 3)
        self.assertEqual(SCRIPT.count('CloseAllSessions\n'), 3)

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
        self.assertIn('$cfgName = [string]$cf.Name', SCRIPT)
        self.assertIn("if ((Has $pf 'active') -and", SCRIPT)

    def test_fifth_review_fixes(self):
        # slide: faces facing the travel direction, reversed = false, bounds = travel (+ the constant between the faces), no variants
        self.assertIn("$false 'Slide' $true)", SCRIPT)
        self.assertIn('the slide faces do not face the travel direction', SCRIPT)
        c = [op['constraint'] for op in DESIGNS['A17a']['ops'] if 'constraint' in op and 'limit' in op['constraint']][0]
        self.assertEqual((c['a']['face']['normal'], c['b']['face']['normal']), ('+Z', '+Z'))
        self.assertNotIn('face_offset', c['limit'])
        # a cone limit is logged, not a skip; a part whose own turn is invisible is still checked for its Z axis
        self.assertIn('no cone limit stored', SCRIPT)
        self.assertIn('if (-not $rScored -and $k -lt 8) { continue }', SCRIPT)
        # a row lists the subassembly and part files it places; a failed design removes only what it created
        for part in ('$script:FileDeps', 'function AddExtra', 'foreach ($cn in @($state.created))'):
            self.assertIn(part, SCRIPT)
        self.assertEqual(DESIGNS['A19c']['ops'][2]['constraint']['cone_limit'], 45)

    def test_slide_bounds_follow_the_align_offset_convention(self):
        # stored offset = second proxy's face - first proxy's face along the common normal; bounds = offset0 + s * (limit - travel at the pose),
        # s = +1 when the moving part is the second proxy, -1 when it is the first (mirrors the PowerShell, which the assertions below pin)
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
        for part in ('$sgn * ((MM $c.limit.min) - (MM $tk))', '$off0 = Dot3 (Sub3 $pb[0] $pa[0]) $pa[1]', "[string]$c.limit.moving -eq 'b'", "$false 'Slide' $true)"):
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
        self.assertIn("$OutputFolder = Join-Path (Join-Path $pub 'FixtureOut')", SCRIPT)
        self.assertNotIn("'FixtureBuilder')", SCRIPT)
        self.assertLess(SCRIPT.index('$why = PrivatePathReason $OutputFolder'), SCRIPT.index('New-Item -ItemType Directory -Path $OutputFolder'))
        for reason in ('it is inside your user profile', "it is inside a user's folder", 'it is in a OneDrive folder', 'it contains your user name'):
            self.assertIn(reason, SCRIPT)
        # every saved file is scanned once its documents are closed (Alibre holds a saved file open); an unreadable file is a hit
        scan = SCRIPT.index('$hit = ScanHit $fp')
        self.assertLess(SCRIPT.index("if ($ses) { try { $ses.Close($false) } catch { } }"), scan)
        self.assertLess(scan, SCRIPT.index("if ($row.status -eq 'failed') {", scan))
        self.assertIn("catch { $e = $_.Exception; while ($e.InnerException) { $e = $e.InnerException }; return ('something that could not be read (", SCRIPT)
        self.assertIn('FileShare.ReadWrite | FileShare.Delete', SCRIPT)
        for piece in ('CfbStreams(f)', '(enc >= 4 ? Encoding.BigEndianUnicode : Encoding.Unicode).GetString(b, a, (b.Length - a) & ~1)', '.Replace("\\r", "").Replace("\\n", "")', 'static bool Plausible(byte[] d, int s)'):
            self.assertIn(piece, SCRIPT)
        # a failed design's files are purged (delete retried with read-only cleared, else emptied), never left readable
        self.assertNotIn('Remove-Item -ErrorAction SilentlyContinue', SCRIPT)
        self.assertIn('$fs.SetLength(0)', SCRIPT)
        # the whole run folder is swept twice (after results.json, and after the last log line); a file that stays means no zip
        self.assertEqual(SCRIPT.count('SweepFolder $OutputFolder $results'), 2)
        self.assertLess(SCRIPT.index('$last = SweepFolder $OutputFolder $results'), SCRIPT.index('$za = [IO.Compression.ZipFile]::Open'))
        self.assertIn('No zip was made; delete the output folder, do not send it.', SCRIPT)
        # everything printed or logged is scrubbed, and an uncaught error is printed scrubbed by the script's trap
        self.assertIn("(Scrub ([string]$m)); [IO.File]::AppendAllText($Log", SCRIPT)
        self.assertLess(SCRIPT.index('function Scrub('), SCRIPT.index('trap {'))
        self.assertLess(SCRIPT.index('trap {'), SCRIPT.index("Add-Type -TypeDefinition @'"))
        self.assertIn("$msg = Scrub ('The Alibre Fixture Builder stopped: '", SCRIPT)
        # the self-test plants every case (run on a real PC: -PrivacySelfTest)
        for case in ('removes an unlisted leftover file', "removes a file naming a user's 8.3 folder and fails its row",
                     'removes a file with the user name inside a path component', 'removes a file it cannot read (a scan error fails closed)',
                     'removes a read-only file', 'refuses the user name inside a component', "refuses any user's folder, 8.3 name",
                     'scrubs the profile at a sentence end', 'self-test of the console error path'):
            self.assertIn(case, SCRIPT)

    def test_scrub_pattern_replaces_any_users_folder_but_public(self):
        def lit(name):   # a PowerShell variable assigned from single-quoted literals and $PathTail
            rhs = re.search(r"^\$%s = (.+)$" % name, SCRIPT, re.M).group(1)
            parts = re.findall(r"'((?:[^']|'')*)'|\$(PathTail)", rhs)
            return ''.join(q.replace("''", "'") if q or not v else tail for q, v in parts)
        tail = re.search(r"^\$PathTail = '((?:[^']|'')*)'$", SCRIPT, re.M).group(1).replace("''", "'")
        users, onedrive, unc = (re.compile(lit(n)) for n in ('UsersDirPattern', 'OneDrivePattern', 'UncPattern'))

        def scrub(t):   # the order of Scrub, without the machine's own folders and words
            t = unc.sub('<network path>', t)
            t = users.sub('<private path>', t)
            return onedrive.sub('<private path>', t)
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
        self.assertIn('p.Add(w.Length >= 4 ? new Regex("(?<![a-z0-9])" + e + "(?![a-z0-9])")', SCRIPT)
        self.assertEqual(scrub(r'saved D:\OneDrive - Acme\x'), 'saved <private path>')
        self.assertEqual(scrub('see https://example.org/a'), 'see https://example.org/a')
        for keep in (r'C:\Users\Public\FixtureOut\a', r'C:\Users\Default\AppData', r'C:\Users\All Users\x', '/Users/Shared/y', r'C:\Users\Public'):
            self.assertEqual(scrub(keep), keep)
        # the machine's own private folders: profile, Documents, Desktop and every OneDrive; private words: user, profile
        # folder, computer, domain and logon server names
        for piece in ("$env:OneDrive, $env:OneDriveCommercial, $env:OneDriveConsumer, [Environment]::GetFolderPath('MyDocuments')",
                      "@($PrivUser, $profLeaf, $env:COMPUTERNAME, $env:USERDOMAIN, ([string]$env:LOGONSERVER).TrimStart('\\'))",
                      '[FixturePrivacy]::SetNeedles([string[]]$PrivRoots, [string[]]$PrivWords)', 'public static string CheckName(string s)'):
            self.assertIn(piece, SCRIPT)
        # a crash or Ctrl+C still sweeps: the trap and a finally around everything after the run folder is made
        self.assertIn('    CrashSweep\n    exit 1\n}', SCRIPT)
        self.assertTrue(SCRIPT.rstrip().endswith('} finally { CrashSweep }'))
        self.assertIn('Delete this folder, do not send it', SCRIPT)
        self.assertLess(SCRIPT.index('$script:RunFolder = $OutputFolder\ntry {'), SCRIPT.index('$Log = Join-Path $OutputFolder'))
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
        self.assertEqual(SCRIPT.count('NeutralStepHeader (Join-Path $OutputFolder'), 2)
        self.assertIn("(Alibre writes the output folder into every file it saves)", SCRIPT)
        self.assertTrue(all(ord(c) < 128 for c in SCRIPT))
        for case in ("removes another user's non-Latin folder in UTF-8", "removes another user's non-Latin folder in UTF-16 at an odd offset",
                     'removes a file whose compressed stream is too large to check (a cap is a hit)', 'removes a compound file that cannot be read whole',
                     'rewrites the STEP FILE_NAME to the bare name, author and organization empty', 'refuses a custom folder outside FixtureOut'):
            self.assertIn(case, SCRIPT)
        # a private word counts only when long and uncommon enough
        self.assertIn("function PrivWordOk([string]$w) { return ($w.Length -ge 3 -and $PrivCommon -notcontains $w.ToLowerInvariant()) }", SCRIPT)

    def test_no_bare_identifier_is_used_as_an_index(self):
        # PowerShell would read $r[j] as a type-less command, not the variable: every index is a number, a $variable or an expression
        code = code_only(SCRIPT)
        self.assertEqual(re.findall(r'\$\w+\[[A-Za-z_]\w*\]', code), [])
        self.assertEqual(re.findall(r'\[[A-Za-z_]\w*\+', code.replace('[ref]', '').replace('[void]', '')), [])

    def test_script_is_balanced(self):
        # no PowerShell here: at least every bracket opens and closes outside strings and comments
        src, stack, i, n = SCRIPT, [], 0, len(SCRIPT)
        pairs = {')': '(', ']': '[', '}': '{'}
        while i < n:
            c = src[i]
            if src.startswith("@'", i) or src.startswith('@"', i):
                i = src.index(src[i + 1] + '@', i + 2) + 2
                continue
            if c == '#':
                i = src.find('\n', i) if src.find('\n', i) >= 0 else n
                continue
            if c == "'":
                i += 1
                while i < n:
                    if src[i] == "'":
                        if src[i + 1:i + 2] == "'":
                            i += 2
                            continue
                        break
                    i += 1
                i += 1
                continue
            if c == '"':
                i += 1
                while i < n and src[i] != '"':
                    i += 2 if src[i] == '`' else 1
                i += 1
                continue
            if c in '([{':
                stack.append(c)
            elif c in ')]}':
                self.assertTrue(stack and stack[-1] == pairs[c], 'unbalanced ' + c + ' near character %d' % i)
                stack.pop()
            i += 1
        self.assertEqual(stack, [])

    def test_version_rules(self):
        emit_alibre.check_version_date()
        with self.assertRaises(ValueError):
            emit_alibre.check_version_date('2999.01.01.1')


class AlibreConstraintFixtureTest(unittest.TestCase):
    """M01 to M05: small assemblies of one constraint each, so a reader of the saved file sees that constraint alone."""

    def constraints(self, i):
        return [op['constraint'] for op in MATES[i]['ops'] if 'constraint' in op]

    def test_ids_order_and_scripting(self):
        self.assertEqual(list(MATES), ['M01a', 'M02a', 'M02b', 'M03a', 'M03b', 'M04a', 'M04b', 'M05a', 'M05b'])
        self.assertFalse(set(MATES) & set(DESIGNS))
        self.assertEqual([i for i, d in MATES.items() if 'not_scripted' in d], ['M05b'])
        # the booklet's own list is untouched: the fixtures are built after every booklet design
        self.assertEqual(len(DESIGNS), 141)
        self.assertEqual(emit_alibre.design_ids(SPEC), list(DESIGNS))
        self.assertEqual([d['id'] for d in emit_alibre.all_designs(SPEC)], list(DESIGNS) + list(MATES) + list(SELECTION))
        self.assertEqual(re.findall(r'"id":"(M\d\d[a-z])"', SCRIPT), list(MATES))

    def test_each_recipe_carries_the_constraint_it_names(self):
        kinds = {i: [c['type'] for c in self.constraints(i)] for i in MATES if 'not_scripted' not in MATES[i]}
        self.assertEqual(kinds, {'M01a': ['mate'], 'M02a': ['axis_align'], 'M02b': ['insert'], 'M03a': ['mate'], 'M03b': ['mate'],
                                 'M04a': ['angle'], 'M04b': ['angle'], 'M05a': ['mate']})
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
                    self.assertIn(op['insert']['recipe'], DESIGNS, i)
                    self.assertNotIn('not_scripted', DESIGNS[op['insert']['recipe']], i)

    def test_m05_second_configuration_and_the_api_limit(self):
        ops = [op for op in MATES['M05a']['ops'] if 'configuration' in op]
        self.assertEqual([op['configuration'] for op in ops], [{'name': 'Alt', 'active': 'master'}])
        self.assertTrue(any('reopen' in op for op in MATES['M05a']['ops']))
        why = MATES['M05b']['not_scripted']
        self.assertIn('one flag for the occurrence', why)
        self.assertIn('cannot be made through the API', why)
        for part in ('AddConfiguration', "Has $op 'configuration'", 'is suppressed in the first configuration too', 'configurations after the reopen'):
            self.assertIn(part, SCRIPT)

    def test_axis_align_reads_the_two_design_axes_back(self):
        self.assertIn("' design axes are not one line'", SCRIPT)
        self.assertIn('$wa = WorldM $oa; $wb = WorldM $ob', SCRIPT)

    def test_mock_plan_uses_known_members_the_script_calls(self):
        for i, d in MATES.items():
            if 'not_scripted' in d:
                continue
            plan = alibre_com.plan(d)
            for call in plan:
                self.assertIn(call, alibre_com.SIGNATURES, i)
                self.assertIn('.' + call + '(', SCRIPT, i)
        self.assertEqual(alibre_com.plan(MATES['M01a']), ['CreateEmptyAssembly', 'CreateTranslationTransformByXYZ', 'Occurrences.Add',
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
        self.assertEqual(len(DESIGNS), 141)   # the booklet's own list is untouched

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
        for expected in ("'+Z' { return @($p[0], $p[1]) }", "'-Z' { return @(-$p[0], $p[1]) }", "'+X' { return @(-$p[2], $p[1]) }", "'-X' { return @($p[2], $p[1]) }",
                         "'+Y' { return @($p[0], -$p[2]) }", "'-Y' { return @($p[0], $p[2]) }", '$rev = ($op.direction -eq \'-\')', 'AddExtrudedCutout($sketch'):
            self.assertIn(expected, SCRIPT)
        self.assertIn("recipe records ' + $want.Count + ' selections", SCRIPT)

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
        self.assertIn('$row.selections = @($state.selections)', SCRIPT)


if __name__ == '__main__':
    unittest.main()
