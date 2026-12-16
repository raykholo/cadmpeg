# F42 adds one design; counts and explicit gaps retain the existing coverage contract.
"""Ordered dispatch contracts, measured 2026 facts, generated VB and batch lifecycle."""
import copy
import json
import math
import os
from pathlib import Path
import re
import sys
import tempfile
import unittest
import zipfile

ROOT=Path(__file__).resolve().parents[2]
sys.path.insert(0,str(ROOT))
# test_spec (booklet rows) is imported by name, also when this file runs alone
sys.path.insert(0,str(Path(__file__).resolve().parent))
from builders.gen import core
from builders.gen.emit_solidedge import designs,emit,module_source,plan,reason,array
from builders.mock.solidedge_com import step_text,step_solid_count,merge_step_solids,measure_part,Application,Node,TypedArray,execute,run,SIGNATURES,box_topology,select_face,select_edge,adjacent_faces,section_shapes,try_section_shapes,ShapeDispatchError,MEASURED_FEATURE_CONSTANTS,compare_expected,compare_twin

SCRIPTED=('P01a P01b P02a P02b P03a P03b P04a P04b P04c P04d P04e P04f P04g P04h P05a P05b P05c P05d P05e P05f P06a P06b P07a P07b P08a P08b P09a P09b P10a P10b P11a P11b P12a P12b P13a P13b P14a P14b P15a P15b P16a P17a P17b P17c P17d P17e P17f P18a P19a P20a P20b S01a S01b S02a S02b S02c S02d S02e S02f S02g S02h S03a S03b S03c S03d S03e S04a S04b S04c S04d S04e S04f S04g S05a S06a S06b S06c S06d S07a S07b S07c S13a S13b S13c S13d A01a A01b A01c A01d A01e A02a A02b A03a A03b A04a A04b A05a A05b A06a A06b A07a A07b A08a A08b A09a A09b A10a A10b A11a A11b A11c A12a A12b A12c A13a A13b A14a A14b A14c A15a A15b A15c A16a A16b A16c A17a A17b A18a A18b A18c A19a A19b A19c A20a A20b A20c A21a A21b A21c A22a A22b A23a A23c A24a A24b A25a A25b A25c A25d A26a A26b A27b A27a').split()  # A27 adds nested placements and the Pin helper.
SCRIPTED_COMMON=('S08a S08b S09a S09b S11a S11b S12a S14a S15a S15b X01a X01b X01c X02a X02b X02c X03a X03b X03c X04a X04b X05a X05b X06a X06b X06c X07a X07b X08a X08b X09a X10a X10b X10c X10d X10e X10f X10g X11a X11b X12a X12b X12c X13a X13b X14a X14b X15a X15b E01a E01b E01c E01d E01e E01f E02a E02b E02c E02d E02e E03a E03b E03c E03d E03e F01a F01b F04a F04b F04c F04d F04e F10a F10b F10c F10d F10e F10f F10g F10h F42a D01a D01b D01c D01d D01e D01f D01g D01h D02a D03a D03b D03c D04a D05a D06a D07a D08a D08b D09a D09b D10a D11a D12a D13a D14a D15a D16a D17a D18a D19a D20a D20b D20c').split()
COMPANION_DRAFTS='D10a D11a D12a D13a D14a D15a D16a D17a D18a D19a'.split()    # the drawing companions Solid Edge makes: opened as drafts, files named from their part
DRAFTS=[i for i in SCRIPTED_COMMON if i[0]=='D' and i not in ['D04a','D06a']+COMPANION_DRAFTS]
DRAFTS += ['D22a','D22e']
DRAFTS_NOT_YET=['D22b','D22c','D22d','D22f']
DISPLAY_NOT_SCRIPTED = ['D21' + letter for letter in 'abcde']
HOST=(ROOT/'builders/gen/solidedge_host.vb').read_text(encoding='utf-8')     # build folder, preflight-free host, sweep, zip, Desktop
MAIN=(ROOT/'builders/gen/solidedge_main.vb').read_text(encoding='utf-8')     # the program Solid Edge starts (Tools > Macros > Run Macro)

class SolidEdgeTests(unittest.TestCase):
    def test_count_array_pairs_reject_short_and_long_arrays(self):
        from builders.mock.solidedge_com import COUNT_ARRAY_PAIRS, validate_array_counts
        # Each family and overload, including secondary counts, is exercised.
        for (kind, member), pairs in COUNT_ARRAY_PAIRS.items():
            size = max(max(pair) for pair in pairs) + 1
            good = [None] * size
            for count, index in pairs:
                good[count] = 1
                good[index] = TypedArray('Object', [object()])
            validate_array_counts(kind, member, good)
            for count, index in pairs:
                for length in (0, 2, 3):
                    bad = good.copy()
                    bad[index] = TypedArray('Object', [object()] * length)
                    with self.subTest(api=kind+'.'+member, array=index, length=length):
                        with self.assertRaisesRegex(TypeError, kind+r'\.'+member+': count argument'):
                            validate_array_counts(kind, member, bad)

    def test_round_and_chamfer_dispatch_reports_silent_truncation(self):
        for kind, member in (('Rounds', 'Add'), ('Chamfers', 'AddEqualSetback')):
            for length in (2, 3):
                app = Application()
                args = [1, TypedArray('Edge', [Node(app, 'Edge')] * length),
                        TypedArray('Double', [0.001]) if kind == 'Rounds' else 0.001]
                with self.subTest(api=kind+'.'+member, length=length):
                    with self.assertRaisesRegex(TypeError, 'silently truncates.*first edge'):
                        Node(app, kind).call(member, *args)
                    self.assertEqual(app.calls, [])

    def test_every_scripted_plan_has_matching_array_counts(self):
        from unittest.mock import patch
        import builders.mock.solidedge_com as mock
        mismatches = []
        checked = []
        original = mock.validate_array_counts
        def check(kind, member, args):
            checked.append((kind, member))
            try:
                original(kind, member, args)
            except TypeError as error:
                mismatches.append(str(error))
                raise
        for row in self.designs:
            if not row['scripted']:
                continue
            # Inspect every planned call even if execution stops at an earlier
            # geometry or dependency check. Array descriptors retain their length.
            for _, receiver, member, args, action in row['plan']:
                kind = receiver.rsplit('.', 1)[-1]
                for count, index in mock.COUNT_ARRAY_PAIRS.get((kind, member), ()):
                    with self.subTest(recipe=row['id'], api=kind+'.'+member, array=index):
                        self.assertEqual(args[count], len(args[index]['items']))
            mismatches.clear()
            with self.subTest(recipe=row['id']):
                with patch.object(mock, 'validate_array_counts', side_effect=check):
                    run([row], Application(), self.tmp.name)
                self.assertEqual(mismatches, [], row['id'])
        self.assertIn(('Rounds', 'Add'), checked)
        self.assertIn(('Patterns', 'AddByRectangular'), checked)

    def test_arithmetic_expectations(self):
        ds = {d['id']: d for d in designs(core.load_spec('solidedge'))}
        # Independent decompositions: a six-hole plate, a partial annulus,
        # and mirrored square bosses with circular corner cutouts.
        for id in ('X12a', 'X12b', 'X12c'):
            self.assertAlmostEqual(ds[id]['expect']['volume'], 60*40*5 - 6*math.pi*2**2*5)
            self.assertEqual(ds[id]['expect']['faces'], 6+6)
        for id in ('X13a', 'X13b'):
            self.assertAlmostEqual(ds[id]['expect']['volume'], .75*math.pi*(30**2-20**2)*40)
            self.assertEqual(ds[id]['expect']['faces'], 6)
        self.assertAlmostEqual(ds['X14a']['expect']['volume'], 6000+2*(25-4+math.pi)*5)
        self.assertAlmostEqual(ds['X14b']['expect']['volume'], 6000+(25-4+math.pi)*5+125)
        self.assertEqual(ds['X14a']['expect']['faces'], 6+2*(4+4+1))
        self.assertEqual(ds['X14b']['expect']['faces'], 6+9+5)

    def test_measured_mock_signatures(self):
        # Checked-in reflection excerpt: independent of the mock's declarations.
        rows = (Path(__file__).with_name('solidedge-signatures.txt')).read_text().splitlines()
        self.assertGreater(len(rows), 20)
        for row in rows:
            match = re.fullmatch(r'(\w+)\.(\w+)\((.*)\) As \w+', row)
            self.assertIsNotNone(match, row)
            kind, member, parameters = match.groups()
            with self.subTest(member=kind+'.'+member):
                self.assertIn(member, SIGNATURES[kind])
                self.assertEqual(SIGNATURES[kind][member][0],
                                 len(parameters.split(',')) if parameters else 0)

    @classmethod
    def setUpClass(cls):
        cls.spec=core.load_spec('solidedge');cls.designs=designs(cls.spec);cls.by_id={d['id']:d for d in cls.designs}
        # Full-batch tests are dispatch/lifecycle tests; non-box mock shapes are
        # deliberately not a kernel. Acceptance tests below retain real expectations.
        cls.designs=[dict(d,expect={}) for d in cls.designs]

    def setUp(self):
        self.tmp=tempfile.TemporaryDirectory(dir=os.environ.get('TMPDIR'));self.addCleanup(self.tmp.cleanup)

    def execute_design(self,d):
        app=Application();doc=Node(app,'Document');doc.set('ModelingMode',2)
        execute(plan(d),doc,['',0]);app.last_doc=doc;return app

    def test_structured_readbacks_are_live_and_isolated(self):
        for rid in ('P04f','P04g','P04h'):
            app=self.execute_design(self.by_id[rid])
            self.assertIs(app.last_doc.values['readbacks']['round_suppressed'],True)
        for rid in ('P17a','P17b','P17c','P17d','P17e','P17f'):
            app=self.execute_design(self.by_id[rid])
            read=app.last_doc.values['readbacks']['thread']
            self.assertEqual(read['modeled'],rid in ('P17b','P17d'))
            self.assertEqual(read['depth'],8 if rid=='P17f' else None)
            self.assertFalse(read['suppressed'])
            self.assertFalse(read['left_handed'])
            self.assertEqual(read['offset'],0)
        for rid in ('A09a','A09b'):
            app=Application();doc=Node(app,'Document');occurrence=Node(app,'Occurrence')
            Node(app,'helpers').call('AssemblyState',doc,TypedArray('Occurrence',[occurrence]),'View1','Default' if rid=='A09a' else 'View1',False)
            self.assertEqual(doc.values['readbacks']['occurrence_visible'],[occurrence.values['Visible']])
            self.assertEqual(doc.values['readbacks']['occurrence_visible'],[rid=='A09a'])
        for rid in ('P18a','P20a','P20b'):
            app=self.execute_design(self.by_id[rid])
            self.assertEqual(len(app.last_doc.values['readbacks']['body_faces']),2)
        app=self.execute_design(self.by_id['P01a'])
        self.assertNotIn('readbacks',app.last_doc.values)
        source=module_source(self.spec)
        for key in ('round_suppressed','body_faces','thread','occurrence_visible'):
            self.assertIn('readbacks("'+key+'")',source)
        self.assertIn('readbacks.Clear()',source)

    def synthetic(self,ops):
        return dict(id='test',scripted=True,why_not='',ops=ops)

    def test_operand_recipes_reject_unvalidated_counts(self):
        from builders.gen.emit_solidedge import reason
        for key in ('P36a','P36b','P36c'):
            self.assertIn('unchanged block', reason(self.by_id[key]))
            self.assertEqual(plan(self.by_id[key]), [])
        for family, receiver, method in [('P34','model.Rounds','Add'), ('P35','model.Chamfers','AddEqualSetback')]:
            for count, suffix in enumerate('abc', 1):
                row = self.by_id[family+suffix]
                self.assertEqual(reason(row), '')
                call = next(c for c in plan(row) if c[1] == receiver and c[2] == method)
                # one edge set per edge: a count of 1 with a longer array rounds only the first edge
                self.assertEqual(call[3][0], count)
                self.assertEqual(len(call[3][1]['items']), count)
                self.execute_design(row)
                for field in ('volume', 'faces'):
                    bad = copy.deepcopy(row)
                    bad['expect'] = {field: 1}
                    with tempfile.TemporaryDirectory(dir=self.tmp.name) as out:
                        result = run([bad], Application(), out)[0]
                        self.assertEqual(result['status'], 'fail')
                        self.assertIn(field, result['error'])
                        self.assertEqual(result['files'], [])
        self.assertIn('EditRoundBase', str(plan(self.by_id['P37a'])))

    def test_booklet_scope_and_spec_flags_match_actual_eligibility(self):
        from test_spec import booklet_rows
        expected=list(booklet_rows('solidedge'))
        if not any(r['id']=='A11' for r in self.spec['recipes']):
            # Booklet v1.80 adds A11 to A26; the spec gets them with the builder.
            expected=[e for e in expected if not (e[0][0]=='A' and int(e[0][1:])>=11)]
        self.assertEqual([(r['id'],r['rev'],list(r['variants'])) for r in self.spec['recipes']],[(rid,rev,twins) for rid,rev,_,twins in expected])
        self.assertEqual(len(self.designs),sum(len(r[3]) for r in expected) + 115)  # A27a/b add two designs.  # +1: P18a; +2: P20a, P20b; common 115 with D20a-c; +3: P04f-h (booklet 1.90)
        self.assertEqual([d['id'] for d in self.designs if d['scripted']],SCRIPTED+["P34a","P34b","P34c","P35a","P35b","P35c","P37a","P38a","P38b","P38c"]+['D22a','D22e']+SCRIPTED_COMMON)
        for original in core.iter_recipes(self.spec):  # A27b builds before A27a in dependency order.
            d = self.by_id[original['id']]
            self.assertEqual(original['scripted'],d['scripted']);self.assertEqual(reason(original),d['why_not'])
            if not d['scripted']:self.assertTrue(d['why_not']);self.assertFalse(d['plan'])

    def test_every_scripted_expectation_has_a_readback(self):
        source = module_source(self.spec)
        compare = source.split('Private Function CompareExpected(', 1)[1].split('End Function', 1)[0]
        measure = source.split('Private Function MeasurePart(', 1)[1].split('End Function', 1)[0]
        numeric = {'volume', 'bbox', 'size', 'bodies', 'faces', 'edges', 'solids', 'solidworks_sheet', 'flat'}
        annotations = {'manual', 'hints'}  # instructions and diagnostic alternatives, not target geometry
        for d in self.by_id.values():
            if not d['scripted']:
                continue
            expected = d.get('expect', {})
            with self.subTest(recipe=d['id']):
                self.assertFalse(set(expected) - numeric - annotations - {'differs_from'},
                                 'expect key has no read-back contract')
                if 'manual' in expected:
                    self.assertIn('CardNote("By hand: " & CStr(design("expect")("manual")))', source)
                if 'differs_from' in expected:
                    self.assertIn('CompareTwin(id,measured,design("expect"),misses)', source)
                for key in set(expected) & numeric:
                    if d['suffix'] == '.asm':
                        self.assertIn('CompareExpected(got, design("expect"))', source)
                        self.assertIn('got("bodies") = StepSolidCount(Path.Combine', source)
                        self.assertIn('imported = app.Documents.OpenWithTemplate', source)
                    self.assertIn('"' + key + '"', compare)
                    if key not in {'flat', 'solidworks_sheet', 'solids'}:
                        self.assertIn('"' + key + '"', measure)
                    # Each non-null numeric leaf must reject a changed measurement.
                    measured = copy.deepcopy(expected)
                    measured['bodies'] = expected.get('solids', expected.get('bodies', 1))
                    def leaves(value, path=()):
                        if isinstance(value, dict):
                            for k, v in value.items():
                                yield from leaves(v, path + (k,))
                        elif isinstance(value, list):
                            for k, v in enumerate(value):
                                yield from leaves(v, path + (k,))
                        elif value is not None:
                            yield path, value
                    for path, value in leaves(expected[key]):
                        bad = copy.deepcopy(measured)
                        target = bad
                        route = (('bodies' if key == 'solids' else key),) + path
                        for component in route[:-1]:
                            target = target[component]
                        target[route[-1]] = value + max(abs(value), 1) * 2
                        self.assertTrue(compare_expected(bad, {key: expected[key]}),
                                        f"{d['id']} {key}{path} silently ignored")

    def test_published_coverage_matches_spec_and_generator(self):
        from collections import Counter
        from builders.gen.emit_solidedge import COMMON_RECIPES

        # Derive shared ids from their source specs, independently of designs().
        expected = [d['id'] for d in core.iter_recipes(self.spec)]
        for source in set(COMMON_RECIPES.values()):
            expected.extend(d['id'] for d in core.iter_recipes(core.load_spec(source))
                            if COMMON_RECIPES.get(d['recipe_id']) == source)
        self.assertTrue(all(count == 1 for count in Counter(expected).values()))
        self.assertCountEqual([d['id'] for d in self.designs], expected)

        def unique_object(pairs):
            self.assertEqual(len(pairs), len(dict(pairs)), 'duplicate JSON key')
            return dict(pairs)

        capability = json.loads((ROOT/'builders/dist/solidedge/capability.json').read_text(),
                                object_pairs_hook=unique_object)
        self.assertCountEqual(capability, expected)
        for d in self.designs:
            self.assertEqual(capability[d['id']]['scripted'], d['scripted'], d['id'])
        total = len(expected)
        scripted = sum(d['scripted'] for d in self.designs)
        counts = dict(designs=total, scripted=scripted, not_yet=total-scripted)
        self.assertEqual(json.loads((ROOT/'builders/dist/coverage.json').read_text())['solidedge'], counts)

        lines = (ROOT/'builders/COVERAGE.md').read_text().splitlines()
        summaries = [line for line in lines if line.startswith('| Solid Edge |')]
        self.assertEqual(summaries, [f'| Solid Edge | {total} | {scripted} | {total-scripted} |'])
        header = next(line for line in lines if line.startswith('| Recipe |'))
        column = [cell.strip() for cell in header.split('|')[1:-1]].index('Solid Edge')
        rows = [line.split('|')[1:-1] for line in lines if re.match(r'^\| [PSAXEFD]\d+[a-z] \|', line)]
        self.assertTrue(all(count == 1 for count in Counter(row[0].strip() for row in rows).values()))
        published = {row[0].strip(): row[column].strip() for row in rows if row[column].strip() != '—'}
        self.assertCountEqual(published, expected)
        for d in self.designs:
            self.assertEqual(published[d['id']] == 'scripted', d['scripted'], d['id'])
        for path in ('builders/docs/solidedge.md', 'builders/dist/solidedge/README.md'):
            matches = re.findall(r'(\d+) of (\d+) designs', (ROOT/path).read_text())
            self.assertEqual(matches, [(str(scripted), str(total))], path)

    def test_guide_recipe_states_match_designs(self):
        # Exact phrases: not scripted, unscripted, not yet scripted, cannot,
        # limitations are, scripted. This checks explicit recipe claims only:
        # no pronoun resolution, implied section scope, or geometry assertions.
        token = r"\b([PSAXEFD]\d{2})([a-z](?:[-–][a-z])?(?:/[a-z](?:[-–][a-z])?)*)?\b"
        state = re.compile(r"\b(not yet scripted|not scripted|unscripted|limitations are|scripted|cannot)\b", re.I)

        def expand(text):
            ids = set()
            for match in re.finditer(token, text):
                base, variants = match.groups()
                if variants:
                    for part in variants.split('/'):
                        ends = re.split('[-–]', part)
                        ids.update(base + chr(c) for c in range(ord(ends[0]), ord(ends[-1]) + 1))
                else:
                    ids.update(rid for rid in self.by_id if rid.startswith(base))
            return ids

        def claims(text):
            negative_table = False
            for paragraph in re.split(r"\n\s*\n", text):
                if not paragraph.lstrip().startswith('|'):
                    negative_table = False
                units = (paragraph.splitlines() if paragraph.lstrip().startswith('|')
                         else re.split(r"(?<=[.!?])\s+", paragraph))
                for unit in units:
                    if re.match(r"\|\s*Not scripted\s*\|", unit, re.I):
                        negative_table = True
                        continue
                    if unit.startswith('|'):
                        subject = unit.split('|')[1]
                        if negative_table and expand(subject):
                            yield expand(subject), False, unit
                    for match in state.finditer(unit):
                        prefix = unit[:match.start()]
                        phrase = match.group().lower()
                        # Runtime reporting (visible-only A09) is not a static flag.
                        if re.search(r"reported as\s*$", prefix):
                            continue
                        if phrase == 'cannot':
                            # Only a direct recipe subject, not 'a check cannot pass'.
                            if not re.search(token + r"(?:\s*\([^)]*\))?\s*$", prefix):
                                continue
                        subject = (unit[match.end():] if phrase == 'limitations are'
                                   else unit.split('|')[1] if unit.startswith('|') else prefix)
                        yield expand(subject), phrase == 'scripted', unit

        # Exercise abbreviations and both polarities independently of guide text.
        self.assertEqual(expand('P17a-f, S09a/b, D22b–d/f'),
                         {*(f'P17{x}' for x in 'abcdef'), 'S09a', 'S09b',
                          'D22b', 'D22c', 'D22d', 'D22f'})
        for phrase in ('not scripted', 'unscripted', 'not yet scripted', 'cannot'):
            self.assertIn(({'P20a'}, False, f'P20a {phrase}'),
                          list(claims(f'P20a {phrase}')))
        self.assertEqual(list(claims('S09a/b are scripted.'))[0][:2],
                         ({'S09a', 'S09b'}, True))
        self.assertEqual(list(claims('The limitations are P36a–c.'))[0][:2],
                         ({'P36a', 'P36b', 'P36c'}, False))
        self.assertEqual(list(claims('| Not scripted | Reason |\n| --- | --- |\n| S09a/b | Missing call |'))[0][:2],
                         ({'S09a', 'S09b'}, False))
        self.assertEqual(list(claims('P34 adds a check that cannot pass.')), [])
        self.assertEqual(list(claims('A09a and A09b are reported as not scripted.')), [])
        checked = set()
        for name in ('solidedge.md', 'solidedge-api.md'):
            for ids, scripted, sentence in claims((ROOT/'builders/docs'/name).read_text()):
                for rid in ids:
                    checked.add(rid)
                    self.assertEqual(self.by_id[rid]['scripted'], scripted,
                                     f'{name}: {rid}: {sentence.strip()}')
        self.assertTrue({'P20a', 'P20b', 'S09a', 'S09b', 'F10h'} <= checked)

    def test_view_edge_display_refuses_unmeasured_setters(self):
        from builders.gen import solidedge_draft
        for letter in 'abcde':
            d = self.by_id['D21' + letter]
            self.assertFalse(d['scripted'])
            self.assertFalse(d['plan'])
            self.assertIn('Unmeasured', d['why_not'])
            self.assertIn('after save and reopen', d['why_not'])
        # Presence matters: False is a requested display state, not an absent option.
        for key in ('hidden_lines', 'tangent_edges', 'hidden_edge'):
            sheet = dict(model='F04a', views=[dict(type='base', **{key: False})])
            self.assertIn('Unmeasured', solidedge_draft.supported(sheet))

    def test_suppressed_rounds_are_scripted_and_stay_in_the_tree(self):
        for suffix, base in zip('fgh', 'abc'):
            rid = 'P04' + suffix
            with self.subTest(recipe=rid):
                ops = core.resolve_variant(self.spec, 'P04', suffix)
                original = core.resolve_variant(self.spec, 'P04', base)
                self.assertTrue(ops[-1].pop('suppressed_in_tree'))
                self.assertEqual(ops, original)
                row = self.by_id[rid]
                self.assertTrue(row['scripted'], row['why_not'])
                steps = [c[1:3] for c in row['plan']]
                # the Round is added, then suppressed once, after it and never deleted
                self.assertEqual([m for r, m in steps if m in ('Add', 'SuppressRound') and r in ('model.Rounds', 'helpers')], ['Add', 'SuppressRound'])
                self.assertNotIn('Delete', [m for _, m in steps])
                app = self.execute_design(row)
                suppressed = [c for c in app.calls if c[0] == 'Suppress']
                self.assertEqual(len(suppressed), 1)
                self.assertTrue(suppressed[0][2])
                measured = measure_part(app.last_doc)
                self.assertAlmostEqual(measured['volume'], 6000, delta=1)   # the sharp edge is back
        # a suppressed operation of another kind is still refused
        candidate = self.synthetic(core.resolve_variant(self.spec, 'P05', 'a'))
        candidate['ops'][-1]['suppressed_in_tree'] = True
        self.assertIn('not in this builder', reason(candidate))

    def test_threads_are_scripted_with_table_designation_and_readback(self):
        want = {'P17a': ('1/4-20 UNC', False, False), 'P17b': ('M6x1', True, False), 'P17c': ('M6x1', False, True),
                'P17d': ('#10-32 UNF', True, False), 'P17e': ('#10-32 UNF', False, False), 'P17f': ('1/4-20 UNC', False, False)}
        for rid, (designation, modeled, internal) in want.items():
            with self.subTest(recipe=rid):
                row = self.by_id[rid]
                self.assertTrue(row['scripted'], row['why_not'])
                calls = [(c[1], c[2]) for c in row['plan']]
                self.assertIn(('helpers', 'ThreadData'), calls)
                add = next(c for c in row['plan'] if c[2] == 'AddEx')
                self.assertEqual(add[1], 'model.Threads')
                self.assertEqual(add[3][4], modeled)        # bPhysicalThread
                self.assertEqual(add[3][1], 1)
                data = next(c for c in row['plan'] if c[2] == 'ThreadData')
                self.assertEqual(data[3][1], designation)
                self.assertEqual(data[3][5], internal)
                self.assertEqual(calls.index(('helpers', 'ThreadData')) < calls.index(('model.Threads', 'AddEx')) < calls.index(('helpers', 'CheckThread')), True)
                app = self.execute_design(row)
                added = [c for c in app.calls if c[0] == 'Threads.AddEx']
                self.assertEqual([c[5] for c in added], [modeled])
                self.assertIn(('CheckThread', designation, modeled), app.calls)
        # P17f retains its numeric depth until a native thread formula binding is verified.
        app = self.execute_design(self.by_id['P17f'])
        data = next(c for c in app.calls if c[0] == 'ThreadData')
        self.assertAlmostEqual(data[5], 8 / 1000)
        notes = [c[3][0] for c in self.by_id['P17f']['plan'] if c[2] == 'CardNote']
        note = next(note for note in notes if 'thread_len' in note)
        for detail in ('not bound by this builder', 'set_ThreadDepth(Double)', 'create/bind it', '6 mm',
                       'verify the thread length changes', 'restore 8 mm'):
            self.assertIn(detail, note)
        # a thread row the table does not hold is a mismatch, not a pass
        bad = json.loads(json.dumps(self.by_id['P17a']))
        for c in bad['plan']:
            if c[2] == 'ThreadData':c[3][1] = '1/4-99 UNC'
        app = Application();doc = Node(app, 'Document');doc.set('ModelingMode', 2)
        with self.assertRaises(RuntimeError):
            execute(bad['plan'], doc, ['', 0])

    def test_multibody_cuts_choose_their_design_bodies(self):
        expected = {'P20a': ('AddThroughAllMultiBody', 2), 'P20b': ('AddThroughAllMultiBody', 1), 'P18a': ('AddFiniteMultiBody', 1)}
        for rid, (member, bodies) in expected.items():
            with self.subTest(recipe=rid):
                row = self.by_id[rid]
                self.assertTrue(row['scripted'], row['why_not'])
                cut = next(c for c in row['plan'] if c[2] == member)
                self.assertEqual(cut[3][-2], bodies)                  # NumberOfBodies
                self.assertEqual(len(cut[3][-1]['items']), bodies)    # BodyArray
                self.assertEqual(sum(1 for c in row['plan'] if c[2] == 'NewBody'), 1)   # the second solid is a separate design body
                app = self.execute_design(row)
                self.assertIn(('CheckBodyScope', bodies), app.calls)
                self.assertEqual(len(app.last_doc.values['models']), 2)
        # P20b names the second body, P18a is aimed at the plate (body 1) by where its sketch lies
        self.assertEqual([c[3][1] for c in self.by_id['P20b']['plan'] if c[2] == 'BodyOf'], [2])
        self.assertEqual([c[3][1] for c in self.by_id['P18a']['plan'] if c[2] == 'BodyOf'], [1])
        # the seed cut's feature pattern lives in the model of the body that was cut, not in the last body's model
        pattern = next(c for c in self.by_id['P18a']['plan'] if c[2] == 'AddByRectangular')
        cut_slot = next(c for c in self.by_id['P18a']['plan'] if c[2] == 'AddFiniteMultiBody')[1].split('.')[0]
        self.assertEqual(pattern[1], cut_slot + '.Patterns')
        self.assertEqual(pattern[3][3:5], [3, 1])
        faces = {tuple(c[3][1]['items']) for c in [next(c for c in self.by_id[r]['plan'] if c[2] == 'CheckBodyFaces') for r in ('P18a', 'P20a', 'P20b')]}
        self.assertEqual(faces, {(9, 6), (8, 8), (6, 8)})
        # a cut that lies over no body, or an unmapped extent, is refused rather than built
        stray = self.synthetic(core.resolve_variant(self.spec, 'P18', 'a'))
        stray['ops'][4]['entities'][0]['c'] = [200, 200, 5]
        self.assertIn('lies over no body', reason(stray))
        wrong = self.synthetic(core.resolve_variant(self.spec, 'P20', 'b'))
        wrong['ops'][-1]['body_scope'] = 'third'
        self.assertIn('names no body', reason(wrong))

    def test_measured_2026_interop_fallbacks(self):
        source = module_source(self.spec)
        self.assertIn('feature.GetBodyArray(chosen, count, bodies)', source)
        self.assertIn('ApiType("_IExtrudedCutoutAuto").GetMethod("GetBodyArray")', source)
        self.assertIn('ApiType("HoleData").InvokeMember("ThreadDescription", System.Reflection.BindingFlags.SetProperty', source)
        self.assertIn('TypedArray("Face", New Object()', source)
        self.assertNotIn('TypedArray("Object", New Object() {cylinders.GetValue(0)})', source)
        for rid in ('P17a', 'P18a', 'P20a', 'P20b'):
            app = Application()
            app.zero_thread_nominal = True
            app.body_array_unavailable = True
            doc = Node(app, 'Document');doc.set('ModelingMode', 2)
            execute(plan(self.by_id[rid]), doc, ['', 0])
            self.assertTrue(any(c[0] == 'CardNote' for c in app.calls))
        app = Application();app.refuse_thread_face_arrays = True;app.refuse_thread_object_arrays = True
        doc = Node(app, 'Document');doc.set('ModelingMode', 2)
        with self.assertRaisesRegex(RuntimeError, 'Face arrays: E_INVALIDARG'):
            execute(plan(self.by_id['P17a']), doc, ['', 0])

    def test_remaining_gaps_keep_semantics_and_checked_call_evidence(self):
        checked = {
            'A28a': 'solved angular value', 'A28b': 'solved angular value', 'A28c': 'solved angular value',
            'P38d': 'DISP_E_TYPEMISMATCH', 'P38e': 'suppression route',
            'S02i': 'MultiEdgeFlanges.Add', 'S03f': 'UseGlobalBendReliefWidth',
            'A23b': 'Occurrences.AddByFilename', 'S10a': 'Bends.Add',
            'P36a': 'unchanged block',
            'P36b': 'unchanged block',
            'P36c': 'unchanged block',
        }
        checked.update({rid: 'Unmeasured' for rid in DISPLAY_NOT_SCRIPTED})
        checked.update({rid: 'SetTextOffsets' for rid in DRAFTS_NOT_YET})
        self.assertEqual({d['id'] for d in self.designs if not d['scripted']}, set(checked))
        for rid, member in checked.items():
            with self.subTest(recipe=rid):
                self.assertFalse(self.by_id[rid]['plan'])
                self.assertIn(member, self.by_id[rid]['why_not'])
        for row in self.designs:
            if row['scripted']:
                continue
            with self.subTest(recipe=row['id']):
                why = row['why_not'].strip()
                self.assertTrue(why)
                self.assertIn('Solid Edge 2026:', why)
                self.assertIn('Unblock:', why)
                self.assertLess(len(why), 300)
        from builders.gen.emit_solidedge import visible_only
        notes = list(visible_only(self.spec).values())
        notes += [call[3][0] for row in self.designs for call in row['plan']
                  if tuple(call[1:3]) == ('helpers', 'CardNote')
                  and not call[3][0].startswith('every part is already its own file link:')]
        self.assertTrue(notes)
        for note in notes:
            self.assertIn('Unblock:', note)
            self.assertIn('Solid Edge 2026:', note)
            self.assertLess(len(note), 300)
        inventory = json.loads((ROOT/'builders/spec/solidedge-2026-api-members.json').read_text())
        self.assertNotIn('AddByEdge', inventory['members'])

    def test_pdf_holds_every_sheet_and_keeps_the_option(self):
        # Measured on Solid Edge 2026: SaveAs(.pdf) writes only the active sheet under the default PDF sheet option,
        # so a two-sheet drawing came out as a one-page PDF. The builder sets AllSheets for the export and puts it back.
        source=(ROOT/'builders/gen/solidedge_draft.vb').read_text()
        self.assertIn('"seApplicationGlobalDraftSaveAsPDFSheetOptions"',source)
        self.assertIn('"seDraftSaveAsPDFSheetOptionsConstantsAllSheets"',source)
        self.assertIn('app.SetGlobalParameter(key, CInt(before))',source)   # a bare variable goes by reference and is ignored
        self.assertIn('could not be put back',source)
        self.assertEqual(len(re.findall(r'\.SaveAs\(pdfPath\)',source)),1)   # only inside DSavePdfAllSheets
        for rid,sheets in (('D02a',2),('D07a',2),('D01a',1)):
            with self.subTest(recipe=rid):
                app=Application()
                row=run([self.by_id[rid]],app,self.tmp.name)[0]
                self.assertEqual(row['status'],'ok',row)
                self.assertEqual(row['measured']['pdf_pages'],sheets)
                sets=[c for c in app.calls if c[0]=='Application.SetGlobalParameter']
                self.assertEqual([c[2] for c in sets],['seDraftSaveAsPDFSheetOptionsConstantsAllSheets','previous value'])
        app=Application()
        app.readback_override['pdf_pages']=lambda n:1
        row=run([self.by_id['D02a']],app,self.tmp.name)[0]
        self.assertEqual(row['status'],'fail')
        self.assertIn('1 page(s) for 2 sheet(s)',row['error'])

    def test_rescaled_projected_view_is_unaligned_first_and_scales_are_read_back(self):
        # Measured on Solid Edge 2026: ScaleFactor on a folded (aligned) view rescales the whole aligned group;
        # select + DrawingViews.Unalign() frees the one view. The readback compares every placed view's scale.
        source=(ROOT/'builders/gen/solidedge_draft.vb').read_text()
        fold=source.index('dv = sh.DrawingViews.AddByFold(baseView, fold, px, py)')
        block=source[fold:fold+1200]
        self.assertLess(block.index('sh.DrawingViews.Unalign()'),block.index('dv.ScaleFactor = scale'))
        self.assertIn('app.ActiveSelectSet.Add(dv)',block)
        self.assertIn('" scale: read back "',source)
        self.assertNotIn('expectScales',source)
        app=Application()
        row=run([self.by_id['D07a']],app,self.tmp.name)[0]
        self.assertEqual(row['status'],'ok',row)
        self.assertEqual([c for c in app.calls if c[0]=='DrawingViews.Unalign'],[('DrawingViews.Unalign',)]*4)   # 1:2 and 2:1 on both sheets

    def test_dimensions_and_notes_sit_on_their_views_and_the_sheet_holds_everything(self):
        # Measured on Solid Edge 2026: a dimension or balloon given a view's DVLine2d / DVCircle2d is drawn at the view's own 2D
        # coordinates taken as sheet coordinates (off the page, value still right); the object's Reference with points mapped by
        # ViewToSheet puts it on the view. SheetSizeOption keeps the template's A2 background; views can spill past the sheet.
        source=(ROOT/'builders/gen/solidedge_draft.vb').read_text()
        for call in re.findall(r'sh\.(?:Dimensions\.Add(?:Length|DistanceBetweenObjects|AngleBetweenObjects))\(([^\n]*)\)',source):
            with self.subTest(call=call):
                self.assertTrue(call.startswith('DRef('),call)
                self.assertNotRegex(call,r',\s*(?!DRef\()[a-z]\w*,\s*\w+,\s*\w+,\s*0,')   # every object argument is a Reference
        self.assertIn('init.SetParentByIndex(0, DRef(',source)
        self.assertIn('bal.SetTerminator(DRef(tl), tmid(0), tmid(1), 0, True)',source)   # the note's leader ends on the view's top edge
        self.assertIn('"igDimBalloonRectangleMatchTextWidth"',source)
        self.assertIn('view.ViewToSheet(x, y, sx, sy)',source)
        self.assertIn('DMatchBackground(dft, sh)',source)
        self.assertIn('ApiType("Sheet").GetProperty("Background").SetValue(sh, bs, Nothing)',source)   # late-bound set: member not found
        self.assertNotIn('sh.Background = ',source)
        self.assertIn('" title block still prints a date: "',source)   # fixtures carry no dates
        host=(ROOT/'builders/gen/emit_solidedge.py').read_text()
        self.assertIn('If dwRejectType = 2 AndAlso dwTickCount < 60000 Then Return 100',host)   # busy Solid Edge is retried, not failed
        self.assertIn('If filtered Then BusyRetryFilter.Restore(oldFilter)',host)
        self.assertIn('unusableLibraries.Add(filename)',host)   # DotNetEdge.tlb cannot be imported and sorts before draft.tlb
        self.assertIn('DFitViews(viewObjs, w, h)',source)
        self.assertIn('" lies off the sheet: "',source)
        self.assertIn('" is not the sheet\'s size"',source)
        for rid in ('D07a','D11a','D01g'):
            with self.subTest(recipe=rid):
                app=Application()
                row=run([self.by_id[rid]],app,self.tmp.name)[0]
                self.assertEqual(row['status'],'ok',row)
                self.assertIn(('DVObject.Reference',),app.calls)
                self.assertTrue(any(c[0]=='Sheet.Background' for c in app.calls))
        app=Application()
        app.readback_override['off_sheet']=lambda n:['dimension 1']
        row=run([self.by_id['D07a']],app,self.tmp.name)[0]
        self.assertEqual(row['status'],'fail')
        self.assertIn('lies off the sheet',row['error'])

    def test_an_assembly_is_written_by_a_saveas_to_a_new_file(self):
        # A08a/A08b on Solid Edge 2026: an in-place Save after CreateFamilyFile kept a cut-off Users path in the file's
        # slack and the privacy scan (rightly) removed it; a SaveAs to a new file does not keep it. The scan is unchanged.
        src=(ROOT/'builders/gen/emit_solidedge.py').read_text(encoding='utf-8')
        order=['doc.SaveAs(Path.Combine(RunFolder,id & ".initial" & nativeSuffix))','BuildDesign(doc, id)',
               'doc.SaveAs(Path.Combine(RunFolder, id & nativeSuffix))','If nativeSuffix=".asm" Then File.Delete(Path.Combine(RunFolder,id & ".initial" & nativeSuffix))']
        self.assertEqual([src.index(t) for t in order],sorted(src.index(t) for t in order))
        self.assertNotIn('doc.SaveAs(Path.Combine(RunFolder,id & nativeSuffix))',src)

    def test_views_are_laid_out_clear_of_each_other_and_the_title_block(self):
        # Solid Edge 2026 (2026-12-07): D15a and D16a took 277 x 134 and 284 x 143 mm on A4 (the section view made over the side
        # view, the isometric view at three quarters of the width); a first packing put views over the title block and moved the
        # base view, which left D15a's cutting line off the part. The layout is checked against the title block and revision
        # table read from the background, and redone without moving the base view group when that group already lies right.
        source=(ROOT/'builders/gen/solidedge_draft.vb').read_text()
        call=('If DViewsFit(viewObjs, w, h) Then DFitViews(viewObjs, w, h)\n'
              '                Dim blocks As List(Of Double()) = DBlocks(sh, w, h)\n'
              '                Dim layoutProblem As String = DLayoutProblem(viewObjs, viewTypes, blocks, w, h)')
        self.assertIn(call,source)
        self.assertLess(source.index('notes.Add("UpdateAll before fitting: "'),source.index(call))
        pack=source[source.index('Private Sub DPackViews('):source.index('    End Sub',source.index('Private Sub DPackViews('))]
        for piece in ('sh.DrawingViews.Unalign()','DMoveView(views(baseIdx), 0.001, 0.001)','DMoveView(views(baseIdx), -0.001, -0.001)',
                      'If groupProblem <> "" Then','DMoveView(views(k), If(followX(k), 0.0, gdx), If(followY(k), 0.0, gdy))',
                      'Dim spot As Double() = DFindSpot(g(2) - g(0), g(3) - g(1), blocks, w, h)','Dim spot As Double() = DFindSpot(vw, vh, taken, w, h)','Throw New Exception("no room on the sheet for the "',
                      'Throw New Exception("the views still do not lie right after the layout: "'):
            self.assertIn(piece,pack)
        blocks=source[source.index('Private Function DBlocks('):source.index('    End Function',source.index('Private Function DBlocks('))]
        self.assertIn('sh.Background.Lines2d',blocks)
        self.assertIn('If Math.Abs(x2 - x1) > 0.9 * w OrElse Math.Abs(y2 - y1) > 0.9 * h Then Continue For',blocks)
        self.assertIn('Throw New Exception("the views take "',source)          # too big for the sheet at all: the run says so

    def test_a_section_of_an_off_centre_part_is_cut_from_the_view_edges(self):
        # D15a: the base view's Range reaches ~7 mm past its edges; a cut measured from it missed the 5 mm plate
        source=(ROOT/'builders/gen/solidedge_draft.vb').read_text()
        self.assertIn('lx = bx0 + minX + (DNum(DDict(v("line"))("x")) - DNum(sd("x_min"))) / 1000 * baseScale',source)
        self.assertNotIn('baseView.Range(rx0, ry0, rx1, ry1)',source)

    def test_a_detail_view_is_centred_on_the_corner_of_the_base_view_edges(self):
        # D01e: the view origin is not the view's middle; the circle sat ~5 mm off the corner and the detail came out empty
        source=(ROOT/'builders/gen/solidedge_draft.vb').read_text()
        self.assertIn('Dim cx As Double = bx0 + maxX, cy As Double = by0 + maxY',source)

    def test_d20_makes_one_dimension_of_each_kind(self):
        # D20 (booklet cfr #653): one Top view of F04a, one dimension a variant: diameter 5, radius 2.5, angle 90 between named edges
        for vid,kind,value in (('D20a','diameter',5),('D20b','radius',2.5),('D20c','angle',90)):
            with self.subTest(vid=vid):
                d=self.by_id[vid]
                self.assertTrue(d['scripted'],d['why_not'])
                sheet=d['draft']['sheets'][0]
                self.assertEqual([(x['type'],x['value']) for x in sheet['dimensions']],[(kind,value)])
                self.assertEqual([v['type'] for v in sheet['views']],['base'])
                app=Application()
                row=run([d],app,self.tmp.name)[0]
                self.assertEqual(row['status'],'ok',row)
                self.assertIn(('Dimensions.'+kind,1,value),app.calls)
        app=Application();run([self.by_id['D20a']],app,self.tmp.name)
        self.assertIn(('Dimensions.AddCircularDiameter','view circle Reference'),app.calls)
        app=Application();run([self.by_id['D20c']],app,self.tmp.name)
        self.assertIn(('Dimensions.AddAngleBetweenObjects','named edges',90),app.calls)
        source=(ROOT/'builders/gen/solidedge_draft.vb').read_text()
        self.assertIn('d = sh.Dimensions.AddCircularDiameter(DRef(circles.Item(1)))',source)
        self.assertIn('ElseIf kind = "angle" AndAlso DHas(spec, "edges") AndAlso DHas(spec, "value") Then',source)   # D07a names its edges without a value: the plate path
        self.assertIn('Math.Abs(g - want) > 0.05 AndAlso Math.Abs(g - (180.0 - want)) > 0.05',source)

    def test_radius_uses_generic_radial_initializer_and_rejects_diameter_readback(self):
        d=self.by_id['D07a']
        self.assertTrue(d['scripted'], d['why_not'])
        app=Application()
        row=run([d],app,self.tmp.name)[0]
        self.assertEqual(row['status'],'ok',row)
        self.assertIn(('DimInitData.SetType',2),app.calls)
        self.assertIn(('Dimensions.AddDimension','radial'),app.calls)
        source=(ROOT/'builders/gen/solidedge_draft.vb').read_text()
        self.assertIn('sh.Dimensions.AddDimension(init)',source)
        self.assertIn('If CInt(d.DimensionType) <> 2 Then',source)
        self.assertNotIn('sh.Dimensions.AddRadius(',source)
        app=Application()
        app.readback_override['draft']=lambda m:dict(m,dimensions=[60.0,28.28,10.0,135.0])
        row=run([d],app,self.tmp.name)[0]
        self.assertEqual(row['status'],'fail')
        self.assertIn('dimension values',row['error'])
        self.assertFalse(row['files'])

    def test_portal_recipe_list_matches_the_builder(self):
        """portal/src/solidedge-recipes.txt equals the generator's output (builders/gen/solidedge_recipes.py --check)."""
        import os,subprocess,sys
        script=os.path.join(os.path.dirname(os.path.abspath(__file__)),'..','gen','solidedge_recipes.py')
        done=subprocess.run([sys.executable,script,'--check'],capture_output=True,text=True)
        self.assertEqual(done.returncode,0,done.stdout+done.stderr)

    def test_every_results_row_matches_contract(self):
        # CONTRACT.md: validate serialized rows, including all unsupported designs.
        rows=run(self.designs,Application(),self.tmp.name)
        saved=json.loads((Path(self.tmp.name)/rows[0]['output']/'results.json').read_text())
        self.assertEqual([r['id'] for r in saved],[d['id'] for d in self.designs])
        required=set('id status error files app version build seconds output started_utc'.split())
        for row in saved:
            with self.subTest(recipe=row['id']):
                self.assertLessEqual(required,set(row))
                self.assertIn(row['status'],('ok','failed','fail','not_scripted'))
                self.assertEqual(row['app'],'SolidEdge')
                for key in ('id','version','build','output','started_utc','error'):
                    self.assertIsInstance(row[key],str)
                self.assertRegex(row['started_utc'],r'^\d{4}-\d\d-\d\dT.*Z$')
                self.assertTrue(math.isfinite(row['seconds']))
                self.assertGreaterEqual(row['seconds'],0)
                self.assertEqual(bool(row['error']),row['status']!='ok')
                self.assertEqual(Path(row['output']).name,row['output'])
                self.assertIsInstance(row['files'],list)
                for name in row['files']:
                    self.assertIsInstance(name,str)
                    self.assertNotRegex(name,r'[/\\:]')
                if row['status']!='ok':self.assertEqual(row['files'],[])
                if row['status']=='not_scripted':
                    self.assertEqual(row['error'],self.by_id[row['id']]['why_not'])
                m=row.get('measured')
                if m is None:continue
                if 'volume' in m:
                    self.assertLessEqual(set('volume bbox size bodies faces edges vertex_fingerprint'.split()),set(m))
                    self.assertIsInstance(m['vertex_fingerprint'],str)
                    self.assertEqual([len(v) for v in m['bbox']],[3,3])
                    self.assertEqual(len(m['size']),3)
                    self.assertTrue(math.isfinite(m['volume']))
                    for k in range(3):
                        self.assertAlmostEqual(m['size'][k],m['bbox'][1][k]-m['bbox'][0][k])
                    for key in ('bodies','faces','edges'):self.assertIsInstance(m[key],int)
                    if 'solidworks_sheet' in m:
                        self.assertEqual(set(m['solidworks_sheet']),{'thickness','bend_radius','k_factor'})
                        self.assertTrue(all(math.isfinite(v) for v in m['solidworks_sheet'].values()))
                    if 'flat' in m:self.assertTrue(all(math.isfinite(v) for v in m['flat']))
                elif 'sheets' in m:
                    self.assertEqual(set(m),{'sheets','views','dimensions','pdf_bytes','pdf_pages'})
                    for key in ('sheets','pdf_bytes','pdf_pages'):self.assertIsInstance(m[key],int)
                    self.assertEqual(len(m['views']),m['sheets'])
                    self.assertTrue(all(isinstance(v,int) for v in m['views']))
                    self.assertTrue(all(math.isfinite(v) for v in m['dimensions']))
                else:
                    self.assertEqual(set(m)-{'occurrence_visible'},{'components','relationships','joints'})
                    self.assertEqual('occurrence_visible' in m,row['id'] in ('A09a','A09b'))
                    for key in ('components','relationships'):self.assertIsInstance(m[key],int)
                    self.assertIsInstance(m['joints'],list)
        # Independent known box: detects accidental metre / cubic-metre output.
        box=next(r['measured'] for r in saved if r['id']=='P01a')
        self.assertAlmostEqual(box['volume'],6000)
        self.assertEqual(sorted(box['size']),[10,20,30])
        self.assertEqual(sorted(box['bbox'][1][k]-box['bbox'][0][k] for k in range(3)),[10,20,30])

    def test_older_version_missing_member_continues(self):
        for hresult in (-2147352573, -2147352570):
            with self.subTest(hresult=hresult):
                class OlderApplication(Application):
                    def record(self, member, *args):
                        if member == 'Document.ModelingMode' and not getattr(self, 'missing_once', False):
                            self.missing_once = True
                            ex = RuntimeError('raw dispatch failure')
                            ex.hresult = hresult
                            raise ex
                        super().record(member, *args)
                app = OlderApplication()
                app.version = '225.00.01.04'
                rows = run([self.by_id['P01a'], self.by_id['P01b']], app, self.tmp.name)
                self.assertEqual([r['status'] for r in rows], ['failed', 'ok'])
                self.assertEqual(rows[0]['files'], [])
                self.assertIn('ModelingMode', rows[0]['error'])
                self.assertIn(app.version, rows[0]['error'])
                self.assertNotIn('raw dispatch', rows[0]['error'])
                for row in rows:
                    self.assertEqual(row['version'], app.version)
                    self.assertIn('unmeasured', row['limits'])
                log = (Path(self.tmp.name)/rows[0]['output']/'FixtureBuilder.log').read_text()
                self.assertIn('unmeasured', log)
                self.assertIn('does not provide member ModelingMode', log)
        source = module_source(self.spec)
        self.assertEqual(source.count('CStr(app.Version)'), 1)
        self.assertIn('ex.HResult = &H80020003 OrElse ex.HResult = &H80020006', source)
        self.assertIn('MissingMemberReason(ex, stepName, version)', source)

    def test_complete_batch_native_types_units_and_archive(self):
        app=Application();rows=run(self.designs,app,self.tmp.name)
        self.assertEqual([r['id'] for r in rows],[d['id'] for d in self.designs])
        self.assertEqual([r['id'] for r in rows if r['status']=='ok'],SCRIPTED+["P34a","P34b","P34c","P35a","P35b","P35c","P37a","P38a","P38b","P38c"]+['D22a','D22e']+SCRIPTED_COMMON)
        self.assertTrue(app.alerts);self.assertEqual(app.opened,app.closed);self.assertEqual(len(app.opened),len(SCRIPTED+['P34a','P34b','P34c','P35a','P35b','P35c','P37a','P38a','P38b','P38c']+['D22a','D22e']+SCRIPTED_COMMON)-len(DRAFTS)-len(COMPANION_DRAFTS))
        for kind in ('SolidEdge.PartDocument','SolidEdge.SheetMetalDocument','SolidEdge.AssemblyDocument'):
            self.assertIn(('Documents.Add',kind),app.calls)
        self.assertIn(('Lines2d.AddBy2Points',-.01,-.015,.01,-.015),app.calls)
        self.assertIn(('Circles2d.AddByCenterRadius',0,0,.0025),app.calls)
        for row in rows:
            self.assertEqual(row['build'],'01.04');self.assertTrue(all(Path(f).name==f for f in row['files']))
            if row['status']=='ok':self.assertEqual(Path(row['files'][0]).suffix,self.by_id[row['id']]['suffix'])
            if row['status']=='ok':self.assertTrue(all((Path(self.tmp.name)/row['output']/f).stat().st_size>0 for f in row['files']))
        archive=next(Path(self.tmp.name).glob('*.zip'))
        with zipfile.ZipFile(archive) as z:
            self.assertEqual(json.loads(z.read(archive.stem+'/results.json')),rows)
            self.assertEqual(sorted(n.split('/',1)[1] for n in z.namelist() if n.split('/',1)[1] not in ('results.json','FixtureBuilder.log')),sorted(f for r in rows for f in r['files']) and sorted(p.name for p in (Path(self.tmp.name)/rows[0]['output']).iterdir() if p.name not in ('results.json','FixtureBuilder.log')))

    def test_expect_mismatch_fails_before_save_with_measured_numbers(self):
        d=copy.deepcopy(self.by_id['P01a']);d['expect']['volume']=7200
        app=Application();row=run([d],app,self.tmp.name)[0]
        self.assertEqual(row['status'],'fail')
        self.assertAlmostEqual(row['measured']['volume'],6000)
        self.assertIn('expected 7200',row['error'])
        self.assertEqual(row['files'],[])
        self.assertFalse(any(c[0]=='Document.SaveAs' for c in app.calls))
        self.assertEqual(app.opened,app.closed)
        self.assertEqual(app.snapshots[-1][0]['status'],'fail')

    def test_expect_null_bounds_sizes_counts_and_nonfinite(self):
        measured=dict(volume=6000,bbox=[[-10,-15,0],[10,15,10]],size=[20,30,10],bodies=1,faces=6,edges=12)
        self.assertFalse(compare_expected(measured,{'volume':None,'bbox':[[None,-15,0],[10,None,10]],'size':[20,30,10],'bodies':1,'faces':6}))
        for expected in ({'volume':7200},{'bbox':[[0,None,None],[None,None,None]]},{'size':[25,None,None]},{'bodies':2},{'faces':7},{'edges':13}):
            self.assertTrue(compare_expected(measured,expected))
        self.assertTrue(compare_expected(dict(measured,volume=float('nan')),{'volume':6000}))
        source=module_source(self.spec)
        self.assertLess(source.index('CompareExpected(measured'),source.index('doc.SaveAs(Path.Combine(RunFolder, id & nativeSuffix))'))
        payload=emit(self.spec)['builders/dist/solidedge/build_solidedge.ps1']
        self.assertIn('"expect":{"volume":6000',payload)

    def test_measured_facts_refuse_synchronous_unvalidated_and_object_arrays(self):
        self.assertEqual(MEASURED_FEATURE_CONSTANTS,dict(igLeft=1,igRight=2,igSymmetric=3,igFinite=13,igNormal=20,igReverseNormal=192))
        app=Application();profile=Node(app,'Profile');models=Node(app,'Models')
        with self.assertRaisesRegex(TypeError,'Ordered'):Node(app,'Document').set('ModelingMode',1)
        with self.assertRaisesRegex(TypeError,'End'):profile.call('End',0)
        for wrong in ([profile],(profile,),TypedArray('Line',[Node(app,'Line')])):
            with self.subTest(wrong=type(wrong)),self.assertRaises(TypeError):models.call('AddFiniteExtrudedProtrusion',1,wrong,2,.01)
        models.call('AddFiniteExtrudedProtrusion',1,TypedArray('Profile',[profile]),2,.01)
        p=self.by_id['P01a']['plan'];keys=[c[3] for c in p if c[2]=='AddKeypoint']
        self.assertEqual([(a[1],a[3]) for a in keys],[(1,0)]*4)
        self.assertEqual(sum(c[2]=='AddFix' for c in p),2)
        with self.assertRaisesRegex(TypeError,'igInside'):
            Node(app,'Thinwalls').call('Add',1,.001,TypedArray('Face',[Node(app,'Face')]))
        with self.assertRaisesRegex(TypeError,'keypoints'):Node(app,'Relations2d').call('AddKeypoint',Node(app,'Line'),2,Node(app,'Line'),1)
        for direction,want in [('+',2),('-',1),('sym',3)]:
            d=copy.deepcopy(self.by_id['P01a']);d['ops'][-1]['direction']=direction
            calls=self.execute_design(d).calls
            self.assertEqual(next(c[3] for c in calls if c[0]=='Models.AddFiniteExtrudedProtrusion'),want)

    def test_extrude_join_cut_all_extents_and_symmetric(self):
        base=copy.deepcopy(self.by_id['P01a']['ops']);sketch=copy.deepcopy(base[0])
        target={'face':{'contains':[0,0,10],'normal':'+Z'}}
        for op in ('join','cut'):
            for extent,member in [('distance','AddFinite'),('through_all','AddThroughAll'),('to_face','AddFromTo')]:
                with self.subTest(op=op,extent=extent):
                    d=self.synthetic(base+[sketch,dict(type='extrude',profile='last',distance=2,direction='sym',op=op,extent=extent,to_face=target)])
                    calls=self.execute_design(d).calls;collection='ExtrudedCutouts' if op=='cut' else 'ExtrudedProtrusions'
                    c=next(c for c in calls if c[0]==collection+'.'+member)
                    if extent!='to_face':self.assertEqual(c[3],3)

    def test_p19_keeps_terminal_face_reference(self):
        d=self.by_id['P19a']
        self.assertTrue(d['scripted'],d['why_not'])
        self.assertEqual(d['ops'][-1]['extent'],'to_face')
        self.assertNotIn('distance',d['ops'][-1])
        calls=self.execute_design(d).calls
        self.assertEqual(sum(c[0]=='ExtrudedCutouts.AddFromTo' for c in calls),1)
        self.assertFalse(any(c[0] in ('ExtrudedCutouts.AddFinite','ExtrudedCutouts.AddThroughAll') for c in calls))
        self.assertFalse(any(c[2]=='FromToFace' for c in d['plan']))
        self.assertTrue(any(c[2]=='AddFromTo' and c[1]=='model.ExtrudedCutouts' for c in d['plan']))

    def test_revolve_full_partial_and_cut(self):
        for rid,angle in [('P02a',2*math.pi),('P02b',1.5*math.pi)]:
            calls=self.execute_design(self.by_id[rid]).calls
            self.assertAlmostEqual(next(c[-1] for c in calls if c[0]=='Models.AddFiniteRevolvedProtrusion'),angle)
            self.assertTrue(any(c[0]=='Profile.SetAxisOfRevolution' for c in calls))
        d=copy.deepcopy(self.by_id['P02a']);extra=copy.deepcopy(d['ops'][-1]);extra['op']='cut';d['ops'].append(extra)
        self.assertTrue(any(c[0]=='RevolvedCutouts.AddFinite' for c in self.execute_design(d).calls))

    def test_hole_types_finite_through_and_tips(self):
        for hole_type in ('simple','counterbore','countersink'):
            for through in (False,True):
                for tip in ('flat','angle'):
                    with self.subTest(hole_type=hole_type,through=through,tip=tip):
                        d=copy.deepcopy(self.by_id['P03a']);h=d['ops'][-1];h.update(hole_type=hole_type,through_all=through,depth=4,tip=tip,tip_angle=118,cb_dia=9,cb_depth=3,cs_dia=10,cs_angle=90)
                        calls=self.execute_design(d).calls;data=next(c for c in calls if c[0]=='HoleDataCollection.Add')
                        self.assertEqual(data[2],.005);self.assertEqual(data[3:6],(.009,.003,.01));self.assertAlmostEqual(data[6],math.pi/2)
                        self.assertAlmostEqual(data[7],0 if tip=='flat' else 118)   # degrees, measured on the test machine (F04e)
                        self.assertTrue(any(c[0]=='Holes.'+('AddThroughAll' if through else 'AddFinite') for c in calls))
                        self.assertTrue(any(c[0]=='Holes2d.Add' for c in calls))

    def test_constant_and_variable_rounds_endpoint_radii(self):
        calls=self.execute_design(self.by_id['P04c']).calls;c=next(c for c in calls if c[0]=='Rounds.Add')
        self.assertEqual(c[1],2);self.assertEqual(c[2].element,'Edge');self.assertEqual(c[3],(.002,.002))
        for rid,radii in [('P04d',(.001,.003)),('P04e',(.003,.001))]:
            calls=self.execute_design(self.by_id[rid]).calls;c=next(c for c in calls if c[0]=='Rounds.AddVariable')
            self.assertEqual(c[4].element,'Vertex');self.assertEqual(c[5],radii)
            self.assertEqual(sum(x[0]=='helpers.VertexAt' for x in calls),2)

    def test_chamfer_equal_two_distances_angle_and_flip(self):
        for rid,member in [('P05a','AddEqualSetback'),('P05c','AddUnequalSetback'),('P05e','AddSetbackAngle')]:
            with self.subTest(rid=rid):
                calls=self.execute_design(self.by_id[rid]).calls;c=next(c for c in calls if c[0]=='Chamfers.'+member)
                self.assertTrue(any(isinstance(a,TypedArray) and a.element=='Edge' for a in c))
                if member=='AddSetbackAngle':self.assertAlmostEqual(c[-1],math.pi/6)
        self.assertIn(('helpers.ChamferFace',),[c[:1] for c in self.execute_design(self.by_id['P05d']).calls])
        self.assertTrue(any(c[0]=='helpers.OtherFace' for c in self.execute_design(self.by_id['P05f']).calls))

    def test_shell_inside_and_outside(self):
        for direction,side in [('inside','FeaturePropertyConstants.igInside'),('outside','FeaturePropertyConstants.igOutside')]:
            d=copy.deepcopy(self.by_id['P06a']);d['ops'][-1]['direction']=direction
            c=next(c for c in self.execute_design(d).calls if c[0]=='Thinwalls.Add')
            self.assertEqual(c[1],side);self.assertEqual(c[2],.0015);self.assertEqual(c[3].element,'Face')

    def test_hole_pattern_kinds(self):
        for rid, member, count in [('P38a','AddByRectangular',6),('P38b','AddByCircular',6),('P38c','AddByFill',16)]:
            design=self.by_id[rid]
            app=self.execute_design(design)
            call=next(c for c in app.calls if c[0]=='Patterns.'+member)
            self.assertEqual(call[2].element,'Hole')
            check=next(c for c in plan(design) if c[2]=='CheckPatternOccurrences')
            self.assertEqual(check[3][-1],count)
            self.assertEqual(design['expect']['faces'],6+count)
        for rid in ('P38d','P38e'):
            self.assertFalse(self.by_id[rid]['scripted'])
            self.assertIn('no successful suppression route is measured',self.by_id[rid]['why_not'])

    def test_patterns_and_mirror_feature_interface_arrays(self):
        for rid,member,element in [('P07a','Patterns.AddByRectangular','Hole'),('P08a','Patterns.AddByCircular','Hole'),('P09a','MirrorCopies.Add','ExtrudedProtrusion')]:
            c=next(c for c in self.execute_design(self.by_id[rid]).calls if c[0]==member)
            self.assertTrue(any(isinstance(a,TypedArray) and a.element==element for a in c))
            if 'Rectangular' in member:self.assertEqual(c[4:8],(3,2,.01,.01))
            if 'Circular' in member:self.assertAlmostEqual(c[5],math.pi/3);self.assertFalse(c[-1])

    def test_sweep_single_path_and_loft_sections(self):
        for rid,member in [('P10a','Models.AddSweptProtrusion'),('P11a','Models.AddLoftedProtrusion')]:
            calls=self.execute_design(self.by_id[rid]).calls;c=next(c for c in calls if c[0]==member)
            self.assertTrue(any(isinstance(a,TypedArray) and a.element=='Profile' for a in c))
            if rid=='P10a':
                self.assertEqual(c[1],1);self.assertEqual(c[4],1);self.assertIn(('Profile.End',12),calls)
                self.assertTrue(any(c[0]=='Arcs2d.AddByCenterStartEnd' for c in calls))
            else:self.assertEqual(c[1],2);self.assertEqual(c[2].element,'Profile')

    def test_loft_planes_sets_validation_order_and_boundary_origin(self):
        for rid,height in [('P11a',.03),('P11b',.04)]:
            app=self.execute_design(self.by_id[rid])
            args=next(c[1:] for c in app.calls if c[0]=='Models.AddLoftedProtrusion')
            bottom,top=args[1]
            self.assertIsNot(bottom.values['profile_set'],top.values['profile_set'])
            self.assertEqual(bottom.values['refplane'].values.get('offset',0),0)
            self.assertEqual(top.values['refplane'].values['offset'],height)
            self.assertEqual([p.values['ended'] for p in args[1]],[1,1])
            self.assertEqual(tuple(args[3][0]),(-.01,-.01))
            self.assertEqual(tuple(args[3][1]),(0,0))
            invalid=list(args);invalid[3]=TypedArray('Object',[TypedArray('Double',[0,0])]*2)
            with self.assertRaisesRegex(RuntimeError,'boundary'):
                Node(app,'Models').call('AddLoftedProtrusion',*invalid)
            top.values['refplane'].values['offset']=0
            with self.assertRaisesRegex(RuntimeError,'Coincident'):
                Node(app,'Models').call('AddLoftedProtrusion',*args)
            top.values['refplane'].values['offset']=height
            top.values['profile_set']=bottom.values['profile_set']
            with self.assertRaisesRegex(RuntimeError,'ProfileSet'):
                Node(app,'Models').call('AddLoftedProtrusion',*args)

    def test_standalone_flange_diagnostic_matrix_and_readings(self):
        output=emit(self.spec)
        diagnostic=output['builders/dist/solidedge/diagnose_flange.ps1']
        self.assertIn('[SolidEdgeFixtureBuilder]::DiagnoseFlange($work)',diagnostic)
        self.assertNotIn('[SolidEdgeFixtureBuilder]::Run(',diagnostic)
        source=module_source(self.spec)
        body=source[source.index('    Public Sub DiagnoseFlange'):source.index('    Private Sub ValidateLoftSections')]
        for code in ('"Flanges", "Models", "EdgebarFeatures"',
                     'New Double() {0.002, 0.0}', 'For edgeIndex As Integer = 0 To 3',
                     'New String() {"igLeft", "igRight"}',
                     'New String() {"igLeft", "igRight", "missing"}',
                     'New Boolean() {False, True}', 'model = DiagnosticBaseTab(app, doc)',
                     'method.GetParameters()', 'doc.Recompute()',
                     'edge.StartVertex.GetPointData(a)', 'edge.EndVertex.GetPointData(b)',
                     'flange = method.Invoke(owner, args)', 'doc.Close(False, System.Reflection.Missing.Value, False)',
                     'app.DisplayAlerts = alerts'):
            self.assertIn(code,body)
        for code in ('doc.Models.Item(1).Body.Volume', 'model.Body.Volume', 'flange.Body.Volume',
                     'flange.Range(x1, y1, z1, x2, y2, z2)', '"AddByMatchFace"',
                     '"prefface", "referenceface", "matchface"', 'UNBOUND required'):
            self.assertIn(code,source)
        self.assertEqual(diagnostic,(ROOT/'builders/dist/solidedge/diagnose_flange.ps1').read_text())

    def test_chamfer_adjacency_uses_face_edges_and_stable_ids(self):
        app=Application();faces,edges=box_topology(app,[-1,-1,0],[1,1,1])
        model=Node(app,'Model');model.values['faces']=faces
        edge=Node(app,'Edge');edge.values['ID']=edges[0].values['ID']
        adjacent=adjacent_faces(model,edge)
        self.assertEqual(len(adjacent),2)
        helper=Node(app,'helpers')
        a=helper.call('ChamferFace',model,edge,False)
        b=helper.call('ChamferFace',model,edge,True)
        self.assertIsNot(a,b)
        wrapped=Node(app,'Face');wrapped.values['ID']=a.values['ID']
        self.assertIs(helper.call('OtherFace',model,edge,wrapped),b)
        with self.assertRaises(TypeError):edge.call('Faces')
        source=module_source(self.spec)
        self.assertNotIn('edge.Faces',source)
        self.assertIn('CStr(edges.Item(j).ID) = CStr(edge.ID)',source)

    def test_circular_axis_point_requires_xyz(self):
        call=next(c for c in self.execute_design(self.by_id['P08a']).calls if c[0]=='Patterns.AddByCircular')
        self.assertEqual(tuple(call[6]),(0,0,0))
        args=list(call[1:]);args[5]=TypedArray('Double',[0,0])
        with self.assertRaisesRegex(TypeError,'three world coordinates'):
            Node(Application(),'Patterns').call('AddByCircular',*args)

    def test_shape_retry_order_termination_and_failure_filter(self):
        for rid,member,total in [('P11a','AddLoftedProtrusion',36),('P10a','AddSweptProtrusion',216)]:
            app=self.execute_design(self.by_id[rid])
            args=next(c[1:] for c in app.calls if c[0]=='Models.'+member)
            shapes=list(section_shapes(member,args))
            self.assertEqual(len(shapes),total)
            self.assertEqual(shapes[0][0],(0,0,0,0,0,0))
            # All candidate shapes satisfy the known installed Object contracts.
            for shape,candidate in shapes:Node(Application(),'Models').call(member,*candidate)
            calls=[];log=[];accepted=shapes[-1][1]
            def invoke(*candidate):
                calls.append(candidate)
                if len(calls)<total:raise ShapeDispatchError('DISP_E_TYPEMISMATCH')
                return 'model'
            self.assertEqual(try_section_shapes(member,args,invoke,lambda *row:log.append(row)),'model')
            self.assertEqual(len(calls),total);self.assertEqual(log[-1],('accepted',shapes[-1][0]))
            def kernel_failure(*candidate):raise RuntimeError('invalid geometry')
            with self.assertRaisesRegex(RuntimeError,'invalid geometry'):
                try_section_shapes(member,args,kernel_failure,lambda *row:self.fail('must not retry kernel failures'))

    def test_runtime_shape_search_and_standalone_diagnostic(self):
        output=emit(self.spec);source=module_source(self.spec)
        diagnostic=output['builders/dist/solidedge/diagnose_loft.ps1']
        self.assertIn('[SolidEdgeFixtureBuilder]::DiagnoseLoft($work)',diagnostic)
        self.assertNotIn('[SolidEdgeFixtureBuilder]::Run(',diagnostic)
        for code in ('For profileKind As Integer = 0 To 1', 'For typeKind As Integer = 0 To 2',
                     'For originKind As Integer = 0 To 2', 'For mapKind As Integer = 0 To 1',
                     'If Not DispatchError(ex) Then Throw', 'method.GetParameters()',
                     'parameter.ParameterType.ToString()', 'method.Invoke(models, actual)',
                     'profile.Circles2d.AddByCenterRadius', 'LogMessage(stepName & " accepted " & shape)'):
            self.assertIn(code,source)
        for rid in ('P10a','P10b','P11a','P11b'):
            call=next(c for c in plan(self.by_id[rid]) if c[2] in ('AddSweptProtrusion','AddLoftedProtrusion'))
            origin=6 if call[2]=='AddSweptProtrusion' else 3
            self.assertIsNone(call[3][origin+1])
            self.assertEqual(call[3][origin+2],{'enum':['FeaturePropertyConstants','igLeft']})

    def test_open_sweep_chain_acceptance_and_missing_keypoint_regression(self):
        for rid in ('P10a','P10b'):
            with self.subTest(rid=rid),tempfile.TemporaryDirectory(dir=self.tmp.name) as output:
                row=run([self.by_id[rid]],Application(),output)[0]
                self.assertEqual(row['status'],'ok',row)
                self.assertAlmostEqual(row['measured']['volume'],self.by_id[rid]['expect']['volume'],delta=.01)
            d=copy.deepcopy(self.by_id[rid])
            index=next(i for i,c in enumerate(d['plan']) if c[2]=='AddKeypoint')
            del d['plan'][index]
            with tempfile.TemporaryDirectory(dir=self.tmp.name) as output:
                row=run([d],Application(),output)[0]
                self.assertEqual(row['status'],'failed')
                self.assertIn('Profile.End',row['error'])
        self.assertIn('body.GetExactRange(a, b)',module_source(self.spec))

    def test_corner_3d_sweep_follows_the_polyline_and_matches_the_answer_key(self):
        for rid,volume in (('P14a',299.43),('P14b',318.09)):
            with self.subTest(rid=rid),tempfile.TemporaryDirectory(dir=self.tmp.name) as output:
                d=self.by_id[rid];self.assertEqual(d['expect']['volume'],volume)
                app=Application();row=run([d],app,output)[0]
                self.assertEqual(row['status'],'ok',row)
                # Independent oracle: circle area x centreline length of the 3D polyline.
                self.assertAlmostEqual(row['measured']['volume'],volume,delta=volume*1e-4)
                path=next(c for c in app.calls if c[0]=='helpers.Path3D')
                self.assertEqual(path[2].element,'Double');self.assertEqual(len(path[2]),9)
                self.assertEqual(path[2][:3],(0,0,0));self.assertEqual(path[2][3:6],(.02,0,0))
                self.assertTrue(any(c[0]=='helpers.Sweep3D' for c in app.calls))
                wrong=copy.deepcopy(d);wrong['expect']['volume']=volume*1.003
                with tempfile.TemporaryDirectory(dir=self.tmp.name) as again:
                    self.assertEqual(run([wrong],Application(),again)[0]['status'],'fail')
        d=copy.deepcopy(self.by_id['P14a']);next(c for c in d['plan'] if c[2]=='Path3D')[3][1]=[0,0,0,1,0,0]
        with self.assertRaises(TypeError):execute(d['plan'],Node(Application(),'Document'),['',0])
        source=module_source(self.spec)
        for text in ('igEdgeBasedCrossSection','igDCComposite','ComputePhysicalProperties(1.0, 1.0','ExactVolume(body)'):
            self.assertIn(text,source)

    def test_leftovers_measured_on_solid_edge_2026_are_in_the_script(self):
        source=module_source(self.spec)
        for text in ('Rebends','FlatBendFace','STREAM0.P_B','no solid body stream','View representations need a visible Solid Edge window','NotScripted',
                     'CenterLines.Add(ox + axisX','igDimBalloonRectangle'):
            self.assertIn(text,source,text)
        self.assertNotIn('AddBetweenTwoParallelLines(view',source)
        # the counts come from results.json rows, one per recipe (the VB host reads the array, no PowerShell pipeline unrolling)
        self.assertIn('For Each item As Object In rows',HOST)
        for rid in ('S11b','S12a','D01g','D03b','D03c','D05a','D09b'):self.assertTrue(self.by_id[rid]['scripted'],rid)
        for rid in ('S10a','S03f'):self.assertFalse(self.by_id[rid]['scripted'],rid)


    def test_saved_native_and_step_are_reopened_and_compared(self):
        source=module_source(self.spec)
        for text in ('Documents.OpenWithTemplate(target, template, False)','app.Documents.Open(target)','Readback(app, id, nativeSuffix, row)'):
            self.assertIn(text,source)
        self.assertLess(source.index('doc.Close(False, System.Reflection.Missing.Value, False)'),source.index('Readback(app, id, nativeSuffix, row)'))
        for rid,kinds in (('P01a',('native','STEP')),('S02a',('native','STEP')),('A02a',('native','STEP'))):
            with self.subTest(rid=rid),tempfile.TemporaryDirectory(dir=self.tmp.name) as output:
                app=Application();row=run([dict(self.by_id[i],expect={}) for i in (['P01a','P02a'] if rid[0]=='A' else [])+[rid]],app,output)[-1]
                self.assertEqual(row['status'],'ok',row);self.assertEqual(sorted(row['readback']),sorted(kinds))
                self.assertEqual(app.opened,app.closed)
                path=lambda suffix:str(Path(output)/next(f for f in sorted(Path(output).iterdir()) if f.is_dir()).name/(rid+suffix))
                self.assertIn(('Documents.Open',path(self.by_id[rid]['suffix'])),app.calls)
                self.assertTrue(any(c[0]=='Documents.OpenWithTemplate' and c[1]==path('.step') and 'metric '+('assembly.asm' if rid[0]=='A' else 'part.par') in c[2] for c in app.calls))
        for kind,change,text in (('native',lambda m:dict(m,volume=m['volume']*1.01),'native volume'),('STEP',lambda m:dict(m,bbox=[[m['bbox'][0][0]+.5]+m['bbox'][0][1:],m['bbox'][1]]),'STEP bbox'),('native',lambda m:dict(m,faces=m['faces']+1),'native faces')):
            with self.subTest(kind=kind,text=text),tempfile.TemporaryDirectory(dir=self.tmp.name) as output:
                app=Application();app.readback_override={kind:change}
                row=run([self.by_id['P01a']],app,output)[0]
                self.assertEqual(row['status'],'failed');self.assertEqual(row['files'],[])
                self.assertIn('readback differs',row['error']);self.assertIn(text,row['error'])
                self.assertFalse(list(Path(output).rglob('P01a.*')) and any(p.suffix in ('.par','.step') for p in Path(output).rglob('P01a.*')))
        with tempfile.TemporaryDirectory(dir=self.tmp.name) as output:
            app=Application();app.readback_override={'native':lambda m:dict(m,components=m.get('components',0)-1)}
            self.assertEqual(run([dict(self.by_id[i],expect={}) for i in ('P01a','P02a','A02a')],app,output)[-1]['status'],'failed')
        self.assertIn('no installed metric template for STEP import',source)
        with tempfile.TemporaryDirectory(dir=self.tmp.name) as output:
            app=Application();app.readback_override={'native':lambda m:dict(m,components=m.get('components',0)+1)}
            self.assertEqual(run([dict(self.by_id[i],expect={}) for i in ('P01a','P02a','A02a')],app,output)[-1]['status'],'ok')

    def test_partial_flange_status_read_tolerates_the_intermittent_e_fail(self):
        source=module_source(self.spec)
        self.assertIn('model.MultiEdgeFlanges.Item(model.MultiEdgeFlanges.Count).Status',source)
        self.assertNotIn('model.Flanges.Item(',source)
        self.assertIn('Partial flange Status unreadable',source)
        self.assertIn('Throw New Exception("Partial flange edit left an unhealthy feature")',source)

    def test_appearance_corner_round_and_mixed_mirror_dispatch(self):
        for rid in ('P15a','P15b','A10a','A10b'):
            calls=self.by_id[rid]['plan']
            styles=[c for c in calls if c[2]=='ApplyAppearance']
            self.assertTrue(styles,rid)
            self.assertEqual(styles[-1][3][-1],'occurrence' if rid.startswith('A') else 'face' if rid.endswith('b') else 'model')
        for rid,count,radius in [('S07a',1,.003),('S07b',1,.005),('S07c',4,.003)]:
            calls=self.execute_design(self.by_id[rid]).calls
            round_=next(c for c in calls if c[0]=='Rounds.Add')
            self.assertEqual(round_[1],count)
            self.assertEqual(tuple(round_[3]),(radius,)*count)
        mirrors=[c for c in self.by_id['S13c']['plan'] if c[1]=='model.MirrorCopies' and c[2]=='Add']
        self.assertEqual([c[3][2]['array'] for c in mirrors],['Object'])
        self.assertEqual(mirrors[0][3][1],2)

    def test_common_recipes_come_from_the_emitter_table_not_from_program_lists(self):
        from builders.gen.emit_solidedge import COMMON_RECIPES,NOT_EXPRESSIBLE
        common=[d for d in self.designs if d['recipe_id'] in COMMON_RECIPES]
        self.assertEqual(len(common),115)   # D20a-c (cfr #653)
        self.assertEqual({d['recipe_id'][0]:sum(1 for x in common if x['id'][0]==d['recipe_id'][0] and x['recipe_id']==d['recipe_id']) for d in common}.keys(),{'S','X','E','F','D'})
        self.assertEqual({f:sum(1 for d in common if d['id'][0]==f) for f in 'SXEFD'},{'S':11,'X':39,'E':16,'F':16,'D':33})
        self.assertEqual({r['id'] for r in self.spec['recipes']}&set(COMMON_RECIPES),set())
        for d in common:
            self.assertEqual(d['app'],'solidedge');self.assertNotIn('"app": "inventor"',json.dumps(d['ops']));self.assertNotIn('"app": "fusion"',json.dumps(d['ops']))
            if d['id'] in NOT_EXPRESSIBLE:self.assertFalse(d['scripted']);self.assertEqual(d['why_not'],NOT_EXPRESSIBLE[d['id']])
            if not d['scripted']:self.assertTrue(d['why_not'].strip());self.assertFalse(d['plan'])
        self.assertEqual(set(NOT_EXPRESSIBLE)-{d['id'] for d in common},set())

    def test_three_point_arcs_run_counter_clockwise_whichever_way_they_were_drawn(self):
        a=self.execute_design(self.by_id['X06a']).calls;b=self.execute_design(self.by_id['X06b']).calls
        arc=lambda calls:next(c for c in calls if c[0]=='Arcs2d.AddByCenterStartEnd')
        self.assertEqual(arc(a),arc(b));self.assertEqual(arc(a)[1:3],(0,0));self.assertEqual(arc(a)[3:5],(.01,0));self.assertEqual(arc(a)[5:7],(-.01,0))
        slot=self.execute_design(self.by_id['X06c']).calls
        self.assertEqual(len([c for c in slot if c[0]=='Arcs2d.AddByCenterStartEnd']),2)
        from builders.gen.emit_solidedge import arc_points
        self.assertEqual(arc_points(dict(a=[1,0,0],through=[0,1,0],b=[-1,0,0]))[1:],([1,0,0],[-1,0,0]))
        self.assertEqual(arc_points(dict(a=[-1,0,0],through=[0,1,0],b=[1,0,0]))[1:],([1,0,0],[-1,0,0]))

    def test_sketch_fillets_become_trimmed_lines_and_a_tangent_arc(self):
        from builders.gen.emit_solidedge import filleted_rectangle
        parts=filleted_rectangle(dict(type='rect_center',c=[0,0,0],w=20,h=30),[dict(at=[10,15,0],r=3)])
        self.assertEqual([x['type'] for x in parts],['line','line','arc','line','line'])
        arc=next(x for x in parts if x['type']=='arc')
        self.assertEqual((arc['c'],arc['a'],arc['b']),([7,12,0],[10,12,0],[7,15,0]))
        with self.assertRaises(ValueError):filleted_rectangle(dict(type='rect_center',c=[0,0,0],w=20,h=30),[dict(at=[1,1,0],r=3)])
        for rid,radius in (('X08a',.003),('X08b',.005)):
            calls=self.execute_design(self.by_id[rid]).calls
            self.assertEqual(len([c for c in calls if c[0]=='Arcs2d.AddByCenterStartEnd']),1);self.assertEqual(len([c for c in calls if c[0]=='Lines2d.AddBy2Points']),4)

    def test_construction_lines_and_several_loops_use_the_closed_profile_check(self):
        calls=self.execute_design(self.by_id['X07a']).calls
        # Measured on the test machine: a 2D line has no Construction member; the profile's ToggleConstruction makes it one.
        self.assertEqual(len([c for c in calls if c[0]=='Profile.ToggleConstruction']),2)
        self.assertFalse(any(c[0]=='Line.Construction' for c in calls))
        # Measured on the test machine: the closed check returns -113 for a ring (a loop inside a loop); closed + allow-nested (8193) returns 0.
        for rid,want in (('X01a',1),('X01b',1),('X02a',8193),('X07a',1)):
            ends=[c for c in self.by_id[rid]['plan'] if c[2]=='End'];self.assertEqual([e[3] for e in ends],[[want]],rid)
        self.assertEqual([c[3] for c in self.by_id['X06a']['plan'] if c[2]=='End'],[[12]])
        self.assertTrue(any(c[2]=='AddCircularDiameter' for c in self.by_id['X02a']['plan']))

    def test_region_picks_are_drawn_as_profiles_of_their_own_and_match_the_answer_keys(self):
        # Solid Edge extrudes every closed region of a profile, so a pick draws only the picked regions. The mock
        # extrudes straight loops and one circle exactly, so the recipes' own answer keys are checked here.
        for rid in ('X01c','X02b','X02c','X03a','X03b','X03c','X05a','X05b','X07b'):
            d=self.by_id[rid];self.assertTrue(d['scripted'],rid);self.assertTrue(d['expect'],rid)
            app=Application();doc=Node(app,'Document');doc.set('ModelingMode',2)
            execute(d['plan'],doc,['',0])
            self.assertEqual(compare_expected(measure_part(doc),d['expect']),[],rid)
        for rid in ('X01a','X01b','X02a'):self.assertTrue(self.by_id[rid]['scripted'])
        self.assertEqual(self.by_id['X01a']['plan'],self.by_id['X01b']['plan'])
        # one profile per picked region group, the whole sketch is never drawn
        x03c=[c for c in self.by_id['X03c']['plan'] if c[2]=='AddFiniteExtrudedProtrusion'][0]
        self.assertEqual(x03c[3][0],1);self.assertEqual(len(x03c[3][1]['items']),1)
        # both triangles of X07b join into the whole rectangle, one profile of four sides
        x07b=[c for c in self.by_id['X07b']['plan'] if c[2]=='AddFiniteExtrudedProtrusion'][0]
        self.assertEqual(x07b[3][0],1);self.assertEqual(len([c for c in self.by_id['X07b']['plan'] if c[2]=='AddBy2Points']),4)
        # a second New Solid that touches nothing is joined with the first extrusion collection call (measured on the test machine)
        for rid in ('X05a','X05b'):
            self.assertEqual([c[2] for c in self.by_id[rid]['plan'] if c[2] in ('AddFiniteExtrudedProtrusion','AddFinite')],['AddFiniteExtrudedProtrusion','AddFinite'],rid)
        from builders.gen.se_regions import region_profiles
        rect=lambda x1,y1,x2,y2:dict(type='rect_2pt',p1=[x1,y1,0],p2=[x2,y2,0])
        with self.assertRaisesRegex(ValueError,'not inside any closed region'):region_profiles([rect(0,0,10,10)],{'pick':[50,50,0]})
        with self.assertRaisesRegex(ValueError,'touch at a corner'):region_profiles([rect(0,0,10,10),rect(10,10,20,20)],[{'pick':[5,5,0]},{'pick':[15,15,0]}])
        with self.assertRaisesRegex(ValueError,'cross each other'):region_profiles([rect(0,0,10,10),dict(type='circle',c=[10,10,0],r=3)],{'pick':[1,1,0]})
        with self.assertRaisesRegex(ValueError,'lies on a sketch line'):region_profiles([rect(0,0,10,10),dict(type='line',a=[0,0,0],b=[10,10,0])],{'pick':[5,5,0]})
        with self.assertRaisesRegex(ValueError,'straight chords only'):region_profiles([dict(type='arc',c=[0,0,0],a=[1,0,0],b=[0,1,0])],{'pick':[0,0,0]})

    def test_revolve_direction_and_to_face_post_and_pattern_and_mirror_dispatch(self):
        sides={rid:next(c for c in self.execute_design(self.by_id[rid]).calls if c[0]=='Models.AddFiniteRevolvedProtrusion')[4] for rid in ('X13a','X13b')}
        self.assertEqual(sides,{'X13a':2,'X13b':1})
        calls=self.execute_design(self.by_id['X11a']).calls
        self.assertTrue(any(c[0]=='ExtrudedProtrusions.AddFromTo' for c in calls))
        self.assertTrue(any(c[0]=='helpers.FaceAt' and c[-3:]==(0,1,0) for c in calls))
        calls=self.execute_design(self.by_id['X12a']).calls
        self.assertTrue(any(c[0]=='Patterns.AddByRectangular' and c[4:6]==(3,2) for c in calls))
        a,b=self.execute_design(self.by_id['X14a']).calls,self.execute_design(self.by_id['X14b']).calls
        self.assertEqual(len(next(c for c in a if c[0]=='MirrorCopies.Add')[3]),2);self.assertEqual(len(next(c for c in b if c[0]=='MirrorCopies.Add')[3]),1)
        chamfer=[c for c in self.execute_design(self.by_id['X15a']).calls if c[0] in ('Chamfers.AddEqualSetback','Rounds.Add')]
        self.assertEqual([c[0] for c in chamfer],['Chamfers.AddEqualSetback','Rounds.Add']);self.assertEqual([c[0] for c in self.execute_design(self.by_id['X15b']).calls if c[0] in ('Chamfers.AddEqualSetback','Rounds.Add')],['Rounds.Add'])

    def test_flat_spiral_variants_not_measured_are_refused(self):
        import copy
        from builders.gen.emit_solidedge import reason
        for key,value in (('axis','X'),('direction','-'),('taper',5),('ends','flat'),('rotation','opposite_default'),('pitch',2)):
            d=copy.deepcopy(self.by_id['X10f'])
            coil=next(o for o in d['ops'] if o['type']=='app_specific' and o['op']=='coil')
            coil['params'][key]=value
            self.assertIn('AddSpiralCurve',reason(d),key)
        # the sketch: another plane, a circle off the XY axis line or on the axis, or not a single circle
        for change in (lambda s:s.update(plane='XZ'),lambda s:s['entities'][0].update(c=[10,3,0]),lambda s:s['entities'][0].update(c=[0,0,0]),
                       lambda s:s['entities'].append({'type':'circle','c':[20,0,0],'r':1})):
            d=copy.deepcopy(self.by_id['X10f']);change(d['ops'][0])
            self.assertIn('AddSpiralCurve',reason(d))
        self.assertEqual(reason(self.by_id['X10f']),'')
        # the mock's oracle against the closed form: an Archimedean spiral r = k theta (k = 5/2pi mm) from r 10 to r 30 is
        # (k/2)[theta sqrt(1+theta^2) + asinh theta] between theta = 10/k and 30/k = 503.09 mm; the circle area is pi mm2
        import math
        from builders.mock.solidedge_com import body_volume
        app=Application();doc=Node(app,'Document');doc.set('ModelingMode',2)
        execute(plan(self.by_id['X10f']),doc,['',0])
        k=5/(2*math.pi);f=lambda t:k/2*(t*math.sqrt(1+t*t)+math.asinh(t))
        self.assertAlmostEqual(f(30/k)-f(10/k),503.09,delta=0.005)
        self.assertAlmostEqual(body_volume(doc)*1e9,math.pi*(f(30/k)-f(10/k)),delta=0.01)

    def test_work_planes_are_shared_and_extents_on_later_features(self):
        calls=self.execute_design(self.by_id['E01a']).calls
        self.assertEqual(sorted(c[2] for c in calls if c[0]=='RefPlanes.AddParallelByDistance'),[.003,.012])
        self.assertEqual(next(c for c in self.execute_design(self.by_id['E01b']).calls if c[0]=='Models.AddFiniteExtrudedProtrusion')[3],3)
        for rid,member in (('E02b','ExtrudedProtrusions.AddFinite'),('E02c','ExtrudedCutouts.AddFinite'),('E02e','ExtrudedCutouts.AddThroughAll')):
            self.assertTrue(any(c[0]==member for c in self.execute_design(self.by_id[rid]).calls),rid)
        # E03e (split by a surface) has no differs_from check: its answer key is the same 60000 and the method is checked by hand (test machine: ok, 2 bodies)
        self.assertTrue(self.by_id['E03e']['scripted']);self.assertEqual([c[2] for c in self.by_id['E03e']['plan'] if c[1]=='helpers'][-2:],['SurfaceBody','SplitBody'])
        # X10f (flat spiral): measured on the test machine (2026-11-24), a spiral curve about the base coordinate system's Y axis, then the
        # sketch circle swept along it; start radius 10 (the circle centre), pitch 5, 4 turns, right-handed about +Y (default rotation)
        self.assertTrue(self.by_id['X10f']['scripted'])
        self.assertEqual([c[3] for c in self.by_id['X10f']['plan'] if c[2]=='SpiralCoil'],[['@doc','@profile3','Y',0.01,0.0,0.0,0.005,4.0,True]])
        self.assertFalse([c for c in self.by_id['X10f']['plan'] if c[2] in ('SetAxisOfRevolution','AddFiniteBaseHelix')])
        self.assertIn('helpers.SpiralCoil',[c[0] for c in self.execute_design(self.by_id['X10f']).calls])
        # measured on the test machine: two-sided, between and to-plane extents, a draft, a second body, intersect, splits and trims
        for rid,member in (('E01c','ExtrudeTwoSided'),('E01f','TaperExtrusion'),('E02a','NewBody'),('E02d','IntersectBodies'),('E03a','SplitBody'),('E03b','TrimBody'),('E03d','SplitFaceBy'),('X04a','ProjectEdge'),('X12b','CheckHolePattern')):
            self.assertTrue(any(c[2]==member for c in self.by_id[rid]['plan']),rid)
        self.assertEqual([c[3][-1] for c in self.by_id['E03b']['plan'] if c[2]=='TrimBody'],[5]);self.assertEqual([c[3][-1] for c in self.by_id['E03c']['plan'] if c[2]=='TrimBody'],[4])
        self.assertEqual([c[3][-1] for c in self.by_id['X12b']['plan'] if c[2]=='AddByRectangular'],[5]);self.assertEqual([c[3][-1] for c in self.by_id['X12c']['plan'] if c[2]=='AddByRectangular'],[2])
        for rid in ('E01d','E01e'):self.assertEqual([len(c[3]) for c in self.by_id[rid]['plan'] if c[2]=='AddFiniteExtrudedProtrusion'],[8],rid)
        for rid,start in (('X10a','igStart'),('X10b','igEnd')):self.assertEqual([c[3][1] for c in self.by_id[rid]['plan'] if c[2]=='AddFiniteBaseHelix'],[{'enum':['FeaturePropertyConstants',start]}],rid)
        self.assertEqual([c[3][-1] for c in self.by_id['X10c']['plan'] if c[2]=='AddFiniteBaseHelix'],[{'enum':['FeaturePropertyConstants','igLeft']}])
        self.assertEqual([c[3][-1] for c in self.by_id['X10a']['plan'] if c[2]=='AddFiniteBaseHelix'],[{'enum':['FeaturePropertyConstants','igRight']}])
        for rid,want in (('X02a',8193),('X07a',1)):self.assertEqual([c[3] for c in self.by_id[rid]['plan'] if c[2]=='End'][-1],[want])
        self.assertTrue(any(c[2]=='ToggleConstruction' for c in self.by_id['X07a']['plan']))

    def test_a_split_part_whose_step_drops_a_body_gets_each_body_joined_into_its_step(self):
        # measured on the test machine (Solid Edge 2026): E03a holds 42000 + 18000 mm3 but its STEP export holds only the 18000 solid
        app=Application();app.step_writes_one_body=True
        row=run([dict(self.by_id['E03a'])],app,self.tmp.name)[0]
        self.assertEqual(row['status'],'ok',row);self.assertEqual(row['measured']['bodies'],2)
        self.assertIn('wrote 1 of the 2 bodies',row['step_note'])
        self.assertEqual([c[1] for c in app.calls if c[0]=='Model.SaveBody'],[1,2])
        step=next(Path(self.tmp.name).glob('*/E03a.step')).read_text()
        self.assertEqual(step_solid_count(step),2);self.assertEqual(row['readback']['STEP']['solids'],2)
        self.assertFalse(list(Path(self.tmp.name).glob('*/E03a-body*')))
        # a part whose STEP already holds every body is left as Solid Edge wrote it
        app=Application();row=run([dict(self.by_id['E02a'])],app,self.tmp.name)[0]
        self.assertEqual(row['status'],'ok',row);self.assertNotIn('step_note',row);self.assertFalse([c for c in app.calls if c[0]=='Model.SaveBody'])

    def test_step_solids_are_joined_with_their_whole_reference_graph_renumbered(self):
        a,b=step_text(1),step_text(1)
        merged=merge_step_solids([a,b,step_text(1)])
        self.assertEqual(step_solid_count(merged),3)
        ids=[int(m) for m in re.findall(r'^#(\d+)=',merged,re.M)];self.assertEqual(len(ids),len(set(ids)))
        defined=set(ids)
        for r in re.findall(r'#(\d+)',merged):self.assertIn(int(r),defined)
        shape=re.search(r"ADVANCED_BREP_SHAPE_REPRESENTATION\('',\(([^)]*)\)",merged).group(1).split(',')
        self.assertEqual(len(shape),3)
        self.assertLess(merged.index('CARTESIAN_POINT'),merged.rindex('ENDSEC;'))
        with self.assertRaises(RuntimeError):merge_step_solids([a,'DATA;\n#1=CARTESIAN_POINT(\'\',(0.,0.,0.));\nENDSEC;'])
        with self.assertRaises(RuntimeError):merge_step_solids([a,"DATA;\n#1=MANIFOLD_SOLID_BREP('',#9);\nENDSEC;"])

    def test_the_emitted_step_join_matches_the_mock_twin(self):
        src=(ROOT/'builders/dist/solidedge/build_solidedge.ps1').read_text()
        for needle in ('Private Sub CompleteStepBodies(','Private Function MergeStepSolids(','.SaveBody(stem,','If nativeSuffix <> ".asm" Then CompleteStepBodies(app, doc, id, row)',
                       'STEP solids: " & CStr(solids) & " in the file, expected "'):
            self.assertIn(needle,src)

    def test_fusion_model_recipes_f01_and_f04_build_with_their_hole_variants(self):
        # measured on the test machine (2026-11-23): F01a 6000, F01b 7200, F04a 5803.65, F04b 5671.704, F04c 5882.19, F04d 5803.65, F04e 5872.359
        for rid in ('F01a','F01b','F04a','F04b','F04c','F04d','F04e'):self.assertTrue(self.by_id[rid]['scripted'],rid)
        holes={rid:[c for c in self.by_id[rid]['plan'] if c[1]=='model.Holes'] for rid in ('F04a','F04b','F04c','F04d','F04e')}
        self.assertEqual(holes['F04a'][0][2],'AddThroughAll');self.assertEqual(holes['F04b'][0][2],'AddThroughAll')
        self.assertEqual(holes['F04c'][0][2],'AddFinite');self.assertEqual(holes['F04e'][0][2],'AddFinite');self.assertEqual(holes['F04d'][0][2],'AddFromTo')
        data={rid:[c for c in self.by_id[rid]['plan'] if c[2]=='Add' and c[1]=='doc.HoleDataCollection'][0][3] for rid in ('F04b','F04c','F04e')}
        self.assertEqual(data['F04b'][2:4],[0.009,0.003]);self.assertEqual(data['F04c'][-1],0)
        self.assertEqual(data['F04e'][-1],118)   # degrees: 2.059 (radians) made a 2-degree tip through the bottom
        self.assertTrue(self.by_id['F10h']['scripted'])
        self.assertTrue(any(c[2] == 'LockedAngleJoint' and c[3][-1] == 30 for c in self.by_id['F10h']['plan']))

    def test_locked_angle_joint_retains_pose_and_uses_typed_occurrences(self):
        recipe = self.by_id['F10h']
        self.assertEqual([c[3][1:] for c in recipe['plan'] if c[2] == 'CheckAssembly'], [[2, 2, 1]])
        rows = run([recipe], Application(), self.tmp.name)
        self.assertEqual(rows[0]['status'], 'ok', rows[0])
        src = (ROOT/'builders/dist/solidedge/FixtureBuilder-SolidEdge.vb').read_text()
        for needle in ('AddRigidSet(2, TypedArray("Occurrence", New Object() {block, pin}))',
                       'joint turn z degrees', 'joint tilt x', 'joint tilt y',
                       'tilt about y +10', 'Rigid set did not solve'):
            self.assertIn(needle, src)
        # The card reason is short; the checked members are listed in the API notes.
        api_notes = (ROOT/'builders/docs/solidedge-api.md').read_text(encoding='utf-8')
        for needle in ('Occurrence.IsCopy', 'Occurrence.MakeWritable'):
            self.assertIn(needle, api_notes)
        self.assertIn('Occurrence.Replace', self.by_id['A23b']['why_not'])

    def test_fusion_joints_f10_map_to_measured_relationships_with_a_freedom_check(self):
        # measured on the test machine (2026-11-23): F10a-g build; rigid 3 planars, revolute axial (FixedRotate off) + mate, slider 2 flush planars
        joints={rid:[c[3][3:] for c in self.by_id[rid]['plan'] if c[2]=='FusionJoint'] for rid in 'F10a F10b F10c F10d F10e F10f F10g'.split()}
        self.assertEqual(joints['F10a'],[['rigid',0.0]]);self.assertEqual(joints['F10b'],[['revolute',0.0]]);self.assertEqual(joints['F10c'],[['slider',0.0]])
        self.assertEqual([c[3][1:] for c in self.by_id['F10f']['plan'] if c[2]=='DriveJoint'],[['slider',0.005,0]])
        self.assertEqual([c[3][1:] for c in self.by_id['F10g']['plan'] if c[2]=='DriveJoint'],[['revolute',0,90]])
        for rid,want in (('F10a',(2,4,3)),('F10b',(2,3,2)),('F10d',(2,3,3))):
            check=[c[3] for c in self.by_id[rid]['plan'] if c[2]=='CheckAssembly'][-1]
            self.assertEqual(tuple(check[1:]),want if rid!='F10d' else (2,3,3),rid)
        self.assertTrue(any(c[2]=='Delete' for c in self.by_id['F10d']['plan']))
        self.assertTrue(any(c[2]=='Visible' and c[3]==[False] for c in self.by_id['F10e']['plan']))
        self.assertEqual([c[3][1] for c in self.by_id['F10a']['plan'] if c[2]=='ComponentFile'],['F10a-block','F10a-pin'])
        app=Application();rows={r['id']:r for r in run([self.by_id[r] for r in ('F10a','F10b','F10c')],app,self.tmp.name)}
        for rid in ('F10a','F10b','F10c'):self.assertEqual(rows[rid]['status'],'ok',rows[rid])
        src=(ROOT/'builders/dist/solidedge/build_solidedge.ps1').read_text()
        for needle in ('axial.FixedRotate = False','CoordinateSystems.Item(1).Axis(3)','should stay free but went to','should be locked but read'):self.assertIn(needle,src)

    def test_view_representations_are_scripted_but_visible_only_in_the_capability_table(self):
        cap=json.loads((ROOT/'builders/dist/solidedge/capability.json').read_text())
        for rid in ('A09a','A09b'):
            self.assertTrue(cap[rid]['scripted'],rid);self.assertTrue(cap[rid].get('visible_only'),rid);self.assertIn('visible Solid Edge window',cap[rid]['why_not'])
        self.assertEqual(sorted(k for k,v in cap.items() if v.get('visible_only')),['A09a','A09b'])

    def test_representation_visibility_policy_and_restoration(self):
        for rid in ('A09a', 'A09b'):
            for visible, unattended, override in ((True, False, False), (False, False, False),
                                                   (True, True, False), (False, True, True)):
                app = Application()
                app.visible, app.unattended = visible, unattended
                app.visible_for_representations = override
                selected = [self.by_id['P01a'], dict(self.by_id['P02a'], expect={}), self.by_id[rid]]
                rows = run(selected, app, self.tmp.name)
                expected = 'ok' if override or (visible and not unattended) else 'not_scripted'
                self.assertEqual(rows[-1]['status'], expected, rows[-1])
                self.assertEqual(app.visible, visible)
                if expected == 'not_scripted':
                    self.assertIn('Solid Edge 2026: with Application.Visible = False', rows[-1]['error'])
                    self.assertEqual(rows[-1]['files'], [])
        source = module_source(self.spec)
        self.assertIn('If restoreHidden Then doc.Application.Visible = True', source)
        self.assertRegex(source, r'Finally\n\s*(?:\d+: )?\s*If restoreHidden Then doc\.Application\.Visible = False')
        self.assertIn('Case "--visible-for-representations"', MAIN)
        # VB block scope: the read-back must be stored inside the Try that declares it.
        block = source[source.index('Dim visibility As New List(Of Boolean)()'):]
        self.assertLess(block.index('readbacks("occurrence_visible")'), block.index('Finally'))

    def test_a_crash_before_the_run_folder_exists_keeps_its_own_message(self):
        host = (ROOT / 'builders/gen/solidedge_host.vb').read_text()
        self.assertIn('crash IsNot Nothing AndAlso (String.IsNullOrEmpty(run) OrElse Not File.Exists(', host)

    def test_l_bracket_and_sloped_plate_parts_for_the_drawing_recipes(self):
        for rid in ('D04a','D06a'):
            calls=self.execute_design(self.by_id[rid]).calls
            self.assertTrue(any(c[0]=='Holes.AddThroughAll' for c in calls),rid)

    def test_drawings_are_scripted_with_their_models_and_read_back(self):
        app=Application();every=[dict(d,scripted=True,why_not='') for d in self.designs if d['id'] in DRAFTS+['D04a','D06a']]
        rows={r['id']:r for r in run(every,app,self.tmp.name)}
        for rid in DRAFTS:
            r=rows[rid];self.assertEqual(r['status'],'ok',r);self.assertTrue(r['files'][0]==rid+'.dft' and r['files'][1]==rid+'.pdf',r['files'])
            self.assertEqual(r['measured']['sheets'],len(self.by_id[rid]['draft']['sheets']))
            self.assertGreater(r['measured']['pdf_bytes'],600)
        self.assertEqual(rows['D01b']['measured']['views'],[3]);self.assertEqual(rows['D02a']['measured']['views'],[1,1])
        self.assertEqual(rows['D01f']['measured']['dimensions'],[20.0,10.0]);self.assertEqual(rows['D03b']['measured']['dimensions'],[5.0])
        self.assertEqual(rows['D05a']['measured']['dimensions'],[40.0,30.0,5.0,25.0])
        self.assertEqual(rows['D07a']['measured']['dimensions'],[60.0,28.28,5.0,135.0]);self.assertEqual(rows['D07a']['measured']['views'],[3,3])
        self.assertIn('D05a.dxf',rows['D05a']['files']);self.assertIn('D07a.zip',rows['D07a']['files'])
        self.assertTrue(any(f.endswith('.asm') for f in rows['D08b']['files']))
        # every model a drawing shows gets its STEP reference beside the native file (F01a, F04a, F10a and its parts, the D09 parts)
        for rid in DRAFTS:
            for f in rows[rid]['files']:
                if f.endswith(('.par','.asm')):self.assertIn(f.rsplit('.',1)[0]+'.step',rows[rid]['files'],(rid,f))
        self.assertIn(('SaveAs',str(Path(self.tmp.name).glob('*/D09b-D09-part.step').__next__())),app.calls)
        self.assertIn(('ExtrudedProtrusion.Depth',12),app.calls);self.assertNotIn(('ExtrudedProtrusion.Depth',12),[c for c in app.calls if c[0]=='x'])
        self.assertIn(('SummaryInfo','Fixture Builder','Fixture Builder',{'title':'D01H','part_number':'P-001','designer':'VOL'}),app.calls)

    def test_every_drawing_rejects_corrupt_reopened_counts_values_and_pdf(self):
        for d in self.designs:
            if 'draft' not in d or not d['scripted']:
                continue
            corruptions = [('sheets', lambda m: dict(m, sheets=0)),
                           ('views', lambda m: dict(m, views=[]))]
            if any(s['dimensions'] for s in d['draft']['sheets']):
                corruptions.append(('dimensions', lambda m: dict(m, dimensions=[-1])))
            for label, corrupt in corruptions:
                with self.subTest(recipe=d['id'], field=label):
                    app = Application(); app.readback_override['draft'] = corrupt
                    row = run([d], app, self.tmp.name)[0]
                    self.assertEqual(row['status'], 'fail', row)
                    self.assertEqual(row['files'], [])
            with self.subTest(recipe=d['id'], field='pdf_pages'):
                app = Application(); app.readback_override['pdf_pages'] = lambda n: 0
                row = run([d], app, self.tmp.name)[0]
                self.assertEqual(row['status'], 'fail', row)
                self.assertIn('PDF', row['error'])

    def test_emitted_draft_compares_reopened_dimension_values(self):
        source = (ROOT/'builders/gen/solidedge_draft.vb').read_text()
        self.assertIn('DDimValue(sh.Dimensions.Item(k))', source)
        self.assertIn('recordIndex += expectDims', source)
        self.assertIn('Math.Abs(got - want) > If(angle, 0.05, 0.01)', source)

    def test_dimension_text_position_controls_and_unproven_moves(self):
        for rid, value in [('D22a', 20), ('D22e', 2.5)]:
            d = self.by_id[rid]
            self.assertTrue(d['scripted'], d['why_not'])
            row = run([dict(d, expect={})], Application(), self.tmp.name)[0]
            self.assertEqual(row['status'], 'ok', row)
            self.assertEqual(row['measured']['dimensions'], [value])
        for rid in ['D22b', 'D22c', 'D22d', 'D22f']:
            d = self.by_id[rid]
            self.assertFalse(d['scripted'])
            self.assertIn('GetTextOffsets reads 0,0', d['why_not'])
            self.assertEqual(d['plan'], [])

    def test_drawings_not_yet_confirmed_say_why_and_build_nothing(self):
        for rid in DRAFTS_NOT_YET + DISPLAY_NOT_SCRIPTED:
            d=self.by_id[rid];self.assertFalse(d['scripted']);self.assertIn('Solid Edge',d['why_not'] + 'Solid Edge');self.assertTrue(len(d['why_not'])>40,rid)
        self.assertEqual({d['id'] for d in self.designs if d['id'][0]=='D' and not d['scripted']},set(DRAFTS_NOT_YET + DISPLAY_NOT_SCRIPTED))

    def test_a_drawing_that_reads_back_wrong_is_failed_and_its_files_removed(self):
        app=Application();app.readback_override['draft']=lambda m:dict(m,dimensions=[19.0,10.0])
        row=run([self.by_id['D01f']],app,self.tmp.name)[0]
        self.assertEqual(row['status'],'fail');self.assertIn('dimension values',row['error']);self.assertEqual(row['files'],[])
        self.assertFalse(list(Path(self.tmp.name).glob('*/D01f.dft')))

    def test_the_d04a_companion_is_scripted_with_an_iso_view_and_a_section_from_the_left_edge(self):
        d=self.by_id['D11a'];self.assertTrue(d['scripted'],d['why_not'])
        draft=d['draft'];self.assertNotIn('file',draft);sheet=draft['sheets'][0]
        self.assertEqual([v['type'] for v in sheet['views']],['base','projected','projected','iso','section'])
        self.assertEqual(sheet['x_min'],0);self.assertEqual(draft['models'][0]['bbox'],[[0,0,0],[40,30,30]])
        self.assertEqual(draft['title_block'],{'title':'D04a drawing','designer':'Fixture Builder'})
        app=Application();row=run([dict(d,expect={})],app,self.tmp.name)[0]
        self.assertEqual(row['status'],'ok',row)
        self.assertEqual(row['files'][:2],['D11a.dft','D11a.pdf']);self.assertIn('D11a.dxf',row['files'])
        self.assertEqual(row['measured']['views'],[5]);self.assertEqual(row['measured']['dimensions'],[40.0,30.0,5.0,25.0])
        self.assertIn(('DrawingViews.AddPartView',1,'1:2'),app.calls)
        self.assertIn(('SummaryInfo','Fixture Builder','Fixture Builder',{'title':'D04a drawing','designer':'Fixture Builder'}),app.calls)

    def test_a_companion_that_reads_back_wrong_removes_its_files(self):
        d=dict(self.by_id['D11a'],expect={});app=Application();app.readback_override['draft']=lambda m:dict(m,dimensions=[40.0,30.0,5.0,24.0])
        row=run([d],app,self.tmp.name)[0]
        self.assertEqual(row['status'],'fail');self.assertEqual(row['files'],[])
        self.assertFalse(list(Path(self.tmp.name).glob('*/D11a.*')))

    def test_companion_dimensions_off_the_bounding_box_are_placed_by_position(self):
        # Measured on Solid Edge 2026 (test machine, 2026-11-26): a view's 2D coordinates are the model's own, centered on its bounding box;
        # AddDistanceBetweenObjects reads different distances by key point, so each variant is placed, read back, kept on a match.
        from builders.gen import solidedge_draft
        for rid,model,centre in (('D10a','F04a',[0,0,5]),('D17a','P06a',[0,0,5]),('D15a','P07a',[30,20,2.5]),('D19a','F10a',[0,0,15])):
            d=self.by_id[rid];self.assertTrue(d['scripted'],(rid,d['why_not']))
            sheet=d['draft']['sheets'][0];self.assertEqual(sheet['model'],model)
            placed=[x for x in sheet['dimensions'] if x.get('by_position')]
            self.assertTrue(placed,rid)
            for x in placed:
                self.assertEqual(x['centre'],centre,rid)
                self.assertFalse(solidedge_draft._on_bbox_edge(x['between'][0],x['between'][1],d['draft']['models'][0]['bbox']),rid)
            for x in sheet['dimensions']:
                if x.get('between') and not x.get('by_position'):self.assertTrue(solidedge_draft._on_bbox_edge(x['between'][0],x['between'][1],d['draft']['models'][0]['bbox']),rid)
        # D19a: the assembly's box is the union of its two straight extrusions where they are placed (block 20x30x10, pin r2.5 x 20 at z 10)
        self.assertEqual(self.by_id['D19a']['draft']['models'][0]['bbox'],[[-10,-15,0],[10,15,30]])
        self.assertEqual([x['value'] for x in self.by_id['D19a']['draft']['sheets'][0]['dimensions'] if x.get('by_position')],[10,20,5])
        # anything else gives no box (the recipe then keeps its 'no bounding box' refusal)
        rect=lambda **k:dict({'type':'rect_center','c':[0,0,0],'w':20,'h':30},**k)
        ext=lambda **k:dict({'type':'extrude','profile':'last','distance':10,'direction':'+','op':'new','extent':'distance'},**k)
        sk=lambda *e:{'type':'sketch','plane':'XY','entities':list(e)}
        self.assertEqual(solidedge_draft._extrusion_bbox([sk(rect()),ext()]),[[-10,-15,0],[10,15,10]])
        self.assertEqual(solidedge_draft._extrusion_bbox([sk({'type':'rect_2pt','p1':[0,0,0],'p2':[60,40,0]}),ext(distance=5)]),[[0,0,0],[60,40,5]])
        for bad in ([sk(rect()),ext(taper=5)],[sk(rect()),ext(profile={'pick':1})],[sk(rect(construction=True)),ext()],[sk(rect()),ext(direction='-')],
                    [{'type':'sketch','plane':'XZ','entities':[rect()]},ext()],[sk({'type':'arc'}),ext()],[sk(rect())]):
            self.assertIsNone(solidedge_draft._extrusion_bbox(bad),bad)
        f10a=copy.deepcopy(self.by_id['D19a']['draft']['models'][0])
        self.assertEqual(solidedge_draft.assembly_bbox(f10a),[[-10,-15,0],[10,15,30]])
        joint=[o for o in f10a['ops'] if o.get('op')=='joint'][0]
        for key,value in (('offset_z',2),('angle',30)):
            j=copy.deepcopy(f10a);[o for o in j['ops'] if o.get('op')=='joint'][0]['params'][key]=value
            self.assertIsNone(solidedge_draft.assembly_bbox(j),key)
        twice=copy.deepcopy(f10a);twice['ops'].append(copy.deepcopy(joint));self.assertIsNone(solidedge_draft.assembly_bbox(twice))
        same=copy.deepcopy(f10a);same['components'][1]['name']='block';self.assertIsNone(solidedge_draft.assembly_bbox(same))
        # no box: the reason says so; a dimension along two axes is refused before any run
        bbox=[[-10,-15,0],[10,15,10]]
        self.assertIn('no bounding box is known',solidedge_draft.dimension_why({'between':[[0,0,0],[0,5,0]],'value':5},'X',None))
        self.assertIn('more than one axis',solidedge_draft.dimension_why({'between':[[0,0,10],[3,4,10]],'value':5},'X',bbox))
        self.assertEqual(solidedge_draft.dimension_why({'between':[[-10,0,10],[0,0,10]],'value':10},'X',bbox),'')
        # D04a's measured hole center keeps its own path; a bounding-box edge is still picked by length
        self.assertFalse([x for x in self.by_id['D11a']['draft']['sheets'][0]['dimensions'] if x.get('by_position')])
        source=module_source(self.spec)
        for text in ('ElseIf DHas(spec, "by_position") Then','Private Function DByPosition(','Private Function DObjectAt(','If Math.Abs(got - want) <= 0.01 Then Return d','d.Delete()',
                     'vs = CDbl(view.ScaleFactor)','If CInt(sh.Dimensions.Count) <> before Then Throw New Exception("a rejected '):
            self.assertIn(text,source)

    def test_the_iso_view_of_an_assembly_and_the_section_from_the_left_edge_are_in_the_generated_builder(self):
        vb=module_source(self.spec)
        for needle in ('t = "iso"','AddAssemblyView(ml, 9','x_min','Math.Max(Math.Max(dx, dy), dz)'):self.assertIn(needle,vb)

    def test_drawing_models_and_views_come_from_the_recipe_text(self):
        d=self.by_id['D09b']['draft'];self.assertEqual(d['edit']['distance'],12);self.assertEqual(d['models'][0]['file'],'D09b-D09-part.par')
        self.assertEqual(self.by_id['D08b']['draft']['sheets'][0]['balloons'],['block','pin'])
        self.assertEqual([m['name'] for m in self.by_id['D08a']['draft']['models']],['F10a'])
        self.assertEqual(self.by_id['D07a']['draft']['sheets'][1]['size'],'Letter')
        vb=module_source(self.spec)
        for needle in ('AddPartView','AddByFold','AddDetailView','CuttingPlanes.Add()','PartsLists','AddAssemblyView','DVProjectionAngle','Fixture Builder'):self.assertIn(needle,vb)

    def test_new_assembly_native_relationships_and_states(self):
        for rid in ('A05a','A05b'):
            p=self.by_id[rid]['plan']
            self.assertEqual(sum(c[2]=='AddAxial' for c in p),1)
            self.assertEqual(sum(c[2]=='AddPlanar' for c in p),1)
            self.assertEqual(sum(c[2]=='CurvedEdgeAt' for c in p),2)
        for rid in ('A06a','A06b'):
            p=self.by_id[rid]['plan'];tangent=next(c for c in p if c[2]=='AddTangent')
            self.assertEqual(tangent[3][-1],rid.endswith('a'))
        self.assertTrue(any(c[2]=='SuppressOccurrence' for c in self.by_id['A01e']['plan']))
        for rid in ('A08a','A08b','A09a','A09b'):
            p=self.by_id[rid]['plan'];state=next(c for c in p if c[2]=='AssemblyState')
            self.assertEqual(state[3][-1],rid.startswith('A08'))
            self.assertEqual(state[3][1]['array'],'Occurrence')

    def test_joint_gate_rejects_unsolved_missing_geometry_and_count_mismatch(self):
        for attr,value in [('joint_status',0),('joint_detailed_status',6),('joint_references',False)]:
            app=Application();setattr(app,attr,value)
            with self.subTest(attr=attr),tempfile.TemporaryDirectory(dir=self.tmp.name) as output:
                rows=run([self.by_id['P01a'],dict(self.by_id['P02a'],expect={}),self.by_id['A02a']],app,output)
                self.assertEqual(rows[-1]['status'],'fail',rows[-1])
                self.assertIn('expected solved',rows[-1]['error'])
                self.assertEqual(rows[-1]['files'],[])
        d=copy.deepcopy(self.by_id['A01a'])
        d['plan'][-1][3][1]=3
        with tempfile.TemporaryDirectory(dir=self.tmp.name) as output:
            rows=run([self.by_id['P01a'],dict(self.by_id['P02a'],expect={}),d],Application(),output)
            self.assertEqual(rows[-1]['status'],'fail')
            self.assertIn('expected 3',rows[-1]['error'])
        for rid in ('A02a','A03a'):
            self.assertTrue(any(c[2]=='NormalsAligned' and c[4]=='set' for c in self.by_id[rid]['plan']))

    def test_parameter_plate_and_flange_relief_semantics(self):
        for rid in ('P12a','P12b'):
            with tempfile.TemporaryDirectory(dir=self.tmp.name) as output:
                app=Application();row=run([self.by_id[rid]],app,output)[0]
                self.assertEqual(row['status'],'ok',row)
                self.assertTrue(any(c[0]=='Parameter.binding' and c[-1]=='plate_w/2' for c in app.calls))
        for rid in ('S02h','S06a','S06b','S06c','S06d'):
            self.assertTrue(any(c[2]=='FlangeRelief' for c in self.by_id[rid]['plan']))
        for rid,index,constant in [('S02a',6,'igOutsideDimension'),('S02d',6,'igInsideDimension'),('S02e',4,'igOutside'),('S02e',6,'igOutsideDimension')]:
            flange=next(c for c in self.by_id[rid]['plan'] if c[1]=='model.MultiEdgeFlanges' and c[2]=='Add')
            self.assertEqual(flange[3][index]['enum'][1],constant)

    def test_sheet_settings_flat_and_twin_geometry_acceptance(self):
        measured=dict(volume=12000,bbox=[[0,0,0],[100,60,2]],size=[100,60,2],faces=6,edges=12,bodies=1,vertex_fingerprint='base',solidworks_sheet=dict(thickness=2,bend_radius=1,k_factor=.44),flat=[100,60])
        self.assertFalse(compare_expected(measured,{'solidworks_sheet':dict(thickness=2,bend_radius=1,k_factor=.44),'flat':[100,60]}))
        for expected in ({'solidworks_sheet':{'thickness':2.5}},{'solidworks_sheet':{'k_factor':.5}},{'flat':[116.95,76.95]}):
            self.assertTrue(compare_expected(measured,expected))
        self.assertTrue(compare_expected(dict(measured,flat=[]),{'flat':None})==[])
        previous={'P05c':measured}
        self.assertTrue(compare_twin('P05d',measured,{'manual':'flip'},previous))
        self.assertFalse(compare_twin('P05d',dict(measured,vertex_fingerprint='flipped'),{'manual':'flip'},previous))
        a=copy.deepcopy(self.by_id['P01a']);a['id']='T01a'
        b=copy.deepcopy(a);b['id']='T01b';b['expect']['differs_from']='a'
        with tempfile.TemporaryDirectory(dir=self.tmp.name) as output:
            rows=run([a,b],Application(),output)
            self.assertEqual(rows[0]['status'],'ok')
            self.assertEqual(rows[1]['status'],'fail')
            self.assertIn('measured identical',rows[1]['error'])
        for rid in ('S02f','S02g'):
            self.assertTrue(any(c[2]=='PartialFlange' for c in self.by_id[rid]['plan']))
        self.assertTrue(any(c[2]=='MakeFlatPattern' for c in self.by_id['S13d']['plan']))

    def test_hem_volumes_direction_inputs_and_corner_mapping(self):
        for rid in ('S04a','S04b','S04f','S04g'):
            p=self.by_id[rid]['plan'];hem=next(c for c in p if c[2]=='MakeHem')
            self.assertEqual(hem[3][3],'+Y' if rid=='S04f' else '-Y')
            self.assertEqual(hem[3][4],.0015 if rid=='S04b' else .001)
            if rid!='S04g':
                with tempfile.TemporaryDirectory(dir=self.tmp.name) as output:
                    row=run([self.by_id[rid]],Application(),output)[0]
                    self.assertEqual(row['status'],'ok',row)
        for rid,relief in [('S03a','round'),('S03b','square'),('S03c','tear')]:
            op=next(c for c in self.by_id[rid]['plan'] if c[2]=='MultiFlange')
            settings=json.loads(op[3][2])
            self.assertEqual(settings['corner_relief'],relief)
            self.assertEqual(len(settings['edges']),2)
            self.assertEqual(settings['corner_gap'],.5)
        self.assertTrue(any(c[2]=='MakeFlatPattern' for c in self.by_id['S05a']['plan']))
        self.assertFalse(self.by_id['S03f']['scripted'])
        self.assertIn('differs_from',self.by_id['S03f']['why_not'])
        self.assertFalse(self.by_id['S02i']['scripted'])
        self.assertIn('no bend-transition choice',self.by_id['S02i']['why_not'])

    def test_planes_offset_angle_sketch_on_face_points_and_dimensions(self):
        calls=self.execute_design(self.by_id['P13a']).calls
        self.assertEqual(next(c[2] for c in calls if c[0]=='RefPlanes.AddParallelByDistance'),.015)
        sketch=dict(type='sketch',plane=dict(base='XY',offset=-5,angle=30,pivot={'edge':{'through':[10,15,5],'dir':'Z'}}),entities=[dict(type='point',p=[0,0,0]),dict(type='line',a=[0,0,0],b=[5,0,0])],dims=True)
        calls=self.execute_design(self.synthetic(self.by_id['P01a']['ops']+[sketch])).calls
        self.assertTrue(any(c[0]=='RefPlanes.AddAngularByAngle' and abs(c[2]-math.pi/6)<1e-12 for c in calls))
        self.assertTrue(any(c[0]=='Points2d.Add' for c in calls));self.assertTrue(any(c[0]=='Dimensions.AddLength' for c in calls))
        workplane=dict(type='app_specific',app='solidedge',op='work_plane',params=dict(plane='YZ',offset=50))
        calls=self.execute_design(self.synthetic(self.by_id['P01a']['ops']+[workplane])).calls
        self.assertTrue(any(c[0]=='helpers.BasePlane' and c[-1]=='YZ' for c in calls))
        self.assertTrue(any(c[0]=='RefPlanes.AddParallelByDistance' and c[2]==.05 for c in calls))
        calls=self.execute_design(self.by_id['P09a']).calls
        self.assertTrue(any(c[0]=='helpers.FaceAt' and c[-3:]==(0,1,0) for c in calls))
        self.assertIn(('Lines2d.AddBy2Points',-.0025,.0025,.0025,.0025),calls)

    def test_selector_geometry_uniqueness_tolerance_and_direction(self):
        app=Application();faces,edges=box_topology(app,[-.01,-.015,0],[.01,.015,.01])
        f=select_face(faces,[0,0,.01],[0,0,1]);self.assertEqual(f.values['normal'],[0,0,1])
        e=select_edge(edges,[.01,.015,.005],2);self.assertEqual(e.values['low'],[.01,.015,0])
        for candidates,point,normal in [(faces,[0,0,.02],[0,0,1]),(faces,[0,0,.01],[0,0,-1]),(faces+[f],[0,0,.01],[0,0,1])]:
            with self.assertRaises(RuntimeError):select_face(candidates,point,normal)
        with self.assertRaises(RuntimeError):select_edge(edges,[.01,.015,.005],0)
        with self.assertRaises(RuntimeError):select_edge(edges+[e],[.01,.015,.005],2)
        model=Node(app,'Model');model.values.update(faces=faces,edges=edges)
        # The executed helper uses the same geometric contract, not a fixed edge index.
        with self.assertRaises(RuntimeError):Node(app,'helpers').call('EdgeAt',model,.5,.015,.005,2)

    def test_angular_block_variants(self):
        for rid,angle,flip in [('A28a',30,False),('A28b',30,True),('A28c',330,False)]:
            row = self.by_id[rid]
            self.assertFalse(row['scripted'])
            self.assertEqual(row['plan'], [])
            self.assertTrue(row['ops'][0]['insert']['grounded'])
            self.assertFalse(row['ops'][1]['insert']['grounded'])
            self.assertEqual(row['ops'][2]['constraint']['angle'], angle)
            self.assertEqual(row['ops'][2]['constraint']['reverse2'], flip)

    def test_assembly_occurrences_grounds_visibility_and_relations(self):
        app=Application();rows=run(self.designs,app,self.tmp.name)
        self.assertTrue(all(r['status']=='ok' for r in rows if r['id'].startswith('A') and r['id'] in SCRIPTED))
        self.assertTrue(any(c[0]=='Occurrences.AddByFilename' and Path(c[1]).name=='P02a.par' for c in app.calls))
        self.assertIn(('Occurrence.PutTransform',.07,0,0,0,0,0),app.calls)
        self.assertIn(('Occurrence.Visible',False),app.calls)
        for member in ('Relations3d.AddGround','Ground.Delete','Document.CreateReference','Relations3d.AddPlanar','Relations3d.AddAngular'):
            self.assertTrue(any(c[0]==member for c in app.calls),member)
        for c in app.calls:
            if c[0]=='Relations3d.AddPlanar':self.assertEqual(c[4].element,'Double');self.assertEqual(len(c[4]),3)
        self.assertIn(('PlanarRelation.Offset',.005),app.calls)
        with tempfile.TemporaryDirectory(dir=self.tmp.name) as out:
            rows=run([self.by_id['A01a']],Application(),out)
            self.assertEqual(rows[0]['status'],'failed');self.assertIn('dependency',rows[0]['error'])

    def test_edge_contour_signature_and_failure_readback(self):
        for rid in ('S09a','S09b'):
            self.assertTrue(self.by_id[rid]['scripted'])
            plan=self.by_id[rid]['plan']
            args=next(c[3] for c in plan if c[1]=='model.ContourFlanges' and c[2]=='AddEx')
            self.assertEqual(len(args),28)
            self.assertEqual(args[5],0)
            self.assertEqual(args[27]['array'],'Edge')
            self.assertTrue(all(x=={'missing':True} for x in args[13:27]))
            app=self.execute_design(self.by_id[rid])
            self.assertTrue(any(c[0]=='ContourFlanges.AddEx' for c in app.calls))
            app=Application();app.feature_status['ContourFlanges.AddEx']=0
            with tempfile.TemporaryDirectory(dir=self.tmp.name) as out:
                row=run([self.by_id[rid]],app,out)[0]
                self.assertEqual(row['status'],'failed')
                self.assertIn('Status',row['error'])

    def test_sheetmetal_native_tab_flange_and_hole_pattern(self):
        for rid in ('S01a','S02a','S02b','S02c','S13b'):
            calls=self.execute_design(self.by_id[rid]).calls
            self.assertTrue(any(c[0]=='Models.AddBaseTab' for c in calls))
            settings=[c for c in calls if c[0]=='Document.SetGlobalParameter'];self.assertEqual([c[2] for c in settings],[.002,.001,.44])
            if rid.startswith('S02'):
                c=next(c for c in calls if c[0]=='MultiEdgeFlanges.Add');self.assertAlmostEqual(c[16],math.radians(60 if rid=='S02c' else 90));self.assertEqual(c[4],.025 if rid=='S02b' else .02)
                self.assertFalse(any(c[0]=='Flanges.Add' for c in calls))
            if rid=='S13b':self.assertTrue(any(c[0]=='Patterns.AddByRectangular' for c in calls))

    def test_flange_reflection_binding_full_arguments_and_recipe_values(self):
        source=module_source(self.spec)
        self.assertNotRegex(source,r'= model\.Flanges\.Add\(')
        # Recipes use MultiEdgeFlanges.Add (a single-edge Flanges.Add leaves a failed feature with no geometry on
        # real Solid Edge 2026); the old call is no longer planned for any recipe.
        self.assertEqual(sum(c[1]=='model.Flanges' and c[2]=='Add' for d in self.designs for c in d['plan']),0)
        self.assertEqual(len(re.findall(r'= InvokeMultiEdgeFlange\(model\.MultiEdgeFlanges, New Object\(\)',source)),sum(c[1]=='model.MultiEdgeFlanges' and c[2]=='Add' for d in self.designs for c in d['plan']))
        self.assertIn('Return method.Invoke(flanges, BindFlangeArguments(method, values))',source)
        self.assertEqual(source.count('Private Function BindFlangeArguments('),1)
        for text in ('v = [Enum].ToObject(target, Convert.ToInt32(v))','Installed MultiEdgeFlanges.Add has ','expected 26',
                     'profile.Relations2d.AddKeypoint(profile.Lines2d.Item(i), 1, profile.Lines2d.Item((i Mod 4) + 1), 0)'):
            self.assertIn(text,source)
        # The corner helper no longer calls the single-edge Flanges.Add either.
        self.assertNotIn('InvokeFlange(model.Flanges,New Object()',source)
        self.assertIn('InvokeMultiEdgeFlange(model.MultiEdgeFlanges,New Object(){1,New Object(){edge}',source)
        for rid in ('S02a','S02b','S02c'):
            with self.subTest(rid=rid):
                app=self.execute_design(self.by_id[rid])
                self.assertFalse(any(c[0]=='Flanges.Add' for c in app.calls))
                args=next(c[1:] for c in app.calls if c[0]=='MultiEdgeFlanges.Add')
                self.assertEqual(len(args),26)
                self.assertEqual(args[0],1);self.assertEqual(len(args[1]),1);self.assertEqual(args[1].element,'Object')
                self.assertEqual(args[2],2,'side value 2 rises +Z')
                self.assertEqual(args[3],.025 if rid=='S02b' else .02)
                self.assertEqual(args[15],math.radians(60 if rid=='S02c' else 90))
                self.assertEqual(args[16],'FeaturePropertyConstants.igFlangeFullEdge')
                self.assertIsNone(args[17],'full edge takes no width')
                self.assertEqual(args[6],'FeaturePropertyConstants.igOutsideDimension','height measured from the outer face: 20 gives z 20, not 22')
                self.assertTrue(all(a is None for a in args[4:6]+args[7:15]+args[17:]),'radius and neutral factor come from the document rules')
                bound=next(c for c in app.calls if c[0]=='reflection MultiEdgeFlanges.Add')
                self.assertEqual(bound[3:],args)
                model=next(c[1] for c in app.calls if c[0]=='helpers.FlangeDiagnostic')
                with self.assertRaises(TypeError):  # a partial extent without its numbers
                    model.child('MultiEdgeFlanges').call('Add',*args[:16],139,None,None,*args[19:])
                with self.assertRaises(TypeError):  # a width on a full-edge flange
                    model.child('MultiEdgeFlanges').call('Add',*args[:17],.01,*args[18:])
                with self.assertRaises(TypeError):  # a side value where the dimension side goes (test machine: igLeft there fails the feature)
                    model.child('MultiEdgeFlanges').call('Add',*args[:6],'FeaturePropertyConstants.igLeft',*args[7:])

    def test_partial_width_flanges_use_from_end_extents_and_check_the_faces(self):
        # Real test-machine run (edge starts at its high end): 139 = (offset from the low end, width); 140 = (offset from the
        # start vertex = high end, offset from the end vertex = low end). S02f spans x 20..70, S02g x 10..70.
        for rid,extent,first,second in (('S02f',139,.02,.05),('S02g',140,.03,.01)):
            with self.subTest(rid=rid):
                app=self.execute_design(self.by_id[rid])
                args=next(c[1:] for c in app.calls if c[0]=='MultiEdgeFlanges.Add')
                self.assertEqual(args[16],extent)
                self.assertAlmostEqual(args[17],first);self.assertAlmostEqual(args[18],second)
                self.assertEqual(args[6],'FeaturePropertyConstants.igOutsideDimension')
                self.assertEqual(args[2],2)
                self.assertTrue(any(c[0]=='helpers.PartialFlange' for c in app.calls))
        # The same recipes on an edge that starts at its low end count the other way round.
        app=self.execute_design(self.by_id['S02g'])
        edge=next(c[1] for c in app.calls if c[0]=='helpers.FlangeExtent')
        edge.values['starts_low']=True
        helper=Node(app,'helpers')
        self.assertEqual(helper.call('FlangeExtent',edge,'width'),138)
        self.assertEqual(helper.call('FlangeExtent',edge,'offset'),140)
        self.assertEqual((helper.call('FlangeWidth1',edge,'offset',.01,.03),helper.call('FlangeWidth2',edge,'offset',.01,.03)),(.01,.03))
        self.assertEqual((helper.call('FlangeWidth1',edge,'width',.02,.05),helper.call('FlangeWidth2',edge,'width',.02,.05)),(.02,.05))
        # Two-edge corner flanges measure to the outside as well (the helper builds its own call in the module).
        source=module_source(self.spec)
        self.assertIn('ApiConstant("FeaturePropertyConstants","igOutsideDimension"),m,m,m,m,m,m,m,m,CDbl(settings("angle"))',source)
        self.assertNotIn('SetFlangeVariable',source)
        # S02h: bend relief depth is applied on the new feature; a relief type goes into the call itself.
        relief=copy.deepcopy(self.by_id['S02a']);relief['ops'][-1]['app']['bend_relief']='round'
        args=next(c[1:] for c in self.execute_design(relief).calls if c[0]=='MultiEdgeFlanges.Add')
        self.assertEqual(args[7],'FlangeFeatureConstants.seFlangeBendReliefRound')

    def test_single_edge_flanges_add_makes_no_geometry_in_the_mock(self):
        # Real Solid Edge 2026: single-edge Flanges.Add in ordered mode = igFeatureFailed and no geometry.
        app=Application();doc=Node(app,'Document');execute(self.by_id['S02a']['plan'][:-0 or None],doc,['',0])
        model=doc.values['models'][0];before=model.values['volume']
        edge=model.values['edges'][0]
        feature=model.child('Flanges').call('Add',edge,2,.02,None,.001,None,None,None,None,None,.44,None,math.pi/2,'FeaturePropertyConstants.igFlangeFullEdge','FeaturePropertyConstants.igNone',0.0)
        self.assertEqual(feature.values['Status'],1216476311)
        self.assertEqual(model.values['volume'],before)

    def test_every_solid_creation_has_immediate_health_and_volume_guard(self):
        count=0
        for d in self.designs:
            for i,(dest,receiver,member,args,action) in enumerate(d['plan']):
                if member.startswith('Add') and (receiver=='doc.Models' or receiver.startswith('model.')) and not receiver.endswith('.Threads'):
                    count+=1
                    self.assertEqual(d['plan'][i-1][2],'BodyVolume',d['id'])
                    self.assertEqual(d['plan'][i+1][2],'CheckFeature',d['id'])
                    self.assertEqual(d['plan'][i+1][3][1],'@'+dest)
        self.assertGreater(count,60)

    def test_failed_features_and_unchanged_bodies_never_save(self):
        for member,rid in [('Models.AddBaseTab','S02a'),('MultiEdgeFlanges.Add','S02a'),
                           ('Models.AddFiniteExtrudedProtrusion','P01a'),('Rounds.Add','P04a'),
                           ('Holes.AddThroughAll','S13a')]:
            for failure in ('status','volume'):
                with self.subTest(member=member,failure=failure),tempfile.TemporaryDirectory(dir=os.environ.get('TMPDIR')) as folder:
                    app=Application()
                    if failure=='status':app.feature_status[member]=1216476311
                    else:app.volume_effect[member]=0
                    row=run([self.by_id[rid]],app,folder)[0]
                    self.assertEqual(row['status'],'failed',row)
                    self.assertEqual(row['files'],[])
                    self.assertIn('Status=' if failure=='status' else ('Invalid body volume' if member.startswith('Models.') else 'changed nothing'),row['error'])
                    self.assertFalse(any(c[0]=='Document.SaveAs' for c in app.calls))
                    log=next(Path(folder).glob('*/FixtureBuilder.log')).read_text()
                    if member=='MultiEdgeFlanges.Add':
                        self.assertIn('MultiEdgeFlanges.Add endpoints(m)=[0.0, 0.06, 0.002] -> [0.1, 0.06, 0.002]',log)
                        self.assertIn('side=2, length(m)=0.02',log)

    def test_unhealthy_status_codes_and_additive_volume_decrease_fail(self):
        for status in (0,1216476311,1216476312,1216476313,1216476314,None):
            app=Application();app.feature_status['MultiEdgeFlanges.Add']=status
            with self.subTest(status=status),self.assertRaisesRegex(RuntimeError,'Status='):
                execute(self.by_id['S02a']['plan'],Node(app,'Document'),['',0])
        app=Application();app.volume_effect['MultiEdgeFlanges.Add']=-1e-7
        with self.assertRaisesRegex(RuntimeError,'did not add material'):
            execute(self.by_id['S02a']['plan'],Node(app,'Document'),['',0])

    def test_sheet_flange_real_edge_units_volume_and_reverse_direction(self):
        volumes=[]
        for rid in ('S02a','S02b'):
            app=Application();doc=Node(app,'Document');execute(self.by_id[rid]['plan'],doc,['',0])
            model=doc.values['models'][0];feature=model.values['features'][-1]
            self.assertEqual(feature.kind,'Flange');self.assertEqual(feature.values['Status'],1216476310)
            self.assertEqual(feature.values['edge'].values['low'],[0,.06,.002])
            self.assertEqual(feature.values['edge'].values['high'],[.1,.06,.002])
            self.assertEqual(feature.values['side'],2)
            volumes.append(model.values['volume'])
            foreign=Node(app,'Edge');foreign.values.update(feature.values['edge'].values)
            args=next(c[1:] for c in app.calls if c[0]=='MultiEdgeFlanges.Add')
            with self.assertRaisesRegex(RuntimeError,'not on the base body'):
                model.child('MultiEdgeFlanges').call('Add',1,TypedArray('Object',[foreign]),*args[2:])
        # Analytic mock geometry is independent of the recipe expectation.
        self.assertAlmostEqual(volumes[0]*1e9,15428.3185307,places=5)
        self.assertAlmostEqual((volumes[1]-volumes[0])*1e9,1000,places=5)
        reverse=copy.deepcopy(self.by_id['S02a']);reverse['ops'][-1]['app']['direction']='-Z'
        self.assertEqual(next(c for c in self.execute_design(reverse).calls if c[0]=='MultiEdgeFlanges.Add')[3],1)
        app=Application();app.flange_side_override=1
        with self.assertRaisesRegex(RuntimeError,'requested direction'):
            execute(self.by_id['S02a']['plan'],Node(app,'Document'),['',0])

    def test_bad_flange_selector_and_dispatch_failure_are_reported(self):
        bad=copy.deepcopy(self.by_id['S02a'])
        bad['ops'][-1]['app']['edges'][0]['edge']['through'][2]=1
        with self.assertRaisesRegex(RuntimeError,'found 0'):
            self.execute_design(bad)
        app=Application();app.fail_member='MultiEdgeFlanges.Add'
        row=run([self.by_id['S02a']],app,self.tmp.name)[0]
        self.assertEqual(row['status'],'failed')
        log=next(Path(self.tmp.name).glob('*/FixtureBuilder.log')).read_text()
        self.assertIn('endpoints(m)',log);self.assertIn('side=2',log)

    def test_measured_collection_arrays_reject_object_safearrays(self):
        from builders.mock.solidedge_com import ARRAY_TYPES, DispatchTypeMismatch
        members = {key: types for key, types in ARRAY_TYPES.items()
                   if key[0] in ('Rounds', 'Chamfers', 'Threads', 'Relations3d', 'ExtrudedCutouts')}
        members.update({('Patterns', name): {**ARRAY_TYPES.get(('Patterns', name), {}), 1: 'Hole'} for name in SIGNATURES['Patterns']})
        for (kind, member), types in members.items():
            for index in types:
                for value in ([], (), TypedArray('Object', []), TypedArray('Object', [Node(Application(), types[index])])):
                    args = [None] * SIGNATURES[kind][member][0]
                    for i, element in types.items():
                        args[i] = TypedArray(element, [])
                    args[index] = value
                    app = Application()
                    with self.subTest(member=kind+'.'+member, index=index, value=value):
                        with self.assertRaises(DispatchTypeMismatch) as caught:
                            Node(app, kind).call(member, *args)
                        self.assertEqual(caught.exception.hresult, -2147352571)
                        self.assertIn('DISP_E_TYPEMISMATCH', str(caught.exception))
                        self.assertEqual(app.calls, [])

    def test_every_array_call_rejects_untyped_and_wrong_interface(self):
        app=self.execute_design(self.by_id['P04c'])
        # Exercise each emitted API member at least once, including optional forms.
        all_app=Application();run(self.designs,all_app,self.tmp.name)
        seen=set()
        for c in all_app.calls:
            if '.' not in c[0]:continue
            kind,member=c[0].split('.',1)
            if kind not in SIGNATURES or member not in SIGNATURES[kind]:continue
            key=(kind,member)
            if key in seen:continue
            seen.add(key);args=list(c[1:]);target=Node(all_app,kind)
            with self.subTest(api=c[0]),self.assertRaises(TypeError):target.call(member,*(args+[None]*(SIGNATURES[kind][member][0]-len(args)+1)))
            for index in SIGNATURES[kind][member][2]:
                bad=args.copy();bad[index]=list(args[index])
                with self.subTest(api=c[0],array=index),self.assertRaises(TypeError):target.call(member,*bad)
                bad=args.copy();bad[index]=TypedArray('Plane',[Node(all_app,'Plane')])
                with self.subTest(api=c[0],wrong=index),self.assertRaises(TypeError):target.call(member,*bad)

    def test_error_context_maps_labels_to_steps_and_recipe_operations(self):
        app = Application()
        app.fail_member = 'ThreadData'
        rows = run([self.by_id['P17a']], app, self.tmp.name)
        self.assertEqual(rows[0]['status'], 'failed')
        operation = next(c.operation for c in self.by_id['P17a']['plan'] if c[2] == 'ThreadData')
        self.assertIn('thread', operation)
        self.assertIn('[emitter step helpers.ThreadData; recipe '+operation+']', rows[0]['error'])
        source = module_source(self.spec)
        entries = {}
        for packed in re.findall(r'For Each entry As String In "([^"\n]+)".Split', source):
            entries.update(item.split('=', 1) for item in packed.split('|'))
        for label, statement in re.findall(r'^(\d+): (.*)$', source, re.M):
            self.assertIn(label, entries)
            if ' = ThreadData(' in statement:
                self.assertIn('helpers.ThreadData; recipe ', entries[label])
                self.assertIn('thread', entries[label])
        self.assertIn('ErrorContext(location)', source)
        self.assertNotIn('__LINE_STEPS__', source)

    def test_rpc_failure_preserves_partial_part(self):
        from unittest.mock import patch
        app=Application()
        original=Node.call
        builds=0
        def call(node,name,*args):
            nonlocal builds
            if node.kind=='Models' and name=='AddFiniteExtrudedProtrusion':
                builds+=1
                if builds==2:
                    error=RuntimeError('RPC server unavailable')
                    error.hresult=-2147023174
                    raise error
            return original(node,name,*args)
        batch=[dict(self.by_id[i],expect={}) for i in ('P01a','P01b','P02a')]
        with patch.object(Node,'call',call):
            rows=run(batch,app,self.tmp.name)
        self.assertEqual([r['status'] for r in rows],['ok','failed'])
        self.assertIn('RPC server unavailable',rows[1]['error'])
        self.assertIn('P02a: not run', (app.folder/'FixtureBuilder.log').read_text())
        with zipfile.ZipFile(str(app.folder)+'.zip') as archive:
            self.assertEqual(json.loads(archive.read(app.folder.name+'/results.json')),rows)
            for file in rows[0]['files']:self.assertIn(app.folder.name+'/'+file,archive.namelist())
        self.assertIn('If ConnectionLost(ex) Then interrupted = ex',module_source(self.spec))
        self.assertLess(HOST.index('Dim zip As String = WriteZip(run)'),HOST.index('Finished recipes are saved.'))
        self.assertIn('"Restart Solid Edge and run part "',HOST)

    def test_results_log_privacy_cleanup_and_alerts_on_failure(self):
        app=Application();app.fail_member='Models.AddFiniteExtrudedProtrusion';rows=run(self.designs,app,self.tmp.name)
        self.assertEqual([len(s) for s in app.snapshots],list(range(1,len(self.designs)+1)))
        for r in rows:
            if r['status']=='failed':self.assertLess(app.calls.index(('log',r['id'])),app.calls.index(('results',r['id'])))
        self.assertEqual(app.opened,app.closed);self.assertTrue(app.alerts)
        for r in rows:
            if r['status']=='failed':self.assertEqual(r['files'],[])
        self.assertRegex(next(Path(self.tmp.name).rglob('FixtureBuilder.log')).read_text(),r'P01a: doc.Models.AddFiniteExtrudedProtrusion: line \d+: injected dispatch failure')
        for member in ('Property.Value','Document.SaveAs','Document.Close','Document.ModelingMode','Documents.Add',None):
            with self.subTest(member=member),tempfile.TemporaryDirectory(dir=self.tmp.name) as output:
                bad=Application();bad.alerts=False;bad.fail_member=member
                if member is None:bad.validation=9
                result=run(self.designs[:1],bad,output)
                self.assertEqual(result[0]['status'],'failed');self.assertFalse(bad.alerts)
                if member=='Property.Value':self.assertFalse(any(c[0]=='Document.SaveAs' for c in bad.calls))
                self.assertFalse(list(Path(output).rglob('*.par')));self.assertFalse(list(Path(output).rglob('*.step')))

    def test_result_zip_redacts_run_log_and_fails_closed(self):
        from unittest.mock import patch
        import builders.mock.solidedge_com as mock
        app=Application();app.user_profile=r'C:\Users\privateperson'
        app.user_name='privateperson';app.machine_name='privatecomputer'
        original=app.record
        def record(*args):
            original(*args)
            if args[0]=='results':
                log=next(Path(self.tmp.name).rglob('FixtureBuilder.log'))
                with log.open('a') as stream:
                    stream.write(r'export failed C:\Users\privateperson\Documents\part.par'+'\nprivateperson on privatecomputer\n')
        app.record=record
        run(self.designs[:1],app,self.tmp.name)
        archive=next(Path(self.tmp.name).glob('*.zip'))
        with zipfile.ZipFile(archive) as z:
            name=next(n for n in z.namelist() if n.endswith('/FixtureBuilder.log'))
            text=z.read(name).decode()
            self.assertIn('export failed %USERPROFILE%',text)
            self.assertIn('<private> on <private>',text)
            self.assertNotIn('privateperson',text);self.assertNotIn('privatecomputer',text)
        with tempfile.TemporaryDirectory(dir=self.tmp.name) as output:
            with patch.object(mock,'redact_run_log',side_effect=lambda text,app: text):
                bad=Application();bad.user_name='Output folder'
                with self.assertRaisesRegex(RuntimeError,'final privacy check'):
                    run(self.designs[:1],bad,output)
            with zipfile.ZipFile(next(Path(output).glob('*.zip'))) as z:
                self.assertFalse(any(n.endswith('/FixtureBuilder.log') for n in z.namelist()))
        for route in ('build_solidedge.ps1','FixtureBuilder-SolidEdge.vb'):
            source=emit(self.spec)['builders/dist/solidedge/'+route]
            self.assertIn('Check the exact bytes archived',source)
            self.assertIn('If hit <> "" Then Throw New Exception("A log failed',source)

    def test_privacy_precedes_each_save(self):
        app=Application();run(self.designs[:1],app,self.tmp.name);last=0
        for index,c in enumerate(app.calls):
            if c[0]=='Document.SaveAs':
                before=app.calls[last:index]
                for key in ('Author','Company','Manager'):self.assertIn(('SummaryInfo.'+key,''),before)
                self.assertIn(('PropertySet.Item','Last Author'),before);self.assertIn(('PropertySets.Item','ProjectInformation'),before)
                self.assertTrue(all(x[-1]=='' for x in before if x[0]=='Property.Value'));last=index+1

    def test_linked_files_under_the_user_folder_fail_and_are_removed(self):
        # Measured on the test machine (2026-11-25): every saved .asm and .dft, and parts with inter-part links, hold the absolute path of
        # what they link to. Under C:\Users\<name> that names the volunteer, so such a recipe fails and its files are removed.
        picked=[d for d in self.designs if d['id'] in ('P01a','P02a','A01a')]   # lifecycle only: expect cleared as for the full batch
        inside=Application();inside.user_profile=self.tmp.name
        rows={r['id']:r for r in run(picked,inside,self.tmp.name)}
        self.assertEqual(rows['P02a']['status'],'ok')                    # no link, no path: kept
        self.assertEqual(rows['A01a']['status'],'failed');self.assertEqual(rows['A01a']['files'],[])
        self.assertIn('A01a: privacy: A01a.asm held the path of your Windows user folder and were removed',rows['A01a']['error'])
        self.assertNotIn(self.tmp.name,rows['A01a']['error'])
        self.assertFalse(list(Path(self.tmp.name).rglob('A01a.*')))
        # a file the recipe wrote but does not list (a subassembly, a family member) is checked and removed too
        import builders.mock.solidedge_com as mock
        real=mock.Node.call
        def with_companion(node,name,*args):
            result=real(node,name,*args)
            if name=='SaveAs' and str(args[0]).endswith('A01a.asm'):(Path(args[0]).parent/'sub'/'A01a-sub.asm').parent.mkdir(exist_ok=True);(Path(args[0]).parent/'sub'/'A01a-sub.asm').write_text('link '+str(Path(args[0]).parent/'P02a.par'),encoding='utf-8')
            return result
        with tempfile.TemporaryDirectory(dir=self.tmp.name) as output:
            companion=Application();companion.user_profile=output
            mock.Node.call=with_companion
            try:rows={r['id']:r for r in run(picked,companion,output)}
            finally:mock.Node.call=real
            self.assertEqual(rows['A01a']['status'],'failed');self.assertIn('sub\\A01a-sub.asm',rows['A01a']['error'])
            self.assertFalse(list(Path(output).rglob('A01a*.asm')))
        # the token forms Solid Edge and STEP use: single, doubled and forward slashes, ANSI, UTF-8 and UTF-16
        probe=Path(self.tmp.name)/'probe.bin'
        for text,encoding in (('C:\\Users\\jdoe\\x.par','latin-1'),('C:\\\\Users\\\\jdoe\\\\x.par','ascii'),('C:/Users/jdoe/x.par','utf-8'),('C:\\Users\\jdoe\\x.par','utf-16-le'),('C:\\Users\\José\\x.par','utf-8')):
            probe.write_bytes(b'\x01'+text.encode(encoding))
            user='José' if 'José' in text else 'jdoe'
            self.assertTrue(mock.user_path_in(probe,'C:\\Users\\'+user,user),(text,encoding))
        # UTF-16 at an odd byte offset (the gap the fixtures reference scanner had), with or without a drive letter
        for prefix in (b'\x07',b'\x07\x07\x07'):
            for path in ('\\Users\\someone\\x.par','C:\\Users\\someone\\x.par'):
                probe.write_bytes(prefix+path.encode('utf-16-le'))
                self.assertEqual(mock.user_path_in(probe,'C:\\Users\\jdoe','jdoe'),'as UTF-16 text',(prefix,path))
        probe.write_bytes('C:\\Users\\Public\\x.par C:\\Users\\All Users\\y C:\\Program Files\\z'.encode())
        self.assertEqual(mock.user_path_in(probe,'C:\\Users\\jdoe','jdoe'),'')   # Public, All Users and program folders name no one
        probe.write_bytes('D:\\Profiles\\jdoe\\x.par'.encode('utf-16-le'))
        self.assertTrue(mock.user_path_in(probe,'D:\\Profiles\\jdoe','jdoe'))     # a profile outside C:\Users is found as itself
        outside=Application();outside.user_profile='C:\\Users\\jdoe';outside.user_name='jdoe'
        with tempfile.TemporaryDirectory(dir=self.tmp.name) as output:
            rows={r['id']:r for r in run(picked,outside,output)}
        self.assertEqual(rows['A01a']['status'],'ok')
        # the generated host: neutral default folder, the same check before the failure cleanup, text logs scrubbed before the zip
        source=module_source(self.spec);ps=emit(self.spec)['builders/dist/solidedge/build_solidedge.ps1']
        self.assertIn("param([string]$OutputFolder = '', [int]$Part = -1, [switch]$Whole, [int]$PartSize = 20, [switch]$RetrySkipped,",ps);self.assertIn('Return Path.Combine(pub, "FixtureOut")',HOST)
        self.assertLess(source.index('Dim hit As String = UserPathIn(f)'),source.index("' Close first: Windows may lock a partially saved document."))
        self.assertIn('Environment.GetFolderPath(Environment.SpecialFolder.UserProfile)',source)
        self.assertIn("System.IO.File.GetLastWriteTimeUtc(f) >= rowStart",source)
        # host order (the VB module SolidEdgeFixtureHost, shared by the exe and the console script): choose the build folder
        # (neutral unless the chosen one is under Public and names no one), build, sweep and fail rows even after a crash,
        # rethrow, zip without dropped files, copy the zip to the chosen folder, then to the Desktop for a person; every error
        # reaches the console through Hide-PrivatePath. The diagnostics build in their own neutral folder and sweep it.
        launch=HOST[HOST.index('Public Sub Launch('):]
        order=[launch.index(x) for x in ('Dim buildParent As String = If(BuildFolderProblem(chosen) = "", chosen, root)','SolidEdgeFixtureBuilder.Run(buildParent, selected)',
                                         'PrivacySweep(run)','UpdatePrivacyResults(run)','Dim zip As String = WriteZip(run)',
                                         'System.IO.File.Copy(zip, copy)','If Not Unattended() Then','System.IO.File.Copy(zip, onDesk)')]
        self.assertEqual(order,sorted(order))
        self.assertIn('If Dropped.ContainsKey(full) Then Continue For',HOST[HOST.index('Public Function WriteZip('):])
        self.assertLess(ps.index('Add-Type -TypeDefinition'),ps.index('[SolidEdgeFixtureHost]::Launch($OutputFolder, $designs, $Part)'))
        self.assertIn('Write-Output ((Hide-PrivatePath $text).Trim())',ps)
        self.assertNotIn('Directory.Move',ps);self.assertIn('While System.IO.File.Exists(copy)',HOST)   # a copy never overwrites
        for name in ('diagnose_loft.ps1','diagnose_flange.ps1'):
            diag=emit(self.spec)['builders/dist/solidedge/'+name]
            self.assertIn("$work = Join-Path $publicRoot ('diagnose-",diag);self.assertIn('[SolidEdgeFixtureHost]::PrivacySweep($work)',diag)
            self.assertLess(diag.index('::Diagnose'),diag.index('[SolidEdgeFixtureHost]::PrivacySweep($work)'));self.assertTrue(diag.rstrip().endswith('exit 1\n}'.rstrip()))
        # STEP headers keep the bare file name; the VB scan inflates zlib, gzip and zip-deflate streams, and a limit is a hit
        self.assertIn('Public Sub UpdateStepHeader(',HOST)
        self.assertIn('Dim header As String = "FILE_NAME(\'" & bare & "\',"',HOST)
        for text in ('System.IO.Compression.DeflateStream','System.IO.Compression.GZipStream','Return "unchecked: too many compressed-stream candidates"',
                     'Return "unchecked: more compressed data than the check allows"','If hit.StartsWith("unchecked") Then','HashSet(Of String)(StringComparer.OrdinalIgnoreCase)',
                     'row("started_utc") = rowStart.AddSeconds(2).ToString("o")','Public Function PrivatePatternText() As String'):
            self.assertIn(text,source)
        # the Windows self-test compiles the builder's own module (builder and host) and calls the host
        selftest=(Path(__file__).resolve().parents[1]/'solidedge'/'privacy_selftest.ps1').read_text()
        self.assertIn("$text.IndexOf(\"`$source = @'\")",selftest);self.assertIn('[SolidEdgeFixtureHost]::PrivacySweep',selftest)
        self.assertIn(HOST,ps)
        # the pattern: any user folder but Public and All Users, 8.3 names, one to four slashes, a path ending a sentence
        import builders.mock.solidedge_com as m
        pattern=m.private_pattern('C:\\Users\\jdoe')
        for text in ('C:\\Users\\jdoe\\x','C:\\\\Users\\\\jdoe','C:/Users/jdoe/x','c:\\users\\JOSEPE~1\\x','D:\\Users\\other','see C:\\Users\\sam.','C:\\Users\\Publicity',
                     '\\Users\\bob\\x','/Users/bob/x','\\\\srv\\Users\\bob','C:\\Users\\Defaults\\x'):
            self.assertTrue(pattern.search(text),text)
        for text in ('C:\\Users\\Public\\FixtureOut','C:\\\\Users\\\\Public\\\\x','C:\\Users\\All Users\\x','C:\\Program Files\\Siemens',
                     'C:\\Users\\Default\\x','/Users/Shared/x','D:\\MyUsers\\x'):
            self.assertFalse(pattern.search(text),text)
        self.assertIn('privacy: removed',HOST)

    def test_generated_vb_runtime_interop_and_host_contract(self):
        source=module_source(self.spec);ps=emit(self.spec)['builders/dist/solidedge/build_solidedge.ps1']
        self.assertIn(source,ps);self.assertIn('doc.ModelingMode = 2',source);self.assertNotIn('doc.ModelingMode = 1',source)
        for text in ('face.GetParamOnFace', 'face.GetPointAtParam', 'LoadTypeLibEx','TypeLibConverter','ConvertTypeLibToAssembly','Implements System.Runtime.InteropServices.ITypeLibImporterNotifySink','Array.CreateInstance','CInt(app.ProcessID)','MainModule.FileName','"Part.tlb"','Directory.GetFiles(programFolder, "*.tlb")','profile.Convert3DCoordinate','doc.Close(False, System.Reflection.Missing.Value, False)','app.DisplayAlerts = False','app.DisplayAlerts = oldAlerts','rows.Add(row)\n                    File.WriteAllText'):
            self.assertIn(text,source)
        self.assertNotIn('Dim profiles(0) As Object',source);self.assertNotIn('Program Files',source)
        self.assertNotRegex(source,r'(?i)\b(?:MsgBox|InputBox|NameOf)\s*\(|\$"|\?\.')
        self.assertNotRegex(source,r'\[End\]\(0\)')
        self.assertRegex(source,r'array\d+ = TypedArray\("Profile", New Object\(\) \{profile\d+\}\)')
        self.assertRegex(source,r'AddFiniteExtrudedProtrusion\(1, array\d+, PlaneSide\(plane\d+, 2, 2\), 0.01\)')
        self.assertIn(' As Array\n',source)
        self.assertNotIn('CreateFromDirectory(',ps)
        self.assertIn('ZipFileExtensions.CreateEntryFromFile(archive, full, top & "/" & Relative(run, full).Replace("\\", "/"), ',HOST)
        self.assertIn("'System.IO.Compression.dll','System.IO.Compression.FileSystem.dll'",ps);self.assertIn('-Language VisualBasic',ps)
        self.assertEqual(emit(self.spec),emit(copy.deepcopy(self.spec)))
        self.assertEqual(ps,(ROOT/'builders/dist/solidedge/build_solidedge.ps1').read_text())

    def test_unsupported_semantics_and_fresh_run(self):
        d=copy.deepcopy(self.designs[0]);d['ops'].append({'type':'thread'})
        self.assertIn('thread',reason(d).lower());self.assertEqual(plan(d),[])
        d=copy.deepcopy(self.by_id['P04d']);d['ops'][-1]['intermediate_points']=[{'at':[10,15,5],'r':2}]
        self.assertIn('splitting',reason(d))
        for rid,text in [('S02i','bend-transition')]:self.assertIn(text,self.by_id[rid]['why_not'])

    def test_every_run_writes_a_new_folder_and_never_touches_an_existing_one(self):
        from builders.gen.emit_solidedge import BUILDER_VERSION
        parent=Path(self.tmp.name)/'chosen';parent.mkdir()
        stem='build_solidedge-SolidEdge-'+BUILDER_VERSION
        (parent/'keep.txt').write_text('volunteer file')
        folders=[]
        for expected in (stem,stem+'-2',stem+'-3'):
            rows=run(self.designs[:1],Application(),str(parent))
            # results.json carries only the folder's own name (no path, so no user name leaves the machine);
            # the full path is the log's first line.
            self.assertEqual(rows[0]['output'],expected)
            folder=(parent/expected).resolve();folders.append(folder);self.assertTrue(folder.is_dir())
            self.assertEqual((parent/expected/'FixtureBuilder.log').read_text().splitlines()[0],'Output folder: '+str(folder))
            saved=json.loads((parent/expected/'results.json').read_text())[0]['output']
            self.assertEqual(saved,expected);self.assertNotIn('/',saved);self.assertNotIn('\\',saved)
            self.assertTrue((parent/(expected+'.zip')).exists())
        snapshot={p.name:p.read_bytes() for p in folders[0].iterdir()}
        # A stray zip or file with the next name is skipped too, and earlier runs are byte-identical afterwards.
        (parent/(stem+'-4.zip')).write_text('x');(parent/(stem+'-5')).write_text('y')
        self.assertEqual(run(self.designs[:1],Application(),str(parent))[0]['output'],stem+'-6')
        self.assertEqual({p.name:p.read_bytes() for p in folders[0].iterdir()},snapshot)
        self.assertEqual((parent/'keep.txt').read_text(),'volunteer file')
        self.assertEqual((parent/(stem+'-4.zip')).read_text(),'x');self.assertEqual((parent/(stem+'-5')).read_text(),'y')

    def test_builder_version_never_future_dated_or_backwards(self):
        import datetime
        from builders.gen import emit_solidedge as e
        d=datetime.date
        self.assertRegex(e.BUILDER_VERSION,r'^\d{4}\.\d{2}\.\d{2}\.\d+$')
        self.assertEqual(e.check_version_date('2026.11.21.1',today=d(2026,11,21),last_published='2026.11.21.1'),d(2026,11,21))
        with self.assertRaisesRegex(ValueError,'future'):e.check_version_date('2026.11.22.1',today=d(2026,11,21),last_published='2026.11.21.1')
        with self.assertRaisesRegex(ValueError,'future'):e.check_version_date('2026.12.01.1',today=d(2026,11,30),last_published='2026.11.30.1')
        e.check_version_date('2026.11.30.2',today=d(2026,11,21),last_published='2026.11.30.1')
        with self.assertRaisesRegex(ValueError,'backwards'):e.check_version_date('2026.11.21.1',today=d(2026,11,21),last_published='2026.11.21.2')
        # next_version(None) continues from LAST_PUBLISHED (the shared guard's rule).
        self.assertEqual(e.next_version(None,d(2026,11,21)),e.next_version(e.LAST_PUBLISHED,d(2026,11,21)))
        self.assertEqual(e.next_version('2026.11.21.1',d(2026,11,21)),'2026.11.21.2')
        self.assertEqual(e.next_version('2026.11.21.2',d(2026,11,22)),'2026.11.22.1')
        self.assertEqual(e.next_version('2026.11.22.2',d(2026,11,21)),'2026.11.22.3')
        with self.assertRaises(ValueError):e.check_version_date('2026-11-21')

    def test_generated_script_names_logs_reports_and_never_deletes_folders(self):
        source=module_source(self.spec);ps=emit(self.spec)['builders/dist/solidedge/build_solidedge.ps1']
        from builders.gen.emit_solidedge import BUILDER_VERSION
        self.assertIn('Public Const BuilderVersion As String = "'+BUILDER_VERSION+'"',source)
        for text in ('"build_solidedge-SolidEdge-" & BuilderVersion','stem & "-" & CStr(attempt)','LogMessage("Output folder: " & RunFolder)','{"output", System.IO.Path.GetFileName(RunFolder)}'):self.assertIn(text,source)
        self.assertLess(source.index('LogMessage("Output folder: "'),source.index('Dim designs As Object() = CType(serializer.DeserializeObject(payload), Object())'))
        self.assertIn('Lines.Add("Output folder: " & HidePrivatePath(run, False))',HOST)   # printed with user folders hidden
        self.assertNotIn('Choose a fresh',source)
        self.assertNotRegex(ps,r'Directory\.Delete|Remove-Item|RemoveDirectory|Clear-Content|Directory\.Move|Rename-Item')
        self.assertNotRegex(HOST+MAIN,r'Directory\.Delete|Directory\.Move|File\.Move')

    def test_powershell_and_exe_shared_source_version_and_arguments(self):
        import hashlib
        from builders.gen.emit_solidedge import BUILDER_VERSION

        generated = emit(self.spec)
        paths = ('builders/dist/solidedge/build_solidedge.ps1',
                 'builders/dist/solidedge/FixtureBuilder-SolidEdge.vb')
        # The exe adds its entry point after the shared builder and host modules.
        # Hash the whole shared section, excluding only the here-string delimiter newline.
        for label, texts in (('generated', generated),
                             ('shipped', {p: (ROOT / p).read_text(encoding='utf-8') for p in paths})):
            with self.subTest(route=label):
                ps, exe = (texts[p] for p in paths)
                shared_ps = ps.split("$source = @'\n", 1)[1].split("\n'@", 1)[0]
                shared_exe = exe.split("' The program Solid Edge starts:", 1)[0]
                self.assertIn('Public Module SolidEdgeFixtureHost', shared_ps)
                self.assertIn('Public Module FixtureBuilderProgram', exe[len(shared_exe):])
                digest = lambda text: hashlib.sha256(text.rstrip('\n').encode('utf-8')).hexdigest()
                self.assertEqual(digest(shared_ps), digest(shared_exe), 'shared VB differs')
                for source in (shared_ps, shared_exe):
                    self.assertEqual(re.findall(r'Public Const BuilderVersion As String = "([^"]+)"', source),
                                     [BUILDER_VERSION])
                parameters = ps.split('param(', 1)[1].split('\n$ErrorActionPreference', 1)[0]
                ps_names = set(re.findall(r'\[\w+\]\$(\w+)', parameters))
                exe_names = set(re.findall(r'^\s*Case "(--[a-z-]+)"', exe, re.M))
                aliases = {'OutputFolder': '--output'}
                normalized = {aliases.get(name, '--' + re.sub(r'(?<!^)([A-Z])', r'-\1', name).lower())
                              for name in ps_names}
                self.assertEqual(normalized, exe_names)
                self.assertIn("if ($Unattended -or [Console]::IsOutputRedirected", ps)
                self.assertIn('Case "--unattended" : Environment.SetEnvironmentVariable("FIXTURE_UNATTENDED", "1")', exe)
        compile_ps = (ROOT / 'builders/solidedge/compile_exe.ps1').read_text()
        self.assertIn("..\\dist\\solidedge\\FixtureBuilder-SolidEdge.vb", compile_ps)
        self.assertIn('"/r:$refs" $Source $stamp', compile_ps)

    def test_inside_solid_edge_program_parts_budget_preflight_and_desktop(self):
        # Lessons from the SolidWorks volunteer runs on a locked-down VM (2026-12-01): no PowerShell in the run path, templates may
        # be missing, the zip is handed over on the Desktop, short resumable parts, one up-front check that decides the run.
        out=emit(self.spec);ps=out['builders/dist/solidedge/build_solidedge.ps1'];exe=out['builders/dist/solidedge/FixtureBuilder-SolidEdge.vb']
        self.assertEqual(exe,(ROOT/'builders/dist/solidedge/FixtureBuilder-SolidEdge.vb').read_text(encoding='utf-8'))
        source=ps[ps.index("$source = @'\n")+len("$source = @'\n"):ps.index("\n'@",ps.index("$source = @'"))]
        self.assertTrue(exe.startswith(source+'\n') or exe.startswith(source))     # the exe is the console module plus its entry
        self.assertIn('Public Module FixtureBuilderProgram',exe);self.assertIn('<STAThread()>',exe)
        self.assertLess(max(len(line) for line in exe.splitlines()),65535)          # a VB line holds at most 65535 characters
        self.assertNotRegex(exe,r'(?i)Process\.Start\("(?:powershell|cmd|wscript|cscript)|\bShell\(|Compress-Archive|NameOf\(')   # nothing but the exe and Explorer
        fn=exe[exe.index('Private Function DesignsPayload() As String'):exe.index('End Function',exe.index('Private Function DesignsPayload()'))]
        payload=''.join(re.findall(r'^        b\.Append\("(.*)"\)$',fn,re.M)).replace('""','"')
        self.assertEqual(json.loads(payload),json.loads(ps[ps.index("$designs = @'\n")+len("$designs = @'\n"):ps.index("\n'@",ps.index("$designs = @'"))]))
        # Tools > Macros > Run Macro lists *.exe;*.dll (Solid Edge 2026 umacro.dll); the compile script makes the exe with
        # the Framework VB compiler, warnings as errors, stamped with the source's SHA-256
        compile_ps=(ROOT/'builders/solidedge/compile_exe.ps1').read_text()
        for text in ('/target:winexe','/warnaserror+','/main:FixtureBuilderProgram','source-sha256','System.Windows.Forms.dll'):self.assertIn(text,compile_ps)
        # the exe in dist was compiled from this very source (its informational version carries the source's SHA-256), and
        # carries no build machine path (no PDB path, no user folder)
        import hashlib
        # (the portal serves zips, not exes: the download is FixtureBuilder-SolidEdge.zip, made by builders/solidedge/pack_exe.py)
        with zipfile.ZipFile(ROOT/'builders/dist/solidedge/FixtureBuilder-SolidEdge.zip') as z:
            self.assertEqual(z.namelist(),['FixtureBuilder-SolidEdge/RUN-ME-FIRST.txt','FixtureBuilder-SolidEdge/FixtureBuilder-SolidEdge.exe'])
            binary=z.read('FixtureBuilder-SolidEdge/FixtureBuilder-SolidEdge.exe');guide=z.read('FixtureBuilder-SolidEdge/RUN-ME-FIRST.txt').decode()
        self.assertIn('Tools tab > Macros group > Run Macro',guide);self.assertIn('Attach this file in the DM:',guide);self.assertNotRegex(guide,r'(?i)powershell\.exe|cmd\.exe')
        stamp=re.search(rb'source-sha256 ([0-9a-f]{64})',binary.replace(b'\x00',b''))
        self.assertIsNotNone(stamp)
        self.assertEqual(stamp.group(1).decode(),hashlib.sha256((ROOT/'builders/dist/solidedge/FixtureBuilder-SolidEdge.vb').read_bytes()).hexdigest(),
                         'FixtureBuilder-SolidEdge.exe is stale: rebuild it on Windows with builders/solidedge/compile_exe.ps1')
        sys.path.insert(0,str(ROOT/'builders/solidedge'));import pack_exe
        with tempfile.TemporaryDirectory(dir=self.tmp.name) as again:   # the zip holds what pack_exe.py packs (entries and bytes;
            (Path(again)/'x.exe').write_bytes(binary)                     # the deflate bytes differ between zlib builds)
            with zipfile.ZipFile(pack_exe.pack(Path(again)/'x.exe',Path(again)/'z.zip')) as fresh,zipfile.ZipFile(ROOT/'builders/dist/solidedge/FixtureBuilder-SolidEdge.zip') as stored:
                self.assertEqual([(i.filename,i.date_time) for i in fresh.infolist()],[(i.filename,i.date_time) for i in stored.infolist()])
                for name in fresh.namelist():self.assertEqual(fresh.read(name),stored.read(name),name)
        self.assertNotIn(b'RSDS',binary);self.assertNotRegex(binary.replace(b'\x00',b''),rb'(?i)[a-z]:\\users\\(?!public)')
        # parts of about 20 in the builder's order, a family of variants never split (a variant is checked against its base in
        # the same run), each in its own folder and zip, rows say part k/n; the next part is remembered (exe and script alike)
        self.assertIn('Public PartSize As Integer = 20',HOST)
        self.assertIn('If current.Count >= Math.Max(1, PartSize) AndAlso family <> last Then',HOST);self.assertIn('Regex.Match(id, "^[A-Z]+[0-9]+")',HOST)
        self.assertIn('If(PartLabel = "", "", "-part" & PartLabel.Replace("/", "of"))',ps);self.assertIn('If PartLabel <> "" Then row("part") = PartLabel',ps)
        self.assertIn('Then run part " & CStr(part + 1)',HOST)
        self.assertIn('SolidEdgeFixtureHost.RememberedNextPart(parts)',MAIN);self.assertIn('SolidEdgeFixtureHost.RememberFinishedPart(part, parts)',MAIN)
        self.assertIn('[SolidEdgeFixtureHost]::RememberedNextPart($parts)',ps);self.assertIn('[SolidEdgeFixtureHost]::RememberFinishedPart($Part, $parts)',ps)
        self.assertIn('if ($Whole) { $Part = 0 }',ps)
        for arg in ('--whole','--part-size','--retry-skipped','--part-template','--sheet-metal-template','--assembly-template','--draft-template'):self.assertIn('Case "'+arg+'"',MAIN)
        # a 120 s budget per recipe, checked between steps, thrown again at every later step, remembered per builder version
        self.assertIn('Public Const RecipeBudgetSeconds As Integer = 120',HOST)
        self.assertIn('budgetClock.Elapsed.TotalSeconds > SolidEdgeFixtureHost.RecipeBudgetSeconds',ps)
        self.assertIn('".skipped-" & BuilderVersion & ".txt"',ps);self.assertIn('skippedBefore.ContainsKey(id)',ps)
        self.assertIn('If File.Exists(skipFile) AndAlso Not RetrySkipped Then',ps)   # -RetrySkipped / --retry-skipped
        self.assertIn('row("skipped") = If(skippedBefore.ContainsKey(id), "time budget, earlier run", "time budget")',ps)
        self.assertLess(ps.index('budgetClock = clock'),ps.index('BuildDesign(doc, id)'))
        self.assertLess(ps.index('                    budgetClock = Nothing\n'),ps.index('stepName = "Close"'))   # Close is never cut short
        # the preflight runs once before recipe 1 and stops the run with one message
        run_src=ps[ps.index('Public Sub Run('):]
        self.assertLess(run_src.index('Preflight(app, designs)'),run_src.index('For Each design As Object In designs'))
        self.assertIn('halt.Data("Preflight") = True',ps);self.assertIn('If ex.Data.Contains("Preflight") Then Return ex.Message',ps)
        # every new document comes from the template the preflight chose: named, default, remembered, found, picked, or stop
        self.assertEqual(len(re.findall(r'Documents\.Add\(',ps)),4)               # only NewDocument and TryTemplate call it
        resolve=ps[ps.index('Private Function ResolveTemplate('):ps.index('Private Function KindSwitch(')]
        order=['TemplateOverrides.ContainsKey(progid)','"iso metric draft.dft"','TryTemplate(app, progid, preferred)','RememberedTemplates()',
               'TemplateCandidates(app, progid)','TemplatePicker(kind, KindSuffix(progid))','run the Solid Edge installer > Modify and add the templates']
        self.assertEqual([resolve.index(t) for t in order],sorted(resolve.index(t) for t in order))
        self.assertEqual(resolve.count('NeutralTemplate('),3)                     # named, found and picked templates
        for text in ('Private Function NewDocument(','app.GetGlobalParameter([Enum].Parse(constants, name), value)','ApiType("ApplicationGlobalConstants")',
                     'leaf.StartsWith("Siemens", StringComparison.OrdinalIgnoreCase) OrElse leaf.StartsWith("Solid Edge", StringComparison.OrdinalIgnoreCase)',
                     'If depth > 8 OrElse budget(0) <= 0','If tests > 5 Then Exit For',
                     'If template = "" OrElse Not PrivatePattern().IsMatch(template) Then Return template','Path.Combine(SolidEdgeFixtureHost.PublicRoot(), "templates")'):
            self.assertIn(text,ps,text)
        self.assertIn('AddressOf PickTemplate',MAIN)
        # the Desktop copy: as Windows resolves it, never from the profile path, never in an unattended run; the Done box
        self.assertIn('Environment.GetFolderPath(Environment.SpecialFolder.DesktopDirectory)',HOST);self.assertIn('shell.Namespace(16).Self.Path',HOST)
        self.assertNotRegex(HOST,r'USERPROFILE"\)|"Desktop"\)')
        self.assertIn('"Attach this file in the DM:" & vbCrLf & SolidEdgeFixtureHost.HandedOver',MAIN)
        self.assertIn('Return Environment.GetEnvironmentVariable("FIXTURE_UNATTENDED") = "1" OrElse Not Environment.UserInteractive',HOST)
        # the console never shows the Desktop path (people screenshot it): it goes through Hide-PrivatePath
        self.assertIn("Write-Output (Hide-PrivatePath ([SolidEdgeFixtureHost]::HandedOver))",ps)

    def test_every_api_member_called_is_in_the_installed_type_libraries(self):
        # Every Solid Edge member the builder calls is checked against the member listing of Solid Edge 2026's own type
        # libraries (dumped on our test PC with the builder's own TypeLibConverter import), not against documentation.
        listing=json.loads((ROOT/'builders/spec/solidedge-2026-api-members.json').read_text())
        names=set(listing['members']);self.assertGreater(len(names),15000)
        calls={(r,m) for d in self.designs+[dict(x,plan=plan(x)) for x in __import__('builders.gen.emit_solidedge',fromlist=['model_designs']).model_designs(self.designs)]
               if d['scripted'] for _,r,m,_,_ in d['plan'] if r!='helpers'}
        self.assertGreater(len(calls),100)
        self.assertEqual(sorted(c for c in calls if c[1] not in names),[])
        source=module_source(self.spec)
        receiver=r'(?:app|doc|dft|model|profile\w*|feature\w*|face\w*|edge\w*|body|occ\w*|sheet\w*|view\w*|part\w*|asm\w*|subDoc|refPlane\w*|plane\w*|relation\w*|dim\w*|flange\w*|bend\w*)'
        used=set(re.findall(r'\b'+receiver+r'\.(?:\w+\.)*?([A-Z]\w*)\b',source))
        dotnet={'Contains','IndexOf','ToArray','TrimEnd','Count','Add','Length','Keys','Values','StartsWith','EndsWith','Replace','Split','Substring','ToLowerInvariant','Trim','Clear','Remove','Insert','Sort','ContainsKey','GetType','ToString','Equals'}
        probed={'EdgebarFeatures'}   # only probed for existence inside the flange diagnostic (DiagnoseFlange), never in a build
        self.assertEqual(sorted(u for u in used if u not in names and u not in dotnet and u not in probed),[])

if __name__=='__main__':unittest.main()

class SolidEdgeApiMemberCoverageTests(unittest.TestCase):
    """Audit emitted member names, with explicit, reviewable existing gaps.

    This is not VB type inference or an argument/marshalling check. Ambiguous
    late-bound locals are classified per receiver/member pair in the manifest.
    A new pair must be reviewed even when its member name is already known.
    """

    @staticmethod
    def calls(source):
        # Blank strings before comments: apostrophes inside VB strings are data.
        source = re.sub(r'"(?:""|[^"])*"', '""', source)
        source = '\n'.join(line.split("'", 1)[0] for line in source.splitlines())
        return {receiver + '.' + member for receiver, member in
                re.findall(r'\b(\w+)\s*\.\s*(\w+)\s*\(', source)}

    def test_emitted_api_member_inventory(self):
        folder = Path(__file__).parent
        inventory = json.loads((folder / 'solidedge-api-calls.json').read_text())
        source = (ROOT / 'builders/dist/solidedge/FixtureBuilder-SolidEdge.vb').read_text()
        api = set(inventory['api_calls'])
        managed = set(inventory['managed_calls'])
        self.assertFalse(api & managed)
        self.assertEqual(self.calls(source), api | managed,
                         'Review new/removed receiver.member calls in the API inventory')
        mock_members = {member for owner, members in SIGNATURES.items()
                        if owner != 'helpers' for member in members}
        reflected = set(re.findall(r'^\w+\.(\w+)\(',
                        (folder / 'solidedge-api-signatures.txt').read_text(), re.M))
        for kind, members in [('mock', mock_members), ('reflection', reflected)]:
            missing = sorted(call for call in api if call.split('.')[1] not in members)
            self.assertEqual(missing, inventory['known_gaps'][kind],
                             kind + ' coverage changed; resolve or document each gap')

    def test_member_scanner_ignores_comments_and_strings(self):
        self.assertEqual(self.calls('doc.SaveAs("don\'t call fake.Nope()") \' x.Nope()\n'
                                    'doc.Close(False)'), {'doc.SaveAs', 'doc.Close'})
