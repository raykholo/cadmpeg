# F42 adds one design; counts and explicit gaps retain the existing coverage contract.
"""Booklet coverage, provenance, geometry and shared generation contract."""
import copy
from html.parser import HTMLParser
import json
import math
import os
from pathlib import Path
import re
import subprocess
import sys
import tempfile
import unittest
from unittest.mock import patch
import zipfile

ROOT = Path(__file__).resolve().parents[2]
sys.path.insert(0, str(ROOT))
from builders.gen import core
from builders.gen.generate import generate


class Booklet(HTMLParser):
    """Read table IDs and twins independently of the spec's construction."""
    def __init__(self):
        super().__init__()
        self.section = ''
        self.cell = None
        self.cells = []
        self.rows = []

    def handle_starttag(self, tag, attrs):
        if tag == 'h2':
            self.section = dict(attrs).get('id', '')
        elif tag == 'tr':
            self.cells = []
        elif tag == 'td':
            self.cell = ''

    def handle_data(self, data):
        if self.cell is not None:
            self.cell += data

    def handle_endtag(self, tag):
        if tag == 'td':
            self.cells.append(self.cell)
            self.cell = None
        elif tag == 'tr' and len(self.cells) == 4:
            match = re.fullmatch(r'([A-Z]\d+)(?:r(\d+))?', self.cells[1])
            if match:
                self.rows.append((self.section, match[1], int(match[2] or 1), self.cells[2], self.cells[3]))


def marked_programs(text):
    """The programs named in a row's "only" mark ("Inventor, FreeCAD and Fusion only"), or []."""
    names = r'(?:Inventor|SolidWorks|Fusion|FreeCAD|Solid Edge|Alibre Design|Onshape|Creo)'
    found = re.search(r'(%s(?:(?:, | and )%s)*) only' % (names, names), text)
    return re.split(r', | and ', found[1]) if found else []


PROGRAM_NAMES = {'solidworks': 'SolidWorks', 'solidedge': 'Solid Edge', 'onshape': 'Onshape', 'alibre': 'Alibre Design', 'nx': 'NX'}


SOLIDWORKS_EXTRA = {('fusion', 'F04'), ('fusion', 'F10'), ('drawings', 'D06'), ('drawings', 'D10'), ('drawings', 'D12'), ('drawings', 'D19')}


def booklet_rows(app):
    parser = Booklet()
    parser.feed((ROOT/'recipes.html').read_text())
    for section, rid, rev, text, twins in parser.rows:
        include = section == app or (section == 'cam' and app == 'fusion')
        if rid == 'A28' and app != 'solidedge':
            continue  # This assembly family is explicitly Solid Edge only.
        # An assembly row the booklet marks "... only" belongs to the programs it names (A24 names Solid Edge, Onshape, ...);
        # the marked sheet-metal rows (S08 to S15) are common recipes, built from the Inventor spec.
        marked = marked_programs(text)
        named = not marked or (rid[0] in 'AP' and PROGRAM_NAMES.get(app) in marked)
        if section == app and marked:
            include = PROGRAM_NAMES.get(app, app.title()) in marked
        if app in ('solidworks', 'solidedge', 'onshape', 'alibre', 'nx') and section == 'inventor':
            include = rid[0] in 'PSA' and named
        if app == 'onshape' and section == 'inventor':
            include = rid[0] in 'PSAXE' and named
        if section == 'drawings':
            programs = marked_programs(text)
            include = (app == 'solidedge' and rid == 'D22') or ((app == 'fusion' and 'Fusion' in programs and rid not in ('D04', 'D06')) or
                       (app == 'inventor' and 'Inventor' in programs) or
                       (app == 'solidworks' and 'SolidWorks' in programs) or
                       (app == 'onshape' and 'Onshape' in programs) or
                       (app == 'solidedge' and 'Solid Edge' in programs and rid == 'D21'))
        # The SolidWorks spec also carries F04 (from the Fusion rows; Extents To has no SolidWorks route, so its variant d is left out), D06 (the
        # Inventor row) and the drawing companions D10 and D12 of those two parts; the booklet marks them for other programs.
        extra = app == 'solidworks' and (section, rid) in SOLIDWORKS_EXTRA
        include = include or (rid == "P33" and app in ("fusion", "inventor", "solidworks", "onshape")) or extra or (rid == "F42" and app in ("inventor", "onshape", "solidworks"))
        if include:
            letters = ['a'] + re.findall(r'(?:^|\s·\s)([b-z]):\s*', twins)
            if extra and rid == 'F04':
                letters = [letter for letter in letters if letter != 'd']
            if extra and rid == 'F10':
                # F10 b, c (a slider and a revolute joint), f, g (driving them) and h (an offset and angle on the joint) need joints SolidWorks
                # has no mate for with a drive; a, d (unground the block) and e (hide the pin) build the same way as a.
                letters = [letter for letter in letters if letter in 'ade']
            if app != 'solidworks':
                # A twin the booklet marks "SolidWorks only" (S02j) is not in any other program's spec.
                only = re.findall(r'(?:^|\s·\s)([b-z]):\s*SolidWorks only', twins)
                letters = [letter for letter in letters if letter not in only]
            yield rid, rev, text, letters


class SpecTests(unittest.TestCase):
    @classmethod
    def setUpClass(cls):
        cls.specs = core.load_specs()

    def test_every_booklet_recipe_and_twin_in_order(self):
        for app, spec in self.specs.items():
            wanted = list(booklet_rows(app))
            if not any(r['id'] == 'A11' for r in spec['recipes']):
                # Booklet v1.80 adds A11 to A26; a program's spec gets them with its builder
                # (until then the test does not ask for them).
                wanted = [w for w in wanted if not (w[0][0] == 'A' and int(w[0][1:]) >= 11)]
            self.assertEqual([r['id'] for r in spec['recipes']], [r[0] for r in wanted], app)
            for recipe, (rid, rev, text, twins) in zip(spec['recipes'], wanted):
                self.assertEqual(recipe['rev'], rev, rid)
                self.assertEqual(list(recipe['variants']), twins, rid)
                self.assertEqual(recipe['source_text'], text, rid)
            self.assertEqual([d['id'] for d in core.iter_recipes(spec)],
                             [rid+v for rid, _, _, vs in wanted for v in vs])

    def test_suppressed_features_require_a_native_suppression_route(self):
        """P04f/g/h (booklet 1.90) suppress the fillet, leaving it in the tree. A builder that decides from the operations would
        otherwise build the fillet and save the wrong part under the twin's name, so every builder must refuse them until it has
        a suppress route; the assembly `suppressed` key (a suppressed component or mate) is a different thing and must not."""
        self.assertEqual(core.suppressed_reason([{'type': 'fillet', 'suppressed_in_tree': True}]), core.SUPPRESSED_REASON)
        self.assertEqual(core.suppressed_reason([{'type': 'component', 'suppressed': True}]), '')
        for app, spec in self.specs.items():
            for design in core.iter_recipes(spec):
                if design['id'] in ('P04f', 'P04g', 'P04h'):
                    self.assertTrue(any(o.get('suppressed_in_tree') for o in design['ops']), (app, design['id']))
        for path in sorted((ROOT/'builders/dist').glob('*/capability.json')):
            caps = json.loads(path.read_text())
            caps = caps.get('designs', caps)
            for rid in ('P04f', 'P04g', 'P04h'):
                if rid in caps and path.parent.name in ('fusion', 'freecad', 'inventor', 'solidworks', 'solidedge', 'nx'):
                    # P04f-h now use TimelineObject.isSuppressed in Fusion and the feature's Suppressed property in FreeCAD 1.x, PartFeature.Suppressed in Inventor and IFeature.SetSuppression2 in SolidWorks, Round.Suppress in Solid Edge and Feature.Suppress in NX.
                    self.assertTrue(caps[rid]['scripted'], rid)
                elif rid in caps:
                    self.assertFalse(caps[rid]['scripted'], (path.parent.name, rid))
                    self.assertTrue(caps[rid]['why_not'].strip(), (path.parent.name, rid))

    def test_nested_pair_answer_key(self):
        expected = json.loads((ROOT/'expect.json').read_text())
        key = expected['assemblies']['A27a']
        self.assertEqual({tuple(p['t']) for p in key['instances']},
                         {(0, 0, 0), (15, 0, 0), (0, 25, 0), (0, 40, 0)})
        self.assertEqual(key['levels'], 2)
        self.assertAlmostEqual(expected['files']['A27a']['volume'], 4*math.pi*9*20)

    def test_exact_expectations_and_round_trip(self):
        expected = json.loads((ROOT/'expect.json').read_text())['files']
        for app, spec in self.specs.items():
            self.assertEqual(core.validate_spec(json.loads(json.dumps(spec))), spec)
            for design in core.iter_recipes(spec):
                self.assertEqual(design['expect'], expected.get(design['id'], {}), (app, design['id']))

    def test_expect_json_has_no_stale_ids(self):
        """Every id in expect.json is a recipe variant the booklet lists (a, plus each "b:" twin)."""
        parser = Booklet()
        parser.feed((ROOT/'recipes.html').read_text())
        booklet = {rid+letter for _, rid, _, _, twins in parser.rows
                   for letter in ['a'] + re.findall(r'(?:^|\s·\s)([b-z]):\s*', twins)}
        # R01/R02 use the CATIA-style controlled-save table rather than shared builder rows.
        creo_section = re.search(r'<section id="creo-r">(.*?)</section>',
                                 (ROOT/'recipes.html').read_text(), re.S).group(1)
        booklet.update(re.findall(r'\bR0[12][abc]\b', creo_section))
        stale = sorted(set(json.loads((ROOT/'expect.json').read_text())['files']) - booklet)
        self.assertEqual(stale, [], 'expect.json ids with no variant in recipes.html')

    def test_geometry_and_twin_replacements(self):
        s = self.specs['inventor']
        p01 = core.resolve_variant(s, 'P01', 'b')
        self.assertEqual(p01[0]['entities'][0], dict(type='rect_center',c=[0,0,0],w=20,h=30))
        self.assertEqual(p01[1]['distance'], 12)
        self.assertEqual(core.resolve_variant(s,'P02')[0]['entities'][0]['p2'], [30,0,40])
        self.assertEqual(core.resolve_variant(s,'P04','d')[2]['r_start'],dict(at=[10,15,0],r=1))
        self.assertEqual(core.resolve_variant(s,'P04','e')[2]['r_start']['r'],3)
        self.assertEqual(core.resolve_variant(s,'P04','c')[2]['edges'][1]['edge']['through'],[-10,15,5])
        self.assertTrue(core.resolve_variant(s,'P05','f')[2]['flip'])
        self.assertEqual(core.resolve_variant(s,'P05','f')[2]['angle'],30)
        self.assertEqual([o['type'] for o in core.resolve_variant(s,'X15','b')],['sketch','extrude','fillet'])
        self.assertEqual(core.resolve_variant(s,'S13','d')[-1]['action'],'flat_pattern')

    def test_fusion_feature_history_and_new_design_override(self):
        s = self.specs['fusion']
        self.assertEqual(len(core.resolve_variant(s,'F16','f')),3)
        self.assertEqual(core.resolve_variant(s,'F16','f')[0]['entities'][0]['r'],10)
        self.assertEqual(len(core.resolve_variant(s,'F36')),3)
        self.assertEqual(len(core.resolve_variant(s,'F36','b')),4)
        self.assertEqual(core.resolve_variant(s,'F04','e')[2]['tip_angle'],118)
        self.assertEqual(core.resolve_variant(s,'F04','e')[2]['depth'],6)
        self.assertEqual(len(core.resolve_variant(s,'F35')[3]['at']),4)
        self.assertEqual(core.resolve_variant(s,'F35','c')[3]['at'],[10,10,10])
        self.assertEqual(core.resolve_variant(s,'F37','f')[1]['component']['ops'][3]['start_face']['face']['contains'],[20,10,30])
        self.assertEqual(core.resolve_variant(s,'F30','b')[-1]['params']['translation'],[20,30,50])

    def test_resolved_ops_are_detached(self):
        spec = copy.deepcopy(self.specs['inventor'])
        baseline = copy.deepcopy(spec)
        ops = core.resolve_variant(spec,'P04','e')
        ops[0]['entities'][0]['w'] = 999
        self.assertEqual(spec,baseline)
        self.assertEqual(core.resolve_variant(spec,'P04','e')[0]['entities'][0]['w'],20)

    def test_validation_rejects_invalid_data(self):
        changes = [lambda s: s['recipes'][0]['variants']['a']['ops'][0].update(type='unknown'),
                   lambda s: s['recipes'][0]['variants']['a']['ops'][1].update(distance='12'),
                   lambda s: s['recipes'][0]['variants']['b']['edit'][0].update(index=999),
                   lambda s: s['recipes'][0].update(base='P99a'),
                   lambda s: s['recipes'][0]['variants']['b'].update(**{'from':'b'}),
                   lambda s: s['recipes'].append(copy.deepcopy(s['recipes'][0])),
                   lambda s: s['recipes'][0].update(scripted=False),
                   lambda s: s['recipes'][0].update(app='fusion'),
                   lambda s: s['recipes'][2]['variants']['a']['ops'][0].pop('dia'),
                   lambda s: s['recipes'][0]['variants']['a']['ops'][0]['entities'][0].pop('w'),
                   lambda s: s['recipes'][3]['variants']['a']['ops'][0]['edges'][0].update(face={}),
                   lambda s: s['recipes'][0]['variants']['b']['edit'][0].update(delete=True)]
        for change in changes:
            spec = copy.deepcopy(self.specs['inventor'])
            change(spec)
            with self.assertRaises(ValueError):
                core.validate_spec(spec)

    def test_named_edits_and_cycle_detection(self):
        spec = copy.deepcopy(self.specs['inventor'])
        spec['recipes'][0]['variants']['a']['ops'][1]['name']='height'
        spec['recipes'][0]['variants']['b']['edit']=[dict(name='height',set={'distance':13})]
        self.assertEqual(core.resolve_variant(spec,'P01','b')[1]['distance'],13)
        spec['recipes'][0]['base']='P02a'
        spec['recipes'][1]['base']='P01a'
        with self.assertRaisesRegex(ValueError,'cyclic'):
            core.validate_spec(spec)

    def test_every_inherited_variant_names_an_existing_variant_and_no_chain_loops(self):
        # Reads the raw spec data, not core.resolve_variant, so it cannot share a bug with the resolver.
        for app, spec in self.specs.items():
            variants = {r['id']+letter: (r, letter, v)
                        for r in spec['recipes'] for letter, v in r['variants'].items()}
            parent = {}
            for key, (recipe, letter, v) in variants.items():
                if v.get('from'):
                    target = recipe['id']+v['from']
                    self.assertIn(v['from'], recipe['variants'], '%s %s: from %s' % (app, key, v['from']))
                    self.assertLess(list(recipe['variants']).index(v['from']),
                                    list(recipe['variants']).index(letter),
                                    '%s %s: from must name an earlier variant' % (app, key))
                    parent[key] = target
                else:
                    base = v.get('base', recipe.get('base'))
                    if base:
                        self.assertIn(base, variants, '%s %s: base %s' % (app, key, base))
                        parent[key] = base
            for key in parent:
                seen = [key]
                while seen[-1] in parent:
                    nxt = parent[seen[-1]]
                    self.assertNotIn(nxt, seen, '%s: inheritance loop %s' % (app, ' -> '.join(seen + [nxt])))
                    seen.append(nxt)

    def test_coverage_is_current_and_reports_pending(self):
        self.assertEqual((core.BUILDERS/'COVERAGE.md').read_text(),core.coverage_table(self.specs))
        with patch.object(core,'load_emitter',return_value=None):
            table = core.coverage_table(self.specs)
        self.assertIn('| P01a | not yet: emitter pending |', table)
        self.assertEqual(len([line for line in table.splitlines() if re.match(r'\| [A-Z]\d',line)]),
                         len(set(d['id'] for s in self.specs.values() for d in core.iter_recipes(s))))

    def test_generate_cli_and_every_emitter_design(self):
        self.assertTrue(os.environ.get('TMPDIR'), 'set lane TMPDIR before testing')
        with tempfile.TemporaryDirectory(prefix='spec-generation-') as folder:
            result = subprocess.run([sys.executable,str(core.BUILDERS/'gen/generate.py'),'--output-dir',folder],
                                    capture_output=True,text=True,cwd=ROOT)
            self.assertEqual(result.returncode,0,result.stderr)
            for app, spec in self.specs.items():
                emitter = core.load_emitter(app)
                if emitter is None:
                    self.assertIn('warning',result.stderr.lower())
                    continue
                output = emitter.emit(spec)
                combined = '\n'.join(output.values())
                for design in core.iter_recipes(spec):
                    self.assertIn(design['id'],combined,(app,design['id']))
                for relative, text in output.items():
                    rel = Path(relative)
                    if rel.parts[:2] == ('builders','dist'):
                        rel=Path(*rel.parts[2:])
                    self.assertEqual((Path(folder)/rel).read_text(),text)
                    if rel.suffix == '.py':
                        compile(text,str(rel),'exec')
                self.assertEqual((Path(folder)/app/'README.md').read_bytes(),
                                 (core.BUILDERS/'docs'/(app+'.md')).read_bytes())
                self.assertEqual((core.BUILDERS/'dist'/app/'README.md').read_bytes(),
                                 (core.BUILDERS/'docs'/(app+'.md')).read_bytes())
            kit = Path(folder)/'solidworks-cam'
            for name in ('FixtureBuilder-CAM.bas', 'CamApiProbe.bas', 'RUN-ME-FIRST.txt',
                         'controlled-pairs.json', 'SPEC.md', 'API-COVERAGE.md'):
                self.assertEqual((kit/name).read_bytes(),
                                 (core.BUILDERS/'drafts'/'solidworks-cam'/name).read_bytes())
            self.assertEqual((kit/'README.md').read_bytes(),
                             (core.BUILDERS/'docs'/'solidworks-cam.md').read_bytes())
            totals = json.loads((Path(folder)/'coverage.json').read_text())
            self.assertEqual(set(totals), set(core.APPS) | {'freecad', 'creo', 'catia'})
            self.assertEqual((core.BUILDERS/'dist/coverage.json').read_bytes(),
                             (Path(folder)/'coverage.json').read_bytes())
            table = (core.BUILDERS/'COVERAGE.md').read_text()
            for app, counts in totals.items():
                emitter = core.load_emitter(app)
                # Fusion also reports the common recipes it makes or declines (emit_fusion.design_ids).
                if app == 'freecad':
                    expected = len(emitter.capability(self.specs))
                elif app in ('creo', 'catia'):
                    expected = len(emitter.designs())
                else:
                    expected = (len(emitter.design_ids(self.specs[app])) if hasattr(emitter, 'design_ids')
                            else len(list(core.iter_recipes(self.specs[app]))))
                # Solid Edge also emits the common S, X, E, F and D designs its capability table selects (115).
                expected += 115 if app == 'solidedge' else 0
                self.assertEqual(counts['designs'], expected)
                self.assertEqual(counts['designs'], counts['scripted']+counts['not_yet'])
                self.assertIn(f"| {counts['designs']} | {counts['scripted']} | {counts['not_yet']} |", table)
            archive = Path(folder)/'fusion/FixtureBuilder.zip'
            self.assertEqual(archive.read_bytes(), (core.BUILDERS/'dist/fusion/FixtureBuilder.zip').read_bytes())
            with zipfile.ZipFile(archive) as bundle:
                names = ['FixtureBuilder/FixtureBuilder.manifest', 'FixtureBuilder/FixtureBuilder.py']
                self.assertEqual(bundle.namelist(), names)
                for info in bundle.infolist():
                    self.assertEqual(info.date_time, (1980, 1, 1, 0, 0, 0))
                    self.assertEqual(bundle.read(info), (Path(folder)/'fusion'/info.filename).read_bytes())

    def test_download_urls_resolve_to_served_files(self):
        sources = [*sorted((core.BUILDERS/'docs').glob('*.md')),
                   ROOT/'recipes.html', ROOT/'portal/agents.txt']
        pattern = r'https://fixtures\.dutchmancad\.xyz/builders/[^\s<>"\x27)\]]*'
        for source in sources:
            urls = re.findall(pattern, source.read_text())
            self.assertTrue(urls, source)
            for url in urls:
                with self.subTest(source=source, url=url):
                    relative = url.removeprefix('https://fixtures.dutchmancad.xyz/builders/')
                    if relative == 'inventor/Inventor-builder-latest.zip':
                        continue  # assembled at deploy time by builders/package/inventor_bundle.py, never stored in git
                    self.assertRegex(relative, r'\A(?:inventor|solidworks|solidworks-cam|fusion|solidedge|onshape|alibre|nx|freecad|creo|catia)/[A-Za-z0-9_-]+\.(?:vb|bas|py|ps1|md|txt|json|zip|html|creojs|CATScript)\Z')
                    self.assertTrue((core.BUILDERS/'dist'/relative).is_file(), url)

    def test_unsafe_output_paths_rejected(self):
        class Emitter:
            def emit(self,spec):
                return {'../escape.py':'bad'}
        with tempfile.TemporaryDirectory(prefix='spec-paths-') as folder:
            with patch.object(core,'load_emitter',return_value=Emitter()):
                with self.assertRaisesRegex(ValueError,'unsafe'):
                    generate(folder)

    COMPANIONS = dict(D10='F04a', D11='D04a', D12='D06a', D13='P03a', D14='P03b', D15='P07a', D16='P08a', D17='P06a', D18='P06b', D19='F10a')

    def test_drawing_companions_follow_the_schema_rules_and_the_parts_geometry(self):
        """D10 to D19: one A4 landscape ISO mm sheet, five or six views, 4 to 6 linear dimensions that read what the part's own recipe says."""
        by_model = {}
        for app in ('inventor', 'fusion'):
            for d in core.iter_recipes(self.specs[app]):
                by_model.setdefault(d['id'], d)
        expected = json.loads((ROOT/'expect.json').read_text())['files']
        found = {}
        for app, spec in self.specs.items():
            for recipe in spec['recipes']:
                if recipe['id'] in self.COMPANIONS:
                    found.setdefault(recipe['id'], []).append(app)
                    ops = recipe['variants']['a']['ops']
                    self.assertEqual(len(ops), 1)
                    self.assertEqual(list(recipe['variants']), ['a'])
                    self.check_companion(recipe['id'], ops[0], by_model[self.COMPANIONS[recipe['id']]], expected)
        self.assertEqual(sorted(found), sorted(self.COMPANIONS))
        self.assertEqual(found['D10'], ['fusion', 'solidworks'])
        self.assertEqual(found['D19'], ['fusion', 'solidworks'])
        self.assertEqual(found['D12'], ['inventor', 'solidworks'])
        self.assertEqual(found['D13'], ['inventor', 'onshape', 'solidworks'])

    @staticmethod
    def hole_centres(ops):
        """x, y of every hole of a part recipe (the rectangular and circular patterns expanded)."""
        centres = []
        for o in ops:
            if o['type'] != 'hole':
                continue
            x, y = o['at'][0], o['at'][1]
            patterns = [p for p in ops if p['type'] in ('pattern_rect', 'pattern_circ') and p.get('feature') == o.get('name')]
            if not patterns:
                centres.append((x, y))
            for p in patterns:
                if p['type'] == 'pattern_rect':
                    for i in range(p['dir1']['count']):
                        for j in range(p['dir2']['count']):
                            centres.append((x + i*p['dir1']['spacing'], y + j*p['dir2']['spacing']))
                else:
                    r = (x*x + y*y) ** 0.5
                    for i in range(p['count']):
                        a = 2*math.pi*i/p['count']
                        centres.append((round(r*math.cos(a), 6), round(r*math.sin(a), 6)))
        return centres

    def check_companion(self, rid, op, model, expected):
        X = self.COMPANIONS[rid]
        self.assertEqual((op['type'], op['model']), ('drawing', X), rid)
        self.assertNotIn('file', op, rid)
        self.assertEqual((op['standard'], op['units'], op['sheet'], op['orientation']), ('ISO', 'mm', 'A4', 'landscape'), rid)
        self.assertEqual(op['title_block'], {'title': X + ' drawing', 'designer': 'Fixture Builder'}, rid)
        self.assertEqual(op['export']['format'], 'DXF', rid)
        self.assertTrue(op['export']['pdf'], rid)
        views = op['views']
        self.assertEqual([(v['type'], v.get('orientation')) for v in views[:3]], [('base', 'Front'), ('projected', 'Right'), ('projected', 'Top')], rid)
        self.assertEqual(views[0]['scale'], '1:1', rid)
        self.assertEqual((views[3]['type'], views[3]['scale']), ('iso', '1:2'), rid)
        bbox = (expected.get(X) or {}).get('bbox') or [[-10, -15, 0], [10, 15, 30]]    # F10a: the block and the pin standing on it
        ops = model['ops']
        holes = self.hole_centres(ops)
        sections = [v for v in views if v['type'] == 'section']
        if X == 'F10a':
            self.assertEqual(sections, [], rid)
            self.assertEqual(op['parts_list'], {'placement': 'top_right'}, rid)
        else:
            self.assertEqual(len(sections), 1, rid)
            self.assertEqual(sections[0]['label'], 'A-A', rid)
            line = sections[0]['line']
            self.assertEqual(line['direction'], 'vertical', rid)
            # through a hole's centre, or through the centre of the pocket of a shell
            if holes:
                self.assertIn(line['x'], [x for x, _ in holes], rid)
            else:
                self.assertEqual(line['x'], (bbox[0][0] + bbox[1][0]) / 2, rid)
        self.assertTrue(4 <= len(op['dimensions']) <= 6, rid)
        for d in op['dimensions']:
            p, q = d['between']
            self.assertEqual((d['type'], d['value']), ('linear', d['expect']), rid)
            apart = [abs(a - b) for a, b in zip(p, q)]
            self.assertEqual(sum(a > 1e-9 for a in apart), 1, (rid, d))
            self.assertAlmostEqual(max(apart), d['value'], 9, (rid, d))
            for pt in (p, q):
                for axis in range(3):
                    self.assertTrue(bbox[0][axis] - 1e-9 <= pt[axis] <= bbox[1][axis] + 1e-9, (rid, d))
        # the overall sizes are the part's bounding box, read from expect.json
        sizes = sorted(bbox[1][i] - bbox[0][i] for i in range(3))
        values = [d['value'] for d in op['dimensions']]
        if X != 'P08a':
            for size in sizes:
                self.assertIn(size, values, (rid, 'overall size'))
        else:
            self.assertEqual(values[:2], [60, 5])
        # the hole-position dimensions end at the hole's centre, read from the part's own recipe
        if X in ('F04a', 'P03a', 'P03b'):
            self.assertEqual([op['dimensions'][3]['between'][1][:2], op['dimensions'][4]['between'][1][:2]], [list(holes[0])] * 2, rid)
        if X == 'D06a':
            self.assertEqual(op['dimensions'][3]['between'][1][:2], list(holes[0]), rid)
        if X == 'D04a':
            self.assertEqual(op['dimensions'][3]['between'][1][:2], list(holes[0]), rid)
        if X == 'D04a':
            self.assertEqual(values, [40, 30, 5, 25], rid)
        if X in ('P06a', 'P06b'):
            wall = ops[2]['thickness']
            self.assertEqual(values[3:], [wall, wall], rid)
            self.assertEqual(op['dimensions'][3]['between'][1][0], -10 + wall, rid)
        if X == 'P07a':
            self.assertEqual(values[3:], [5, 10, 10], rid)
        if X == 'P08a':
            self.assertEqual(values, [60, 5, 20, 40], rid)
            self.assertIn((-20.0, 0.0), [(round(x, 6) + 0.0, round(y, 6) + 0.0) for x, y in holes])

    def test_the_booklet_lists_each_companion_after_d09_with_its_marks(self):
        rows = {rid: (text, twins) for section, rid, rev, text, twins in self.booklet_rows_of('drawings')}
        ids = list(rows)
        self.assertEqual(ids[ids.index('D10'):ids.index('D19') + 1], list(self.COMPANIONS))
        for rid, model in self.COMPANIONS.items():
            text, twins = rows[rid]
            self.assertIn('companion drawing of ' + model + ' ', text)
            self.assertEqual(twins, 'none')
            self.assertIn('Save the drawing as ' + rid + 'a,', text)

    @staticmethod
    def booklet_rows_of(section_id):
        parser = Booklet()
        parser.feed((ROOT/'recipes.html').read_text())
        return [r for r in parser.rows if r[0] == section_id]

    def test_iso_views_pass_schema_validation_in_every_spec(self):
        spec = json.loads(json.dumps(self.specs['inventor']))
        spec['recipes'] = [r for r in spec['recipes'] if r['id'] == 'D13']
        self.assertEqual([v['type'] for v in spec['recipes'][0]['variants']['a']['ops'][0]['views']], ['base', 'projected', 'projected', 'iso', 'section'])
        self.assertEqual(core.validate_spec(spec), spec)


class DocLinksTest(unittest.TestCase):
    """Relative links and hrefs in the top-level and builder docs must point at files that exist."""

    LINK = re.compile(r'\]\(\s*<?([^)\s>]+)|href\s*=\s*["\']([^"\']+)["\']')

    def test_relative_links_resolve(self):
        docs = [ROOT / 'README.md', ROOT / 'REVIEW-GUIDE.md'] + sorted((ROOT / 'builders' / 'docs').glob('*.md'))
        broken = []
        for doc in docs:
            for m in self.LINK.finditer(doc.read_text(encoding='utf-8')):
                target = (m.group(1) or m.group(2)).split('#')[0].split('?')[0]
                if not target or re.match(r'[a-zA-Z][a-zA-Z0-9+.-]*:', target):
                    continue
                path = ROOT / target.lstrip('/') if target.startswith('/') else doc.parent / target
                if not path.exists():
                    broken.append(f'{doc.relative_to(ROOT)}: {target}')
        self.assertEqual(broken, [])




class DimensionKindsTest(unittest.TestCase):
    """D20 is a controlled set for converters that read dimension kinds: the same sheet and Top view of F04a, one dimension each."""

    def test_d20_variants_differ_only_in_their_one_dimension(self):
        spec = core.load_specs()['fusion']
        recipe = next(r for r in spec['recipes'] if r['id'] == 'D20')
        a = recipe['variants']['a']['ops'][0]
        self.assertEqual(a['model'], 'F04a')
        self.assertEqual(a['views'], [{'type': 'base', 'orientation': 'Top', 'scale': '1:1'}])
        self.assertEqual(a['dimensions'], [{'type': 'diameter', 'value': 5}])
        self.assertEqual(recipe['variants']['b']['edit'], [{'index': 0, 'set': {'dimensions': [{'type': 'radius', 'value': 2.5}]}}])
        (c,) = recipe['variants']['c']['edit'][0]['set']['dimensions']
        self.assertEqual((c['type'], c['value']), ('angle', 90))
        (p, q), (r, s) = c['edges']
        # Both edges are edges of F04a's 20 x 30 footprint and meet at a corner at a right angle.
        self.assertEqual(q if q in (r, s) else p, r if r in (p, q) else s)
        self.assertEqual((q[0] - p[0]) * (s[0] - r[0]) + (q[1] - p[1]) * (s[1] - r[1]), 0)
        for x, y in (p, q, r, s):
            self.assertTrue(abs(x) <= 10 and abs(y) <= 15 and (abs(x) == 10 or abs(y) == 15), (x, y))


# Count sentences in builders/docs/*.md that DocCountsTest recomputes. Each doc maps to the app
# whose builders/dist/<app>/capability.json (and, for Creo, creo_fixtures.json) is the truth.
# A sentence is checked only when one of these patterns matches it; anything else is ignored.
#   "N scripted and M not expressible, out of T designs"      scripted / not scripted / designs
#   "The other M designs are written to `results.json` as `not_scripted`"   not scripted
#   "Not scripted, each with its reason in `results.json` (M of T designs)" not scripted / designs
#   "retains N scripted designs out of T"                     scripted / designs
#   "retain N scripted booklet designs and M exclusions"      scripted / not scripted
#   "(T recipes: P parts)"                                    designs / parts of about 20
#   "T recipes make P parts of A or B"                        designs / parts / chunk sizes
#   "Every Creo design (T, in P parts)", "split into P parts",
#   "Part 1 of P", "part-1-of-P", "\"part\": \"1/P\""         Creo designs / parts in the kit
# Parts: the recipes are cut into chunks of about 20, so P = ceil(T / 20) (Creo: the kit's own list).
PART_SIZE = 20
DOC_APP = {'alibre': 'alibre', 'nx': 'nx', 'onshape': 'onshape', 'solidedge-api': 'solidedge',
           'solidworks': 'solidworks', 'creo-kit': 'creo'}


class DocCountsTest(unittest.TestCase):
    def truth(self, app):
        capability = json.loads((ROOT/'builders'/'dist'/app/'capability.json').read_text(encoding='utf-8'))
        scripted = sum(1 for v in capability.values() if v['scripted'])
        designs, parts = len(capability), -(-len(capability)//PART_SIZE)
        if app == 'creo':
            kit = json.loads((ROOT/'builders'/'dist'/'creo'/'creo_fixtures.json').read_text(encoding='utf-8'))
            designs, parts = len(kit['designs']), len(kit['parts'])
        return {'scripted': scripted, 'not': designs - scripted, 'designs': designs, 'parts': parts,
                'sizes': (designs//parts, -(-designs//parts))}

    def checks(self, doc, text, t):
        """Yield (sentence, [(label, written, right)]) for every parseable count sentence."""
        patterns = [
            (r'(\d+) scripted and (\d+) not expressible, out of (\d+) designs',
             ('scripted', 'not', 'designs')),
            (r'The other (\d+) designs are written to `results\.json` as `not_scripted`', ('not',)),
            (r'Not scripted, each with its reason in `results\.json` \((\d+) of (\d+) designs\)', ('not', 'designs')),
            (r'retains (\d+) scripted designs out of (\d+)', ('scripted', 'designs')),
            (r'retain (\d+) scripted booklet designs and (\d+) exclusions', ('scripted', 'not')),
            (r'\((\d+) recipes: (\d+) parts\)', ('designs', 'parts')),
            (r'(\d+) recipes make (\d+) parts of (\d+) or (\d+)', ('designs', 'parts', 'size0', 'size1')),
            (r'Every Creo design \((\d+), in (\d+) parts\)', ('designs', 'parts')),
            (r'split into (\d+) parts', ('parts',)),
            (r'Part 1 of (\d+)', ('parts',)),
            (r'part-1-of-(\d+)', ('parts',)),
            (r'"part": "1/(\d+)"', ('parts',)),
        ]
        flat = re.sub(r'\s+', ' ', text)
        for pattern, labels in patterns:
            for m in re.finditer(pattern, flat):
                rows = []
                for label, written in zip(labels, m.groups()):
                    right = t['sizes'][int(label[-1])] if label.startswith('size') else t[label]
                    rows.append((label, int(written), right))
                yield m.group(0), rows

    def test_every_parseable_count_sentence_in_the_builder_docs_is_current(self):
        wrong, seen = [], 0
        for doc, app in sorted(DOC_APP.items()):
            text = (ROOT/'builders'/'docs'/f'{doc}.md').read_text(encoding='utf-8')
            for sentence, rows in self.checks(doc, text, self.truth(app)):
                seen += 1
                for label, written, right in rows:
                    if written != right:
                        wrong.append(f'builders/docs/{doc}.md: "{sentence}" has {label} = {written}, should be {right}')
        self.assertGreater(seen, 10, 'the sentence patterns no longer match the docs')
        self.assertEqual(wrong, [], '\n' + '\n'.join(wrong))


class DimensionTypesDocumentedTest(unittest.TestCase):
    """Every dimension type a recipe uses is documented in schema.md and allowed by schema.json."""

    @staticmethod
    def _used_types():
        used = set()

        def walk(node):
            if isinstance(node, dict):
                for key, value in node.items():
                    if key == 'dimensions' and isinstance(value, list):
                        used.update(d['type'] for d in value if isinstance(d, dict) and 'type' in d)
                    walk(value)
            elif isinstance(node, list):
                for value in node:
                    walk(value)
        for path in sorted((ROOT / 'builders/spec/recipes').glob('*.json')):
            walk(json.loads(path.read_text()))
        return used

    def test_every_used_dimension_type_is_documented_and_allowed(self):
        used = self._used_types()
        self.assertTrue(used, 'no dimension types found in the recipes')
        md = (ROOT / 'builders/spec/schema.md').read_text()
        documented = re.search(r'Dimension `type`: ([^.]*)\.', md)
        self.assertIsNotNone(documented, 'schema.md has no "Dimension `type`:" line')
        documented = set(re.findall(r'`(\w+)`', documented.group(1)))
        schema = json.loads((ROOT / 'builders/spec/schema.json').read_text())
        allowed = set(schema['$defs']['dimension']['properties']['type']['enum'])
        drawing = schema['$defs']['drawing']['properties']
        self.assertEqual(drawing['dimensions']['items'], {'$ref': '#/$defs/dimension'})
        self.assertEqual(drawing['sheets']['items']['properties']['dimensions']['items'], {'$ref': '#/$defs/dimension'})
        self.assertEqual(used - documented, set(), 'used but not in schema.md')
        self.assertEqual(used - allowed, set(), 'used but not allowed by schema.json')
        self.assertEqual(documented, allowed, 'schema.md and schema.json disagree')


if __name__ == '__main__':
    unittest.main()
