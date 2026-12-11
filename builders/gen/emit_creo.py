"""Creo Parametric: the probe, the kit and the Creo.JS Fixture Builder skeleton.

Creo's free API (the VB API, the free part of Object TOOLKIT Java and Creo.JS: the same pfc classes) lists
IpfcSolid.CreateFeature as "Not implemented in the current release", so a sketched feature cannot be made through it;
the paid Object TOOLKIT element tree (wfcWSolid.WCreateFeature) can. So the Creo builder is a parent we own (run
folder rules, measuring against the answer key, privacy, results.json, the log, the finish message) around one
function per design that a Creo.JS contributor writes, by whatever route their Creo allows: a template part whose
dimensions the free API changes, a UDF (CreateUDFGroup), a mapkey (RunMacro), or a file made by hand that the parent
opens, measures and packs. Twins whose only change is one number are made by the parent itself from their base.

Outputs (builders/dist/creo/, published on fixtures.dutchmancad.xyz/builders/creo/ and copied to the public
GitHub repository dutchman-cad/fixtures under builders/creo/):
  probe_creo.ps1, probe_creo.html  what a Creo install can script (VB API and Creo.JS)
  creo_fixtures.json               every Creo design: file name, steps, Creo tools, expected values, single change
  build_creo.html                  the parent builder (Creo.JS page); never edited by hand
  creo_recipes.creojs              one function per design, for the contributor to fill in
  pack_creo.ps1                    optional: the same zip from PowerShell, for a PC that allows it (the page makes
                                   the zip itself: locked-down PCs block PowerShell)
  KIT.md                           the contributor guide and agent prompts
"""
import copy
import html
import json
import re
from pathlib import Path
try:
    from . import version_guard
    from . import core
except ImportError:
    import version_guard
    import core

# Probe and builder versions YYYY.MM.DD.N (builders/gen/version_guard.py). Part of every run folder name.
PROBE_VERSION = '2026.12.01.1'
BUILDER_VERSION = '2026.12.10.1'
LAST_PUBLISHED = '2026.11.26.3'
PROBE_LAST_PUBLISHED = '2026.11.26.2'
GEN = Path(__file__).resolve().parent
SOURCE = GEN/'creo_probe.ps1'
TARGET = 'builders/dist/creo/probe_creo.ps1'
# The same checks through Creo.JS (Creo 4.0 M080+): a page opened in Creo's own browser, next to that install's
# creojs.js (never copied into this repository).
JS_SOURCE = GEN/'creo_probe.html'
JS_TARGET = 'builders/dist/creo/probe_creo.html'
DIST = 'builders/dist/creo/'
TEMPLATES = {'part': 'mmns_part_solid_abs', 'sheetmetal': 'mmns_part_sheetmetal_abs', 'assembly': 'mmns_asm_design_abs'}


def common_spec():
    """The common part, sheet-metal and assembly set Creo makes (booklet: the P, S and A IDs, except Inventor only).
    It is the set the Alibre Design and Solid Edge specs share, op for op; a test keeps the two in step."""
    return core.load_spec('alibre')


def creo_tools():
    """The booklet's Creo paragraph and tool table, as [recipe says, in Creo] rows."""
    text = (core.BUILDERS.parent/'recipes.html').read_text(encoding='utf-8')
    m = re.search(r'<h2 id="creo">Creo</h2>\s*<p>(.*?)</p>.*?(<div class="tbl"><table>.*?</table></div>)', text, re.S)
    if not m:
        raise ValueError('recipes.html lost its Creo section')
    clean = lambda t: ' '.join(html.unescape(re.sub(r'<[^>]+>', '', t)).split())
    rows = [[clean(a), clean(b)] for a, b in re.findall(r'<tr><td>(.*?)</td><td>(.*?)</td></tr>', m.group(2), re.S)]
    if len(rows) < 15:
        raise ValueError('recipes.html Creo tool table has %d rows' % len(rows))
    return clean(m.group(1)), rows


def _scalars(value, path=()):
    if isinstance(value, dict):
        for k in sorted(value):
            yield from _scalars(value[k], path+(k,))
    elif isinstance(value, list):
        for i, v in enumerate(value):
            yield from _scalars(v, path+(i,))
    else:
        yield path, value


def single_change(base_ops, ops):
    """The one number that differs between a twin and its base, or None: {op, op_type, path, from, to}."""
    if len(base_ops) != len(ops):
        return None
    diffs = []
    for i, (a, b) in enumerate(zip(base_ops, ops)):
        sa, sb = dict(_scalars(a)), dict(_scalars(b))
        for key in sorted(set(sa) | set(sb), key=str):
            if sa.get(key) != sb.get(key):
                diffs.append((i, key, sa.get(key), sb.get(key)))
    if len(diffs) != 1:
        return None
    i, key, old, new = diffs[0]
    number = lambda v: isinstance(v, (int, float)) and not isinstance(v, bool)
    if not (number(old) and number(new)) or old == 0:
        return None
    return {'op': i, 'op_type': ops[i]['type'], 'path': '.'.join(str(k) for k in key), 'from': old, 'to': new}


def assembly_keys():
    """expect.json 'assemblies': the answer key of every assembly from A11 on, by file id."""
    data = json.loads((core.BUILDERS.parent/'expect.json').read_text(encoding='utf-8'))
    return {k: v for k, v in data.get('assemblies', {}).items() if not k.startswith('_') and not k.startswith('A27')}  # A27 is scoped to five other programs.


def creo_skips(tools=None):
    """The twins the booklet's Creo tool table marks as not makeable in Creo, with its reason: {'A23b': '...'}."""
    tools = tools if tools is not None else creo_tools()[1]
    skips = {}
    for _, cell in tools:
        for twin, reason in re.findall(r'\b(A\d\d[a-z]): ([^\u00b7]+?)(?=\s*(?:\u00b7|$))', cell):
            if re.search(r'\bno\b|\bnot\b|\bcannot\b', reason) and 'to verify' not in reason:
                skips[twin] = reason.strip().rstrip('.')
    return skips


def designs(spec=None):
    spec = copy.deepcopy(spec or common_spec())
    spec['recipes'].extend(core.load_spec(core.BUILDERS/'spec/recipes/creo.json')['recipes'])
    asm_keys = assembly_keys()
    skips = creo_skips()
    by_id = {r['id']: r for r in spec['recipes']}
    resolved = {d['id']: d for d in core.iter_recipes(spec)}
    rows = []
    for d in resolved.values():
        recipe = by_id[d['recipe_id']]
        variant = recipe['variants'][d['variant']]
        kind = {'S': 'sheetmetal', 'A': 'assembly'}.get(d['id'][0], 'part')
        stem = d['id'].lower()
        row = {'id': d['id'], 'kind': kind, 'file': stem+('.asm' if kind == 'assembly' else '.prt'), 'step': stem+'.step',
               'template': TEMPLATES[kind], 'title': d['title'], 'steps': recipe.get('source_text', d['title'])}
        parent = None
        if variant.get('from'):
            parent = d['recipe_id']+variant['from']
            row['twin_of'] = parent
            row['twin_change'] = variant.get('source_text', '')
        elif variant.get('base', recipe.get('base')):
            parent = variant.get('base', recipe.get('base'))
            row['builds_on'] = parent
        if parent and parent in resolved:
            change = single_change(resolved[parent]['ops'], d['ops'])
            if change:
                row['single_change'] = change
        if kind == 'assembly':
            parts = sorted({m.lower() for m in re.findall(r'\b([PS]\d\d[a-z])\b', recipe.get('source_text', '') + ' ' + json.dumps(d['ops']))})
            row['uses'] = [p+'.prt' for p in parts]
        source = d.get('expect') or {}
        expect = {k: v for k, v in source.items() if k in ('volume', 'bbox', 'size', 'flat', 'differs_from', 'hints', 'manual')}
        if 'solidworks_sheet' in source:
            expect['sheet'] = source['solidworks_sheet']
        if kind == 'assembly' and d['id'] in asm_keys:
            expect['assembly'] = copy.deepcopy(asm_keys[d['id']])
        row['expect'] = expect
        if d['id'] in skips:
            row['creo_skip'] = skips[d['id']]
        row['ops'] = copy.deepcopy(d['ops'])
        if d['recipe_id'].startswith('R'):
            row.pop('single_change', None)
            row['scripted'] = False
            row['why_not'] = d['why_not']
        row['why_not'] = recipe_blocker(row)
        rows.append(row)
    return rows


def recipe_blocker(row):
    """A recipe's own Creo skip reason, or '' so the builder page gives its usual help (write a Creo.JS function, or
    make the file from its steps)."""
    return row.get('creo_skip') or row.get('why_not') or ''


# Original candidate command strings: ALL are guesses; the first Creo probe confirms them.
# Keep command corrections here so a recorded command can replace a candidate in one line.
MAPKEYS = {
    'sketch': '~ Command `ProCmdSketDatumCurve` ;~ Select `main_dlg_cur` `PHTLeft.AssyTree` 1 `node0:FRONT`;~ Activate `Odui_Dlg_01` `stdbtn_1`;',
    'rectangle': '~ Command `ProCmdSketRectangle` ;~ Input `main_dlg_cur` `IP_MESSAGE` `-10,-15`;~ Input `main_dlg_cur` `IP_MESSAGE` `10,15`;~ Command `ProCmdSketDimension` ;~ Input `main_dlg_cur` `IP_MESSAGE` `20`;~ Input `main_dlg_cur` `IP_MESSAGE` `30`;~ Command `ProCmdSketDone` ;',
    'extrude': '~ Command `ProCmdFtExtrude` ;~ Input `main_dlg_cur` `maindashInst0.def_depth` `{depth}`;~ Activate `main_dlg_cur` `dashInst0.Done`;',
}


UNPROBED = {'Item', 'Append', 'Set', 'GetTransform', 'TransformPoint', 'TransformVector', 'GetEnvironmentVariable', 'GetFileName'}


def builder_calls():
    """Every pfc method the builder's Creo.JS block calls (.Name( with a capital), for the probe's builder_api check."""
    text = _read(GEN/'creo_builder.html')
    block = re.search(r'<script type="text/creojs" id="builder.creojs">(.*?)</script>', text, re.S).group(1)
    block = re.sub(r'//[^\n]*', '', block)
    calls = set(re.findall(r'\.([A-Z][A-Za-z0-9]+)\s*\(', block))
    # Made by name (pfcStatic, session[make]), so the pattern above cannot see them.
    calls |= set(re.findall(r"pfcStatic\('\w+', '(\w+)'", block)) | set(re.findall(r"make: '(\w+)'", block))
    # On objects the probe does not hold (sequences, points, component paths), or optional (guarded by typeof).
    return sorted(calls - UNPROBED)


PART_SIZE = 20


def parts(rows, size=PART_SIZE):
    """The kit in runs of about `size` designs, in booklet order, a family (P01, S02, A11 ...) never split, and parts,
    sheet metal and assemblies never mixed. A short run loses little when the PC resets, and each part's zip is
    sent before the next."""
    families = []
    for row in rows:
        key = re.match(r'[A-Z]+\d+', row['id']).group(0)
        if families and families[-1][0] == key:
            families[-1][1].append(row['id'])
        else:
            families.append((key, [row['id']]))
    out = []
    for key, ids in families:
        if out and out[-1][0] == key[0] and len(out[-1][1]) + len(ids) <= size:
            out[-1][1].extend(ids)
        else:
            out.append((key[0], list(ids)))
    return [ids for _, ids in out]


def kit(spec=None):
    lede, tools = creo_tools()
    rows = designs(spec)
    return {'builder': BUILDER_VERSION, 'app': 'Creo', 'units': 'mm',
            'source': 'Recipe booklet (recipes.html), Creo section, and expect.json, the answer key',
            'how': lede, 'templates': TEMPLATES, 'creo_tools': tools,
            'tolerance': {'volume_relative': 1e-4, 'bbox_mm': 0.01},
            'designs': rows, 'parts': parts(rows)}


def _read(path):
    return path.read_text(encoding='utf-8').replace('\r\n', '\n')


def recipes_file(rows):
    lines = ['// Creo Fixture Builder: one function per design. Generated once from creo_fixtures.json; this file is yours to edit.',
             '// Each function gets ctx (KIT.md, "Writing a design function") and returns the model it built, or calls',
             '// ctx.notScripted("<the Creo fact that stops it>"). For a design left commented out, the parent opens your',
             '// hand-made file when there is one, makes a twin whose only change is one number from its base, or reports',
             '// it not scripted. Original code only: never paste PTC sample code here.',
             'var RECIPES = {']
    for row in rows:
        note = row.get('twin_change') or row['title']
        lines.append('  // %s: %s' % (row['id'], ' '.join(note.split())[:150]))
        if row['id'] == 'P01a':
            lines += ['  // Template route, as an example: a block you made once by hand and saved as template_block.prt in this',
                      '  // folder (20 x 30 x 10, the extrude depth its only 10 mm dimension), copied and edited to the recipe.',
                      "  // P01a: (ctx) => ctx.fromTemplate('template_block.prt', [[10, 10]]),"]
        elif any(op['type'] == 'thread' for op in row['ops']):
            lines.append("  // %s: (ctx) => ctx.notScripted('No standard-table thread creation or thread-length parameter adapter is implemented in this Creo builder')," % row['id'])
        else:
            lines.append("  // %s: (ctx) => ctx.notScripted('not written yet')," % row['id'])
    lines.append('};')
    return '\n'.join(lines)+'\n'


PRIVACY_MARKER = '# @@CREO_PRIVACY@@\n'
# The page's zip maker (creo_pack.js), put into build_creo.html.
PACK_MARKER = '/* @@CREO_PACK@@ */'


def with_privacy(text, name):
    """The shared privacy block (creo_privacy.ps1: Personal, Scrub, Leaks) put in at the script's one marker."""
    if text.count(PRIVACY_MARKER) != 1:
        raise ValueError('%s needs exactly one %s marker' % (name, PRIVACY_MARKER.strip()))
    return text.replace(PRIVACY_MARKER, _read(GEN/'creo_privacy.ps1'))


def emit(spec=None):
    version_guard.check_version_date(PROBE_VERSION, PROBE_LAST_PUBLISHED)
    version_guard.check_version_date(BUILDER_VERSION, LAST_PUBLISHED)
    text = with_privacy(_read(SOURCE), 'creo_probe.ps1')
    marker = "\n$ErrorActionPreference = 'Stop'\n"
    if text.count(marker) != 1:
        raise ValueError('creo probe lost its $ErrorActionPreference marker')
    head = ('# Generated by builders/gen/emit_creo.py from builders/gen/creo_probe.ps1. Do not edit.\n'
            "$PROBE_VERSION = '%s'" % PROBE_VERSION)
    at = text.index(marker) + 1
    page = _read(JS_SOURCE)
    if page.count('__PROBE_VERSION__') != 1 or page.count('__BUILDER_CALLS__') != 1:
        raise ValueError('creo probe page lost a marker')
    page = page.replace('__BUILDER_CALLS__', json.dumps(builder_calls()))
    data = kit(spec)
    builder = _read(GEN/'creo_builder.html')
    if builder.count('__KIT__') != 1 or builder.count('__BUILDER_VERSION__') != 2 or builder.count('__PARTS__') != 1 \
            or builder.count(PACK_MARKER) != 1:
        raise ValueError('creo builder page lost a marker')
    # The kit goes into the page as a JSON literal; "</" is escaped so no string can close the script element.
    builder = builder.replace('__MAPKEYS__', json.dumps(MAPKEYS)).replace('__BUILDER_VERSION__', BUILDER_VERSION).replace(
        '__KIT__', json.dumps(data, sort_keys=True, ensure_ascii=False).replace('</', '<\\/')).replace(
        '__PARTS__', json.dumps(data['parts'])).replace(PACK_MARKER, _read(GEN/'creo_pack.js').rstrip('\n'))
    if '</script' in _read(GEN/'creo_pack.js'):
        raise ValueError('creo_pack.js must not contain </script')
    pack = with_privacy(_read(GEN/'creo_pack.ps1'), 'creo_pack.ps1')
    if pack.count(marker) != 1:
        raise ValueError('creo pack script lost its marker')
    p_at = pack.index(marker) + 1
    pack = pack[:p_at] + ('# Generated by builders/gen/emit_creo.py from builders/gen/creo_pack.ps1. Do not edit.\n'
                          "$BUILDER_VERSION = '%s'\n" % BUILDER_VERSION) + pack[p_at:]
    return {TARGET: text[:at] + head + '\n' + text[at:],
            JS_TARGET: page.replace('__PROBE_VERSION__', PROBE_VERSION),
            DIST+'creo_fixtures.json': json.dumps(data, indent=1, sort_keys=True, ensure_ascii=False)+'\n',
            DIST+'build_creo.html': builder,
            DIST+'creo_recipes.creojs': recipes_file(data['designs']),
            DIST+'pack_creo.ps1': pack,
            DIST+'KIT.md': _read(core.BUILDERS/'docs'/'creo-kit.md')}
