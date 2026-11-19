"""CC0-1.0. Reference sheets from saved FreeCAD geometry; never save the models.

Run: generated/freecad/run.sh 1.1.4 generated/freecad/drawings.py [--only S01a ...]
TechDraw's headless hidden-line projection supplies edges. CairoSVG paints the
same sheet to a vector PDF and a phone-size PNG; no display/OpenGL is needed.
DRAWINGS_PYTHON selects a Python with CairoSVG and Pillow installed.
"""
import argparse
import hashlib
import html
import json
import math
import os
from pathlib import Path
import re
import subprocess
import sys
import textwrap

os.environ.setdefault('FONTCONFIG_FILE', '/etc/fonts/fonts.conf')
import gen
from gen import App, Gui, Part, V
import TechDraw

ROOT = Path(__file__).resolve().parents[2]
OUT = ROOT / 'drawings'
W, H = 1000, 1240


def plain(text):
    return html.unescape(re.sub('<[^>]*>', '', text)).strip()


def recipes():
    result = {}
    source = (ROOT / 'recipes.html').read_text()
    source = re.sub(r'<span class="drawing"[^>]*>.*?</span>', '', source, flags=re.S)
    pattern = r'<td class="id">([A-Z]\d\d)(?:<span.*?</span>)?</td><td>(.*?)</td><td class="twin">(.*?)</td>'
    for ident, make, twins in re.findall(pattern, source, re.S):
        make = make.split('<span class="how">')[0]
        make = re.sub(r'<span class="(?:only|prio)">.*?</span>', '', make, flags=re.S)
        # Links are presentation, never recipe instructions.
        make = re.sub(r'<span class="drawing"[^>]*>.*?</span>', '', make, flags=re.S)
        result[ident] = (plain(make), {m[1]: plain(m[2]) for m in
            re.finditer(r'(?:^| · )([b-z]): (.*?)(?= · [b-z]: |$)', twins)})
    return result


def fmt(value):
    return f'{value:.2f}'.rstrip('0').rstrip('.')


def text(x, y, value, size=18, anchor='start', color='#172c36'):
    return f'<text x="{x}" y="{y}" font-size="{size}" text-anchor="{anchor}" fill="{color}">{html.escape(str(value))}</text>'


def line(x1, y1, x2, y2, color='#52707a', width=1):
    return f'<path d="M{x1:.2f},{y1:.2f} L{x2:.2f},{y2:.2f}" fill="none" stroke="{color}" stroke-width="{width}"/>'


def dim(x1, y1, x2, y2, label, vertical=False):
    s = line(x1, y1, x2, y2)
    for x, y in [(x1,y1),(x2,y2)]:
        s += line(x-4,y+4,x+4,y-4,width=1.5)
    if vertical:
        s += text(x1-9,(y1+y2)/2+6,label,anchor='end')
    else:
        s += text((x1+x2)/2,y1-9,label,anchor='middle')
    return s


# Rotate geometry into an explicit XY view plane before projecting along +Z.
# This avoids projectEx's automatic axis choice for Front and Right.
BASES = [
    ('Top (+Z)', ((1,0,0),(0,1,0),(0,0,1)), 'X', 'Y'),
    ('Isometric', ((1/math.sqrt(2),1/math.sqrt(2),0),
                    (-1/math.sqrt(6),1/math.sqrt(6),2/math.sqrt(6)),
                    (1/math.sqrt(3),-1/math.sqrt(3),1/math.sqrt(3))), '', ''),
    ('Front (−Y)', ((1,0,0),(0,0,1),(0,-1,0)), 'X', 'Z'),
    ('Right (+X)', ((0,1,0),(0,0,1),(1,0,0)), 'Y', 'Z'),
]


def rotated(shape, basis):
    m = App.Matrix()
    for row, values in enumerate(basis, 1):
        for col, value in enumerate(values, 1):
            setattr(m, f'A{row}{col}', value)
    result = shape.copy()
    result.transformShape(m, False)
    return result


def geometry(d, fixture):
    if fixture['kind'] == 'assembly':
        objects = gen.assembly_links(d)
    else:
        objects = [o for o in d.Objects if o.TypeId == 'PartDesign::Body']
    shapes = []
    for obj in objects:
        shape = obj.Shape.copy()
        if fixture['id'].startswith('N'):
            shape.Placement = gen.global_placement(obj)
        if not shape.isNull():
            shapes.append(shape)
    if not shapes:
        raise ValueError('No drawable Body or assembly link')
    return Part.makeCompound(shapes)


def edges_svg(shape, mapping, scale):
    paths = []
    # Chord error below 0.3 output pixels, including splines and conics.
    for edge in shape.Edges:
        pts = edge.discretize(Deflection=0.25/scale)
        if len(pts) < 2:
            continue
        xy = [mapping(p.x,p.y) for p in pts]
        paths.append('M'+' L'.join(f'{x:.2f},{y:.2f}' for x,y in xy))
    return ' '.join(paths)


def view(shape, basis_info, cx, cy, scale, callouts):
    name,basis,ha,va = basis_info
    projected = TechDraw.projectEx(rotated(shape,basis),V(0,0,1))
    visible = Part.makeCompound([p for p in projected[:5] if not p.isNull()])
    hidden = Part.makeCompound([p for p in projected[5:] if not p.isNull()])
    bb = rotated(shape,basis).optimalBoundingBox(False, False)
    mx,my = (bb.XMin+bb.XMax)/2,(bb.YMin+bb.YMax)/2
    mapping = lambda x,y: (cx+(x-mx)*scale,cy-(y-my)*scale)
    x1,y1 = mapping(bb.XMin,bb.YMax)
    x2,y2 = mapping(bb.XMax,bb.YMin)
    svg = text(cx,cy-149,name,20,'middle')
    svg += f'<path d="{edges_svg(hidden,mapping,scale)}" fill="none" stroke="#9daab0" stroke-width="0.8" stroke-dasharray="5 4"/>'
    svg += f'<path d="{edges_svg(visible,mapping,scale)}" fill="none" stroke="#172c36" stroke-width="1.6" stroke-linejoin="round"/>'
    if ha:
        svg += dim(x1,y2+32,x2,y2+32,f'{ha} {fmt(bb.XLength)}')
        svg += line(x1,y2+4,x1,y2+39)+line(x2,y2+4,x2,y2+39)
        svg += dim(x1-22,y1,x1-22,y2,f'{va} {fmt(bb.YLength)}',True)
        svg += line(x1-29,y1,x1-4,y1)+line(x1-29,y2,x1-4,y2)
    # A numbered leader to each requested circular feature, where its circle is
    # seen in true size. Values come from saved analytic edges, not pixel size.
    if name != 'Isometric':
        used = set()
        for edge in shape.Edges:
            curve = edge.Curve
            if not isinstance(curve,Part.Circle):
                continue
            axis = curve.Axis
            if abs(sum(getattr(axis,c)*basis[2][j] for j,c in enumerate('xyz'))) < 0.999:
                continue
            radius = curve.Radius
            diameter = abs(edge.Length-2*math.pi*radius) < 0.01
            label = ('Ø' if diameter else 'R')+fmt(radius*(2 if diameter else 1))
            if label in used or len(used)>=4:
                continue
            used.add(label)
            p = edge.valueAt((edge.FirstParameter+edge.LastParameter)/2)
            px,py = mapping(*[sum(getattr(p,c)*basis[i][j] for j,c in enumerate('xyz')) for i in (0,1)])
            lx,ly = cx+120,cy-115+len(used)*28
            svg += line(px,py,lx-6,ly-5)+text(lx,ly,label)
            callouts.append(label)
    return svg


def parameters(d, ident):
    """Dimension notes from saved feature inputs, including sheet length datum."""
    notes = []
    rules = d.getObject('SheetRules')
    if rules:
        # The sheet rule is the authority, including the S01b thickness twin.
        notes.append('Thickness '+str(rules.get('B1')))
    for obj in d.Objects:
        if obj.TypeId != 'PartDesign::FeaturePython':
            continue
        props = {p.lower():p for p in obj.PropertiesList}
        values = []
        for key,label in [('length','height'),('radius','bend R'),('angle','angle'),
                          ('size','relief size'),('gap1','gap 1'),('gap2','gap 2')]:
            if key in props:
                value = getattr(obj,props[key])
                values.append(label+' '+str(value))
        if 'lengthspec' in props:
            values.append('datum '+str(getattr(obj,props['lengthspec'])))
        if values:
            notes.append(obj.Label+': '+', '.join(values))
    return notes


def sheet(d, fixture, recipe):
    ident = fixture['id']
    shape = geometry(d,fixture)
    b = shape.optimalBoundingBox(False, False)
    sizes = [b.XLength,b.YLength,b.ZLength]
    # Identical scale for all orthographic views. Separate, labelled iso scale.
    scale = min(310/max(sizes[0],sizes[1],0.01),210/max(sizes[1],sizes[2],0.01))
    ib = rotated(shape,BASES[1][1]).optimalBoundingBox(False, False)
    iso_scale = min(310/max(ib.XLength,0.01),210/max(ib.YLength,0.01))
    svg = f'<svg xmlns="http://www.w3.org/2000/svg" width="{W}" height="{H}" viewBox="0 0 {W} {H}"><rect width="100%" height="100%" fill="white"/><g font-family="Noto Sans,DejaVu Sans,sans-serif">'
    svg += text(40,46,ident+' · Reference drawing',30)
    svg += text(40,78,'Millimetres · third-angle views · dimensions govern; do not scale',17)
    svg += line(40,95,960,95)
    callouts = []
    for i,(cx,cy) in enumerate([(290,285),(750,285),(290,660),(750,660)]):
        svg += view(shape,BASES[i],cx,cy,iso_scale if i==1 else scale,callouts)
    if ident.startswith('S') and d.getObject('SheetRules'):
        thickness = str(d.SheetRules.get('B1'))
        svg += text(960,818,'Sheet thickness: '+thickness,18,'end')
    svg += line(40,855,960,855)
    svg += text(40,885,'MODEL DIMENSIONS / RECIPE INPUTS',18)
    svg += text(40,914,'Overall XYZ: '+' × '.join(fmt(x) for x in sizes)+' mm',19)
    make,twins = recipe
    notes = parameters(d,ident)
    if ident[-1]!='a':
        notes.insert(0,ident+' change: '+twins.get(ident[-1],fixture['change'] or ''))
    # Keep the current recipe on the sheet, including dimensions which are
    # construction/history inputs and cannot be attached to final solid edges.
    notes.append('Recipe '+ident[:3]+'a: '+make)
    y=945
    wrapped = [line for note in notes for line in textwrap.wrap(note,100)]
    if len(wrapped)>10:
        raise ValueError(f'{ident}: dimension notes overflow ({len(wrapped)} lines)')
    for value in wrapped:
        svg += text(40,y,value,16); y+=23
    svg += line(40,1190,960,1190)
    svg += text(40,1217,'CC0 · FreeCAD 1.1.4 reference geometry · recipe instructions take precedence',15)
    svg += '</g></svg>'
    return svg,sizes,notes


def export(svg, ident):
    # Cairo keeps text searchable and embeds a subset of the font. Qt's PDF
    # paint engine can expand SVG text into very large outlines headlessly.
    renderer = os.environ.get('DRAWINGS_PYTHON', 'python3')
    program = r"""
import sys
from pathlib import Path
import cairosvg
from PIL import Image
svg = sys.stdin.buffer.read()
base = Path(sys.argv[1])
cairosvg.svg2pdf(bytestring=svg, write_to=str(base.with_suffix('.pdf')))
cairosvg.svg2png(bytestring=svg, write_to=str(base.with_suffix('.png')))
with Image.open(base.with_suffix('.png')) as image:
    image.convert('RGB').quantize(colors=32).save(base.with_suffix('.png'), optimize=True)
"""
    subprocess.run([renderer, '-c', program, str(OUT/ident)], input=svg.encode(), check=True)
    if (OUT/(ident+'.png')).stat().st_size > 80*1024:
        raise ValueError('PNG exceeds 80 KiB')


def main():
    parser=argparse.ArgumentParser(description=__doc__)
    parser.add_argument('--only',nargs='+')
    args=parser.parse_args()
    Gui.showMainWindow();Gui.getMainWindow().hide()
    sys.stdout,sys.stderr=sys.__stdout__,sys.__stderr__
    manifest=json.loads((gen.OUT/'manifest.json').read_text())
    selected=[f for f in manifest['fixtures'] if f['id'].endswith('a') or f['id'].startswith('S')]
    selected.sort(key=lambda f:(not f['id'].startswith('S'),f['id']))
    if args.only:
        selected=[f for f in selected if f['id'] in args.only]
        assert {f['id'] for f in selected}==set(args.only), 'Unknown/unsupported drawing ID'
    # Preload only the proxies the selected documents need. A part-only subset
    # can be drawn without installing unrelated workbenches.
    if any(f['id'].startswith('S') for f in selected):
        gen.sheetmetal_installation()
        import SheetMetalCmd, SheetMetalCornerReliefCmd, SheetMetalBaseCmd
        import SheetMetalUnfoldCmd, SheetMetalFoldCmd
    if any(f['kind'] == 'assembly' for f in selected):
        import Assembly
    OUT.mkdir(exist_ok=True)
    rows=recipes(); made=[]; failures=[]
    for fixture in selected:
        ident=fixture['id']
        before=hashlib.sha256((gen.OUT/fixture['file']).read_bytes()).hexdigest()
        try:
            d=App.openDocument(str(gen.OUT/fixture['file']))
            svg,sizes,notes=sheet(d,fixture,rows[ident[:3]])
            export(svg,ident)
            made.append(dict(id=ident,overall_mm=sizes,notes=notes,source_sha256=before))
            print('DRAWN',ident,flush=True)
        except Exception as exc:
            import traceback;traceback.print_exc()
            failures.append(dict(id=ident,reason=str(exc)))
        finally:
            for name in list(App.listDocuments()):
                App.closeDocument(name)
        assert before==hashlib.sha256((gen.OUT/fixture['file']).read_bytes()).hexdigest()
    current_failures = failures[:]
    if args.only and (OUT/'manifest.json').exists():
        previous = json.loads((OUT/'manifest.json').read_text())
        made = [f for f in previous['drawn'] if f['id'] not in args.only] + made
        failures = [f for f in previous['failed'] if f['id'] not in args.only] + failures
    made.sort(key=lambda f: (not f['id'].startswith('S'), f['id']))
    requested = {recipe+'a' for recipe in rows}
    requested.update(recipe+variant for recipe,(_,twins) in rows.items()
                     if recipe.startswith('S') for variant in twins)
    modeled = {f['id'] for f in manifest['fixtures']}
    missing = []
    for ident in sorted(requested-modeled):
        reason = next((item['reason'] for item in manifest['not_made']
                       if ident == item['recipe'] or ident[:3] == item['recipe']),
                      'No reference model in the FreeCAD 1.1.4 set; the current booklet includes recipes added after that set.')
        missing.append(dict(id=ident,reason=reason))
    report=dict(license='CC0-1.0',source='generated/freecad-1.1.4/manifest.json',
                booklet=gen.BOOKLET, source_booklet=manifest['booklet'], not_drawn=missing,
                drawn=made,failed=failures,not_modeled=manifest['not_made'],
                scope='Every available a model and every available S twin; non-S twins share the base reference.')
    (OUT/'manifest.json').write_text(json.dumps(report,indent=2)+'\n')
    if current_failures:
        raise SystemExit(1)


if __name__=='__main__':
    main()
