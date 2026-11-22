#!/usr/bin/env python3
"""Deploy guardrail for progress.dutchmancad.xyz, run in a real browser (Playwright Chromium).

  check-live.py save BEFORE.json       record every card's measures on the live pages (run before a deploy)
  check-live.py compare BEFORE.json    after the deploy: fail if
     - a measure a card showed before is gone, or now says "not measured" / has no numbers;
     - a Gallery card has no picture, or any page says "No preview" / "Picture coming" on the Gallery;
     - the scoreboard table is clipped at 1440 px (wider than its box with no scroll box), or the page is not full width.
Exit status 1 lists every failure. BASE (env PROGRESS_BASE) defaults to https://progress.dutchmancad.xyz.
"""
import json, os, re, sys
from playwright.sync_api import sync_playwright

BASE = os.environ.get('PROGRESS_BASE', 'https://progress.dutchmancad.xyz')
CHROME = os.environ.get('CHROME', os.path.expanduser('~/.cache/ms-playwright/chromium-1255/chrome-linux64/chrome'))
# Old and new wordings of the same measure map to one name.
NAMES = [(re.compile(r'^(shape|bodies within 0\.1 mm)\b', re.I), 'shape'),
         (re.compile(r'^(parts in place|placements)\b', re.I), 'placements'),
         (re.compile(r'^parts with history\b', re.I), 'parts_with_history'),
         (re.compile(r'^editable history\b', re.I), 'history')]
NUM = re.compile(r'(\d[\d,]*)\s*(?:/|of)\s*(\d[\d,]*)')

def norm_title(t):
    return re.sub(r'\s+', ' ', t.replace('·', ' ')).strip().lower()

def measures(page):
    """{card title: {measure: 'n of m' or None}} from every card on the page (old and new layouts)."""
    cards = page.evaluate('''() => [...document.querySelectorAll('article')].map(a => ({
        title: (a.querySelector('h2,h3')?.innerText || '').trim(),
        lines: [...a.querySelectorAll('li, p')].map(e => e.innerText.trim())}))''')
    out = {}
    for c in cards:
        if not c['title']:
            continue
        m = out.setdefault(norm_title(c['title']), {})
        for line in c['lines']:
            for piece in line.split('\n'):
                piece = re.sub(r'^[^\w]+', '', piece).strip()
                for rx, name in NAMES:
                    if rx.search(piece):
                        n = NUM.search(piece)
                        if n:
                            m[name] = f'{n.group(1)} of {n.group(2)}'
                        else:
                            m.setdefault(name, None)
    return out

def snapshot(b):
    pg = b.new_page(viewport={'width': 1440, 'height': 900})
    pg.goto(BASE + '/', wait_until='networkidle')
    data = {'home': measures(pg)}
    pg.close()
    return data

def compare(b, before):
    fails = []
    after = snapshot(b)['home']
    for title, ms in before['home'].items():
        for name, value in ms.items():
            if value is None:
                continue
            now = after.get(title, {}).get(name, 'missing')
            if now in (None, 'missing'):
                fails.append(f'{title}: {name} was {value}, now {"gone" if now == "missing" else "not measured"}')
    pg = b.new_page(viewport={'width': 1440, 'height': 900})
    pg.goto(BASE + '/gallery', wait_until='networkidle')
    text = pg.inner_text('body')
    for bad in ('No preview', 'Picture coming', 'not measured'):
        if bad in text:
            fails.append(f'gallery: says "{bad}"')
    nopic = pg.evaluate('''() => [...document.querySelectorAll('article')].filter(a => !a.querySelector('img')).map(a => a.innerText.split('\\n')[1] || '?')''')
    fails += [f'gallery: card without a picture: {t}' for t in nopic]
    broken = pg.evaluate('''async () => { const imgs=[...document.querySelectorAll('article img')]; imgs.forEach(i=>i.loading='eager');
        await Promise.all(imgs.map(i=>i.decode().catch(()=>{}))); return imgs.filter(i=>!(i.complete && i.naturalWidth>0)).map(i=>i.alt); }''')
    fails += [f'gallery: picture does not load: {a}' for a in broken]
    pg.goto(BASE + '/scoreboard/', wait_until='networkidle')
    clip = pg.evaluate('''() => { const t=document.querySelector('table'); if(!t) return 'no table';
        const box=t.parentElement; const style=getComputedStyle(box);
        const scrolls = ['auto','scroll'].includes(style.overflowX);
        if (t.scrollWidth > box.clientWidth + 1 && !scrolls) return `table ${t.scrollWidth}px in a ${box.clientWidth}px box without a scroll box`;
        if (t.scrollWidth > box.clientWidth + 1) return `columns hidden behind a scroll at 1440 px (${t.scrollWidth} > ${box.clientWidth})`;
        const main=document.querySelector('main')||document.body; if (main.clientWidth < 1200) return `page is ${main.clientWidth}px wide at 1440 px, not full width`;
        return null; }''')
    if clip:
        fails.append(f'scoreboard: {clip}')
    pg.close()
    return fails

def main():
    if len(sys.argv) != 3 or sys.argv[1] not in ('save', 'compare'):
        sys.exit(__doc__)
    with sync_playwright() as p:
        b = p.chromium.launch(executable_path=CHROME, headless=True, args=['--no-sandbox'])
        if sys.argv[1] == 'save':
            data = snapshot(b)
            with open(sys.argv[2], 'w') as f:
                json.dump(data, f, indent=1)
            print(f'saved {sum(len(v) for v in data["home"].values())} measures on {len(data["home"])} cards')
            return 0
        fails = compare(b, json.load(open(sys.argv[2])))
    if fails:
        print('LIVE CHECK FAILED:\n' + '\n'.join(f'- {x}' for x in fails))
        return 1
    print('live check passed')
    return 0

if __name__ == '__main__':
    sys.exit(main())
