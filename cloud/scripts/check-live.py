#!/usr/bin/env python3
"""Deploy guardrail for progress.dutchmancad.xyz, run in a real browser (Playwright Chromium).

  check-live.py save BEFORE.json       record every card's measures on the live pages (run before a deploy)
  check-live.py compare BEFORE.json    after the deploy: fail if
     - a measure a card showed before is gone, or now says "not measured" / has no numbers;
     - a Gallery card has no picture, or any page says "No preview" / "Picture coming" on the Gallery;
     - the scoreboard table is clipped at 1440 px (wider than its box with no scroll box), or the page is not full width.
Exit status 1 lists every failure. BASE (env PROGRESS_BASE) defaults to https://progress.dutchmancad.xyz.
"""
import json, os, re, sys, urllib.request
from concurrent.futures import ThreadPoolExecutor
from urllib.parse import urljoin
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

def picture_boxes(pg, path):
    """Load the page like a person would (scroll to the end so lazy pictures load), then fail on any picture
    box that is empty: no <img>, an image that did not load, or a "Picture coming" / "No preview" placeholder."""
    out = []
    pg.set_default_timeout(30000)
    pg.goto(BASE + path, wait_until='load')
    height = pg.evaluate('document.body.scrollHeight')
    for y in range(0, height + 900, 600):
        pg.evaluate(f'window.scrollTo(0, {y})')
        pg.wait_for_timeout(60)
    try:
        pg.wait_for_function("() => [...document.images].every(i => i.complete)", timeout=30000)
    except Exception:
        pass  # images still loading after 30 s are reported below as not loaded
    empty = pg.evaluate("""() => [...document.querySelectorAll('article')].flatMap(a => {
        const name = (a.querySelector('h3')?.innerText || '?').trim();
        const boxes = [...a.querySelectorAll('.pic, .shots figure')];
        // A shared volunteer pair is text-only by design (its pictures are never published).
        if (!boxes.length && a.classList.contains('nopic')) return [];
        if (!boxes.length) return [`${name}: no picture box`];
        return boxes.flatMap(box => {
          const img = box.querySelector('img');
          if (!img) return [`${name}: empty picture box (${box.innerText.trim() || 'blank'})`];
          if (!(img.complete && img.naturalWidth > 0)) return [`${name}: picture did not load (${img.getAttribute('src')})`];
          return [];
        });
      })""")
    out += [f'{path}: {e}' for e in empty]
    text = pg.inner_text('body')
    for bad in ('No preview', 'Picture coming', 'not measured'):
        if bad in text:
            out.append(f'{path}: says "{bad}"')
    return out

def demo_links(pg, path):
    """Every outbound demo link (the public demo site) on a page."""
    pg.goto(BASE + path, wait_until='load')
    return pg.evaluate("""() => [...new Set([...document.querySelectorAll('a[href]')].map(a => a.href)
        .filter(h => /^https:\\/\\/(dutchman-cad\\.github\\.io|dutchmancad\\.xyz)\\/demo\\//.test(h)))]""")

def status(url):
    """HTTP status: HEAD, falling back to GET; 15 s timeout."""
    for method in ('HEAD', 'GET'):
        try:
            req = urllib.request.Request(url, method=method, headers={'User-Agent': 'check-live'})
            with urllib.request.urlopen(req, timeout=15) as r:
                return r.status
        except urllib.error.HTTPError as e:
            if method == 'GET':
                return e.code
        except Exception as e:
            if method == 'GET':
                return f'error {e}'
    return 'error'

def check_demo_links(pg):
    links = {}
    for path in ('/', '/gallery'):
        for u in demo_links(pg, path):
            links.setdefault(u, path)
    with ThreadPoolExecutor(8) as ex:
        codes = list(ex.map(status, links))
    print(f'checked {len(links)} demo links')
    return [f'{p}: demo link {u} returned {c}' for (u, p), c in zip(links.items(), codes) if c != 200]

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
    for path in ('/', '/gallery'):
        fails += picture_boxes(pg, path)
    fails += check_demo_links(pg)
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


def telemetry_probes():
    # The Worker checks the body before any budget or D1 write: these probes write nothing.
    base = os.environ.get('TELEMETRY_BASE', 'https://dutchmancad.xyz')
    out = []
    statuses = []
    for path, method, body, expected in (
        ('/telemetry/v1/report', 'POST', b'{', 400),
        ('/telemetry/v1/report', 'GET', None, 405),
        ('/telemetry/v1/admin/summary', 'GET', None, 401),
    ):
        request = urllib.request.Request(base + path, data=body, method=method, headers={'User-Agent': 'check-live'})
        try:
            with urllib.request.urlopen(request, timeout=15) as response:
                actual = response.status
        except urllib.error.HTTPError as error:
            actual = error.code
        except Exception:
            actual = 'unavailable'
        statuses.append(actual)
        if actual != expected:
            out.append(f'telemetry {method} {path}: expected {expected}, got {actual}')
    # Not activated: the apex is the static GitHub Pages site, which answers 404, or 405 to a POST.
    if statuses in ([404, 404, 404], [405, 404, 404]):
        return False, []
    return not out, out

def telemetry_transition(before_activated, after_activated):
    if before_activated and not after_activated:
        return ['telemetry: activated before deploy, inactive after deploy']
    return []

def main():
    if len(sys.argv) != 3 or sys.argv[1] not in ('save', 'compare'):
        sys.exit(__doc__)
    with sync_playwright() as p:
        b = p.chromium.launch(executable_path=CHROME, headless=True, args=['--no-sandbox'])
        if sys.argv[1] == 'save':
            activated, failures = telemetry_probes()
            if failures:
                print('LIVE CHECK FAILED: ' + '; '.join(failures))
                return 1
            data = snapshot(b)
            data['telemetry_activated'] = activated
            with open(sys.argv[2], 'w') as f:
                json.dump(data, f, indent=1)
            print(f'saved {sum(len(v) for v in data["home"].values())} measures on {len(data["home"])} cards')
            return 0
        with open(sys.argv[2]) as f:
            before = json.load(f)
        activated, probe_failures = telemetry_probes()
        fails = (compare(b, before) + probe_failures +
                 telemetry_transition(before.get('telemetry_activated', False), activated))
    if fails:
        print('LIVE CHECK FAILED:\n' + '\n'.join(f'- {x}' for x in fails))
        return 1
    print('live check passed')
    return 0

if __name__ == '__main__':
    sys.exit(main())
