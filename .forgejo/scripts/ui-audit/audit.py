#!/usr/bin/env python3
"""Mechanical UI audit of public pages (read-only: GET navigations only).

usage: audit.py URLS_FILE OUT_DIR [--langs en-US,de-DE] [--jobs N] [--chromium PATH] [--pseudo-de]

URLS_FILE: one page per line:  URL [label] [optional]   (${VAR} in a URL is expanded from the environment)
           '#' starts a comment; "optional" means a 404/5xx is SKIP, not FAIL
           (a page that may not be deployed yet).
OUT_DIR:   screenshots <label>-<w>x<h>-<lang>.png, results.json, results.csv.

Per page x viewport x language it records:
  overflow     document.documentElement.scrollWidth > clientWidth  -> FAIL, plus the widest
               offending element (tag, id/class, width). Elements clipped by a scrolling or
               hidden-overflow ancestor are not counted.
  small_text   visible text elements with computed font-size < 12px
  small_tap    visible a/button/input/summary/select/[role=button] under 40x40 CSS px
               (links inside running text are exempt)
  phone only (390x844, 430x932; isMobile, touch, DPR 3, CPU throttled 4x):
               DOMContentLoaded, load, interactive (= max(load, end of the last long task))
               and long-task total, in ms. FAIL when load or interactive > 2000 ms.
--pseudo-de: layout pass for a language that is not here yet (pages stay lang=en). After load, every
  visible text node is replaced by a lengthened version (each word x1.35 in length; every 5th long word
  becomes the compound "Konstruktionsvorlagenuebersicht", unbreakable), then the overflow and tap checks
  run again. Only 390x844 and 1600x900, en-US only; timings are not judged. FAIL = page overflow.
--timing-warn: phone load/interactive over 2 s goes in "warns" and never fails the run (for shared CI
  runners, where wall-clock time depends on other jobs); overflow and HTTP errors still fail.
--retry-timing N (default 1): a phone load/interactive FAIL (and nothing else wrong with that cell) is measured again
  up to N times before it counts; the record keeps "retried": N. Overflow and HTTP errors are never retried.
Exit code 1 on any FAIL (overflow, phone load/interactive > 2 s, HTTP error on a
non-optional page), else 0.
"""
import argparse, concurrent.futures as cf, csv, hashlib, json, os, re, sys, time
from playwright.sync_api import sync_playwright

PSEUDO_WIDTHS = (390, 1600)
VIEWPORTS = [(390, 844, True), (430, 932, True), (768, 1024, False), (1600, 900, False)]
PHONE_LIMIT_MS = 2000
TIMING_WARN_ONLY = False  # --timing-warn: slow phone timings are reported, not failed (shared CI runners)
THROTTLE = 4
MIN_FONT_PX = 12
MIN_TAP_PX = 40
DEFAULT_CHROMIUM = os.path.expanduser(
    "~/.cache/ms-playwright/chromium-1255/chrome-linux64/chrome")

LONGTASK_INIT = """
window.__lt = [];
try { new PerformanceObserver(l => { for (const e of l.getEntries())
  window.__lt.push([e.startTime, e.duration]); }).observe({type: 'longtask', buffered: true}); } catch (e) {}
"""

# Runs in the page. Returns overflow culprit, small text and small tap-target data.
# Runs in the page with --pseudo-de: lengthen every visible text node (not SVG drawings, not scripts).
PSEUDO_JS = r"""
() => {
  const SUF = ['ung', 'keit', 'schaft', 'lich', 'ver', 'ens'];
  const LONG = 'Konstruktionsvorlagen\u00fcbersicht';
  let k = 0, n = 0;
  const lengthen = (w) => {
    if (w.length < 3) return w;
    if (w.length >= 6 && (k++ % 5) === 0) return LONG;
    const want = Math.ceil(w.length * 1.35);
    let out = w, i = 0;
    while (out.length < want) out += SUF[i++ % SUF.length];
    return out.slice(0, Math.max(want, w.length));
  };
  const walker = document.createTreeWalker(document.body, NodeFilter.SHOW_TEXT);
  const nodes = [];
  while (walker.nextNode()) nodes.push(walker.currentNode);
  for (const t of nodes) {
    const el = t.parentElement;
    if (!el || !t.nodeValue.trim()) continue;
    if (el.closest('script,style,noscript,template,svg,textarea,title')) continue;
    t.nodeValue = t.nodeValue.replace(/[A-Za-z\u00c0-\u00ff]+/g, (w) => { n++; return lengthen(w); });
  }
  return n;
}
"""

MEASURE_JS = r"""
(opts) => {
  const MINF = opts.minFont, MINT = opts.minTap;
  const de = document.documentElement, cw = de.clientWidth;
  const vis = (el) => {
    const cs = getComputedStyle(el);
    if (cs.display === 'none' || cs.visibility === 'hidden' || cs.visibility === 'collapse') return null;
    if (parseFloat(cs.opacity) === 0) return null;
    const r = el.getBoundingClientRect();
    if (r.width <= 1 || r.height <= 1) return null;
    for (let p = el.parentElement; p; p = p.parentElement) {
      const c = getComputedStyle(p);
      if (c.display === 'none' || c.visibility === 'hidden') return null;
      if (c.contentVisibility === 'hidden') return null;
      if (p.tagName === 'DETAILS' && !p.open && el.tagName !== 'SUMMARY' &&
          !(el.closest('summary'))) return null;
    }
    return r;
  };
  const desc = (el) => {
    let s = el.tagName.toLowerCase();
    if (el.id) s += '#' + el.id;
    const c = (typeof el.className === 'string' ? el.className : '').trim().split(/\s+/).filter(Boolean).slice(0, 3);
    if (c.length) s += '.' + c.join('.');
    return s;
  };
  const txt = (el) => (el.innerText || el.value || el.getAttribute('aria-label') || el.title || '').trim().replace(/\s+/g, ' ').slice(0, 40);
  // clipped by an ancestor that scrolls or hides overflow? then it cannot widen the page
  const clipped = (el) => {
    let abs = getComputedStyle(el).position === 'absolute';
    for (let p = el.parentElement; p && p !== document.body && p !== de; p = p.parentElement) {
      const c = getComputedStyle(p);
      const positioned = c.position !== 'static' || c.transform !== 'none' || c.contain.includes('paint');
      if (abs && !positioned) continue;   // an absolute box escapes a static scroller
      if (c.overflowX !== 'visible') {
        const r = p.getBoundingClientRect();
        if (r.right <= cw + 1 && r.left >= -1) return true;
      }
      if (positioned) abs = false;
    }
    return false;
  };

  const out = {};
  out.scrollWidth = de.scrollWidth; out.clientWidth = cw;
  out.overflow = de.scrollWidth > cw;
  out.docHeight = Math.max(de.scrollHeight, document.body ? document.body.scrollHeight : 0);
  out.htmlLang = de.lang || '';
  out.title = document.title;
  let culprits = [];
  const all = document.body ? document.body.querySelectorAll('*') : [];
  for (const el of all) {
    if (['SCRIPT','STYLE','LINK','META','HEAD','NOSCRIPT','TEMPLATE'].includes(el.tagName)) continue;
    const cs = getComputedStyle(el);
    if (cs.display === 'none' || cs.position === 'fixed') continue;
    if (cs.visibility === 'hidden') continue;
    const r = el.getBoundingClientRect();
    if (r.width === 0 && r.height === 0) continue;
    if (r.right > cw + 1 || r.left < -1) {
      if (clipped(el)) continue;
      culprits.push({el: desc(el), width: Math.round(r.width), left: Math.round(r.left), right: Math.round(r.right)});
    }
  }
  culprits.sort((a, b) => (b.right - a.right) || (b.width - a.width));
  out.culprit = culprits.length ? culprits[0] : null;
  out.culprit_count = culprits.length;

  // small text: elements with their own non-blank text node
  const small = [];
  const walker = document.createTreeWalker(document.body || de, NodeFilter.SHOW_TEXT);
  const seen = new Set();
  let textTotal = 0;
  while (walker.nextNode()) {
    const n = walker.currentNode;
    if (!n.nodeValue.trim()) continue;
    const el = n.parentElement;
    if (!el || seen.has(el)) continue;
    if (['SCRIPT','STYLE','NOSCRIPT','TEMPLATE','OPTION','TITLE'].includes(el.tagName)) continue;
    seen.add(el);
    if (!vis(el)) continue;
    textTotal++;
    const fs = parseFloat(getComputedStyle(el).fontSize);
    if (fs < MINF) small.push({el: desc(el), px: Math.round(fs * 10) / 10, text: txt(el)});
  }
  out.text_elements = textTotal;
  out.small_text = small.length;
  out.small_text_examples = small.slice(0, 5);
  const byKey = {};
  for (const s of small) byKey[s.el + ' ' + s.px] = (byKey[s.el + ' ' + s.px] || 0) + 1;
  out.small_text_groups = Object.entries(byKey).sort((a, b) => b[1] - a[1]).slice(0, 5);

  // tap targets
  const taps = [], total = [];
  const sel = 'a[href], button, input:not([type=hidden]), select, textarea, summary, [role=button]';
  for (const el of document.querySelectorAll(sel)) {
    let r = vis(el);
    if (!r) {
      // a visually hidden native checkbox/radio/file input is activated through its label
      const lb = (el.labels && el.labels[0]) || el.closest('label');
      r = (el.tagName === 'INPUT' && lb) ? vis(lb) : null;
      if (!r) continue;
    }
    if (el.disabled) continue;
    const lab = (el.type === 'checkbox' || el.type === 'radio') && el.labels && el.labels.length;
    if (lab) { const lr = vis(el.labels[0]); if (lr) r = lr; }
    total.push(1);
    if (r.width >= MINT && r.height >= MINT) continue;
    if (el.tagName === 'A') {
      // exempt: an inline link inside running text
      const cs = getComputedStyle(el);
      const p = el.closest('p, li, dd, td, blockquote, div, span, summary, figcaption') || el.parentElement;
      if (cs.display === 'inline' && p) {
        let rest = p.textContent || '';
        for (const a of p.querySelectorAll('a')) rest = rest.replace(a.textContent || '', '');
        if (rest.replace(/\s+/g, ' ').trim().length >= 25) continue;
      }
    }
    taps.push({el: desc(el), w: Math.round(r.width), h: Math.round(r.height), text: txt(el)});
  }
  out.tap_total = total.length;
  out.small_tap = taps.length;
  out.small_tap_examples = taps.slice(0, 6);
  const tk = {};
  for (const t of taps) tk[t.el] = (tk[t.el] || 0) + 1;
  out.small_tap_groups = Object.entries(tk).sort((a, b) => b[1] - a[1]).slice(0, 5);
  return out;
}
"""


def slug(url):
    m = re.match(r"https?://([^/]+)(/.*)?$", url)
    host, path = (m.group(1), m.group(2) or "/") if m else (url, "/")
    path = re.sub(r"/v/[^/]+", "/v/TOKEN", path)  # never put a volunteer token in a file name
    p = re.sub(r"[^A-Za-z0-9]+", "-", path).strip("-") or "root"
    return f"{host.split('.')[0]}-{p}"[:100]


def read_urls(path):
    items = []
    for line in open(path, encoding="utf-8"):
        line = line.split("#", 1)[0].strip()
        if not line:
            continue
        parts = line.split()
        url, rest = os.path.expandvars(parts[0]), parts[1:]  # ${VAR} lets a token stay out of the file
        optional = "optional" in rest
        rest = [r for r in rest if r != "optional"]
        label = rest[0] if rest else slug(url)
        items.append({"url": url, "label": label, "optional": optional})
    return items


def redact(url):
    return re.sub(r"/v/[^/]+", "/v/TOKEN", url)


def audit_one(task):
    item, lang, outdir, chromium, pseudo = task
    results = []
    with sync_playwright() as pw:
        browser = pw.chromium.launch(
            executable_path=chromium if os.path.exists(chromium) else None,
            args=[f"--lang={lang}", "--disable-dev-shm-usage"])
        for (w, h, phone) in ([v for v in VIEWPORTS if v[0] in PSEUDO_WIDTHS] if pseudo else VIEWPORTS):
            rec = {"label": item["label"], "url": redact(item["url"]), "lang": lang, "pseudo_de": pseudo,
                   "viewport": f"{w}x{h}", "phone": phone, "optional": item["optional"]}
            ctx = browser.new_context(
                viewport={"width": w, "height": h}, locale=lang,
                extra_http_headers={"Accept-Language": f"{lang},{lang.split('-')[0]};q=0.9"},
                is_mobile=phone, has_touch=phone, device_scale_factor=3 if phone else 1,
                user_agent=("Mozilla/5.0 (Linux; Android 14; Pixel 8) AppleWebKit/537.36 "
                            "(KHTML, like Gecko) Chrome/140.0.0.0 Mobile Safari/537.36") if phone else None)
            ctx.add_init_script(LONGTASK_INIT)
            page = ctx.new_page()
            try:
                cdp = ctx.new_cdp_session(page)
                if phone:
                    cdp.send("Emulation.setCPUThrottlingRate", {"rate": THROTTLE})
                    cdp.send("Performance.enable")
                t0 = time.time()
                try:
                    resp = page.goto(item["url"], wait_until="load", timeout=45000)
                except Exception as e:
                    if "Download is starting" not in str(e):
                        raise
                    resp = ctx.request.get(item["url"])  # a PDF/zip: check the link answers, GET only
                rec["status"] = resp.status if resp else None
                ctype = (resp.headers.get("content-type", "") if resp else "")
                rec["content_type"] = ctype
                if "html" not in ctype:
                    rec["note"] = "not HTML; status only"
                    if "image/png" in ctype and resp:
                        b = resp.body()
                        if b[:8] == b"\x89PNG\r\n\x1a\n":
                            rec["note"] = f"PNG {int.from_bytes(b[16:20],'big')}x{int.from_bytes(b[20:24],'big')}, {len(b)} bytes"
                    elif resp:
                        rec["note"] = f"{ctype.split(';')[0]}, {len(resp.body())} bytes"
                    rec["verdict"] = "PASS" if rec["status"] and rec["status"] < 400 else (
                        "SKIP" if item["optional"] else "FAIL")
                    continue
                if rec["status"] and rec["status"] >= 400:
                    rec["verdict"] = "SKIP" if item["optional"] else "FAIL"
                    rec["note"] = f"HTTP {rec['status']}"
                    continue
                try:
                    page.wait_for_load_state("networkidle", timeout=8000)
                except Exception:
                    pass
                page.wait_for_timeout(700)
                nav = page.evaluate("""() => { const n = performance.getEntriesByType('navigation')[0];
                    return n ? {dcl: n.domContentLoadedEventEnd, load: n.loadEventEnd, ttfb: n.responseStart,
                                transfer: n.transferSize, fcp: (performance.getEntriesByName('first-contentful-paint')[0]||{}).startTime||null}
                             : null; }""")
                lt = page.evaluate("window.__lt || []")
                rec["bytes"] = nav.get("transfer") if nav else None
                if nav:
                    rec["dcl_ms"] = round(nav["dcl"])
                    rec["load_ms"] = round(nav["load"])
                    rec["ttfb_ms"] = round(nav["ttfb"])
                    rec["fcp_ms"] = round(nav["fcp"]) if nav["fcp"] else None
                    ends = [s + d for s, d in lt]
                    rec["longtask_total_ms"] = round(sum(d for _, d in lt))
                    rec["longtask_count"] = len(lt)
                    rec["interactive_ms"] = round(max([nav["load"]] + ends))
                if phone:
                    try:
                        m = {x["name"]: x["value"] for x in cdp.send("Performance.getMetrics")["metrics"]}
                        rec["task_duration_s"] = round(m.get("TaskDuration", 0), 3)
                    except Exception:
                        pass
                if phone:  # timings are taken; measure the DOM at full speed
                    cdp.send("Emulation.setCPUThrottlingRate", {"rate": 1})
                if pseudo:
                    rec["pseudo_words"] = page.evaluate(PSEUDO_JS)
                    page.wait_for_timeout(300)
                meas = page.evaluate(MEASURE_JS, {"minFont": MIN_FONT_PX, "minTap": MIN_TAP_PX})
                rec.update(meas)
                if rec["overflow"] and not rec.get("culprit"):
                    rec["culprit"] = {"el": "(not found: pseudo-element, fixed or transformed box)", "width": 0}
                body = page.evaluate("document.body ? document.body.innerText : ''")
                rec["text_hash"] = hashlib.sha1(body.encode()).hexdigest()[:10]
                fails = []
                if rec["overflow"]:
                    fails.append("overflow")
                if phone and nav and not pseudo:
                    slow = (["load>2s"] if rec["load_ms"] > PHONE_LIMIT_MS else []) + (
                        ["interactive>2s"] if rec["interactive_ms"] > PHONE_LIMIT_MS else [])
                    if TIMING_WARN_ONLY or os.environ.get("UI_AUDIT_TIMING_WARN") == "1":
                        rec["warns"] = slow
                    else:
                        fails += slow
                rec["fails"] = fails
                rec["verdict"] = "FAIL" if fails else "PASS"
                shot = os.path.join(outdir, f"{item['label']}-{w}x{h}-{lang}{'-pde' if pseudo else ''}.png")
                try:
                    page.screenshot(path=shot, full_page=True,
                                    clip={"x": 0, "y": 0, "width": w,
                                          "height": min(2 * h, max(rec["docHeight"], h))})
                    rec["screenshot"] = os.path.basename(shot)
                except Exception as e:
                    rec["screenshot_error"] = str(e)[:100]
            except Exception as e:
                rec["verdict"] = "SKIP" if item["optional"] else "FAIL"
                rec["error"] = str(e).splitlines()[0][:200]
            finally:
                results.append(rec)
                ctx.close()
        browser.close()
    return results


def main():
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument("urls_file")
    ap.add_argument("out_dir")
    ap.add_argument("--langs", default="en-US,de-DE")
    ap.add_argument("--jobs", type=int, default=1,
                    help="parallel browsers; keep 1 when the phone timings matter on a busy host")
    ap.add_argument("--chromium", default=DEFAULT_CHROMIUM)
    ap.add_argument("--timing-warn", action="store_true",
                    help="report slow phone timings as warnings instead of failing")
    ap.add_argument("--retry-timing", type=int, default=1,
                    help="re-measure a timing-only FAIL this many times before failing (default 1)")
    ap.add_argument("--pseudo-de", action="store_true",
                    help="lengthen all visible text (x1.35, German-like compounds) and re-run the checks at 390 and 1600")
    a = ap.parse_args()
    if a.timing_warn:  # an env var so worker processes (any start method) see it too
        os.environ["UI_AUDIT_TIMING_WARN"] = "1"
    os.makedirs(a.out_dir, exist_ok=True)
    items = read_urls(a.urls_file)
    langs = ["en-US"] if a.pseudo_de else a.langs.split(",")
    tasks = [(it, lg, a.out_dir, a.chromium, a.pseudo_de) for it in items for lg in langs]
    allres = []
    with cf.ProcessPoolExecutor(max_workers=max(1, a.jobs)) as ex:
        for res in ex.map(audit_one, tasks):
            for r in res:
                allres.append(r)
                print(f"{r['verdict']:4} {r['label']:40} {r['viewport']:9} {r['lang']:6} "
                      f"ovf={'Y' if r.get('overflow') else 'n'} txt={r.get('small_text','-')} "
                      f"tap={r.get('small_tap','-')} load={r.get('load_ms','-')} int={r.get('interactive_ms','-')} "
                      f"{r.get('note') or r.get('error') or ''}", flush=True)
    TIMING = {"load>2s", "interactive>2s"}
    for attempt in range(1, max(0, a.retry_timing) + 1):
        again = {(r["label"], r["lang"]) for r in allres
                 if r["verdict"] == "FAIL" and r.get("fails") and set(r["fails"]) <= TIMING}
        if not again:
            break
        print(f"\nretry {attempt}: timing FAIL on {len(again)} page/language pair(s), measuring again", flush=True)
        for t in [t for t in tasks if (t[0]["label"], t[1]) in again]:
            for new in audit_one(t):
                for i, old in enumerate(allres):
                    if (old["label"], old["lang"], old["viewport"]) == (new["label"], new["lang"], new["viewport"]) \
                            and old["verdict"] == "FAIL" and set(old.get("fails") or []) <= TIMING and old.get("fails"):
                        new["retried"] = attempt
                        new["first_run"] = {k: old.get(k) for k in ("load_ms", "interactive_ms", "fails")}
                        allres[i] = new
                        print(f"{new['verdict']:4} {new['label']:40} {new['viewport']:9} {new['lang']:6} "
                              f"load={new.get('load_ms','-')} int={new.get('interactive_ms','-')} (retry)", flush=True)
    json.dump(allres, open(os.path.join(a.out_dir, "results-pde.json" if a.pseudo_de else "results.json"), "w"), indent=1)
    cols = ["label", "url", "lang", "viewport", "verdict", "status", "overflow", "culprit_count",
            "small_text", "small_tap", "dcl_ms", "load_ms", "interactive_ms", "longtask_total_ms", "bytes"]
    with open(os.path.join(a.out_dir, "results-pde.csv" if a.pseudo_de else "results.csv"), "w", newline="") as f:
        wr = csv.writer(f)
        wr.writerow(cols)
        for r in allres:
            wr.writerow([r.get(c, "") for c in cols])
    fails = [r for r in allres if r["verdict"] == "FAIL"]
    print(f"\n{len(allres)} checks, {len(fails)} FAIL, "
          f"{sum(1 for r in allres if r['verdict']=='SKIP')} SKIP")
    sys.exit(1 if fails else 0)


if __name__ == "__main__":
    main()
