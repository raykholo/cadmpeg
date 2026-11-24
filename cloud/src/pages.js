// The two public pages on progress.dutchmancad.xyz:
//   Designs (/)      every public design with its numbers: showcase models first, then fixture recipes.
//   Gallery (/gallery) what Dutchman can do, in pictures: showcase models only, big pictures.
// Cards are plain: only the title, "View progress" and "Open in browser" are links, so the rest is selectable.
import { designPictures, renderPath } from "./scoreboard.js";
import { ICON_TAGS } from "./icons.js";
import { socialTags, PAGE_CARDS } from "./social.js";
import { galleryStatus, placements } from "./progress.js";
import { STATUS_WORDS, KEY_STATUS, KEY_MEASURES, modelMeasures, modelStatus, demoStatus, recipeCards, projectCredit } from "./showcase.js";

export const esc = (x) => String(x ?? "").replace(/[&<>"']/g, (c) => ({ "&": "&amp;", "<": "&lt;", ">": "&gt;", '"': "&quot;", "'": "&#39;" })[c]);
const easternDate = new Intl.DateTimeFormat("en-US", { timeZone: "America/New_York", day: "numeric", month: "short", hour: "numeric", minute: "2-digit", hour12: true });
function when(value) {
  const d = new Date(String(value ?? ""));
  if (!Number.isFinite(d.getTime())) return null;
  const p = Object.fromEntries(easternDate.formatToParts(d).map(({ type, value }) => [type, value]));
  return `${p.day} ${p.month}, ${p.hour}:${p.minute} ${p.dayPeriod} ET`;
}
const version = (dm, fallbackCommit) => dm?.version ? `Dutchman ${dm.version}` : (dm?.commit || fallbackCommit) ? `Dutchman build ${String(dm?.commit || fallbackCommit).slice(0, 8)}` : null;

// Showcase items: every project model (RailCore, Voron ...) plus the demo's own entries.
// The demo's "railcore" entry is the RailCore 300ZL model: its picture and browser link go on that card.
export function showcaseItems(cards, designs = {}, demo = []) {
  const demoRail = demo.find((d) => d.id === "railcore");
  const items = [], seenProjects = new Set();
  for (const { reg, history } of cards) {
    if (reg.kind !== "project" || seenProjects.has(reg.key)) continue;
    seenProjects.add(reg.key);
    const s = history.at(-1);
    for (const model of s?.models ?? []) {
      const pics = designPictures(designs, reg, model);
      const isRail300 = reg.key === "railcore" && model.name === "300ZL";
      let sc = pics.sc ?? renderPath(model.render) ?? (isRail300 ? demoRail?.thumb : null) ?? null;
      // A RailCore model whose own render is not made yet shows the RailCore 300ZL picture, labelled as such,
      // never an empty box.
      let pictureNote = null;
      if (!sc && reg.key === "railcore" && model.name !== "300ZL") {
        const base = s.models.find((m) => m.name === "300ZL");
        sc = base ? designPictures(designs, reg, base).sc ?? demoRail?.thumb ?? null : null;
        if (sc) pictureNote = "Picture: RailCore 300ZL";
      }
      items.push({
        kind: "project", key: reg.key, title: `${reg.title} ${model.name}`, program: s.schema === "dutchman.railcore-progress/1" ? "Fusion" : "Program not recorded",
        sc, original: pictureNote ? null : pics.original, pictureNote, known: pics.known, measures: modelMeasures(model).map(([k, v]) => `${k}: ${v}`), status: modelStatus(model),
        credit: projectCredit(reg.key, model.name), notice: null,
        browser: isRail300 ? demoRail?.browser ?? null : null,
        url: `/d/project/${encodeURIComponent(reg.key)}/${encodeURIComponent(model.name)}`,
        checked: [when(s.measured_at) && `Checked ${when(s.measured_at)}`, version(s.dutchman, s.variants?.main?.commit)].filter(Boolean).join(" · "),
      });
    }
  }
  // Volunteer designs whose owner turned sharing on: public title and, if chosen, name; never the file name.
  const seenPairs = new Set();
  for (const { reg, history } of cards) {
    if (reg.kind !== "pair" || reg.public !== 1 || !reg.public_title || seenPairs.has(reg.key)) continue;
    seenPairs.add(reg.key);
    const s = history.at(-1), st = galleryStatus("pair", s);
    const pics = designPictures(designs, reg);
    const measures = [];
    if (s) {
      measures.push(`Opens in Dutchman: ${s.steps.opens.ok ? "yes" : "not yet"}`);
      const p = placements(s);
      if (p?.total) measures.push(`Parts in place: ${p.confirmed} of ${p.total}${p.assumed ? `, ${p.assumed} assumed` : ""}`);
      if (s.steps.history.total > 0) measures.push(`Editable history: ${s.steps.history.rebuilt} of ${s.steps.history.total} features`);
    }
    items.push({
      kind: "pair", key: reg.key, title: reg.public_title, program: pairProgram(reg.file_name), sc: pics.sc, original: pics.original,
      measures, status: st.status === "shape" ? "partial" : st.status, credit: null,
      notice: reg.show_name && reg.public_name ? `Shared by ${reg.public_name}` : null, browser: null,
      url: `/d/pair/${encodeURIComponent(reg.key)}`,
      checked: s ? [when(s.measured_at) && `Checked ${when(s.measured_at)}`, version(s.dutchman)].filter(Boolean).join(" · ") : "Waiting for the first measurement",
    });
  }
  for (const d of demo) {
    if (d.id === "railcore") continue;
    items.push({
      kind: "demo", key: d.id, title: d.title, program: d.program, sc: d.thumb, original: null,
      what: d.what, measures: d.stats.map((x) => x[0].toUpperCase() + x.slice(1)), status: demoStatus(d),
      credit: d.credit.author ? { text: [d.credit.author, d.credit.licence].filter(Boolean).join(", "), link: d.credit.link, linkText: d.credit.link?.replace(/^https:\/\//, "") } : null,
      notice: d.notice, browser: d.browser, download: d.download, url: null, checked: "From the public demo",
    });
  }
  return items;
}

function pairProgram(name) {
  const ext = String(name ?? "").split(".").at(-1).toLowerCase();
  return { f3d: "Fusion", f3z: "Fusion", ipt: "Inventor", iam: "Inventor", sldprt: "SolidWorks", sldasm: "SolidWorks", par: "Solid Edge", psm: "Solid Edge", asm: "Solid Edge", fcstd: "FreeCAD", "onshape-bundle": "Onshape" }[ext] ?? "Program not recorded";
}
const pill = (status) => status === "none" ? `<span class="pill none">–</span>` : `<span class="pill ${esc(status)}">${esc(STATUS_WORDS[status] ?? status)}</span>`;
function creditLine(c) {
  if (!c?.text) return "";
  return `<p class="credit">${esc(c.text)}${c.link ? ` · <a rel="noreferrer" href="${esc(c.link)}">${esc(c.linkText || c.link)}</a>` : ""}</p>`;
}
function extras(item) {
  return `${item.pictureNote ? `<p class="checked">${esc(item.pictureNote)}</p>` : ""}${item.known?.length ? `<p class="known">Known ${item.known.length === 1 ? "difference" : "differences"}: ${item.known.map((k) => `<a rel="noreferrer" href="${esc(k.url)}">${esc(k.title)}</a>`).join(" · ")}</p>` : ""}`;
}
function links(item) {
  const out = [];
  if (item.url) out.push(`<a href="${esc(item.url)}">View progress →</a>`);
  if (item.browser) out.push(`<a rel="noreferrer" href="${esc(item.browser)}">Open in browser ↗</a>`);
  if (item.download) out.push(`<a rel="noreferrer" href="${esc(item.download)}">Download ↗</a>`);
  return out.length ? `<p class="links">${out.join("")}</p>` : "";
}
function title(item) {
  return `<h3>${item.url ? `<a href="${esc(item.url)}">${esc(item.title)}</a>` : esc(item.title)}</h3>`;
}
// One picture on the Designs page: the SolidCraft result, else the original, else a plain tile.
function picture(item, alt) {
  const src = item.sc || item.original || item.picture;
  return src ? `<div class="pic"><img src="${esc(src)}" alt="${esc(alt)}" loading="lazy"></div>` : `<div class="pic none"><span>Picture coming</span></div>`;
}
function showcaseCard(item) {
  return `<article class="card">${picture(item, item.title)}<div class="body"><p class="program">${esc(item.program)}</p>${title(item)}${pill(item.status)}${item.what ? `<p class="what">${esc(item.what)}</p>` : ""}<ul class="measures">${item.measures.map((m) => `<li>${esc(m)}</li>`).join("")}</ul>${item.checked ? `<p class="checked">${esc(item.checked)}</p>` : ""}${extras(item)}${creditLine(item.credit)}${item.notice ? `<p class="credit">${esc(item.notice)}</p>` : ""}${links(item)}</div></article>`;
}
function recipeCard(r) {
  const checked = [when(r.checkedAt) && `Checked ${when(r.checkedAt)}`, version(r.dutchman)].filter(Boolean).join(" · ");
  return `<article class="card">${picture(r, `${r.title}: the design`)}<div class="body"><p class="program">Fixture recipe</p>${title(r)}${r.what ? `<p class="what">${esc(r.what)}</p>` : ""}<ul class="results">${r.lines.map((l) => `<li>${pill(l.word)} ${esc(l.text)}</li>`).join("")}</ul>${checked ? `<p class="checked">${esc(checked)}</p>` : ""}${links(r)}</div></article>`;
}
function key(counts, fixtures = false) {
  const st = (fixtures ? [...KEY_STATUS, ["none", "no result from this program yet."]] : KEY_STATUS).filter(([k]) => counts[k] || (k !== "placed" && !(fixtures && k === "placed"))).map(([k, text]) => `<li>${pill(k)} ${esc(text)}${counts[k] != null ? ` <span class="count">${counts[k]}</span>` : ""}</li>`).join("");
  const ms = KEY_MEASURES.map(([k, text]) => `<li><strong>${esc(k)}</strong>: ${esc(text)}</li>`).join("");
  return `<details class="key" open><summary>Key</summary><div class="keycols"><ul>${st}</ul><ul>${ms}</ul></div></details>`;
}
const PROGRAMS = ["Fusion", "Inventor", "SolidWorks", "Solid Edge", "FreeCAD", "Onshape"];
function filters(base, items, program) {
  const has = (it, p) => keep(p)(it);
  const names = [...PROGRAMS, ...new Set(items.flatMap((i) => i.programs ?? [i.program]).filter((p) => !PROGRAMS.includes(p)))].filter((p) => items.some((i) => has(i, p)));
  return `<nav class="filters" aria-label="Filter by source program">${["", ...names].map((p) => `<a href="${base}${p ? `?program=${encodeURIComponent(p)}` : ""}"${p === program ? ' aria-current="page"' : ""}>${esc(p || "All")} <span>${p ? items.filter((i) => has(i, p)).length : items.length}</span></a>`).join("")}</nav>`;
}
const keep = (program) => (i) => !program || i.program === program || (i.lines ? i.lines.some((l) => l.program === program && l.word !== "none") : i.programs?.includes(program));

export function renderHome(cards, program = "", score = {}, designs = {}, demo = []) {
  const show = showcaseItems(cards, designs, demo), recipes = recipeCards(score, designs);
  const counts = {};
  for (const i of show) counts[i.status] = (counts[i.status] ?? 0) + 1;
  const s = show.filter(keep(program));
  const results = recipes.flatMap((r) => r.lines).filter((l) => l.word !== "none");
  const tally = Object.entries(results.reduce((a, l) => ({ ...a, [l.word]: (a[l.word] ?? 0) + 1 }), {})).sort((a, b) => b[1] - a[1]);
  const body = `<h1>Designs in Dutchman</h1><p class="lead">Every public design Dutchman converts, with its numbers. Pictures: <a href="/gallery">Gallery</a>. Small test designs in every CAD program: <a href="/fixtures">Fixtures</a>.</p>${key(counts)}${filters("/", show, program)}
<section><h2>Showcase models <small>${s.length}</small></h2>${s.length ? `<div class="grid">${s.map(showcaseCard).join("")}</div>` : `<p class="empty">None from ${esc(program)} yet.</p>`}</section>
<section><h2>Fixture recipes <small>${recipes.length}</small></h2><p class="note">${recipes.length} small test designs, each built in several CAD programs: ${results.length} program results so far${tally.length ? ` (${tally.map(([w, n]) => `${n} ${STATUS_WORDS[w].toLowerCase()}`).join(", ")})` : ""}. <a href="/fixtures">See every recipe →</a></p></section>
<footer><p>This page shows Dutchman's conversion progress on designs people chose to share, plus public showcase models. Every design is private unless its owner turns sharing on.</p><p>To share yours, open your private progress page using the link on Dutchy's card or from /progress in Discord, and turn on "Show on the public tracker".</p><p>Compact table: <a href="/scoreboard/">Scoreboard</a>.</p></footer>`;
  return page(body, "designs");
}

// Fixtures: every recipe once, our own picture of it, one line per program (private volunteer results as numbers).
export function renderFixtures(score = {}, designs = {}, program = "") {
  const recipes = recipeCards(score, designs);
  const counts = {};
  for (const r of recipes) for (const l of r.lines) if (l.word !== "none") counts[l.word] = (counts[l.word] ?? 0) + 1;
  const visible = recipes.filter(keep(program));
  const body = `<h1>Fixtures</h1><p class="lead">Every fixture recipe once: a small test design, built by volunteers in each CAD program, and how Dutchman converts each program's file. Private files count as results only; their files are never shown. Compact table: <a href="/scoreboard/">Scoreboard</a>.</p>${key(counts, true)}${filters("/fixtures", recipes, program)}${score.unavailable ? `<p class="note">Fixture results are temporarily unavailable.</p>` : ""}${visible.length ? `<div class="grid small">${visible.map(recipeCard).join("")}</div>` : `<p class="empty">No recipes${program ? ` with a ${esc(program)} result` : ""} yet.</p>`}`;
  return page(body, "fixtures");
}

// The Gallery: showcase models with a picture, one wide card each (two per row on a desktop).
// Both pictures side by side only when a real original exists; otherwise one picture.
export function renderShowcase(cards, program = "", designs = {}, demo = []) {
  const all = showcaseItems(cards, designs, demo).filter((i) => i.sc || i.original);
  const visible = all.filter(keep(program));
  const counts = {};
  for (const i of all) counts[i.status] = (counts[i.status] ?? 0) + 1;
  let n = 0;
  const boxes = [];
  const shot = (src, alt, caption) => {
    const id = `g${++n}`;
    boxes.push(`<div class="lightbox" id="${id}" role="dialog" aria-label="${esc(alt)}"><a class="close" href="#top" aria-label="Close">×</a><img src="${esc(src)}" alt="${esc(alt)}" loading="lazy"><p>${esc(alt)}</p></div>`);
    return `<figure><a href="#${id}"><img src="${esc(src)}" alt="${esc(alt)}" loading="lazy"></a>${caption ? `<figcaption>${esc(caption)}</figcaption>` : ""}</figure>`;
  };
  const items = visible.map((i) => {
    const pics = i.sc && i.original ? `<div class="shots two">${shot(i.original, `${i.title}: the original`, `Original (${i.program}'s saved geometry)`)}${shot(i.sc, `${i.title}: Dutchman, rebuilt from history`, "Dutchman (rebuilt from history)")}</div>`
      : `<div class="shots">${shot(i.sc || i.original, `${i.title}${i.sc ? ": in SolidCraft after Dutchman" : ": the original"}`, i.pictureNote ?? (i.sc ? null : "Original · SolidCraft picture coming"))}</div>`;
    return `<article class="card wide${i.sc && i.original ? " pairwide" : ""}">${pics}<div class="body"><p class="program">${esc(i.program)}</p>${title(i)}${pill(i.status)}${i.what ? `<p class="what">${esc(i.what)}</p>` : ""}<ul class="measures">${i.measures.map((m) => `<li>${esc(m)}</li>`).join("")}</ul>${i.checked ? `<p class="checked">${esc(i.checked)}</p>` : ""}${extras(i)}${creditLine(i.credit)}${i.notice ? `<p class="credit">${esc(i.notice)}</p>` : ""}${links(i)}</div></article>`;
  }).join("");
  const body = `<h1 id="top">Gallery</h1><p class="lead">What Dutchman can do, in pictures: real public designs converted to SolidCraft. Click a picture to enlarge it. The numbers for every design are on <a href="/">Designs</a>.</p>${key(counts)}${filters("/gallery", all, program)}${visible.length ? `<div class="grid wide">${items}</div>` : `<p class="empty">No pictures${program ? ` from ${esc(program)}` : ""} yet.</p>`}${boxes.join("")}`;
  return page(body, "gallery");
}

export function page(body, current) {
  const tab = (href, name, id) => `<a href="${href}"${current === id ? ' aria-current="page"' : ""}>${name}</a>`;
  return `<!doctype html><html lang="en"><head><meta charset="utf-8"><meta name="viewport" content="width=device-width,initial-scale=1"><meta name="referrer" content="no-referrer"><title>${{ gallery: "Gallery", fixtures: "Fixtures" }[current] ?? "Designs"} · Dutchman progress</title>${ICON_TAGS}${socialTags(PAGE_CARDS[current] ?? PAGE_CARDS.designs)}<style>
:root{color-scheme:light dark;--bg:#f6f7f5;--panel:#fff;--fg:#1d2321;--muted:#56615d;--line:#d9dfdb;--accent:#1f6f5c;--soft:#eef2ef;--full:#1e7a3c;--partial:#1f5f9e;--geometry:#8a6100;--placed:#5b4b9a;--failing:#b3261e;--pending:#56615d}
@media(prefers-color-scheme:dark){:root{--bg:#141816;--panel:#1d2321;--fg:#e8ecea;--muted:#a3ada9;--line:#323a37;--accent:#5fbf9f;--soft:#252e29;--full:#6fd08f;--partial:#7db4ec;--geometry:#e0b44a;--placed:#b4a6f0;--failing:#ff8a80;--pending:#a3ada9}}
*{box-sizing:border-box}body{margin:0;background:var(--bg);color:var(--fg);font:16px/1.55 system-ui,sans-serif}main{max-width:1280px;margin:auto;padding:24px 24px 56px;overflow-wrap:anywhere}a{color:var(--accent);text-underline-offset:3px}
.top{display:flex;flex-wrap:wrap;justify-content:space-between;gap:12px;align-items:center;border-bottom:1px solid var(--line);padding-bottom:16px;margin-bottom:28px}.brand{font-weight:750;text-decoration:none;font-size:1.15rem}.brand,.tabs a{display:inline-flex;align-items:center;min-height:44px}.tabs{display:flex;gap:18px;flex-wrap:wrap}.tabs a[aria-current]{font-weight:700;text-decoration:none;border-bottom:2px solid var(--accent)}
h1{font-size:clamp(28px,4vw,40px);line-height:1.15;margin:8px 0 8px}h2{font-size:22px;margin:36px 0 12px}h2 small{color:var(--muted);font-weight:500;font-size:16px}.lead{color:var(--muted);font-size:18px;margin:0 0 20px;max-width:80ch}.note{color:var(--muted);max-width:80ch}
.key{background:var(--panel);border:1px solid var(--line);border-radius:10px;padding:12px 16px;margin:16px 0}.key summary{font-weight:700;cursor:pointer}.keycols{display:grid;grid-template-columns:1fr 1fr;gap:8px 32px}.key ul{list-style:none;padding:0;margin:8px 0}.key li{padding:4px 0}.count{color:var(--muted);font-size:14px}
.pill{display:inline-block;align-self:flex-start;font-weight:650;font-size:14px;line-height:1.3;padding:2px 10px;border-radius:999px;border:1.5px solid currentColor;margin-right:6px}.pill.full{color:var(--full)}.pill.partial{color:var(--partial)}.pill.geometry{color:var(--geometry)}.pill.placed{color:var(--placed)}.pill.failing{color:var(--failing)}.pill.pending{color:var(--pending)}.pill.none{color:var(--muted);border-color:transparent}
.filters{display:flex;flex-wrap:wrap;gap:8px;margin:20px 0}.filters a{border:1px solid var(--line);border-radius:999px;padding:6px 14px;text-decoration:none;font-size:15px}.filters a[aria-current]{background:var(--accent);color:var(--bg);border-color:var(--accent)}.filters span{margin-left:6px}
.grid{display:grid;grid-template-columns:repeat(3,minmax(0,1fr));gap:20px}.grid.wide{grid-template-columns:repeat(2,minmax(0,1fr));gap:28px}.grid.wide .pairwide{grid-column:1/-1}.card{min-width:0;background:var(--panel);border:1px solid var(--line);border-radius:12px;overflow:hidden;display:flex;flex-direction:column}
.pic{aspect-ratio:16/10;background:var(--soft);border-bottom:1px solid var(--line);display:flex;align-items:center;justify-content:center}.pic img{width:100%;height:100%;object-fit:contain;display:block}.pic.none span{color:var(--muted)}
.body{padding:16px 18px 18px;display:flex;flex-direction:column;gap:6px;flex:1}.program{text-transform:uppercase;letter-spacing:.08em;font-size:12px;font-weight:700;color:var(--muted);margin:0}.card h3{font-size:20px;line-height:1.3;margin:0 0 4px}.card h3 a{color:inherit}.card h3 a:hover{color:var(--accent)}.what{margin:4px 0;color:var(--muted)}
.measures,.results{list-style:none;padding:0;margin:6px 0}.measures li,.results li{padding:3px 0}.results .pill{font-size:12px;padding:1px 8px}.known{margin:2px 0;font-size:14px}.checked,.credit{color:var(--muted);font-size:14px;margin:2px 0}.links{display:flex;flex-wrap:wrap;gap:16px;margin:auto 0 0;padding-top:8px;font-weight:600}
.shots{display:grid;grid-template-columns:1fr;gap:1px;background:var(--line)}.shots.two{grid-template-columns:1fr 1fr}.shots figure{margin:0;background:var(--soft)}.shots a{display:block}.shots img{width:100%;aspect-ratio:16/10;object-fit:contain;display:block}.shots figcaption{font-size:14px;color:var(--muted);text-align:center;padding:6px}
.lightbox{display:none}.lightbox:target{display:flex;position:fixed;inset:0;z-index:10;background:rgba(0,0,0,.88);flex-direction:column;align-items:center;justify-content:center;padding:48px 12px 12px}.lightbox img{max-width:100%;max-height:calc(100vh - 110px);object-fit:contain;background:#fff;border-radius:6px}.lightbox p{color:#eee;margin:10px 0 0;text-align:center}.lightbox .close{position:absolute;top:8px;right:18px;color:#fff;font-size:38px;text-decoration:none;line-height:1}
footer{border-top:1px solid var(--line);margin-top:40px;padding-top:16px;color:var(--muted);font-size:14px}
@media(max-width:1000px){.grid{grid-template-columns:repeat(2,minmax(0,1fr))}.grid.wide{grid-template-columns:minmax(0,1fr)}}
@media(max-width:600px){main{padding:16px 14px 40px}.grid{grid-template-columns:minmax(0,1fr)}.keycols{grid-template-columns:1fr}.shots.two{grid-template-columns:1fr}}
</style></head><body><main><header class="top"><a class="brand" href="/">Dutchman / Progress</a><nav class="tabs" aria-label="Pages">${tab("/", "Designs", "designs")}${tab("/gallery", "Gallery", "gallery")}${tab("/fixtures", "Fixtures", "fixtures")}<a href="/scoreboard/">Scoreboard ↗</a></nav></header>${body}</main></body></html>`;
}
