import { fixtureCards, renderPath, designPictures } from "./scoreboard.js";
import { changes, label, placements, placementDone, galleryStatus, projectShape } from "./progress.js";
export const esc = (x) =>
  String(x ?? "").replace(
    /[&<>"']/g,
    (c) =>
      ({ "&": "&amp;", "<": "&lt;", ">": "&gt;", '"': "&quot;", "'": "&#39;" })[
        c
      ],
  );
const bar = (n, t, name = "Editable history") =>
  `<progress value="${esc(n)}" max="${esc(Math.max(t, 1))}" aria-label="${esc(name)}">${esc(n)} of ${esc(t)}</progress>`;
function features(fs, links) {
  return `<h2>Features</h2><table><thead><tr><th>Feature</th><th>Progress</th></tr></thead><tbody>${fs
    .map((f) => {
      const l = f.loss_codes
        .map((c) => links[c] || links[c.split(".")[0]])
        .find(Boolean);
      return `<tr><td>${esc(f.name)}<br><small>${esc(label(f.kind))}</small></td><td>${{ rebuilt: "✅ rebuilt", geometry: "🟡 geometry only", blocked: "❌ not yet" }[f.status]}<br>${esc(f.reason)} ${l ? `<a rel="noreferrer" href="${esc(l.url)}">${esc(l.title)}</a>` : ""}</td></tr>`;
    })
    .join("")}</tbody></table>`;
}
const easternTime = new Intl.DateTimeFormat("en-US", {
  timeZone: "America/New_York", day: "numeric", month: "short",
  hour: "numeric", minute: "2-digit", hour12: true,
});
function formatTime(value) {
  const raw = String(value ?? ""), date = new Date(raw);
  if (!Number.isFinite(date.getTime())) return raw;
  const parts = Object.fromEntries(easternTime.formatToParts(date).map(({ type, value }) => [type, value]));
  return `${parts.day} ${parts.month}, ${parts.hour}:${parts.minute} ${parts.dayPeriod} ET`;
}
const tick = (done, text, partial = false) => `${done ? "✅" : partial ? "🔄" : "🟡"} ${text}`;
function shapeLine(s, hasStep) {
  if (!hasStep) return "📎 shape check: send your STEP export to compare";
  if (s?.steps.opens.ok === false) return "🟡 shape check against your STEP: after it opens";
  switch (s?.steps.step_match.status) {
    case "verified": return "✅ shape matches STEP";
    case "partial": return "🔄 shape: checked in part, no difference found yet";
    case "mismatch": return s.steps.placements?.total > 1
      ? "🟡 shape: some parts differ from your STEP. We're on it."
      : "🟡 shape differs from your STEP. We're on it.";
    default: return "⏳ shape not checked yet";
  }
}

export function render(reg, history, links) {
  const s = history.at(-1);
  let body = `<h1>${reg.kind === "pair" ? "Your file in Dutchman" : esc(reg.title)}</h1>`;
  if (reg.kind === "pair") {
    body += `<h2>${esc(reg.file_name)}</h2><p>Received ${esc(formatTime(reg.received))}</p>${reg.has_step ? `<p>STEP reference: ${esc(reg.step_name)}</p>` : ""}<ol><li>✅ Received</li>`;
    if (s) {
      const h = s.steps.history,
        p = placements(s);
      body += `<li>${s.steps.opens.ok ? "✅" : "❌"} Opens in Dutchman</li><li>${s.steps.step_match.status === "verified" ? "✅" : "🟡"} Shape matches your STEP (${esc(s.steps.step_match.status)})</li>${p ? `<li>${placementDone(s) && p.assumed === 0 ? "✅" : "🟡"} ${p.confirmed} of ${p.total} parts confirmed in place, ${p.assumed} assumed</li>` : ""}<li>Editable history ${h.rebuilt} of ${h.total}${bar(h.rebuilt, h.total)}</li><li>${s.dutchman.released ? `✅ In a released Dutchman (${esc(s.dutchman.version)})` : "🟡 In a released Dutchman — awaiting release"}</li></ol>${features(s.features, links)}`;
    } else
      body += `<li>Opens in Dutchman — awaiting measurement</li><li>Shape matches your STEP — awaiting measurement</li><li>Editable history — awaiting measurement<progress value="0" max="1" aria-label="Editable history awaiting measurement"></progress></li><li>In a released Dutchman — awaiting measurement</li></ol>`;
  } else if (s)
    for (const m of s.models) {
      const v = m.variants.main;
      body += `<section><h2>${esc(m.name)}</h2><p>${v.mapped}/${v.total} features map; ${v.rebuilt} rebuild</p>${bar(v.mapped, v.total)}<p>${esc(projectShape(m).text)}</p>${m.variants.stacked ? `<p>With open fixes: ${m.variants.stacked.mapped}/${m.variants.stacked.total}</p>` : ""}<h3>Top blockers</h3><ul>${[
        ...v.blockers,
      ]
        .sort((a, b) => b.count - a.count)
        .map(
          (b) =>
            `<li>${b.url ? `<a rel="noreferrer" href="${esc(b.url)}">${esc(b.family)}</a>` : esc(b.family)} ×${b.count} (${esc(b.owner)})</li>`,
        )
        .join("")}</ul>${features(v.features, links)}</section>`;
    }
  body += `<h2>Changes</h2><ul>${
    history.length
      ? history
          .flatMap((s, i) =>
            changes(reg.kind, history[i - 1], s).map(
              (line) => `<li>${esc(formatTime(s.measured_at))}: ${esc(line)}</li>`,
            ),
          )
          .reverse()
          .join("")
      : "<li>Waiting for the first measurement.</li>"
  }</ul>`;
  if (reg.kind === "pair") body += publicForm(reg);
  return document(body);
}
function document(body, privatePage = true) {
  return `<!doctype html><html lang="en"><meta charset="utf-8"><meta name="viewport" content="width=device-width,initial-scale=1">${privatePage ? '<meta name="robots" content="noindex,nofollow">' : ""}<meta name="referrer" content="no-referrer"><title>Dutchman progress</title><style>:root{color-scheme:light dark;--bg:#f6f7f5;--panel:#fff;--fg:#1d2321;--muted:#5b6662;--line:#d9dfdb;--accent:#1f6f5c}@media(prefers-color-scheme:dark){:root{--bg:#141816;--panel:#1d2321;--fg:#e8ecea;--muted:#a3ada9;--line:#323a37;--accent:#5fbf9f}}*{box-sizing:border-box}body{margin:0;background:var(--bg);color:var(--fg);font:16px/1.5 system-ui,sans-serif}main{max-width:760px;margin:auto;padding:${privatePage ? "20px" : "20px 16px"};overflow-wrap:anywhere}header{font-weight:750;color:var(--accent);font-size:1.4rem}a{color:var(--accent)}small{color:var(--muted)}li{padding:8px 0}table{width:100%;table-layout:fixed;border-collapse:collapse;background:var(--panel)}td,th{padding:10px;text-align:left;border-bottom:1px solid var(--line);overflow-wrap:anywhere}progress{display:block;width:100%;accent-color:var(--accent)}section{margin:28px 0}.card{background:var(--panel);border:1px solid var(--line);border-radius:12px;padding:16px;margin:24px 0;min-width:0}label{display:block;margin:12px 0}input[type=text]{display:block;width:100%;max-width:100%;font:inherit;padding:8px}button{font:inherit;padding:8px 16px}</style><main><header>Dutchman</header>${body}</main></html>`;
}

function publicForm(reg) {
  return `<section><h2>Public tracker</h2><p>Choose a public title that is safe to share. Only the title, progress, and optional display name appear publicly.</p><form method="POST" action="/s/${esc(reg.token)}/public"><label><input type="checkbox" name="public"${reg.public ? " checked" : ""}> Show on the public tracker</label><label>Public title (required when sharing, at most 60 characters)<input type="text" name="title" maxlength="60" value="${esc(reg.public_title)}"></label><label><input type="checkbox" name="show_name"${reg.show_name ? " checked" : ""}> Show my name</label><label>Display name (at most 40 characters)<input type="text" name="name" maxlength="40" value="${esc(reg.public_name)}"></label><button type="submit">Save</button></form></section>`;
}
const percent = (n, total) => total ? Math.round(n * 100 / total) : 0;
function publicPair(s, reg) {
  const received = "<li>✅ received</li>";
  if (!s) return `<ol>${received}<li>⏳ opens: not checked yet</li><li>${esc(shapeLine(s, !!reg.has_step))}</li><li>⏳ placements: not checked yet</li><li>⏳ editable history: not checked yet</li><li>⏳ not in a released Dutchman yet</li></ol>`;
  const h = s.steps.history, p = placements(s);
  const missing = p ? Math.max(0, p.total - p.confirmed - p.assumed) : 0;
  const placed = !p ? "⏳ placements: not checked yet"
    : p.confirmed === p.total && !p.assumed ? "✅ every part placed"
    : `${p.confirmed || p.assumed ? "🔄" : "🟡"} ${p.confirmed} of ${p.total} parts confirmed in place${p.assumed ? `, ${p.assumed} assumed` : ""}${missing ? `, ${missing} not placed yet` : ""}`;
  const opens = s.steps.opens.ok ? "✅ opens" : "🟡 opens: it doesn't convert yet. We're on it.";
  const history = h.total > 0
    ? `${esc(tick(h.rebuilt === h.total, `Editable history: ${percent(h.rebuilt, h.total)}% (${h.rebuilt} of ${h.total})`, h.rebuilt < h.total))}${bar(h.rebuilt, h.total)}`
    : esc(s.steps.opens.ok ? "⏳ editable history: no features found yet" : "⏳ editable history: after it opens");
  // Only blocker families cross into this view: feature names and reasons can be private.
  const families = new Map();
  for (const loss of s.losses) {
    const family = loss.code.split(".")[0];
    if (loss.count > 0) families.set(family, (families.get(family) ?? 0) + loss.count);
  }
  const blocker = [...families].sort((a, b) => b[1] - a[1])[0]?.[0];
  return `<ol>${received}<li>${esc(opens)}</li><li>${esc(shapeLine(s, !!reg.has_step))}</li><li>${esc(placed)}${p ? bar(p.confirmed, p.total, "Placements") : ""}</li><li>${history}</li><li>${esc(s.dutchman.released ? `✅ in Dutchman ${s.dutchman.version}` : "⏳ not in a released Dutchman yet")}</li></ol>${blocker ? `<p>What's left: ${esc(label(blocker))}</p>` : ""}`;
}
function countedLine(name, n, total) {
  const measured = n != null && total != null;
  return `<li>${esc(measured ? tick(total > 0 && n === total, `${name}: ${n}/${total}`, n > 0 && n < total) : `⏳ ${name}: awaiting measurement`)}${measured ? bar(n, total, name) : ""}</li>`;
}
function publicProject(s) {
  if (!s) return `<p>Waiting for the first measurement.</p>`;
  return s.models.map((m) => {
    const v = m.variants.main;
    return `<section><h3>${esc(m.name)}</h3><ol>${countedLine("Editable history", v.rebuilt, v.total)}<li>${esc(projectShape(m).text)}</li>${"placed" in v ? countedLine("Placements", v.placed, v.placements) : ""}${"parts_with_history" in v ? countedLine("Parts with history", v.parts_with_history, v.parts_total) : ""}</ol><p>${esc(v.mapped)} mapped; ${esc(v.rebuilt)} rebuilt</p>${m.variants.stacked ? `<p>With open fixes: ${esc(m.variants.stacked.mapped)}/${esc(m.variants.stacked.total)}</p>` : ""}${v.note ? `<p>${esc(v.note)}</p>` : ""}</section>`;
  }).join("");
}
// Project registrations are built-in public feeds; pair owners explicitly opt in.
// Keep this check here too so alternate callers cannot accidentally render private pairs.
export function galleryCards(cards, designs = {}) {
  const seen = new Set();
  return cards.filter(({ reg }) => reg.kind === "project" || (reg.public === 1 && reg.public_title))
    .flatMap(({ reg, history }) => {
      const identity = `${reg.kind}:${reg.key}`;
      if (seen.has(identity)) return [];
      seen.add(identity);
      const snapshot = history.at(-1);
      const models = reg.kind === "project" && snapshot?.models?.length ? snapshot.models : [null];
      return models.map((model) => {
        const program = sourceProgram(reg, snapshot);
        const title = reg.kind === "pair" ? reg.public_title : `${reg.title}${model ? ` · ${model.name}` : ""}`;
        const url = `/d/${reg.kind}/${encodeURIComponent(reg.key)}${model ? `/${encodeURIComponent(model.name)}` : ""}`;
        const pictures = designPictures(designs, reg, model);
        return { reg, history, snapshot, model, program, title, url, render: renderPath(model?.render) ?? pictures.sc, original: pictures.original, credit: pictures.credit, creditUrl: pictures.creditUrl, ...galleryStatus(reg.kind, snapshot, model) };
      });
    });
}
const programs = ["Fusion", "Inventor", "SolidWorks", "Solid Edge", "FreeCAD", "Onshape"];
function sourceProgram(reg, s) {
  // Use file type internally; never render a pair's private filename.
  const ext = reg.file_name?.split(".").at(-1)?.toLowerCase();
  const types = { f3d: "Fusion", f3z: "Fusion", ipt: "Inventor", iam: "Inventor", sldprt: "SolidWorks", sldasm: "SolidWorks", par: "Solid Edge", psm: "Solid Edge", fcstd: "FreeCAD", "onshape-bundle": "Onshape" };
  if (reg.kind === "pair") return types[ext] ?? "Program not recorded";
  // This schema is the Fusion RailCore producer, rather than a title guess.
  return s?.schema === "dutchman.railcore-progress/1" ? "Fusion" : "Program not recorded";
}
function checked(c) {
  const s = c.snapshot;
  if (!s) return `<p class="checked">Waiting for the first measurement.</p>`;
  const commit = s.dutchman?.commit || s.variants?.main.commit;
  const build = s.dutchman?.version ? `Dutchman ${s.dutchman.version}` : commit ? `Dutchman build ${commit.slice(0, 8)}` : null;
  return `<p class="checked">${s.measured_at ? `Checked <time datetime="${esc(s.measured_at)}">${esc(formatTime(s.measured_at))}</time>` : "Check date not measured yet"}${build ? ` · ${esc(build)}` : ""}</p>`;
}
function shared(c) {
  return c.reg.kind === "pair" && c.reg.show_name && c.reg.public_name ? `<p class="checked">Shared by ${esc(c.reg.public_name)}</p>` : "";
}
// A design with both pictures shows the original next to Dutchman's SolidCraft result, same view.
const pairTile = (c, big) => `<div class="picture pair${big ? " big" : ""}"><figure><img src="${esc(c.original)}" alt="${esc(c.title)}: original" loading="lazy"><figcaption>Original</figcaption></figure><figure><img src="${esc(c.render)}" alt="${esc(c.title)}: in SolidCraft after Dutchman" loading="lazy"><figcaption>SolidCraft (Dutchman)</figcaption></figure></div>`;
function credit(c) {
  if (!c.credit) return "";
  const text = esc(c.credit);
  const linkText = c.creditUrl ? c.creditUrl.replace(/^https:\/\//, "") : "";
  return `<p class="credit">${c.creditUrl && text.includes(linkText) ? text.replace(linkText, `<a rel="noreferrer" href="${esc(c.creditUrl)}">${esc(linkText)}</a>`) : text}</p>`;
}
const tile = (c, big = false) => c.render && c.original ? pairTile(c, big) : c.render ? `<div class="picture"><img src="${esc(c.render)}" alt="${esc(c.title)}" loading="lazy"></div>` : `<div class="picture" aria-label="No preview available"><span>${esc(c.program)}</span><small>No preview available</small></div>`;
export function renderPublic(cards, program = "", score = {}, designs = {}) {
  const all = [...galleryCards(cards, designs), ...fixtureCards(score)];
  const visible = program ? all.filter((c) => c.program === program) : all;
  const counts = Object.fromEntries([...new Set(["full", "shape", "partial", "geometry", "unmeasured", "failing", "pending", ...all.map((c) => c.status)])].map((status) => [status, all.filter((c) => c.status === status).length]));
  const names = [...programs, ...new Set(all.map((c) => c.program).filter((p) => !programs.includes(p)))].filter((p) => all.some((c) => c.program === p));
  let body = `<h1>Designs in Dutchman</h1><p class="lead">Conversion progress, one design at a time.</p><div class="summary" aria-label="All public designs by status">${[["full", "Full history"], ["shape", "Shape verified, history partial"], ...(counts.partial ? [["partial", "Partial history"]] : []), ["geometry", "Geometry only"], ["unmeasured", "Shape not measured"], ["failing", "Failing"], ...(counts.pending ? [["pending", "Not checked yet"]] : []), ...Object.keys(counts).filter((k) => k.startsWith("fixture:")).map((k) => [k, k === "fixture:mixed" ? "Mixed fixture results" : `Fixtures: ${k.slice(8)}`])].map(([key, name]) => `<div data-status="${key}"><strong>${counts[key]}</strong><span>${name}</span></div>`).join("")}</div><nav class="filters" aria-label="Filter by source program">${["", ...names].map((p) => `<a href="${p ? `?program=${encodeURIComponent(p)}` : "?"}"${p === program ? ' aria-current="page"' : ""}>${esc(p || "All")} <span>${p ? all.filter((c) => c.program === p).length : all.length}</span></a>`).join("")}</nav><h2 class="results">${esc(program || "All programs")} · ${visible.length} ${visible.length === 1 ? "design" : "designs"}</h2><div class="gallery">`;
  body += visible.map((c) => `<article class="design"><a class="card-link" href="${esc(c.url)}">${tile(c)}<div class="card-body"><p class="program">${esc(c.program)}</p><h2>${esc(c.title)}</h2><p class="status ${c.status}">${esc(c.statusText)}</p>${projectLines(c)}${c.fixture ? "" : c.total ? bar(c.n, c.total) : ""}${checked(c)}<span class="view">View progress →</span></div></a>${shared(c)}${credit(c)}</article>`).join("");
  body += `</div>${!visible.length ? `<p class="empty">No public designs${program ? ` from ${esc(program)}` : ""} yet.</p>` : ""}<footer><p>This page shows Dutchman's conversion progress on designs people chose to share. Built-in project feeds are also public. Every design is private unless its owner turns sharing on.</p><p>To share yours, open your private progress page using the link on Dutchy's card or from /progress in Discord, and turn on "Show on the public tracker".</p></footer>`;
  return galleryDocument(body.replace('<div class="gallery">', `${score.unavailable ? '<p class="checked">Fixture results are temporarily unavailable.</p>' : ""}<div class="gallery">`));
}
// The picture gallery: every card that has a picture, as thumbnails. A click opens the
// picture full size in an overlay (CSS :target, so it works without JavaScript).
export function renderGallery(cards, program = "", score = {}, designs = {}) {
  const all = [...galleryCards(cards, designs), ...fixtureCards(score)].filter((c) => c.render);
  const visible = program ? all.filter((c) => c.program === program) : all;
  const names = [...programs, ...new Set(all.map((c) => c.program).filter((p) => !programs.includes(p)))].filter((p) => all.some((c) => c.program === p));
  const shots = [];
  const figure = (c, src, caption, full = src) => {
    const id = `g${shots.length + 1}`;
    shots.push(`<div class="lightbox" id="${id}" role="dialog" aria-label="${esc(c.title)}: ${esc(caption)}"><a class="close" href="#gallery" aria-label="Close">×</a><img src="${esc(full)}" alt="${esc(c.title)}: ${esc(caption)}" loading="lazy"><p>${esc(c.title)} · ${esc(caption)}</p></div>`);
    return `<a href="#${id}" class="thumb"><img src="${esc(src)}" alt="${esc(c.title)}: ${esc(caption)}" loading="lazy"><span>${esc(caption)}</span></a>`;
  };
  const items = visible.map((c) => `<article class="shot"><div class="thumbs${c.original ? " two" : ""}">${c.original ? figure(c, c.original, "Original") : ""}${figure(c, c.render, c.original ? "SolidCraft (Dutchman)" : c.fixture ? "Dutchman result" : "SolidCraft (Dutchman)", c.full || c.render)}</div><p><a href="${esc(c.url)}">${esc(c.title)}</a> <small>${esc(c.statusText)}</small></p>${credit(c)}</article>`).join("");
  const body = `<h1 id="gallery">Gallery</h1><p class="lead">Pictures of public designs: the original next to Dutchman's result in SolidCraft. Click a picture to enlarge it.</p><nav class="filters" aria-label="Filter by source program">${["", ...names].map((p) => `<a href="/gallery${p ? `?program=${encodeURIComponent(p)}` : ""}"${p === program ? ' aria-current="page"' : ""}>${esc(p || "All")} <span>${p ? all.filter((c) => c.program === p).length : all.length}</span></a>`).join("")}</nav><div class="shots">${items}</div>${visible.length ? "" : `<p class="empty">No pictures${program ? ` from ${esc(program)}` : ""} yet.</p>`}${shots.join("")}`;
  return galleryDocument(body, false, "gallery");
}
function projectLines(c) {
  if (!c.model) return "";
  const v = c.model.variants.main;
  return `<p class="metrics">${esc(projectShape(c.model).text)}<br>Editable history: features kept ${v.rebuilt} of ${v.total}</p>`;
}
function fixtureFix(fix) {
  const url = typeof fix === "string" ? fix : fix?.url;
  const title = typeof fix === "object" ? fix?.title : "Issue / fix";
  return typeof url === "string" && /^https:\/\/github\.com\/[^\s\\]+$/.test(url)
    ? `<p><a href="${esc(url)}" rel="noreferrer">${esc(title || "Issue / fix")}</a></p>`
    : typeof fix === "string" ? `<p>${esc(fix)}</p>` : "";
}
function fixtureDetail(c) {
  return galleryDocument(`<p><a href="/">← All designs</a></p><p class="program">${esc(c.program)}</p><h1>${esc(c.title)}</h1>${tile(c)}<p class="status">${esc(c.statusText)}</p>${checked(c)}<section><h2>Published fixture results</h2>${c.rows.map((r) => `<section><h3>${esc(r.recipe)} · ${esc(r.status)}</h3><p>Editable history: features kept ${esc(r.rebuilt)} of ${esc(r.total)}</p>${(r.lines ?? []).map((line) => `<p>${esc(line)}</p>`).join("")}<p>Shape matches: ${esc(r.matches ?? "not checked")}; wrong bodies: ${esc(r.wrong_bodies ?? "not checked")}</p>${r.first_fallback ? `<p>${esc(r.first_fallback)}</p>` : ""}${fixtureFix(r.fix)}</section>`).join("")}</section><p><a href="/scoreboard/">Full scoreboard</a></p>`, true);
}
const blockerWords = {
  "unsupported feature": "This feature is not supported yet",
  "unknown family": "The feature type is not recognized yet",
  "native sketch profile": "The source sketch outline needs support",
  "native face reference": "Some source faces cannot be found yet",
  "native body reference": "Some source bodies cannot be found yet",
  "nonplanar sketch": "Sketches outside a flat plane need support",
  "face absent on replay": "A face is missing when the history is rebuilt",
  "source body check": "The rebuilt body still needs a shape check",
  "edge midpoint unproven": "Some edges still need to be matched",
  "unresolved reference": "A feature refers to geometry that cannot be found yet",
};
function blockerList(c, links) {
  const entries = c.model ? c.model.variants.main.blockers : c.snapshot?.losses.map((l) => ({ family: l.code, count: l.count })) ?? [];
  const blockers = entries.filter((b) => b.count > 0).map((b) => {
    const link = links[b.family] || links[b.family.split(".")[0]];
    const name = blockerWords[b.family] ?? link?.title ?? label(b.family.split(".")[0]);
    const url = link?.url || b.url;
    return `<li>${esc(name)} · ${b.count}${b.owner ? ` <small>(${esc(b.owner)})</small>` : ""}${url ? ` — <a rel="noreferrer" href="${esc(url)}">Issue / fix</a>` : " — No linked fix yet"}</li>`;
  });
  return blockers.length ? `<ul>${blockers.join("")}</ul>` : `<p>${c.snapshot ? "No blockers reported in this measurement." : "Blockers have not been checked yet."}</p>`;
}
export function renderDetail(c, links = {}) {
  if (c.fixture) return fixtureDetail(c);
  const s = c.snapshot;
  let body = `<p><a href="/">← All designs</a></p><p class="program">${esc(c.program)}</p><h1>${esc(c.title)}</h1>${c.render ? `<a class="enlarge" href="${esc(c.render)}">${tile(c, true)}</a>` : ""}${credit(c)}${shared(c)}<p class="status ${c.status}">${esc(c.statusText)}</p>${checked(c)}${projectLines(c)}<section><h2>What converts</h2>`;
  if (c.model) {
    body += publicProject({ models: [c.model] });
    body += `<p>Editable history counts features rebuilt successfully. Mapped features are reported separately.</p>`;
  } else body += c.reg.kind === "project" ? "<p>No models measured yet.</p>" : publicPair(s, c.reg);
  body += `</section><section><h2>What still needs work</h2>${blockerList(c, links)}</section>`;
  if (c.model) {
    body += `<section><h2>Feature details</h2><details><summary>Show all ${c.model.variants.main.features.length} features</summary>${features(c.model.variants.main.features, links).replace("<h2>Features</h2>", "")}</details></section>`;
    const stacked = c.model.variants.stacked;
    if (stacked) body += `<section><h2>Open fixes</h2><p>${esc(s.variants.stacked?.description ?? "Results with open fixes")}</p><p>${stacked.mapped} of ${stacked.total} features map; ${stacked.rebuilt} rebuild.</p>${(s.variants.stacked?.dutchman_prs ?? []).map((url) => `<p><a rel="noreferrer" href="${esc(url)}">${esc(url)}</a></p>`).join("")}</section>`;
  }
  // Pair feature names and free-text reasons stay private, even after sharing.
  body += `<section><h2>Recent progress</h2><ul>${c.history.flatMap((s, i) => {
    if (c.reg.kind === "pair") return changes("pair", c.history[i - 1], s).map((line) => `<li>${esc(formatTime(s.measured_at))}: ${esc(line)}</li>`);
    const model = s.models.find((m) => m.name === c.model?.name);
    if (!model) return [];
    return [`<li>${esc(formatTime(s.measured_at))}: ${model.variants.main.mapped} of ${model.variants.main.total} features map; ${model.variants.main.rebuilt} rebuild.</li>`];
  }).reverse().join("") || "<li>Waiting for the first measurement.</li>"}</ul></section>`;
  return galleryDocument(body, true);
}
function galleryDocument(body, detail = false, page = "designs") {
  return `<!doctype html><html lang="en"><head><meta charset="utf-8"><meta name="viewport" content="width=device-width,initial-scale=1"><meta name="referrer" content="no-referrer"><title>Dutchman progress</title><style>
:root{color-scheme:light dark;--bg:#f6f7f5;--panel:#fff;--fg:#1d2321;--muted:#5b6662;--line:#d9dfdb;--accent:#1f6f5c;--soft:#e9eeeb}@media(prefers-color-scheme:dark){:root{--bg:#141816;--panel:#1d2321;--fg:#e8ecea;--muted:#a3ada9;--line:#323a37;--accent:#5fbf9f;--soft:#252e29}}*{box-sizing:border-box}body{margin:0;background:var(--bg);color:var(--fg);font:16px/1.5 system-ui,sans-serif}main{max-width:${detail ? "900" : "1180"}px;margin:auto;padding:28px 20px 56px;overflow-wrap:anywhere}a{color:var(--accent);text-underline-offset:3px}a:focus-visible{outline:3px solid var(--accent);outline-offset:4px}.top{display:flex;justify-content:space-between;gap:16px;align-items:center;border-bottom:1px solid var(--line);padding-bottom:20px;margin-bottom:36px}.brand{font-weight:750;text-decoration:none;font-size:1.2rem}h1{font-size:clamp(30px,4vw,44px);line-height:1.15;letter-spacing:-.035em;margin:16px 0}h2{font-size:22px}.lead{color:var(--muted);font-size:18px;margin-bottom:28px}.summary{display:grid;grid-template-columns:repeat(4,minmax(0,1fr));gap:12px;margin:28px 0}.summary>div{padding:16px;background:var(--panel);border:1px solid var(--line);border-radius:10px}.summary strong{display:block;font-size:30px;line-height:1.2}.summary span{color:var(--muted);font-size:14px}.filters{display:flex;flex-wrap:wrap;gap:8px;margin:28px 0 20px}.filters a{border:1px solid var(--line);border-radius:999px;padding:8px 16px;text-decoration:none;font-size:14px}.filters a[aria-current]{background:var(--accent);color:var(--bg);border-color:var(--accent)}.filters span{margin-left:8px}.results{font-size:14px;font-weight:500;color:var(--muted);margin:0 0 16px}.gallery{display:grid;grid-template-columns:repeat(3,minmax(0,1fr));gap:24px}.design{min-width:0;border:1px solid var(--line);background:var(--panel);border-radius:12px;overflow:hidden;display:flex;flex-direction:column}.card-link{color:inherit;text-decoration:none;display:flex;flex-direction:column;flex:1}.card-link:hover h2{color:var(--accent);text-decoration:underline}.picture{height:172px;display:flex;flex-direction:column;justify-content:center;align-items:center;gap:8px;background:var(--soft);border-bottom:1px solid var(--line);color:var(--muted)}.picture img{width:100%;height:100%;object-fit:contain}.metrics{font-size:13px;line-height:1.65;margin:0 0 12px}.picture span{font-size:25px;font-weight:600;letter-spacing:-.03em}.picture small{font-size:12px}.card-body{padding:20px;display:flex;flex-direction:column;flex:1}.program{text-transform:uppercase;letter-spacing:.09em;font-size:11px;font-weight:700;color:var(--muted);margin:0 0 8px}.design h2{font-size:21px;line-height:1.3;margin:0 0 16px}.status{font-weight:600;font-size:14px;margin:0 0 12px}.partial{color:var(--accent)}.checked,small{color:var(--muted);font-size:12px}.checked{line-height:1.65;margin:16px 0}.design>.checked{padding:0 20px}.view{font-size:14px;font-weight:600;color:var(--accent);margin-top:auto;padding-top:8px}progress{display:block;width:100%;height:6px;accent-color:var(--accent)}footer{border-top:1px solid var(--line);margin-top:40px;padding-top:20px;color:var(--muted);font-size:13px;max-width:80ch}section{margin:28px 0;border-top:1px solid var(--line);padding-top:12px}section section{border:0;padding:0;margin:16px 0}summary{cursor:pointer;color:var(--accent);padding:8px 0}li{padding:6px 0}table{width:100%;table-layout:fixed;border-collapse:collapse;background:var(--panel)}td,th{text-align:left;vertical-align:top;padding:12px;border-bottom:1px solid var(--line);overflow-wrap:anywhere}th{font-size:14px}ul,ol{padding-left:24px}@media(max-width:850px){.gallery{grid-template-columns:repeat(2,minmax(0,1fr))}}@media(max-width:560px){main{padding:20px 16px 40px}.top{margin-bottom:28px}.summary{grid-template-columns:repeat(2,minmax(0,1fr));gap:8px}.summary>div{padding:12px}.gallery{grid-template-columns:minmax(0,1fr);gap:20px}.picture{height:160px}.card-body{padding:18px}td,th{padding:8px;font-size:14px}.top a{font-size:14px}}.tabs{display:flex;gap:16px;flex-wrap:wrap}.tabs a[aria-current]{font-weight:700;text-decoration:none;border-bottom:2px solid var(--accent)}.pair{display:grid;grid-template-columns:1fr 1fr;gap:1px;background:var(--line);padding:0;align-items:stretch}.pair figure{margin:0;background:var(--soft);display:flex;flex-direction:column;min-width:0;height:100%}.pair img{flex:1;min-height:0;width:100%;object-fit:contain}.pair figcaption{font-size:11px;text-transform:uppercase;letter-spacing:.06em;color:var(--muted);text-align:center;padding:4px 0}.picture.big{height:auto;aspect-ratio:16/5;border:1px solid var(--line);border-radius:10px;overflow:hidden;margin:16px 0}.picture.big:not(.pair){aspect-ratio:16/10}.enlarge{display:block}.credit{font-size:12px;color:var(--muted);margin:8px 0;padding:0 20px 16px}main>.credit{padding:0}.shots{display:grid;grid-template-columns:repeat(3,minmax(0,1fr));gap:20px}.shot{min-width:0;background:var(--panel);border:1px solid var(--line);border-radius:12px;overflow:hidden}.shot>p{margin:10px 14px}.shot .credit{padding:0 14px 12px;margin:0}.thumbs{display:grid;grid-template-columns:1fr;gap:1px;background:var(--line)}.thumbs.two{grid-template-columns:1fr 1fr}.thumb{position:relative;display:block;background:var(--soft);aspect-ratio:8/5}.thumb img{width:100%;height:100%;object-fit:contain;display:block}.thumb span{position:absolute;left:6px;bottom:4px;font-size:11px;color:var(--muted);background:var(--panel);padding:0 6px;border-radius:6px}.lightbox{display:none}.lightbox:target{display:flex;position:fixed;inset:0;z-index:10;background:rgba(0,0,0,.86);flex-direction:column;align-items:center;justify-content:center;padding:48px 12px 12px}.lightbox img{max-width:100%;max-height:calc(100vh - 110px);object-fit:contain;background:#fff;border-radius:6px}.lightbox p{color:#eee;font-size:14px;margin:10px 0 0;text-align:center}.lightbox .close{position:absolute;top:8px;right:16px;color:#fff;font-size:36px;text-decoration:none;line-height:1}@media(max-width:850px){.shots{grid-template-columns:repeat(2,minmax(0,1fr))}}@media(max-width:560px){.shots{grid-template-columns:minmax(0,1fr)}.tabs{gap:12px}.top{flex-wrap:wrap}.picture.big{aspect-ratio:16/7}}
</style></head><body><main><header class="top"><a class="brand" href="/">Dutchman / Progress</a><nav class="tabs" aria-label="Pages"><a href="/"${page === "designs" ? ' aria-current="page"' : ""}>Designs</a><a href="/gallery"${page === "gallery" ? ' aria-current="page"' : ""}>Gallery</a><a href="/scoreboard/">Scoreboard ↗</a></nav></header>${body}</main></body></html>`;
}
