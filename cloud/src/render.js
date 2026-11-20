import { changes, label, placements, placementDone } from "./progress.js";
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
      body += `<section><h2>${esc(m.name)}</h2><p>${v.mapped}/${v.total} features map; ${v.rebuilt} rebuild</p>${bar(v.mapped, v.total)}<p>Bodies within 0.1 mm: ${v.bodies_ok === null ? "awaiting measurement" : `${v.bodies_ok}/${v.bodies_total}`} </p>${m.variants.stacked ? `<p>With open fixes: ${m.variants.stacked.mapped}/${m.variants.stacked.total}</p>` : ""}<h3>Top blockers</h3><ul>${[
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
    return `<section><h3>${esc(m.name)}</h3><ol>${countedLine("Editable history", v.mapped, v.total)}${countedLine("Bodies within 0.1 mm", v.bodies_ok, v.bodies_total)}${"placed" in v ? countedLine("Placements", v.placed, v.placements) : ""}${"parts_with_history" in v ? countedLine("Parts with history", v.parts_with_history, v.parts_total) : ""}</ol><p>${esc(v.rebuilt)} rebuilt</p>${m.variants.stacked ? `<p>With open fixes: ${esc(m.variants.stacked.mapped)}/${esc(m.variants.stacked.total)}</p>` : ""}${v.note ? `<p>${esc(v.note)}</p>` : ""}</section>`;
  }).join("");
}
export function renderPublic(cards) {
  let body = `<h1>Dutchman progress</h1><p>This page shows Dutchman's conversion progress on designs people chose to share. Every design is private unless its owner turns sharing on.</p><p>To share yours, open your private progress page using the link on Dutchy's card or from /progress in Discord, and turn on "Show on the public tracker".</p>`;
  if (!cards.some(({ reg }) => reg.kind === "pair"))
    body += `<p>No one has shared a design yet.</p>`;
  for (const { reg, history } of cards) {
    const s = history.at(-1);
    body += `<article class="card"><h2>${esc(reg.kind === "pair" ? reg.public_title : reg.title)}</h2>${reg.kind === "pair" && reg.show_name && reg.public_name ? `<p>Shared by ${esc(reg.public_name)}</p>` : ""}${reg.kind === "pair" ? publicPair(s, reg) : publicProject(s)}${s ? `<p><small>Measured ${esc(formatTime(s.measured_at))}</small></p>` : ""}</article>`;
  }
  return document(body, false);
}
