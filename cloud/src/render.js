import { changes, label, placements, placementDone } from "./progress.js";
export const esc = (x) =>
  String(x ?? "").replace(
    /[&<>"']/g,
    (c) =>
      ({ "&": "&amp;", "<": "&lt;", ">": "&gt;", '"': "&quot;", "'": "&#39;" })[
        c
      ],
  );
const bar = (n, t) =>
  `<progress value="${n}" max="${Math.max(t, 1)}" aria-label="Editable history">${n} of ${t}</progress>`;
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
export function render(reg, history, links) {
  const s = history.at(-1);
  let body = `<h1>${reg.kind === "pair" ? "Your file in Dutchman" : esc(reg.title)}</h1>`;
  if (reg.kind === "pair") {
    body += `<h2>${esc(reg.file_name)}</h2><p>Received ${esc(reg.received)}</p>${reg.has_step ? `<p>STEP reference: ${esc(reg.step_name)}</p>` : ""}<ol><li>✅ Received</li>`;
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
              (line) => `<li>${esc(s.measured_at)}: ${esc(line)}</li>`,
            ),
          )
          .reverse()
          .join("")
      : "<li>Waiting for the first measurement.</li>"
  }</ul>`;
  return `<!doctype html><html lang="en"><meta charset="utf-8"><meta name="viewport" content="width=device-width,initial-scale=1"><meta name="robots" content="noindex,nofollow"><meta name="referrer" content="no-referrer"><title>Dutchman progress</title><style>:root{color-scheme:light dark;--bg:#f6f7f5;--panel:#fff;--fg:#1d2321;--muted:#5b6662;--line:#d9dfdb;--accent:#1f6f5c}@media(prefers-color-scheme:dark){:root{--bg:#141816;--panel:#1d2321;--fg:#e8ecea;--muted:#a3ada9;--line:#323a37;--accent:#5fbf9f}}*{box-sizing:border-box}body{margin:0;background:var(--bg);color:var(--fg);font:16px/1.5 system-ui,sans-serif}main{max-width:760px;margin:auto;padding:20px;overflow-wrap:anywhere}header{font-weight:750;color:var(--accent);font-size:1.4rem}a{color:var(--accent)}small{color:var(--muted)}li{padding:8px 0}table{width:100%;table-layout:fixed;border-collapse:collapse;background:var(--panel)}td,th{padding:10px;text-align:left;border-bottom:1px solid var(--line);overflow-wrap:anywhere}progress{display:block;width:100%;accent-color:var(--accent)}section{margin:28px 0}</style><main><header>Dutchman</header>${body}</main></html>`;
}
