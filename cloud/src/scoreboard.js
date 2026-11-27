import proxy from "../worker.js";
import { scoreboardFile } from "./static-pages.js";

// Only this public endpoint supplies fixture cards; private/totals are never read.
// Cloudflare's fetch cache is shared briefly; browsers never fetch score.json.
// With the Worker's env, the static mirror answers first (so the pages keep their fixture cards while the home origin is down).
const scoreboardJson = (path, env) => env ? scoreboardFile(path, env)
  : proxy.fetch(new Request("https://progress.dutchmancad.xyz" + path), { cacheTtl: 60 });
export async function publicScoreboard(env) {
  try {
    const response = await scoreboardJson("/scoreboard/score.json", env);
    if (!response.ok) return { rows: [], unavailable: true };
    const score = await response.json();
    if (!Array.isArray(score.rows)) return { rows: [], unavailable: true };
    return score;
  } catch {
    return { rows: [], unavailable: true };
  }
}
// The publisher's picture index for project models and shared designs:
// {projects: {<project key>: {credit, credit_url, models: {<model name>: {sc, original}}}},
//  pairs: {<pair key>: {sc, original}}}. Paths are relative to /scoreboard/designs/.
// Pair pictures are only ever looked up for registrations whose owner turned sharing on.
export async function publicDesigns(env) {
  try {
    const response = await scoreboardJson("/scoreboard/designs/index.json", env);
    if (!response.ok) return {};
    const index = await response.json();
    return index && typeof index === "object" && !Array.isArray(index) ? index : {};
  } catch {
    return {};
  }
}
const designPath = (path) => typeof path === "string" && /^[A-Za-z0-9._ -]+(?:\/[A-Za-z0-9._ -]+)?\.png$/.test(path) && !path.split("/").includes("..") ? `/scoreboard/designs/${path.split("/").map(encodeURIComponent).join("/")}` : null;
const own = (o, k) => o && typeof o === "object" && Object.prototype.hasOwnProperty.call(o, k) ? o[k] : undefined;
export function designPictures(designs, reg, model) {
  const entry = reg.kind === "project" ? own(own(own(own(designs, "projects"), reg.key), "models"), model?.name)
    : reg.kind === "pair" && reg.public === 1 ? own(own(designs, "pairs"), reg.key) : undefined;
  const project = reg.kind === "project" ? own(own(designs, "projects"), reg.key) : undefined;
  const credit = typeof project?.credit === "string" && project.credit.length <= 300 ? project.credit : null;
  const creditUrl = typeof project?.credit_url === "string" && /^https:\/\/github\.com\/[A-Za-z0-9._\/-]+$/.test(project.credit_url) ? project.credit_url : null;
  // Known, filed differences between the two pictures (Dutchman bugs), linked under the card.
  // `known_differences` is a list; the older single `known_difference` is still read.
  const okKnown = (kd) => kd && typeof kd.title === "string" && kd.title.length <= 120 && typeof kd.url === "string" &&
    /^https:\/\/github\.com\/[A-Za-z0-9._-]+\/[A-Za-z0-9._-]+\/(issues|pull)\/\d+$/.test(kd.url);
  const list = Array.isArray(entry?.known_differences) ? entry.known_differences.slice(0, 5) : entry?.known_difference ? [entry.known_difference] : [];
  const known = list.filter(okKnown).map((kd) => ({ title: kd.title, url: kd.url }));
  return { sc: designPath(entry?.sc), original: designPath(entry?.original), credit, creditUrl, known };
}
const renderPath = (path) => typeof path === "string" && /^(?:img|designs)\/[A-Za-z0-9._ /-]+\.png$/.test(path) && !path.split("/").includes("..") ? `/scoreboard/${path}` : null;
export { renderPath };
// Rank by the published status, then verified matches and fraction of history kept.
const rank = (r) => /✅|complete|full/i.test(r.status) ? 3 : /partial/i.test(r.status) ? 2 : /geometry/i.test(r.status) ? 1 : 0;
export function fixtureCards(score = {}) {
  const groups = new Map();
  const recipes = new Map((Array.isArray(score.recipes) ? score.recipes : []).map((r) => [r.id, r.family]));
  for (const row of score.rows ?? []) {
    if (typeof row.recipe !== "string" || typeof row.program !== "string" || typeof row.status !== "string") continue;
    const family = recipes.get(row.recipe) || row.recipe.match(/^[A-Za-z]+\d+/)?.[0] || row.recipe;
    const key = JSON.stringify([family, row.program]);
    if (!groups.has(key)) groups.set(key, { family, program: row.program, rows: [] });
    groups.get(key).rows.push(row);
  }
  return [...groups.values()].map(({ family, program, rows }) => {
    const ranked = [...rows].sort((a, b) => rank(b) - rank(a) || Number(b.matches === true) - Number(a.matches === true) || (b.total ? b.rebuilt / b.total : 0) - (a.total ? a.rebuilt / a.total : 0) || a.recipe.localeCompare(b.recipe));
    const best = ranked[0];
    const statuses = new Map();
    for (const r of rows) statuses.set(r.status, (statuses.get(r.status) || 0) + 1);
    const statusText = [...statuses].map(([s, n]) => `${n} × ${s}`).join(" · ");
    return { fixture: true, family, program, rows, best, title: `${family} · ${program}`, render: ranked.map((r) => renderPath(r.thumb)).find(Boolean) ?? ranked.map((r) => renderPath(r.render)).find(Boolean) ?? null,
      full: ranked.map((r) => renderPath(r.render)).find(Boolean) ?? null,
      url: `/d/fixture/${encodeURIComponent(program)}/${encodeURIComponent(family)}`,
      status: statuses.size === 1 ? `fixture:${best.status}` : "fixture:mixed", statusText,
      snapshot: { dutchman: score.dutchman, measured_at: score.generated_at }, history: [], reg: { kind: "fixture" }, n: best.rebuilt, total: best.total };
  });
}
