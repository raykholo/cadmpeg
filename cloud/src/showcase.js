import proxy from "../worker.js";
import { renderPath } from "./scoreboard.js";

// Plain-word status and measures shared by the Designs page and the Gallery.
// Status words (each has a colour AND the word, and a line in the key):
//   full     "Full history"     every feature came through as an editable feature
//   partial  "Partial history"  some features are editable, the rest is solid shape
//   geometry "Geometry only"    the shape came through, no editable features yet
//   placed   "Parts placed"     an assembly whose parts all sit where the designer put them; features not counted
//   failing  "Failing"          the conversion did not finish, or the shape does not match the original
//   pending  "Not checked yet"
export const STATUS_WORDS = {
  full: "Full history", partial: "Partial history", geometry: "Geometry only",
  placed: "Parts placed", failing: "Failing", pending: "Not checked yet",
};
export const KEY_STATUS = [
  ["full", "every feature came through as an editable feature."],
  ["partial", "some features came through editable; the rest is solid shape."],
  ["geometry", "the shape came through, with no editable features yet."],
  ["placed", "an assembly with every part where its designer put it; features not counted."],
  ["failing", "the conversion did not finish, or the shape does not match the original."],
];
export const KEY_MEASURES = [
  ["Shape", "bodies that match the original within 0.1 mm."],
  ["Parts in place", "parts at the position the designer gave them."],
  ["Editable history", "features that came through as features you can edit."],
  ["Parts with history", "parts that have at least one editable feature."],
];
const fmt = (n) => Number(n).toLocaleString("en-US");
const has = (n, t) => Number.isFinite(n) && Number.isFinite(t) && t > 0;

// One project model (RailCore, Voron ...): the same numbers the old progress page showed, in plain words.
// Never "not measured" when a number exists: visible bodies when measured, else all bodies.
export function modelMeasures(model) {
  const v = model?.variants?.main ?? {};
  const out = [];
  if (has(v.bodies_visible_ok, v.bodies_visible)) out.push(["Shape", `${fmt(v.bodies_visible_ok)} of ${fmt(v.bodies_visible)} visible bodies match the original within 0.1 mm`]);
  else if (has(v.bodies_ok, v.bodies_total)) out.push(["Shape", `${fmt(v.bodies_ok)} of ${fmt(v.bodies_total)} bodies match the original within 0.1 mm`]);
  if (has(v.placed, v.placements)) out.push(["Parts in place", `${fmt(v.placed)} of ${fmt(v.placements)}`]);
  if (has(v.mapped, v.total)) out.push(["Editable history", `${fmt(v.mapped)} of ${fmt(v.total)} features`]);
  if (has(v.parts_with_history, v.parts_total)) out.push(["Parts with history", `${fmt(v.parts_with_history)} of ${fmt(v.parts_total)}`]);
  return out;
}
export function modelStatus(model) {
  const v = model?.variants?.main;
  if (!v) return "failing";
  const visibleWrong = has(v.bodies_visible_ok, v.bodies_visible) && v.bodies_visible_ok < v.bodies_visible;
  if (v.failed_features > 0 || v.bodies_total === 0 || visibleWrong) return "failing";
  if (!has(v.mapped, v.total) && !has(v.bodies_ok, v.bodies_total) && !has(v.placed, v.placements)) return "failing";
  if (has(v.mapped, v.total)) return v.mapped === v.total ? "full" : v.mapped > 0 ? "partial" : "geometry";
  return "geometry";
}

// The public demo's showcase list (dutchman-cad.github.io/demo/gallery.json): its thumbnails, lines and credits
// are reused as they are. Every field is checked; anything unexpected is dropped.
const DEMO = "https://dutchman-cad.github.io/demo/";
// Our own prose (title, what, stats) is American English; the demo's gallery.json is written elsewhere, so normalize
// those fields here. Never applied to credit, license or notice text, which quote other people.
export function american(t) {
  return String(t)
    .replace(/\b(colour|behaviour|licence|centre)(s|d|ed|ing)?\b/gi, (m, root, suffix = "") => {
      const base = { colour: "color", behaviour: "behavior", licence: "license", centre: "center" }[root.toLowerCase()];
      const out = base + (suffix.toLowerCase() === "d" && base === "center" ? "ed" : suffix.toLowerCase());
      return root[0] === root[0].toUpperCase() ? out[0].toUpperCase() + out.slice(1) : out;
    });
}
const str = (x, max) => typeof x === "string" && x.length > 0 && x.length <= max ? x : null;
const prose = (x, max) => { const v = str(x, max); return v === null ? null : american(v); };
const https = (x) => typeof x === "string" && /^https:\/\/[A-Za-z0-9.-]+\/[^\s"'<>]*$/.test(x) && x.length <= 300 ? x : null;
// The gallery's own rule: only an entry with a `card` has a share page at /demo/d/<id>/; every other entry opens in the viewer.
export const demoLink = (id, card) => (card && typeof card === "object" ? `${DEMO}d/${id}/` : `https://dutchmancad.xyz/demo/view.html?d=${id}`);
// Entries of the demo list kept off this showcase on purpose (our rule, 2026-11-23): the three simple FreeCAD cards (F03a, F04b,
// F21a). The demo's gallery.json lives in another repo and stays as it is; the showcase keeps Robot arm, Voron and RailCore
// until replacements are verified. Remove an id here to show it again.
export const HIDDEN_DEMO_IDS = new Set(["history-block", "counterbore-block", "raised-pad"]);
export function demoEntries(list) {
  if (!Array.isArray(list)) return [];
  return list.slice(0, 50).flatMap((e) => {
    if (HIDDEN_DEMO_IDS.has(e?.id)) return [];
    const id = typeof e?.id === "string" && /^[a-z0-9-]{1,60}$/.test(e.id) ? e.id : null;
    const thumb = typeof e?.thumb === "string" && /^demo\/thumbs\/[a-z0-9-]{1,60}\.png$/.test(e.thumb) ? `https://dutchman-cad.github.io/${e.thumb}` : null;
    const title = prose(e?.title, 120);
    if (!id || !title) return [];
    const c = e.credit && typeof e.credit === "object" ? e.credit : {};
    return [{
      id, title, thumb, program: str(e.source_app, 40) ?? "Program not recorded", what: prose(e.what, 400),
      stats: (prose(e.stats, 300) ?? "").split(" · ").map((s) => s.trim()).filter(Boolean),
      credit: { author: str(c.author, 200), licence: str(c.licence, 60), licenceLink: https(c.licence_link), link: https(c.link) },
      notice: str(e.notice, 400), browser: str(e.design, 200) ? demoLink(id, e.card) : null, download: https(e.download?.url),
    }];
  });
}
export async function publicDemo() {
  try {
    const r = await fetch(`${DEMO}gallery.json`, { cf: { cacheTtl: 300 } });
    return r.ok ? demoEntries(await r.json()) : [];
  } catch {
    return [];
  }
}
// The demo's stats are its measured numbers; they decide the status word without guessing.
export function demoStatus(d) {
  const s = d.stats.join(" ").toLowerCase();
  const m = /([\d,]+) of ([\d,]+) features editable/.exec(s);
  if (m) return m[1] === m[2] ? "full" : "partial";
  if (/editable history steps/.test(s) && /verified/.test(s)) return "full";
  if (/parts placed|joints|parts\b/.test(s)) return "placed";
  return "pending";
}

// Fixture recipes are common across programs: one card per recipe, one picture, one line per program
// (volunteer rows that score.json publishes; the owner's own builds are never in score.json).
const rowWord = (status) => /✅|(?<!not |in)\bcomplete\b|(?<!not )\bfull\b/i.test(status) ? "full" : /partial/i.test(status) ? "partial" : /geometry/i.test(status) ? "geometry" : "failing";
// A build whose shape differs from the original counts as failing, whatever its status text says.
const effWord = (r) => r?.matches === false ? "failing" : rowWord(r?.status ?? "");
// Program names merge across versions: "SolidWorks 2021" and "SolidWorks 2026" are one program; "Solid Edge" stays apart.
export const programKey = (p) => String(p ?? "").trim().replace(/\s+/g, " ").replace(/\s+v?\d[\d.]*$/i, "");
const rank = { full: 3, partial: 2, geometry: 1, failing: 0 };
const APP = { solidworks: "SolidWorks", inventor: "Inventor", fusion: "Fusion", "solid-edge": "Solid Edge", solidedge: "Solid Edge", freecad: "FreeCAD", onshape: "Onshape", creo: "Creo", catia: "CATIA", nx: "NX", alibre: "Alibre Design" };
export function appName(row) {
  const m = /^([a-z-]+?)-(\d{4}(?:\.\d+)*)$/.exec(row.app ?? "");
  return m ? `${APP[m[1]] ?? row.program} ${m[2]}` : row.program;
}
// Every recipe in the booklet appears once (score.recipes), even with no result yet. The picture is our own render of
// the recipe (designs index "recipes"), else a public volunteer thumbnail. Programs the recipe lists but no result
// covers show as "no result yet".
export function recipeCards(score = {}, designs = {}) {
  const meta = new Map((Array.isArray(score.recipes) ? score.recipes : []).filter((r) => r && typeof r === "object").map((r) => [r.id, r]));
  const groups = new Map();
  // Public rows carry a picture; private volunteer results (score.private_results) are numbers only.
  const privateRows = (Array.isArray(score.private_results) ? score.private_results : [])
    .map((r) => ({ recipe: r?.recipe, program: r?.program, app: r?.app, status: r?.status, rebuilt: r?.rebuilt, total: r?.total, matches: r?.matches, wrong_bodies: r?.wrong_bodies, private: true }));
  for (const row0 of [...(Array.isArray(score.rows) ? score.rows : []), ...privateRows]) {
    const row = row0 && typeof row0 === "object" ? { ...row0, program: typeof row0.program === "string" ? programKey(row0.program) : row0.program } : null;
    if (!row || typeof row.recipe !== "string" || !/^[A-Za-z0-9]{1,12}$/.test(row.recipe) || typeof row.program !== "string" || typeof row.status !== "string") continue;
    if (!groups.has(row.recipe)) groups.set(row.recipe, []);
    groups.get(row.recipe).push(row);
  }
  for (const id of meta.keys()) if (typeof id === "string" && /^[A-Za-z0-9]{1,12}$/.test(id) && !groups.has(id)) groups.set(id, []);
  const ours = designs?.projects?.recipes?.models;
  const thumbs = new Set((Array.isArray(score.recipe_thumbs) ? score.recipe_thumbs : []).filter((id) => typeof id === "string" && /^[A-Za-z0-9]{1,12}$/.test(id)));
  return [...groups].sort((a, b) => a[0].localeCompare(b[0], "en", { numeric: true })).map(([recipe, rows]) => {
    // One line per program: the best result among that program's builds (versions), never one line per build.
    const byProgram = new Map();
    for (const r of rows) byProgram.set(r.program, [...(byProgram.get(r.program) ?? []), r]);
    const fraction = (r) => Number.isInteger(r.total) && r.total > 0 && Number.isInteger(r.rebuilt) ? r.rebuilt / r.total : 0;
    const lines = [...byProgram].map(([program, group]) => {
      const r = [...group].sort((a, b) => rank[effWord(b)] - rank[effWord(a)] || Number(b.matches === true) - Number(a.matches === true) || fraction(b) - fraction(a))[0];
      const word = effWord(r);
      const parts = [STATUS_WORDS[word]];
      if (Number.isInteger(r.total) && r.total > 0 && Number.isInteger(r.rebuilt)) parts.push(`${r.rebuilt} of ${r.total} features editable`);
      if (r.matches === true) parts.push("shape matches");
      else if (r.matches === false) parts.push(`shape differs${Number.isInteger(r.wrong_bodies) && r.wrong_bodies > 0 ? ` (${r.wrong_bodies} ${r.wrong_bodies === 1 ? "body" : "bodies"})` : ""}`);
      return { word, program, text: `${appName(r)}: ${parts.join(", ")}${group.length > 1 ? ` (best of ${group.length} builds)` : ""}` };
    }).sort((a, b) => a.text.localeCompare(b.text));
    const listed = Array.isArray(meta.get(recipe)?.programs) ? meta.get(recipe).programs.filter((p) => typeof p === "string").map(programKey) : [];
    for (const p of listed) if (!rows.some((r) => r.program === p)) lines.push({ word: "none", program: p, text: `${p}: no result yet` });
    const best = rows.map(effWord).sort((a, b) => rank[b] - rank[a])[0] ?? "pending";
    const pub = rows.filter((r) => !r.private);
    const own = ours && Object.prototype.hasOwnProperty.call(ours, recipe) && ours[recipe]?.sc === `${recipe}.png` ? `/scoreboard/designs/recipes/${ours[recipe].sc}` : null;
    // Our own render the publisher lists in score.recipe_thumbs (same file the scoreboard shows), then a public
    // volunteer thumbnail, then our reference drawing of the recipe (a fixed public path built from the id).
    const thumbed = thumbs.has(recipe) ? `/scoreboard/designs/recipes/${recipe}.png` : null;
    const drawn = meta.get(recipe)?.drawing === `https://fixtures.dutchmancad.xyz/drawings/${recipe}.png` ? meta.get(recipe).drawing : null;
    const picture = own ?? thumbed ?? pub.map((r) => renderPath(r.thumb)).find(Boolean) ?? pub.map((r) => renderPath(r.render)).find(Boolean) ?? drawn;
    const name = typeof meta.get(recipe)?.name === "string" ? meta.get(recipe).name.slice(0, 200) : null;
    return { fixture: true, recipe, title: `Recipe ${recipe}`, what: name, family: typeof meta.get(recipe)?.family === "string" ? meta.get(recipe).family : recipe.replace(/[a-z]+$/, ""), rows, lines, programs: [...new Set([...rows.map((r) => r.program), ...listed])],
      program: "Fixture recipe", status: best, picture,
      full: pub.map((r) => renderPath(r.render)).find(Boolean) ?? picture,
      url: null, checkedAt: score.generated_at, dutchman: score.dutchman };
  });
}
// Licence credit per project model, with the model's own name.
export function projectCredit(key, modelName) {
  if (key === "railcore") return { text: `RailCore® II ${modelName} by J. Steve White and Tony Akens (RailCore Labs), CC BY-SA 4.0`, link: "https://github.com/railcore/parts", linkText: "github.com/railcore/parts" };
  if (key === "voron") return { text: `Voron ${modelName} by Voron Design, GPL-3.0. Not affiliated with Voron Design.`, link: "https://github.com/VoronDesign", linkText: "github.com/VoronDesign" };
  return null;
}
export { proxy };
