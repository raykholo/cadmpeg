import { test } from "node:test";
import assert from "node:assert/strict";
import worker from "../src/worker.js";
import { render, renderDetail, galleryCards } from "../src/render.js";
import { renderHome } from "../src/pages.js";
import { modelStatus } from "../src/showcase.js";
import { galleryStatus } from "../src/progress.js";
import { pair, project, registration } from "../test-support/fixtures.mjs";
import { tracker } from "../test-support/tracker.mjs";
import { setOrigin } from "../worker.js";
setOrigin({ PORTAL_ORIGIN: "https://origin.example" });
function assertIntro(html) {
  assert.match(html, /This page shows Dutchman's conversion progress on designs people chose to share/);
  assert.match(html, /Every public design Dutchman converts, with its numbers/);
  assert.match(html, /Every design is private unless its owner turns sharing on/);
  assert.match(html, /open your private progress page using the link on Dutchy's card or from \/progress in Discord, and turn on "Show on the public tracker"/);
}
async function setup(t) {
  const originalFetch = globalThis.fetch;
  globalThis.fetch = async () => Response.json({ rows: [] });
  t.after(() => { globalThis.fetch = originalFetch; });
  const fixture = await tracker();
  t.after(() => fixture.DB.close());
  return fixture;
}
test("pairs start private, projects stay public, and the empty state explains sharing", async (t) => {
  const { DB, fetch, owner } = await setup(t);
  const row = await DB.prepare("SELECT * FROM registrations WHERE token=?").bind(owner.token).first();
  assert.equal(row.public, 0);
  assert.equal(row.show_name, 0);
  assert.equal(row.public_since, null);
  const response = await fetch("/");
  assert.equal(response.status, 200);
  assert.equal(response.headers.get("Cache-Control"), "no-store");
  const html = await response.text();
  assertIntro(html);
  assert.match(html, /Showcase models/);
  assert.match(html, /RailCore/);
  const detail = await (await fetch("/d/project/railcore/Synthetic")).text();
  assert.match(detail, /Parts in place: 8 of 10/);
  assert.match(detail, /Some parts still need editable history/);
  assert.doesNotMatch(html, /synthetic-private|synthetic-confidential|Shared assembly/);
  const page = await fetch(`/s/${owner.token}`);
  assert.equal(page.status, 200);
  assert.equal(page.headers.get("Cache-Control"), "private, no-store");
  const privateHTML = await page.text();
  assert.match(privateHTML, /synthetic-confidential-file/);
  assert.match(privateHTML, /<form method="POST"/);
  assert.match(privateHTML, /Show on the public tracker/);
  assert.match(privateHTML, /Show my name/);
  assert.doesNotMatch(privateHTML, / checked/);
  assert.match(privateHTML, /name="title" maxlength="60" value=""/);
});
test("sharing exposes the chosen title, progress, and an optional escaped name", async (t) => {
  const { DB, fetch, settings, owner } = await setup(t);
  const response = await settings({ public: "on", title: "Shared <assembly>" });
  assert.equal(response.status, 303);
  assert.equal(response.headers.get("Location"), `/s/${owner.token}`);
  assert.ok((await DB.prepare("SELECT public_since FROM registrations WHERE token=?").bind(owner.token).first()).public_since);
  let html = await (await fetch("/")).text();
  assert.match(html, /Shared &lt;assembly&gt;/);
  assert.match(html, /<span class="pill partial">Partial history<\/span>/);
  assert.match(html, /Editable history: 70 of 197 features/);
  assertIntro(html);
  html = await (await fetch("/d/pair/297")).text();
  assert.match(html, /🔄 7 of 12 parts confirmed in place, 2 assumed, 3 not placed yet/);
  assert.match(html, /What's left: Split body/);
  assert.match(html, /⏳ shape not checked yet/);
  assert.match(html, /⏳ not in a released Dutchman yet/);
  assert.doesNotMatch(html, /not_checked/);
  assert.match(html, /Checked <time[^>]+>18 Nov, 5:30 PM ET/);
  for (const secret of [owner.token, "synthetic-confidential-file", "synthetic-private-reference", "synthetic-private-viewer", "synthetic-private-feature", "Sample", "/s/"])
    assert.ok(!html.includes(secret));
  await settings({ public: "on", show_name: "on" });
  html = await (await fetch("/tracker")).text();
  assert.match(html, /Shared by &lt;Sample &amp; &quot;owner&quot;&gt;/);
  assert.doesNotMatch(html, /<Sample/);
  await settings({ public: "off" });
  html = await (await fetch("/")).text();
  assert.doesNotMatch(html, /Shared assembly|Shared by/);
  assert.match(html, /Showcase models/);
  assert.equal((await DB.prepare("SELECT public_since FROM registrations WHERE token=?").bind(owner.token).first()).public_since, null);
});
test("sharing accepts no-referrer same-origin forms and rejects cross-origin forms", async (t) => {
  const { settings } = await setup(t);
  for (const headers of [
    { Origin: "null", "Sec-Fetch-Site": "same-origin" },
    { Origin: "null", Referer: "https://progress.dutchmancad.xyz/s/example" },
  ]) {
    const response = await settings({ public: "on" }, headers);
    assert.equal(response.status, 303);
    assert.equal(response.headers.get("Referrer-Policy"), "no-referrer");
  }
  for (const headers of [
    { Origin: "null" },
    { Origin: "https://progress.dutchmancad.xyz", "Sec-Fetch-Site": "cross-site" },
    { Origin: "https://progress.dutchmancad.xyz", "Sec-Fetch-Site": "same-site" },
    { Origin: "https://example.invalid" },
  ]) {
    const response = await settings({ public: "on" }, headers);
    assert.equal(response.status, 403);
    assert.deepEqual(await response.json(), { error: "cross-origin form refused" });
  }
});
test("form origin, required title, lengths, and control characters are checked", async (t) => {
  const { settings, fetch } = await setup(t);
  for (const headers of [{ Origin: "https://example.invalid" }, {}, { Origin: "null" },
    { Origin: "https://progress.dutchmancad.xyz/path" },
    { Origin: "https://example.invalid", Referer: "https://progress.dutchmancad.xyz/" }])
    assert.equal((await settings({ public: "on" }, headers)).status, 403);
  for (const values of [{ title: "" }, { title: "x".repeat(61) }, { name: "x".repeat(41) }, { public: "yes" }])
    assert.equal((await settings({ public: "on", ...values })).status, 400);
  assert.equal((await settings({ public: "on", title: "x".repeat(60), name: "x".repeat(40) },
    { Referer: "https://progress.dutchmancad.xyz/s/example" })).status, 303);
  assert.equal((await settings({ public: "on", title: "Safe\u0000 title\n", show_name: "on", name: "Sample\u007f" })).status, 303);
  const html = await (await fetch("/")).text();
  assert.match(html, /Safe title/);
  assert.doesNotMatch(html, /[\x00\x7f]/);
});
test("cards share measurement sorting, projects are unique, and queries are batched", async (t) => {
  const { DB, fetch, api, settings, sample, sampleProject, env } = await setup(t);
  await settings({ public: "on" });
  await api("register", { kind: "project", slug: "railcore", title: "RailCore", discord_user_id: "synthetic-second-viewer" });
  let html = await (await fetch("/")).text();
  assert.match(html, /Shared assembly/);
  sampleProject.measured_at = "2026-11-19T00:00:00+00:00";
  await api("snapshot", { kind: "project", slug: "railcore", snapshot: sampleProject }, "push");
  sample.measured_at = "2026-11-18T20:00:00Z";
  await api("snapshot", { kind: "pair", pair: sample.submission, snapshot: sample }, "push");
  let queries = 0;
  const counted = { ...env, DB: { prepare(sql) { queries++; return DB.prepare(sql); } } };
  const response = await worker.fetch(new Request("https://progress.dutchmancad.xyz/"), counted);
  html = await response.text();
  assert.equal(queries, 2);
  assert.ok(html.indexOf("RailCore") < html.indexOf("Shared assembly"));
  assert.equal((html.match(/<h3><a href="\/d\/project\/railcore\/Synthetic">RailCore Synthetic<\/a><\/h3>/g) ?? []).length, 1);
  assert.match(html, /<title>Designs · Dutchman progress<\/title>/);
  assert.match(html, /grid-template-columns/);
  assert.match(html, /prefers-color-scheme:dark/);
  assert.equal(await (await fetch("/tracker")).text(), html);
});
test("portal root keeps its proxy behavior, and the legacy root still redirects", async (t) => {
  const { env } = await setup(t);
  const original = globalThis.fetch;
  t.after(() => { globalThis.fetch = original; });
  globalThis.fetch = async () => new Response(null, { status: 302, headers: { Location: "/welcome" } });
  const portal = await worker.fetch(new Request("https://fixtures.dutchmancad.xyz/"), env);
  assert.equal(portal.status, 302);
  assert.equal(portal.headers.get("Location"), "/welcome");
  const legacy = await worker.fetch(new Request("https://portal.dutchmancad.xyz/"), env);
  assert.equal(legacy.status, 301);
  assert.equal(legacy.headers.get("Location"), "https://fixtures.dutchmancad.xyz/");
});

test("pair checklists use Dutchy's shape, placement, and release wording", () => {
  const s = pair();
  s.steps.placements = { placed: 9, total: 12, assumed: 2 };
  const reg = { ...registration, key: "297", public: 1, public_title: "Shared design" };
  const html = () => renderDetail(galleryCards([{ reg, history: [s] }])[0]);
  for (const [status, text] of [
    ["verified", "✅ shape matches STEP"],
    ["partial", "🔄 shape: checked in part, no difference found yet"],
    ["mismatch", "🟡 shape: some parts differ from your STEP. We&#39;re on it."],
    ["not_checked", "⏳ shape not checked yet"],
  ]) {
    s.steps.step_match.status = status;
    assert.ok(html().includes(`<li>${text}</li>`));
  }
  s.dutchman.released = true;
  s.dutchman.version = '0.2.12 <&"test>';
  assert.match(html(), /✅ in Dutchman 0.2.12 &lt;&amp;&quot;test&gt;/);
  s.steps.placements = { placed: 12, total: 12, assumed: 2 };
  assert.match(html(), /🔄 10 of 12 parts confirmed in place, 2 assumed/);
  assert.doesNotMatch(html(), /not placed yet/);
  s.steps.placements.assumed = 0;
  assert.match(html(), /✅ every part placed/);
  s.steps.placements = { placed: 0, total: 1, assumed: 0 };
  assert.match(html(), /🟡 0 of 1 parts confirmed in place, 1 not placed yet/);
  s.steps.step_match.status = "mismatch";
  assert.match(html(), /🟡 shape differs from your STEP. We&#39;re on it./);
  s.steps.opens.ok = false;
  assert.match(html(), /🟡 opens: it doesn&#39;t convert yet. We&#39;re on it./);
  assert.match(html(), /🟡 shape check against your STEP: after it opens/);
  reg.has_step = false;
  assert.match(html(), /📎 shape check: send your STEP export to compare/);
  assert.match(renderDetail(galleryCards([{ reg, history: [] }])[0]), /⏳ editable history: not checked yet/);
});
test("each project model shows every measure it has in plain words, never 'not measured' when a number exists", () => {
  const s = project();
  Object.assign(s.models[0].variants.main, {
    bodies_ok: 9, bodies_total: 10, placed: 8, placements: 10,
    parts_with_history: 2, parts_total: 10,
  });
  const second = structuredClone(s.models[0]);
  second.name = "Second <model>";
  Object.assign(second.variants.main, { mapped: 100, bodies_ok: 10, placed: 0 });
  s.models.push(second);
  const html = galleryCards([{ reg: { kind: "project", key: "railcore", title: "RailCore" }, history: [s] }]).map((c) => renderDetail(c)).join("");
  const sections = [...html.matchAll(/<section><h3>(.*?)<\/section>/g)].map((match) => `<h3>${match[1]}`);
  assert.equal(sections.length, 2);
  assert.match(sections[0], /<h3>Synthetic<\/h3><ul>/);
  assert.match(sections[1], /<h3>Second &lt;model&gt;<\/h3><ul>/);
  assert.match(sections[0], /Shape: 9 of 10 bodies match the original within 0\.1 mm/);
  assert.match(sections[0], /Parts in place: 8 of 10/);
  assert.match(sections[0], /Editable history: 74 of 100 features/);
  assert.match(sections[0], /Parts with history: 2 of 10/);
  assert.match(sections[1], /Editable history: 100 of 100 features/);
  assert.match(sections[1], /Parts in place: 0 of 10/);
  assert.doesNotMatch(html, /not measured/);
});
test("timestamps use Eastern time, including daylight saving, and unparseable values are omitted", () => {
  const s = pair();
  const reg = { ...registration, key: "297", public: 1, public_title: "Shared design" };
  s.measured_at = "2026-07-18T21:30:00Z";
  assert.match(renderHome([{ reg, history: [s] }]), /Checked 18 Jul, 5:30 PM ET · Dutchman 0\.2\.11/);
  s.measured_at = "unknown <time>";
  const bad = renderHome([{ reg, history: [s] }]);
  assert.match(bad, /<p class="checked">Dutchman 0\.2\.11<\/p>/);
  assert.doesNotMatch(bad, /unknown|Invalid Date|Checked/);
  s.measured_at = "2026-11-18T22:30:00Z";
  const html = render(reg, [s], {});
  assert.match(html, /Received 17 Nov, 7:00 PM ET/);
  assert.match(html, /18 Nov, 5:30 PM ET:/);
  assert.doesNotMatch(html, /2026-11-18T/);
});

test("designs page counts each model once, filters without scripts, and includes only present programs", () => {
  const fusion = { reg: { kind: "project", key: "railcore", title: "RailCore" }, history: [project()] };
  const inventor = { reg: { kind: "pair", key: "1", public: 1, public_title: "Shared plate", file_name: "secret.ipt" }, history: [pair()] };
  const html = renderHome([fusion, fusion, inventor], "Inventor");
  assert.match(html, /<span class="pill partial">Partial history<\/span>[^<]*<span class="count">2<\/span>/);
  assert.match(html, /<span class="pill full">Full history<\/span> every feature came through as an editable feature\.<\/li>/);
  assert.equal((html.match(/<h3><a href="\/d\/project\/railcore\/Synthetic">/g) ?? []).length, 0);
  assert.equal((renderHome([fusion, fusion]).match(/<h3><a href="\/d\/project\/railcore\/Synthetic">/g) ?? []).length, 1);
  assert.match(html, /href="\/\?program=Fusion"/);
  assert.match(html, /href="\/\?program=Inventor" aria-current="page"/);
  assert.match(html, /Shared plate/);
  assert.doesNotMatch(html, /RailCore Synthetic|secret|program=FreeCAD|<script(?! id="hdr-js")/);
  assert.match(renderHome([fusion], "SolidWorks"), /None from SolidWorks yet/);
});
test("status rules use latest measured conversion, never treat zero of zero as full", () => {
  const s = pair();
  assert.equal(galleryStatus("pair", s).statusText, "Partial: 70 of 197 features");
  s.steps.history.rebuilt = 197;
  assert.equal(galleryStatus("pair", s).statusText, "Full history");
  s.steps.converts.mode = "geometry_only";
  assert.equal(galleryStatus("pair", s).statusText, "Geometry only");
  s.steps.converts.mode = "failed";
  assert.equal(galleryStatus("pair", s).statusText, "Failing");
  s.steps.converts.mode = "full_history"; s.steps.opens.ok = false;
  assert.equal(galleryStatus("pair", s).statusText, "Failing");
  s.steps.opens.ok = true; s.steps.history = { rebuilt: 0, total: 0, mapped: 0 };
  assert.equal(galleryStatus("pair", s).statusText, "Geometry only");
  assert.equal(galleryStatus("pair", null).statusText, "Not checked yet");
});
test("project status uses modelStatus: failing, full, partial or geometry, never 'not measured' when bodies exist", () => {
  const p = project(100), model = p.models[0], v = model.variants.main;
  const status = () => modelStatus(model);
  assert.equal(status(), "full");
  v.mapped = 50; assert.equal(status(), "partial");
  v.mapped = 0; assert.equal(status(), "geometry");
  v.failed_features = 1; assert.equal(status(), "failing");
  v.failed_features = 0; v.bodies_total = 0; assert.equal(status(), "failing");
  v.bodies_total = 10; v.bodies_ok = 10; v.bodies_visible = 10; v.bodies_visible_ok = 9; assert.equal(status(), "failing");
  v.bodies_visible_ok = 10; assert.equal(status(), "geometry");
  assert.equal(modelStatus({ variants: {} }), "failing");
  const html = renderHome([{ reg: { kind: "project", key: "railcore", title: "RailCore" }, history: [p] }]);
  assert.match(html, /<span class="pill geometry">Geometry only<\/span>/);
  assert.match(html, /Shape: 10 of 10 visible bodies match the original within 0\.1 mm/);
  assert.doesNotMatch(html, /not measured/);
});
test("public detail uses loss links and keeps pair feature details private; revocation covers every route", async (t) => {
  const { DB, fetch, settings, owner } = await setup(t);
  await DB.prepare("INSERT INTO loss_links(code,title,url) VALUES (?,?,?)").bind("split_body", "Splitting a body needs support", "https://github.com/dutchman-cad/dutchman/issues/1").run();
  for (const route of ["/d/pair/297", "/d/pair/unknown", "/d/project/railcore/Unknown"]) assert.equal((await fetch(route)).status, 404);
  await settings({ public: "on", show_name: "on" });
  let response = await fetch("/d/pair/297");
  assert.equal(response.status, 200);
  let html = await response.text();
  assert.match(html, /What converts/); assert.match(html, /What still needs work/);
  assert.match(html, /Splitting a body needs support/);
  assert.match(html, /https:\/\/github.com\/dutchman-cad\/dutchman\/issues\/1/);
  assert.match(html, /Shared by &lt;Sample/);
  for (const secret of [owner.token, "synthetic-private", "synthetic-confidential"]) assert.ok(!html.includes(secret));
  assert.equal((await fetch("/d/pair/297", { method: "HEAD" })).status, 200);
  await settings({ public: "off" });
  for (const route of ["/", "/tracker?program=Fusion", "/?program=Inventor", "/d/pair/297"]) {
    response = await fetch(route); html = await response.text();
    assert.doesNotMatch(html, /Shared assembly|Sample|synthetic-private|synthetic-confidential/);
    if (route.startsWith("/d/")) assert.equal(response.status, 404);
  }
});
test("RailCore model details preserve counts, notes, fixes, features and measurement build", () => {
  const s = project();
  s.models[0].variants.main.note = "Bodies are still being checked.";
  const c = galleryCards([{ reg: {kind: "project", key: "railcore", title: "RailCore"}, history: [s] }])[0];
  const html = renderDetail(c);
  for (const text of ["Bodies are still being checked.", "Editable history: 74 of 100 features", "50 of 100 features rebuild", "With open fixes: 80 of 100 features editable", "Feature 1", "Open fixes", "pull/690", "Dutchman build abc"]) assert.ok(html.includes(text), text);
  assert.match(html, /No linked fix yet/);
});

test("summary counts statuses in the key, pending separately, and latest snapshot wins", () => {
  const make = (key, s) => ({ reg: { kind: "pair", key, public: 1, public_title: `Public ${key}`, file_name: "hidden.f3d" }, history: s ? [pair(), s] : [] });
  const full = pair(); full.steps.history.rebuilt = full.steps.history.total; full.steps.converts.mode = "full_history";
  const geometry = pair(); geometry.steps.converts.mode = "geometry_only";
  const fail = pair(); fail.steps.converts.ok = false;
  const html = renderHome([make("1", full), make("2", geometry), make("3", fail), make("4", pair()), make("5", null)]);
  for (const [status, word] of [["full", "Full history"], ["partial", "Partial history"], ["geometry", "Geometry only"], ["failing", "Failing"]])
    assert.match(html, new RegExp(`<span class="pill ${status}">${word}</span>[^<]*<span class="count">1</span>`));
  assert.match(html, /<span class="pill pending">Not checked yet<\/span>/);
  assert.doesNotMatch(html, /hidden\.f3d/);
});
test("program tabs follow source formats and private input is excluded before filtering", () => {
  const formats = { Fusion: "f3z", Inventor: "ipt", SolidWorks: "sldprt", "Solid Edge": "par", FreeCAD: "FCStd", Onshape: "onshape-bundle" };
  const cards = Object.entries(formats).map(([program, ext], i) => ({ reg: { kind: "pair", key: String(i), public: 1, public_title: `Public ${program}`, file_name: `hidden.${ext}` }, history: [pair()] }));
  cards.push({ reg: { kind: "pair", key: "private", public: 0, public_title: "PRIVATE TITLE", show_name: 1, public_name: "PRIVATE NAME", file_name: "PRIVATE.f3z" }, history: [pair()] });
  for (const program of Object.keys(formats)) {
    const html = renderHome(cards, program);
    assert.match(html, new RegExp(`Public ${program}`));
    assert.match(html, new RegExp(`href="/\\?program=${encodeURIComponent(program).replace("%20", "%20")}" aria-current="page"`));
    for (const other of Object.keys(formats).filter((p) => p !== program)) assert.ok(!html.includes(`Public ${other}`));
    assert.ok(!html.includes("PRIVATE") && !html.includes("hidden."));
  }
  assert.ok(!renderHome(cards).includes("PRIVATE"));
});
test("a shared volunteer pair without a picture is a text-only card, never a 'Picture coming' promise", () => {
  const shared = { reg: { kind: "pair", key: "7", public: 1, public_title: "Shared clock", file_name: "hidden.f3d" }, history: [pair()] };
  const html = renderHome([shared]);
  assert.match(html, /<article class="card nopic">/);
  assert.match(html, /Shared clock/);
  assert.doesNotMatch(html, /Picture coming|class="pic none"/);
});
