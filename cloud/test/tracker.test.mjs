import { test } from "node:test";
import assert from "node:assert/strict";
import worker from "../src/worker.js";
import { render, renderPublic } from "../src/render.js";
import { pair, project, registration } from "../test-support/fixtures.mjs";
import { tracker } from "../test-support/tracker.mjs";
function assertIntro(html) {
  assert.match(html, /This page shows Dutchman's conversion progress on designs people chose to share/);
  assert.match(html, /Every design is private unless its owner turns sharing on/);
  assert.match(html, /open your private progress page using the link on Dutchy's card or from \/progress in Discord, and turn on "Show on the public tracker"/);
}
async function setup(t) {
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
  assert.match(html, /No one has shared a design yet/);
  assert.match(html, /RailCore/);
  assert.match(html, /Placements: 8\/10/);
  assert.match(html, /Some parts still need editable history/);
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
  assert.match(html, /Editable history: 36%/);
  assertIntro(html);
  assert.match(html, /🔄 7 of 12 parts confirmed in place, 2 assumed, 3 not placed yet/);
  assert.match(html, /What's left: Split body/);
  assert.match(html, /⏳ shape not checked yet/);
  assert.match(html, /⏳ not in a released Dutchman yet/);
  assert.doesNotMatch(html, /not_checked/);
  assert.match(html, /Measured 18 Nov, 5:30 PM ET/);
  for (const secret of [owner.token, "synthetic-confidential-file", "synthetic-private-reference", "synthetic-private-viewer", "synthetic-private-feature", "Sample", "/s/"])
    assert.ok(!html.includes(secret));
  await settings({ public: "on", show_name: "on" });
  html = await (await fetch("/tracker")).text();
  assert.match(html, /Shared by &lt;Sample &amp; &quot;owner&quot;&gt;/);
  assert.doesNotMatch(html, /<Sample/);
  await settings({ public: "off" });
  html = await (await fetch("/")).text();
  assert.doesNotMatch(html, /Shared assembly|Shared by/);
  assert.match(html, /No one has shared a design yet/);
  assert.equal((await DB.prepare("SELECT public_since FROM registrations WHERE token=?").bind(owner.token).first()).public_since, null);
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
  assert.ok(html.indexOf("Shared assembly") < html.indexOf("RailCore"));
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
  assert.equal((html.match(/<h2>RailCore<\/h2>/g) ?? []).length, 1);
  assert.match(html, /<title>Dutchman progress<\/title>/);
  assert.match(html, /padding:20px 16px/);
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
  const reg = { ...registration, public_title: "Shared design" };
  const html = () => renderPublic([{ reg, history: [s] }]);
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
  assert.match(renderPublic([{ reg, history: [] }]), /⏳ editable history: not checked yet/);
});
test("each project model has a checklist and a labeled bar for every counted line", () => {
  const s = project();
  Object.assign(s.models[0].variants.main, {
    bodies_ok: 9, bodies_total: 10, placed: 8, placements: 10,
    parts_with_history: 2, parts_total: 10,
  });
  const second = structuredClone(s.models[0]);
  second.name = "Second <model>";
  Object.assign(second.variants.main, { mapped: 100, bodies_ok: 10, placed: 0 });
  s.models.push(second);
  const html = renderPublic([{ reg: { kind: "project", title: "RailCore" }, history: [s] }]);
  const sections = [...html.matchAll(/<section>(.*?)<\/section>/g)].map((match) => match[1]);
  assert.equal(sections.length, 2);
  assert.match(sections[0], /<h3>Synthetic<\/h3><ol>/);
  assert.match(sections[1], /<h3>Second &lt;model&gt;<\/h3><ol>/);
  for (const section of sections) {
    assert.equal((section.match(/<progress /g) ?? []).length, 4);
    for (const name of ["Editable history", "Bodies within 0.1 mm", "Placements", "Parts with history"])
      assert.ok(section.includes(`aria-label="${name}"`));
    assert.equal((section.match(/<li>[✅🔄🟡]+ /gu) ?? []).length, 4);
  }
  assert.match(sections[0], /🔄 Editable history: 74\/100/);
  assert.match(sections[1], /✅ Editable history: 100\/100/);
  assert.match(sections[1], /🟡 Placements: 0\/10/);
});
test("timestamps use Eastern time, including daylight saving, and preserve unparseable values", () => {
  const s = pair();
  const reg = { ...registration, public_title: "Shared design" };
  s.measured_at = "2026-07-18T21:30:00Z";
  assert.match(renderPublic([{ reg, history: [s] }]), /Measured 18 Jul, 5:30 PM ET/);
  s.measured_at = "unknown <time>";
  assert.match(renderPublic([{ reg, history: [s] }]), /Measured unknown &lt;time&gt;/);
  s.measured_at = "2026-11-18T22:30:00Z";
  const html = render(reg, [s], {});
  assert.match(html, /Received 17 Nov, 7:00 PM ET/);
  assert.match(html, /18 Nov, 5:30 PM ET:/);
  assert.doesNotMatch(html, /2026-11-18T/);
});
