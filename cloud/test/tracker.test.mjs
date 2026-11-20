import { test } from "node:test";
import assert from "node:assert/strict";
import worker from "../src/worker.js";
import { tracker } from "../test-support/tracker.mjs";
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
  assert.match(html, /Open your private progress page from Dutchy's card and turn on Show on the public tracker/);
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
  assert.match(html, /7 of 12 parts confirmed in place, 2 assumed/);
  assert.match(html, /What's left: Split body/);
  assert.match(html, /Shape check: not checked yet/);
  assert.doesNotMatch(html, /not_checked/);
  assert.match(html, /Measured 2026-11-18 22:30 UTC/);
  for (const secret of [owner.token, "synthetic-confidential-file", "synthetic-private-reference", "synthetic-private-viewer", "synthetic-private-feature", "Sample", "/s/"])
    assert.ok(!html.includes(secret));
  await settings({ public: "on", show_name: "on" });
  html = await (await fetch("/tracker")).text();
  assert.match(html, /Shared by &lt;Sample &amp; &quot;owner&quot;&gt;/);
  assert.doesNotMatch(html, /<Sample/);
  await settings({ public: "off" });
  html = await (await fetch("/")).text();
  assert.doesNotMatch(html, /Shared assembly|Shared by/);
  assert.match(html, /No shared pair cards yet/);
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
  const portal = await worker.fetch(new Request("https://portal.dutchmancad.xyz/"), env);
  assert.equal(portal.status, 302);
  assert.equal(portal.headers.get("Location"), "/welcome");
  const legacy = await worker.fetch(new Request("https://fixtures.dutchmancad.xyz/"), env);
  assert.equal(legacy.status, 301);
  assert.equal(legacy.headers.get("Location"), "https://portal.dutchmancad.xyz/");
});
