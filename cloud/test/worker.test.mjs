import { test } from "node:test";
import assert from "node:assert/strict";
import worker from "../src/worker.js";
import { database } from "../test-support/d1.mjs";
import { pair, project, registration } from "../test-support/fixtures.mjs";
import { setOrigin } from "../worker.js";
setOrigin({ PORTAL_ORIGIN: "https://origin.example" });
function setup(t) {
  const DB = database();
  t.after(() => DB.close());
  const env = { DB, PUSH_SECRET: "push", READ_SECRET: "read" };
  return {
    DB,
    call: (path, method = "GET", value, secret = "read") =>
      worker.fetch(
        new Request((path.startsWith("/s/") ? "https://progress.dutchmancad.xyz" : "https://fixtures.dutchmancad.xyz") + path, {
          method,
          headers: secret ? { Authorization: `Bearer ${secret}` } : {},
          ...(value === undefined ? {} : { body: JSON.stringify(value) }),
        }),
        env,
      ),
  };
}
test("register idempotent; cards without snapshots and token format", async (t) => {
  const { call } = setup(t);
  const a = await (
    await call("/api/progress/register", "POST", registration)
  ).json();
  assert.match(a.token, /^[A-Za-z0-9_-]{43}$/);
  assert.equal(a.url, `https://progress.dutchmancad.xyz/s/${a.token}`);
  assert.deepEqual(
    await (await call("/api/progress/register", "POST", registration)).json(),
    a,
  );
  const cards = await (await call("/api/progress/cards")).json();
  assert.equal(cards.cards.length, 1);
  assert.equal(cards.cards[0].has_step, true);
  assert.deepEqual(cards.cards[0].steps, { received: true });
  assert.equal(
    (
      await call("/api/progress/register", "POST", {
        ...registration,
        has_step: false,
      })
    ).status,
    409,
  );
});
test("snapshot auth, field errors, has_step conflict, duplicate history and events ack", async (t) => {
  const { call, DB } = setup(t);
  await call("/api/progress/register", "POST", registration);
  const value = { kind: "pair", pair: 297, snapshot: pair() };
  for (const secret of [null, "wrong", "read"])
    assert.equal(
      (await call("/api/progress/snapshot", "POST", value, secret)).status,
      401,
    );
  const bad = structuredClone(value);
  bad.snapshot.steps.history.total = "197";
  const invalid = await call("/api/progress/snapshot", "POST", bad, "push");
  assert.equal(invalid.status, 400);
  assert.match((await invalid.json()).error, /history.total/);
  const conflict = structuredClone(value);
  conflict.snapshot.steps.step_match.has_step = false;
  assert.equal(
    (await call("/api/progress/snapshot", "POST", conflict, "push")).status,
    409,
  );
  for (let i = 0; i < 2; i++)
    assert.equal(
      (await call("/api/progress/snapshot", "POST", value, "push")).status,
      204,
    );
  assert.equal(
    (await DB.prepare("SELECT count(*) AS n FROM snapshots").first()).n,
    1,
  );
  let result = await (await call("/api/progress/cards")).json();
  assert.match(result.cards[0].now, /^Now:/);
  assert.equal(result.cards[0].latest_change, null);
  assert.deepEqual(
    result.events.map((e) => e.milestone),
    ["history25"],
  );
  assert.deepEqual(result.events[0].text_numbers, {
    rebuilt: 70,
    total: 197,
    model: null,
  });
  assert.equal(
    (
      await call("/api/progress/ack", "POST", {
        events: result.events.map((e) => e.id),
      })
    ).status,
    204,
  );
  assert.deepEqual(
    (await (await call("/api/progress/cards")).json()).events,
    [],
  );
  value.snapshot.steps.history.rebuilt = 100;
  value.snapshot.features.push({ ...value.snapshot.features[0], ordinal: 2 });
  await call("/api/progress/snapshot", "POST", value, "push");
  result = await (await call("/api/progress/cards")).json();
  assert.match(result.cards[0].latest_change, /1 more/);
  // A third snapshot: the card compares only the newest two, so it says "2 more", not "3 more".
  const third = structuredClone(value);
  third.snapshot.steps.history.rebuilt = 110;
  third.snapshot.features.push(
    { ...third.snapshot.features[0], ordinal: 3 },
    { ...third.snapshot.features[0], ordinal: 4 },
  );
  await call("/api/progress/snapshot", "POST", third, "push");
  const after = await (await call("/api/progress/cards")).json();
  assert.match(after.cards[0].latest_change, /2 more/);
  assert.equal(after.cards[0].steps.history[0], 110);
  assert.deepEqual(
    result.events.map((e) => e.milestone),
    ["history50"],
  );
});
test("project cards, crossings and loss-link replacement", async (t) => {
  const { call } = setup(t);
  await call("/api/progress/register", "POST", {
    kind: "project",
    slug: "railcore",
    title: "RailCore",
    discord_user_id: "123",
  });
  for (const n of [74, 75])
    assert.equal(
      (
        await call(
          "/api/progress/snapshot",
          "POST",
          { kind: "project", slug: "railcore", snapshot: project(n) },
          "push",
        )
      ).status,
      204,
    );
  const result = await (await call("/api/progress/cards")).json();
  assert.equal(result.projects[0].models[0].mapped, 75);
  assert.deepEqual(
    result.events.map((e) => e.milestone),
    ["history50", "history75"],
  );
  assert.equal(result.events[1].text_numbers.model, "Synthetic");
  assert.equal(
    (
      await call(
        "/api/progress/loss-links",
        "PUT",
        { x: { title: "Issue", url: "https://github.com/a/b/issues/1" } },
        "push",
      )
    ).status,
    204,
  );
  assert.equal(
    (await call("/api/progress/loss-links", "PUT", {}, "push")).status,
    204,
  );
});
test("private page privacy; bad tokens match unknown-path 404; original proxy forwarding", async (t) => {
  const original = globalThis.fetch;
  t.after(() => (globalThis.fetch = original));
  const calls = [];
  globalThis.fetch = async (url, init) => {
    calls.push({ url, init });
    return url.endsWith("/booklet.pdf?download=1")
      ? new Response("pdf", {
          headers: {
            Location: "https://origin.example/next",
            "X-Origin": "kept",
          },
        })
      : new Response("Not found", {
          status: 404,
          headers: { "Content-Type": "text/plain" },
        });
  };
  const { call } = setup(t);
  const reg = await (
    await call("/api/progress/register", "POST", registration)
  ).json();
  const page = await call("/s/" + reg.token);
  assert.equal(page.status, 200);
  for (const [k, v] of Object.entries({
    "X-Robots-Tag": "noindex, nofollow",
    "Cache-Control": "private, no-store",
    "Referrer-Policy": "no-referrer",
  }))
    assert.equal(page.headers.get(k), v);
  const unknown = await call("/unknown");
  const headers = [...unknown.headers],
    text = await unknown.text();
  for (const bad of ["bad", "z".repeat(43), "%FF", "foo/bar"]) {
    const r = await call("/s/" + bad);
    assert.equal(r.status, 404);
    // Cards issued by the home portal keep working: the origin sees the original path.
    assert.equal(
      calls.at(-1).url,
      "https://origin.example/s/" + new URL("https://x/s/" + bad).pathname.slice(3),
    );
    assert.deepEqual([...r.headers], headers);
    assert.equal(await r.text(), text);
  }
  const pdf = await worker.fetch(
    new Request("https://fixtures.dutchmancad.xyz/booklet.pdf?download=1", {
      headers: { "X-Test": "original" },
    }),
    {},
  );
  assert.equal(await pdf.text(), "pdf");
  assert.equal(
    pdf.headers.get("Location"),
    "https://fixtures.dutchmancad.xyz/next",
  );
  assert.equal(pdf.headers.get("X-Origin"), "kept");
  const last = calls.at(-1);
  assert.equal(
    last.url,
    "https://origin.example/booklet.pdf?download=1",
  );
  assert.equal(last.init.headers.get("X-Test"), "original");
  assert.equal(
    last.init.headers.get("X-Forwarded-Host"),
    "fixtures.dutchmancad.xyz",
  );
  assert.equal(last.init.headers.get("X-Forwarded-Proto"), "https");
  assert.equal(last.init.redirect, "manual");
});

test("canonical duplicate snapshots, independent viewer tokens, and project private page", async (t) => {
  const { call, DB } = setup(t);
  const registrations = [];
  for (const discord_user_id of ["123", "456"]) {
    registrations.push(
      await (
        await call("/api/progress/register", "POST", {
          kind: "project",
          slug: "railcore",
          title: "RailCore",
          discord_user_id,
        })
      ).json(),
    );
  }
  assert.notEqual(registrations[0].token, registrations[1].token);
  const s = project();
  await call(
    "/api/progress/snapshot",
    "POST",
    { kind: "project", slug: "railcore", snapshot: s },
    "push",
  );
  const reordered = Object.fromEntries(Object.entries(s).reverse());
  await call(
    "/api/progress/snapshot",
    "POST",
    { kind: "project", slug: "railcore", snapshot: reordered },
    "push",
  );
  assert.equal(
    (await DB.prepare("SELECT count(*) AS n FROM snapshots").first()).n,
    1,
  );
  const events = (await (await call("/api/progress/cards")).json()).events;
  assert.deepEqual(events.map((e) => e.discord_user_id).sort(), ["123", "456"]);
  const page = await call("/s/" + registrations[0].token);
  assert.equal(page.status, 200);
  assert.match(await page.text(), /<section><h2>Synthetic<\/h2>/);
});

test("cards and events exclude assumed positions until all placements are confirmed", async (t) => {
  const { call } = setup(t);
  const reg = await (
    await call("/api/progress/register", "POST", registration)
  ).json();
  const s = pair();
  s.steps.placements = { placed: 29, total: 29, assumed: 21 };
  assert.equal(
    (
      await call(
        "/api/progress/snapshot",
        "POST",
        { kind: "pair", pair: 297, snapshot: s },
        "push",
      )
    ).status,
    204,
  );
  let result = await (await call("/api/progress/cards")).json();
  assert.deepEqual(result.cards[0].steps.placements, {
    confirmed: 8,
    assumed: 21,
    total: 29,
  });
  assert.ok(!result.cards[0].milestones.includes("placed"));
  assert.ok(!result.events.some((e) => e.milestone === "placed"));
  const page = await call("/s/" + reg.token);
  assert.match(
    await page.text(),
    /🟡 8 of 29 parts confirmed in place, 21 assumed/,
  );
  s.steps.placements.assumed = 0;
  await call(
    "/api/progress/snapshot",
    "POST",
    { kind: "pair", pair: 297, snapshot: s },
    "push",
  );
  result = await (await call("/api/progress/cards")).json();
  assert.deepEqual(result.cards[0].steps.placements, {
    confirmed: 29,
    assumed: 0,
    total: 29,
  });
  assert.equal(result.events.filter((e) => e.milestone === "placed").length, 1);
});
test("old and wrong-host links move permanently; API calls are served on every host", async () => {
  const env = {};
  const go = async (url, method = "GET") => {
    const r = await worker.fetch(new Request(url, { method }), env);
    return [r.status, r.headers.get("Location")];
  };
  const t = "A".repeat(43);
  assert.deepEqual(await go(`https://portal.dutchmancad.xyz/s/${t}?x=1`), [301, `https://progress.dutchmancad.xyz/s/${t}?x=1`]);
  assert.deepEqual(await go(`https://portal.dutchmancad.xyz/v/tok`), [301, "https://fixtures.dutchmancad.xyz/v/tok"]);
  assert.deepEqual(await go(`https://portal.dutchmancad.xyz/drawings/F01a.pdf`), [301, "https://fixtures.dutchmancad.xyz/drawings/F01a.pdf"]);
  assert.deepEqual(await go(`https://fixtures.dutchmancad.xyz/s/${t}`), [301, `https://progress.dutchmancad.xyz/s/${t}`]);
  assert.deepEqual(await go(`https://progress.dutchmancad.xyz/me`), [301, "https://fixtures.dutchmancad.xyz/me"]);
  const api = await worker.fetch(new Request("https://portal.dutchmancad.xyz/api/progress/cards"), env);
  assert.equal(api.status, 401);
});
test("every host answers the favicon files itself and the progress pages link them", async (t) => {
  const { DB } = setup(t);
  const env = { DB, PUSH_SECRET: "push", READ_SECRET: "read" };
  const want = { "/favicon.ico": "image/x-icon", "/favicon.svg": "image/svg+xml", "/favicon-32.png": "image/png", "/apple-touch-icon.png": "image/png" };
  for (const host of ["progress", "fixtures", "portal"]) {
    for (const [path, type] of Object.entries(want)) {
      const r = await worker.fetch(new Request(`https://${host}.dutchmancad.xyz${path}`), env);
      assert.equal(r.status, 200, `${host}${path}`);
      assert.equal(r.headers.get("content-type"), type);
      assert.ok((await r.arrayBuffer()).byteLength > 100);
    }
  }
  const ico = new Uint8Array(await (await worker.fetch(new Request("https://progress.dutchmancad.xyz/favicon.ico"), env)).arrayBuffer());
  assert.deepEqual([...ico.slice(0, 4)], [0, 0, 1, 0]);
  for (const path of ["/", "/gallery", "/fixtures"]) {
    const html = await (await worker.fetch(new Request(`https://progress.dutchmancad.xyz${path}`), env)).text();
    assert.match(html, /<link rel="icon" href="\/favicon\.ico"/, path);
    assert.match(html, /<link rel="apple-touch-icon" href="\/apple-touch-icon\.png">/, path);
  }
});
