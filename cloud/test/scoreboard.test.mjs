import { test } from "node:test";
import assert from "node:assert/strict";
import worker from "../src/worker.js";

test("scoreboard on both public hosts uses the portal proxy without redirect or auth", async (t) => {
  const calls = [];
  t.mock.method(globalThis, "fetch", async (url, init) => {
    calls.push({ url, init });
    return new Response(init.method === "HEAD" ? null : "scoreboard", {
      headers: { "Content-Type": "text/html; charset=utf-8", "Cache-Control": "public, max-age=300" },
    });
  });
  for (const host of ["progress.dutchmancad.xyz", "fixtures.dutchmancad.xyz"]) {
    for (const path of ["/scoreboard", "/scoreboard/", "/scoreboard/assets/chart.png?version=2"]) {
      for (const method of ["GET", "HEAD"]) {
        // No DB or credentials: these routes must bypass the tracker entirely.
        const response = await worker.fetch(new Request(`https://${host}${path}`, { method }), {});
        assert.equal(response.status, 200);
        assert.equal(response.headers.get("Cache-Control"), "public, max-age=300");
        assert.equal(response.headers.get("Location"), null);
        assert.equal(await response.text(), method === "HEAD" ? "" : "scoreboard");
        const { url, init } = calls.at(-1);
        assert.equal(url, `https://fixtures.tailb5574c.ts.net${path}`);
        assert.equal(init.method, method);
        assert.equal(init.redirect, "manual");
        assert.equal(init.headers.get("X-Forwarded-Host"), host);
        assert.equal(init.headers.get("X-Forwarded-Proto"), "https");
        assert.equal(init.headers.get("Authorization"), null);
      }
    }
  }
});

test("scoreboard preserves an unpublished origin's 404 and keeps adjacent routes unchanged", async (t) => {
  t.mock.method(globalThis, "fetch", async () => new Response("Not found", { status: 404 }));
  assert.equal((await worker.fetch(new Request("https://progress.dutchmancad.xyz/scoreboard"), {})).status, 404);
  for (const path of ["/scoreboard-other", "/booklet.pdf"]) {
    const response = await worker.fetch(new Request(`https://progress.dutchmancad.xyz${path}`), {});
    assert.equal(response.status, 301);
    assert.equal(response.headers.get("Location"), `https://fixtures.dutchmancad.xyz${path}`);
  }
});
