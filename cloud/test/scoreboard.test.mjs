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

// Pictures from the publisher's /scoreboard/designs/index.json: original next to the SolidCraft result.
import { designPictures } from '../src/scoreboard.js';
import { renderGallery, renderPublic as publicPage, renderDetail as detailPage, galleryCards as cardsOf } from '../src/render.js';
import { project as projectSnapshot } from '../test-support/fixtures.mjs';
const designIndex = {
  projects: { railcore: { credit: 'RailCore® II 300ZL by J. Steve White and Tony Akens (RailCore Labs), CC BY-SA 4.0, github.com/railcore/parts', credit_url: 'https://github.com/railcore/parts',
    models: { Synthetic: { sc: 'railcore/Synthetic.png', original: 'railcore/Synthetic.original.png' } } } },
  pairs: { p1: { sc: 'pairs/p1.png', original: 'pairs/p1.original.png' }, p2: { sc: 'pairs/p2.png' } },
};
test('design pictures: safe paths only, pair pictures only when sharing is on', () => {
  const m = { name: 'Synthetic' };
  const rc = designPictures(designIndex, { kind: 'project', key: 'railcore' }, m);
  assert.equal(rc.sc, '/scoreboard/designs/railcore/Synthetic.png');
  assert.equal(rc.original, '/scoreboard/designs/railcore/Synthetic.original.png');
  assert.match(rc.credit, /CC BY-SA 4\.0/);
  assert.equal(designPictures(designIndex, { kind: 'pair', key: 'p1', public: 0 }).sc, null);
  assert.equal(designPictures(designIndex, { kind: 'pair', key: 'p1', public: 1 }).sc, '/scoreboard/designs/pairs/p1.png');
  for (const bad of ['../x.png', 'a/../b.png', '/etc/x.png', 'x.svg', 'a/b/c.png', 'javascript:x.png"']) {
    assert.equal(designPictures({ projects: { railcore: { models: { Synthetic: { sc: bad } } } } }, { kind: 'project', key: 'railcore' }, m).sc, null, bad);
  }
  assert.equal(designPictures({ projects: { railcore: { credit_url: 'https://evil.example/x' } } }, { kind: 'project', key: 'railcore' }, m).creditUrl, null);
  assert.equal(designPictures({}, { kind: 'project', key: '__proto__' }, { name: 'constructor' }).sc, null);
});
test('cards, detail and gallery show the picture pair and the licence credit; private pairs never appear', () => {
  const cards = [
    { reg: { kind: 'project', key: 'railcore', title: 'RailCore' }, history: [projectSnapshot()] },
    { reg: { kind: 'pair', key: 'p2', public: 0, public_title: 'Hidden one' }, history: [] },
  ];
  const front = publicPage(cards, '', { rows: [] }, designIndex);
  assert.match(front, /Synthetic\.original\.png/);
  assert.match(front, /SolidCraft \(Dutchman\)/);
  assert.match(front, /href="https:\/\/github\.com\/railcore\/parts">github\.com\/railcore\/parts<\/a>/);
  assert.doesNotMatch(front, /Hidden one|p2\.png/);
  const [card] = cardsOf(cards, designIndex);
  const detail = detailPage(card, {});
  assert.match(detail, /picture pair big/);
  assert.match(detail, /RailCore Labs/);
  const gallery = renderGallery(cards, '', { rows: [{ recipe: 'A01a', program: 'Fusion', status: 'partial', rebuilt: 1, total: 2, thumb: 'img/thumb/a.png' }] }, designIndex);
  assert.match(gallery, /<a href="#g1" class="thumb"><img src="\/scoreboard\/designs\/railcore\/Synthetic\.original\.png"/);
  assert.match(gallery, /<div class="lightbox" id="g2"/);
  assert.match(gallery, /img\/thumb\/a\.png/);
  assert.match(gallery, /loading="lazy"/);
  assert.doesNotMatch(gallery, /Hidden one|p2\.png/);
  assert.match(renderGallery(cards, 'Inventor', { rows: [] }, designIndex), /No pictures from Inventor yet/);
  assert.match(gallery, /aria-current="page">Gallery/);
});
test('gallery enlarges a fixture to its full render, not the thumbnail', () => {
  const g = renderGallery([], '', { rows: [{ recipe: 'A01a', program: 'Fusion', status: 'partial', rebuilt: 1, total: 2, thumb: 'img/thumb/a.png', render: 'img/a.png' }] }, {});
  assert.match(g, /class="thumb"><img src="\/scoreboard\/img\/thumb\/a\.png"/);
  assert.match(g, /class="lightbox"[^]*<img src="\/scoreboard\/img\/a\.png"/);
});
