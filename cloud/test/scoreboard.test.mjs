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
        assert.equal(url, `https://origin.example${path}`);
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
import { renderDetail as detailPage, galleryCards as cardsOf } from '../src/render.js';
import { renderHome, renderShowcase, renderFixtures, showcaseItems } from '../src/pages.js';
import { demoEntries, demoLink, recipeCards } from '../src/showcase.js';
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
  const front = renderHome(cards, '', { rows: [] }, designIndex);
  assert.match(front, /<div class="pic"><img src="\/scoreboard\/designs\/railcore\/Synthetic\.png"/);
  assert.match(front, /RailCore® II Synthetic by J\. Steve White and Tony Akens \(RailCore Labs\), CC BY-SA 4\.0 · <a rel="noreferrer" href="https:\/\/github\.com\/railcore\/parts">github\.com\/railcore\/parts<\/a>/);
  assert.doesNotMatch(front, /Hidden one|p2\.png/);
  const [card] = cardsOf(cards, designIndex);
  const detail = detailPage(card, {});
  assert.match(detail, /picture pair big/);
  assert.match(detail, /RailCore Labs/);
  const gallery = renderShowcase(cards, '', designIndex);
  assert.match(gallery, /<figure><a href="#g1"><img src="\/scoreboard\/designs\/railcore\/Synthetic\.original\.png"/);
  assert.match(gallery, /<div class="lightbox" id="g2"/);
  assert.match(gallery, /Original \(Fusion&#39;s saved geometry\)<\/figcaption>/);
  assert.match(gallery, /Dutchman \(rebuilt from history\)<\/figcaption>/);
  assert.match(gallery, /loading="lazy"/);
  assert.doesNotMatch(gallery, /Hidden one|p2\.png/);
  assert.match(renderShowcase(cards, 'Inventor', designIndex), /No pictures from Inventor yet/);
  assert.match(gallery, /aria-current="page">Gallery/);
  assert.match(gallery, /href="\/gallery\?program=Fusion"/);
});
test('gallery lists only items with a picture, and a pair of pictures only when both exist', () => {
  const rail = { reg: { kind: 'project', key: 'railcore', title: 'RailCore' }, history: [projectSnapshot()] };
  const voron = { reg: { kind: 'project', key: 'voron', title: 'Voron' }, history: [projectSnapshot()] };
  const none = renderShowcase([voron], '', {});
  assert.match(none, /No pictures yet/);
  assert.doesNotMatch(none, /Voron Synthetic/);
  const onlySc = renderShowcase([rail, voron], '', { projects: { voron: { models: { Synthetic: { sc: 'voron/Synthetic.png' } } } } });
  assert.match(onlySc, /Voron Synthetic/);
  assert.doesNotMatch(onlySc, /RailCore Synthetic|class="shots two"|Original/);
  const onlyOriginal = renderShowcase([voron], '', { projects: { voron: { models: { Synthetic: { original: 'voron/Synthetic.original.png' } } } } });
  assert.match(onlyOriginal, /Original · SolidCraft picture coming/);
  assert.doesNotMatch(onlyOriginal, /class="shots two"/);
  assert.match(renderShowcase([rail], '', designIndex), /class="shots two"/);
});
test('fixture recipe cards use our own render, else a public thumbnail then render; the gallery never lists fixtures', () => {
  const rows = [{ recipe: 'A01a', program: 'Fusion', status: 'partial', rebuilt: 1, total: 2, thumb: 'img/thumb/a.png', render: 'img/a.png' }];
  let html = renderFixtures({ rows }, {});
  assert.match(html, /<div class="pic"><img src="\/scoreboard\/img\/thumb\/a\.png"/);
  assert.doesNotMatch(html, /src="\/scoreboard\/img\/a\.png"/);
  html = renderFixtures({ rows }, { projects: { recipes: { models: { A01a: { sc: 'A01a.png' } } } } });
  assert.match(html, /<div class="pic"><img src="\/scoreboard\/designs\/recipes\/A01a\.png"/);
  assert.doesNotMatch(renderShowcase([], '', {}), /A01a|img\/thumb/);
  assert.match(renderShowcase([], '', {}), /No pictures yet/);
});
test('only the title, View progress, Open in browser and Download are links on a card; no anchor wraps a picture', () => {
  const demo = demoEntries([{ id: 'sample', card: { title: 'C' }, title: 'Sample part', thumb: 'demo/thumbs/sample.png', design: 'sample.sc', source_app: 'Fusion', stats: 'Parts placed: 3', download: { url: 'https://example.com/sample.zip' }, credit: { author: 'A. Author', licence: 'CC0', link: 'https://example.com/a' } }]);
  const cards = [{ reg: { kind: 'project', key: 'railcore', title: 'RailCore' }, history: [projectSnapshot()] },
    { reg: { kind: 'pair', key: 'p1', public: 1, public_title: 'Shared plate', file_name: 'x.ipt' }, history: [] }];
  const pages = [renderHome(cards, '', { rows: [{ recipe: 'A01a', program: 'Fusion', status: 'full', thumb: 'img/thumb/a.png' }] }, designIndex, demo),
    renderFixtures({ rows: [{ recipe: 'A01a', program: 'Fusion', status: 'full', thumb: 'img/thumb/a.png' }] }, {})];
  for (const html of pages) {
    assert.doesNotMatch(html, /<a[ >](?:(?!<\/a>)[^])*<div class="pic"/);
    for (const [, card] of html.matchAll(/<article class="card">([^]*?)<\/article>/g)) {
      const texts = [...card.matchAll(/<a [^>]*>([^<]*)<\/a>/g)].map((m) => m[1]);
      for (const text of texts) assert.ok(/^(View progress|Open in browser|Download)/.test(text) || /^[a-z.]+\.[a-z/]+/.test(text) || /^(RailCore|Shared plate|Sample part)/.test(text), text);
    }
  }
  assert.match(pages[0], /<h3><a href="\/d\/project\/railcore\/Synthetic">RailCore Synthetic<\/a><\/h3>/);
  assert.match(pages[0], /<a href="\/d\/project\/railcore\/Synthetic">View progress →<\/a>/);
  assert.match(pages[0], /<a rel="noreferrer" href="https:\/\/dutchman-cad\.github\.io\/demo\/d\/sample\/">Open in browser ↗<\/a>/);
  assert.match(pages[0], /<a rel="noreferrer" href="https:\/\/example\.com\/sample\.zip">Download ↗<\/a>/);
  assert.match(pages[0], /<h3>Sample part<\/h3>/);
});
test('demoEntries drops bad entries and fields; the demo railcore entry merges into the RailCore 300ZL card', () => {
  const good = { id: 'railcore', card: { title: 'C' }, title: 'RailCore 300ZL', thumb: 'demo/thumbs/railcore.png', design: 'railcore.sc', source_app: 'Fusion', stats: 'a · b' };
  const list = demoEntries([good,
    { ...good, id: 'Bad ID' }, { ...good, id: 'x'.repeat(61) }, { ...good, id: 'no-title', title: '' }, null, 'text',
    { ...good, id: 'bad-thumb', thumb: 'http://evil.example/x.png' },
    { ...good, id: 'bad-thumb2', thumb: 'demo/thumbs/../x.png' },
    { ...good, id: 'bad-links', download: { url: 'javascript:alert(1)' }, credit: { author: 'A', link: 'http://insecure.example/' } }]);
  assert.deepEqual(list.map((d) => d.id), ['railcore', 'bad-thumb', 'bad-thumb2', 'bad-links']);
  assert.equal(list[0].thumb, 'https://dutchman-cad.github.io/demo/thumbs/railcore.png');
  assert.equal(list[0].browser, 'https://dutchman-cad.github.io/demo/d/railcore/');
  assert.equal(list[1].thumb, null); assert.equal(list[2].thumb, null);
  assert.equal(list[3].download, null); assert.equal(list[3].credit.link, null);
  assert.deepEqual(demoEntries('nope'), []);
  const snap = projectSnapshot(); snap.models[0].name = '300ZL';
  const cards = [{ reg: { kind: 'project', key: 'railcore', title: 'RailCore' }, history: [snap] }];
  const items = showcaseItems(cards, {}, list.slice(0, 1));
  assert.equal(items.length, 1);
  assert.equal(items[0].title, 'RailCore 300ZL');
  assert.equal(items[0].sc, list[0].thumb);
  assert.equal(items[0].browser, list[0].browser);
  const html = renderHome(cards, '', {}, {}, list.slice(0, 1));
  assert.equal((html.match(/<article class="card">/g) ?? []).length, 1);
  assert.match(html, /<div class="pic"><img src="https:\/\/dutchman-cad\.github\.io\/demo\/thumbs\/railcore\.png"/);
  assert.match(html, /href="https:\/\/dutchman-cad\.github\.io\/demo\/d\/railcore\/">Open in browser/);
});
test('recipeCards never leak extra keys of private results, and a listed recipe with no result still gets a card', () => {
  const score = { recipes: [{ id: 'C03a', name: 'Plain bracket', programs: ['Fusion', 'Inventor'] }], rows: [],
    private_results: [{ recipe: 'B02a', program: 'Fusion', app: 'fusion-2025.1', status: '✅', rebuilt: 3, total: 3, matches: true,
      file: 'secret-file.f3d', credit: 'SECRET CREDIT', render: 'img/secret.png', thumb: 'img/thumb/secret.png', name: 'SECRET NAME', fix: 'https://github.com/x/y' }] };
  const html = renderFixtures(score, {});
  assert.match(html, /<span class="pill full">Full history<\/span> Fusion 2025\.1: Full history, 3 of 3 features editable, shape matches/);
  assert.doesNotMatch(html, /secret|SECRET|github\.com\/x/i);
  const cards = recipeCards(score, {});
  assert.deepEqual(cards.map((c) => c.recipe), ['B02a', 'C03a']);
  assert.equal(cards[0].picture, null);
  assert.match(html, /<div class="pic none"><span>Picture coming<\/span><\/div>/);
  assert.match(html, /<h3>Recipe C03a<\/h3>/);
  assert.match(html, /<li><span class="pill none">–<\/span> Fusion: no result yet<\/li>/);
  assert.match(html, /<li><span class="pill none">–<\/span> Inventor: no result yet<\/li>/);
  assert.match(html, /Plain bracket/);
  assert.doesNotMatch(renderFixtures(score, {}, 'Inventor'), /Recipe C03a/);
  assert.match(renderFixtures(score, {}, 'Fusion'), /Recipe B02a/);
});
test('300ZL pair is labelled by source, a known difference links under the card, FSK models show the labelled 300ZL picture', async () => {
  const { renderShowcase, renderHome } = await import('../src/pages.js');
  const s = projectSnapshot(); s.models = [{ ...s.models[0], name: '300ZL' }, { ...structuredClone(s.models[0]), name: '300ZL FSK v55 (2023)' }];
  const idx = { projects: { railcore: { models: { '300ZL': { sc: 'railcore/300ZL.png', original: 'railcore/300ZL.original.png', known_difference: { title: 'dutchman#999 side panels move on rebuild', url: 'https://github.com/dutchman-cad/dutchman/issues/999' } } } } } };
  const cards = [{ reg: { kind: 'project', key: 'railcore', title: 'RailCore' }, history: [s] }];
  const g = renderShowcase(cards, '', idx, []);
  assert.match(g, /Original \(Fusion&#39;s saved geometry\)/);
  assert.match(g, /Dutchman \(rebuilt from history\)/);
  assert.match(g, /Known difference: <a rel="noreferrer" href="https:\/\/github\.com\/dutchman-cad\/dutchman\/issues\/999">/);
  assert.match(g, /Picture: RailCore 300ZL/);
  assert.equal((renderHome(cards, '', {}, idx, []).match(/railcore\/300ZL\.png/g) ?? []).length, 2);
  idx.projects.railcore.models['300ZL'].known_difference.url = 'https://evil.example/x';
  assert.doesNotMatch(renderShowcase(cards, '', idx, []), /Known difference/);
  delete idx.projects.railcore.models['300ZL'].known_difference;
  idx.projects.railcore.models['300ZL'].known_differences = [
    { title: 'dutchman#924 rebuilt parts land 8-30 mm away', url: 'https://github.com/dutchman-cad/dutchman/issues/924' },
    { title: 'dutchman#923 rebuilt parts written twice', url: 'https://github.com/dutchman-cad/dutchman/issues/923' },
    { title: 'bad', url: 'javascript:alert(1)' }];
  const two = renderShowcase(cards, '', idx, []);
  assert.match(two, /Known differences: <a[^>]+issues\/924">[^<]+<\/a> · <a[^>]+issues\/923">/);
  assert.doesNotMatch(two, /javascript:/);
});
test('round 2: RailCore models without a render show the labelled 300ZL picture, pairs span the gallery row, recipe pictures must be named for their recipe', async () => {
  const { renderShowcase, renderHome } = await import('../src/pages.js');
  const { recipeCards } = await import('../src/showcase.js');
  const s = projectSnapshot(); s.models = [{ ...s.models[0], name: '300ZL' }, { ...structuredClone(s.models[0]), name: 'ZL v1' }];
  const idx = { projects: { railcore: { models: { '300ZL': { sc: 'railcore/300ZL.png', original: 'railcore/300ZL.original.png' } } } } };
  const cards = [{ reg: { kind: 'project', key: 'railcore', title: 'RailCore' }, history: [s] }];
  const home = renderHome(cards, '', {}, idx, []);
  assert.doesNotMatch(home, /Picture coming/);
  assert.match(home, /Picture: RailCore 300ZL/);
  assert.match(renderShowcase(cards, '', idx, []), /class="card wide pairwide"/);
  const score = { recipes: [{ id: 'P01a', name: 'rectangle', programs: [] }, { id: 'P02a', name: 'ring', programs: [] }] };
  const designs = { projects: { recipes: { models: { P01a: { sc: 'P01a.png' }, P02a: { sc: 'P01a.png' } } } } };
  const [p1, p2] = recipeCards(score, designs);
  assert.equal(p1.picture, '/scoreboard/designs/recipes/P01a.png');
  assert.equal(p2.picture, null);
});

test('demo links follow the gallery rule: a card means /demo/d/<id>/, otherwise the viewer', () => {
  const base = { title: 'T', design: 'designs/x.sc', thumb: 'demo/thumbs/x.png' };
  const [withCard, plain] = demoEntries([{ ...base, id: 'railcore', card: { title: 'C' } }, { ...base, id: 'robot-arm' }]);
  assert.equal(withCard.browser, 'https://dutchman-cad.github.io/demo/d/railcore/');
  assert.equal(plain.browser, 'https://dutchmancad.xyz/demo/view.html?d=robot-arm');
  assert.equal(demoLink('a', null), 'https://dutchmancad.xyz/demo/view.html?d=a');
});

test('demoEntries keeps the three simple FreeCAD cards off the showcase', () => {
  const base = { title: 'T', thumb: 'demo/thumbs/x.png', design: 'x.sc', source_app: 'FreeCAD', stats: 'a' };
  const ids = demoEntries(['history-block', 'counterbore-block', 'raised-pad', 'robot-arm'].map((id) => ({ ...base, id }))).map((d) => d.id);
  assert.deepEqual(ids, ['robot-arm']);
});
test('progress spec: one line per program, our own render or drawing as the picture, American spelling', () => {
  const score = { recipes: [{ id: 'A01a', name: 'plate', programs: ['Fusion', 'Inventor'], drawing: 'https://fixtures.dutchmancad.xyz/drawings/A01a.png' },
    { id: 'A02a', name: 'ring', programs: [], drawing: 'https://fixtures.dutchmancad.xyz/drawings/A02a.png' },
    { id: 'A03a', name: 'bar', programs: [], drawing: 'https://evil.example/x.png' }, { id: 'A04a', name: 'pin', programs: [] }],
    recipe_thumbs: ['A01a', '../x'],
    private_results: [
      { recipe: 'A01a', program: 'Inventor', app: 'inventor-2016', status: '✅', rebuilt: 4, total: 4, matches: true },
      { recipe: 'A01a', program: 'Inventor', app: 'inventor-2025', status: '✅', rebuilt: 4, total: 4, matches: true },
      { recipe: 'A01a', program: 'Inventor', app: 'inventor-2027', status: 'failed' }] };
  const [a1, a2, a3, a4] = recipeCards(score, {});
  assert.equal(a1.lines.filter((l) => l.program === 'Inventor').length, 1);
  assert.match(a1.lines.find((l) => l.program === 'Inventor').text, /Full history, 4 of 4 features editable, shape matches \(best of 3 builds\)/);
  assert.equal(a1.picture, '/scoreboard/designs/recipes/A01a.png');
  assert.equal(a2.picture, 'https://fixtures.dutchmancad.xyz/drawings/A02a.png');
  assert.equal(a3.picture, null);
  assert.equal(a4.picture, null);
  const [d] = demoEntries([{ id: 'v', title: 'V', thumb: 'demo/thumbs/v.png', design: 'v.sc', source_app: 'Fusion', what: 'Every body in its own colour', stats: 'a' }]);
  assert.equal(d.what, 'Every body in its own color');
});
import { american, programKey } from '../src/showcase.js';
import { setOrigin } from "../worker.js";
setOrigin({ PORTAL_ORIGIN: "https://origin.example" });
const lineFor = (rows, program = 'Fusion') => recipeCards({ rows: rows.map((r) => ({ recipe: 'A01a', program, ...r })) }, {})[0].lines.find((l) => l.program === program);
test('best-of: a differing shape never beats a matching one, "not complete" is not full, ties are stable', () => {
  const l = lineFor([{ status: '✅', rebuilt: 4, total: 4, matches: false }, { status: 'partial', rebuilt: 2, total: 4, matches: true }]);
  assert.equal(l.word, 'partial'); assert.match(l.text, /2 of 4 features editable, shape matches \(best of 2 builds\)/);
  assert.equal(lineFor([{ status: '✅', matches: false }]).word, 'failing');
  assert.equal(lineFor([{ status: 'not complete' }]).word, 'failing');
  assert.equal(lineFor([{ status: 'incomplete' }]).word, 'failing');
  assert.equal(lineFor([{ status: 'complete' }]).word, 'full');
  const tie = lineFor([{ status: 'partial', rebuilt: 1, total: 4, matches: true }, { status: 'partial', rebuilt: 3, total: 4, matches: true }]);
  assert.match(tie.text, /3 of 4/);
});
test('program merge: versions of one program are one line; different programs stay apart', () => {
  const score = { rows: [{ recipe: 'A01a', program: 'SolidWorks 2021', status: 'partial', rebuilt: 1, total: 2 }, { recipe: 'A01a', program: ' SolidWorks  2026 ', status: 'partial', rebuilt: 2, total: 2 },
    { recipe: 'A01a', program: 'Solid Edge', status: 'geometry' }, null, 7, { recipe: 'A01a', program: 5, status: 'x' }], recipe_thumbs: 'nope' };
  const [c] = recipeCards(score, {});
  assert.deepEqual(c.lines.map((l) => l.program).sort(), ['Solid Edge', 'SolidWorks']);
  assert.match(c.lines.find((l) => l.program === 'SolidWorks').text, /2 of 2.*best of 2 builds/);
  assert.equal(programKey('Solid Edge 2026'), 'Solid Edge'); assert.equal(programKey('SolidWorks'), 'SolidWorks');
  assert.doesNotThrow(() => recipeCards({ rows: [null], recipes: [null, { id: 'A01a' }], recipe_thumbs: [null, 3, 'A01a'], private_results: [null] }, {}));
});
test('pictures: a private row never supplies one, our own index entry beats recipe_thumbs', () => {
  const score = { rows: [], private_results: [{ recipe: 'A01a', program: 'Fusion', status: 'full', thumb: 'img/thumb/p.png', render: 'img/p.png' }] };
  assert.equal(recipeCards(score, {})[0].picture, null);
  const both = { recipes: [{ id: 'A01a' }], recipe_thumbs: ['A01a'] };
  assert.equal(recipeCards(both, {})[0].picture, '/scoreboard/designs/recipes/A01a.png');
  assert.equal(recipeCards({ ...both, rows: [{ recipe: 'A01a', program: 'Fusion', status: 'full', thumb: 'img/thumb/pub.png' }] }, {})[0].picture, '/scoreboard/designs/recipes/A01a.png');
  const own = recipeCards(both, { projects: { recipes: { models: { A01a: { sc: 'A01a.png' } } } } })[0].picture;
  assert.equal(own, '/scoreboard/designs/recipes/A01a.png');
});
test('american(): forms and capitals; credit, license and notice text is left alone', () => {
  assert.equal(american('centred, Centre, centres'), 'centered, Center, centers');
  assert.equal(american('Colour coloured colours Behaviour licence'), 'Color colored colors Behavior license');
  assert.equal(american('Colourful decorations, a rediscovered centrepiece'), 'Colourful decorations, a rediscovered centrepiece');
  const [d] = demoEntries([{ id: 'v', title: 'Colour test', thumb: 'demo/thumbs/v.png', design: 'v.sc', source_app: 'Fusion', what: 'centred body', stats: 'colour: 3 · parts: 2',
    notice: 'Licence: see Centre Pompidou', credit: { author: 'Colour Works Ltd', licence: 'Licence CC0' } }]);
  assert.equal(d.title, 'Color test'); assert.equal(d.what, 'centered body'); assert.deepEqual(d.stats, ['color: 3', 'parts: 2']);
  assert.equal(d.notice, 'Licence: see Centre Pompidou'); assert.equal(d.credit.author, 'Colour Works Ltd'); assert.equal(d.credit.licence, 'Licence CC0');
});
