import { test } from 'node:test';
import assert from 'node:assert/strict';
import { validateSnapshot } from '../src/validation.js';
import { project } from '../test-support/fixtures.mjs';
import { galleryStatus } from '../src/progress.js';
import { galleryCards, renderDetail } from '../src/render.js';
import { renderHome, renderFixtures, renderShowcase } from '../src/pages.js';
import { fixtureCards, publicScoreboard, renderPath } from '../src/scoreboard.js';
import { tracker } from '../test-support/tracker.mjs';
import { setOrigin } from "../worker.js";
setOrigin({ PORTAL_ORIGIN: "https://origin.example" });

const feed = () => ({ dutchman: { version: 'test-version', commit: 'test-commit' }, generated_at: '2026-11-20T12:00:00Z',
  private: { title: 'PRIVATE AGGREGATE' }, totals: { title: 'PRIVATE TOTAL' },
  recipes: [{id:'A01a',family:'A01'}, {id:'A01b',family:'A01'}],
  rows: [
    { recipe: 'A01a', program: 'SolidWorks', status: '🟡 geometry only', rebuilt: 0, total: 4, render: 'img/test-a.png' },
    { recipe: 'A01b', program: 'SolidWorks', status: '✅', rebuilt: 4, total: 4, matches: true, wrong_bodies: 0, render: 'img/test-b.png', first_fallback: 'Test blocker', fix: {title:'Test fix',url:'https://github.com/example/example/issues/1'} },
    ...['Fusion','Inventor','Solid Edge'].map(program => ({recipe:'A01a',program,status:'🔄 partial',rebuilt:1,total:2})),
  ] });
const reg = {kind:'project',key:'voron',title:'Voron'};
test('optional project metadata validates bounds, paths, and paired visible counts', () => {
  const s = project(); s.dutchman = {version:'test',commit:'12345678'};
  s.models[0].render = 'designs/Salad-Fork/Model 1_v2.0.png';
  Object.assign(s.models[0].variants.main, {bodies_visible_ok:3,bodies_visible:3});
  assert.equal(validateSnapshot('project', s), s);
  for (const path of ['../secret.png','designs/a/../../secret.png','https://example.com/a.png','designs/a/b.jpg','designs/a/b/c.png','designs/a/b.png?x','designs/a/b\\c.png','designs/a/<x>.png']) {
    const bad = structuredClone(s); bad.models[0].render = path;
    assert.throws(() => validateSnapshot('project',bad), /render/);
  }
  for (const mutate of [
    x=>x.dutchman.version='', x=>x.dutchman.commit=3, x=>x.dutchman.version='x'.repeat(2049),
    x=>x.dutchman.extra=true, x=>delete x.dutchman.commit,
    x=>x.models[0].variants.main.bodies_visible_ok=4,
    x=>x.models[0].variants.main.bodies_visible=-1,
    x=>x.models[0].variants.main.bodies_visible=2**32,
    x=>x.models[0].variants.main.bodies_visible=1.2,
    x=>delete x.models[0].variants.main.bodies_visible,
    x=>delete x.models[0].variants.main.bodies_visible_ok,
  ]) { const bad=structuredClone(s); mutate(bad); assert.throws(()=>validateSnapshot('project',bad)); }
  validateSnapshot('project', project());
});
test('project render and version fallback, with all project slugs', () => {
  const s=project(); s.variants.main.commit='123456789abcdef';
  const cards=['voron','orbiter','tripteron','salad-fork','public-50'].map(key=>({reg:{...reg,key,title:key},history:[s]}));
  assert.equal(galleryCards(cards).length,5);
  assert.match(renderHome(cards),/Dutchman build 12345678/);
  assert.doesNotMatch(renderHome(cards),/<img|not recorded/);
  s.dutchman={version:'test-version',commit:'abcdefgh'}; s.models[0].render='designs/Voron/Model.png';
  const html=renderHome(cards);
  assert.match(html,/src="\/scoreboard\/designs\/Voron\/Model.png"/);
  assert.match(html,/Dutchman test-version/);
  assert.doesNotMatch(html,/Picture coming/);
});
test('fixture family cards use only public rows, best render and exact status counts', () => {
  const score=feed(), cards=fixtureCards(score);
  assert.equal(cards.length,4);
  assert.equal(cards[0].render,'/scoreboard/img/test-b.png');
  assert.equal(cards[0].statusText,'1 × 🟡 geometry only · 1 × ✅');
  const html=renderFixtures(score, {});
  for (const program of ['Fusion','Inventor','SolidWorks','Solid%20Edge']) assert.ok(html.includes(`href="/fixtures?program=${program}"`));
  assert.match(html,/Dutchman test-version/); assert.match(html,/Checked 20 Nov/);
  assert.match(html,/<h3>Recipe A01a<\/h3>/); assert.match(html,/<h3>Recipe A01b<\/h3>/);
  assert.match(html,/src="\/scoreboard\/img\/test-a\.png"/);
  assert.match(html,/<span class="pill geometry">Geometry only<\/span> SolidWorks: Geometry only, 0 of 4 features editable/);
  assert.match(html,/<span class="pill full">Full history<\/span> SolidWorks: Full history, 4 of 4 features editable, shape matches/);
  assert.doesNotMatch(html,/PRIVATE|score.json|<script(?! id="hdr-js")|Test blocker|issues\/1/);
  const detail=renderDetail(cards[0]);
  for(const text of ['A01a','A01b','Test blocker','wrong bodies: 0','https://github.com/example/example/issues/1']) assert.ok(detail.includes(text));
  const filtered=renderFixtures(score, {}, 'Inventor');
  assert.match(filtered,/href="\/fixtures\?program=Inventor" aria-current="page"/);
  assert.match(filtered,/<h3>Recipe A01a<\/h3>/); assert.doesNotMatch(filtered,/<h3>Recipe A01b<\/h3>/);
  const noBestRender=feed(); delete noBestRender.rows[1].render;
  assert.equal(fixtureCards(noBestRender)[0].render,'/scoreboard/img/test-a.png');
  assert.equal(renderPath('img/../secret.png'),null);
  assert.equal(renderPath('https://example.com/test.png'),null);
  delete score.dutchman; delete score.generated_at;
  assert.doesNotMatch(renderFixtures(score, {}),/undefined|Invalid Date|not recorded|Checked|Dutchman build/);
});
test('Worker gets public scoreboard via existing origin with short cache, routes fixture details and all projects', async t => {
  const original=globalThis.fetch;
  t.after(()=>{globalThis.fetch=original;});
  const calls=[];
  globalThis.fetch=async (url,init)=>{calls.push({url,init});return Response.json(feed());};
  const {DB,fetch,api}=await tracker(); t.after(()=>DB.close());
  await api('register',{kind:'project',slug:'voron',title:'Voron',discord_user_id:'test'});
  await api('snapshot',{kind:'project',slug:'voron',snapshot:project()},'push');
  const html=await (await fetch('/')).text();
  assert.match(html,/Voron/); assert.match(html,/Fixture recipes/);
  const fixtures=await fetch('/fixtures');
  assert.equal(fixtures.status,200);
  const fixtureHtml=await fixtures.text();
  assert.match(fixtureHtml,/Recipe A01a/); assert.match(fixtureHtml,/SolidWorks: Geometry only/);
  assert.doesNotMatch(html+fixtureHtml,/PRIVATE|synthetic-confidential|synthetic-private/);
  assert.equal(calls[0].url,'https://origin.example/scoreboard/score.json');
  assert.equal(calls[0].init.cf.cacheTtl,60);
  assert.equal(calls[0].init.headers.get('X-Forwarded-Host'),'progress.dutchmancad.xyz');
  assert.equal((await fetch('/d/fixture/SolidWorks/A01')).status,200);
  assert.equal((await fetch('/d/fixture/SolidWorks/A01',{method:'HEAD'})).status,200);
  assert.equal((await fetch('/d/fixture/SolidWorks/PRIVATE')).status,404);
  globalThis.fetch=async()=>new Response('missing',{status:404});
  assert.equal((await publicScoreboard()).unavailable,true);
  assert.match(await (await fetch('/fixtures')).text(),/Fixture results are temporarily unavailable/);
  assert.equal((await fetch('/')).status,200);
  globalThis.fetch=async()=>{throw Error('offline');};
  assert.equal((await publicScoreboard()).unavailable,true);
  globalThis.fetch=async()=>new Response('invalid json');
  assert.equal((await publicScoreboard()).unavailable,true);
});
test('Worker serves /gallery with the designs index pictures, on the progress host only', async t => {
  const original=globalThis.fetch;
  t.after(()=>{globalThis.fetch=original;});
  globalThis.fetch=async (url)=>String(url).endsWith('/scoreboard/designs/index.json')
    ? Response.json({projects:{voron:{models:{Synthetic:{sc:'voron/Synthetic.png',original:'voron/Synthetic.original.png'}}}}})
    : Response.json(feed());
  const {DB,fetch,api}=await tracker(); t.after(()=>DB.close());
  await api('register',{kind:'project',slug:'voron',title:'Voron',discord_user_id:'test'});
  await api('snapshot',{kind:'project',slug:'voron',snapshot:project()},'push');
  const gallery=await fetch('/gallery');
  assert.equal(gallery.status,200);
  const html=await gallery.text();
  assert.match(html,/\/scoreboard\/designs\/voron\/Synthetic\.original\.png/);
  assert.match(html,/class="lightbox"/);
  assert.doesNotMatch(html,/PRIVATE|synthetic-confidential|synthetic-private/);
  assert.match(await (await fetch('/')).text(),/voron\/Synthetic\.png/);
  assert.match(await (await fetch('/gallery?program=Fusion')).text(),/href="\/gallery\?program=Fusion" aria-current="page"/);
  globalThis.fetch=async()=>{throw Error('offline');};
  assert.equal((await fetch('/gallery')).status,200);
  assert.equal((await fetch('/fixtures')).status,200);
});
test('Worker serves /, /gallery and /fixtures with the public demo list, and survives a broken demo list', async t => {
  const original=globalThis.fetch;
  t.after(()=>{globalThis.fetch=original;});
  const demo=[{id:'sample',title:'Sample part',thumb:'demo/thumbs/sample.png',design:'sample.sc',source_app:'Fusion',stats:'3 parts placed'},{id:'BAD ID',title:'Dropped entry',thumb:'demo/thumbs/x.png'}];
  let demoResponse=()=>Response.json(demo);
  globalThis.fetch=async (url)=>String(url)==='https://dutchman-cad.github.io/demo/gallery.json' ? demoResponse()
    : String(url).endsWith('/scoreboard/designs/index.json') ? Response.json({}) : Response.json(feed());
  const {DB,fetch}=await tracker(); t.after(()=>DB.close());
  for (const path of ['/','/gallery','/fixtures']) {
    const response=await fetch(path);
    assert.equal(response.status,200);
    const html=await response.text();
    assert.doesNotMatch(html,/Dropped entry|PRIVATE/);
    if (path!=='/fixtures') assert.match(html,/Sample part/);
  }
  assert.match(await (await fetch('/gallery')).text(),/dutchman-cad\.github\.io\/demo\/thumbs\/sample\.png/);
  demoResponse=()=>new Response('nope',{status:500});
  for (const path of ['/','/gallery','/fixtures']) assert.equal((await fetch(path)).status,200);
  demoResponse=()=>{throw Error('offline');};
  for (const path of ['/','/gallery','/fixtures']) assert.equal((await fetch(path)).status,200);
});
test('every progress page has the same one-row header: brand, tabs, info button, theme switch, one inline script', () => {
  const pages = { designs: renderHome([], '', {}, {}, []), gallery: renderShowcase([], '', {}, []), fixtures: renderFixtures({}, {}, '') };
  const headers = new Set();
  for (const [name, html] of Object.entries(pages)) {
    const hdr = html.match(/<header class="top">.*?<\/header>/s)[0];
    assert.match(hdr, new RegExp(`<a href="[^"]*" aria-current="page">${name[0].toUpperCase()}${name.slice(1)}</a>`));
    assert.match(hdr, /<summary aria-label="About this page" title="[^"]+">/); assert.match(hdr, /<div class="theme-switch" role="group" aria-label="Colour theme">.*Auto.*Day.*Night/);
    assert.match(hdr, /<a href="\/scoreboard\/">Scoreboard<\/a><a href="\/scoreboard\/why\/">Why<\/a><\/nav>/);   // the Why tab sits right after Scoreboard on every page
    assert.match(html, /<h1( id="top")? class="pg-title">/); assert.doesNotMatch(html, /<p class="lead">/);
    assert.equal((html.match(/<script/g) ?? []).length, 1); assert.match(html, /:root\[data-theme="dark"\]/);
    headers.add(hdr.replace(/ aria-current="page"/, '').replace(/<details class="pg-info">.*<\/details>/s, ''));
  }
  assert.equal(headers.size, 1, 'the header differs only by the current tab and its info text');
});
