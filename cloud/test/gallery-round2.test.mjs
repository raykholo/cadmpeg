import { test } from 'node:test';
import assert from 'node:assert/strict';
import { validateSnapshot } from '../src/validation.js';
import { project } from '../test-support/fixtures.mjs';
import { galleryStatus } from '../src/progress.js';
import { galleryCards, renderPublic, renderDetail } from '../src/render.js';
import { fixtureCards, publicScoreboard, renderPath } from '../src/scoreboard.js';
import { tracker } from '../test-support/tracker.mjs';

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
  assert.match(renderPublic(cards),/Dutchman build 12345678/);
  assert.doesNotMatch(renderPublic(cards),/<img|not recorded/);
  s.dutchman={version:'test-version',commit:'abcdefgh'}; s.models[0].render='designs/Voron/Model.png';
  const html=renderPublic(cards);
  assert.match(html,/src="\/scoreboard\/designs\/Voron\/Model.png"/);
  assert.match(html,/Dutchman test-version/);
  assert.doesNotMatch(html,/No preview available/);
});
test('fixture family cards use only public rows, best render and exact status counts', () => {
  const score=feed(), cards=fixtureCards(score);
  assert.equal(cards.length,4);
  assert.equal(cards[0].render,'/scoreboard/img/test-b.png');
  assert.equal(cards[0].statusText,'1 × 🟡 geometry only · 1 × ✅');
  const html=renderPublic([], '', score);
  for (const program of ['Fusion','Inventor','SolidWorks','Solid%20Edge']) assert.ok(html.includes(`?program=${program}`));
  assert.match(html,/Dutchman test-version/); assert.match(html,/20 Nov/);
  assert.doesNotMatch(html,/PRIVATE|score.json|<script/);
  const detail=renderDetail(cards[0]);
  for(const text of ['A01a','A01b','Test blocker','wrong bodies: 0','https://github.com/example/example/issues/1']) assert.ok(detail.includes(text));
  const filtered=renderPublic([], 'Inventor', score);
  assert.match(filtered,/<h2>A01 · Inventor/); assert.doesNotMatch(filtered,/<h2>A01 · SolidWorks/);
  const noBestRender=feed(); delete noBestRender.rows[1].render;
  assert.equal(fixtureCards(noBestRender)[0].render,'/scoreboard/img/test-a.png');
  assert.equal(renderPath('img/../secret.png'),null);
  assert.equal(renderPath('https://example.com/test.png'),null);
  delete score.dutchman; delete score.generated_at;
  assert.doesNotMatch(renderPublic([], '', score),/undefined|Invalid Date|not recorded/);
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
  assert.match(html,/Voron/); assert.match(html,/A01 · SolidWorks/);
  assert.doesNotMatch(html,/PRIVATE|synthetic-confidential|synthetic-private/);
  assert.equal(calls[0].url,'https://fixtures.tailb5574c.ts.net/scoreboard/score.json');
  assert.equal(calls[0].init.cf.cacheTtl,60);
  assert.equal(calls[0].init.headers.get('X-Forwarded-Host'),'progress.dutchmancad.xyz');
  assert.equal((await fetch('/d/fixture/SolidWorks/A01')).status,200);
  assert.equal((await fetch('/d/fixture/SolidWorks/A01',{method:'HEAD'})).status,200);
  assert.equal((await fetch('/d/fixture/SolidWorks/PRIVATE')).status,404);
  globalThis.fetch=async()=>new Response('missing',{status:404});
  assert.equal((await publicScoreboard()).unavailable,true);
  assert.match(await (await fetch('/')).text(),/Fixture results are temporarily unavailable/);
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
  globalThis.fetch=async()=>{throw Error('offline');};
  assert.equal((await fetch('/gallery')).status,200);
});
