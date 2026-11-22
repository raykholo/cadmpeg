import { test } from 'node:test';
import assert from 'node:assert/strict';
import { spawnSync } from 'node:child_process';
import { project } from '../test-support/fixtures.mjs';
import { modelStatus, modelMeasures } from '../src/showcase.js';
import { validateSnapshot } from '../src/validation.js';
import { fixtureCards } from '../src/scoreboard.js';
import { renderDetail, galleryCards } from '../src/render.js';
import { renderHome, renderFixtures } from '../src/pages.js';
import { missingRenders } from '../scripts/check-gallery-ready.mjs';

test('project failure depends on conversion and measured visible shape, never history or hidden bodies', () => {
  const s=project(), m=s.models[0], v=m.variants.main;
  const status=()=>modelStatus(m);
  const shape=()=>modelMeasures(m).find(([k])=>k==='Shape')?.[1];
  Object.assign(v,{bodies_ok:1,bodies_total:100,failed_features:0});
  assert.equal(status(),'partial');
  assert.equal(shape(),'1 of 100 bodies match the original within 0.1 mm');
  v.mapped=v.total;
  assert.equal(status(),'full');
  for (const mapped of [0,1,v.total]) {
    Object.assign(v,{mapped,bodies_visible_ok:9,bodies_visible:10});
    assert.equal(status(),'failing');
    v.bodies_visible_ok=10;
    assert.equal(status(),mapped===v.total?'full':mapped>0?'partial':'geometry');
    assert.equal(shape(),'10 of 10 visible bodies match the original within 0.1 mm');
    v.failed_features=1;
    assert.equal(status(),'failing');
    v.failed_features=0;
  }
  delete v.bodies_visible_ok; delete v.bodies_visible;
  v.bodies_ok=0; v.mapped=1;
  assert.equal(status(),'partial');
  assert.equal(shape(),'0 of 100 bodies match the original within 0.1 mm');
  v.mapped=0;
  assert.equal(status(),'geometry');
  v.bodies_total=0;
  assert.equal(status(),'failing');
  v.bodies_total=null; v.bodies_ok=null; v.total=0;
  assert.equal(status(),'failing');
  assert.equal(modelStatus({variants:{}}),'failing');
});

test('visible measurements and optional failed feature count validate and render independently of history', () => {
  const s=project(), m=s.models[0], v=m.variants.main;
  Object.assign(v,{bodies_visible_ok:540,bodies_visible:540,bodies_ok:1,bodies_total:1000,failed_features:0});
  validateSnapshot('project',s);
  const cards=[{reg:{kind:'project',key:'railcore',title:'RailCore'},history:[s]}];
  let html=renderHome(cards);
  assert.match(html,/Shape: 540 of 540 visible bodies match the original within 0\.1 mm/);
  assert.match(html,/Editable history: 74 of 100 features/);
  assert.match(html,/<span class="pill partial">Partial history<\/span>/);
  assert.doesNotMatch(renderDetail(galleryCards(cards)[0]),/Bodies within 0.1 mm|1\/1000/);
  assert.match(renderDetail(galleryCards(cards)[0]),/540 of 540 visible bodies match the original within 0\.1 mm/);
  delete v.bodies_visible; delete v.bodies_visible_ok;
  html=renderHome(cards);
  assert.match(html,/Shape: 1 of 1,000 bodies match the original within 0\.1 mm/);
  assert.doesNotMatch(html,/not measured|visible bodies/);
  for (const count of [-1,1.5,2**32,'1']) {
    v.failed_features=count;
    assert.throws(()=>validateSnapshot('project',s),/failed_features/);
  }
});

test('all project registrations produce one card per model, with multi and single model projects together', () => {
  const multi=project(); multi.models.push({...structuredClone(multi.models[0]),name:'Second'});
  const cards=[{reg:{kind:'project',key:'one',title:'Many models'},history:[multi]},
    {reg:{kind:'project',key:'two',title:'One model'},history:[project()]}];
  assert.equal(galleryCards(cards).length,3);
  const html=renderHome(cards);
  for(const title of ['Many models Synthetic','Many models Second','One model Synthetic']) assert.ok(html.includes(`>${title}</a></h3>`));
});

test('fixture crops take priority over renders; metadata uses generated_at and version or commit', () => {
  const score={generated_at:'2026-11-20T12:00:00Z',dutchman:{commit:'123456789abcdef'},solidcraft:'test',rows:[
    {recipe:'A01a',program:'Inventor',status:'full',render:'img/a.png'},
    {recipe:'A01b',program:'Inventor',status:'geometry only',thumb:'img/thumb/b.png',render:'img/b.png'}]};
  assert.equal(fixtureCards(score)[0].render,'/scoreboard/img/thumb/b.png');
  assert.equal(renderFixtures(score).includes('src="/scoreboard/img/thumb/b.png"'),true);
  let html=renderFixtures(score);
  assert.match(html,/Checked 20 Nov[^<]* ET · Dutchman build 12345678/);
  assert.doesNotMatch(html,/not published/);
  score.dutchman.version='0.3.0-rc.9';
  assert.match(renderFixtures(score),/Dutchman 0.3.0-rc.9/);
  score.rows[1].thumb='../private.png';
  assert.equal(fixtureCards(score)[0].render,'/scoreboard/img/a.png');
  assert.match(renderFixtures(score),/src="\/scoreboard\/img\/b\.png"/);
  assert.doesNotMatch(renderFixtures(score),/private\.png/);
});

test('deploy gate lists every missing headline render and fails closed for malformed inputs', () => {
  const s=project();s.models.push({...structuredClone(s.models[0]),name:'Second'});
  assert.deepEqual(missingRenders(s),['Project · Synthetic','Project · Second']);
  s.models[0].render='designs/Test/Synthetic.png';
  assert.deepEqual(missingRenders([{kind:'project',title:'Test',snapshot:s},{kind:'pair'}]),['Test · Second']);
  s.models[1].render='designs/Test/Second.png';
  assert.deepEqual(missingRenders(s),[]);
  for(const input of [[],{},null,{models:[]}]) assert.throws(()=>missingRenders(input));
  for(const render of ['img/fixture.png','designs/Test/../private.png','https://example.com/a.png','']) {
    s.models[1].render=render;
    assert.deepEqual(missingRenders(s),['Project · Second']);
  }
  const run=input=>spawnSync(process.execPath,['cloud/scripts/check-gallery-ready.mjs','-'],{cwd:new URL('../../',import.meta.url),input:JSON.stringify(input),encoding:'utf8'});
  let result=run(project());
  assert.equal(result.status,1); assert.match(result.stderr,/Project · Synthetic/);
  result=run({...project(),models:[{name:'Ready',render:'designs/Test/Ready.png'}]});
  assert.equal(result.status,0);
});
test('project snapshots accept the producer project name and an unplaced count', () => {
  const s=project(); s.project='railcore'; Object.assign(s.models[0].variants.main,{placed:5,placements:6,unplaced:1});
  assert.doesNotThrow(()=>validateSnapshot('project',s));
  s.models[0].variants.main.unplaced=7; assert.throws(()=>validateSnapshot('project',s),/unplaced/);
  s.models[0].variants.main.unplaced=-1; assert.throws(()=>validateSnapshot('project',s));
  s.models[0].variants.main.unplaced=1; s.project='rail core/../x'; assert.throws(()=>validateSnapshot('project',s),/project/);
});
