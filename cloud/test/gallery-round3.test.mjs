import { test } from 'node:test';
import assert from 'node:assert/strict';
import { spawnSync } from 'node:child_process';
import { project } from '../test-support/fixtures.mjs';
import { galleryStatus, projectShape } from '../src/progress.js';
import { validateSnapshot } from '../src/validation.js';
import { fixtureCards } from '../src/scoreboard.js';
import { renderPublic, renderDetail, galleryCards } from '../src/render.js';
import { missingRenders } from '../scripts/check-gallery-ready.mjs';

test('project failure depends on conversion and measured visible shape, never history or hidden bodies', () => {
  const s=project(), m=s.models[0], v=m.variants.main;
  const status=()=>galleryStatus('project',s,m).statusText;
  Object.assign(v,{bodies_ok:1,bodies_total:100,failed_features:0});
  assert.equal(status(),'Shape not measured');
  assert.equal(projectShape(m).text,'Shape: not measured yet');
  v.rebuilt=v.total;
  assert.equal(status(),'Full history');
  for (const rebuilt of [0,1,v.total]) {
    Object.assign(v,{rebuilt,bodies_visible_ok:9,bodies_visible:10});
    assert.equal(status(),'Failing');
    v.bodies_visible_ok=10;
    assert.equal(status(),rebuilt===v.total?'Full history':'Shape verified, history partial');
    v.failed_features=1;
    assert.equal(status(),'Failing');
    v.failed_features=0;
  }
  delete v.bodies_visible_ok; delete v.bodies_visible;
  v.bodies_ok=0; v.rebuilt=1;
  assert.equal(status(),'Shape not measured');
  v.rebuilt=0;
  assert.equal(status(),'Geometry only');
  v.bodies_total=0;
  assert.equal(status(),'Failing');
  v.bodies_total=null; v.bodies_ok=null; v.features=[];
  assert.equal(status(),'Failing');
  const noResult={variants:{}};
  assert.equal(galleryStatus('project',s,noResult).status,'failing');
});

test('visible measurements and optional failed feature count validate and render independently of history', () => {
  const s=project(), m=s.models[0], v=m.variants.main;
  Object.assign(v,{bodies_visible_ok:540,bodies_visible:540,bodies_ok:1,bodies_total:1000,failed_features:0});
  validateSnapshot('project',s);
  const cards=[{reg:{kind:'project',key:'railcore',title:'RailCore'},history:[s]}];
  let html=renderPublic(cards);
  assert.match(html,/Shape: visible bodies verified 540 of 540/);
  assert.match(html,/Editable history: features kept 50 of 100/);
  assert.match(html,/data-status="shape"><strong>1/);
  assert.doesNotMatch(renderDetail(galleryCards(cards)[0]),/Bodies within 0.1 mm|1\/1000/);
  assert.match(renderDetail(galleryCards(cards)[0]),/visible bodies verified 540 of 540/);
  delete v.bodies_visible; delete v.bodies_visible_ok;
  html=renderPublic(cards);
  assert.match(html,/Shape: not measured yet/);
  assert.match(html,/data-status="unmeasured"><strong>1/);
  assert.doesNotMatch(html,/Shape: bodies verified/);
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
  const html=renderPublic(cards);
  for(const title of ['Many models · Synthetic','Many models · Second','One model · Synthetic']) assert.ok(html.includes(title));
});

test('fixture crops take priority over renders; metadata uses generated_at and version or commit', () => {
  const score={generated_at:'2026-11-20T12:00:00Z',dutchman:{commit:'123456789abcdef'},solidcraft:'test',rows:[
    {recipe:'A01a',program:'Inventor',status:'full',render:'img/a.png'},
    {recipe:'A01b',program:'Inventor',status:'geometry only',thumb:'img/thumb/b.png',render:'img/b.png'}]};
  assert.equal(fixtureCards(score)[0].render,'/scoreboard/img/thumb/b.png');
  let html=renderPublic([], '',score);
  assert.match(html,/Checked <time[^>]*>20 Nov[^<]*<\/time> · Dutchman build 12345678/);
  assert.doesNotMatch(html,/not published/);
  score.dutchman.version='0.3.0-rc.9';
  assert.match(renderPublic([], '',score),/Dutchman 0.3.0-rc.9/);
  score.rows[1].thumb='../private.png';
  assert.equal(fixtureCards(score)[0].render,'/scoreboard/img/a.png');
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
