import {test} from 'node:test';
import assert from 'node:assert/strict';
import {readFileSync} from 'node:fs';
import {database} from '../test-support/d1.mjs';
import worker from '../src/worker.js';
import {telemetry,scheduled,validate,WRITES_PER_REPORT,DEFAULT_DAILY_BUDGET,PORTAL_HEADROOM,AGGREGATE_RETENTION_DAYS} from '../src/telemetry.js';
const now=Date.parse('2026-11-29T12:00:00Z');
const report=()=>({v:1,install_id:'1b9d6bcd-bbfd-4b2d-9b5d-ab8dfbbd4bed',day:'2026-11-29',version:'0.5.0',os:'linux',arch:'x86_64',modules:{electronics:'0.1.0'},solidcraft_version:null,counts:[{format:'onshape',entry_point:'onshape',outcome:'failed',conversions:2,loss_codes:{'dutchman/appearance.other':2},size_bytes:{'0-1MiB':2},elapsed_ms:{'0-100ms':2}}]});
// The isolate limiter is module state, so each test calls in its own minute of the same UTC day.
let minute=0;
function setup(t){const at=now+60000*minute++;const db=database('../migrations-telemetry/');t.after(()=>db.close());const env={TELEMETRY_DB:db,TELEMETRY_ADMIN_TOKEN:'secret'};return {db,env,call:(value=report(),path='/telemetry/v1/report',method='POST',auth='')=>{const req=new Request('https://dutchmancad.xyz'+path,{method,headers:{Authorization:auth},...(method==='POST'?{body:typeof value==='string'?value:JSON.stringify(value)}:{})});return telemetry(req,env,at);}};}
test('accept, replace, atomic decrease and missing counts refused',async t=>{const {call,db}=setup(t);assert.equal((await call()).status,204);const r=report();r.counts[0].conversions=3;assert.equal((await call(r)).status,204);assert.equal((await call()).status,409);r.counts=[];assert.equal((await call(r)).status,409);assert.equal(JSON.parse((await db.prepare('SELECT report FROM raw').first()).report).counts[0].conversions,3);});
test('schema rejects fields, types, enums, dates, duplicates, totals and caps',()=>{const mutations=[r=>r.extra=1,r=>delete r.version,r=>r.v=2,r=>r.install_id='bad',r=>r.day='2026-11-21',r=>r.day='2026-11-30',r=>r.version='/path',r=>r.os='unknown',r=>r.arch='bad',r=>r.modules={other:'1.0.0'},r=>r.modules.electronics='bad',r=>r.solidcraft_version=4,r=>r.counts=null,r=>r.counts=Array(257).fill(r.counts[0]),r=>r.counts.push(r.counts[0]),r=>r.counts[0].extra=1,r=>r.counts[0].format='Bad Format',r=>r.counts[0].entry_point='plugin',r=>r.counts[0].outcome='ok',r=>r.counts[0].conversions=1000001,r=>r.counts[0].conversions=-1,r=>r.counts[0].conversions=1.5,r=>r.counts[0].loss_codes={unknown:1},r=>r.counts[0].loss_codes={'dutchman/appearance.other':3},r=>r.counts[0].loss_codes=null,r=>r.counts[0].size_bytes={'wrong':1},r=>r.counts[0].elapsed_ms={'0-100ms':2,'100ms-1s':1},r=>r.counts[0].loss_codes=Object.fromEntries(Array.from({length:129},(_,i)=>['code'+i,1]))];for(const mutate of mutations){const r=report();mutate(r);assert.throws(()=>validate(r,now),String(mutate));}});
test('failed parsed attempts count, six per ID across report days',async t=>{const {call}=setup(t);for(let i=0;i<6;i++)assert.equal((await call({...report(),v:2})).status,400);assert.equal((await call()).status,429);});
test('body cap and malformed JSON',async t=>{const {call}=setup(t);assert.equal((await call('x'.repeat(32769))).status,413);assert.equal((await call('{')).status,400);assert.equal((await call('null')).status,400);});
test('isolate limiter, edge limiter key and daily write budget',async t=>{const {call,env}=setup(t);for(let i=0;i<60;i++)assert.equal((await call('{}')).status,400);assert.equal((await call('{}')).status,429);
const b=setup(t);b.env.TELEMETRY_DAILY_BUDGET=String(WRITES_PER_REPORT);assert.equal((await b.call()).status,204);assert.equal((await b.call()).status,503);
const keys=[];const c=setup(t);c.env.TELEMETRY_EDGE_LIMITER={limit:async({key})=>{keys.push(key);return {success:false}}};assert.equal((await c.call()).status,429);assert.deepEqual(keys,['telemetry']);});
test('scheduled aggregates latest once, retains aggregates and expires raw/counters',async t=>{const {call,db,env}=setup(t);await call();const r=report();r.counts[0].conversions=3;await call(r);await db.prepare("INSERT INTO raw VALUES ('old','2026-10-01','2026-10-01','{}','{}')").run();await db.prepare("INSERT INTO requests VALUES ('old','2026-10-01',1)").run();await scheduled({},env,now);const a=await db.prepare('SELECT * FROM aggregates').first();assert.equal(a.conversions,3);assert.deepEqual(JSON.parse(a.loss_codes),{'dutchman/appearance.other':2});assert.equal((await db.prepare('SELECT count(*) n FROM raw').first()).n,1);assert.equal((await db.prepare('SELECT count(*) n FROM requests').first()).n,1);await scheduled({},env,now);assert.equal((await db.prepare('SELECT conversions FROM aggregates').first()).conversions,3);});
test('admin auth, summary, weekly denominators and routing',async t=>{const {call,env}=setup(t);await call();await scheduled({},env,now);assert.equal((await call(null,'/telemetry/v1/admin/summary','GET')).status,401);const auth='Bearer secret';const summary=await call(null,'/telemetry/v1/admin/summary?days=7','GET',auth);assert.equal((await summary.json()).rows[0].conversions,2);const weekly=await(await call(null,'/telemetry/v1/admin/weekly','GET',auth)).json();assert.equal(weekly.formats[0].failing_conversions,2);assert.equal((await call(null,'/telemetry/v1/admin/summary?days=999','GET',auth)).status,400);delete env.TELEMETRY_ADMIN_TOKEN;assert.equal((await call(null,'/telemetry/v1/admin/summary','GET')).status,503);assert.equal((await call(null,'/telemetry/v1/report','GET')).status,405);assert.equal((await worker.fetch(new Request('https://dutchmancad.xyz/favicon.ico'),env)).status,404);});
test('telemetry source never reads request.cf, client-address headers or logs',()=>{const source=readFileSync(new URL('../src/telemetry.js',import.meta.url),'utf8').toLowerCase();for(const name of ['request.cf','cf-connecting-ip','x-forwarded-for','x-real-ip','true-client-ip','cf-ipcountry','console.'])assert.ok(!source.includes(name),name);});
test('concurrent replacement preserves greatest counts, UUID case shares cap, day window',async t=>{const {call,db}=setup(t);const a=report(),b=report();a.counts[0].conversions=4;b.counts[0].conversions=3;await Promise.all([call(a),call(b)]);assert.equal(JSON.parse((await db.prepare('SELECT report FROM raw').first()).report).counts[0].conversions,4);const past=report();past.day='2026-11-22';assert.doesNotThrow(()=>validate(past,now));past.day='2026-02-30';assert.throws(()=>validate(past,now));const upper=report();upper.install_id=upper.install_id.toUpperCase();assert.equal((await call(upper)).status,409);});
test('storage ceiling rejects atomically and pauses day',async t=>{const {db,call}=setup(t);await db.prepare('UPDATE storage_budget SET bytes=3000000000').run();assert.equal((await call()).status,503);assert.equal((await db.prepare('SELECT count(*) n FROM raw').first()).n,0);assert.equal((await call()).status,503);});

test('only explicit storage exhaustion persists the daily pause', async (t) => {
  const cases = [
    ['D1_ERROR: database or disk is full: SQLITE_FULL', true],
    ['D1_ERROR: Exceeded maximum database size', true],
    ['D1_ERROR: storage budget: SQLITE_CONSTRAINT', true],
    ['D1_ERROR: temporary service unavailable', false],
    ['unexpected application failure', false],
    ['database query failed while reading size limit settings', false],
  ];
  for (const [message, pausesDay] of cases) {
    const { db, env, call } = setup(t);
    let failNextWrite = true;
    env.TELEMETRY_DB = {
      prepare(sql) {
        const statement = db.prepare(sql);
        if (sql.includes('INSERT INTO raw')) {
          const run = statement.run.bind(statement);
          statement.run = async () => {
            if (failNextWrite) {
              failNextWrite = false;
              throw new Error(message);
            }
            return run();
          };
        }
        return statement;
      },
    };
    assert.equal((await call()).status, 503, message);
    const budget = await db.prepare('SELECT n FROM budget').first();
    assert.equal(budget.n, pausesDay ? DEFAULT_DAILY_BUDGET : WRITES_PER_REPORT, message);
    assert.equal((await call()).status, pausesDay ? 503 : 204, message);
  }
});

test('future formats merge with unknown and store normalized metrics for replacement', async t => {
  const {call, db, env} = setup(t);
  const r = report();
  const row = r.counts[0];
  row.format = 'solid_edge';
  row.loss_codes['new_codec/future-code.v2'] = 2;
  r.counts.push({...structuredClone(row), format: 'unknown'});
  r.counts.push({...structuredClone(row), format: 'alibre'});
  assert.equal((await call(r)).status, 204);
  const stored = await db.prepare('SELECT report,metrics FROM raw').first();
  const accepted = JSON.parse(stored.report);
  assert.deepEqual(accepted.counts, [{...row, format: 'unknown', conversions: 6,
    loss_codes: {'dutchman/appearance.other': 6},
    size_bytes: {'0-1MiB': 6}, elapsed_ms: {'0-100ms': 6}}]);
  assert.deepEqual(JSON.parse(stored.metrics), validate(accepted, now));
  // Different future format names and omitted unknown codes compare identically.
  r.counts[0].format = 'openscad';
  delete r.counts[0].loss_codes['new_codec/future-code.v2'];
  assert.equal((await call(r)).status, 204);
  r.counts.pop();
  assert.equal((await call(r)).status, 409);
  await scheduled({}, env, now);
  const aggregate = await db.prepare('SELECT * FROM aggregates').first();
  assert.equal(aggregate.format, 'unknown');
  assert.equal(aggregate.conversions, 6);
  assert.deepEqual(JSON.parse(aggregate.loss_codes), {'dutchman/appearance.other': 6});
});

test('normalization preserves fixed enums and rejects malformed slugs and codes', async t => {
  const {call} = setup(t);
  for (const [field, value] of [['format','Solid Edge'], ['format','a'.repeat(41)],
    ['entry_point','future'], ['outcome','future']]) {
    const r = report(); r.counts[0][field] = value;
    assert.equal((await call(r)).status, 400);
  }
  for (const code of ['future', 'Future/code', 'future/' + 'a'.repeat(81)]) {
    const r = report(); r.counts[0].loss_codes = {[code]: 1};
    assert.throws(() => validate(r, now));
  }
  const r = report();
  r.counts[0].format = 'a'.repeat(40);
  r.counts[0].loss_codes = {'future_codec/new-code.v2': 2};
  assert.equal((await call(r)).status, 204);
});

test('merged rows recheck caps and dropped codes still validate counts', () => {
  const r = report();
  r.counts[0].format = 'future';
  r.counts[0].conversions = 600000;
  r.counts.push({...structuredClone(r.counts[0]), format: 'unknown'});
  assert.throws(() => validate(r, now));
  for (const count of [-1, 3, 1.5]) {
    const invalid = report();
    invalid.counts[0].loss_codes = {'future/code': count};
    assert.throws(() => validate(invalid, now));
  }
  const buckets = report();
  buckets.counts[0].loss_codes = Object.fromEntries(Array.from({length:129}, (_,i) => [`future/code${i}`,1]));
  assert.throws(() => validate(buckets, now));
});

test('scheduled is a no-op before telemetry activation', async () => {
  await worker.scheduled({}, {});
});

const tables=async db=>{const out={};for(const name of ['budget','requests','raw','aggregates'])out[name]=(await db.prepare(`SELECT * FROM ${name} ORDER BY 1,2`).all()).results;return out;};
test('invalid POST bodies write nothing to any table', async t => {
  const {call, db} = setup(t);
  assert.equal((await call()).status, 204);
  const before = await tables(db);
  for (const [body, status] of [['{', 400], ['null', 400], ['{}', 400], ['[]', 400], ['"x"', 400],
    [JSON.stringify({install_id: 'not-a-uuid'}), 400], ['x'.repeat(32769), 413]])
    assert.equal((await call(body)).status, status, body);
  assert.deepEqual(await tables(db), before);
  const fresh = setup(t);
  assert.equal((await fresh.call('{')).status, 400);
  assert.deepEqual(await tables(fresh.db), {budget: [], requests: [], raw: [], aggregates: []});
});

test('admin refuses a missing or empty token, a query-string token, and sets no CORS or install_id', async t => {
  const {call, env, db} = setup(t);
  await call();
  await scheduled({}, env, now);
  for (const token of [undefined, '']) {
    env.TELEMETRY_ADMIN_TOKEN = token;
    assert.equal((await call(null, '/telemetry/v1/admin/summary', 'GET', 'Bearer ')).status, 503);
    assert.equal((await call(null, '/telemetry/v1/admin/weekly', 'GET', 'Bearer secret')).status, 503);
  }
  env.TELEMETRY_ADMIN_TOKEN = 'secret';
  for (const path of ['/telemetry/v1/admin/summary?token=secret', '/telemetry/v1/admin/summary?access_token=secret&Authorization=Bearer%20secret'])
    assert.equal((await call(null, path, 'GET')).status, 401);
  const writes = await tables(db);
  for (const path of ['/telemetry/v1/admin/summary?days=30', '/telemetry/v1/admin/weekly']) {
    const response = await call(null, path, 'GET', 'Bearer secret');
    assert.equal(response.status, 200);
    for (const [name] of response.headers) assert.ok(!name.toLowerCase().startsWith('access-control-allow-'), name);
    const text = await response.text();
    assert.ok(!text.includes('install_id') && !text.includes(report().install_id));
    assert.ok(!JSON.stringify(JSON.parse(text)).includes('install_id'));
  }
  assert.deepEqual(await tables(db), writes);
});

test('cron is counted in the daily budget and never exceeds it', async t => {
  const {call, env, db} = setup(t);
  await call();
  const spent = (await db.prepare('SELECT n FROM budget').first()).n;
  assert.equal(spent, WRITES_PER_REPORT);
  const result = await scheduled({}, env, now);
  assert.deepEqual([result.cleaned, result.rebuilt, result.skipped], [true, true, []]);
  const after = (await db.prepare("SELECT n FROM budget WHERE day='2026-11-29'").first()).n;
  assert.ok(after > spent);
  assert.equal((await db.prepare('SELECT count(*) n FROM aggregates').first()).n, 1);
  assert.ok(DEFAULT_DAILY_BUDGET + PORTAL_HEADROOM <= 100000);
});

test('cron skips the rebuild when the remaining budget is short', async t => {
  const {call, env, db} = setup(t);
  await call();
  env.TELEMETRY_DAILY_BUDGET = String(WRITES_PER_REPORT + 3);
  const result = await scheduled({}, env, now);
  assert.equal(result.rebuilt, false);
  assert.match(result.skipped.join(), /rebuild: needs \d+ writes/);
  assert.equal((await db.prepare('SELECT count(*) n FROM aggregates').first()).n, 0);
  assert.ok((await db.prepare('SELECT n FROM budget').first()).n <= WRITES_PER_REPORT + 3);
  const none = setup(t);
  none.env.TELEMETRY_DAILY_BUDGET = '1';
  const skipped = await scheduled({}, none.env, now);
  assert.deepEqual([skipped.cleaned, skipped.rebuilt, skipped.skipped.length], [false, false, 2]);
  assert.equal((await none.db.prepare('SELECT count(*) n FROM budget').first()).n, 0);
});

test('aggregate retention deletes days older than the retention window', async t => {
  const {env, db} = setup(t);
  const day = offset => new Date(now - offset * 86400000).toISOString().slice(0, 10);
  const insert = d => db.prepare("INSERT INTO aggregates VALUES (?,'step','cli','failed',1,'{}','{}','{}')").bind(d).run();
  await insert(day(AGGREGATE_RETENTION_DAYS));
  await insert(day(AGGREGATE_RETENTION_DAYS - 1));
  await insert(day(100));
  await scheduled({}, env, now);
  const days = (await db.prepare('SELECT day FROM aggregates ORDER BY day').all()).results.map(r => r.day);
  assert.deepEqual(days, [day(AGGREGATE_RETENTION_DAYS - 1), day(100)]);
});
