import { test } from 'node:test';
import assert from 'node:assert/strict';
import { readFile } from 'node:fs/promises';
import { createHash } from 'node:crypto';
import { Miniflare, convertV4MiniflareOptions } from 'miniflare';

const source = await readFile(new URL('../src/index.js', import.meta.url), 'utf8');
const schema = await readFile(new URL('../schema.sql', import.meta.url), 'utf8');
const token = 'synthetic-pull-token';
let ip = 0;
async function setup(t, vars = {}, limiter = 'true', outbound = () => { throw new Error('Network forbidden'); }) {
  const mf = new Miniflare(convertV4MiniflareOptions({ workers: [{ name: 'reports', modules: true, script: source.replace('export default {', `const worker = {`) + `
    export default { scheduled: worker.scheduled, fetch(request, env, ctx) {
      if (new URL(request.url).pathname === '/__test/cron') {
        const tasks = [];
        return Promise.resolve(worker.scheduled({}, env, { waitUntil(p) { tasks.push(p); } }))
          .then(() => Promise.all(tasks)).then(() => new Response('done'));
      }
      if (request.headers.has('X-Test-Length') || request.headers.has('X-Test-Chunked')) {
        const headers = new Headers(request.headers);
        headers.delete('Content-Length');
        if (headers.has('X-Test-Length')) headers.set('Content-Length', headers.get('X-Test-Length'));
        request = new Request(request, { headers });
      }
      env.RATE_LIMITER = { limit: async () => ({ success: ${limiter} }) };
      return worker.fetch(request, env, ctx);
    }};`, compatibilityDate: '2026-10-01',
    bindings: { REPORTS_ENABLED: '1', STORAGE_LIMIT_BYTES: String(943718400), PULL_TOKEN: token, ...vars },
    kvNamespaces: ['BUNDLES_KV'], d1Databases: ['DB'], outboundService: outbound,
  }] }));
  t.after(() => mf.dispose());
  const db = await mf.getD1Database('DB');
  // D1 exec splits lines; prepare whole statements, preserving trigger bodies.
  const statements = schema.match(/CREATE TRIGGER[\s\S]*?END;|(?:CREATE TABLE|INSERT)[\s\S]*?;/g);
  for (const sql of statements) await db.prepare(sql).run();
  return { mf, db, kv: await mf.getKVNamespace('BUNDLES_KV') };
}
const claimToken = 'c'.repeat(43);
const claimHash = createHash('sha256').update(claimToken).digest('hex');
const base = () => ({ claim_hash: claimHash, schema: 1, report_id: 'a'.repeat(16), dutchman_version: '0.2.7', os: 'linux',
  source_format: 'step', source_app: 'Synthetic CAD', signature: 'Synthetic failure',
  consent: { choice: 'summary', text_version: 1, public_test: false } });
function payload(r = base(), bytes, type = 'application/zip') {
  const form = new FormData();
  if (bytes) r = { ...r, consent: { ...r.consent, choice: 'bundle' }, bundle_size: bytes.length,
    bundle_sha256: createHash('sha256').update(bytes).digest('hex') };
  form.append('report', JSON.stringify(r));
  if (bytes) form.append('bundle', new Blob([bytes], { type }), 'bundle');
  return { form, report: r };
}
async function post(mf, form, headers = {}) {
  // Miniflare's fetch would turn a Node FormData into text, so send its encoded bytes.
  const encoded = form instanceof FormData ? new Response(form) : null;
  const response = await mf.dispatchFetch('https://example.test/api/reports', { method: 'POST',
    body: encoded ? Buffer.from(await encoded.arrayBuffer()) : form,
    headers: { 'CF-Connecting-IP': `192.0.2.${++ip}`, ...(encoded ? { 'Content-Type': encoded.headers.get('Content-Type') } : {}), ...headers } });
  return response;
}
const auth = { Authorization: `Bearer ${token}` };
const internal = (mf, path = '', method = 'GET', headers = auth) => mf.dispatchFetch(`https://example.test/internal/reports${path}`, { method, headers });
async function reply(response, status) {
  assert.equal(response.status, status, await response.clone().text());
  assert.equal(response.headers.get('Cache-Control'), 'no-store');
  assert.match(response.headers.get('Content-Type'), /application\/json/);
  const body = await response.json();
  if ([429, 503].includes(status)) assert.ok(Number(response.headers.get('Retry-After')) > 0);
  return body;
}
const zip = new Uint8Array([0x50, 0x4b, 3, 4, 1, 2]);

test('bundle receipt, safe retries, conflict, ordered list, download, and deletion accounting', async t => {
  const { mf, db } = await setup(t);
  const first = await reply(await post(mf, payload(base(), zip).form), 201);
  const retry = await reply(await post(mf, payload(base(), zip).form), 200);
  assert.deepEqual(retry, first);
  assert.deepEqual(Object.keys(first).sort(), ['received', 'report_id']);
  await reply(await post(mf, payload(base(), new Uint8Array([...zip, 9])).form), 409);
  const summary = { ...base(), report_id: 'b'.repeat(16) };
  await reply(await post(mf, payload(summary).form), 201);
  const rows = await reply(await internal(mf, '?limit=50'), 200);
  assert.equal(rows.length, 2);
  assert.equal(rows[0].report_id, base().report_id);
  assert.equal(rows[0].stored_size, zip.length);
  assert.equal(rows[0].stored_sha256, payload(base(), zip).report.bundle_sha256);
  assert.equal(rows[1].stored_size, 0);
  assert.equal(rows[1].stored_sha256, null);
  const download = await internal(mf, `/${base().report_id}/bundle`);
  assert.equal(download.status, 200);
  assert.match(download.headers.get('Content-Disposition'), /attachment/);
  assert.deepEqual(new Uint8Array(await download.arrayBuffer()), zip);
  await reply(await internal(mf, `/${summary.report_id}/bundle`), 404);
  assert.equal((await db.prepare('SELECT total FROM storage').first()).total, zip.length);
  await reply(await internal(mf, `/${base().report_id}`, 'DELETE'), 200);
  assert.equal((await db.prepare('SELECT total FROM storage').first()).total, 0);
  await reply(await internal(mf, `/${base().report_id}/bundle`), 404);
  await reply(await internal(mf, `/${base().report_id}`, 'DELETE'), 404);
});

test('hostile fields, multipart shape, magic bytes, sizes, and hashes are refused', async t => {
  const { mf } = await setup(t);
  for (const change of [{ extra: true }, { schema: 2 }, { report_id: '../x' }, { os: 'other' },
    { dutchman_version: 'bad version' }, { signature: 'bad\nline' }, { source_format: 'BAD' },
    { consent: { choice: 'summary', text_version: 1, public_test: 'yes' } },
    { consent: { choice: 'file', text_version: 1, public_test: false } }]) {
    await reply(await post(mf, payload({ ...base(), ...change }).form), 400);
  }
  for (const [bytes, type] of [[new Uint8Array([1, 2, 3]), 'application/zip'], [zip, 'text/plain']])
    await reply(await post(mf, payload(base(), bytes, type).form), 400);
  for (const change of [{ bundle_size: 9 }, { bundle_sha256: '0'.repeat(64) }]) {
    const p = payload(base(), zip);
    p.form.set('report', JSON.stringify({ ...p.report, ...change }));
    await reply(await post(mf, p.form), 400);
  }
  for (const value of ['null', '{', 'x'.repeat(16385)]) {
    const f = new FormData(); f.append('report', value);
    await reply(await post(mf, f), value.length > 16384 ? 413 : 400);
  }
  const f = payload().form; f.append('report', '{}');
  await reply(await post(mf, f), 400);
  const reverse = new FormData(); reverse.append('bundle', new Blob([zip])); reverse.append('report', '{}');
  await reply(await post(mf, reverse), 400);
  await reply(await post(mf, 'invalid', { 'Content-Type': 'multipart/form-data; boundary=x' }), 400);
});

test('request cap checks declared and streamed bytes before parsing', async t => {
  const { mf } = await setup(t);
  await reply(await post(mf, 'small', { 'X-Test-Length': String(25 * 1024 ** 2 + 1) }), 413);
  await reply(await post(mf, new Uint8Array(25 * 1024 ** 2 + 1), { 'Content-Type': 'multipart/form-data; boundary=x', 'X-Test-Chunked': '1' }), 413);
});

test('kill switch, binding rate limit, and hourly rate limit', async t => {
  const disabled = await setup(t, { REPORTS_ENABLED: '0' });
  await reply(await post(disabled.mf, payload().form), 503);
  const limited = await setup(t, {}, 'false');
  await reply(await post(limited.mf, payload().form), 429);
  const { mf } = await setup(t);
  for (let i = 0; i < 5; i++) await reply(await post(mf, payload().form, { 'CF-Connecting-IP': '192.0.2.1' }), i ? 200 : 201);
  await reply(await post(mf, payload().form, { 'CF-Connecting-IP': '192.0.2.1' }), 429);
});

test('storage threshold and projected storage, daily count and bytes, and retries at caps', async t => {
  const { mf, db, kv } = await setup(t, { STORAGE_LIMIT_BYTES: '100' });
  await reply(await post(mf, payload().form), 201);
  for (const total of [90, 89]) {
    await db.prepare('UPDATE storage SET total = ?').bind(total).run();
    await reply(await post(mf, payload({ ...base(), report_id: 'b'.repeat(16) }, zip).form), 503);
  }
  await db.prepare('UPDATE storage SET total = 0').run();
  for (const [count, bytes] of [[200, 0], [1, 900 * 1024 ** 2]]) {
    await db.prepare("INSERT OR REPLACE INTO daily VALUES (date('now'), ?, ?)").bind(count, bytes).run();
    await reply(await post(mf, payload({ ...base(), report_id: 'c'.repeat(16) }, zip).form), 503);
    await reply(await post(mf, payload().form), 200);
  }
  assert.equal((await kv.list()).keys.length, 0);
});

test('unknown methods and paths, wrong tokens, invalid list limits, and unavailable bindings', async t => {
  const { mf } = await setup(t);
  for (const path of ['', '/api/reports', '/other']) await reply(await mf.dispatchFetch(`https://example.test${path}`), 404);
  for (const [path, method] of [['/file', 'POST'], ['/file/complete', 'POST'], ['/file/parts/1', 'PUT']])
    await reply(await mf.dispatchFetch(`https://example.test/api/reports/${base().report_id}${path}`, { method }), 404);
  for (const path of ['', '/aaaaaaaaaaaaaaaa/bundle', '/aaaaaaaaaaaaaaaa'])
    await reply(await internal(mf, path, path.endsWith('bundle') ? 'GET' : 'DELETE', { Authorization: 'Bearer wrong' }), 404);
  await reply(await internal(mf, '?limit=-1'), 400);
  await reply(await internal(mf, '?limit=201'), 400);
  await reply(await internal(mf, '/invalid'), 404);
  const broken = await setup(t, {}, '(() => { throw new Error("sensitive detail"); })()');
  assert.deepEqual(await reply(await post(broken.mf, payload().form), 503), { error: 'Reports unavailable' });
});

test('gzip accepted and concurrent retries count once', async t => {
  const { mf, db, kv } = await setup(t);
  const gzip = new Uint8Array([0x1f, 0x8b, 8, 0]);
  const responses = await Promise.all([post(mf, payload(base(), gzip, 'application/gzip').form), post(mf, payload(base(), gzip, 'application/gzip').form)]);
  assert.deepEqual(responses.map(r => r.status).sort(), [200, 201]);
  assert.equal((await db.prepare('SELECT reports FROM daily').first()).reports, 1);
  assert.equal((await kv.list()).keys.length, 1);
});

async function internalWrite(mf, path, method, body) {
  const response = await mf.dispatchFetch(`https://example.test/internal/reports/${base().report_id}${path}`, {
    method, headers: auth, body: JSON.stringify(body),
  });
  const text = await response.clone().text();
  assert.ok(!text.includes('claim_hash'));
  assert.ok(!text.includes(claimHash));
  return response;
}
function codeFor(hash) {
  const digest = createHash('sha256').update(`claim-code:${hash}`).digest();
  const bits = [...digest].map(b => b.toString(2).padStart(8, '0')).join('');
  return Array.from({ length: 10 }, (_, i) => 'ABCDEFGHIJKLMNOPQRSTUVWXYZ234567'[parseInt(bits.slice(i * 5, i * 5 + 5), 2)]).join('');
}

test('claim data survives the pull, stays private, and full erasure removes it', async t => {
  const { mf, db } = await setup(t);
  await reply(await post(mf, payload(base(), zip).form), 201);
  const listText = await (await internal(mf)).text();
  assert.ok(!listText.includes('claim_hash')); assert.ok(!listText.includes(claimHash));
  await reply(await internal(mf, `/${base().report_id}`, 'DELETE'), 200);
  assert.equal((await db.prepare('SELECT COUNT(*) AS n FROM reports').first()).n, 0);
  assert.equal((await db.prepare('SELECT COUNT(*) AS n FROM claims').first()).n, 1);
  await reply(await internalWrite(mf, '/all', 'DELETE'), 200);
  for (const table of ['claims', 'receipts', 'reports'])
    assert.equal((await db.prepare(`SELECT COUNT(*) AS n FROM ${table}`).first()).n, 0);
});

test('claim codes are single use, lock after five failures, and never reveal hashes', async t => {
  const { mf } = await setup(t);
  await reply(await post(mf, payload().form), 201);
  const code = codeFor(claimHash);
  await reply(await internalWrite(mf, '/claim', 'POST', { code }), 200);
  const reused = await reply(await internalWrite(mf, '/claim', 'POST', { code }), 404);
  assert.equal((await (await mf.getD1Database('DB')).prepare('SELECT COUNT(*) AS n FROM claims').first()).n, 0);
  await reply(await internalWrite(mf, '/all', 'DELETE'), 200);
  await reply(await post(mf, payload().form), 201);
  for (let i = 0; i < 5; i++) assert.deepEqual(await reply(await internalWrite(mf, '/claim', 'POST', { code: 'WRONG' }), 404), reused);
  assert.deepEqual(await reply(await internalWrite(mf, '/claim', 'POST', { code }), 404), reused);
  const unknown = await reply(await internal(mf, `/${'f'.repeat(16)}/claim`, 'POST'), 404);
  assert.deepEqual(unknown, reused);
});

test('storage and cap alerts share an hourly throttle without submitted content', { timeout: 10000 }, async t => {
  let deliveries = 0, delivered;
  const firstDelivery = new Promise(resolve => { delivered = resolve; });
  const { mf, db } = await setup(t, { STORAGE_LIMIT_BYTES: '100', ALERT_WEBHOOK_URL: 'https://alert.example.test/' }, 'true', async request => {
    deliveries++;
    const body = await request.json();
    assert.deepEqual(body, { content: 'Report intake paused: Storage or daily limit reached.' });
    delivered();
    return new Response(null, { status: 200 });
  });
  await db.prepare('UPDATE storage SET total = 90').run();
  await reply(await post(mf, payload().form), 503);
  await firstDelivery;
  await reply(await post(mf, payload().form), 503);
  assert.equal(deliveries, 1);
  assert.equal((await db.prepare('SELECT COUNT(*) AS n FROM alerts').first()).n, 1);
});

test('KV bundles expire after seven days and missing values can be retried', async t => {
  const { mf, kv } = await setup(t);
  const before = Math.floor(Date.now() / 1000);
  await reply(await post(mf, payload(base(), zip).form), 201);
  const after = Math.floor(Date.now() / 1000);
  const { keys } = await kv.list();
  assert.equal(keys.length, 1);
  assert.equal(keys[0].name, base().report_id);
  assert.ok(keys[0].expiration >= before + 604800);
  assert.ok(keys[0].expiration <= after + 604800);
  await kv.delete(base().report_id);
  await reply(await internal(mf, `/${base().report_id}/bundle`), 404);
  assert.equal((await reply(await internal(mf), 200)).length, 1);
});

test('cron releases old report accounting and removes claims after ninety days', async t => {
  const { mf, db } = await setup(t);
  await reply(await post(mf, payload(base(), zip).form), 201);
  const now = Math.floor(Date.now() / 1000);
  await db.prepare('UPDATE reports SET received = ?').bind(now - 7 * 86400 - 1).run();
  assert.equal((await mf.dispatchFetch('https://example.test/__test/cron')).status, 200);
  assert.equal((await db.prepare('SELECT total FROM storage').first()).total, 0);
  assert.equal((await db.prepare('SELECT COUNT(*) AS n FROM reports').first()).n, 0);
  assert.equal((await db.prepare('SELECT COUNT(*) AS n FROM claims').first()).n, 1);
  assert.equal((await db.prepare('SELECT bytes FROM daily').first()).bytes, zip.length);
  await db.prepare('UPDATE claims SET received = ?').bind(now - 90 * 86400 - 1).run();
  await mf.dispatchFetch('https://example.test/__test/cron');
  assert.equal((await db.prepare('SELECT COUNT(*) AS n FROM claims').first()).n, 0);
});

test('900 MiB storage limit refuses at ninety percent and before crossing it', async t => {
  const { mf, db, kv } = await setup(t);
  const threshold = 943718400 * 0.9;
  for (const total of [threshold, threshold - zip.length + 1]) {
    await db.prepare('UPDATE storage SET total = ?').bind(total).run();
    await reply(await post(mf, payload(base(), zip).form), 503);
  }
  assert.deepEqual((await kv.list()).keys, []);
  await db.prepare('UPDATE storage SET total = ?').bind(threshold - zip.length).run();
  await reply(await post(mf, payload(base(), zip).form), 201);
  assert.equal((await db.prepare('SELECT total FROM storage').first()).total, threshold);
});
