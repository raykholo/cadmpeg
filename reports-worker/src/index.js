const MAX = 25 * 1024 * 1024;
const DAILY_BYTES = 6 * 1024 ** 3;
const ID = /^[a-f0-9]{16,64}$/;
const json = (status, body, retry) => new Response(JSON.stringify(body), {
  status, headers: { 'Content-Type': 'application/json', 'Cache-Control': 'no-store',
    ...(retry ? { 'Retry-After': String(retry) } : {}) },
});
const error = (status, message, retry) => json(status, { error: message }, retry);
const missing = () => error(404, 'Not found');
async function receipt(status, row, env) {
  const secret = randomSecret();
  await env.DB.prepare(`UPDATE claims SET upload_secret_hash = ?, upload_expires = ?
    WHERE report_id = ? AND upload_used = 0`).bind(await sha(secret), nowSeconds() + 86400, row.report_id).run();
  return json(status, { report_id: row.report_id, received: row.received, upload_secret: secret });
}
function randomSecret() {
  return btoa(String.fromCharCode(...crypto.getRandomValues(new Uint8Array(32))))
    .replaceAll('+', '-').replaceAll('/', '_').replace(/=+$/, '');
}
function canonical(value) {
  if (value && typeof value === 'object') return Object.fromEntries(Object.keys(value).sort().map(k => [k, canonical(value[k])]));
  return value;
}
const printable = (s, max) => typeof s === 'string' && [...s].length <= max && /^[^\p{C}\p{Zl}\p{Zp}]*$/u.test(s);
const exact = (obj, keys) => obj && typeof obj === 'object' && !Array.isArray(obj)
  && Object.keys(obj).length === keys.length && keys.every(k => Object.hasOwn(obj, k));

function valid(r, bundled) {
  const keys = ['schema', 'report_id', 'dutchman_version', 'os', 'source_format', 'source_app', 'signature', 'consent', 'claim_hash'];
  if (bundled) keys.push('bundle_size', 'bundle_sha256');
  return exact(r, keys) && typeof r.claim_hash === 'string' && /^[a-f0-9]{64}$/.test(r.claim_hash) && r.schema === 1 && typeof r.report_id === 'string' && ID.test(r.report_id)
    && printable(r.dutchman_version, 40) && !r.dutchman_version.includes(' ')
    && ['windows', 'macos', 'linux'].includes(r.os)
    && typeof r.source_format === 'string' && /^[a-z0-9._-]{1,20}$/.test(r.source_format)
    && printable(r.source_app, 40) && printable(r.signature, 300)
    && exact(r.consent, ['choice', 'text_version', 'public_test'])
    && (bundled ? r.consent.choice === 'bundle' : ['summary', 'file'].includes(r.consent.choice))
    && Number.isSafeInteger(r.consent.text_version) && typeof r.consent.public_test === 'boolean'
    && (!bundled || (Number.isSafeInteger(r.bundle_size) && r.bundle_size > 0 && r.bundle_size <= MAX
      && typeof r.bundle_sha256 === 'string' && /^[a-f0-9]{64}$/.test(r.bundle_sha256)));
}

async function authorized(request, env) {
  const hash = async s => new Uint8Array(await crypto.subtle.digest('SHA-256', new TextEncoder().encode(s)));
  const [a, b] = await Promise.all([hash(request.headers.get('Authorization') || ''), hash(`Bearer ${env.PULL_TOKEN || ''}`)]);
  let diff = 0;
  for (let i = 0; i < a.length; i++) diff |= a[i] ^ b[i];
  return Boolean(env.PULL_TOKEN) && diff === 0;
}

async function refusal(env, ctx, message) {
  if (env.ALERT_WEBHOOK_URL) {
    const now = Math.floor(Date.now() / 1000);
    const claimed = await env.DB.prepare('INSERT INTO alerts VALUES (1, ?) ON CONFLICT(id) DO UPDATE SET sent = excluded.sent WHERE sent <= ? RETURNING sent').bind(now, now - 3600).all();
    if (claimed.results.length) ctx.waitUntil(fetch(env.ALERT_WEBHOOK_URL, {
      method: 'POST', headers: { 'Content-Type': 'application/json' },
      body: JSON.stringify({ content: `Report intake paused: ${message}.` }),
    }).then(r => r.body?.cancel()).catch(() => {}));
  }
  return error(503, message, 3600);
}

async function internal(request, env, url) {
  if (!await authorized(request, env)) return missing();
  const followup = await internalFollowup(request, env, url);
  if (followup) return followup;
  if (request.method === 'GET' && url.pathname === '/internal/reports') {
    const raw = url.searchParams.get('limit') ?? '50';
    if (!/^[0-9]+$/.test(raw) || Number(raw) < 1 || Number(raw) > 200) return error(400, 'Invalid limit');
    const rows = await env.DB.prepare("SELECT * FROM reports WHERE json_extract(report_json, '$.consent.choice') != 'file' OR object_key IS NOT NULL ORDER BY received, report_id LIMIT ?").bind(Number(raw)).all();
    return json(200, rows.results.map(r => ({ ...JSON.parse(r.report_json), received: r.received,
      stored_size: r.stored_size, stored_sha256: r.stored_sha256 })));
  }
  const match = /^\/internal\/reports\/([a-f0-9]{16,64})(\/bundle)?$/.exec(url.pathname);
  if (!match || !((request.method === 'GET' && match[2]) || (request.method === 'DELETE' && !match[2]))) return missing();
  const row = await env.DB.prepare('SELECT * FROM reports WHERE report_id = ?').bind(match[1]).first();
  if (!row) return missing();
  if (request.method === 'DELETE') {
    const session = await env.DB.prepare('SELECT * FROM file_sessions WHERE report_id = ?').bind(row.report_id).first();
    if (session && session.state !== 'completed') return error(409, 'Upload in progress');
    if (row.object_key) await env.BUNDLES.delete(row.object_key);
    await env.DB.batch([
      // Completed file bytes are accounted for by the reservation, not the intake row.
      env.DB.prepare('UPDATE reports SET stored_size = 0 WHERE report_id = ? AND EXISTS (SELECT 1 FROM file_sessions WHERE report_id = ?)').bind(row.report_id, row.report_id),
      env.DB.prepare('DELETE FROM file_sessions WHERE report_id = ?').bind(row.report_id),
      env.DB.prepare('DELETE FROM reports WHERE report_id = ?').bind(row.report_id),
    ]);
    return json(200, { report_id: row.report_id, deleted: true });
  }
  if (!row.object_key) return missing();
  const object = await env.BUNDLES.get(row.object_key);
  if (!object) return missing();
  return new Response(object.body, { headers: { 'Content-Type': 'application/octet-stream',
    'Content-Disposition': 'attachment; filename="bundle"', 'Cache-Control': 'no-store' } });
}

async function upload(request, env, ctx) {
  if (env.REPORTS_ENABLED !== '1') return error(503, 'Reports unavailable', 3600);
  if (!(await env.RATE_LIMITER.limit({ key: request.headers.get('CF-Connecting-IP') || 'unknown' })).success)
    return error(429, 'Too many reports', 3600);
  const hour = Math.floor(Date.now() / 3600000);
  const ipHash = [...new Uint8Array(await crypto.subtle.digest('SHA-256', new TextEncoder().encode(
    `${hour}:${request.headers.get('CF-Connecting-IP') || 'unknown'}`)))].map(b => b.toString(16).padStart(2, '0')).join('');
  const allowed = await env.DB.prepare(`INSERT INTO ip_limits VALUES (?, ?, 1)
    ON CONFLICT(key) DO UPDATE SET count = count + 1 WHERE count < 5 RETURNING count`).bind(ipHash, hour).all();
  await env.DB.prepare('DELETE FROM ip_limits WHERE hour < ?').bind(hour).run();
  if (!allowed.results.length) return error(429, 'Too many reports', 3600);
  const length = request.headers.get('Content-Length');
  if (length !== null && (!/^\d+$/.test(length) || !Number.isSafeInteger(Number(length)))) return error(400, 'Invalid length');
  if (Number(length) > MAX) return error(413, 'Report too large');
  if (!/^multipart\/form-data\s*;(?:[^;]*;)*\s*boundary=/i.test(request.headers.get('Content-Type') || '')) return error(400, 'Invalid multipart body');
  // Bound all bytes before invoking the multipart parser, including chunked requests.
  const chunks = [];
  let size = 0;
  if (!request.body) return error(400, 'Missing body');
  const reader = request.body.getReader();
  while (true) {
    const { done, value } = await reader.read();
    if (done) break;
    size += value.byteLength;
    if (size > MAX) { await reader.cancel(); return error(413, 'Report too large'); }
    chunks.push(value);
  }
  let form, report;
  try {
    form = await new Response(new Blob(chunks), { headers: { 'Content-Type': request.headers.get('Content-Type') } }).formData();
    const entries = [...form.entries()];
    if (entries.length < 1 || entries.length > 2 || entries[0][0] !== 'report'
      || (entries.length === 2 && entries[1][0] !== 'bundle')) return error(400, 'Invalid parts');
    const part = form.get('report');
    if (typeof part !== 'string' && part.size > 16 * 1024) return error(413, 'Report too large');
    const text = typeof part === 'string' ? part : await part.text();
    if (new TextEncoder().encode(text).byteLength > 16 * 1024) return error(413, 'Report too large');
    report = JSON.parse(text);
  } catch { return error(400, 'Invalid report'); }
  const bundle = form.get('bundle');
  if (!valid(report, bundle !== null)) return error(400, 'Invalid report');
  let bytes = null;
  if (bundle !== null) {
    if (typeof bundle === 'string' || !['application/zip', 'application/gzip'].includes(bundle.type)) return error(400, 'Invalid bundle');
    bytes = new Uint8Array(await bundle.arrayBuffer());
    const zip = bytes[0] === 0x50 && bytes[1] === 0x4b && ((bytes[2] === 3 && bytes[3] === 4) || (bytes[2] === 5 && bytes[3] === 6) || (bytes[2] === 7 && bytes[3] === 8));
    const gzip = bytes[0] === 0x1f && bytes[1] === 0x8b && bytes[2] === 8;
    if (!(bundle.type === 'application/zip' ? zip : gzip) || bytes.length !== report.bundle_size) return error(400, 'Invalid bundle');
    const digest = [...new Uint8Array(await crypto.subtle.digest('SHA-256', bytes))].map(b => b.toString(16).padStart(2, '0')).join('');
    if (digest !== report.bundle_sha256) return error(400, 'Invalid checksum');
  }
  const reportHash = await sha(JSON.stringify(canonical(report)));
  const previous = await env.DB.prepare('SELECT * FROM receipts WHERE report_id = ?').bind(report.report_id).first();
  const same = row => row.report_hash === reportHash;
  if (previous) return same(previous) ? receipt(200, previous, env) : error(409, 'Report already exists');
  const now = Math.floor(Date.now() / 1000);
  const storedSize = bytes?.length ?? 0;
  const limit = Number(env.STORAGE_LIMIT_BYTES ?? 9 * 1024 ** 3);
  if (!Number.isSafeInteger(limit) || limit <= 0) return error(503, 'Reports unavailable', 3600);
  const key = bytes ? `${report.report_id}/${crypto.randomUUID()}` : null;
  if (bytes) await env.BUNDLES.put(key, bytes);
  let result;
  try {
    const intake = env.DB.prepare(`INSERT OR IGNORE INTO reports
      SELECT ?, ?, ?, ?, ?, ? WHERE
      NOT EXISTS (SELECT 1 FROM receipts WHERE report_id = ?) AND
      (SELECT total FROM storage WHERE id = 1) < ? AND
      (SELECT total FROM storage WHERE id = 1) + ? <= ? AND
      COALESCE((SELECT reports FROM daily WHERE day = date(?, 'unixepoch')), 0) < 200 AND
      COALESCE((SELECT bytes FROM daily WHERE day = date(?, 'unixepoch')), 0) + ? <= ?
      RETURNING *`).bind(report.report_id, JSON.stringify(report), now, storedSize, report.bundle_sha256 ?? null, key,
        report.report_id, limit * 0.9, storedSize, limit * 0.9, now, now, storedSize, DAILY_BYTES);
    const batch = await env.DB.batch([
      intake,
      env.DB.prepare(`INSERT OR IGNORE INTO claims (report_id, claim_hash, received, upload_expires)
        SELECT report_id, json_extract(report_json, '$.claim_hash'), received, ? FROM reports
        WHERE report_id = ? AND NOT EXISTS (SELECT 1 FROM receipts WHERE report_id = ?)`)
        .bind(now + 86400, report.report_id, report.report_id),
      env.DB.prepare(`INSERT OR IGNORE INTO receipts SELECT report_id, ?, received FROM reports WHERE report_id = ?`)
        .bind(reportHash, report.report_id),
      env.DB.prepare("UPDATE reports SET report_json = json_remove(report_json, '$.claim_hash') WHERE report_id = ?").bind(report.report_id),
    ]);
    result = batch[0];
  } catch (e) { if (key) await env.BUNDLES.delete(key); throw e; }
  if (result.results.length) return receipt(201, result.results[0], env);
  if (key) await env.BUNDLES.delete(key);
  const raced = await env.DB.prepare('SELECT * FROM receipts WHERE report_id = ?').bind(report.report_id).first();
  if (raced) return same(raced) ? receipt(200, raced, env) : error(409, 'Report already exists');
  return refusal(env, ctx, 'Storage or daily limit reached');
}

const nowSeconds = () => Math.floor(Date.now() / 1000);
const sha = async text => [...new Uint8Array(await crypto.subtle.digest('SHA-256', new TextEncoder().encode(text)))].map(b => b.toString(16).padStart(2, '0')).join('');
async function constantEqual(a, b) {
  const x = await sha(a), y = await sha(b);
  let diff = 0;
  for (let i = 0; i < x.length; i++) diff |= x.charCodeAt(i) ^ y.charCodeAt(i);
  return diff === 0;
}
async function shortCode(hash) {
  const bytes = new Uint8Array(await crypto.subtle.digest('SHA-256', new TextEncoder().encode(`claim-code:${hash}`)));
  const alphabet = 'ABCDEFGHIJKLMNOPQRSTUVWXYZ234567';
  let bits = 0, value = 0, result = '';
  for (const byte of bytes) {
    value = (value << 8) | byte; bits += 8;
    while (bits >= 5) { bits -= 5; result += alphabet[(value >>> bits) & 31]; }
    if (result.length >= 10) return result.slice(0, 10);
  }
}
async function boundedBytes(request, max, expected) {
  const length = request.headers.get('Content-Length');
  if (length !== null && (!/^\d+$/.test(length) || Number(length) > max)) return null;
  if (expected !== undefined && length !== null && Number(length) !== expected) return null;
  const chunks = []; let total = 0;
  if (!request.body) return null;
  const reader = request.body.getReader();
  while (true) {
    const { value, done } = await reader.read();
    if (done) break;
    total += value.length;
    if (total > max || (expected !== undefined && total > expected)) { await reader.cancel(); return null; }
    chunks.push(value);
  }
  if (expected !== undefined && total !== expected) return null;
  return new Blob(chunks);
}
async function smallJson(request) {
  const body = await boundedBytes(request, 16 * 1024);
  if (!body) return null;
  try { return JSON.parse(await body.text()); } catch { return null; }
}
async function publicReport(request, env, ctx, url) {
  const match = /^\/api\/reports\/([a-f0-9]{16,64})(.*)$/.exec(url.pathname);
  const [id, path] = [match[1], match[2]];
  if (!((request.method === 'POST' && ['/file', '/file/complete'].includes(path))
    || (request.method === 'PUT' && /^\/file\/parts\/\d+$/.test(path)))) return missing();
  const row = await env.DB.prepare('SELECT * FROM claims WHERE report_id = ?').bind(id).first();
  const bearer = /^Bearer ([A-Za-z0-9_-]{43})$/.exec(request.headers.get('Authorization') || '');
  const hash = await sha(bearer?.[1] || '');
  if (!await constantEqual(hash, row?.upload_secret_hash || 'missing') || !row || !bearer || row.upload_used || row.upload_expires <= nowSeconds()) return missing();
  return fileRequest(request, env, ctx, id, path, row);
}

async function internalFollowup(request, env, url) {
  const match = /^\/internal\/reports\/([a-f0-9]{16,64})\/(claim|all)$/.exec(url.pathname);
  if (!match) return null;
  const [id, action] = [match[1], match[2]];
  const row = await env.DB.prepare('SELECT * FROM claims WHERE report_id = ?').bind(id).first();
  if (!row && action !== 'all') return missing();
  if (action === 'all' && request.method === 'DELETE') {
    if (!row && !await env.DB.prepare('SELECT report_id FROM receipts WHERE report_id = ?').bind(id).first()) return missing();
    const session = await env.DB.prepare('SELECT * FROM file_sessions WHERE report_id = ?').bind(id).first();
    if (session) {
      await env.DB.prepare('UPDATE reports SET stored_size = 0 WHERE report_id = ?').bind(id).run();
      await abortFile(env, session, true);
    }
    const report = await env.DB.prepare('SELECT object_key FROM reports WHERE report_id = ?').bind(id).first();
    if (report?.object_key) await env.BUNDLES.delete(report.object_key);
    await env.DB.batch([
      env.DB.prepare('DELETE FROM reports WHERE report_id = ?').bind(id),
      env.DB.prepare('DELETE FROM claims WHERE report_id = ?').bind(id),
      env.DB.prepare('DELETE FROM receipts WHERE report_id = ?').bind(id),
    ]);
    return json(200, { deleted: true });
  }
  if (action !== 'claim' || request.method !== 'POST') return missing();
  const body = await smallJson(request);
  if (action === 'claim') {
    const validCode = exact(body, ['code']) && typeof body.code === 'string'
      && await constantEqual(body.code, await shortCode(row.claim_hash));
    if (validCode) {
      // The row stays: it may still hold the upload secret for a whole file.
      const used = await env.DB.prepare('UPDATE claims SET code_used = 1 WHERE report_id = ? AND code_used = 0 AND code_tries < 5 RETURNING report_id').bind(id).all();
      if (!used.results.length) return missing();
      return json(200, { claimed: true });
    }
    await env.DB.prepare('UPDATE claims SET code_tries = MIN(code_tries + 1, 5) WHERE report_id = ?').bind(id).run();
    return missing();
  }
  return missing();
}

const PART_SIZE = 50 * 1024 ** 2;
const FILE_MAX = 1536 * 1024 ** 2;
async function abortFile(env, session, removeCompleted = false) {
  if (session.state === 'completed') {
    if (!removeCompleted) return;
    await env.BUNDLES.delete(session.object_key);
  } else {
    const locked = await env.DB.prepare(`UPDATE file_sessions SET state = 'aborting'
      WHERE report_id = ? AND object_key = ? AND state != 'completed' RETURNING report_id`)
      .bind(session.report_id, session.object_key).all();
    if (!locked.results.length) return;
    if (session.upload_id) await env.BUNDLES.resumeMultipartUpload(session.object_key, session.upload_id).abort();
    // Also remove an object completed just before an expiry won the D1 lock.
    await env.BUNDLES.delete(session.object_key);
  }
  await env.DB.prepare('DELETE FROM file_sessions WHERE report_id = ? AND object_key = ?').bind(session.report_id, session.object_key).run();
}
async function finalizeFile(env, session) {
  const results = await env.DB.batch([
    env.DB.prepare("UPDATE file_sessions SET state = 'completed' WHERE report_id = ? AND object_key = ? AND state = 'completing' RETURNING report_id")
      .bind(session.report_id, session.object_key),
    env.DB.prepare(`UPDATE claims SET upload_used = 1, upload_secret_hash = NULL WHERE report_id = ? AND EXISTS
      (SELECT 1 FROM file_sessions WHERE report_id = ? AND object_key = ? AND state = 'completed')`)
      .bind(session.report_id, session.report_id, session.object_key),
    // The reservation owns storage accounting until the pull deletes it.
    env.DB.prepare(`UPDATE reports SET object_key = ?, stored_size = ?, stored_sha256 = ?,
      report_json = json_set(report_json, '$.kind', 'file', '$.bundle_size', ?, '$.bundle_sha256', ?)
      WHERE report_id = ? AND EXISTS (SELECT 1 FROM file_sessions WHERE report_id = ? AND object_key = ? AND state = 'completed')`)
      .bind(session.object_key, session.size, session.sha256, session.size, session.sha256, session.report_id, session.report_id, session.object_key),
  ]);
  return results[0].results.length > 0;
}
async function expireFiles(env) {
  const rows = await env.DB.prepare("SELECT * FROM file_sessions WHERE expires <= ? AND state != 'completed'").bind(nowSeconds()).all();
  for (const session of rows.results) {
    try { await abortFile(env, session); } catch { /* Keep reservation until a later cron can retry. */ }
  }
  await env.DB.batch([
    // A whole file that never came: what we did receive is the summary, so it can be pulled.
    env.DB.prepare(`UPDATE reports SET report_json = json_set(report_json, '$.consent.choice', 'summary')
      WHERE json_extract(report_json, '$.consent.choice') = 'file' AND object_key IS NULL
      AND report_id IN (SELECT report_id FROM claims WHERE upload_expires <= ? AND upload_used = 0)
      AND report_id NOT IN (SELECT report_id FROM file_sessions)`).bind(nowSeconds()),
    env.DB.prepare('UPDATE claims SET upload_secret_hash = NULL WHERE upload_expires <= ?').bind(nowSeconds()),
    env.DB.prepare('DELETE FROM claims WHERE received <= ? OR (code_used = 1 AND upload_secret_hash IS NULL)').bind(nowSeconds() - 90 * 86400),
    env.DB.prepare('DELETE FROM receipts WHERE received <= ? AND NOT EXISTS (SELECT 1 FROM reports WHERE reports.report_id = receipts.report_id)').bind(nowSeconds() - 90 * 86400),
  ]);
}
async function uploadExactPart(upload, part, request, expected) {
  const length = request.headers.get('Content-Length');
  if (!request.body || (length !== null && (!/^\d+$/.test(length) || Number(length) !== expected)))
    return { badSize: true };
  // R2 requires a known-length stream. Stream into it without buffering a 50 MiB part.
  const stream = new FixedLengthStream(expected);
  const writer = stream.writable.getWriter();
  const reader = request.body.getReader();
  let total = 0, badSize = false;
  const pump = async () => {
    try {
      while (true) {
        const { value, done } = await reader.read();
        if (done) break;
        total += value.byteLength;
        if (total > expected) { badSize = true; await reader.cancel(); throw new Error('Invalid size'); }
        await writer.write(value);
      }
      if (total !== expected) { badSize = true; throw new Error('Invalid size'); }
      await writer.close();
    } catch (error) {
      await writer.abort(error).catch(() => {});
      throw error;
    }
  };
  const [sent, stored] = await Promise.allSettled([pump(), upload.uploadPart(part, stream.readable)]);
  return { badSize, result: sent.status === 'fulfilled' && stored.status === 'fulfilled' ? stored.value : null };
}
async function fileRequest(request, env, ctx, id, path, claim) {
  if (env.REPORTS_ENABLED !== '1') return error(503, 'Reports unavailable', 3600);
  let session = await env.DB.prepare('SELECT * FROM file_sessions WHERE report_id = ?').bind(id).first();
  if (session && session.expires <= nowSeconds() && session.state !== 'completed') { await abortFile(env, session); session = null; }
  if (path === '/file') {
    if (claim.upload_used) return error(409, 'File already received');
    if (session) return error(409, 'Upload already started');
    const report = await env.DB.prepare('SELECT report_json FROM reports WHERE report_id = ?').bind(id).first();
    if (!report || JSON.parse(report.report_json).consent.choice !== 'file') return error(400, 'File consent required');
    const body = await smallJson(request);
    if (!exact(body, ['size', 'sha256']) || !Number.isSafeInteger(body.size) || body.size < 1 || body.size > FILE_MAX
      || typeof body.sha256 !== 'string' || !/^[a-f0-9]{64}$/.test(body.sha256)) return error(body?.size > FILE_MAX ? 413 : 400, 'Invalid file');
    if (!(await env.FILE_LIMITER.limit({ key: request.headers.get('CF-Connecting-IP') || 'unknown' })).success)
      return error(429, 'Too many uploads', 86400);
    // Separate daily IP counter; no raw IP is retained.
    const day = new Date().toISOString().slice(0, 10);
    const hour = Math.floor(Date.now() / 3600000);
    const ipKey = await sha(`file:${day}:${request.headers.get('CF-Connecting-IP') || 'unknown'}`);
    const rate = await env.DB.prepare(`INSERT INTO ip_limits VALUES (?, ?, 1) ON CONFLICT(key)
      DO UPDATE SET count = count + 1 WHERE count < 2 RETURNING count`).bind(ipKey, hour + 24).all();
    if (!rate.results.length) return error(429, 'Too many uploads', 86400);
    const limit = Number(env.STORAGE_LIMIT_BYTES ?? 9 * 1024 ** 3);
    if (!Number.isSafeInteger(limit) || limit <= 0) return error(503, 'Reports unavailable', 3600);
    const expires = nowSeconds() + 3600;
    const objectKey = `${id}/file/${crypto.randomUUID()}`;
    const reserved = await env.DB.prepare(`INSERT OR IGNORE INTO file_sessions (report_id, object_key, size, sha256, expires, day)
      SELECT ?, ?, ?, ?, ?, ? WHERE (SELECT total FROM storage WHERE id = 1) < ?
      AND (SELECT total FROM storage WHERE id = 1) + ? <= ?
      AND COALESCE((SELECT bytes FROM daily WHERE day = ?), 0) + ? <= ?
      AND EXISTS (SELECT 1 FROM claims WHERE report_id = ? AND upload_used = 0)
      AND EXISTS (SELECT 1 FROM reports WHERE report_id = ?) RETURNING *`)
      .bind(id, objectKey, body.size, body.sha256, expires, day, limit * 0.9, body.size, limit * 0.9, day, body.size, DAILY_BYTES, id, id).all();
    if (!reserved.results.length) {
      const raced = await env.DB.prepare('SELECT report_id FROM file_sessions WHERE report_id = ?').bind(id).first();
      return raced ? error(409, 'Upload already started') : refusal(env, ctx, 'Storage or daily limit reached');
    }
    try {
      const upload = await env.BUNDLES.createMultipartUpload(objectKey);
      await env.DB.prepare("UPDATE file_sessions SET upload_id = ?, state = 'open' WHERE report_id = ?").bind(upload.uploadId, id).run();
    } catch {
      await env.DB.prepare('DELETE FROM file_sessions WHERE report_id = ?').bind(id).run();
      return error(503, 'Reports unavailable', 3600);
    }
    return json(201, { part_size: PART_SIZE, expires });
  }
  if (!session) return missing();
  if (session.state === 'completed') return error(409, 'File already received');
  if (session.state === 'completing' && path === '/file/complete') {
    const object = await env.BUNDLES.head(session.object_key);
    if (object && object.size === session.size && await finalizeFile(env, session))
      return json(201, { report_id: id, received: claim.received });
  }
  if (session.state !== 'open') return error(409, 'Upload unavailable');
  const upload = env.BUNDLES.resumeMultipartUpload(session.object_key, session.upload_id);
  if (path.startsWith('/file/parts/')) {
    const part = Number(path.slice('/file/parts/'.length));
    const count = Math.ceil(session.size / PART_SIZE);
    if (!Number.isSafeInteger(part) || part < 1 || part > count) return error(400, 'Invalid part');
    const expected = part === count ? session.size - (count - 1) * PART_SIZE : PART_SIZE;
    const locked = await env.DB.prepare(`INSERT OR IGNORE INTO file_parts (report_id, part) SELECT ?, ?
      WHERE EXISTS (SELECT 1 FROM file_sessions WHERE report_id = ? AND state = 'open') RETURNING part`).bind(id, part, id).all();
    if (!locked.results.length) return error(409, 'Part already received');
    try {
      const uploaded = await uploadExactPart(upload, part, request, expected);
      if (!uploaded.result) {
        await env.DB.prepare('DELETE FROM file_parts WHERE report_id = ? AND part = ?').bind(id, part).run();
        return uploaded.badSize ? error(400, 'Invalid part size') : error(503, 'Reports unavailable', 3600);
      }
      await env.DB.prepare('UPDATE file_parts SET etag = ? WHERE report_id = ? AND part = ?').bind(uploaded.result.etag, id, part).run();
    } catch {
      await env.DB.prepare('DELETE FROM file_parts WHERE report_id = ? AND part = ?').bind(id, part).run();
      return error(503, 'Reports unavailable', 3600);
    }
    return json(200, { part });
  }
  const parts = await env.DB.prepare('SELECT part, etag FROM file_parts WHERE report_id = ? ORDER BY part').bind(id).all();
  if (parts.results.length !== Math.ceil(session.size / PART_SIZE) || parts.results.some(p => !p.etag)) return error(400, 'Missing parts');
  const locked = await env.DB.prepare("UPDATE file_sessions SET state = 'completing' WHERE report_id = ? AND state = 'open' RETURNING report_id").bind(id).all();
  if (!locked.results.length) return error(409, 'Upload unavailable');
  try {
    await upload.complete(parts.results.map(p => ({ partNumber: p.part, etag: p.etag })));
  } catch {
    await env.DB.prepare("UPDATE file_sessions SET state = 'open' WHERE report_id = ?").bind(id).run();
    return error(503, 'Reports unavailable', 3600);
  }
  if (!await finalizeFile(env, session)) {
    await env.BUNDLES.delete(session.object_key);
    return missing();
  }
  return json(201, { report_id: id, received: claim.received });
}

export default {
  async scheduled(_event, env, ctx) {
    ctx.waitUntil(expireFiles(env));
  },
  async fetch(request, env, ctx) {
    try {
      const url = new URL(request.url);
      if (/^\/api\/reports\/[a-f0-9]{16,64}(?:\/.*)?$/.test(url.pathname)) return await publicReport(request, env, ctx, url);
      if (url.pathname.startsWith('/internal/')) return await internal(request, env, url);
      if (request.method !== 'POST' || url.pathname !== '/api/reports') return missing();
      return await upload(request, env, ctx);
    } catch { return error(503, 'Reports unavailable', 3600); }
  },
};
