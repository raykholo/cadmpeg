import { codecCodes } from "./telemetry-codes.js";

// Four daily sends plus room for clock skew and catch-up attempts.
const REQUESTS_PER_ID_DAY = 6;
// Edge location counters bound traffic without identifying clients.
const REQUESTS_PER_LOCATION_MINUTE = 60;
// Raw reports expire while anonymous aggregates remain.
const RAW_RETENTION_DAYS = 30;
// Accept and recompute today plus the previous seven UTC days.
const RECOMPUTE_DAYS = 8;
// Keep the current day and seven previous days of budget counters.
const COUNTER_HISTORY_DAYS = 7;
// The report contract caps the streamed body at 32 KiB.
const MAX_BODY_BYTES = 32 * 1024;
const DAY_MS = 86400000;

// Only fixed catalog values enter storage. No request tracing or payload logging.
const formats = new Set([
  "inventor_part", "inventor_assembly", "fusion_archive", "fusion_multi_document",
  "solidworks_part", "solidworks_assembly", "freecad_document", "catia_part",
  "creo_part", "nx_part", "creo_view", "rhino", "acis", "step", "iges",
  "unclassified_part", "unknown", "onshape",
]);
const codes = new Set([
  "wire", "face-pick-missed", "target-absent", "unwritable-body", "other", "redundant-face",
].map((code) => `dutchman/appearance.${code}`));
for (const code of codecCodes) codes.add(code);
const sizes = new Set(["0-1MiB", "1MiB-10MiB", "10MiB-100MiB", "100MiB-1GiB", "1GiB+"]);
const times = new Set(["0-100ms", "100ms-1s", "1s-10s", "10s-1m", "1m-10m", "10m+"]);
const metricFields = [["loss_codes", codes], ["size_bytes", sizes], ["elapsed_ms", times]];
const locations = new Map(); // Best effort: a location can have multiple isolates.

const isUuid = (value) => typeof value === "string" &&
  /^[0-9a-f]{8}-[0-9a-f]{4}-4[0-9a-f]{3}-[89ab][0-9a-f]{3}-[0-9a-f]{12}$/i.test(value);
const isRelease = (value) => typeof value === "string" && value.length <= 64 &&
  /^\d+\.\d+\.\d+(?:-[0-9A-Za-z.-]+)?(?:\+[0-9A-Za-z.-]+)?$/.test(value);
const isObject = (value) => value !== null && typeof value === "object" && !Array.isArray(value);
const isCount = (value) => Number.isInteger(value) && value >= 0 && value <= 1000000;
const utcDay = (now, offset = 0) => new Date(now - offset * DAY_MS).toISOString().slice(0, 10);

function requireFields(value, keys) {
  if (!isObject(value) || Object.keys(value).length !== keys.length ||
      keys.some((key) => !Object.hasOwn(value, key))) throw Error();
}
function validateBuckets(row, metrics, rowKey) {
  for (const [field, allowed] of metricFields) {
    const counts = row[field];
    if (!isObject(counts) ||
        Object.keys(counts).length > (field === "loss_codes" ? 128 : allowed.size) ||
        Object.entries(counts).some(([key, count]) =>
          (field === "loss_codes"
            ? !/^[a-z0-9_-]+\/[a-z0-9_.-]{1,80}$/.test(key)
            : !allowed.has(key)) || !isCount(count) || count > row.conversions) ||
        (field !== "loss_codes" &&
          Object.values(counts).reduce((sum, count) => sum + count, 0) > row.conversions))
      throw Error();
    for (const [key, count] of Object.entries(counts))
      metrics[`${rowKey}|${field}|${key}`] = count;
  }
}
export function validate(report, now = Date.now()) {
  requireFields(report, [
    "v", "install_id", "day", "version", "os", "arch", "modules", "solidcraft_version", "counts",
  ]);
  const days = Array.from({ length: RECOMPUTE_DAYS }, (_, offset) => utcDay(now, offset));
  if (report.v !== 1 || !isUuid(report.install_id) || !days.includes(report.day) ||
      !isRelease(report.version) || !["windows", "macos", "linux", "freebsd"].includes(report.os) ||
      !["x86_64", "aarch64", "x86", "arm"].includes(report.arch) || !isObject(report.modules) ||
      Object.entries(report.modules).some(([name, version]) => name !== "electronics" || !isRelease(version)) ||
      !(report.solidcraft_version === null || isRelease(report.solidcraft_version)) ||
      !Array.isArray(report.counts) || report.counts.length > 256) throw Error();
  const metrics = {};
  const normalized = new Map();
  const seen = new Set();
  for (const row of report.counts) {
    requireFields(row, ["format", "entry_point", "outcome", "conversions", "loss_codes", "size_bytes", "elapsed_ms"]);
    const key = [row.format, row.entry_point, row.outcome].join("|");
    if (typeof row.format !== "string" || !/^[a-z0-9_]{1,40}$/.test(row.format) ||
        !["app", "cli", "sync", "fusion_export", "onshape"].includes(row.entry_point) ||
        !["full_history", "partial", "geometry_only", "refused", "failed"].includes(row.outcome) ||
        !isCount(row.conversions) || seen.has(key)) throw Error();
    seen.add(key);
    validateBuckets(row, {}, key);
    const accepted = {
      ...row,
      format: formats.has(row.format) ? row.format : "unknown",
      loss_codes: Object.fromEntries(Object.entries(row.loss_codes).filter(([code]) => codes.has(code))),
      size_bytes: { ...row.size_bytes },
      elapsed_ms: { ...row.elapsed_ms },
    };
    const normalizedKey = [accepted.format, accepted.entry_point, accepted.outcome].join("|");
    const previous = normalized.get(normalizedKey);
    if (previous) {
      previous.conversions += accepted.conversions;
      for (const [field] of metricFields)
        for (const [bucket, count] of Object.entries(accepted[field]))
          previous[field][bucket] = (previous[field][bucket] || 0) + count;
    } else {
      normalized.set(normalizedKey, accepted);
    }
  }
  // Merging future formats must still respect every per-row count/bucket cap.
  for (const [key, row] of normalized) {
    if (!isCount(row.conversions)) throw Error();
    metrics[key] = row.conversions;
    validateBuckets(row, metrics, key);
  }
  report.counts = [...normalized.values()];
  return metrics;
}
function reply(status, text = "") {
  return new Response(status === 204 ? null : text, {
    status,
    headers: { "Content-Type": "text/plain; charset=utf-8", "Cache-Control": "no-store" },
  });
}
async function tokensEqual(left, right) {
  const digest = async (text) => new Uint8Array(
    await crypto.subtle.digest("SHA-256", new TextEncoder().encode(text)),
  );
  const [leftHash, rightHash] = await Promise.all([digest(left), digest(right)]);
  let difference = 0;
  for (let index = 0; index < leftHash.length; index++)
    difference |= leftHash[index] ^ rightHash[index];
  return difference === 0;
}
async function readBody(request) {
  const reader = request.body?.getReader();
  if (!reader) throw 400;
  const chunks = [];
  let length = 0;
  for (;;) {
    const { done, value } = await reader.read();
    if (done) break;
    length += value.length;
    if (length > MAX_BODY_BYTES) {
      await reader.cancel();
      throw 413;
    }
    chunks.push(value);
  }
  const bytes = new Uint8Array(length);
  let offset = 0;
  for (const chunk of chunks) {
    bytes.set(chunk, offset);
    offset += chunk.length;
  }
  try {
    return JSON.parse(new TextDecoder("utf-8", { fatal: true }).decode(bytes));
  } catch {
    throw 400;
  }
}
async function reserveBudget(db, day, limit) {
  const reservation = await db.prepare(`
    INSERT INTO budget(day,n)
    VALUES (?,1)
    ON CONFLICT(day) DO UPDATE SET n=n+1
    WHERE n < ?
    RETURNING n
  `).bind(day, limit).first();
  return !!reservation;
}
function locationLimited(request, now) {
  const minute = Math.floor(now / 60000);
  const colo = request.cf?.colo || "unknown";
  if (locations.size > 512) locations.clear();
  const previous = locations.get(colo);
  const slot = previous?.minute === minute ? previous : { minute, count: 0 };
  locations.set(colo, slot);
  return ++slot.count > REQUESTS_PER_LOCATION_MINUTE;
}
function storageLimitReached(error) {
  // Match the local ceiling trigger and explicit D1/SQLite capacity errors only.
  const message = error?.message || "";
  return /^(?:D1_ERROR:\s*)?storage budget(?:: SQLITE_CONSTRAINT(?:_TRIGGER)?)?$/i.test(message) ||
    /\b(?:database or disk is full|database is full|SQLITE_FULL)\b/i.test(message) ||
    /\b(?:D1_ERROR:\s*)?Exceeded maximum database size\b/i.test(message);
}
function weeklyTotals(rows) {
  const totals = new Map();
  for (const row of rows) {
    const total = totals.get(row.format) || {
      format: row.format, conversions: 0, failing_conversions: 0, codes: {},
    };
    totals.set(row.format, total);
    total.conversions += row.conversions;
    if (["refused", "failed"].includes(row.outcome)) {
      total.failing_conversions += row.conversions;
      for (const [code, count] of Object.entries(JSON.parse(row.loss_codes)))
        total.codes[code] = (total.codes[code] || 0) + count;
    }
  }
  return [...totals.values()].map((total) => ({
    ...total,
    codes: Object.entries(total.codes)
      .sort((left, right) => right[1] - left[1])
      .map(([code, conversions]) => ({ code, conversions })),
  }));
}
async function adminReport(db, url, now, day) {
  const weekly = url.pathname.endsWith("/weekly");
  const days = weekly ? 7 : Number(url.searchParams.get("days") || 7);
  if (!Number.isInteger(days) || days < 1 || days > 366) return reply(400, "invalid");
  const rows = (await db.prepare(`
    SELECT * FROM aggregates
    WHERE day >= ? AND day <= ?
    ORDER BY day,format,entry_point,outcome
  `).bind(utcDay(now, days - 1), day).all()).results;
  const data = weekly ? { formats: weeklyTotals(rows) } : {
    days,
    rows: rows.map((row) => ({
      ...row,
      loss_codes: JSON.parse(row.loss_codes),
      size_bytes: JSON.parse(row.size_bytes),
      elapsed_ms: JSON.parse(row.elapsed_ms),
    })),
  };
  return Response.json({ unverified: true, ...data }, { headers: { "Cache-Control": "no-store" } });
}
export async function telemetry(request, env, now = Date.now()) {
  const url = new URL(request.url);
  const path = url.pathname;
  const db = env.TELEMETRY_DB;
  if (!["/telemetry/v1/report", "/telemetry/v1/admin/summary", "/telemetry/v1/admin/weekly"].includes(path))
    return reply(404, "not found");
  const admin = path.includes("/admin/");
  if (request.method !== (admin ? "GET" : "POST")) return reply(405, "method");
  if (admin) {
    if (!env.TELEMETRY_ADMIN_TOKEN) return reply(503, "paused");
    if (!await tokensEqual(request.headers.get("Authorization") || "", `Bearer ${env.TELEMETRY_ADMIN_TOKEN}`))
      return reply(401, "unauthorized");
  }
  if (!db) return reply(503, "paused");
  // Reserve five row-write units per ingestion request (budget, ID, raw and cleanup headroom).
  const limit = Number(env.TELEMETRY_DAILY_BUDGET || 16000);
  if (!Number.isSafeInteger(limit) || limit < 1) return reply(503, "paused");
  const day = utcDay(now);
  if (!admin) {
    const colo = request.cf?.colo || "unknown";
    if (env.TELEMETRY_EDGE_LIMITER &&
        !(await env.TELEMETRY_EDGE_LIMITER.limit({ key: colo })).success) return reply(429, "limited");
    if (locationLimited(request, now)) return reply(429, "limited");
  }
  try {
    if (!await reserveBudget(db, day, limit)) return reply(503, "paused");
    if (admin) return await adminReport(db, url, now, day);
    let report;
    try {
      report = await readBody(request);
    } catch (status) {
      return reply(status, "invalid");
    }
    if (isUuid(report?.install_id)) {
      const counter = await db.prepare(`
        INSERT INTO requests(install_id,day,n)
        VALUES (?,?,1)
        ON CONFLICT(install_id,day) DO UPDATE SET n=n+1
        WHERE n<${REQUESTS_PER_ID_DAY}
        RETURNING n
      `).bind(report.install_id.toLowerCase(), day).first();
      if (!counter) return reply(429, "limited");
    }
    let metrics;
    try {
      metrics = validate(report, now);
    } catch {
      return reply(400, "invalid");
    }
    report.install_id = report.install_id.toLowerCase();
    const result = await db.prepare(`
      INSERT INTO raw(install_id,day,received_day,report,metrics)
      VALUES (?,?,?,?,?)
      ON CONFLICT(install_id,day) DO UPDATE
      SET received_day=excluded.received_day,report=excluded.report,metrics=excluded.metrics
      WHERE NOT EXISTS (
        SELECT 1 FROM json_each(raw.metrics) old
        WHERE old.value > COALESCE((
          SELECT value FROM json_each(excluded.metrics) fresh
          WHERE fresh.key=old.key
        ),0)
      )
    `).bind(report.install_id, report.day, day, JSON.stringify(report), JSON.stringify(metrics)).run();
    return result.meta.changes ? reply(204) : reply(409, "decreased");
  } catch (error) {
    if (storageLimitReached(error)) {
      // Persist capacity exhaustion only; transient failures must allow the next request.
      try {
        await db.prepare(`
          UPDATE budget
          SET n=?
          WHERE day=?
        `).bind(limit, day).run();
      } catch {}
    }
    return reply(503, "paused");
  }
}
function aggregateField(field) {
  return `(SELECT json_group_object(code,n)
    FROM (
      SELECT bucket.key code,SUM(bucket.value) n
      FROM rows row,json_each(row.value,'$.${field}') bucket
      WHERE json_extract(row.value,'$.format')=totals.format
        AND json_extract(row.value,'$.entry_point')=totals.entry_point
        AND json_extract(row.value,'$.outcome')=totals.outcome
      GROUP BY bucket.key
    ))`;
}
export async function scheduled(_event, env, now = Date.now()) {
  const db = env.TELEMETRY_DB;
  if (!db) return;
  // SQL aggregation and deletion share one D1 transaction; no raw identifiers leave D1.
  const statements = [];
  for (let offset = 0; offset < RECOMPUTE_DAYS; offset++) {
    const day = utcDay(now, offset);
    statements.push(db.prepare(`
      DELETE FROM aggregates
      WHERE day=?
    `).bind(day));
    statements.push(db.prepare(`
      WITH rows AS MATERIALIZED (
        SELECT report_row.value value
        FROM raw,json_each(raw.report,'$.counts') report_row
        WHERE raw.day=?
      ), totals AS (
        SELECT json_extract(value,'$.format') format,
          json_extract(value,'$.entry_point') entry_point,
          json_extract(value,'$.outcome') outcome,
          SUM(json_extract(value,'$.conversions')) conversions
        FROM rows
        GROUP BY 1,2,3
      )
      INSERT INTO aggregates
      SELECT ?,totals.format,totals.entry_point,totals.outcome,totals.conversions,
        ${metricFields.map(([field]) => aggregateField(field)).join(",\n        ")}
      FROM totals
    `).bind(day, day));
  }
  statements.push(
    db.prepare(`DELETE FROM raw
      WHERE day < ?`).bind(utcDay(now, RAW_RETENTION_DAYS - 1)),
    db.prepare(`DELETE FROM requests
      WHERE day < ?`).bind(utcDay(now, COUNTER_HISTORY_DAYS)),
    db.prepare(`DELETE FROM budget
      WHERE day < ?`).bind(utcDay(now, COUNTER_HISTORY_DAYS)),
  );
  await db.batch(statements);
}
