// 12-04: full-table snapshot reads used up D1's free daily row-read limit. The per-card queries must return what the
// old window queries returned, and must reach snapshots through an index, never a table scan (write_id is UNIQUE, so
// the events check already uses its automatic index; the test keeps it that way).
import { test } from "node:test";
import assert from "node:assert/strict";
import { readFileSync } from "node:fs";
import { DatabaseSync } from "node:sqlite";

const src = readFileSync(new URL("../src/worker.js", import.meta.url), "utf8");
const queries = [...src.matchAll(/"(SELECT s\.card,s\.json FROM [^"]+)"/g)].map((m) => m[1]);

function seeded() {
  const db = new DatabaseSync(":memory:");
  for (const f of ["0001_progress.sql", "0002_public_tracker.sql", "0003_linked_roles.sql"])
    db.exec(readFileSync(new URL(`../migrations/${f}`, import.meta.url), "utf8"));
  const cols = db.prepare("SELECT name FROM pragma_table_info('registrations')").all().map((r) => r.name);
  let n = 0;
  for (let k = 1; k <= 200; k++) {
    const kind = k % 7 ? "pair" : "project";
    for (const user of k % 5 ? ["u1"] : ["u1", "u2"]) {
      const row = { kind, key: String(k), discord_user_id: user, token: `t${k}${user}`, created: "2026-12-04", public: k % 3 ? 1 : 0 };
      const keys = Object.keys(row).filter((c) => cols.includes(c));
      db.prepare(`INSERT INTO registrations (${keys}) VALUES (${keys.map(() => "?")})`).run(...keys.map((c) => row[c]));
    }
    if (k % 11 === 0) continue; // a registered card with no snapshot yet
    for (let i = 0; i < 30; i++)
      db.prepare("INSERT INTO snapshots (card,stored_at,json,hash,write_id) VALUES (?,?,?,?,?)")
        .run(`${kind}:${k}`, "2026-12-04", JSON.stringify({ k, i: n }), `h${n}`, `w${n++}`);
  }
  db.prepare("INSERT INTO snapshots (card,stored_at,json,hash,write_id) VALUES ('pair:999','x','{}','h','w')").run();
  return db;
}

test("per-card snapshot queries match the old window queries", () => {
  assert.equal(queries.length, 2);
  const db = seeded();
  const [tracker, cards] = queries;
  const oldTracker = "SELECT card,json FROM (SELECT card,json,id,ROW_NUMBER() OVER (PARTITION BY card ORDER BY id DESC) AS n FROM snapshots WHERE card IN (SELECT kind || ':' || key FROM registrations WHERE public=1 OR kind='project')) WHERE n<=2 ORDER BY card,id";
  const oldCards = "SELECT card,json FROM (SELECT card,json,id,ROW_NUMBER() OVER (PARTITION BY card ORDER BY id DESC) AS n FROM snapshots WHERE card IN (SELECT kind || ':' || key FROM registrations)) WHERE n<=2 ORDER BY card,id";
  assert.deepEqual(db.prepare(tracker).all(), db.prepare(oldTracker).all());
  assert.deepEqual(db.prepare(cards).all(), db.prepare(oldCards).all());
});

test("snapshot reads go through an index, never a scan of the table", () => {
  const db = seeded();
  const scans = (sql) => db.prepare(`EXPLAIN QUERY PLAN ${sql}`).all().map((r) => r.detail)
    .filter((d) => /^SCAN s(napshots)?\b/.test(d) || d === "SCAN snapshots");
  for (const q of queries) assert.deepEqual(scans(q), [], q);
  assert.deepEqual(scans("INSERT INTO events (card,discord_user_id,milestone,numbers,at) SELECT 'c','u','m','{}','t' WHERE EXISTS (SELECT 1 FROM snapshots WHERE write_id='w1')"), []);
});
