import { DatabaseSync } from "node:sqlite";
import { readFileSync, readdirSync } from "node:fs";
export function database(directory = "../migrations/") {
  const sqlite = new DatabaseSync(":memory:");
  const migrations = new URL(directory, import.meta.url);
  for (const file of readdirSync(migrations).filter((f) => f.endsWith(".sql")).sort())
    sqlite.exec(readFileSync(new URL(file, migrations), "utf8"));
  return {
    prepare(sql) {
      const params = [];
      return {
        bind(...values) {
          params.splice(0, params.length, ...values);
          return this;
        },
        async first() {
          return sqlite.prepare(sql).get(...params) ?? null;
        },
        async all() {
          return { results: sqlite.prepare(sql).all(...params) };
        },
        async run() {
          const r = sqlite.prepare(sql).run(...params);
          return {
            success: true,
            meta: { changes: r.changes, last_row_id: r.lastInsertRowid },
          };
        },
      };
    },
    async batch(statements) {
      sqlite.exec("BEGIN");
      try {
        const results = [];
        for (const s of statements) results.push(await s.run());
        sqlite.exec("COMMIT");
        return results;
      } catch (e) {
        sqlite.exec("ROLLBACK");
        throw e;
      }
    },
    close() {
      sqlite.close();
    },
  };
}
