//! SQLite storage: volunteers, uploads, skips, redo requests and questions.

use rusqlite::{params, Connection, OptionalExtension};
use std::path::Path;

pub type Res<T> = Result<T, String>;

fn e(x: rusqlite::Error) -> String {
    format!("database: {x}")
}

pub fn now() -> i64 {
    std::time::SystemTime::now()
        .duration_since(std::time::UNIX_EPOCH)
        .map(|d| d.as_secs() as i64)
        .unwrap_or(0)
}

// Rebuild without renaming the old table, so pair_files keeps its foreign key to pairs.
fn migrate_pair_statuses(c: &Connection) -> Res<()> {
    let schema = |c: &Connection| {
        c.query_row(
            "SELECT sql FROM sqlite_master WHERE type='table' AND name='pairs'",
            [],
            |r| r.get::<_, String>(0),
        )
        .map_err(e)
    };
    if schema(c)?.contains("'public'") {
        return Ok(());
    }
    let owns_transaction = c.is_autocommit();
    if owns_transaction {
        c.execute_batch("PRAGMA foreign_keys=OFF; BEGIN IMMEDIATE;")
            .map_err(e)?;
    }
    let result = (|| {
        // Another portal copy may have migrated while this connection waited for the lock.
        let old = schema(c)?;
        if !old.contains("'public'") {
            c.execute_batch("DROP VIEW IF EXISTS discord_storage;")
                .map_err(e)?;
            let indexes = c.prepare("SELECT sql FROM sqlite_master WHERE type='index' AND tbl_name='pairs' AND sql IS NOT NULL")
                .map_err(e)?.query_map([], |r| r.get::<_, String>(0)).map_err(e)?
                .collect::<Result<Vec<_>, _>>().map_err(e)?;
            let old = if old.contains("'unknown'") {
                old
            } else {
                old.replace("'fail'", "'fail','unknown'")
            };
            // Older tables lack 'large'; those from before the public runner lack 'public'.
            let old = if old.contains("'large'") {
                old
            } else {
                old.replace("'fail'", "'fail','large'")
            };
            let new = old
                .replacen("pairs", "pairs_status_migration", 1)
                .replace("'large'", "'large','public'");
            c.execute_batch(&new).map_err(e)?;
            c.execute_batch(
                "INSERT INTO pairs_status_migration SELECT * FROM pairs;
                DROP TABLE pairs;
                ALTER TABLE pairs_status_migration RENAME TO pairs;",
            )
            .map_err(e)?;
            for index in indexes {
                c.execute_batch(&index).map_err(e)?;
            }
        }
        if owns_transaction {
            c.execute_batch("COMMIT;").map_err(e)?;
        }
        Ok(())
    })();
    if owns_transaction && result.is_err() {
        let _ = c.execute_batch("ROLLBACK;");
    }
    if owns_transaction {
        c.execute_batch("PRAGMA foreign_keys=ON;").map_err(e)?;
    }
    result
}

/// The Fixture Builder tables (`IF NOT EXISTS`), under the given names so a rebuild can fill
/// copies. A batch's `via` is bot, refile or portal; a result is ok, failed, not_scripted or
/// skipped_built (already built on this version, left out of the run; `built_in` names the
/// folder it was built in).
fn builder_ddl(batches: &str, results: &str) -> String {
    format!(
        "CREATE TABLE IF NOT EXISTS {batches}(
          id INTEGER PRIMARY KEY, volunteer_id INTEGER NOT NULL REFERENCES volunteers(id),
          flow TEXT NOT NULL, builder TEXT NOT NULL, app_version TEXT NOT NULL,
          consent TEXT NOT NULL CHECK(consent IN ('private','cc0')), consent_note TEXT,
          via TEXT NOT NULL CHECK(via IN ('bot','refile','portal','link')), origin TEXT,
          results_sha256 TEXT NOT NULL, dir TEXT NOT NULL,
          built INTEGER NOT NULL, failed INTEGER NOT NULL, not_scripted INTEGER NOT NULL,
          created INTEGER NOT NULL, skipped_built INTEGER NOT NULL DEFAULT 0);
        CREATE TABLE IF NOT EXISTS {results}(
          batch_id INTEGER NOT NULL REFERENCES builder_batches(id), recipe TEXT NOT NULL,
          status TEXT NOT NULL CHECK(status IN ('ok','failed','not_scripted','skipped_built')),
          error TEXT NOT NULL DEFAULT '', mitigations TEXT, seconds REAL, upload_id INTEGER,
          built_in TEXT, probes TEXT, probe_kept TEXT,
          kind TEXT NOT NULL DEFAULT 'model' CHECK(kind IN ('model','drawing')),
          PRIMARY KEY(batch_id, recipe, kind));"
    )
}

/// Databases made before portal uploads and skipped_built have the old CHECKs: SQLite can't
/// change a CHECK in place, so both tables are rebuilt (rows kept) when either one is old.
fn migrate_builder_tables(c: &Connection) -> Res<()> {
    let schema = |c: &Connection, name: &str| {
        c.query_row(
            "SELECT sql FROM sqlite_master WHERE type='table' AND name=?1",
            [name],
            |r| r.get::<_, String>(0),
        )
        .map_err(e)
    };
    let old = |c: &Connection| -> Res<bool> {
        Ok(!schema(c, "builder_batches")?.contains("'link'")
            || !schema(c, "builder_results")?.contains("'skipped_built'")
            || !schema(c, "builder_results")?.contains("probe_kept")
            || !schema(c, "builder_results")?.contains("kind TEXT"))
    };
    if !old(c)? {
        return Ok(());
    }
    let owns_transaction = c.is_autocommit();
    if owns_transaction {
        c.execute_batch("PRAGMA foreign_keys=OFF; BEGIN IMMEDIATE;")
            .map_err(e)?;
    }
    let result = (|| {
        // Another portal copy may have migrated while this connection waited for the lock.
        if old(c)? {
            c.execute_batch(&builder_ddl("builder_batches_new", "builder_results_new"))
                .map_err(e)?;
            let has = |table: &str, col: &str| -> Res<bool> {
                c.prepare(&format!("PRAGMA table_info({table})"))
                    .map_err(e)?
                    .query_map([], |r| r.get::<_, String>(1))
                    .map_err(e)?
                    .collect::<Result<Vec<_>, _>>()
                    .map(|v| v.iter().any(|n| n == col))
                    .map_err(e)
            };
            let skipped = if has("builder_batches", "skipped_built")? {
                "skipped_built"
            } else {
                "0"
            };
            let built_in = if has("builder_results", "built_in")? {
                "built_in"
            } else {
                "NULL"
            };
            let keep = |col: &str| -> Res<String> {
                Ok(if has("builder_results", col)? {
                    col.to_string()
                } else {
                    "NULL".to_string()
                })
            };
            let (probes, probe_kept) = (keep("probes")?, keep("probe_kept")?);
            c.execute_batch(&format!(
                "INSERT INTO builder_batches_new(id,volunteer_id,flow,builder,app_version,consent,consent_note,via,origin,results_sha256,dir,built,failed,not_scripted,created,skipped_built)
                   SELECT id,volunteer_id,flow,builder,app_version,consent,consent_note,via,origin,results_sha256,dir,built,failed,not_scripted,created,{skipped} FROM builder_batches;
                 INSERT INTO builder_results_new(batch_id,recipe,status,error,mitigations,seconds,upload_id,built_in,probes,probe_kept)
                   SELECT batch_id,recipe,status,error,mitigations,seconds,upload_id,{built_in},{probes},{probe_kept} FROM builder_results;
                 DROP TABLE builder_results;
                 DROP TABLE builder_batches;
                 ALTER TABLE builder_batches_new RENAME TO builder_batches;
                 ALTER TABLE builder_results_new RENAME TO builder_results;"
            ))
            .map_err(e)?;
        }
        if owns_transaction {
            c.execute_batch("COMMIT;").map_err(e)?;
        }
        Ok(())
    })();
    if owns_transaction && result.is_err() {
        let _ = c.execute_batch("ROLLBACK;");
    }
    if owns_transaction {
        c.execute_batch("PRAGMA foreign_keys=ON;").map_err(e)?;
    }
    result
}

// Hash the migration sources as well as the stored schema so changing migration code
// automatically invalidates the read-only fast path.
fn schema_snapshot(c: &Connection) -> Res<String> {
    use sha2::{Digest, Sha256};
    let mut hash = Sha256::new();
    for source in [
        include_str!("db.rs"),
        include_str!("reports.rs"),
        include_str!("pairs/uploader_result.rs"),
    ] {
        hash.update(source.as_bytes());
    }
    let mut stmt = c
        .prepare("SELECT type,name,tbl_name,rootpage,sql FROM sqlite_master ORDER BY type,name")
        .map_err(e)?;
    let rows = stmt
        .query_map([], |r| {
            Ok((
                r.get::<_, String>(0)?,
                r.get::<_, String>(1)?,
                r.get::<_, String>(2)?,
                r.get::<_, i64>(3)?,
                r.get::<_, Option<String>>(4)?,
            ))
        })
        .map_err(e)?;
    for row in rows {
        hash.update(serde_json::to_vec(&row.map_err(e)?).map_err(|e| e.to_string())?);
    }
    Ok(format!("{:x}", hash.finalize()))
}

fn schema_current(c: &Connection) -> Res<bool> {
    let has_settings = c
        .query_row(
            "SELECT EXISTS(SELECT 1 FROM sqlite_master WHERE type='table' AND name='settings')",
            [],
            |r| r.get::<_, bool>(0),
        )
        .map_err(e)?;
    Ok(has_settings
        && setting(c, "portal_schema_snapshot")?.as_deref() == Some(schema_snapshot(c)?.as_str()))
}

pub fn open(path: &Path) -> Res<Connection> {
    let c = Connection::open(path).map_err(e)?;
    crate::reports::register_functions(&c)?;
    c.busy_timeout(std::time::Duration::from_secs(5))
        .map_err(e)?;
    // Concurrent first opens can race to switch journal modes. SQLite may return
    // BUSY immediately for that lock upgrade even with a busy handler installed.
    let deadline = std::time::Instant::now() + std::time::Duration::from_secs(30);
    loop {
        match c.execute_batch("PRAGMA journal_mode=WAL;") {
            Ok(()) => break,
            Err(rusqlite::Error::SqliteFailure(err, _))
                if matches!(
                    err.code,
                    rusqlite::ErrorCode::DatabaseBusy | rusqlite::ErrorCode::DatabaseLocked
                ) && std::time::Instant::now() < deadline =>
            {
                std::thread::sleep(std::time::Duration::from_millis(10));
            }
            Err(err) => return Err(e(err)),
        }
    }
    c.execute_batch("PRAGMA foreign_keys=ON;").map_err(e)?;
    if schema_current(&c)? {
        finish_open(&c)?;
        return Ok(c);
    }
    c.busy_timeout(std::time::Duration::from_secs(30))
        .map_err(e)?;
    // Foreign keys must be disabled before BEGIN for the table rebuilds.
    c.execute_batch("PRAGMA foreign_keys=OFF; BEGIN IMMEDIATE;")
        .map_err(e)?;
    let result = (|| {
        // Recheck after waiting: another opener may have completed all migrations.
        if !schema_current(&c)? {
            migrate_schema(&c)?;
            set_setting(&c, "portal_schema_snapshot", &schema_snapshot(&c)?)?;
        }
        Ok(())
    })();
    if let Err(err) = result {
        let _ = c.execute_batch("ROLLBACK; PRAGMA foreign_keys=ON;");
        return Err(err);
    }
    c.execute_batch("COMMIT; PRAGMA foreign_keys=ON;")
        .map_err(e)?;
    finish_open(&c)?;
    Ok(c)
}

/// Reason on an .ipj pair that came in a bundle with Inventor models: the project file of that upload.
pub const IPJ_WITH_MODELS: &str = "Inventor project file: it travels with the Inventor models in this upload and has nothing to check on its own.";

// Data corrections apply to rows inserted since the last open as well as migrated rows.
fn finish_open(c: &Connection) -> Res<()> {
    c.busy_timeout(std::time::Duration::from_secs(5))
        .map_err(e)?;
    // #655 measures an IGES upload in SolidCraft directly. Before it, the checker evaluated cadmpeg's
    // IGES-to-STEP output, which held no solid, so an IGES pair failed with "eval failed". Check those again, once.
    if setting(c, "iges_direct_requeued")?.is_none() {
        c.execute_batch(
            "
            UPDATE pairs SET status='new',reason=NULL,metrics=NULL,losses=NULL,cadmpeg_rev=NULL,
              checked_at=NULL,checked_on=NULL,stopped_step=NULL,stopped_why=NULL
            WHERE status='fail' AND reason='eval failed' AND lower(native_ext) IN ('igs','iges');
            INSERT OR REPLACE INTO settings(key,value) VALUES('iges_direct_requeued','1');
            ",
        )
        .map_err(e)?;
    }
    for (ext, advice) in crate::formats::NO_MODEL_EXTENSIONS {
        let pending = c.query_row(
            "SELECT EXISTS(SELECT 1 FROM pairs WHERE status='new' AND bundle_id IS NULL AND note_of IS NULL AND lower(native_ext)=?1)",
            [ext],
            |r| r.get::<_, bool>(0),
        ).map_err(e)?;
        if pending {
            c.execute(
                "UPDATE pairs SET status='fail',reason=?1,updated=?2,checked_at=?2 WHERE status='new' AND bundle_id IS NULL AND note_of IS NULL AND lower(native_ext)=?3",
                params![format!("no model inside: {advice}"), now(), ext],
            ).map_err(e)?;
        }
    }
    // Bundled .ipj pairs checked before the portal knew project files say only "unknown format". Beside
    // Inventor models in the same bundle they are that upload's project file; in a bundle without any
    // model they fail with the same advice as a project file sent alone.
    const BUNDLED_IPJ: &str = "status='unknown' AND reason='unknown format' AND bundle_id IS NOT NULL AND note_of IS NULL AND lower(native_ext)='ipj'";
    const HAS_MODELS: &str = "EXISTS(SELECT 1 FROM pairs m WHERE m.bundle_id=pairs.bundle_id AND lower(m.native_ext) IN ('ipt','iam'))";
    let stale = c
        .query_row(&format!("SELECT EXISTS(SELECT 1 FROM pairs WHERE {BUNDLED_IPJ})"), [], |r| r.get::<_, bool>(0))
        .map_err(e)?;
    if stale {
        let advice = crate::formats::no_model_advice("ipj").unwrap_or_default();
        c.execute(
            &format!("UPDATE pairs SET reason=?1,updated=?2 WHERE {BUNDLED_IPJ} AND {HAS_MODELS}"),
            params![IPJ_WITH_MODELS, now()],
        ).map_err(e)?;
        c.execute(
            &format!("UPDATE pairs SET status='fail',reason=?1,updated=?2,checked_at=?2 WHERE {BUNDLED_IPJ} AND NOT {HAS_MODELS}"),
            params![format!("no model inside: {advice}"), now()],
        ).map_err(e)?;
    }
    const PENDING: &str = "is_test=0 AND (reason='Internal test upload, not a submission.' OR note='Internal test upload, not a submission.')";
    let pending = c
        .query_row(
            &format!("SELECT EXISTS(SELECT 1 FROM pairs WHERE {PENDING})"),
            [],
            |r| r.get::<_, bool>(0),
        )
        .map_err(e)?;
    // Avoid even a no-op write when no rows need correction.
    if pending {
        c.execute(&format!("UPDATE pairs SET is_test=1 WHERE {PENDING}"), [])
            .map_err(e)?;
    }
    Ok(())
}

const DISCORD_STORAGE_SQL: &str = r#"CREATE VIEW discord_storage AS
          SELECT discord_user_id,SUM(bytes_used) AS bytes_used FROM (
            SELECT discord_user_id,bytes_used FROM upload_links
            UNION ALL
            SELECT discord_user_id,CASE WHEN EXISTS(SELECT 1 FROM fetches WHERE pair_id=pairs.id AND owns_pair=1) THEN 0 ELSE native_size END+COALESCE(step_size,0)+COALESCE((SELECT SUM(size) FROM pair_files WHERE pair_id=pairs.id AND kind IS NULL),0)
              FROM pairs WHERE source='discord' AND link_id IS NULL AND bundle_id IS NULL
            UNION ALL
            SELECT p.discord_user_id,f.size FROM pair_files f JOIN pairs p ON p.id=f.pair_id
              WHERE f.kind IS NOT NULL AND p.link_id IS NULL AND p.source='discord'
          ) GROUP BY discord_user_id"#;

fn ensure_discord_storage(c: &Connection) -> Res<()> {
    let existing: Option<String> = c
        .query_row(
            "SELECT sql FROM sqlite_master WHERE type='view' AND name='discord_storage'",
            [],
            |r| r.get(0),
        )
        .optional()
        .map_err(e)?;
    if existing.as_deref() != Some(DISCORD_STORAGE_SQL) {
        c.execute_batch("DROP VIEW IF EXISTS discord_storage;")
            .map_err(e)?;
        c.execute_batch(DISCORD_STORAGE_SQL).map_err(e)?;
    }
    Ok(())
}

fn migrate_schema(c: &Connection) -> Res<()> {
    // Recreate report check triggers after any pairs table rebuilds finish.
    c.execute_batch("DROP TRIGGER IF EXISTS report_stop_pair_insert;
        DROP TRIGGER IF EXISTS report_stop_pair_update;
        DROP TRIGGER IF EXISTS report_stop_intake;").map_err(e)?;
    c.execute_batch(
        "CREATE TABLE IF NOT EXISTS volunteers(
           id INTEGER PRIMARY KEY, handle TEXT UNIQUE NOT NULL, token TEXT UNIQUE NOT NULL,
           created INTEGER NOT NULL, card TEXT, apps TEXT NOT NULL DEFAULT '', last_seen INTEGER);
         CREATE TABLE IF NOT EXISTS uploads(
           id INTEGER PRIMARY KEY, volunteer_id INTEGER NOT NULL REFERENCES volunteers(id),
           step TEXT NOT NULL, original_name TEXT NOT NULL, stored_path TEXT NOT NULL,
           sha256 TEXT NOT NULL, size INTEGER NOT NULL, created INTEGER NOT NULL,
           verdict TEXT NOT NULL, outcome TEXT NOT NULL, note TEXT, kept INTEGER NOT NULL DEFAULT 0);
         CREATE INDEX IF NOT EXISTS uploads_by_step ON uploads(volunteer_id, step);
         CREATE TABLE IF NOT EXISTS skips(
           volunteer_id INTEGER NOT NULL, step TEXT NOT NULL, created INTEGER NOT NULL,
           PRIMARY KEY(volunteer_id, step));
         CREATE TABLE IF NOT EXISTS questions(
           id INTEGER PRIMARY KEY, volunteer_id INTEGER NOT NULL REFERENCES volunteers(id),
           step TEXT NOT NULL, text TEXT NOT NULL, screenshot TEXT, created INTEGER NOT NULL,
           status TEXT NOT NULL, ai_answer TEXT, answer TEXT, answered_at INTEGER);
         CREATE TABLE IF NOT EXISTS redos(
           id INTEGER PRIMARY KEY, volunteer_id INTEGER NOT NULL REFERENCES volunteers(id),
           step TEXT NOT NULL, reason TEXT NOT NULL, after_upload INTEGER, created INTEGER NOT NULL);
         CREATE INDEX IF NOT EXISTS redos_by_step ON redos(volunteer_id, step);
         CREATE TABLE IF NOT EXISTS settings(key TEXT PRIMARY KEY, value TEXT NOT NULL);
         CREATE TABLE IF NOT EXISTS intercom(
           id INTEGER PRIMARY KEY, volunteer_id INTEGER NOT NULL REFERENCES volunteers(id),
           sender TEXT NOT NULL, text TEXT NOT NULL, context TEXT, file TEXT, file_name TEXT,
           file_size INTEGER NOT NULL DEFAULT 0, created INTEGER NOT NULL, seen INTEGER NOT NULL DEFAULT 0);
         CREATE INDEX IF NOT EXISTS intercom_by_vol ON intercom(volunteer_id, id);
         CREATE TABLE IF NOT EXISTS wakes(
           id INTEGER PRIMARY KEY, line TEXT NOT NULL, created INTEGER NOT NULL);
         CREATE TABLE IF NOT EXISTS sessions(
           sid_hash TEXT PRIMARY KEY, volunteer_id INTEGER NOT NULL REFERENCES volunteers(id),
           created INTEGER NOT NULL, last_used INTEGER NOT NULL);
         CREATE TABLE IF NOT EXISTS events(
           id INTEGER PRIMARY KEY, volunteer_id INTEGER NOT NULL REFERENCES volunteers(id),
           kind TEXT NOT NULL, detail TEXT NOT NULL, created INTEGER NOT NULL);
         CREATE INDEX IF NOT EXISTS events_by_vol ON events(volunteer_id, id);
         CREATE TABLE IF NOT EXISTS push_subs(
           id INTEGER PRIMARY KEY, volunteer_id INTEGER NOT NULL REFERENCES volunteers(id),
           endpoint TEXT UNIQUE NOT NULL, p256dh TEXT NOT NULL, auth TEXT NOT NULL, created INTEGER NOT NULL);
         CREATE TABLE IF NOT EXISTS change_dismissals(
           volunteer_id INTEGER NOT NULL REFERENCES volunteers(id), step TEXT NOT NULL,
           booklet TEXT NOT NULL, created INTEGER NOT NULL, PRIMARY KEY(volunteer_id, step, booklet));",
    )
    .map_err(e)?;
    c.execute_batch(
        "CREATE TABLE IF NOT EXISTS pairs(
          id INTEGER PRIMARY KEY, volunteer_id INTEGER REFERENCES volunteers(id),
          discord_user_id TEXT CHECK(discord_user_id IS NULL OR
            (length(discord_user_id) BETWEEN 17 AND 20 AND discord_user_id NOT GLOB '*[^0-9]*')),
          source TEXT NOT NULL CHECK(source IN ('portal','discord')),
          program TEXT NOT NULL, version TEXT, native_ext TEXT NOT NULL,
          native_sha256 TEXT NOT NULL, native_size INTEGER NOT NULL,
          step_sha256 TEXT, step_size INTEGER,
          consent TEXT NOT NULL DEFAULT 'private' CHECK(consent IN ('private','cc0')),
          note TEXT NOT NULL DEFAULT '', status TEXT NOT NULL DEFAULT 'new'
            CHECK(status IN ('new','checked','pass','partial','fail','unknown','large','public')),
          reason TEXT, cadmpeg_rev TEXT, metrics TEXT, losses TEXT,
          created INTEGER NOT NULL, updated INTEGER NOT NULL,
          CHECK((source='portal' AND volunteer_id IS NOT NULL AND discord_user_id IS NULL)
             OR (source='discord' AND volunteer_id IS NULL AND discord_user_id IS NOT NULL)),
          CHECK((step_sha256 IS NULL) = (step_size IS NULL)));
         CREATE UNIQUE INDEX IF NOT EXISTS pairs_vol_hash ON pairs(volunteer_id,native_sha256);
         CREATE UNIQUE INDEX IF NOT EXISTS pairs_discord_hash ON pairs(discord_user_id,native_sha256);
         CREATE INDEX IF NOT EXISTS pairs_status ON pairs(status,id);
         CREATE TABLE IF NOT EXISTS pair_files(
          pair_id INTEGER NOT NULL REFERENCES pairs(id),
          role TEXT NOT NULL CHECK(role IN ('model','sheet','pdf')),
          seq INTEGER NOT NULL, name TEXT NOT NULL, ext TEXT NOT NULL,
          sha256 TEXT NOT NULL, size INTEGER NOT NULL,
          PRIMARY KEY(pair_id, role, seq));"
    ).map_err(e)?;
    // Extend drawing attachments in place; preserve their keys and storage layout.
    let has_kind = c
        .prepare("SELECT 1 FROM pragma_table_info('pair_files') WHERE name='kind'")
        .map_err(e)?
        .exists([])
        .map_err(e)?;
    let has_project = c.query_row(
        "SELECT instr(sql, '''project''') > 0 FROM sqlite_master WHERE name='pair_files'",
        [], |r| r.get::<_, bool>(0),
    ).map_err(e)?;
    if !has_kind || !has_project {
        c.execute_batch("DROP VIEW IF EXISTS discord_storage;
            CREATE TABLE pair_files_cam(
                pair_id INTEGER NOT NULL REFERENCES pairs(id),
                role TEXT NOT NULL CHECK(role IN ('model','sheet','pdf','nc','post','project')),
                seq INTEGER NOT NULL, name TEXT NOT NULL, ext TEXT NOT NULL,
                sha256 TEXT NOT NULL, size INTEGER NOT NULL,
                kind TEXT CHECK(kind IN ('nc','post','project')),
                original_name TEXT, stored_path TEXT, created INTEGER,
                CHECK((role IN ('nc','post','project') AND kind IS NOT NULL AND kind=role AND original_name IS NOT NULL
                    AND stored_path IS NOT NULL AND created IS NOT NULL)
                    OR (role IN ('model','sheet','pdf') AND kind IS NULL)),
                PRIMARY KEY(pair_id,role,seq));
            ").map_err(e)?;
        if has_kind {
            c.execute_batch("INSERT INTO pair_files_cam(pair_id,role,seq,name,ext,sha256,size,kind,original_name,stored_path,created)
                SELECT pair_id,role,seq,name,ext,sha256,size,kind,original_name,stored_path,created FROM pair_files;").map_err(e)?;
        } else {
            c.execute_batch("INSERT INTO pair_files_cam(pair_id,role,seq,name,ext,sha256,size)
                SELECT pair_id,role,seq,name,ext,sha256,size FROM pair_files;").map_err(e)?;
        }
        c.execute_batch("DROP TABLE pair_files;
            ALTER TABLE pair_files_cam RENAME TO pair_files;
            ").map_err(e)?;
    }
    c.execute_batch(
        "CREATE TABLE IF NOT EXISTS progress_tokens(
        pair_id INTEGER PRIMARY KEY REFERENCES pairs(id) ON DELETE CASCADE,
        token TEXT NOT NULL UNIQUE);
        CREATE TABLE IF NOT EXISTS progress_snapshots(
        id INTEGER PRIMARY KEY, pair_id INTEGER NOT NULL REFERENCES pairs(id) ON DELETE CASCADE,
        stored_at INTEGER NOT NULL, snapshot TEXT NOT NULL);
        CREATE INDEX IF NOT EXISTS progress_pair ON progress_snapshots(pair_id,id);
        CREATE TABLE IF NOT EXISTS progress_loss_links(
        code TEXT PRIMARY KEY, title TEXT NOT NULL, url TEXT NOT NULL);",
    )
    .map_err(e)?;
    let has_note_of = c
        .prepare("SELECT 1 FROM pragma_table_info('pairs') WHERE name='note_of'")
        .and_then(|mut s| s.exists([]))
        .map_err(e)?;
    if !has_note_of {
        c.execute_batch("ALTER TABLE pairs ADD COLUMN note_of INTEGER REFERENCES pairs(id)")
            .map_err(e)?;
    }
    c.execute_batch(
        "CREATE TABLE IF NOT EXISTS pair_notes(
        id INTEGER PRIMARY KEY AUTOINCREMENT, pair_id INTEGER REFERENCES pairs(id),
        note TEXT NOT NULL, file_name TEXT, ext TEXT, sha256 TEXT, size INTEGER,
        created INTEGER NOT NULL,
        source_pair_id INTEGER REFERENCES pairs(id));
        CREATE INDEX IF NOT EXISTS pair_notes_pair ON pair_notes(pair_id,id);",
    )
    .map_err(e)?;
    c.execute_batch("CREATE TABLE IF NOT EXISTS bundles(
        id INTEGER PRIMARY KEY, volunteer_id INTEGER NOT NULL REFERENCES volunteers(id),
        original_name TEXT NOT NULL, size INTEGER NOT NULL, sha256 TEXT NOT NULL,
        created INTEGER NOT NULL, status TEXT NOT NULL CHECK(status IN ('unpacking','done','failed')),
        note TEXT NOT NULL DEFAULT '', summary TEXT NOT NULL DEFAULT '{}',
        extracted_size INTEGER NOT NULL DEFAULT 0);
        CREATE INDEX IF NOT EXISTS bundles_volunteer ON bundles(volunteer_id,id);").map_err(e)?;
    let has_bundle_lease = c
        .prepare("SELECT 1 FROM pragma_table_info('bundles') WHERE name='claimed_at'")
        .and_then(|mut s| s.exists([]))
        .map_err(e)?;
    if !has_bundle_lease {
        c.execute_batch("ALTER TABLE bundles ADD COLUMN claimed_at INTEGER")
            .map_err(e)?;
    }
    // Personal upload links never create a volunteer identity or session.
    c.execute_batch("CREATE TABLE IF NOT EXISTS upload_links(
        id INTEGER PRIMARY KEY, token_hash BLOB UNIQUE NOT NULL,
        discord_user_id TEXT NOT NULL, username TEXT NOT NULL,
        created INTEGER NOT NULL, expires INTEGER NOT NULL,
        bytes_used INTEGER NOT NULL DEFAULT 0, uploads_used INTEGER NOT NULL DEFAULT 0);
        CREATE INDEX IF NOT EXISTS upload_links_user_created ON upload_links(discord_user_id,created);
        CREATE TABLE IF NOT EXISTS upload_receipts(
        id INTEGER PRIMARY KEY AUTOINCREMENT, link_id INTEGER NOT NULL REFERENCES upload_links(id),
        discord_user_id TEXT NOT NULL, file_name TEXT NOT NULL, size INTEGER NOT NULL,
        kind TEXT NOT NULL CHECK(kind IN ('file','bundle')),
        consent TEXT NOT NULL CHECK(consent IN ('private','cc0')), created INTEGER NOT NULL);").map_err(e)?;
    for (col, def) in [
        ("token", "TEXT"),
        ("revoked", "INTEGER"),
        ("report_id", "TEXT"),
        ("report_expires", "INTEGER"),
    ] {
        let exists = c
            .prepare(&format!(
                "SELECT 1 FROM pragma_table_info('upload_links') WHERE name='{col}'"
            ))
            .and_then(|mut s| s.exists([]))
            .map_err(e)?;
        if !exists {
            c.execute_batch(&format!("ALTER TABLE upload_links ADD COLUMN {col} {def}"))
                .map_err(e)?;
        }
    }
    let has_report = c
        .prepare("SELECT 1 FROM pragma_table_info('upload_receipts') WHERE name='report_id'")
        .and_then(|mut s| s.exists([]))
        .map_err(e)?;
    if !has_report {
        c.execute_batch("ALTER TABLE upload_receipts ADD COLUMN report_id TEXT")
            .map_err(e)?;
    }
    c.execute_batch("CREATE INDEX IF NOT EXISTS upload_links_report ON upload_links(report_id)")
        .map_err(e)?;
    c.execute_batch(
        "CREATE TABLE IF NOT EXISTS volunteer_requests(
        id INTEGER PRIMARY KEY AUTOINCREMENT,
        discord_user_id TEXT NOT NULL UNIQUE,
        username TEXT NOT NULL,
        link_id INTEGER NOT NULL REFERENCES upload_links(id),
        created INTEGER NOT NULL,
        handled INTEGER NOT NULL DEFAULT 0 CHECK(handled IN (0,1)));",
    )
    .map_err(e)?;
    // Keep expiry and lifetime counters for compatibility. Quotas use all links' bytes
    // and timestamped upload reservations (including those currently streaming).
    c.execute_batch("CREATE UNIQUE INDEX IF NOT EXISTS upload_links_current ON upload_links(discord_user_id) WHERE revoked IS NULL AND token IS NOT NULL;
        CREATE TABLE IF NOT EXISTS upload_link_replacements(
        id INTEGER PRIMARY KEY, discord_user_id TEXT NOT NULL, created INTEGER NOT NULL);
        CREATE INDEX IF NOT EXISTS upload_link_replacements_user ON upload_link_replacements(discord_user_id,created);
        CREATE TABLE IF NOT EXISTS upload_link_uploads(
        id INTEGER PRIMARY KEY, link_id INTEGER NOT NULL REFERENCES upload_links(id),
        discord_user_id TEXT NOT NULL, created INTEGER NOT NULL);
        CREATE INDEX IF NOT EXISTS upload_link_uploads_user ON upload_link_uploads(discord_user_id,created);").map_err(e)?;
    if setting(c, "upload_link_uploads_migrated")?.is_none() {
        c.execute_batch(
            "
            INSERT INTO upload_link_uploads(link_id,discord_user_id,created)
              SELECT link_id,discord_user_id,created FROM upload_receipts
              WHERE NOT EXISTS (SELECT 1 FROM settings WHERE key='upload_link_uploads_migrated');
            INSERT OR IGNORE INTO settings(key,value) VALUES('upload_link_uploads_migrated','1');
            ",
        )
        .map_err(e)?;
    }
    let has_link = c
        .prepare("SELECT 1 FROM pragma_table_info('bundles') WHERE name='link_id'")
        .and_then(|mut s| s.exists([]))
        .map_err(e)?;
    if !has_link {
        // Rebuild to allow a Discord-owned bundle without relaxing volunteer ownership.
        // Keep the table name stable for pairs.bundle_id on existing databases.
        c.execute_batch("
          CREATE TABLE bundles_link_migration(
            id INTEGER PRIMARY KEY, volunteer_id INTEGER REFERENCES volunteers(id),
            original_name TEXT NOT NULL, size INTEGER NOT NULL, sha256 TEXT NOT NULL,
            created INTEGER NOT NULL, status TEXT NOT NULL CHECK(status IN ('unpacking','done','failed')),
            note TEXT NOT NULL DEFAULT '', summary TEXT NOT NULL DEFAULT '{}',
            extracted_size INTEGER NOT NULL DEFAULT 0, claimed_at INTEGER,
            link_id INTEGER REFERENCES upload_links(id), discord_user_id TEXT,
            consent TEXT NOT NULL DEFAULT 'private' CHECK(consent IN ('private','cc0')),
            CHECK((volunteer_id IS NOT NULL AND link_id IS NULL AND discord_user_id IS NULL)
              OR (volunteer_id IS NULL AND link_id IS NOT NULL AND discord_user_id IS NOT NULL)));
          INSERT INTO bundles_link_migration(id,volunteer_id,original_name,size,sha256,created,status,note,summary,extracted_size,claimed_at)
            SELECT id,volunteer_id,original_name,size,sha256,created,status,note,summary,extracted_size,claimed_at FROM bundles;
          DROP TABLE bundles;
          ALTER TABLE bundles_link_migration RENAME TO bundles;
          CREATE INDEX bundles_volunteer ON bundles(volunteer_id,id);
          ").map_err(e)?;
    }
    // Older link-aware schemas restricted volunteer bundles to private consent. The
    // common upload screen now offers the same explicit CC0 choice for both owners.
    let bundle_schema: String = c
        .query_row(
            "SELECT sql FROM sqlite_master WHERE type='table' AND name='bundles'",
            [],
            |r| r.get(0),
        )
        .map_err(e)?;
    if bundle_schema.contains("AND consent='private'") {
        c.execute_batch("
          CREATE TABLE bundles_consent_migration(
            id INTEGER PRIMARY KEY, volunteer_id INTEGER REFERENCES volunteers(id),
            original_name TEXT NOT NULL, size INTEGER NOT NULL, sha256 TEXT NOT NULL,
            created INTEGER NOT NULL, status TEXT NOT NULL CHECK(status IN ('unpacking','done','failed')),
            note TEXT NOT NULL DEFAULT '', summary TEXT NOT NULL DEFAULT '{}',
            extracted_size INTEGER NOT NULL DEFAULT 0, claimed_at INTEGER,
            link_id INTEGER REFERENCES upload_links(id), discord_user_id TEXT,
            consent TEXT NOT NULL DEFAULT 'private' CHECK(consent IN ('private','cc0')),
            CHECK((volunteer_id IS NOT NULL AND link_id IS NULL AND discord_user_id IS NULL)
              OR (volunteer_id IS NULL AND link_id IS NOT NULL AND discord_user_id IS NOT NULL)));
          INSERT INTO bundles_consent_migration(id,volunteer_id,original_name,size,sha256,created,status,note,summary,extracted_size,claimed_at,link_id,discord_user_id,consent)
            SELECT id,volunteer_id,original_name,size,sha256,created,status,note,summary,extracted_size,claimed_at,link_id,discord_user_id,consent FROM bundles;
          DROP TABLE bundles;
          ALTER TABLE bundles_consent_migration RENAME TO bundles;
          CREATE INDEX bundles_volunteer ON bundles(volunteer_id,id);
          ").map_err(e)?;
    }
    for table in ["pairs", "bundles"] {
        let exists = c
            .prepare(&format!(
                "SELECT 1 FROM pragma_table_info('{table}') WHERE name='is_test'"
            ))
            .and_then(|mut s| s.exists([]))
            .map_err(e)?;
        if !exists {
            c.execute_batch(&format!(
                "ALTER TABLE {table} ADD COLUMN is_test INTEGER NOT NULL DEFAULT 0 CHECK(is_test IN (0,1))"
            )).map_err(e)?;
        }
    }
    // Added later: the schema declared in a pair's STEP header.
    let has_step_schema: bool = c
        .prepare("SELECT 1 FROM pragma_table_info('pairs') WHERE name='step_schema'")
        .and_then(|mut s| s.exists([]))
        .map_err(e)?;
    if !has_step_schema {
        c.execute_batch("ALTER TABLE pairs ADD COLUMN step_schema TEXT")
            .map_err(e)?;
    }
    for (col, def) in [
        ("report_id", "TEXT"),
        ("bundle_id", "INTEGER REFERENCES bundles(id)"),
        ("link_id", "INTEGER REFERENCES upload_links(id)"),
        ("native_name", "TEXT"),
        ("step_name", "TEXT"),
        ("step_conflict", "TEXT"),
        ("source_program", "TEXT"),
        ("preview_source", "TEXT"),
        ("preview_reader", "TEXT"),
        ("preview_renderer", "TEXT"),
        ("checked_at", "INTEGER"),
        ("checked_on", "TEXT"),
        ("large_claimed_until", "INTEGER"),
        ("large_claims", "INTEGER"),
        ("stopped_step", "TEXT"),
        ("stopped_why", "TEXT"),
        ("discord_username", "TEXT"),
        ("discord_display_name", "TEXT"),
        // Set when the pair was really Fixture Builder output and was moved into the recipe
        // intake (`refile-as-fixtures`): what it became. A refiled pair is no submission.
        ("refiled", "TEXT"),
        // A zip that held several designs: the pair that keeps the original zip is `expanded`
        // (how many pairs it became), and each of those names it in `parent_pair_id`.
        ("parent_pair_id", "INTEGER REFERENCES pairs(id)"),
        ("expanded", "INTEGER"),
    ] {
        let has = c
            .prepare(&format!(
                "SELECT 1 FROM pragma_table_info('pairs') WHERE name='{col}'"
            ))
            .and_then(|mut s| s.exists([]))
            .map_err(e)?;
        if !has {
            c.execute_batch(&format!("ALTER TABLE pairs ADD COLUMN {col} {def}"))
                .map_err(e)?;
            if col == "checked_at" {
                c.execute_batch("UPDATE pairs SET checked_at=updated WHERE status!='new'")
                    .map_err(e)?;
            }
        }
    }
    migrate_pair_statuses(c)?;
    // Fixture Builder runs recorded as recipe uploads: one batch per run, with every row of its
    // results.json (built or not) and the upload each built recipe became.
    c.execute_batch(&builder_ddl("builder_batches", "builder_results"))
        .map_err(e)?;
    migrate_builder_tables(c)?;
    // A builder zip sent from the portal: one row per send, for Dutchy to turn into a Discord
    // receipt (only for a volunteer with a linked Discord account). No foreign key: the batch
    // tables are rebuilt by migrations.
    c.execute_batch(
        "CREATE TABLE IF NOT EXISTS builder_receipts(
           id INTEGER PRIMARY KEY AUTOINCREMENT, batch_id INTEGER NOT NULL,
           volunteer_id INTEGER NOT NULL, discord_user_id TEXT NOT NULL,
           already INTEGER NOT NULL DEFAULT 0, created INTEGER NOT NULL);",
    )
    .map_err(e)?;
    c.execute_batch(
        "CREATE INDEX IF NOT EXISTS builder_results_upload ON builder_results(upload_id);",
    )
    .map_err(e)?;
    c.execute_batch("CREATE INDEX IF NOT EXISTS pairs_report ON pairs(report_id)")
        .map_err(e)?;
    if setting(c, "large_pairs_migrated")?.is_none() {
        c.execute_batch(
            "
            UPDATE pairs SET status='large',reason='waiting for the large-file worker'
            WHERE status='fail' AND reason IN ('timed out 3 times','too large to check here');
            INSERT OR REPLACE INTO settings(key,value) VALUES('large_pairs_migrated','1');
            ",
        )
        .map_err(e)?;
    }
    c.execute_batch("CREATE TABLE IF NOT EXISTS fetches(
        id INTEGER PRIMARY KEY AUTOINCREMENT, url TEXT NOT NULL,
        discord_user_id TEXT NOT NULL, discord_username TEXT NOT NULL,
        consent TEXT NOT NULL CHECK(consent IN ('private','cc0')), note TEXT NOT NULL,
        status TEXT NOT NULL DEFAULT 'queued' CHECK(status IN ('queued','fetching','done','failed')),
        kind TEXT NOT NULL, name TEXT, size INTEGER, reason TEXT,
        owns_pair INTEGER NOT NULL DEFAULT 0,
        pair_id INTEGER REFERENCES pairs(id), bundle_id INTEGER REFERENCES bundles(id),
        storage_link_id INTEGER NOT NULL REFERENCES upload_links(id),
        created_at INTEGER NOT NULL, finished_at INTEGER, claimed_at INTEGER);
        CREATE UNIQUE INDEX IF NOT EXISTS fetches_active ON fetches(url,discord_user_id)
          WHERE status IN ('queued','fetching');
        CREATE INDEX IF NOT EXISTS fetches_pending ON fetches(status,claimed_at);

").map_err(e)?;

    ensure_discord_storage(c)?;

    c.execute_batch("CREATE TABLE IF NOT EXISTS upload_oauth_states(
        state TEXT PRIMARY KEY, expires INTEGER NOT NULL);
        CREATE TABLE IF NOT EXISTS open_upload_attempts(account TEXT NOT NULL, created INTEGER NOT NULL);
        CREATE INDEX IF NOT EXISTS open_upload_account_time ON open_upload_attempts(account,created);").map_err(e)?;

    // Added after the first release: the booklet version each file was made with.
    let has_booklet: bool = c
        .prepare("SELECT 1 FROM pragma_table_info('uploads') WHERE name='booklet'")
        .and_then(|mut s| s.exists([]))
        .map_err(e)?;
    if !has_booklet {
        c.execute_batch("ALTER TABLE uploads ADD COLUMN booklet TEXT")
            .map_err(e)?;
    }
    // Added later: the app version each file was made with ("Fusion 2705.1.30").
    let has_app_version: bool = c
        .prepare("SELECT 1 FROM pragma_table_info('uploads') WHERE name='app_version'")
        .and_then(|mut s| s.exists([]))
        .map_err(e)?;
    if !has_app_version {
        c.execute_batch("ALTER TABLE uploads ADD COLUMN app_version TEXT")
            .map_err(e)?;
    }
    // Added later: the recipe revision each file was made from ("r3" under the ID in the booklet).
    let has_rev: bool = c
        .prepare("SELECT 1 FROM pragma_table_info('uploads') WHERE name='rev'")
        .and_then(|mut s| s.exists([]))
        .map_err(e)?;
    if !has_rev {
        c.execute_batch("ALTER TABLE uploads ADD COLUMN rev INTEGER")
            .map_err(e)?;
    }
    // Added later: the cadmpeg that last rechecked a SolidWorks recipe upload (empty before that).
    let has_checker: bool = c
        .prepare("SELECT 1 FROM pragma_table_info('uploads') WHERE name='checker'")
        .and_then(|mut s| s.exists([]))
        .map_err(e)?;
    if !has_checker {
        c.execute_batch("ALTER TABLE uploads ADD COLUMN checker TEXT")
            .map_err(e)?;
    }
    // Per-file release consent defaults to private, including existing uploads.
    for (col, def) in [
        (
            "consent",
            "TEXT NOT NULL DEFAULT 'private' CHECK(consent IN ('private','cc0'))",
        ),
        ("consent_note", "TEXT"),
        ("consent_at", "INTEGER"),
    ] {
        let has: bool = c
            .prepare("SELECT 1 FROM pragma_table_info('uploads') WHERE name=?1")
            .and_then(|mut s| s.exists([col]))
            .map_err(e)?;
        if !has {
            c.execute_batch(&format!("ALTER TABLE uploads ADD COLUMN {col} {def}"))
                .map_err(e)?;
        }
    }
    // Added later: volunteer flags and Discord identifiers.
    for (col, def) in [
        ("trusted", "INTEGER NOT NULL DEFAULT 0"),
        ("ic_muted", "INTEGER NOT NULL DEFAULT 0"),
        ("discord_username", "TEXT"),
        ("discord_user_id", "TEXT"),
        ("github_username", "TEXT"),
        ("contributed", "INTEGER NOT NULL DEFAULT 0"),
        ("started_ping_sent", "INTEGER NOT NULL DEFAULT 0"),
        // Leaderboard consent: shown by Discord name only after they say so (default hidden).
        ("leaderboard", "INTEGER NOT NULL DEFAULT 0"),
        ("leaderboard_at", "INTEGER"),
    ] {
        let has: bool = c
            .prepare(&format!(
                "SELECT 1 FROM pragma_table_info('volunteers') WHERE name='{col}'"
            ))
            .and_then(|mut s| s.exists([]))
            .map_err(e)?;
        if !has {
            c.execute_batch(&format!("ALTER TABLE volunteers ADD COLUMN {col} {def}"))
                .map_err(e)?;
        }
    }
    // Added later: which version a redo asks for (2 for the first redo, then 3, …), so a redone
    // file never shares its name with the one it replaces.
    let has_version: bool = c
        .prepare("SELECT 1 FROM pragma_table_info('redos') WHERE name='version'")
        .and_then(|mut s| s.exists([]))
        .map_err(e)?;
    if !has_version {
        c.execute_batch(
            "ALTER TABLE redos ADD COLUMN version INTEGER;
             UPDATE redos SET version = 1 + (SELECT COUNT(*) FROM redos r2
               WHERE r2.volunteer_id = redos.volunteer_id AND r2.step = redos.step AND r2.id <= redos.id);",
        )
        .map_err(e)?;
    }
    migrate_privacy(c)?;
    crate::reports::migrate(c)?;
    crate::pairs::uploader_result::migrate(c)?;
    Ok(())
}

/// The tables that hold a received CAD file and a CC0 choice for it.
pub const PRIVACY_TABLES: [&str; 2] = ["uploads", "pairs"];

/// The privacy scan's columns and the triggers that make a flagged file impossible to release.
///
/// `privacy_hit` is 1 when the inflate-aware scan found a folder path from the sender's computer in the file (or
/// could not finish scanning it: a very large or hostile file is held private too). `privacy_scan` is NULL until
/// the file was scanned (the backfill takes the NULL rows), 1 when the scan finished, 2 when it stopped at its cap.
///
/// The triggers are the backstop under every code path that sets a CC0 choice: a row with `privacy_hit=1` can
/// never hold `consent='cc0'`, whoever writes it (an insert, an update, the backfill, the `consent` command, a
/// future code path). A pair that was already handed to the public runner goes back to the ordinary checker.
fn migrate_privacy(c: &Connection) -> Res<()> {
    // One transaction, so a copy opening at the same time (the two portal copies start together) sees all of it or
    // none: the second waits for the first, finds the columns there, and recreates the same triggers.
    let owns_transaction = c.is_autocommit();
    if owns_transaction {
        c.execute_batch("BEGIN IMMEDIATE").map_err(e)?;
    }
    let result = (|| -> Res<()> {
        for table in PRIVACY_TABLES {
            for (col, def) in [
                ("privacy_hit", "INTEGER NOT NULL DEFAULT 0 CHECK(privacy_hit IN (0,1))"),
                ("privacy_scan", "INTEGER"),
                // When a rescan of this row was last tried, so `privacy-rescan --held` rotates through the rows.
                ("privacy_tried", "INTEGER"),
            ] {
                let has: bool = c
                    .prepare(&format!(
                        "SELECT 1 FROM pragma_table_info('{table}') WHERE name='{col}'"
                    ))
                    .and_then(|mut s| s.exists([]))
                    .map_err(e)?;
                if !has {
                    match c.execute_batch(&format!("ALTER TABLE {table} ADD COLUMN {col} {def}")) {
                        Ok(()) => {}
                        // Another copy added it between the check and the ALTER.
                        Err(err) if err.to_string().contains("duplicate column") => {}
                        Err(err) => return Err(e(err)),
                    }
                }
            }
            let (release, update_of, or_public) = match table {
                "uploads" => (
                    "consent='private',consent_note=NULL,consent_at=NULL",
                    "consent,privacy_hit",
                    "",
                ),
                // Only columns every pairs table has, so an older table can still have columns dropped or rebuilt.
                // A status set to 'public' on a flagged pair is turned back too.
                _ => (
                    "consent='private',status=CASE WHEN status='public' THEN 'new' ELSE status END",
                    "consent,privacy_hit,status",
                    " OR NEW.status='public'",
                ),
            };
            c.execute_batch(&format!(
                "DROP TRIGGER IF EXISTS privacy_{table}_insert;
                 DROP TRIGGER IF EXISTS privacy_{table}_update;
                 CREATE TRIGGER privacy_{table}_insert AFTER INSERT ON {table}
                   WHEN NEW.privacy_hit=1 AND (NEW.consent='cc0'{or_public})
                   BEGIN UPDATE {table} SET {release} WHERE id=NEW.id; END;
                 CREATE TRIGGER privacy_{table}_update AFTER UPDATE OF {update_of} ON {table}
                   WHEN NEW.privacy_hit=1 AND (NEW.consent='cc0'{or_public})
                   BEGIN UPDATE {table} SET {release} WHERE id=NEW.id; END;"
            ))
            .map_err(e)?;
        }
        Ok(())
    })();
    match result {
        Ok(()) if owns_transaction => c.execute_batch("COMMIT").map_err(e),
        Ok(()) => Ok(()),
        Err(err) => {
            if owns_transaction {
                let _ = c.execute_batch("ROLLBACK");
            }
            Err(err)
        }
    }
}

/// Records a privacy scan for one row, and can only make it stricter: a hit is never cleared here (`privacy_hit` is
/// OR-ed), and a result is written only to a row that was never scanned (`privacy_scan` NULL), so a scan that ran
/// while a late attachment flagged the row cannot undo the flag, and a clean result cannot replace a held one. A
/// hit also takes any CC0 choice back, by the trigger. `table` is one of `PRIVACY_TABLES`.
pub fn set_privacy(c: &Connection, table: &str, id: i64, hit: bool, state: i64) -> Res<()> {
    if !PRIVACY_TABLES.contains(&table) {
        return Err("not a table with a privacy scan".into());
    }
    c.execute(
        &format!(
            "UPDATE {table} SET privacy_hit=privacy_hit OR ?2, privacy_scan=COALESCE(privacy_scan,?3), privacy_tried=?4 WHERE id=?1"
        ),
        params![id, hit as i64, state, now()],
    )
    .map_err(e)?;
    Ok(())
}

/// The result of an explicit rescan (`privacy-rescan`), which may clear a hit or a cap: both columns are set.
pub fn set_privacy_rescan(c: &Connection, table: &str, id: i64, hit: bool, state: i64) -> Res<()> {
    if !PRIVACY_TABLES.contains(&table) {
        return Err("not a table with a privacy scan".into());
    }
    c.execute(
        &format!("UPDATE {table} SET privacy_hit=?2, privacy_scan=?3, privacy_tried=?4 WHERE id=?1"),
        params![id, hit as i64, state, now()],
    )
    .map_err(e)?;
    Ok(())
}

/// A database row; not every column is shown everywhere.
#[allow(dead_code)]
#[derive(Clone, Debug)]
pub struct Volunteer {
    pub id: i64,
    pub handle: String,
    pub token: String,
    pub created: i64,
    pub card: Option<String>,
    pub apps: String,
    pub last_seen: Option<i64>,
    pub discord_username: Option<String>,
    pub discord_user_id: Option<String>,
    pub github_username: Option<String>,
    pub contributed: bool,
    pub started_ping_sent: bool,
    pub upload_count: i64,
    /// Trusted volunteers get the intercom (a chat with the team). Set only from the admin side.
    pub trusted: bool,
    /// The team paused this volunteer's intercom thread.
    pub ic_muted: bool,
}

impl Volunteer {
    pub fn started(&self) -> bool {
        !self.apps.is_empty() || self.upload_count > 0 || self.contributed
    }
}

fn vol_row(r: &rusqlite::Row) -> rusqlite::Result<Volunteer> {
    Ok(Volunteer {
        id: r.get(0)?,
        handle: r.get(1)?,
        token: r.get(2)?,
        created: r.get(3)?,
        card: r.get(4)?,
        apps: r.get(5)?,
        last_seen: r.get(6)?,
        trusted: r.get::<_, i64>(7)? != 0,
        ic_muted: r.get::<_, i64>(8)? != 0,
        discord_username: r.get(9)?,
        discord_user_id: r.get(10)?,
        contributed: r.get::<_, i64>(11)? != 0,
        started_ping_sent: r.get::<_, i64>(12)? != 0,
        upload_count: r.get(13)?,
        github_username: r.get(14)?,
    })
}

const VOL_COLS: &str = "id, handle, token, created, card, apps, last_seen, trusted, ic_muted, discord_username, discord_user_id, contributed, started_ping_sent,
    (SELECT COUNT(*) FROM uploads WHERE volunteer_id=volunteers.id), github_username";

pub fn volunteer_by_token(c: &Connection, token: &str) -> Res<Option<Volunteer>> {
    c.query_row(
        &format!("SELECT {VOL_COLS} FROM volunteers WHERE token=?1"),
        [token],
        vol_row,
    )
    .optional()
    .map_err(e)
}

pub fn volunteer_by_id(c: &Connection, id: i64) -> Res<Option<Volunteer>> {
    c.query_row(
        &format!("SELECT {VOL_COLS} FROM volunteers WHERE id=?1"),
        [id],
        vol_row,
    )
    .optional()
    .map_err(e)
}

pub fn volunteer_by_handle(c: &Connection, handle: &str) -> Res<Option<Volunteer>> {
    c.query_row(
        &format!("SELECT {VOL_COLS} FROM volunteers WHERE handle=?1"),
        [handle],
        vol_row,
    )
    .optional()
    .map_err(e)
}

pub fn volunteers(c: &Connection) -> Res<Vec<Volunteer>> {
    let mut s = c
        .prepare(&format!(
            "SELECT {VOL_COLS} FROM volunteers ORDER BY handle"
        ))
        .map_err(e)?;
    let rows = s.query_map([], vol_row).map_err(e)?;
    rows.collect::<Result<Vec<_>, _>>().map_err(e)
}

pub fn create_volunteer(c: &Connection, handle: &str, token: &str) -> Res<()> {
    c.execute(
        "INSERT INTO volunteers(handle, token, created) VALUES(?1, ?2, ?3)",
        params![handle, token, now()],
    )
    .map_err(e)?;
    Ok(())
}

/// Changing the username also drops the old match; setting the same name preserves it.
pub fn set_discord(c: &Connection, id: i64, username: Option<&str>) -> Res<()> {
    let username = username.map(|s| s.trim().to_lowercase());
    if username.as_deref() == Some("") {
        return Err("give a Discord username".into());
    }
    c.execute(
        "UPDATE volunteers SET discord_user_id=CASE WHEN discord_username=?1 THEN discord_user_id ELSE NULL END,
         discord_username=?1 WHERE id=?2",
        params![username, id],
    )
    .map_err(e)?;
    Ok(())
}

/// Atomically claim an unknown id; a stored match is never overwritten.
pub fn match_discord(c: &Connection, username: &str, user_id: &str) -> Res<Option<bool>> {
    let changed = c
        .execute(
            "UPDATE volunteers SET discord_user_id=?1 WHERE discord_username=?2 COLLATE NOCASE
         AND (discord_user_id IS NULL OR discord_user_id=?1)",
            params![user_id, username],
        )
        .map_err(e)?;
    if changed > 0 {
        return Ok(Some(true));
    }
    let exists = c
        .query_row(
            "SELECT 1 FROM volunteers WHERE discord_username=?1 COLLATE NOCASE",
            [username],
            |_| Ok(()),
        )
        .optional()
        .map_err(e)?
        .is_some();
    Ok(exists.then_some(false))
}

/// Records a volunteer's leaderboard choice by Discord id; the portal handle, or None when no
/// volunteer has that id.
pub fn set_leaderboard(c: &Connection, discord_user_id: &str, show: bool) -> Res<Option<String>> {
    c.execute(
        "UPDATE volunteers SET leaderboard=?1, leaderboard_at=?2 WHERE discord_user_id=?3",
        params![show, now(), discord_user_id],
    )
    .map_err(e)?;
    c.query_row(
        "SELECT handle FROM volunteers WHERE discord_user_id=?1",
        [discord_user_id],
        |r| r.get(0),
    )
    .optional()
    .map_err(e)
}

/// One volunteer's row for the leaderboard: id, handle, Discord name and id, consent.
pub type BoardVolunteer = (i64, String, Option<String>, Option<String>, bool);
/// One upload for the leaderboard: volunteer id, step key, verdict, accepted by hand, time.
pub type BoardUpload = (i64, String, String, bool, i64);

pub fn leaderboard_rows(c: &Connection) -> Res<(Vec<BoardVolunteer>, Vec<BoardUpload>)> {
    let vols = c
        .prepare("SELECT id, handle, discord_username, discord_user_id, leaderboard FROM volunteers ORDER BY id")
        .and_then(|mut s| {
            s.query_map([], |r| Ok((r.get(0)?, r.get(1)?, r.get(2)?, r.get(3)?, r.get(4)?)))?
                .collect()
        })
        .map_err(e)?;
    let ups = c
        .prepare("SELECT volunteer_id, step, verdict, kept, created FROM uploads ORDER BY id")
        .and_then(|mut s| {
            s.query_map([], |r| {
                Ok((r.get(0)?, r.get(1)?, r.get(2)?, r.get(3)?, r.get(4)?))
            })?
            .collect()
        })
        .map_err(e)?;
    Ok((vols, ups))
}

/// One kept design from the intake (not a test pair), oldest first: portal volunteer id,
/// Discord id, Discord username, and the native file's SHA-256.
pub type BoardDesign = (Option<i64>, Option<String>, Option<String>, String);

pub fn leaderboard_designs(c: &Connection) -> Res<Vec<BoardDesign>> {
    c.prepare(&format!("SELECT volunteer_id, discord_user_id, discord_username, native_sha256 FROM pairs WHERE is_test = 0 AND COALESCE((SELECT is_test FROM bundles WHERE id=pairs.bundle_id),0)=0 AND {} ORDER BY id", crate::pairs::design_sql("pairs")))
        .and_then(|mut s| {
            s.query_map([], |r| Ok((r.get(0)?, r.get(1)?, r.get(2)?, r.get(3)?)))?
                .collect()
        })
        .map_err(e)
}

pub fn set_contributed(c: &Connection, id: i64, contributed: bool) -> Res<()> {
    c.execute(
        "UPDATE volunteers SET contributed=?1 WHERE id=?2",
        params![contributed, id],
    )
    .map_err(e)?;
    Ok(())
}

/// Claim before dispatch, so concurrent requests and restarts cannot repeat a ping attempt.
pub fn claim_started_ping(c: &Connection, id: i64) -> Res<Option<String>> {
    let v = volunteer_by_id(c, id)?.ok_or("no volunteer")?;
    if !v.started() || v.started_ping_sent {
        return Ok(None);
    }
    let Some(username) = v.discord_username else {
        return Ok(None);
    };
    let changed = c
        .execute(
            "UPDATE volunteers SET started_ping_sent=1 WHERE id=?1 AND started_ping_sent=0",
            [id],
        )
        .map_err(e)?;
    Ok((changed == 1).then_some(username))
}

/// Records an intercom wake line for whoever pulls them; drops lines older than a week.
pub fn wake_add(c: &Connection, line: &str) -> Res<i64> {
    let t = now();
    c.execute("DELETE FROM wakes WHERE created < ?1", [t - 7 * 24 * 3600])
        .map_err(e)?;
    c.execute(
        "INSERT INTO wakes(line, created) VALUES(?1, ?2)",
        params![line, t],
    )
    .map_err(e)?;
    Ok(c.last_insert_rowid())
}

/// The newest canary's Unix time, from the same queue used by chat and uploads.
pub fn canary_latest(c: &Connection) -> Res<Option<i64>> {
    let line: Option<String> = c
        .query_row(
            "SELECT line FROM wakes WHERE line GLOB 'canary: [0-9]*' ORDER BY id DESC LIMIT 1",
            [],
            |r| r.get(0),
        )
        .optional()
        .map_err(e)?;
    line.map(|line| {
        line.strip_prefix("canary: ")
            .unwrap_or("")
            .parse::<i64>()
            .map_err(|_| "invalid stored canary time".to_string())
    })
    .transpose()
}

/// Wake lines after `after`, oldest first, at most `limit`: (id, line, created).
pub fn wakes_after(c: &Connection, after: i64, limit: i64) -> Res<Vec<(i64, String, i64)>> {
    let mut s = c
        .prepare("SELECT id, line, created FROM wakes WHERE id > ?1 ORDER BY id LIMIT ?2")
        .map_err(e)?;
    let rows = s
        .query_map(params![after, limit], |r| {
            Ok((r.get(0)?, r.get(1)?, r.get(2)?))
        })
        .map_err(e)?;
    rows.collect::<Result<Vec<_>, _>>().map_err(e)
}

/// A browser signed in by a volunteer's link. Only a hash of the cookie is stored.
pub fn session_create(c: &Connection, vid: i64, sid: &str) -> Res<()> {
    c.execute(
        "INSERT INTO sessions(sid_hash, volunteer_id, created, last_used) VALUES(?1, ?2, ?3, ?3)",
        params![sid_hash(sid), vid, now()],
    )
    .map_err(e)?;
    Ok(())
}

/// The volunteer a session cookie belongs to.
pub fn session_volunteer(c: &Connection, sid: &str) -> Res<Option<Volunteer>> {
    let h = sid_hash(sid);
    let v = c
        .query_row(
            &format!("SELECT {} FROM volunteers WHERE id=(SELECT volunteer_id FROM sessions WHERE sid_hash=?1)", VOL_COLS),
            [&h],
            vol_row,
        )
        .optional()
        .map_err(e)?;
    if v.is_some() {
        c.execute(
            "UPDATE sessions SET last_used=?1 WHERE sid_hash=?2",
            params![now(), h],
        )
        .map_err(e)?;
    }
    Ok(v)
}

pub fn session_end(c: &Connection, sid: &str) -> Res<()> {
    c.execute("DELETE FROM sessions WHERE sid_hash=?1", [sid_hash(sid)])
        .map_err(e)?;
    Ok(())
}

fn sid_hash(sid: &str) -> String {
    use sha2::{Digest, Sha256};
    Sha256::digest(sid.as_bytes())
        .iter()
        .map(|b| format!("{b:02x}"))
        .collect()
}

/// A new link signs every browser out (the old link and its sessions stop working).
pub fn set_token(c: &Connection, id: i64, token: &str) -> Res<()> {
    c.execute("DELETE FROM sessions WHERE volunteer_id=?1", [id])
        .map_err(e)?;
    c.execute(
        "UPDATE volunteers SET token=?1 WHERE id=?2",
        params![token, id],
    )
    .map_err(e)?;
    Ok(())
}

pub fn touch(c: &Connection, id: i64) -> Res<()> {
    c.execute(
        "UPDATE volunteers SET last_seen=?1 WHERE id=?2",
        params![now(), id],
    )
    .map_err(e)?;
    Ok(())
}

pub fn set_card(c: &Connection, id: i64, card: &str) -> Res<()> {
    c.execute(
        "UPDATE volunteers SET card=?1 WHERE id=?2",
        params![card, id],
    )
    .map_err(e)?;
    Ok(())
}

/// Moves every step key of a volunteer from one flow to another ("inventor:" → "inventor-2025:").
pub fn rename_flow(c: &Connection, vid: i64, from: &str, to: &str) -> Res<()> {
    for table in ["uploads", "skips", "redos", "questions"] {
        c.execute(
            &format!("UPDATE {table} SET step = ?1 || substr(step, ?2) WHERE volunteer_id = ?3 AND step LIKE ?4"),
            params![format!("{to}:"), from.len() as i64 + 2, vid, format!("{from}:%")],
        )
        .map_err(e)?;
    }
    Ok(())
}

pub fn set_apps(c: &Connection, id: i64, apps: &str) -> Res<()> {
    c.execute(
        "UPDATE volunteers SET apps=?1 WHERE id=?2",
        params![apps, id],
    )
    .map_err(e)?;
    Ok(())
}

/// A database row; not every column is shown everywhere.
#[allow(dead_code)]
#[derive(Clone, Debug)]
pub struct Upload {
    pub id: i64,
    pub volunteer_id: i64,
    pub step: String,
    pub original_name: String,
    pub stored_path: String,
    pub sha256: String,
    pub size: i64,
    pub created: i64,
    pub verdict: String,
    pub outcome: String,
    pub note: Option<String>,
    pub kept: bool,
    /// The booklet version on screen when it was uploaded.
    pub booklet: Option<String>,
    /// The app version they told us when it was uploaded.
    pub app_version: Option<String>,
    /// The revision of the step's recipe it was made from (empty only until the start-up
    /// backfill has run).
    pub rev: Option<u32>,
    pub consent: String,
    pub consent_note: Option<String>,
    pub consent_at: Option<i64>,
    /// The scan found a folder path from the sender's computer (or could not finish): never released as CC0.
    pub privacy_hit: bool,
    /// 1 when the privacy scan finished, 2 when it stopped at its cap, None before it ran.
    pub privacy_scan: Option<i64>,
    /// The cadmpeg that last rechecked a SolidWorks recipe upload; None if never rechecked.
    pub checker: Option<String>,
}

const UP_COLS: &str =
    "id, volunteer_id, step, original_name, stored_path, sha256, size, created, verdict, outcome, note, kept, booklet, app_version, rev, consent, consent_note, consent_at, privacy_hit, privacy_scan, checker";

fn up_row(r: &rusqlite::Row) -> rusqlite::Result<Upload> {
    Ok(Upload {
        id: r.get(0)?,
        volunteer_id: r.get(1)?,
        step: r.get(2)?,
        original_name: r.get(3)?,
        stored_path: r.get(4)?,
        sha256: r.get(5)?,
        size: r.get(6)?,
        created: r.get(7)?,
        verdict: r.get(8)?,
        outcome: r.get(9)?,
        note: r.get(10)?,
        kept: r.get::<_, i64>(11)? != 0,
        booklet: r.get(12)?,
        app_version: r.get(13)?,
        rev: r.get(14)?,
        consent: r.get(15)?,
        consent_note: r.get(16)?,
        consent_at: r.get(17)?,
        privacy_hit: r.get::<_, i64>(18)? != 0,
        privacy_scan: r.get(19)?,
        checker: r.get(20)?,
    })
}

pub struct NewUpload<'a> {
    pub volunteer_id: i64,
    pub step: &'a str,
    pub original_name: &'a str,
    pub stored_path: &'a str,
    pub sha256: &'a str,
    pub size: i64,
    pub verdict: &'a str,
    pub outcome: &'a str,
    pub note: Option<&'a str>,
    pub booklet: &'a str,
    pub app_version: Option<&'a str>,
    /// The revision of the step's recipe it was made from.
    pub rev: u32,
}

pub fn insert_upload(c: &Connection, u: &NewUpload) -> Res<i64> {
    c.execute(
        "INSERT INTO uploads(volunteer_id, step, original_name, stored_path, sha256, size, created, verdict, outcome, note, booklet, app_version, rev)
         VALUES(?1, ?2, ?3, ?4, ?5, ?6, ?7, ?8, ?9, ?10, ?11, ?12, ?13)",
        params![u.volunteer_id, u.step, u.original_name, u.stored_path, u.sha256, u.size, now(), u.verdict, u.outcome, u.note, u.booklet, u.app_version, u.rev],
    )
    .map_err(e)?;
    c.execute(
        "DELETE FROM skips WHERE volunteer_id=?1 AND step=?2",
        params![u.volunteer_id, u.step],
    )
    .map_err(e)?;
    Ok(c.last_insert_rowid())
}

/// Makes stored file paths relative to the data folder ("uploads/…", "shots/…"). Older rows hold
/// absolute paths, or paths relative to where the site was started ("data/uploads/…"); they keep
/// the part from "uploads/" or "shots/" on. Safe to run at every start.
pub fn relocate_paths(c: &Connection, data: &std::path::Path) -> Res<usize> {
    let prefix = format!("{}/", data.to_string_lossy().trim_end_matches('/'));
    let fix = |p: &str| -> Option<String> {
        if p.starts_with("uploads/") || p.starts_with("shots/") {
            return None;
        }
        if let Some(r) = p.strip_prefix(&prefix) {
            return Some(r.to_string());
        }
        ["/uploads/", "/shots/"]
            .iter()
            .filter_map(|m| p.rfind(m).map(|i| p[i + 1..].to_string()))
            .next()
    };
    let mut n = 0;
    for (table, col) in [("uploads", "stored_path"), ("questions", "screenshot")] {
        let rows: Vec<(i64, String)> = c
            .prepare(&format!(
                "SELECT id, {col} FROM {table} WHERE {col} IS NOT NULL"
            ))
            .and_then(|mut s| s.query_map([], |r| Ok((r.get(0)?, r.get(1)?)))?.collect())
            .map_err(e)?;
        for (id, p) in rows {
            if let Some(r) = fix(&p) {
                c.execute(
                    &format!("UPDATE {table} SET {col}=?1 WHERE id=?2"),
                    params![r, id],
                )
                .map_err(e)?;
                n += 1;
            }
        }
    }
    Ok(n)
}

/// A consistent copy of the database at `dest` (works while the site runs).
pub fn backup_to(c: &Connection, dest: &std::path::Path) -> Res<()> {
    c.execute("VACUUM INTO ?1", [dest.to_string_lossy()])
        .map_err(e)?;
    Ok(())
}

/// Bytes stored for a volunteer: uploads, intercom attachments, and pair files.
pub fn bytes_for(c: &Connection, vid: i64) -> Res<i64> {
    c.query_row(
        "SELECT (SELECT COALESCE(SUM(size), 0) FROM uploads WHERE volunteer_id=?1)
              + (SELECT COALESCE(SUM(file_size), 0) FROM intercom WHERE volunteer_id=?1)
              + (SELECT COALESCE(SUM(native_size + COALESCE(step_size,0)),0) FROM pairs WHERE volunteer_id=?1 AND bundle_id IS NULL)
              + (SELECT COALESCE(SUM(f.size),0) FROM pair_files f JOIN pairs p ON p.id=f.pair_id WHERE p.volunteer_id=?1 AND (p.bundle_id IS NULL OR f.kind IS NOT NULL))
              + (SELECT COALESCE(SUM(size + extracted_size),0) FROM bundles WHERE volunteer_id=?1)",
        [vid],
        |r| r.get(0),
    )
    .map_err(e)
}

/// Files uploaded since `since` by real volunteers (test accounts left out).
pub fn uploads_since(c: &Connection, since: i64) -> Res<i64> {
    let tests = setting(c, "test_accounts")?.unwrap_or_default();
    c.query_row(
        "SELECT COUNT(*) FROM uploads u JOIN volunteers v ON v.id = u.volunteer_id
         WHERE u.created >= ?1 AND instr(',' || ?2 || ',', ',' || v.handle || ',') = 0",
        params![since, tests],
        |r| r.get(0),
    )
    .map_err(e)
}

/// For each step key: how many other real helpers (not `vid`, not test accounts) sent a file.
pub fn step_helpers(c: &Connection, vid: i64) -> Res<std::collections::HashMap<String, usize>> {
    let tests = setting(c, "test_accounts")?.unwrap_or_default();
    let mut s = c
        .prepare(
            "SELECT u.step, COUNT(DISTINCT u.volunteer_id) FROM uploads u JOIN volunteers v ON v.id = u.volunteer_id
             WHERE u.verdict != 'sample' AND u.volunteer_id != ?1 AND instr(',' || ?2 || ',', ',' || v.handle || ',') = 0 AND NOT (u.step GLOB 'fusion:M*' AND (lower(u.stored_path) GLOB '*.nc' OR lower(u.stored_path) GLOB '*.tap' OR lower(u.stored_path) GLOB '*.txt' OR lower(u.stored_path) GLOB '*.tools')) GROUP BY u.step",
        )
        .map_err(e)?;
    let rows = s
        .query_map(params![vid, tests], |r| {
            Ok((r.get::<_, String>(0)?, r.get::<_, i64>(1)? as usize))
        })
        .map_err(e)?;
    rows.collect::<Result<_, _>>().map_err(e)
}

/// (volunteer id, text): an apps list, or a step key.
pub type VolRows = Vec<(i64, String)>;

/// Minimal upload data for coverage, with no file names, notes, or volunteer details.
pub struct CoverageUpload {
    pub volunteer_id: i64,
    pub step: String,
    pub checked: bool,
    /// Checked by hand as not needed: the booklet skips this recipe in this program.
    pub not_needed: bool,
}

/// Shared source for the coverage panel and bot scoreboard. Uploads are oldest first,
/// so replacing a step's status leaves the newest upload's result.
pub fn coverage_rows(c: &Connection) -> Res<(VolRows, Vec<CoverageUpload>)> {
    let tests = format!(
        "demo,newbie-preview,owner-test,{}",
        setting(c, "test_accounts")?.unwrap_or_default()
    );
    let apps = c
        .prepare("SELECT id, apps FROM volunteers WHERE apps != '' AND instr(',' || ?1 || ',', ',' || handle || ',') = 0")
        .and_then(|mut s| s.query_map([&tests], |r| Ok((r.get(0)?, r.get(1)?)))?.collect())
        .map_err(e)?;
    let uploads = c
        .prepare(
            "SELECT u.volunteer_id, u.step, (u.verdict = 'match' OR u.kept = 1), (u.verdict = 'not_needed')
             FROM uploads u JOIN volunteers v ON v.id = u.volunteer_id
             WHERE u.verdict != 'sample' AND instr(',' || ?1 || ',', ',' || v.handle || ',') = 0 AND NOT (u.step GLOB 'fusion:M*' AND (lower(u.stored_path) GLOB '*.nc' OR lower(u.stored_path) GLOB '*.tap' OR lower(u.stored_path) GLOB '*.txt' OR lower(u.stored_path) GLOB '*.tools')) ORDER BY u.id",
        )
        .and_then(|mut s| {
            s.query_map([&tests], |r| {
                Ok(CoverageUpload {
                    volunteer_id: r.get(0)?,
                    step: r.get(1)?,
                    checked: r.get(2)?,
                    not_needed: r.get(3)?,
                })
            })?
            .collect()
        })
        .map_err(e)?;
    Ok((apps, uploads))
}

/// One line in the activity log: what a volunteer (or the team, for them) did.
#[allow(dead_code)]
#[derive(Clone, Debug)]
pub struct Event {
    pub id: i64,
    pub volunteer_id: i64,
    pub kind: String,
    pub detail: String,
    pub created: i64,
}

pub fn log_event(c: &Connection, vid: i64, kind: &str, detail: &str) -> Res<()> {
    let detail: String = detail
        .chars()
        .filter(|c| !c.is_control())
        .take(300)
        .collect();
    c.execute(
        "INSERT INTO events(volunteer_id, kind, detail, created) VALUES(?1, ?2, ?3, ?4)",
        params![vid, kind, detail, now()],
    )
    .map_err(e)?;
    Ok(())
}

/// Fills an empty activity log from what the database already holds (uploads, questions,
/// chat, redo requests, sign-ins), so the log starts with the history. Runs once.
pub fn backfill_events(c: &Connection) -> Res<usize> {
    if setting(c, "events_backfilled")?.is_some() {
        return Ok(0);
    }
    // History only from before the first logged event, so nothing is counted twice.
    let cutoff: i64 = c
        .query_row(
            "SELECT COALESCE(MIN(created), ?1 + 1) FROM events",
            [now()],
            |r| r.get(0),
        )
        .map_err(e)?;
    let before: i64 = c
        .query_row("SELECT COUNT(*) FROM events", [], |r| r.get(0))
        .map_err(e)?;
    c.execute_batch(&format!(
        "INSERT INTO events(volunteer_id, kind, detail, created)
           SELECT volunteer_id, 'upload',
                  step || ' (' || original_name || '): ' || verdict
                    || CASE WHEN booklet IS NOT NULL THEN ', booklet ' || booklet ELSE '' END
                    || CASE WHEN kept = 1 THEN ', kept with a note' ELSE '' END,
                  created FROM uploads WHERE created < {cutoff};
         INSERT INTO events(volunteer_id, kind, detail, created)
           SELECT volunteer_id, 'question', 'asked about ' || step || ': ' || substr(text, 1, 120), created FROM questions WHERE created < {cutoff};
         INSERT INTO events(volunteer_id, kind, detail, created)
           SELECT volunteer_id, CASE WHEN sender = 'team' THEN 'reply' ELSE 'chat' END,
                  CASE WHEN sender = 'team' THEN 'team replied: ' ELSE 'wrote in the team chat: ' END || substr(text, 1, 120),
                  created FROM intercom WHERE created < {cutoff};
         INSERT INTO events(volunteer_id, kind, detail, created)
           SELECT volunteer_id, 'redo', 'team asked for ' || step || ' again: ' || substr(reason, 1, 100), created FROM redos WHERE created < {cutoff};
         INSERT INTO events(volunteer_id, kind, detail, created)
           SELECT volunteer_id, 'sign-in', 'opened their link', created FROM sessions WHERE created < {cutoff};"
    ))
    .map_err(e)?;
    set_setting(c, "events_backfilled", &now().to_string())?;
    let after: i64 = c
        .query_row("SELECT COUNT(*) FROM events", [], |r| r.get(0))
        .map_err(e)?;
    Ok((after - before) as usize)
}

/// Before link previews were told apart, a chat app fetching a volunteer's link made a session
/// and a "sign-in" event, though nobody opened it (`last_seen` stays empty: no page was ever
/// shown). Once: relabel those events as previews and drop the sessions the fetcher got.
pub fn relabel_preview_signins(c: &Connection) -> Res<usize> {
    if setting(c, "preview_signins_relabelled")?.is_some() {
        return Ok(0);
    }
    let n = c
        .execute(
            "UPDATE events SET kind = 'preview', detail = 'a chat app fetched their link for a preview'
             WHERE kind = 'sign-in'
               AND volunteer_id IN (SELECT id FROM volunteers WHERE last_seen IS NULL)",
            [],
        )
        .map_err(e)?;
    c.execute(
        "DELETE FROM sessions WHERE volunteer_id IN (SELECT id FROM volunteers WHERE last_seen IS NULL)",
        [],
    )
    .map_err(e)?;
    set_setting(c, "preview_signins_relabelled", &now().to_string())?;
    Ok(n)
}

/// The newest events first: all volunteers, or one.
pub fn events(c: &Connection, vid: Option<i64>, limit: i64) -> Res<Vec<Event>> {
    let mut s = c
        .prepare("SELECT id, volunteer_id, kind, detail, created FROM events WHERE (?1 IS NULL OR volunteer_id = ?1) ORDER BY created DESC, id DESC LIMIT ?2")
        .map_err(e)?;
    let rows = s
        .query_map(params![vid, limit], |r| {
            Ok(Event {
                id: r.get(0)?,
                volunteer_id: r.get(1)?,
                kind: r.get(2)?,
                detail: r.get(3)?,
                created: r.get(4)?,
            })
        })
        .map_err(e)?;
    rows.collect::<Result<Vec<_>, _>>().map_err(e)
}

pub fn set_trusted(c: &Connection, vid: i64, on: bool) -> Res<()> {
    c.execute(
        "UPDATE volunteers SET trusted=?1 WHERE id=?2",
        params![on as i64, vid],
    )
    .map_err(e)?;
    Ok(())
}

pub fn set_ic_muted(c: &Connection, vid: i64, on: bool) -> Res<()> {
    c.execute(
        "UPDATE volunteers SET ic_muted=?1 WHERE id=?2",
        params![on as i64, vid],
    )
    .map_err(e)?;
    Ok(())
}

/// One intercom message. `sender` is "vol" (the volunteer) or "team".
#[derive(Clone, Debug)]
pub struct IcMessage {
    pub id: i64,
    pub volunteer_id: i64,
    pub sender: String,
    pub text: String,
    /// Where the volunteer was when they wrote it, e.g. "F12a".
    pub context: Option<String>,
    /// Attachment, relative to the data folder.
    pub file: Option<String>,
    pub file_name: Option<String>,
    pub file_size: i64,
    pub created: i64,
    /// Read by the other side.
    pub seen: bool,
}

const IC_COLS: &str =
    "id, volunteer_id, sender, text, context, file, file_name, file_size, created, seen";

fn ic_row(r: &rusqlite::Row) -> rusqlite::Result<IcMessage> {
    Ok(IcMessage {
        id: r.get(0)?,
        volunteer_id: r.get(1)?,
        sender: r.get(2)?,
        text: r.get(3)?,
        context: r.get(4)?,
        file: r.get(5)?,
        file_name: r.get(6)?,
        file_size: r.get(7)?,
        created: r.get(8)?,
        seen: r.get::<_, i64>(9)? != 0,
    })
}

pub struct NewIc<'a> {
    pub volunteer_id: i64,
    pub sender: &'a str,
    pub text: &'a str,
    pub context: Option<&'a str>,
    pub file: Option<&'a str>,
    pub file_name: Option<&'a str>,
    pub file_size: i64,
}

pub fn ic_insert(c: &Connection, m: &NewIc) -> Res<i64> {
    c.execute(
        "INSERT INTO intercom(volunteer_id, sender, text, context, file, file_name, file_size, created)
         VALUES(?1, ?2, ?3, ?4, ?5, ?6, ?7, ?8)",
        params![m.volunteer_id, m.sender, m.text, m.context, m.file, m.file_name, m.file_size, now()],
    )
    .map_err(e)?;
    Ok(c.last_insert_rowid())
}

/// A volunteer's thread, oldest first, after message `after` (0 for all).
pub fn ic_messages(c: &Connection, vid: i64, after: i64) -> Res<Vec<IcMessage>> {
    let mut s = c
        .prepare(&format!(
            "SELECT {IC_COLS} FROM intercom WHERE volunteer_id=?1 AND id>?2 ORDER BY id"
        ))
        .map_err(e)?;
    let rows = s.query_map(params![vid, after], ic_row).map_err(e)?;
    rows.collect::<Result<Vec<_>, _>>().map_err(e)
}

pub fn ic_message(c: &Connection, id: i64) -> Res<Option<IcMessage>> {
    c.query_row(
        &format!("SELECT {IC_COLS} FROM intercom WHERE id=?1"),
        [id],
        ic_row,
    )
    .optional()
    .map_err(e)
}

/// Messages a volunteer sent since `since` (for the rate limit).
pub fn ic_sent_since(c: &Connection, vid: i64, since: i64) -> Res<i64> {
    c.query_row(
        "SELECT COUNT(*) FROM intercom WHERE volunteer_id=?1 AND sender='vol' AND created>=?2",
        params![vid, since],
        |r| r.get(0),
    )
    .map_err(e)
}

/// Marks what `sender` wrote in this thread as read by the other side.
pub fn ic_mark_seen(c: &Connection, vid: i64, sender: &str) -> Res<()> {
    c.execute(
        "UPDATE intercom SET seen=1 WHERE volunteer_id=?1 AND sender=?2 AND seen=0",
        params![vid, sender],
    )
    .map_err(e)?;
    Ok(())
}

/// Unread messages from `sender` in a thread.
pub fn ic_unread(c: &Connection, vid: i64, sender: &str) -> Res<i64> {
    c.query_row(
        "SELECT COUNT(*) FROM intercom WHERE volunteer_id=?1 AND sender=?2 AND seen=0",
        params![vid, sender],
        |r| r.get(0),
    )
    .map_err(e)
}

/// A browser a volunteer asked us to notify (Web Push).
#[derive(Clone, Debug)]
pub struct PushSub {
    pub endpoint: String,
    pub p256dh: String,
    pub auth: String,
}

/// Adds a subscription, or moves an endpoint to this volunteer with fresh keys.
pub fn push_add(c: &Connection, vid: i64, s: &PushSub) -> Res<()> {
    c.execute(
        "INSERT INTO push_subs(volunteer_id, endpoint, p256dh, auth, created) VALUES(?1, ?2, ?3, ?4, ?5)
         ON CONFLICT(endpoint) DO UPDATE SET volunteer_id=?1, p256dh=?3, auth=?4, created=?5",
        params![vid, s.endpoint, s.p256dh, s.auth, now()],
    )
    .map_err(e)?;
    Ok(())
}

pub fn push_remove(c: &Connection, vid: i64, endpoint: &str) -> Res<()> {
    c.execute(
        "DELETE FROM push_subs WHERE volunteer_id=?1 AND endpoint=?2",
        params![vid, endpoint],
    )
    .map_err(e)?;
    Ok(())
}

/// Drops an endpoint the push service says no longer exists.
pub fn push_gone(c: &Connection, endpoint: &str) -> Res<()> {
    c.execute("DELETE FROM push_subs WHERE endpoint=?1", [endpoint])
        .map_err(e)?;
    Ok(())
}

pub fn push_subs(c: &Connection, vid: i64) -> Res<Vec<PushSub>> {
    let mut s = c
        .prepare("SELECT endpoint, p256dh, auth FROM push_subs WHERE volunteer_id=?1 ORDER BY id")
        .map_err(e)?;
    let rows = s
        .query_map([vid], |r| {
            Ok(PushSub {
                endpoint: r.get(0)?,
                p256dh: r.get(1)?,
                auth: r.get(2)?,
            })
        })
        .map_err(e)?;
    rows.collect::<Result<Vec<_>, _>>().map_err(e)
}

/// One row per thread: volunteer id, messages, unread from the volunteer, last message time.
pub fn ic_threads(c: &Connection) -> Res<Vec<(i64, i64, i64, i64)>> {
    let mut s = c
        .prepare(
            "SELECT volunteer_id, COUNT(*), SUM(sender='vol' AND seen=0), MAX(created)
             FROM intercom GROUP BY volunteer_id ORDER BY MAX(created) DESC",
        )
        .map_err(e)?;
    let rows = s
        .query_map([], |r| Ok((r.get(0)?, r.get(1)?, r.get(2)?, r.get(3)?)))
        .map_err(e)?;
    rows.collect::<Result<Vec<_>, _>>().map_err(e)
}

/// Uploads made before revisions were recorded: (id, step key, booklet version).
pub fn uploads_without_rev(c: &Connection) -> Res<Vec<(i64, String, Option<String>)>> {
    let mut s = c
        .prepare("SELECT id, step, booklet FROM uploads WHERE rev IS NULL")
        .map_err(e)?;
    let rows = s
        .query_map([], |r| Ok((r.get(0)?, r.get(1)?, r.get(2)?)))
        .map_err(e)?
        .collect::<Result<Vec<_>, _>>()
        .map_err(e)?;
    Ok(rows)
}

pub fn set_rev(c: &Connection, id: i64, rev: u32) -> Res<()> {
    c.execute("UPDATE uploads SET rev=?1 WHERE id=?2", params![rev, id])
        .map_err(e)?;
    Ok(())
}

/// A new check result for a stored file (the answer key or the record of changes moved on).
pub fn set_outcome(c: &Connection, id: i64, verdict: &str, outcome: &str) -> Res<()> {
    c.execute(
        "UPDATE uploads SET verdict=?1, outcome=?2 WHERE id=?3",
        params![verdict, outcome, id],
    )
    .map_err(e)?;
    Ok(())
}

/// A recheck's result, with the cadmpeg that produced it.
pub fn set_rechecked(
    c: &Connection,
    id: i64,
    verdict: &str,
    outcome: &str,
    checker: Option<&str>,
) -> Res<()> {
    c.execute(
        "UPDATE uploads SET verdict=?1, outcome=?2, checker=?3 WHERE id=?4",
        params![verdict, outcome, checker, id],
    )
    .map_err(e)?;
    Ok(())
}

/// "Don't ask for this one": a redo suggestion the team decided against.
pub fn dismiss_change(c: &Connection, vid: i64, step: &str, booklet: &str) -> Res<()> {
    c.execute(
        "INSERT OR IGNORE INTO change_dismissals(volunteer_id, step, booklet, created) VALUES(?1, ?2, ?3, ?4)",
        params![vid, step, booklet, now()],
    )
    .map_err(e)?;
    Ok(())
}

pub fn change_dismissed(c: &Connection, vid: i64, step: &str, booklet: &str) -> Res<bool> {
    c.query_row(
        "SELECT COUNT(*) FROM change_dismissals WHERE volunteer_id=?1 AND step=?2 AND booklet=?3",
        params![vid, step, booklet],
        |r| r.get::<_, i64>(0),
    )
    .map(|n| n > 0)
    .map_err(e)
}

/// Removes an upload row and returns where its file was stored (a test file, or one sent by
/// mistake). Redos that pointed at it keep pointing at the upload before it.
pub fn delete_upload(c: &Connection, id: i64) -> Res<Option<(i64, String, String)>> {
    let row: Option<(i64, String, String)> = c
        .query_row(
            "SELECT volunteer_id, step, stored_path FROM uploads WHERE id=?1",
            [id],
            |r| Ok((r.get(0)?, r.get(1)?, r.get(2)?)),
        )
        .optional()
        .map_err(e)?;
    if row.is_some() {
        // A builder result keeps its row (status, error) without the deleted file.
        c.execute(
            "UPDATE builder_results SET upload_id=NULL WHERE upload_id=?1",
            [id],
        )
        .map_err(e)?;
        c.execute("DELETE FROM uploads WHERE id=?1", [id])
            .map_err(e)?;
    }
    Ok(row)
}

pub fn keep_upload(c: &Connection, vid: i64, upload_id: i64, note: &str) -> Res<()> {
    c.execute(
        "UPDATE uploads SET kept=1, note=?1 WHERE id=?2 AND volunteer_id=?3",
        params![note, upload_id, vid],
    )
    .map_err(e)?;
    Ok(())
}

pub fn uploads_for(c: &Connection, vid: i64) -> Res<Vec<Upload>> {
    let mut s = c
        .prepare(&format!(
            "SELECT {UP_COLS} FROM uploads WHERE volunteer_id=?1 ORDER BY id"
        ))
        .map_err(e)?;
    let rows = s.query_map([vid], up_row).map_err(e)?;
    rows.collect::<Result<Vec<_>, _>>().map_err(e)
}

pub fn upload(c: &Connection, id: i64) -> Res<Option<Upload>> {
    c.query_row(
        &format!("SELECT {UP_COLS} FROM uploads WHERE id=?1"),
        [id],
        up_row,
    )
    .optional()
    .map_err(e)
}

pub fn recent_uploads(c: &Connection, limit: i64) -> Res<Vec<Upload>> {
    let mut s = c
        .prepare(&format!(
            "SELECT {UP_COLS} FROM uploads ORDER BY id DESC LIMIT ?1"
        ))
        .map_err(e)?;
    let rows = s.query_map([limit], up_row).map_err(e)?;
    rows.collect::<Result<Vec<_>, _>>().map_err(e)
}

pub fn skip(c: &Connection, vid: i64, step: &str) -> Res<()> {
    c.execute(
        "INSERT OR REPLACE INTO skips(volunteer_id, step, created) VALUES(?1, ?2, ?3)",
        params![vid, step, now()],
    )
    .map_err(e)?;
    Ok(())
}

pub fn skips_for(c: &Connection, vid: i64) -> Res<Vec<String>> {
    let mut s = c
        .prepare("SELECT step FROM skips WHERE volunteer_id=?1")
        .map_err(e)?;
    let rows = s.query_map([vid], |r| r.get(0)).map_err(e)?;
    rows.collect::<Result<Vec<_>, _>>().map_err(e)
}

/// The team asking for a file again. It stays open until a file newer than `after_upload`
/// (the one that was there when we asked) arrives for that step.
#[derive(Clone, Debug)]
pub struct Redo {
    pub id: i64,
    pub step: String,
    pub reason: String,
    pub after_upload: Option<i64>,
    pub created: i64,
    /// The version this redo asks for: 2 means "P04c-v2".
    pub version: i64,
}

/// Records a redo, one version up from the last one asked for this step (the first redo is 2).
pub fn insert_redo(
    c: &Connection,
    vid: i64,
    step: &str,
    reason: &str,
    after_upload: Option<i64>,
) -> Res<i64> {
    c.execute(
        "INSERT INTO redos(volunteer_id, step, reason, after_upload, created, version)
         VALUES(?1, ?2, ?3, ?4, ?5,
           (SELECT COALESCE(MAX(version), 1) + 1 FROM redos WHERE volunteer_id=?1 AND step=?2))",
        params![vid, step, reason, after_upload, now()],
    )
    .map_err(e)?;
    Ok(c.last_insert_rowid())
}

/// Every redo request for a volunteer, oldest first; the caller decides which are still open.
pub fn redos_for(c: &Connection, vid: i64) -> Res<Vec<Redo>> {
    let mut s = c
        .prepare("SELECT id, step, reason, after_upload, created, version FROM redos WHERE volunteer_id=?1 ORDER BY id")
        .map_err(e)?;
    let rows = s
        .query_map([vid], |r| {
            Ok(Redo {
                id: r.get(0)?,
                step: r.get(1)?,
                reason: r.get(2)?,
                after_upload: r.get(3)?,
                created: r.get(4)?,
                version: r.get::<_, Option<i64>>(5)?.unwrap_or(2),
            })
        })
        .map_err(e)?;
    rows.collect::<Result<Vec<_>, _>>().map_err(e)
}

/// Withdraws a redo that is still open. One the volunteer already answered stays, so the
/// version it gave its file keeps its name.
pub fn withdraw_redo(c: &Connection, vid: i64, id: i64) -> Res<()> {
    c.execute(
        "DELETE FROM redos WHERE id=?1 AND volunteer_id=?2 AND NOT EXISTS (SELECT 1 FROM uploads u
           WHERE u.volunteer_id=redos.volunteer_id AND u.step=redos.step AND u.id > COALESCE(redos.after_upload, -1))",
        params![id, vid],
    )
    .map_err(e)?;
    Ok(())
}

/// A database row; not every column is shown everywhere.
#[allow(dead_code)]
#[derive(Clone, Debug)]
pub struct Question {
    pub id: i64,
    pub volunteer_id: i64,
    pub step: String,
    pub text: String,
    pub screenshot: Option<String>,
    pub created: i64,
    /// "ai_pending", "ai_answered", "open" (waiting for a person) or "answered".
    pub status: String,
    pub ai_answer: Option<String>,
    pub answer: Option<String>,
    pub answered_at: Option<i64>,
}

const Q_COLS: &str =
    "id, volunteer_id, step, text, screenshot, created, status, ai_answer, answer, answered_at";

fn q_row(r: &rusqlite::Row) -> rusqlite::Result<Question> {
    Ok(Question {
        id: r.get(0)?,
        volunteer_id: r.get(1)?,
        step: r.get(2)?,
        text: r.get(3)?,
        screenshot: r.get(4)?,
        created: r.get(5)?,
        status: r.get(6)?,
        ai_answer: r.get(7)?,
        answer: r.get(8)?,
        answered_at: r.get(9)?,
    })
}

pub fn insert_question(
    c: &Connection,
    vid: i64,
    step: &str,
    text: &str,
    shot: Option<&str>,
    status: &str,
) -> Res<i64> {
    c.execute(
        "INSERT INTO questions(volunteer_id, step, text, screenshot, created, status) VALUES(?1, ?2, ?3, ?4, ?5, ?6)",
        params![vid, step, text, shot, now(), status],
    )
    .map_err(e)?;
    Ok(c.last_insert_rowid())
}

pub fn question(c: &Connection, id: i64) -> Res<Option<Question>> {
    c.query_row(
        &format!("SELECT {Q_COLS} FROM questions WHERE id=?1"),
        [id],
        q_row,
    )
    .optional()
    .map_err(e)
}

pub fn questions_for(c: &Connection, vid: i64, step: Option<&str>) -> Res<Vec<Question>> {
    let mut s = c
        .prepare(&format!(
            "SELECT {Q_COLS} FROM questions WHERE volunteer_id=?1 AND (?2 IS NULL OR step=?2) ORDER BY id"
        ))
        .map_err(e)?;
    let rows = s.query_map(params![vid, step], q_row).map_err(e)?;
    rows.collect::<Result<Vec<_>, _>>().map_err(e)
}

/// Questions waiting for a person, oldest first.
pub fn open_questions(c: &Connection) -> Res<Vec<Question>> {
    let mut s = c
        .prepare(&format!(
            "SELECT {Q_COLS} FROM questions WHERE status='open' ORDER BY id"
        ))
        .map_err(e)?;
    let rows = s.query_map([], q_row).map_err(e)?;
    rows.collect::<Result<Vec<_>, _>>().map_err(e)
}

pub fn recent_questions(c: &Connection, limit: i64) -> Res<Vec<Question>> {
    let mut s = c
        .prepare(&format!(
            "SELECT {Q_COLS} FROM questions ORDER BY id DESC LIMIT ?1"
        ))
        .map_err(e)?;
    let rows = s.query_map([limit], q_row).map_err(e)?;
    rows.collect::<Result<Vec<_>, _>>().map_err(e)
}

pub fn set_ai_answer(c: &Connection, id: i64, answer: &str, needs_person: bool) -> Res<()> {
    let status = if needs_person { "open" } else { "ai_answered" };
    c.execute(
        "UPDATE questions SET ai_answer=?1, status=?2 WHERE id=?3",
        params![answer, status, id],
    )
    .map_err(e)?;
    Ok(())
}

pub fn escalate(c: &Connection, vid: i64, id: i64) -> Res<()> {
    c.execute(
        "UPDATE questions SET status='open' WHERE id=?1 AND volunteer_id=?2 AND status!='answered'",
        params![id, vid],
    )
    .map_err(e)?;
    Ok(())
}

pub fn answer(c: &Connection, id: i64, text: &str) -> Res<bool> {
    let n = c
        .execute(
            "UPDATE questions SET answer=?1, status='answered', answered_at=?2 WHERE id=?3",
            params![text, now(), id],
        )
        .map_err(e)?;
    Ok(n > 0)
}

pub fn setting(c: &Connection, key: &str) -> Res<Option<String>> {
    c.query_row("SELECT value FROM settings WHERE key=?1", [key], |r| {
        r.get(0)
    })
    .optional()
    .map_err(e)
}

pub fn set_setting(c: &Connection, key: &str, value: &str) -> Res<()> {
    c.execute(
        "INSERT OR REPLACE INTO settings(key, value) VALUES(?1, ?2)",
        params![key, value],
    )
    .map_err(e)?;
    Ok(())
}

#[cfg(test)]
mod pair_format_tests {
    use super::*;

    fn schema_rows(c: &Connection) -> Vec<(String, String, Option<String>)> {
        c.prepare("SELECT type,name,sql FROM sqlite_master ORDER BY type,name")
            .unwrap()
            .query_map([], |r| Ok((r.get(0)?, r.get(1)?, r.get(2)?)))
            .unwrap()
            .collect::<Result<_, _>>()
            .unwrap()
    }

    fn assert_connection_pragmas(c: &Connection) {
        assert_eq!(
            c.query_row("PRAGMA foreign_keys", [], |r| r.get::<_, i64>(0))
                .unwrap(),
            1
        );
        assert_eq!(
            c.query_row("PRAGMA busy_timeout", [], |r| r.get::<_, i64>(0))
                .unwrap(),
            5000
        );
    }

    fn cleanup_db(path: &Path) {
        std::fs::remove_file(path).unwrap();
        for suffix in ["-wal", "-shm"] {
            let sidecar = format!("{}{suffix}", path.display());
            match std::fs::remove_file(sidecar) {
                Ok(()) => {}
                Err(err) if err.kind() == std::io::ErrorKind::NotFound => {}
                Err(err) => panic!("remove SQLite sidecar: {err}"),
            }
        }
    }

    fn old_schema_fixture(path: &Path) {
        let c = open(path).unwrap();
        assert_connection_pragmas(&c);
        create_volunteer(&c, "old-schema", "old-token").unwrap();
        c.execute_batch("DROP VIEW discord_storage;
            DROP TABLE pair_files;
            CREATE TABLE pair_files(pair_id INTEGER NOT NULL REFERENCES pairs(id),
                role TEXT NOT NULL CHECK(role IN ('model','sheet','pdf')),seq INTEGER NOT NULL,
                name TEXT NOT NULL,ext TEXT NOT NULL,sha256 TEXT NOT NULL,size INTEGER NOT NULL,
                PRIMARY KEY(pair_id,role,seq));
            INSERT INTO pairs(id,volunteer_id,source,program,native_ext,native_sha256,native_size,created,updated)
                VALUES(1,1,'portal','Creo','prt','old-native',10,0,0);
            INSERT INTO pair_files VALUES(1,'model',0,'old.prt','prt','old-file',3);").unwrap();
    }

    fn assert_old_data(c: &Connection) {
        assert_eq!(
            c.query_row("SELECT name FROM pair_files WHERE pair_id=1", [], |r| {
                r.get::<_, String>(0)
            })
            .unwrap(),
            "old.prt"
        );
        assert_eq!(
            c.query_row("SELECT native_sha256 FROM pairs WHERE id=1", [], |r| r
                .get::<_, String>(
                0
            ))
            .unwrap(),
            "old-native"
        );
        assert!(!c
            .prepare("PRAGMA foreign_key_check")
            .unwrap()
            .exists([])
            .unwrap());
    }

    #[test]
    fn concurrent_old_schema_migration_preserves_data() {
        let path =
            std::env::temp_dir().join(format!("portal-old-{:032x}.db", rand::random::<u128>()));
        old_schema_fixture(&path);
        let barrier = std::sync::Arc::new(std::sync::Barrier::new(2));
        let threads: Vec<_> = (0..2)
            .map(|_| {
                let path = path.clone();
                let barrier = barrier.clone();
                std::thread::spawn(move || {
                    barrier.wait();
                    let c = open(&path).unwrap();
                    assert_connection_pragmas(&c);
                    assert_old_data(&c);
                    assert_eq!(
                        c.query_row(
                            "SELECT sql FROM sqlite_master WHERE name='discord_storage'",
                            [],
                            |r| r.get::<_, String>(0)
                        )
                        .unwrap(),
                        DISCORD_STORAGE_SQL
                    );
                })
            })
            .collect();
        for thread in threads {
            thread.join().unwrap();
        }
        cleanup_db(&path);
    }

    #[test]
    fn migration_failure_rolls_back_schema_and_data() {
        let path = std::env::temp_dir().join(format!(
            "portal-rollback-{:032x}.db",
            rand::random::<u128>()
        ));
        old_schema_fixture(&path);
        let c = Connection::open(&path).unwrap();
        // Fail when saving the snapshot, after table rebuilding and all other DDL.
        c.execute_batch(
            "CREATE TRIGGER fail_migration BEFORE INSERT ON settings
            WHEN NEW.key='portal_schema_snapshot'
            BEGIN SELECT RAISE(ABORT, 'injected migration failure'); END;",
        )
        .unwrap();
        let before = schema_rows(&c);
        let version: i64 = c
            .query_row("PRAGMA schema_version", [], |r| r.get(0))
            .unwrap();
        assert!(open(&path)
            .unwrap_err()
            .contains("injected migration failure"));
        assert_eq!(schema_rows(&c), before);
        assert_eq!(
            c.query_row("PRAGMA schema_version", [], |r| r.get::<_, i64>(0))
                .unwrap(),
            version
        );
        assert_old_data(&c);
        assert!(!c
            .prepare("SELECT 1 FROM pragma_table_info('pair_files') WHERE name='kind'")
            .unwrap()
            .exists([])
            .unwrap());
        c.execute_batch("DROP TRIGGER fail_migration").unwrap();
        drop(c);
        let c = open(&path).unwrap();
        assert_connection_pragmas(&c);
        assert_old_data(&c);
        drop(c);
        cleanup_db(&path);
    }

    #[test]
    fn reopen_corrects_new_internal_test_rows() {
        let path =
            std::env::temp_dir().join(format!("portal-fixup-{:032x}.db", rand::random::<u128>()));
        old_schema_fixture(&path);
        let c = open(&path).unwrap();
        c.execute(
            "UPDATE pairs SET note='Internal test upload, not a submission.' WHERE id=1",
            [],
        )
        .unwrap();
        assert!(schema_current(&c).unwrap());
        drop(c);
        let c = open(&path).unwrap();
        assert_connection_pragmas(&c);
        assert_eq!(
            c.query_row("SELECT is_test FROM pairs WHERE id=1", [], |r| r
                .get::<_, i64>(0))
                .unwrap(),
            1
        );
        drop(c);
        cleanup_db(&path);
    }

    #[test]
    fn concurrent_open_and_read_only_reopen() {
        let path =
            std::env::temp_dir().join(format!("portal-open-{:032x}.db", rand::random::<u128>()));
        let barrier = std::sync::Arc::new(std::sync::Barrier::new(2));
        let threads: Vec<_> = (0..2)
            .map(|_| {
                let path = path.clone();
                let barrier = barrier.clone();
                std::thread::spawn(move || {
                    barrier.wait();
                    for _ in 0..40 {
                        let c = open(&path).unwrap();
                        assert_connection_pragmas(&c);
                        let sql: String = c
                            .query_row(
                                "SELECT sql FROM sqlite_master WHERE name='discord_storage'",
                                [],
                                |r| r.get(0),
                            )
                            .unwrap();
                        assert_eq!(sql, DISCORD_STORAGE_SQL);
                        c.prepare("SELECT * FROM discord_storage").unwrap();
                    }
                })
            })
            .collect();
        for thread in threads {
            thread.join().unwrap();
        }
        let c = open(&path).unwrap();
        let before = schema_rows(&c);
        let version: i64 = c
            .query_row("PRAGMA schema_version", [], |r| r.get(0))
            .unwrap();
        // A normal open must succeed even while another connection owns the writer lock.
        c.execute_batch("BEGIN IMMEDIATE").unwrap();
        let reopened = open(&path).unwrap();
        assert_connection_pragmas(&reopened);
        assert_eq!(before, schema_rows(&reopened));
        assert_eq!(
            version,
            reopened
                .query_row("PRAGMA schema_version", [], |r| r.get::<_, i64>(0))
                .unwrap()
        );
        c.execute_batch("ROLLBACK").unwrap();
        drop(reopened);
        // A stale definition invalidates the snapshot and is repaired atomically.
        c.execute_batch(
            "DROP VIEW discord_storage; CREATE VIEW discord_storage AS SELECT 1 AS stale",
        )
        .unwrap();
        drop(c);
        let repaired = open(&path).unwrap();
        assert_eq!(
            repaired
                .query_row(
                    "SELECT sql FROM sqlite_master WHERE name='discord_storage'",
                    [],
                    |r| r.get::<_, String>(0)
                )
                .unwrap(),
            DISCORD_STORAGE_SQL
        );
        drop(repaired);
        cleanup_db(&path);
    }

    #[test]
    fn cam_file_migration_preserves_drawings_and_is_repeatable() {
        let path = std::env::temp_dir().join(format!(
            "pair-cam-migration-{:032x}.db",
            rand::random::<u128>()
        ));
        let c = open(&path).unwrap();
        create_volunteer(&c, "cam-migration", "cam-token").unwrap();
        c.execute_batch("DROP VIEW discord_storage;
            DROP TABLE pair_files;
            CREATE TABLE pair_files(pair_id INTEGER NOT NULL REFERENCES pairs(id),
                role TEXT NOT NULL CHECK(role IN ('model','sheet','pdf')),seq INTEGER NOT NULL,
                name TEXT NOT NULL,ext TEXT NOT NULL,sha256 TEXT NOT NULL,size INTEGER NOT NULL,
                PRIMARY KEY(pair_id,role,seq));
            INSERT INTO pairs(id,volunteer_id,source,program,native_ext,native_sha256,native_size,created,updated)
                VALUES(1,1,'portal','Creo','prt','native-hash',10,0,0);
            INSERT INTO pair_files VALUES(1,'model',0,'part.prt','prt','model-hash',3);").unwrap();
        drop(c);
        let c = open(&path).unwrap();
        assert_eq!(
            c.query_row("SELECT name FROM pair_files WHERE role='model'", [], |r| {
                r.get::<_, String>(0)
            })
            .unwrap(),
            "part.prt"
        );
        c.execute("INSERT INTO pair_files(pair_id,role,seq,name,ext,sha256,size,kind,original_name,stored_path,created) VALUES(1,'nc',0,'part.nc','nc','nc-hash',5,'nc','part.nc','companions/batch/0.nc',10)",[]).unwrap();
        assert_eq!(bytes_for(&c, 1).unwrap(), 18);
        drop(c);
        let c = open(&path).unwrap();
        assert_eq!(
            c.query_row("SELECT COUNT(*) FROM pair_files", [], |r| r
                .get::<_, i64>(0))
                .unwrap(),
            2
        );
        assert!(!c
            .prepare("PRAGMA foreign_key_check")
            .unwrap()
            .exists([])
            .unwrap());
        drop(c);
        cleanup_db(&path);
    }

    #[test]
    fn unknown_status_migration_keeps_rows_indexes_and_foreign_keys() {
        let c = Connection::open_in_memory().unwrap();
        c.execute_batch("PRAGMA foreign_keys=ON;
            CREATE TABLE pairs(id INTEGER PRIMARY KEY, status TEXT CHECK(status IN ('new','checked','pass','partial','fail')),source_program TEXT);
            CREATE INDEX pairs_status ON pairs(status,id);
            CREATE TABLE pair_files(pair_id INTEGER REFERENCES pairs(id));
            INSERT INTO pairs VALUES(7,'pass','Future CAD');
            INSERT INTO pair_files VALUES(7);").unwrap();
        migrate_pair_statuses(&c).unwrap();
        migrate_pair_statuses(&c).unwrap();
        c.execute("UPDATE pairs SET status='unknown' WHERE id=7", [])
            .unwrap();
        assert_eq!(
            c.query_row("SELECT source_program FROM pairs WHERE id=7", [], |r| {
                r.get::<_, String>(0)
            })
            .unwrap(),
            "Future CAD"
        );
        assert!(c.execute("DELETE FROM pairs WHERE id=7", []).is_err());
        assert!(c
            .prepare("SELECT * FROM pairs INDEXED BY pairs_status")
            .is_ok());
        assert!(!c
            .prepare("PRAGMA foreign_key_check")
            .unwrap()
            .exists([])
            .unwrap());
    }

    /// The schema as main has it today (portal, skipped_built, probes, probe_kept), with only `kind` missing.
    #[test]
    fn builder_results_gain_kind_from_the_current_main_schema() {
        let c = Connection::open_in_memory().unwrap();
        c.execute_batch("PRAGMA foreign_keys=ON;
            CREATE TABLE volunteers(id INTEGER PRIMARY KEY);
            INSERT INTO volunteers VALUES(1);
            CREATE TABLE builder_batches(
              id INTEGER PRIMARY KEY, volunteer_id INTEGER NOT NULL REFERENCES volunteers(id),
              flow TEXT NOT NULL, builder TEXT NOT NULL, app_version TEXT NOT NULL,
              consent TEXT NOT NULL CHECK(consent IN ('private','cc0')), consent_note TEXT,
              via TEXT NOT NULL CHECK(via IN ('bot','refile','portal')), origin TEXT,
              results_sha256 TEXT NOT NULL, dir TEXT NOT NULL,
              built INTEGER NOT NULL, failed INTEGER NOT NULL, not_scripted INTEGER NOT NULL,
              created INTEGER NOT NULL, skipped_built INTEGER NOT NULL DEFAULT 0);
            CREATE TABLE builder_results(
              batch_id INTEGER NOT NULL REFERENCES builder_batches(id), recipe TEXT NOT NULL,
              status TEXT NOT NULL CHECK(status IN ('ok','failed','not_scripted','skipped_built')),
              error TEXT NOT NULL DEFAULT '', mitigations TEXT, seconds REAL, upload_id INTEGER,
              built_in TEXT, probes TEXT, probe_kept TEXT,
              PRIMARY KEY(batch_id, recipe));
            CREATE INDEX builder_results_upload ON builder_results(upload_id);
            INSERT INTO builder_batches VALUES(7,1,'solidworks-2026','b','34.4','cc0','n','portal','o','sha','d',1,0,0,99,2);
            INSERT INTO builder_results VALUES(7,'P01a','ok','',NULL,1.5,9,NULL,'[]','mass');
            INSERT INTO builder_results VALUES(7,'P09a','skipped_built','',NULL,NULL,NULL,'folder',NULL,NULL);").unwrap();
        for _ in 0..2 {
            migrate_builder_tables(&c).unwrap();
        }
        type Row = (String, String, String, Option<i64>, Option<String>);
        let rows: Vec<Row> = c
            .prepare("SELECT recipe,kind,status,upload_id,probe_kept FROM builder_results ORDER BY recipe")
            .unwrap()
            .query_map([], |r| Ok((r.get(0)?, r.get(1)?, r.get(2)?, r.get(3)?, r.get(4)?)))
            .unwrap()
            .collect::<Result<_, _>>()
            .unwrap();
        assert_eq!(
            rows,
            vec![
                (
                    "P01a".into(),
                    "model".into(),
                    "ok".into(),
                    Some(9),
                    Some("mass".into())
                ),
                (
                    "P09a".into(),
                    "model".into(),
                    "skipped_built".into(),
                    None,
                    None
                ),
            ]
        );
        let (consent, skipped): (String, i64) = c
            .query_row(
                "SELECT consent,skipped_built FROM builder_batches WHERE id=7",
                [],
                |r| Ok((r.get(0)?, r.get(1)?)),
            )
            .unwrap();
        assert_eq!((consent.as_str(), skipped), ("cc0", 2));
        // A drawing row of the same recipe sits beside the model row; a repeated (recipe, kind) does not.
        c.execute("INSERT INTO builder_results(batch_id,recipe,status,kind) VALUES(7,'P01a','ok','drawing')", []).unwrap();
        assert!(c.execute("INSERT INTO builder_results(batch_id,recipe,status,kind) VALUES(7,'P01a','failed','drawing')", []).is_err());
        assert!(c.execute("INSERT INTO builder_results(batch_id,recipe,status,kind) VALUES(7,'P02a','ok','sketch')", []).is_err());
        assert!(!c
            .prepare("PRAGMA foreign_key_check")
            .unwrap()
            .exists([])
            .unwrap());
    }

    #[test]
    fn builder_tables_migrate_to_portal_and_skipped_built_keeping_rows() {
        let c = Connection::open_in_memory().unwrap();
        c.execute_batch("PRAGMA foreign_keys=ON;
            CREATE TABLE volunteers(id INTEGER PRIMARY KEY);
            INSERT INTO volunteers VALUES(1);
            CREATE TABLE builder_batches(
              id INTEGER PRIMARY KEY, volunteer_id INTEGER NOT NULL REFERENCES volunteers(id),
              flow TEXT NOT NULL, builder TEXT NOT NULL, app_version TEXT NOT NULL,
              consent TEXT NOT NULL CHECK(consent IN ('private','cc0')), consent_note TEXT,
              via TEXT NOT NULL CHECK(via IN ('bot','refile')), origin TEXT,
              results_sha256 TEXT NOT NULL, dir TEXT NOT NULL,
              built INTEGER NOT NULL, failed INTEGER NOT NULL, not_scripted INTEGER NOT NULL,
              created INTEGER NOT NULL);
            CREATE TABLE builder_results(
              batch_id INTEGER NOT NULL REFERENCES builder_batches(id), recipe TEXT NOT NULL,
              status TEXT NOT NULL CHECK(status IN ('ok','failed','not_scripted')),
              error TEXT NOT NULL DEFAULT '', mitigations TEXT, seconds REAL, upload_id INTEGER,
              PRIMARY KEY(batch_id, recipe));
            CREATE INDEX builder_results_upload ON builder_results(upload_id);
            INSERT INTO builder_batches VALUES(5,1,'solidworks-2026','b1','34.4','private',NULL,'bot','o','sha','d',2,1,0,99);
            INSERT INTO builder_results VALUES(5,'P01a','ok','',NULL,1.5,7);
            INSERT INTO builder_results VALUES(5,'P02a','failed','boom','{}',NULL,NULL);").unwrap();
        for _ in 0..2 {
            migrate_builder_tables(&c).unwrap();
        }
        let (built, skipped, via): (i64, i64, String) = c
            .query_row(
                "SELECT built,skipped_built,via FROM builder_batches WHERE id=5",
                [],
                |r| Ok((r.get(0)?, r.get(1)?, r.get(2)?)),
            )
            .unwrap();
        assert_eq!((built, skipped, via.as_str()), (2, 0, "bot"));
        c.execute("INSERT INTO builder_batches(volunteer_id,flow,builder,app_version,consent,via,results_sha256,dir,built,failed,not_scripted,created,skipped_built) VALUES(1,'f','b','v','private','portal','s2','',0,0,0,1,3)", []).unwrap();
        let id = c.last_insert_rowid();
        c.execute("INSERT INTO builder_results(batch_id,recipe,status,built_in,probes,probe_kept) VALUES(?1,'P09a','skipped_built','folder','[]','k')", [id]).unwrap();
        assert_eq!(
            c.query_row(
                "SELECT error,seconds,upload_id FROM builder_results WHERE recipe='P01a'",
                [],
                |r| {
                    Ok((
                        r.get::<_, String>(0)?,
                        r.get::<_, f64>(1)?,
                        r.get::<_, i64>(2)?,
                    ))
                }
            )
            .unwrap(),
            (String::new(), 1.5, 7)
        );
        // Rows made before drawing companions are model rows; a drawing row of the same recipe can sit beside one.
        assert_eq!(
            c.query_row(
                "SELECT COUNT(*) FROM builder_results WHERE kind='model'",
                [],
                |r| r.get::<_, i64>(0)
            )
            .unwrap(),
            3
        );
        c.execute("INSERT INTO builder_results(batch_id,recipe,status,kind) VALUES(5,'P01a','ok','drawing')", []).unwrap();
        assert!(c
            .execute("DELETE FROM builder_batches WHERE id=5", [])
            .is_err());
        assert!(!c
            .prepare("PRAGMA foreign_key_check")
            .unwrap()
            .exists([])
            .unwrap());
    }
}

/// Progress intake includes identified Discord submissions and portal volunteers, never tests.
#[derive(Debug)]
pub struct ProgressPair {
    pub id: i64,
    pub bundle_id: Option<i64>,
    pub sha256: String,
    pub native_name: String,
    pub native_ext: String,
    pub step_name: Option<String>,
    pub step_sha256: Option<String>,
    pub created: i64,
    pub discord_user_id: Option<String>,
}
pub fn progress_pairs(c: &Connection) -> Res<Vec<ProgressPair>> {
    let mut s = c.prepare(&format!("SELECT p.id,p.native_sha256,COALESCE(p.native_name,'native.'||p.native_ext),p.native_ext,p.step_name,p.step_sha256,p.created,COALESCE(p.discord_user_id,v.discord_user_id),p.bundle_id FROM pairs p LEFT JOIN volunteers v ON v.id=p.volunteer_id WHERE p.is_test=0 AND COALESCE((SELECT is_test FROM bundles WHERE id=p.bundle_id),0)=0 AND {} AND (p.discord_user_id IS NOT NULL OR p.volunteer_id IS NOT NULL) ORDER BY p.id", crate::pairs::design_sql("p"))).map_err(e)?;
    let rows = s
        .query_map([], |r| {
            Ok(ProgressPair {
                id: r.get(0)?,
                sha256: r.get(1)?,
                native_name: r.get(2)?,
                native_ext: r.get(3)?,
                step_name: r.get(4)?,
                step_sha256: r.get(5)?,
                created: r.get(6)?,
                discord_user_id: r.get(7)?,
                bundle_id: r.get(8)?,
            })
        })
        .map_err(e)?;
    rows.collect::<Result<Vec<_>, _>>().map_err(e)
}
pub fn progress_snapshots(c: &Connection, pair: i64) -> Res<Vec<String>> {
    let mut s = c
        .prepare("SELECT snapshot FROM progress_snapshots WHERE pair_id=?1 ORDER BY id")
        .map_err(e)?;
    let rows = s.query_map([pair], |r| r.get(0)).map_err(e)?;
    rows.collect::<Result<Vec<_>, _>>().map_err(e)
}
/// One SQL statement makes consecutive deduplication atomic, even across portal processes.
pub fn progress_store(c: &Connection, pair: i64, snapshot: &str) -> Res<bool> {
    c.execute("INSERT INTO progress_snapshots(pair_id,stored_at,snapshot) SELECT ?1,?2,?3 WHERE COALESCE((SELECT snapshot FROM progress_snapshots WHERE pair_id=?1 ORDER BY id DESC LIMIT 1),'') != ?3", params![pair,now(),snapshot]).map(|n| n != 0).map_err(e)
}
pub fn progress_token(c: &Connection, pair: i64) -> Res<String> {
    use base64::Engine;
    use rand::RngCore;
    if let Some(token) = c
        .query_row(
            "SELECT token FROM progress_tokens WHERE pair_id=?1",
            [pair],
            |r| r.get::<_, String>(0),
        )
        .optional()
        .map_err(e)?
    {
        return Ok(token);
    }
    let mut bytes = [0u8; 32];
    rand::rngs::OsRng
        .try_fill_bytes(&mut bytes)
        .map_err(|_| "token randomness unavailable".to_string())?;
    let token = base64::engine::general_purpose::URL_SAFE_NO_PAD.encode(bytes);
    c.execute(
        "INSERT INTO progress_tokens(pair_id,token) VALUES(?1,?2) ON CONFLICT(pair_id) DO NOTHING",
        params![pair, token],
    )
    .map_err(e)?;
    c.query_row(
        "SELECT token FROM progress_tokens WHERE pair_id=?1",
        [pair],
        |r| r.get(0),
    )
    .map_err(e)
}
pub fn progress_token_pair(c: &Connection, token: &str) -> Res<Option<i64>> {
    use subtle::ConstantTimeEq;
    if token.len() != 43 {
        return Ok(None);
    }
    let mut s = c
        .prepare("SELECT pair_id,token FROM progress_tokens")
        .map_err(e)?;
    let rows = s
        .query_map([], |r| Ok((r.get::<_, i64>(0)?, r.get::<_, String>(1)?)))
        .map_err(e)?;
    let mut found = None;
    for row in rows {
        let (id, stored) = row.map_err(e)?;
        if bool::from(stored.as_bytes().ct_eq(token.as_bytes())) {
            found = Some(id);
        }
    }
    Ok(found)
}
pub fn progress_loss_links(
    c: &Connection,
) -> Res<std::collections::BTreeMap<String, crate::progress::LossLink>> {
    let mut s = c
        .prepare("SELECT code,title,url FROM progress_loss_links ORDER BY code")
        .map_err(e)?;
    let rows = s
        .query_map([], |r| {
            Ok((
                r.get(0)?,
                crate::progress::LossLink {
                    title: r.get(1)?,
                    url: r.get(2)?,
                },
            ))
        })
        .map_err(e)?;
    rows.collect::<Result<_, _>>().map_err(e)
}
pub fn progress_replace_links(
    c: &mut Connection,
    links: &std::collections::BTreeMap<String, crate::progress::LossLink>,
) -> Res<()> {
    let tx = c.transaction().map_err(e)?;
    tx.execute("DELETE FROM progress_loss_links", [])
        .map_err(e)?;
    for (code, link) in links {
        tx.execute(
            "INSERT INTO progress_loss_links(code,title,url) VALUES(?1,?2,?3)",
            params![code, link.title, link.url],
        )
        .map_err(e)?;
    }
    tx.commit().map_err(e)
}
