//! The resumable, capped scan of the files stored before the privacy scan existed, and the re-scan of held rows.
//!
//! Every stored recipe upload and every pair has `privacy_scan` NULL until it was scanned. A run takes the NULL rows
//! (rows that are or were released as CC0 or public first, then oldest first), scans each with the same inflate-aware
//! scan as at upload under the longer backfill limits, and records `privacy_hit` and `privacy_scan` (1 = finished,
//! 2 = stopped at a cap or failed, held). A hit also takes back any CC0 choice (the trigger in `db::migrate_privacy`).
//!
//! Resumable: a scanned row is never taken again. Capped: one run stops at a row count and at a wall-clock time.
//! Safe on the data: only the files intake itself scans are read (the design, its STEP, sheets, models, PDF,
//! companions and note attachments, not previews or links), a stored path with `..` or an absolute path is refused
//! (the row is held), a file that is missing leaves the row NULL to be retried (never clean), a symlink is never
//! followed, and one bad row (a panic, a database error) holds that row and the run goes on. What was matched is
//! never logged or stored: only row numbers.
use crate::privacy_scan::{self, Limits, Scan};
use rusqlite::Connection;
use std::path::{Component, Path, PathBuf};
use std::time::{Duration, Instant};

/// Rows scanned by one default run.
pub(crate) const DEFAULT_ROWS: usize = 100;
/// Seconds one default run may take (a row in progress finishes).
pub(crate) const DEFAULT_SECONDS: u64 = 240;
/// Files looked at under one pair's folder; more than this and the row is held.
const MAX_FILES_PER_PAIR: usize = 2000;
/// Rows looked at per table in one run, so a pile of rows whose files are missing cannot starve the rest.
const MAX_CANDIDATES: usize = 20_000;
/// Companion exports kept beside a recipe upload, as the page lists them.
const UPLOAD_COMPANIONS: [&str; 9] = [
    "pdf", "dxf", "zip", "tools", "nc", "tap", "txt", "step", "stp",
];

/// Which rows a run takes.
#[derive(Clone, Copy, Debug, PartialEq, Eq)]
pub(crate) enum Select {
    /// Rows never scanned (`privacy_scan` NULL).
    Unscanned,
    /// Rows whose scan stopped at a cap or failed (`privacy_scan` 2).
    Held,
    /// One row, scanned again whatever its state.
    One(&'static str, i64),
}

/// What one run did.
#[derive(Debug, Default, PartialEq, Eq)]
pub(crate) struct Summary {
    pub scanned: usize,
    pub flagged: usize,
    /// Rows whose scan stopped at its cap or failed: held private as well.
    pub capped: usize,
    /// Rows that were marked CC0 (or public) and are private now: (table, id). Row numbers only.
    pub demoted: Vec<(&'static str, i64)>,
    /// Rows whose files are missing: left NULL, to be retried.
    pub missing: usize,
    /// CC0 pairs that were kept from the public runner only because they were unscanned, scanned clean, and queued
    /// for it again (as `requeue-public` does): pair numbers.
    pub requeued: Vec<i64>,
    /// Rows that panicked or hit an error and were held: (table, id).
    pub failed: Vec<(&'static str, i64)>,
    /// Rows still waiting for a scan after this run.
    pub remaining: i64,
}

impl Summary {
    pub(crate) fn line(&self) -> String {
        format!(
            "privacy backfill: scanned {}, held private {} (of which scan capped or failed {}), CC0 taken back {}, queued for the public runner {}, files missing {}, still waiting {}",
            self.scanned,
            self.flagged,
            self.capped,
            self.demoted.len(),
            self.requeued.len(),
            self.missing,
            self.remaining
        )
    }
}

/// Every file under `dir` (not following symlinks), sorted, or None when there are more than `MAX_FILES_PER_PAIR`.
fn files_under(dir: &Path) -> Option<Vec<PathBuf>> {
    let mut out = Vec::new();
    let mut todo = vec![dir.to_path_buf()];
    while let Some(d) = todo.pop() {
        let Ok(read) = std::fs::read_dir(&d) else {
            continue;
        };
        for entry in read.flatten() {
            let Ok(kind) = entry.file_type() else {
                continue;
            };
            if kind.is_dir() {
                todo.push(entry.path());
            } else if kind.is_file() {
                out.push(entry.path());
                if out.len() > MAX_FILES_PER_PAIR {
                    return None;
                }
            }
        }
    }
    out.sort();
    Some(out)
}

/// A stored path that stays under the data folder: relative, with no `..`, not empty.
fn safe_relative(stored: &str) -> bool {
    let p = Path::new(stored);
    !stored.is_empty()
        && !p.is_absolute()
        && p.components()
            .all(|c| matches!(c, Component::Normal(_) | Component::CurDir))
}

/// What to scan for one row.
enum Files {
    /// These files (all exist).
    Some(Vec<PathBuf>),
    /// Nothing to scan on disk: the row stays NULL.
    Missing,
    /// The row cannot be scanned safely (a stored path outside the data folder, too many files): held.
    Refused,
}

/// The files of one upload: the design and the companion exports beside it.
fn upload_files(data: &Path, stored: &str) -> Files {
    if !safe_relative(stored) {
        return Files::Refused;
    }
    let main = data.join(stored);
    if !main.is_file() {
        return Files::Missing;
    }
    let mut files = vec![main.clone()];
    for e in UPLOAD_COMPANIONS {
        let p = main.with_extension(e);
        if p != main && p.is_file() {
            files.push(p);
        }
    }
    Files::Some(files)
}

/// The files of one pair that intake scans: `native.*`, `step.step`, `sheet.pdf`, and everything under `models/`,
/// `sheets/`, `companions/` and `notes/`. Not previews, thumbnails or anything derived.
fn pair_files(data: &Path, id: i64) -> Files {
    let root = data.join("pairs").join(id.to_string());
    let Some(all) = files_under(&root) else {
        return Files::Refused;
    };
    let mut has_native = false;
    let mut files = Vec::new();
    for f in all {
        let Ok(rel) = f.strip_prefix(&root) else {
            continue;
        };
        let mut parts = rel.components();
        let first = parts
            .next()
            .and_then(|c| c.as_os_str().to_str())
            .unwrap_or("");
        let single = parts.next().is_none();
        let wanted = if single {
            first == "step.step" || first == "sheet.pdf" || first.starts_with("native.")
        } else {
            matches!(first, "models" | "sheets" | "companions" | "notes")
        };
        if wanted {
            has_native |= single && first.starts_with("native.");
            files.push(f);
        }
    }
    if has_native {
        Files::Some(files)
    } else {
        Files::Missing
    }
}

fn was_released(c: &Connection, table: &str, id: i64) -> Result<bool, String> {
    let sql = if table == "uploads" {
        "SELECT consent='cc0' FROM uploads WHERE id=?1"
    } else {
        "SELECT consent='cc0' OR status='public' FROM pairs WHERE id=?1"
    };
    c.query_row(sql, [id], |r| r.get(0))
        .map_err(|e| e.to_string())
}

/// Scans one row and records it. Never panics out: a panic or an error holds the row.
fn one(
    c: &Connection,
    data: &Path,
    table: &'static str,
    id: i64,
    limits: Limits,
    explicit: bool,
    out: &mut Summary,
) {
    let attempt = std::panic::catch_unwind(std::panic::AssertUnwindSafe(
        || -> Result<Option<Scan>, String> {
            let files = if table == "uploads" {
                let stored: String = c
                    .query_row("SELECT stored_path FROM uploads WHERE id=?1", [id], |r| {
                        r.get(0)
                    })
                    .map_err(|e| e.to_string())?;
                upload_files(data, &stored)
            } else {
                pair_files(data, id)
            };
            let scan = match files {
                Files::Missing => {
                    // Left NULL (never clean), but marked as tried so a rotating rescan does not stay on it.
                    let _ = c.execute(
                        &format!("UPDATE {table} SET privacy_tried=?2 WHERE id=?1"),
                        rusqlite::params![id, crate::db::now()],
                    );
                    return Ok(None);
                }
                Files::Refused => Scan {
                    hit: false,
                    complete: false,
                },
                Files::Some(files) => {
                    privacy_scan::scan_files(files.iter().map(PathBuf::as_path), limits)
                }
            };
            let released = was_released(c, table, id)?;
            // Recorded after the scan: a crash in between leaves the row NULL, and the next run takes it again.
            // Only an explicit rescan may clear a hit or a cap; the ordinary pass only fills in rows never scanned, and
            // cannot undo a flag a late attachment set while it was scanning.
            if explicit {
                crate::db::set_privacy_rescan(c, table, id, scan.hold(), scan.state())?;
            } else {
                crate::db::set_privacy(c, table, id, scan.hold(), scan.state())?;
            }
            if scan.hold() && released {
                out.demoted.push((table, id));
            }
            if !scan.hold() && table == "pairs" && requeue_public(c, data, id)? {
                out.requeued.push(id);
            }
            Ok(Some(scan))
        },
    ));
    let scan = match attempt {
        Ok(Ok(Some(scan))) => scan,
        Ok(Ok(None)) => {
            out.missing += 1;
            return;
        }
        Ok(Err(e)) => return fail(c, table, id, &format!("error: {e}"), out),
        Err(_) => return fail(c, table, id, "panic", out),
    };
    out.scanned += 1;
    if scan.hold() {
        out.flagged += 1;
        if !scan.complete {
            out.capped += 1;
            eprintln!("privacy backfill: {table} #{id} held (the scan stopped at a cap or failed)");
        }
    }
}

/// A CC0 pair that a finished clean scan now allows to go public, but that was checked on the VM instead of the
/// public runner only because it was unscanned (so it is not waiting, not judged by the public runner, not a test,
/// not a drawing, a note or a split zip): queued for the public runner the way `requeue-public` does, logged.
fn requeue_public(c: &Connection, data: &Path, id: i64) -> Result<bool, String> {
    use rusqlite::OptionalExtension;
    let row: Option<(i64, Option<i64>, String)> = c
        .query_row(
            "SELECT 1, volunteer_id, native_ext FROM pairs WHERE id=?1 AND consent='cc0' AND is_test=0
               AND privacy_scan=1 AND privacy_hit=0 AND status IN ('pass','partial','fail','unknown','checked')
               AND checked_on IS NULL AND note_of IS NULL AND refiled IS NULL AND expanded IS NULL
               AND NOT EXISTS (SELECT 1 FROM pair_files WHERE pair_id=pairs.id AND role='sheet')",
            [id],
            |r| Ok((r.get(0)?, r.get(1)?, r.get(2)?)),
        )
        .optional()
        .map_err(|e| e.to_string())?;
    let Some((_, volunteer, ext)) = row else {
        return Ok(false);
    };
    if crate::pairs::not_a_design(&ext) {
        return Ok(false);
    }
    {
        use std::io::Write;
        let mut log = std::fs::OpenOptions::new()
            .create(true)
            .append(true)
            .open(data.join("requeue.log"))
            .map_err(|e| format!("requeue.log: {e}"))?;
        writeln!(
            log,
            "{}\tpublic\tpair {id}\tprivacy scan finished clean",
            crate::db::now()
        )
        .map_err(|e| format!("requeue.log: {e}"))?;
    }
    let n = c
        .execute(
            "UPDATE pairs SET status='public',reason=NULL,checked_on=NULL,large_claimed_until=NULL,large_claims=NULL,updated=?2 WHERE id=?1 AND privacy_scan=1 AND privacy_hit=0",
            rusqlite::params![id, crate::db::now()],
        )
        .map_err(|e| e.to_string())?;
    if n == 1 {
        if let Some(vid) = volunteer {
            let _ = crate::db::log_event(
                c,
                vid,
                "public requeue",
                &format!("pair {id}: privacy scan finished clean"),
            );
        }
    }
    Ok(n == 1)
}

/// A row that panicked or hit an error: held (never clean), logged by number.
fn fail(c: &Connection, table: &'static str, id: i64, why: &str, out: &mut Summary) {
    eprintln!("privacy backfill: {table} #{id} held after a {why}");
    let released = was_released(c, table, id).unwrap_or(false);
    match crate::db::set_privacy(c, table, id, true, privacy_scan::SCAN_CAPPED) {
        Ok(()) if released => out.demoted.push((table, id)),
        Ok(()) => {}
        // Not recorded: the row stays NULL (not released by any gate) and the next run takes it again.
        Err(e) => eprintln!("privacy backfill: {table} #{id} could not be marked held: {e}"),
    }
    out.failed.push((table, id));
    out.scanned += 1;
    out.flagged += 1;
    out.capped += 1;
}

/// The rows to take in one table: (released, last tried, id), at most `MAX_CANDIDATES`. For held rows the ones tried longest ago
/// first, so `privacy-rescan --held` rotates through them instead of taking the same rows every time.
fn candidates(
    c: &Connection,
    table: &'static str,
    select: Select,
) -> Result<Vec<(bool, i64, i64)>, String> {
    let released = if table == "uploads" {
        "consent='cc0'"
    } else {
        "(consent='cc0' OR status='public')"
    };
    let (filter, order, one_id) = match select {
        Select::Unscanned => ("privacy_scan IS NULL".to_string(), "id", None),
        Select::Held => (
            "privacy_scan=2".to_string(),
            "COALESCE(privacy_tried,0), id",
            None,
        ),
        Select::One(t, id) if t == table => ("id=?1".to_string(), "id", Some(id)),
        Select::One(..) => return Ok(Vec::new()),
    };
    let sql = format!(
        "SELECT {released}, COALESCE(privacy_tried,0), id FROM {table} WHERE {filter} ORDER BY {order} LIMIT {MAX_CANDIDATES}"
    );
    let mut q = c.prepare(&sql).map_err(|e| e.to_string())?;
    let map = |r: &rusqlite::Row| {
        Ok((
            r.get::<_, bool>(0)?,
            r.get::<_, i64>(1)?,
            r.get::<_, i64>(2)?,
        ))
    };
    let ids: Result<Vec<(bool, i64, i64)>, rusqlite::Error> = match one_id {
        Some(id) => q.query_map([id], map).and_then(|rows| rows.collect()),
        None => q.query_map([], map).and_then(|rows| rows.collect()),
    };
    ids.map_err(|e| e.to_string())
}

/// Scans up to `max_rows` rows in at most `max_time` (a row in progress finishes).
pub(crate) fn run(
    data: &Path,
    select: Select,
    max_rows: usize,
    max_time: Duration,
) -> Result<Summary, String> {
    run_with(data, select, max_rows, max_time, Limits::BACKFILL)
}

pub(crate) fn run_with(
    data: &Path,
    select: Select,
    max_rows: usize,
    max_time: Duration,
    limits: Limits,
) -> Result<Summary, String> {
    let c = Connection::open(data.join("portal.db")).map_err(|e| format!("database: {e}"))?;
    c.busy_timeout(Duration::from_secs(10))
        .map_err(|e| e.to_string())?;
    let started = Instant::now();
    let mut out = Summary::default();
    // One list over both tables: every row that is or was released (CC0 or public) first, wherever it lives, then
    // the rest, each group in table and id order (or, for held rows, least recently tried first).
    let mut todo: Vec<(bool, i64, usize, &'static str, i64)> = Vec::new();
    for (n, table) in crate::db::PRIVACY_TABLES.into_iter().enumerate() {
        todo.extend(
            candidates(&c, table, select)?
                .into_iter()
                .map(|(released, tried, id)| (released, tried, n, table, id)),
        );
    }
    // Released rows first, then (for held rows) the ones tried longest ago, then table and id order.
    todo.sort_by_key(|(released, tried, n, _, id)| (!*released, *tried, *n, *id));
    let explicit = select != Select::Unscanned;
    for (_, _, _, table, id) in todo {
        if out.scanned >= max_rows || started.elapsed() >= max_time {
            break;
        }
        one(&c, data, table, id, limits, explicit, &mut out);
    }
    out.remaining = remaining(&c)?;
    Ok(out)
}

/// Rows not scanned yet.
pub(crate) fn remaining(c: &Connection) -> Result<i64, String> {
    let mut n = 0;
    for table in crate::db::PRIVACY_TABLES {
        n += c
            .query_row(
                &format!("SELECT COUNT(*) FROM {table} WHERE privacy_scan IS NULL"),
                [],
                |r| r.get::<_, i64>(0),
            )
            .map_err(|e| e.to_string())?;
    }
    Ok(n)
}

/// Runs `f` while holding the backfill's file lock, or returns None at once when another copy (or the command)
/// holds it.
pub(crate) fn locked<T>(data: &Path, f: impl FnOnce() -> T) -> Result<Option<T>, String> {
    use std::os::fd::AsRawFd;
    let lock = std::fs::OpenOptions::new()
        .create(true)
        .truncate(false)
        .write(true)
        .open(data.join(".privacy-backfill.lock"))
        .map_err(|e| e.to_string())?;
    // SAFETY: `lock` owns a valid descriptor until it is dropped at the end of this function.
    if unsafe { libc::flock(lock.as_raw_fd(), libc::LOCK_EX | libc::LOCK_NB) } != 0 {
        return Ok(None);
    }
    let result = f();
    drop(lock);
    Ok(Some(result))
}

/// One pass of the running site, if no other copy is doing one. Returns None when there was nothing to do.
pub(crate) fn run_locked(data: &Path) -> Result<Option<Summary>, String> {
    let done = locked(data, || {
        run(
            data,
            Select::Unscanned,
            DEFAULT_ROWS,
            Duration::from_secs(DEFAULT_SECONDS),
        )
    })?;
    match done {
        Some(summary) => {
            let summary = summary?;
            Ok((summary.scanned > 0).then_some(summary))
        }
        None => Ok(None),
    }
}

#[cfg(test)]
mod tests {
    use super::*;
    use crate::db;
    use crate::privacy_scan::fixtures::*;

    const WIN: &str = "C:\\Users\\alice\\Documents\\bracket.ipt";

    fn data_dir(tag: &str) -> PathBuf {
        let d = std::env::temp_dir().join(format!(
            "privbackfill-{tag}-{:032x}",
            rand::random::<u128>()
        ));
        std::fs::create_dir_all(d.join("uploads")).expect("uploads");
        std::fs::create_dir_all(d.join("pairs")).expect("pairs");
        d
    }

    fn upload(c: &Connection, name: &str, consent: &str) -> i64 {
        c.execute(
            "INSERT INTO uploads(volunteer_id,step,original_name,stored_path,sha256,size,created,verdict,outcome,consent) VALUES(1,'inventor-2025:P01a',?1,?2,'h',1,0,'unchecked','{}',?3)",
            rusqlite::params![name, format!("uploads/{name}"), consent],
        )
        .expect("insert upload");
        c.last_insert_rowid()
    }

    fn pair(c: &Connection, n: i64, consent: &str, status: &str) -> i64 {
        c.execute(
            "INSERT INTO pairs(id,volunteer_id,source,program,native_ext,native_sha256,native_size,consent,status,created,updated) VALUES(?1,1,'portal','Inventor','ipt',?2,1,?3,?4,0,0)",
            rusqlite::params![n, format!("sha{n}"), consent, status],
        )
        .expect("insert pair");
        n
    }

    fn state(c: &Connection, table: &str, id: i64) -> (String, bool, Option<i64>) {
        c.query_row(
            &format!("SELECT consent,privacy_hit,privacy_scan FROM {table} WHERE id=?1"),
            [id],
            |r| Ok((r.get(0)?, r.get::<_, i64>(1)? != 0, r.get(2)?)),
        )
        .expect("row")
    }

    #[test]
    fn a_flagged_row_can_never_hold_cc0_whoever_writes_it() {
        let dir = data_dir("guard");
        let c = db::open(&dir.join("portal.db")).expect("open");
        db::create_volunteer(&c, "maker", "tok").expect("volunteer");
        // Inserted already flagged and marked CC0: stored private.
        c.execute(
            "INSERT INTO uploads(volunteer_id,step,original_name,stored_path,sha256,size,created,verdict,outcome,consent,consent_note,consent_at,privacy_hit) VALUES(1,'s','x','uploads/x','h',1,0,'unchecked','{}','cc0','said so',5,1)",
            [],
        )
        .expect("insert");
        let id = c.last_insert_rowid();
        assert_eq!(state(&c, "uploads", id).0, "private");
        // A later update to CC0 is turned back, and its evidence cleared.
        c.execute(
            "UPDATE uploads SET consent='cc0',consent_note='n',consent_at=9 WHERE id=?1",
            [id],
        )
        .expect("update");
        assert_eq!(state(&c, "uploads", id).0, "private");
        let note: Option<String> = c
            .query_row("SELECT consent_note FROM uploads WHERE id=?1", [id], |r| {
                r.get(0)
            })
            .expect("note");
        assert_eq!(note, None);
        // An unflagged CC0 row is released as before, until it is flagged.
        let ok = upload(&c, "ok", "cc0");
        assert_eq!(state(&c, "uploads", ok).0, "cc0");
        db::set_privacy(&c, "uploads", ok, true, 1).expect("flag");
        assert_eq!(state(&c, "uploads", ok), ("private".into(), true, Some(1)));
        // Pairs: the same, and a pair already waiting for the public runner goes back to the ordinary check.
        let waiting = pair(&c, 1, "cc0", "public");
        c.execute(
            "UPDATE pairs SET checked_on='public',large_claims=2 WHERE id=?1",
            [waiting],
        )
        .expect("claim");
        db::set_privacy(&c, "pairs", waiting, true, 1).expect("flag");
        let (consent, status): (String, String) = c
            .query_row(
                "SELECT consent,status FROM pairs WHERE id=?1",
                [waiting],
                |r| Ok((r.get(0)?, r.get(1)?)),
            )
            .expect("pair");
        assert_eq!((consent.as_str(), status.as_str()), ("private", "new"));
        c.execute(
            "INSERT INTO pairs(id,volunteer_id,source,program,native_ext,native_sha256,native_size,consent,status,created,updated,privacy_hit) VALUES(9,1,'portal','x','ipt','s9',1,'cc0','new',0,0,1)",
            [],
        )
        .expect("insert pair");
        assert_eq!(state(&c, "pairs", 9).0, "private");
        c.execute("UPDATE pairs SET consent='cc0' WHERE id=9", [])
            .expect("update");
        assert_eq!(state(&c, "pairs", 9).0, "private");
        // The columns and triggers survive being opened again.
        drop(c);
        let c = db::open(&dir.join("portal.db")).expect("reopen");
        c.execute("UPDATE pairs SET consent='cc0' WHERE id=9", [])
            .expect("update");
        assert_eq!(state(&c, "pairs", 9).0, "private");
        // A status-only update to 'public' on a flagged pair is turned back too (the trigger watches status).
        c.execute(
            "UPDATE pairs SET consent='private',status='new' WHERE id=9",
            [],
        )
        .expect("reset");
        c.execute("UPDATE pairs SET status='public' WHERE id=9", [])
            .expect("status only");
        let status: String = c
            .query_row("SELECT status FROM pairs WHERE id=9", [], |r| r.get(0))
            .expect("status");
        assert_eq!(
            status, "new",
            "a flagged pair cannot be set public by a status-only update"
        );
        let _ = std::fs::remove_dir_all(&dir);
    }

    fn write(dir: &Path, rel: &str, bytes: Vec<u8>) {
        let p = dir.join(rel);
        std::fs::create_dir_all(p.parent().expect("parent")).expect("dir");
        std::fs::write(p, bytes).expect("write");
    }

    fn quick(dir: &Path, select: Select, rows: usize) -> Summary {
        run(dir, select, rows, Duration::from_secs(120)).expect("run")
    }

    #[test]
    fn the_backfill_flags_stored_files_takes_back_cc0_and_resumes() {
        let dir = data_dir("run");
        let c = db::open(&dir.join("portal.db")).expect("open");
        db::create_volunteer(&c, "maker", "tok").expect("volunteer");
        // a: a path inside a raw deflate stream, marked CC0. b: clean. d: a companion export holds the path.
        // gone: the file is missing. p5: a pair whose model holds the path inside a zip member. p6: a clean pair.
        let a = upload(&c, "a.ipt", "cc0");
        write(&dir, "uploads/a.ipt", wrapped(&raw_deflate(&document(WIN))));
        let b = upload(&c, "b.ipt", "cc0");
        write(
            &dir,
            "uploads/b.ipt",
            wrapped(&raw_deflate(&document("a bracket"))),
        );
        let d = upload(&c, "d.ipt", "cc0");
        write(&dir, "uploads/d.ipt", noise(500, 4));
        write(
            &dir,
            "uploads/d.pdf",
            wrapped(&zlib(&document("/home/alice/work/"))),
        );
        let gone = upload(&c, "gone.ipt", "cc0");
        let p5 = pair(&c, 5, "cc0", "new");
        write(&dir, "pairs/5/native.ipt", noise(300, 7));
        write(
            &dir,
            "pairs/5/models/m.bin",
            zip_of(&[("x.txt", document(WIN))], false),
        );
        let p6 = pair(&c, 6, "cc0", "new");
        write(&dir, "pairs/6/native.ipt", noise(300, 8));
        drop(c);

        // One row per run: resumable, and capped.
        let first = quick(&dir, Select::Unscanned, 1);
        assert_eq!(first.scanned, 1);
        assert_eq!(
            first.remaining, 5,
            "five rows wait, the row without a file among them"
        );
        let second = quick(&dir, Select::Unscanned, 100);
        assert_eq!(second.scanned, 4, "the first row is never taken again");
        assert_eq!(second.missing, 1, "the row with no file is left for later");
        assert_eq!(second.remaining, 1);
        let mut demoted = first.demoted.clone();
        demoted.extend(second.demoted.clone());
        demoted.sort();
        assert_eq!(demoted, vec![("pairs", p5), ("uploads", a), ("uploads", d)]);
        let third = quick(&dir, Select::Unscanned, 100);
        assert_eq!((third.scanned, third.missing, third.remaining), (0, 1, 1));

        let c = Connection::open(dir.join("portal.db")).expect("open");
        assert_eq!(state(&c, "uploads", a), ("private".into(), true, Some(1)));
        assert_eq!(state(&c, "uploads", b), ("cc0".into(), false, Some(1)));
        assert_eq!(state(&c, "uploads", d), ("private".into(), true, Some(1)));
        // Never marked clean: still NULL, and still CC0 in the column, so it is not released by a handover.
        assert_eq!(state(&c, "uploads", gone), ("cc0".into(), false, None));
        assert_eq!(state(&c, "pairs", p5), ("private".into(), true, Some(1)));
        assert_eq!(state(&c, "pairs", p6), ("cc0".into(), false, Some(1)));
        // The file turns up later: the next run takes the row.
        drop(c);
        write(&dir, "uploads/gone.ipt", noise(100, 3));
        let late = quick(&dir, Select::Unscanned, 100);
        assert_eq!((late.scanned, late.remaining), (1, 0));
        // The summary holds no text from the files.
        let dump = format!("{:?}{}", second, second.line());
        assert!(!dump.contains("alice") && !dump.contains("Users"));
        let _ = std::fs::remove_dir_all(&dir);
    }

    #[test]
    fn rows_released_as_cc0_or_public_go_first() {
        let dir = data_dir("order");
        let c = db::open(&dir.join("portal.db")).expect("open");
        db::create_volunteer(&c, "maker", "tok").expect("volunteer");
        let private_old = upload(&c, "p1.ipt", "private");
        let cc0_new = upload(&c, "c2.ipt", "cc0");
        let private_new = upload(&c, "p3.ipt", "private");
        for n in ["p1.ipt", "c2.ipt", "p3.ipt"] {
            write(&dir, &format!("uploads/{n}"), noise(200, 1));
        }
        drop(c);
        let one = quick(&dir, Select::Unscanned, 1);
        assert_eq!(one.scanned, 1);
        let c = Connection::open(dir.join("portal.db")).expect("open");
        assert_eq!(
            state(&c, "uploads", cc0_new).2,
            Some(1),
            "the released row is scanned first"
        );
        assert_eq!(state(&c, "uploads", private_old).2, None);
        assert_eq!(state(&c, "uploads", private_new).2, None);
        let _ = std::fs::remove_dir_all(&dir);
    }

    #[test]
    fn only_the_files_intake_scans_are_read_and_nothing_outside_the_data_folder() {
        let dir = data_dir("scope");
        let c = db::open(&dir.join("portal.db")).expect("open");
        db::create_volunteer(&c, "maker", "tok").expect("volunteer");
        // A pair whose preview and link-like files hold a path but whose real files are clean: clean.
        let p1 = pair(&c, 1, "cc0", "new");
        write(&dir, "pairs/1/native.ipt", noise(300, 2));
        write(&dir, "pairs/1/preview.png", document(WIN));
        write(&dir, "pairs/1/thumbs/t.bin", document(WIN));
        // A symlink to a file with a path is not followed.
        let outside = dir.join("outside.txt");
        std::fs::write(&outside, document(WIN)).expect("write");
        std::os::unix::fs::symlink(&outside, dir.join("pairs/1/companions-link")).expect("symlink");
        // A pair with only its native file missing keeps NULL.
        let p2 = pair(&c, 2, "cc0", "new");
        write(&dir, "pairs/2/preview.png", noise(100, 5));
        // A stored path that climbs out of the data folder (or is absolute) is refused: the row is held.
        let up = upload(&c, "x.ipt", "cc0");
        c.execute(
            "UPDATE uploads SET stored_path='../outside.txt' WHERE id=?1",
            [up],
        )
        .expect("path");
        let abs = upload(&c, "y.ipt", "cc0");
        c.execute(
            "UPDATE uploads SET stored_path=?2 WHERE id=?1",
            rusqlite::params![abs, outside.to_str().expect("utf8")],
        )
        .expect("path");
        drop(c);
        let out = quick(&dir, Select::Unscanned, 100);
        assert_eq!(out.missing, 1, "the pair without a native file");
        let c = Connection::open(dir.join("portal.db")).expect("open");
        assert_eq!(state(&c, "pairs", p1), ("cc0".into(), false, Some(1)));
        assert_eq!(state(&c, "pairs", p2).2, None);
        assert_eq!(state(&c, "uploads", up), ("private".into(), true, Some(2)));
        assert_eq!(state(&c, "uploads", abs), ("private".into(), true, Some(2)));
        let _ = std::fs::remove_dir_all(&dir);
    }

    #[test]
    fn a_poison_row_is_held_and_the_run_goes_on() {
        let dir = data_dir("poison");
        let c = db::open(&dir.join("portal.db")).expect("open");
        db::create_volunteer(&c, "maker", "tok").expect("volunteer");
        let poison = upload(&c, "panic-poison.ipt", "cc0");
        write(&dir, "uploads/panic-poison.ipt", noise(100, 1));
        let fine = upload(&c, "fine.ipt", "private");
        write(&dir, "uploads/fine.ipt", noise(100, 2));
        drop(c);
        let out = quick(&dir, Select::Unscanned, 100);
        // The scan catches the panic itself and reports its files held; the run goes on to the next row.
        assert!(out.failed.is_empty());
        assert_eq!((out.scanned, out.capped), (2, 1));
        assert_eq!(out.remaining, 0);
        assert!(out.demoted.contains(&("uploads", poison)));
        let c = Connection::open(dir.join("portal.db")).expect("open");
        // The panic is caught inside the scan: the files are held (scan 2), never clean.
        assert_eq!(
            state(&c, "uploads", poison),
            ("private".into(), true, Some(2))
        );
        assert_eq!(
            state(&c, "uploads", fine),
            ("private".into(), false, Some(1))
        );
        let _ = std::fs::remove_dir_all(&dir);
    }

    #[test]
    fn privacy_rescan_takes_held_rows_and_one_row_again() {
        let dir = data_dir("rescan");
        let c = db::open(&dir.join("portal.db")).expect("open");
        db::create_volunteer(&c, "maker", "tok").expect("volunteer");
        let held = upload(&c, "h.ipt", "private");
        write(&dir, "uploads/h.ipt", noise(300, 6));
        // It was held by a cap earlier; now the cap is not hit.
        c.execute(
            "UPDATE uploads SET privacy_hit=1, privacy_scan=2 WHERE id=?1",
            [held],
        )
        .expect("held");
        let done = upload(&c, "d.ipt", "private");
        write(&dir, "uploads/d.ipt", wrapped(&raw_deflate(&document(WIN))));
        c.execute(
            "UPDATE uploads SET privacy_hit=0, privacy_scan=1 WHERE id=?1",
            [done],
        )
        .expect("scanned");
        drop(c);
        let nothing = quick(&dir, Select::Unscanned, 100);
        assert_eq!(nothing.scanned, 0);
        let out = quick(&dir, Select::Held, 100);
        assert_eq!(out.scanned, 1);
        let c = Connection::open(dir.join("portal.db")).expect("open");
        assert_eq!(
            state(&c, "uploads", held),
            ("private".into(), false, Some(1)),
            "the rescan cleared the cap"
        );
        assert!(
            !state(&c, "uploads", done).1,
            "--held does not touch scanned rows"
        );
        drop(c);
        // One named row is scanned again whatever its state, and now it hits.
        let one = quick(&dir, Select::One("uploads", done), 100);
        assert_eq!(one.scanned, 1);
        let c = Connection::open(dir.join("portal.db")).expect("open");
        assert_eq!(
            state(&c, "uploads", done),
            ("private".into(), true, Some(1))
        );
        let _ = std::fs::remove_dir_all(&dir);
    }

    #[test]
    fn a_hostile_stored_file_is_capped_and_held_private() {
        let dir = data_dir("bomb");
        let c = db::open(&dir.join("portal.db")).expect("open");
        db::create_volunteer(&c, "maker", "tok").expect("volunteer");
        let id = upload(&c, "bomb.ipt", "cc0");
        write(
            &dir,
            "uploads/bomb.ipt",
            wrapped(&raw_deflate(&vec![0u8; 32 << 20])),
        );
        drop(c);
        let tight = Limits {
            stream: 1 << 20,
            output: 4 << 20,
            ..Limits::BACKFILL
        };
        let out =
            run_with(&dir, Select::Unscanned, 10, Duration::from_secs(60), tight).expect("run");
        assert_eq!((out.scanned, out.flagged, out.capped), (1, 1, 1));
        let c = Connection::open(dir.join("portal.db")).expect("open");
        assert_eq!(state(&c, "uploads", id), ("private".into(), true, Some(2)));
        let _ = std::fs::remove_dir_all(&dir);
    }

    #[test]
    fn the_pass_and_the_command_share_one_file_lock() {
        let dir = data_dir("lock");
        let c = db::open(&dir.join("portal.db")).expect("open");
        db::create_volunteer(&c, "maker", "tok").expect("volunteer");
        upload(&c, "n.ipt", "private");
        write(&dir, "uploads/n.ipt", noise(100, 1));
        drop(c);
        // While the command (or another copy) holds the lock, the site's pass does nothing.
        let inside = locked(&dir, || run_locked(&dir))
            .expect("lock")
            .expect("got the lock");
        assert_eq!(
            inside.expect("pass"),
            None,
            "the lock was held, so the pass skipped"
        );
        let done = run_locked(&dir).expect("run").expect("something to scan");
        assert_eq!(done.scanned, 1);
        assert_eq!(run_locked(&dir).expect("again"), None);
        let _ = std::fs::remove_dir_all(&dir);
    }

    #[test]
    fn released_rows_of_both_tables_go_before_the_rest() {
        let dir = data_dir("global");
        let c = db::open(&dir.join("portal.db")).expect("open");
        db::create_volunteer(&c, "maker", "tok").expect("volunteer");
        // Two private uploads (table "uploads" comes first), then a CC0 pair and a public pair.
        let u1 = upload(&c, "u1.ipt", "private");
        let u2 = upload(&c, "u2.ipt", "private");
        write(&dir, "uploads/u1.ipt", noise(200, 1));
        write(&dir, "uploads/u2.ipt", noise(200, 2));
        let cc0 = pair(&c, 1, "cc0", "new");
        write(&dir, "pairs/1/native.ipt", noise(200, 3));
        let public = pair(&c, 2, "private", "public");
        write(&dir, "pairs/2/native.ipt", noise(200, 4));
        drop(c);
        let out = quick(&dir, Select::Unscanned, 2);
        assert_eq!(out.scanned, 2);
        let c = Connection::open(dir.join("portal.db")).expect("open");
        assert_eq!(
            state(&c, "pairs", cc0).2,
            Some(1),
            "the CC0 pair goes first, across tables"
        );
        assert_eq!(
            state(&c, "pairs", public).2,
            Some(1),
            "so does the public one"
        );
        assert_eq!(state(&c, "uploads", u1).2, None);
        assert_eq!(state(&c, "uploads", u2).2, None);
        let _ = std::fs::remove_dir_all(&dir);
    }

    #[test]
    fn a_clean_scan_hands_an_old_cc0_pair_back_to_the_public_runner() {
        let dir = data_dir("requeue");
        let c = db::open(&dir.join("portal.db")).expect("open");
        db::create_volunteer(&c, "maker", "tok").expect("volunteer");
        let mk = |n: i64, consent: &str, status: &str, checked_on: Option<&str>, files: Vec<u8>| {
            pair(&c, n, consent, status);
            c.execute(
                "UPDATE pairs SET checked_on=?2, reason='old result' WHERE id=?1",
                rusqlite::params![n, checked_on],
            )
            .expect("set");
            write(&dir, &format!("pairs/{n}/native.ipt"), files);
        };
        // 1: CC0, checked on the VM only because it was unscanned: handed back. 2: judged by the public runner already.
        // 3: checked by the large-file worker. 4: private. 5: CC0 but holds a path. 6: still new (the VM hands it
        // over by itself). 7: a test pair.
        mk(1, "cc0", "pass", None, noise(300, 1));
        mk(2, "cc0", "fail", Some("public"), noise(300, 2));
        mk(3, "cc0", "pass", Some("large-file worker"), noise(300, 3));
        mk(4, "private", "pass", None, noise(300, 4));
        mk(
            5,
            "cc0",
            "pass",
            None,
            wrapped(&raw_deflate(&document(WIN))),
        );
        mk(6, "cc0", "new", None, noise(300, 6));
        mk(7, "cc0", "pass", None, noise(300, 7));
        c.execute("UPDATE pairs SET is_test=1 WHERE id=7", [])
            .expect("test pair");
        drop(c);
        let out = quick(&dir, Select::Unscanned, 100);
        assert_eq!(out.requeued, vec![1]);
        assert!(out.line().contains("queued for the public runner 1"));
        let c = Connection::open(dir.join("portal.db")).expect("open");
        let status = |n: i64| -> (String, Option<String>) {
            c.query_row(
                "SELECT status,checked_on FROM pairs WHERE id=?1",
                [n],
                |r| Ok((r.get(0)?, r.get(1)?)),
            )
            .expect("row")
        };
        assert_eq!(
            status(1),
            ("public".into(), None),
            "queued for the public runner, as requeue-public does"
        );
        let reason: Option<String> = c
            .query_row("SELECT reason FROM pairs WHERE id=1", [], |r| r.get(0))
            .expect("reason");
        assert_eq!(reason, None);
        assert_eq!(status(2).0, "fail");
        assert_eq!(status(3).0, "pass");
        assert_eq!(status(4).0, "pass");
        assert_eq!(status(5).0, "pass", "a flagged pair is never handed back");
        assert_eq!(status(6).0, "new");
        assert_eq!(status(7).0, "pass");
        let log = std::fs::read_to_string(dir.join("requeue.log")).expect("log");
        assert!(log.contains("pair 1") && !log.contains("pair 5"), "{log}");
        let _ = std::fs::remove_dir_all(&dir);
    }

    #[test]
    fn a_scan_never_clears_a_hit_and_only_fills_in_rows_never_scanned() {
        let dir = data_dir("race");
        let c = db::open(&dir.join("portal.db")).expect("open");
        db::create_volunteer(&c, "maker", "tok").expect("volunteer");
        let id = pair(&c, 1, "cc0", "new");
        // A backfill pass reads the row (unscanned) and starts scanning; meanwhile a late attachment flags the pair.
        db::set_privacy(&c, "pairs", id, true, 1).expect("late attachment");
        assert_eq!(state(&c, "pairs", id), ("private".into(), true, Some(1)));
        // The pass finishes clean and writes its result: the flag stays, and so does the state.
        db::set_privacy(&c, "pairs", id, false, 1).expect("clean write");
        assert_eq!(state(&c, "pairs", id), ("private".into(), true, Some(1)));
        // A clean result cannot replace a capped one, and a capped one cannot replace a clean one.
        let other = pair(&c, 2, "private", "new");
        db::set_privacy(&c, "pairs", other, true, 2).expect("capped");
        db::set_privacy(&c, "pairs", other, false, 1).expect("clean");
        assert_eq!(state(&c, "pairs", other), ("private".into(), true, Some(2)));
        let clean = pair(&c, 3, "private", "new");
        db::set_privacy(&c, "pairs", clean, false, 1).expect("clean");
        db::set_privacy(&c, "pairs", clean, true, 2).expect("capped");
        assert_eq!(
            state(&c, "pairs", clean),
            ("private".into(), true, Some(1)),
            "the hit stays, the state is the first"
        );
        // Only an explicit rescan may clear a hit or a cap.
        db::set_privacy_rescan(&c, "pairs", id, false, 1).expect("rescan");
        assert!(!state(&c, "pairs", id).1);
        db::set_privacy_rescan(&c, "pairs", other, false, 1).expect("rescan");
        assert_eq!(
            state(&c, "pairs", other),
            ("private".into(), false, Some(1))
        );
        // The ordinary pass skips a row that is no longer unscanned: the flag set mid-scan survives a run.
        let late = pair(&c, 4, "cc0", "new");
        write(&dir, "pairs/4/native.ipt", noise(200, 9));
        db::set_privacy(&c, "pairs", late, true, 1).expect("flag");
        drop(c);
        let out = quick(&dir, Select::Unscanned, 100);
        assert_eq!(out.scanned, 0);
        let c = Connection::open(dir.join("portal.db")).expect("open");
        assert_eq!(state(&c, "pairs", late), ("private".into(), true, Some(1)));
        let _ = std::fs::remove_dir_all(&dir);
    }

    #[test]
    fn rescan_of_held_rows_rotates_through_them() {
        let dir = data_dir("rotate");
        let c = db::open(&dir.join("portal.db")).expect("open");
        db::create_volunteer(&c, "maker", "tok").expect("volunteer");
        let mut ids = Vec::new();
        for n in 0..3 {
            let id = upload(&c, &format!("h{n}.ipt"), "private");
            write(&dir, &format!("uploads/h{n}.ipt"), noise(200, n as u64));
            // Held by a cap that a rescan with these limits cannot get past.
            c.execute(
                "UPDATE uploads SET privacy_hit=1, privacy_scan=2 WHERE id=?1",
                [id],
            )
            .expect("held");
            ids.push(id);
        }
        drop(c);
        // A time budget of nothing makes every rescan end held again, so the same rows would be taken every time
        // unless the ones tried longest ago go first.
        let none = Limits {
            time: Duration::ZERO,
            ..Limits::BACKFILL
        };
        let mut taken = Vec::new();
        for _ in 0..3 {
            let before = {
                let c = Connection::open(dir.join("portal.db")).expect("open");
                ids.iter()
                    .map(|id| {
                        c.query_row(
                            "SELECT COALESCE(privacy_tried,0) FROM uploads WHERE id=?1",
                            [id],
                            |r| r.get::<_, i64>(0),
                        )
                        .expect("tried")
                    })
                    .collect::<Vec<_>>()
            };
            std::thread::sleep(Duration::from_millis(1100));
            let out = run_with(&dir, Select::Held, 1, Duration::from_secs(60), none).expect("run");
            assert_eq!(out.scanned, 1);
            let c = Connection::open(dir.join("portal.db")).expect("open");
            let after: Vec<i64> = ids
                .iter()
                .map(|id| {
                    c.query_row(
                        "SELECT COALESCE(privacy_tried,0) FROM uploads WHERE id=?1",
                        [id],
                        |r| r.get::<_, i64>(0),
                    )
                    .expect("tried")
                })
                .collect();
            let changed: Vec<usize> = (0..3).filter(|i| after[*i] != before[*i]).collect();
            assert_eq!(changed.len(), 1);
            taken.push(changed[0]);
        }
        taken.sort();
        assert_eq!(
            taken,
            vec![0, 1, 2],
            "each held row was taken once, not the same one three times"
        );
        let _ = std::fs::remove_dir_all(&dir);
    }
}
