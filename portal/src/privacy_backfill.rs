//! The one-off, resumable backfill of the privacy scan over files stored before the scan existed.
//!
//! Every stored recipe upload and every pair has `privacy_scan` NULL until it was scanned. A run takes the NULL rows
//! oldest first, scans each (the same inflate-aware scan as at upload, with the longer backfill limits), and records
//! `privacy_hit` and `privacy_scan`. A hit also takes back any CC0 choice (the trigger in `db::migrate_privacy`), so a
//! flagged file that was marked CC0 is private from then on; the run reports how many that was, by row number only.
//!
//! It is resumable because a scanned row is never taken again, and capped because one run stops at a row count and
//! at a wall-clock time. The running site calls it every few minutes until nothing is left (a file lock keeps the two
//! copies from doing the same rows); `fixture-portal privacy-backfill` runs one capped pass by hand. It reads only
//! files under the data folder, never follows a symlink out of it, and never logs or stores what it matched.
use crate::privacy_scan::{self, Limits, Scan};
use rusqlite::Connection;
use std::path::{Path, PathBuf};
use std::time::{Duration, Instant};

/// Rows scanned by one default run.
pub(crate) const DEFAULT_ROWS: usize = 100;
/// Seconds one default run may take (a row in progress finishes).
pub(crate) const DEFAULT_SECONDS: u64 = 240;
/// Files looked at under one pair's folder.
const MAX_FILES_PER_PAIR: usize = 2000;
/// Companion exports kept beside a recipe upload, as the page lists them.
const UPLOAD_COMPANIONS: [&str; 9] = ["pdf", "dxf", "zip", "tools", "nc", "tap", "txt", "step", "stp"];

/// What one run did.
#[derive(Debug, Default, PartialEq, Eq)]
pub(crate) struct Summary {
    pub scanned: usize,
    pub flagged: usize,
    /// Rows whose scan stopped at its cap: held private as well.
    pub capped: usize,
    /// Rows that were marked CC0 and are private now: (table, id). Row numbers only.
    pub demoted: Vec<(&'static str, i64)>,
    /// Rows still waiting for a scan after this run.
    pub remaining: i64,
}

impl Summary {
    pub(crate) fn line(&self) -> String {
        format!(
            "privacy backfill: scanned {}, held private {} (of which scan capped {}), CC0 taken back {}, still waiting {}",
            self.scanned,
            self.flagged,
            self.capped,
            self.demoted.len(),
            self.remaining
        )
    }
}

/// Every regular file under `dir` (not following symlinks), at most `MAX_FILES_PER_PAIR`.
fn files_under(dir: &Path) -> Vec<PathBuf> {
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
                if out.len() >= MAX_FILES_PER_PAIR {
                    return out;
                }
            }
        }
    }
    out.sort();
    out
}

/// The files of one upload: the design and the companion exports beside it.
fn upload_files(data: &Path, stored: &str) -> Vec<PathBuf> {
    let main = data.join(stored);
    let mut files = vec![main.clone()];
    for e in UPLOAD_COMPANIONS {
        let p = main.with_extension(e);
        if p != main && p.is_file() {
            files.push(p);
        }
    }
    files.retain(|p| p.is_file());
    files
}

/// A row with no file left on disk has nothing to leak: it counts as scanned and clean.
fn scan_row(files: &[PathBuf], limits: Limits) -> Scan {
    if files.is_empty() {
        return Scan {
            hit: false,
            complete: true,
        };
    }
    privacy_scan::scan_files(files.iter().map(PathBuf::as_path), limits)
}

fn one(
    c: &Connection,
    table: &'static str,
    id: i64,
    files: &[PathBuf],
    limits: Limits,
    out: &mut Summary,
) -> Result<(), String> {
    let was_cc0: bool = c
        .query_row(
            &format!("SELECT consent='cc0' FROM {table} WHERE id=?1"),
            [id],
            |r| r.get(0),
        )
        .map_err(|e| e.to_string())?;
    let scan = scan_row(files, limits);
    // Marked after the scan: a crash in between leaves the row NULL, and the next run takes it again.
    crate::db::set_privacy(c, table, id, scan.hold(), scan.state())?;
    out.scanned += 1;
    if scan.hold() {
        out.flagged += 1;
        if !scan.complete {
            out.capped += 1;
        }
        if was_cc0 {
            out.demoted.push((table, id));
        }
    }
    Ok(())
}

/// Scans up to `max_rows` unscanned rows in at most `max_time` (a row in progress finishes), oldest first.
pub(crate) fn run(data: &Path, max_rows: usize, max_time: Duration) -> Result<Summary, String> {
    run_with(data, max_rows, max_time, Limits::BACKFILL)
}

pub(crate) fn run_with(
    data: &Path,
    max_rows: usize,
    max_time: Duration,
    limits: Limits,
) -> Result<Summary, String> {
    let c = Connection::open(data.join("portal.db")).map_err(|e| format!("database: {e}"))?;
    c.busy_timeout(Duration::from_secs(10))
        .map_err(|e| e.to_string())?;
    let started = Instant::now();
    let mut out = Summary::default();
    'run: for table in crate::db::PRIVACY_TABLES {
        loop {
            if out.scanned >= max_rows || started.elapsed() >= max_time {
                break 'run;
            }
            let col = if table == "uploads" { "stored_path" } else { "id" };
            let next: Option<(i64, String)> = {
                let mut q = c
                    .prepare(&format!(
                        "SELECT id,CAST({col} AS TEXT) FROM {table} WHERE privacy_scan IS NULL ORDER BY id LIMIT 1"
                    ))
                    .map_err(|e| e.to_string())?;
                let mut rows = q.query([]).map_err(|e| e.to_string())?;
                match rows.next().map_err(|e| e.to_string())? {
                    Some(r) => Some((
                        r.get(0).map_err(|e| e.to_string())?,
                        r.get(1).map_err(|e| e.to_string())?,
                    )),
                    None => None,
                }
            };
            let Some((id, key)) = next else { break };
            let files = if table == "uploads" {
                upload_files(data, &key)
            } else {
                files_under(&data.join("pairs").join(id.to_string()))
            };
            one(&c, table, id, &files, limits, &mut out)?;
        }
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

/// One pass of the running site, if no other copy is doing one. Returns None when there was nothing to do.
pub(crate) fn run_locked(data: &Path) -> Result<Option<Summary>, String> {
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
    let summary = run(
        data,
        DEFAULT_ROWS,
        Duration::from_secs(DEFAULT_SECONDS),
    )?;
    drop(lock);
    Ok((summary.scanned > 0).then_some(summary))
}

#[cfg(test)]
mod tests {
    use super::*;
    use crate::db;
    use crate::privacy_scan::fixtures::*;

    const WIN: &str = "C:\\Users\\alice\\Documents\\bracket.ipt";

    fn data_dir(tag: &str) -> PathBuf {
        let d = std::env::temp_dir().join(format!("privbackfill-{tag}-{:032x}", rand::random::<u128>()));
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
        c.execute("UPDATE uploads SET consent='cc0',consent_note='n',consent_at=9 WHERE id=?1", [id])
            .expect("update");
        assert_eq!(state(&c, "uploads", id).0, "private");
        let note: Option<String> = c
            .query_row("SELECT consent_note FROM uploads WHERE id=?1", [id], |r| r.get(0))
            .expect("note");
        assert_eq!(note, None);
        // An unflagged CC0 row is released as before, until it is flagged.
        let ok = upload(&c, "ok", "cc0");
        assert_eq!(state(&c, "uploads", ok).0, "cc0");
        db::set_privacy(&c, "uploads", ok, true, 1).expect("flag");
        assert_eq!(state(&c, "uploads", ok), ("private".into(), true, Some(1)));
        // Pairs: the same, and a pair already waiting for the public runner goes back to the ordinary check.
        let waiting = pair(&c, 1, "cc0", "public");
        c.execute("UPDATE pairs SET checked_on='public',large_claims=2 WHERE id=?1", [waiting])
            .expect("claim");
        db::set_privacy(&c, "pairs", waiting, true, 1).expect("flag");
        let (consent, status): (String, String) = c
            .query_row("SELECT consent,status FROM pairs WHERE id=?1", [waiting], |r| Ok((r.get(0)?, r.get(1)?)))
            .expect("pair");
        assert_eq!((consent.as_str(), status.as_str()), ("private", "new"));
        c.execute(
            "INSERT INTO pairs(id,volunteer_id,source,program,native_ext,native_sha256,native_size,consent,status,created,updated,privacy_hit) VALUES(9,1,'portal','x','ipt','s9',1,'cc0','new',0,0,1)",
            [],
        )
        .expect("insert pair");
        assert_eq!(state(&c, "pairs", 9).0, "private");
        c.execute("UPDATE pairs SET consent='cc0' WHERE id=9", []).expect("update");
        assert_eq!(state(&c, "pairs", 9).0, "private");
        // The columns and triggers survive being opened again.
        drop(c);
        let c = db::open(&dir.join("portal.db")).expect("reopen");
        c.execute("UPDATE pairs SET consent='cc0' WHERE id=9", []).expect("update");
        assert_eq!(state(&c, "pairs", 9).0, "private");
        let _ = std::fs::remove_dir_all(&dir);
    }

    #[test]
    fn the_backfill_flags_stored_files_takes_back_cc0_and_resumes() {
        let dir = data_dir("run");
        let c = db::open(&dir.join("portal.db")).expect("open");
        db::create_volunteer(&c, "maker", "tok").expect("volunteer");
        let write = |rel: &str, bytes: Vec<u8>| {
            let p = dir.join(rel);
            std::fs::create_dir_all(p.parent().expect("parent")).expect("dir");
            std::fs::write(p, bytes).expect("write");
        };
        // 1: a path inside a raw deflate stream, marked CC0. 2: clean. 3: a companion export holds the path.
        // 4: the file is gone. 5: a pair whose model holds the path inside a zip member. 6: a clean pair.
        let a = upload(&c, "a.ipt", "cc0");
        write("uploads/a.ipt", wrapped(&raw_deflate(&document(WIN))));
        let b = upload(&c, "b.ipt", "cc0");
        write("uploads/b.ipt", wrapped(&raw_deflate(&document("a bracket"))));
        let d = upload(&c, "d.ipt", "cc0");
        write("uploads/d.ipt", noise(500, 4));
        write("uploads/d.pdf", wrapped(&zlib(&document("/home/alice/work/"))));
        let gone = upload(&c, "gone.ipt", "cc0");
        let p5 = pair(&c, 5, "cc0", "new");
        write("pairs/5/native.ipt", noise(300, 7));
        write("pairs/5/models/m.bin", zip_of(&[("x.txt", document(WIN))], false));
        let p6 = pair(&c, 6, "cc0", "new");
        write("pairs/6/native.ipt", noise(300, 8));
        drop(c);

        // One row per run: resumable, and capped.
        let first = run(&dir, 1, Duration::from_secs(60)).expect("run");
        assert_eq!(first.scanned, 1);
        assert_eq!(first.remaining, 5);
        assert_eq!(first.demoted, vec![("uploads", a)]);
        let second = run(&dir, 100, Duration::from_secs(60)).expect("run");
        assert_eq!(second.scanned, 5, "the first row is never taken again");
        assert_eq!(second.remaining, 0);
        assert_eq!(second.flagged, 2, "the companion and the pair's model");
        assert_eq!(second.demoted, vec![("uploads", d), ("pairs", p5)]);
        assert!(second.line().contains("CC0 taken back 2"));
        let third = run(&dir, 100, Duration::from_secs(60)).expect("run");
        assert_eq!((third.scanned, third.remaining), (0, 0));

        let c = Connection::open(dir.join("portal.db")).expect("open");
        assert_eq!(state(&c, "uploads", a), ("private".into(), true, Some(1)));
        assert_eq!(state(&c, "uploads", b), ("cc0".into(), false, Some(1)));
        assert_eq!(state(&c, "uploads", d), ("private".into(), true, Some(1)));
        assert_eq!(state(&c, "uploads", gone), ("cc0".into(), false, Some(1)));
        assert_eq!(state(&c, "pairs", p5), ("private".into(), true, Some(1)));
        assert_eq!(state(&c, "pairs", p6), ("cc0".into(), false, Some(1)));
        // The summary and the stored columns hold no text from the files.
        let dump = format!("{:?}{}", second, second.line());
        assert!(!dump.contains("alice") && !dump.contains("Users"));
        let _ = std::fs::remove_dir_all(&dir);
    }

    #[test]
    fn a_hostile_stored_file_is_capped_and_held_private() {
        let dir = data_dir("bomb");
        let c = db::open(&dir.join("portal.db")).expect("open");
        db::create_volunteer(&c, "maker", "tok").expect("volunteer");
        let id = upload(&c, "bomb.ipt", "cc0");
        std::fs::write(dir.join("uploads/bomb.ipt"), wrapped(&raw_deflate(&vec![0u8; 32 << 20]))).expect("write");
        drop(c);
        let tight = Limits {
            stream: 1 << 20,
            output: 4 << 20,
            ..Limits::BACKFILL
        };
        let out = run_with(&dir, 10, Duration::from_secs(60), tight).expect("run");
        assert_eq!((out.scanned, out.flagged, out.capped), (1, 1, 1));
        let c = Connection::open(dir.join("portal.db")).expect("open");
        assert_eq!(state(&c, "uploads", id), ("private".into(), true, Some(2)));
        let _ = std::fs::remove_dir_all(&dir);
    }

    #[test]
    fn the_running_site_pass_skips_when_another_copy_holds_the_lock() {
        let dir = data_dir("lock");
        let c = db::open(&dir.join("portal.db")).expect("open");
        db::create_volunteer(&c, "maker", "tok").expect("volunteer");
        upload(&c, "n.ipt", "private");
        std::fs::write(dir.join("uploads/n.ipt"), noise(100, 1)).expect("write");
        drop(c);
        use std::os::fd::AsRawFd;
        let held = std::fs::OpenOptions::new()
            .create(true)
            .truncate(false)
            .write(true)
            .open(dir.join(".privacy-backfill.lock"))
            .expect("lock");
        // SAFETY: `held` owns a valid descriptor for the whole test.
        assert_eq!(unsafe { libc::flock(held.as_raw_fd(), libc::LOCK_EX | libc::LOCK_NB) }, 0);
        assert_eq!(run_locked(&dir).expect("locked"), None);
        drop(held);
        let done = run_locked(&dir).expect("run").expect("something to scan");
        assert_eq!(done.scanned, 1);
        assert_eq!(run_locked(&dir).expect("again"), None);
        let _ = std::fs::remove_dir_all(&dir);
    }
}
