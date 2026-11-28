//! Record one file's release using the real CLI, preserving the consent evidence.
use std::{fs, process::Command};

#[test]
fn consent_is_per_upload_requires_evidence_and_can_be_cleared() {
    let dir = std::env::temp_dir().join(format!("portal-consent-{}", std::process::id()));
    let _ = fs::remove_dir_all(&dir);
    fs::create_dir_all(&dir).unwrap();
    let run = |args: &[&str]| {
        Command::new(env!("CARGO_BIN_EXE_fixture-portal"))
            .env("FH_DATA", &dir)
            .args(args)
            .output()
            .unwrap()
    };
    assert!(run(&["invite", "maker"]).status.success());
    let conn = rusqlite::Connection::open(dir.join("portal.db")).unwrap();
    let vid: i64 = conn
        .query_row("SELECT id FROM volunteers WHERE handle='maker'", [], |r| {
            r.get(0)
        })
        .unwrap();
    // Recreate the old uploads schema with existing rows, then reopen via the CLI.
    conn.execute_batch("DROP TABLE uploads").unwrap();
    conn.execute_batch(
        "CREATE TABLE uploads(
        id INTEGER PRIMARY KEY, volunteer_id INTEGER NOT NULL, step TEXT NOT NULL,
        original_name TEXT NOT NULL, stored_path TEXT NOT NULL, sha256 TEXT NOT NULL,
        size INTEGER NOT NULL, created INTEGER NOT NULL, verdict TEXT NOT NULL,
        outcome TEXT NOT NULL, note TEXT, kept INTEGER NOT NULL DEFAULT 0);",
    )
    .unwrap();
    for step in ["inventor-2025:P01a", "inventor-2025:P01b"] {
        conn.execute("INSERT INTO uploads(volunteer_id,step,original_name,stored_path,sha256,size,created,verdict,outcome)
                      VALUES(?1,?2,'part.ipt','uploads/part.ipt','x',1,0,'unchecked','{}')", rusqlite::params![vid,step]).unwrap();
    }
    assert!(!run(&["consent", "999999", "private"]).status.success());
    // A release needs a finished clean privacy scan: an upload that was never scanned (privacy_scan NULL) is refused.
    let unscanned = run(&["consent", "1", "cc0", "Dutchy DM", "2026-11-20 08:09Z"]);
    assert!(!unscanned.status.success());
    assert!(String::from_utf8_lossy(&unscanned.stderr).contains("not been privacy-scanned"));
    conn.execute("UPDATE uploads SET privacy_scan=1", [])
        .unwrap();
    let state = || -> (String, Option<String>, Option<i64>) {
        conn.query_row(
            "SELECT consent,consent_note,consent_at FROM uploads WHERE id=1",
            [],
            |r| Ok((r.get(0)?, r.get(1)?, r.get(2)?)),
        )
        .unwrap()
    };
    assert_eq!(state(), ("private".into(), None, None));
    for args in [
        vec!["consent", "1", "cc0"],
        vec!["consent", "1", "cc0", "   "],
        vec!["consent", "1", "public", "note"],
        vec!["consent", "999999", "cc0", "note"],
        vec!["consent", "999999", "private"],
    ] {
        assert!(!run(&args).status.success(), "{args:?}");
    }
    assert!(!run(&["consent", "1", "cc0", &"x".repeat(501)])
        .status
        .success());
    assert_eq!(state(), ("private".into(), None, None));
    let ok = run(&["consent", "1", "cc0", "Dutchy DM", "2026-11-20 08:09Z"]);
    assert!(ok.status.success(), "{ok:?}");
    assert!(
        String::from_utf8_lossy(&ok.stdout).contains("upload #1 (inventor-2025:P01a) marked cc0")
    );
    let (consent, note, at) = state();
    assert_eq!(consent, "cc0");
    assert_eq!(note.as_deref(), Some("Dutchy DM 2026-11-20 08:09Z"));
    assert!(at.unwrap() > 0);
    let (owner, detail): (i64, String) = conn
        .query_row(
            "SELECT volunteer_id,detail FROM events WHERE kind='consent'",
            [],
            |r| Ok((r.get(0)?, r.get(1)?)),
        )
        .unwrap();
    assert_eq!(owner, vid);
    assert!(detail.contains("inventor-2025:P01a upload 1: cc0: Dutchy DM 2026-11-20 08:09Z"));
    let other: String = conn
        .query_row("SELECT consent FROM uploads WHERE id=2", [], |r| r.get(0))
        .unwrap();
    assert_eq!(other, "private");
    assert!(conn
        .execute("UPDATE uploads SET consent='invalid' WHERE id=1", [])
        .is_err());
    // Reopening the database on every invocation also checks migration idempotence.
    assert!(run(&["consent", "1", "private"]).status.success());
    assert_eq!(state(), ("private".into(), None, None));
    let events: i64 = conn
        .query_row(
            "SELECT COUNT(*) FROM events WHERE kind='consent'",
            [],
            |r| r.get(0),
        )
        .unwrap();
    assert_eq!(events, 2);
    drop(conn);
    fs::remove_dir_all(&dir).unwrap();
}

#[test]
fn an_upload_the_privacy_scan_flagged_can_never_be_released_as_cc0() {
    let dir = std::env::temp_dir().join(format!("portal-consent-flagged-{}", std::process::id()));
    let _ = fs::remove_dir_all(&dir);
    fs::create_dir_all(&dir).unwrap();
    let run = |args: &[&str]| {
        Command::new(env!("CARGO_BIN_EXE_fixture-portal"))
            .env("FH_DATA", &dir)
            .args(args)
            .output()
            .unwrap()
    };
    assert!(run(&["invite", "maker"]).status.success());
    let conn = rusqlite::Connection::open(dir.join("portal.db")).unwrap();
    conn.execute(
        "INSERT INTO uploads(volunteer_id,step,original_name,stored_path,sha256,size,created,verdict,outcome,privacy_hit,privacy_scan)
         VALUES(1,'inventor-2025:P01a','part.ipt','uploads/part.ipt','x',1,0,'unchecked','{}',1,1)",
        [],
    )
    .unwrap();
    let consent = || -> String {
        conn.query_row("SELECT consent FROM uploads WHERE id=1", [], |r| r.get(0))
            .unwrap()
    };
    let refused = run(&["consent", "1", "cc0", "Dutchy DM", "2026-11-20 08:09Z"]);
    assert!(!refused.status.success());
    let said = String::from_utf8_lossy(&refused.stderr).to_string();
    assert!(said.contains("never be released as CC0"), "{said}");
    assert_eq!(consent(), "private");
    // Private is still fine to record.
    assert!(run(&["consent", "1", "private"]).status.success());
    // The backfill command runs, scans nothing new, and says so.
    let out = run(&["privacy-backfill", "--limit", "5"]);
    assert!(out.status.success());
    assert!(String::from_utf8_lossy(&out.stdout).contains("privacy backfill: scanned 0"));
    assert!(!run(&["privacy-backfill", "--limit", "x"]).status.success());
    let _ = fs::remove_dir_all(&dir);
}
