//! A hand check (drawings, assemblies, CAM content) is recorded with the real CLI, shown in the
//! upload's outcome, and logged.
use std::{fs, process::Command};

#[test]
fn a_hand_verdict_is_recorded_on_the_upload_and_logged() {
    let dir = std::env::temp_dir().join(format!("portal-verdict-{}", std::process::id()));
    let _ = fs::remove_dir_all(&dir);
    fs::create_dir_all(&dir).unwrap();
    let run = |args: &[&str]| {
        Command::new(env!("CARGO_BIN_EXE_fixture-portal"))
            .env("FH_DATA", &dir)
            .args(args)
            .output()
            .unwrap()
    };
    assert!(run(&["invite", "drawer"]).status.success());
    let conn = rusqlite::Connection::open(dir.join("portal.db")).unwrap();
    let vid: i64 = conn
        .query_row("SELECT id FROM volunteers WHERE handle='drawer'", [], |r| {
            r.get(0)
        })
        .unwrap();
    conn.execute(
        "INSERT INTO uploads(volunteer_id, step, original_name, stored_path, sha256, size, created, verdict, outcome, booklet)
         VALUES(?1, 'solidworks-2023:D05a', 'D05a.SLDDRW', 'uploads/drawer/x.slddrw', 'x', 1, 0, 'unchecked',
                '{\"verdict\":\"unchecked\",\"summary\":\"Got it. We check drawings by hand for now.\",\"notes\":[],\"measured\":null,\"internal\":\"\"}', '1.58')",
        [vid],
    )
    .unwrap();
    let id = conn.last_insert_rowid().to_string();

    // Refused: no verdict word, no note, an unknown upload.
    assert!(!run(&["verdict", &id, "maybe", "x"]).status.success());
    assert!(!run(&["verdict", &id, "match"]).status.success());
    assert!(!run(&["verdict", "999999", "match", "x"]).status.success());

    let ok = run(&[
        "verdict",
        &id,
        "match",
        "the DXF holds exactly 40, 30, 5, and 25",
    ]);
    assert!(ok.status.success(), "{ok:?}");
    let (verdict, outcome): (String, String) = conn
        .query_row(
            "SELECT verdict, outcome FROM uploads WHERE id=?1",
            [&id],
            |r| Ok((r.get(0)?, r.get(1)?)),
        )
        .unwrap();
    assert_eq!(verdict, "match");
    let o: serde_json::Value = serde_json::from_str(&outcome).unwrap();
    assert_eq!(o["summary"], "Checked by hand: it matches the recipe.");
    assert_eq!(o["notes"][0], "the DXF holds exactly 40, 30, 5, and 25");
    assert!(o["checked_by_hand"].as_i64().unwrap() > 0);
    // Fields the page already relies on are kept.
    assert!(o.get("internal").is_some());
    let logged: String = conn
        .query_row(
            "SELECT detail FROM events WHERE kind='hand verdict'",
            [],
            |r| r.get(0),
        )
        .unwrap();
    assert!(logged.contains("D05a") && logged.contains("match"));

    // A later check can change it.
    assert!(run(&["verdict", &id, "mismatch", "the 15 is still shown"])
        .status
        .success());
    let verdict: String = conn
        .query_row("SELECT verdict FROM uploads WHERE id=?1", [&id], |r| {
            r.get(0)
        })
        .unwrap();
    assert_eq!(verdict, "mismatch");
    let sample = run(&["verdict", &id, "sample", "a release sample for decoding"]);
    assert!(sample.status.success(), "{sample:?}");
    let (verdict, outcome): (String, String) = conn
        .query_row(
            "SELECT verdict, outcome FROM uploads WHERE id=?1",
            [&id],
            |r| Ok((r.get(0)?, r.get(1)?)),
        )
        .unwrap();
    assert_eq!(verdict, "sample");
    let o: serde_json::Value = serde_json::from_str(&outcome).unwrap();
    assert_eq!(
        o["summary"],
        "Checked by hand: a version sample, not a recipe file."
    );
    assert_eq!(o["notes"][0], "a release sample for decoding");
    assert!(o["checked_by_hand"].as_i64().unwrap() > 0);
    let logged: i64 = conn
        .query_row(
            "SELECT COUNT(*) FROM events WHERE kind='hand verdict' AND detail LIKE '%sample%'",
            [],
            |r| r.get(0),
        )
        .unwrap();
    assert_eq!(logged, 1);
    let _ = fs::remove_dir_all(&dir);
}
