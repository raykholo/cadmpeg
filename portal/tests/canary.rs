//! Canary commands use the real CLI and the same persistent wake queue as notifications.
use std::{fs, process::Command};

#[test]
fn canary_commands_record_and_report_the_latest_wake() {
    let dir = std::env::temp_dir().join(format!("portal-canary-{}", std::process::id()));
    fs::create_dir_all(&dir).unwrap();
    let cli = |command: &str| {
        let output = Command::new(env!("CARGO_BIN_EXE_fixture-portal"))
            .env("FH_DATA", &dir)
            .arg(command)
            .output()
            .unwrap();
        assert!(output.status.success(), "{:?}", output);
        String::from_utf8(output.stdout).unwrap().trim().to_owned()
    };
    assert_eq!(cli("canary-status"), "0");
    let created = cli("canary-wake");
    assert!(created.parse::<i64>().unwrap() > 0);
    assert_eq!(cli("canary-status"), created);
    let conn = rusqlite::Connection::open(dir.join("portal.db")).unwrap();
    let line: String = conn
        .query_row("SELECT line FROM wakes", [], |r| r.get(0))
        .unwrap();
    assert_eq!(line, format!("canary: {created}"));
    // Ordinary notifications must not replace the latest canary.
    conn.execute(
        "INSERT INTO wakes(line, created) VALUES('unrelated', 0)",
        [],
    )
    .unwrap();
    assert_eq!(cli("canary-status"), created);
    let output = Command::new(env!("CARGO_BIN_EXE_fixture-portal"))
        .env("FH_DATA", &dir)
        .args(["canary-wake", "extra"])
        .output()
        .unwrap();
    assert!(!output.status.success());
    assert_eq!(
        conn.query_row("SELECT count(*) FROM wakes", [], |r| r.get::<_, i64>(0))
            .unwrap(),
        2
    );
    drop(conn);
    fs::remove_dir_all(dir).unwrap();
}

#[test]
fn cam_public_guidance_and_batch_wake_validators_agree() {
    let data: serde_json::Value =
        serde_json::from_str(include_str!("../cam-recipes.json")).unwrap();
    let naming = data["naming"].as_str().unwrap();
    assert!(include_str!("../agents.txt").contains(naming));
    // Compare visible wording; ID styling must not change the public naming contract.
    let html = regex::Regex::new(r"<[^>]*>")
        .unwrap()
        .replace_all(include_str!("../../recipes.html"), "")
        .replace("&lt;", "<")
        .replace("&gt;", ">")
        .replace("&amp;", "&");
    assert!(html.contains(naming));
    for script in [
        include_str!("../deploy/intercom-wake.sh"),
        include_str!("../deploy/intercom-wake-pull.sh"),
    ] {
        assert!(script.contains("sent a batch of [0-9]+ files"));
    }
}
