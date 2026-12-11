//! Private report intake, exact signature groups, and durable follow-up delivery.
use crate::{
    db,
    html::{esc, page},
    web::{not_found, AppError, AppState},
};
use axum::{
    extract::{DefaultBodyLimit, Path, Query, State},
    http::{header, StatusCode},
    response::{Html, IntoResponse, Redirect, Response},
    routing::{get, post},
    Form, Json, Router,
};
use rusqlite::{params, Connection, OptionalExtension};
use serde::{Deserialize, Serialize};
use serde_json::{json, Value};
use sha2::{Digest, Sha256};
use std::{
    io::Write,
    path::{Path as FsPath, PathBuf},
    sync::Arc,
};

type Res<T> = Result<T, String>;
type R = Result<Response, AppError>;
const BUNDLE_CAP: u64 = 25 * 1024 * 1024;
fn err(e: impl std::fmt::Display) -> String {
    e.to_string()
}

const CONVERTED_WITH_PROBLEM: &str = "converted-with-problem";

fn normalize_stop(why: &str) -> String {
    use std::sync::LazyLock;
    // Remove file-specific text before numbers so a path remains a single token.
    static PRIVATE: LazyLock<regex::Regex> = LazyLock::new(|| {
        regex::Regex::new(r#""[^"]*"|'[^']*'|`[^`]*`|[^\s"\x27]*[\\/][^\s,;]*|\b[0-9a-fA-F]{8,}(?:-[0-9a-fA-F]+)*\b|[-+]?\b[^\s]*[0-9][^\s]*"#).unwrap()
    });
    PRIVATE
        .replace_all(why, " ")
        .split_whitespace()
        .collect::<Vec<_>>()
        .join(" ")
        .to_lowercase()
}

fn checked_signature(step: Option<String>, why: Option<String>) -> String {
    match (step, why) {
        (Some(step), Some(why)) => format!(
            "{CONVERTED_WITH_PROBLEM}: {step} / {}",
            normalize_stop(&why)
        ),
        _ => format!("{CONVERTED_WITH_PROBLEM}: no stop found"),
    }
}

fn resign(c: &Connection) -> Res<usize> {
    // Reusing the check trigger keeps backfill and live updates identical.
    c.execute("UPDATE pairs SET checked_at=checked_at WHERE checked_at IS NOT NULL AND report_id IN (SELECT id FROM reports WHERE deleted=0 AND signature=?1)", [CONVERTED_WITH_PROBLEM]).map_err(err)
}

pub fn register_functions(c: &Connection) -> Res<()> {
    c.create_scalar_function(
        "report_stop_signature",
        2,
        rusqlite::functions::FunctionFlags::SQLITE_UTF8
            | rusqlite::functions::FunctionFlags::SQLITE_DETERMINISTIC,
        |ctx| Ok(checked_signature(ctx.get(0)?, ctx.get(1)?)),
    )
    .map_err(err)
}

pub fn migrate(c: &Connection) -> Res<()> {
    register_functions(c)?;
    c.execute_batch("CREATE TABLE IF NOT EXISTS report_clock(n INTEGER NOT NULL);
      INSERT INTO report_clock SELECT 0 WHERE NOT EXISTS(SELECT 1 FROM report_clock);
      CREATE TABLE IF NOT EXISTS report_groups(id INTEGER PRIMARY KEY AUTOINCREMENT, signature TEXT NOT NULL UNIQUE COLLATE BINARY, seq INTEGER NOT NULL, status TEXT NOT NULL DEFAULT 'new', fixed_in TEXT, delete_after INTEGER);
      CREATE TABLE IF NOT EXISTS reports(id TEXT PRIMARY KEY, received INTEGER NOT NULL, version TEXT, os TEXT, source_format TEXT, source_app TEXT, signature TEXT, consent TEXT, bundle_size INTEGER, bundle_sha256 TEXT, status TEXT NOT NULL DEFAULT 'new', fixed_in TEXT, signature_group INTEGER REFERENCES report_groups(id), delete_after INTEGER, deleted INTEGER NOT NULL DEFAULT 0, pulled INTEGER NOT NULL DEFAULT 0, pull_error TEXT, kind TEXT, discord_user_id TEXT);
      CREATE INDEX IF NOT EXISTS reports_group ON reports(signature_group);
      CREATE TABLE IF NOT EXISTS report_links(report_id TEXT PRIMARY KEY, discord_user_id TEXT NOT NULL);
      CREATE TABLE IF NOT EXISTS report_outbox(id INTEGER PRIMARY KEY AUTOINCREMENT, report_id TEXT NOT NULL UNIQUE);
      CREATE TABLE IF NOT EXISTS report_notices(seq INTEGER PRIMARY KEY AUTOINCREMENT, discord_user_id TEXT NOT NULL, report_id TEXT NOT NULL, kind TEXT NOT NULL, status TEXT NOT NULL, fixed_in TEXT, text TEXT);
      CREATE TRIGGER IF NOT EXISTS pairs_report_insert AFTER INSERT ON pairs
      WHEN NEW.report_id IS NOT NULL BEGIN
        UPDATE report_clock SET n=n+1;
        UPDATE report_groups SET seq=(SELECT n FROM report_clock)
          WHERE id=(SELECT signature_group FROM reports WHERE id=NEW.report_id AND deleted=0);
      END;
      CREATE TRIGGER IF NOT EXISTS pairs_report_status AFTER UPDATE OF status ON pairs
      WHEN NEW.report_id IS NOT NULL AND OLD.status IS NOT NEW.status BEGIN
        UPDATE report_clock SET n=n+1;
        UPDATE report_groups SET seq=(SELECT n FROM report_clock)
          WHERE id=(SELECT signature_group FROM reports WHERE id=NEW.report_id AND deleted=0);
      END;").map_err(err)?;
    for (column, definition) in [
        ("confirmed", "INTEGER NOT NULL DEFAULT 0"),
        ("confirmed_at", "INTEGER"),
    ] {
        let exists: bool = c
            .query_row(
                "SELECT EXISTS(SELECT 1 FROM pragma_table_info('report_groups') WHERE name=?1)",
                [column],
                |r| r.get(0),
            )
            .map_err(err)?;
        if !exists {
            c.execute_batch(&format!(
                "ALTER TABLE report_groups ADD COLUMN {column} {definition}"
            ))
            .map_err(err)?;
        }
    }
    let has_client: bool = c.query_row("SELECT EXISTS(SELECT 1 FROM pragma_table_info('reports') WHERE name='client_signature')", [], |r| r.get(0)).map_err(err)?;
    if !has_client {
        c.execute_batch("ALTER TABLE reports ADD COLUMN client_signature TEXT;")
            .map_err(err)?;
    }
    // Triggers cover every writer, including administrative checks and late report intake.
    // Most recent checked pair wins; its id breaks timestamp ties deterministically.
    let update = format!("UPDATE reports SET client_signature=COALESCE(client_signature,signature), signature=(SELECT report_stop_signature(stopped_step,stopped_why) FROM pairs WHERE report_id=reports.id AND checked_at IS NOT NULL AND status NOT IN ('new','large','public') AND ((stopped_step IS NOT NULL AND stopped_why IS NOT NULL) OR status='pass') ORDER BY checked_at DESC,id DESC LIMIT 1) WHERE id=NEW.report_id AND deleted=0 AND COALESCE(client_signature,signature)='{CONVERTED_WITH_PROBLEM}' AND EXISTS(SELECT 1 FROM pairs WHERE report_id=reports.id AND checked_at IS NOT NULL AND status NOT IN ('new','large','public') AND ((stopped_step IS NOT NULL AND stopped_why IS NOT NULL) OR status='pass'));");
    c.execute_batch(&format!("
      CREATE TRIGGER IF NOT EXISTS report_stop_pair_insert AFTER INSERT ON pairs BEGIN {update} END;
      CREATE TRIGGER IF NOT EXISTS report_stop_pair_update AFTER UPDATE OF checked_at,stopped_step,stopped_why,status,report_id ON pairs BEGIN {update} END;
      CREATE TRIGGER IF NOT EXISTS report_stop_intake AFTER INSERT ON reports BEGIN
        UPDATE pairs SET checked_at=checked_at WHERE report_id=NEW.id AND checked_at IS NOT NULL;
      END;
      CREATE TRIGGER IF NOT EXISTS report_stop_group AFTER UPDATE OF signature ON reports
      WHEN NEW.signature IS NOT OLD.signature AND NEW.deleted=0 BEGIN
        INSERT OR IGNORE INTO report_groups(signature,seq,status,fixed_in,delete_after)
          VALUES(NEW.signature,0,NEW.status,NEW.fixed_in,NEW.delete_after);
        UPDATE report_clock SET n=n+1;
        UPDATE report_groups SET seq=(SELECT n FROM report_clock) WHERE id=OLD.signature_group OR signature=NEW.signature;
        UPDATE reports SET signature_group=(SELECT id FROM report_groups WHERE signature=NEW.signature),
          status=(SELECT status FROM report_groups WHERE signature=NEW.signature),
          fixed_in=(SELECT fixed_in FROM report_groups WHERE signature=NEW.signature),
          delete_after=(SELECT delete_after FROM report_groups WHERE signature=NEW.signature) WHERE id=NEW.id;
        DELETE FROM report_groups WHERE id=OLD.signature_group AND NOT EXISTS(SELECT 1 FROM reports WHERE signature_group=OLD.signature_group);
      END;
    ")).map_err(err)?;
    Ok(())
}
fn bump(c: &Connection, group: i64) -> Res<()> {
    c.execute("UPDATE report_clock SET n=n+1", [])
        .map_err(err)?;
    c.execute(
        "UPDATE report_groups SET seq=(SELECT n FROM report_clock) WHERE id=?1",
        [group],
    )
    .map_err(err)?;
    Ok(())
}
fn valid_id(s: &str) -> bool {
    (16..=64).contains(&s.len())
        && s.bytes()
            .all(|b| b.is_ascii_digit() || (b'a'..=b'f').contains(&b))
}
fn printable(s: &str, cap: usize) -> bool {
    s.chars().count() <= cap
        && s.chars()
            .all(|c| !c.is_control() && !matches!(c, '\u{2028}' | '\u{2029}'))
}
fn version(s: &str) -> bool {
    !s.is_empty() && printable(s, 40) && !s.chars().any(char::is_whitespace)
}
fn hash(s: &str) -> bool {
    s.len() == 64 && valid_id(s)
}
#[derive(Debug, Deserialize, Serialize)]
#[serde(deny_unknown_fields)]
struct Consent {
    choice: String,
    text_version: i64,
    public_test: bool,
}
#[derive(Debug, Deserialize)]
#[serde(deny_unknown_fields)]
struct Record {
    schema: u32,
    report_id: String,
    dutchman_version: String,
    os: String,
    source_format: String,
    source_app: String,
    signature: String,
    consent: Consent,
    bundle_size: Option<u64>,
    bundle_sha256: Option<String>,
    received: i64,
    stored_size: u64,
    stored_sha256: Option<String>,
}
impl Record {
    fn validate(&self) -> Res<()> {
        if self.schema != 1
            || !valid_id(&self.report_id)
            || !version(&self.dutchman_version)
            || !matches!(self.os.as_str(), "windows" | "macos" | "linux")
            || self.source_format.is_empty()
            || self.source_format.len() > 20
            || !self
                .source_format
                .bytes()
                .all(|b| b.is_ascii_lowercase() || b.is_ascii_digit() || b"._-".contains(&b))
            || !printable(&self.source_app, 40)
            || !printable(&self.signature, 300)
            || self.bundle_sha256.as_deref().is_some_and(|s| !hash(s))
            || self.bundle_size.is_some_and(|n| n > BUNDLE_CAP)
            || self.received < 0
            || self.consent.text_version < 0
            || !matches!(self.consent.choice.as_str(), "bundle" | "summary")
            || self.stored_size > BUNDLE_CAP
        {
            return Err("invalid report metadata".into());
        }
        if self.consent.choice == "summary" {
            if self.bundle_size.is_some()
                || self.bundle_sha256.is_some()
                || self.stored_size != 0
                || self.stored_sha256.as_deref().is_some_and(|s| !s.is_empty())
            {
                return Err("invalid summary metadata".into());
            }
        } else if self.bundle_size.is_none()
            || self.stored_size == 0
            || !self.bundle_sha256.as_deref().is_some_and(hash)
            || !self.stored_sha256.as_deref().is_some_and(hash)
        {
            return Err("invalid bundle metadata".into());
        }
        Ok(())
    }
}
fn enqueue_delete(c: &Connection, id: &str) -> Res<()> {
    c.execute(
        "INSERT OR IGNORE INTO report_outbox(report_id) VALUES(?1)",
        [id],
    )
    .map_err(err)?;
    Ok(())
}
fn notice(c: &Connection, id: &str, kind: &str, text: Option<&str>) -> Res<()> {
    c.execute("INSERT INTO report_notices(discord_user_id,report_id,kind,status,fixed_in,text) SELECT discord_user_id,id,?2,status,fixed_in,?3 FROM reports WHERE id=?1 AND deleted=0 AND discord_user_id IS NOT NULL",params![id,kind,text]).map_err(err)?;
    Ok(())
}
fn register_inner(tx: &Connection, r: &Record, failure: Option<&str>) -> Res<()> {
    let existing: Option<(bool, Option<String>)> = tx
        .query_row(
            "SELECT deleted,COALESCE(client_signature,signature) FROM reports WHERE id=?1",
            [&r.report_id],
            |row| Ok((row.get(0)?, row.get(1)?)),
        )
        .optional()
        .map_err(err)?;
    if existing.as_ref().is_some_and(|v| v.0) {
        return Ok(());
    }
    if existing
        .as_ref()
        .is_some_and(|v| v.1.as_deref() != Some(&r.signature))
    {
        return Err("report metadata changed".into());
    }
    let stored_signature: Option<String> = tx
        .query_row(
            "SELECT signature FROM reports WHERE id=?1",
            [&r.report_id],
            |row| row.get(0),
        )
        .optional()
        .map_err(err)?;
    let group_signature = stored_signature.as_deref().unwrap_or(&r.signature);
    tx.execute(
        "INSERT OR IGNORE INTO report_groups(signature,seq) VALUES(?1,0)",
        [group_signature],
    )
    .map_err(err)?;
    let group: i64 = tx
        .query_row(
            "SELECT id FROM report_groups WHERE signature=?1",
            [group_signature],
            |r| r.get(0),
        )
        .map_err(err)?;
    let inserted=tx.execute("INSERT OR IGNORE INTO reports(id,received,version,os,source_format,source_app,signature,consent,bundle_size,bundle_sha256,signature_group,status,fixed_in,delete_after) SELECT ?1,?2,?3,?4,?5,?6,?7,?8,?9,?10,id,status,fixed_in,delete_after FROM report_groups WHERE id=?11",params![r.report_id,r.received,r.dutchman_version,r.os,r.source_format,r.source_app,r.signature,serde_json::to_string(&r.consent).map_err(err)?,r.stored_size,r.stored_sha256,group]).map_err(err)?;
    tx.execute(
        "UPDATE reports SET pull_error=?2,pulled=?3 WHERE id=?1 AND deleted=0",
        params![r.report_id, failure, failure.is_none()],
    )
    .map_err(err)?;
    let changed: bool = tx
        .query_row(
            "SELECT bundle_size IS NOT ?2 OR bundle_sha256 IS NOT ?3 FROM reports WHERE id=?1",
            params![r.report_id, r.stored_size, r.stored_sha256],
            |row| row.get(0),
        )
        .map_err(err)?;
    if failure.is_none() {
        tx.execute(
            "UPDATE reports SET bundle_size=?2,bundle_sha256=?3 WHERE id=?1 AND deleted=0",
            params![r.report_id, r.stored_size, r.stored_sha256],
        )
        .map_err(err)?;
    }
    tx.execute("UPDATE reports SET discord_user_id=(SELECT discord_user_id FROM report_links WHERE report_id=?1) WHERE id=?1 AND deleted=0 AND discord_user_id IS NULL",[&r.report_id]).map_err(err)?;
    if inserted > 0 || (changed && failure.is_none()) {
        bump(tx, group)?;
    }
    Ok(())
}

fn register(c: &Connection, r: &Record, failure: Option<&str>) -> Res<()> {
    let tx = rusqlite::Transaction::new_unchecked(c, rusqlite::TransactionBehavior::Immediate)
        .map_err(err)?;
    register_inner(&tx, r, failure)?;
    tx.commit().map_err(err)
}

pub fn set_status(c: &Connection, id: &str, status: &str, fixed: Option<&str>) -> Res<()> {
    if !matches!(status, "new" | "triaged" | "fixed" | "wontfix")
        || (status == "fixed" && !fixed.is_some_and(version))
        || (status != "fixed" && fixed.is_some())
    {
        return Err("Choose new, triaged, fixed with a version, or wontfix.".into());
    }
    let tx = rusqlite::Transaction::new_unchecked(c, rusqlite::TransactionBehavior::Immediate)
        .map_err(err)?;
    let group: i64 = tx
        .query_row(
            "SELECT signature_group FROM reports WHERE id=?1 AND deleted=0",
            [id],
            |r| r.get(0),
        )
        .map_err(err)?;
    let (old, old_fixed): (String, Option<String>) = tx
        .query_row(
            "SELECT status,fixed_in FROM report_groups WHERE id=?1",
            [group],
            |r| Ok((r.get(0)?, r.get(1)?)),
        )
        .map_err(err)?;
    if old == status && old_fixed.as_deref() == fixed {
        return Ok(());
    }
    let deadline = if status == "fixed" {
        Some(db::now() + 30 * 86400)
    } else {
        None
    };
    tx.execute(
        "UPDATE report_groups SET status=?2,fixed_in=?3,delete_after=?4 WHERE id=?1",
        params![group, status, fixed, deadline],
    )
    .map_err(err)?;
    tx.execute("UPDATE reports SET status=?2,fixed_in=?3,delete_after=?4 WHERE signature_group=?1 AND deleted=0",params![group,status,fixed,deadline]).map_err(err)?;
    let ids = tx
        .prepare("SELECT id FROM reports WHERE signature_group=?1 AND deleted=0")
        .map_err(err)?
        .query_map([group], |r| r.get::<_, String>(0))
        .map_err(err)?
        .collect::<Result<Vec<_>, _>>()
        .map_err(err)?;
    for id in ids {
        notice(&tx, &id, "status", None)?;
    }
    bump(&tx, group)?;
    tx.commit().map_err(err)
}
fn set_confirmed(c: &Connection, id: &str, confirmed: bool) -> Res<()> {
    let tx = rusqlite::Transaction::new_unchecked(c, rusqlite::TransactionBehavior::Immediate)
        .map_err(err)?;
    let group: i64 = tx
        .query_row(
            "SELECT signature_group FROM reports WHERE id=?1 AND deleted=0",
            [id],
            |r| r.get(0),
        )
        .map_err(err)?;
    let changed = tx
        .execute(
            "UPDATE report_groups SET confirmed=?2,confirmed_at=?3 WHERE id=?1 AND confirmed<>?2",
            params![
                group,
                confirmed,
                if confirmed { Some(db::now()) } else { None }
            ],
        )
        .map_err(err)?;
    if changed > 0 {
        bump(&tx, group)?;
    }
    tx.commit().map_err(err)
}

pub fn ask(c: &Connection, id: &str, text: &str) -> Res<()> {
    if text.trim().is_empty() || !printable(text, 2000) {
        return Err("Use 1 to 2000 printable characters.".into());
    }
    let tx = rusqlite::Transaction::new_unchecked(c, rusqlite::TransactionBehavior::Immediate)
        .map_err(err)?;
    let linked=tx.query_row("SELECT EXISTS(SELECT 1 FROM reports WHERE id=?1 AND deleted=0 AND discord_user_id IS NOT NULL)",[id],|r|r.get::<_,bool>(0)).map_err(err)?;
    if !linked {
        return Err("This report is not linked to Discord.".into());
    }
    notice(&tx, id, "question", Some(text))?;
    tx.commit().map_err(err)
}
fn bundle_path(data: &FsPath, id: &str) -> Res<PathBuf> {
    if !valid_id(id) {
        return Err("invalid report id".into());
    }
    Ok(data.join("reports").join(id).join("bundle"))
}
fn remove_bundle(data: &FsPath, id: &str) -> Res<()> {
    match std::fs::remove_file(bundle_path(data, id)?) {
        Ok(()) => Ok(()),
        Err(e) if e.kind() == std::io::ErrorKind::NotFound => Ok(()),
        Err(e) => Err(err(e)),
    }
}
pub fn delete(c: &Connection, data: &FsPath, id: &str) -> Res<()> {
    let tx = rusqlite::Transaction::new_unchecked(c, rusqlite::TransactionBehavior::Immediate)
        .map_err(err)?;
    let folder = bundle_path(data, id)?
        .parent()
        .map(FsPath::to_path_buf)
        .ok_or("invalid report folder")?;
    match std::fs::remove_dir_all(folder) {
        Ok(()) => {}
        Err(e) if e.kind() == std::io::ErrorKind::NotFound => {}
        Err(e) => return Err(err(e)),
    }
    let group: Option<i64> = tx
        .query_row(
            "SELECT signature_group FROM reports WHERE id=?1",
            [id],
            |r| r.get(0),
        )
        .map_err(err)?;
    tx.execute("DELETE FROM report_outbox WHERE report_id=?1", [id])
        .map_err(err)?;
    for table in ["report_notices", "report_links"] {
        tx.execute(&format!("DELETE FROM {table} WHERE report_id=?1"), [id])
            .map_err(err)?;
    }
    tx.execute("UPDATE reports SET version=NULL,os=NULL,source_format=NULL,source_app=NULL,signature=NULL,client_signature=NULL,consent=NULL,bundle_size=NULL,bundle_sha256=NULL,signature_group=NULL,fixed_in=NULL,delete_after=NULL,pull_error=NULL,discord_user_id=NULL,kind=NULL,deleted=1 WHERE id=?1",[id]).map_err(err)?;
    enqueue_delete(&tx, id)?;
    if let Some(group) = group {
        bump(&tx, group)?;
        tx.execute("DELETE FROM report_groups WHERE id=?1 AND NOT EXISTS(SELECT 1 FROM reports WHERE signature_group=?1)",[group]).map_err(err)?;
    }
    tx.commit().map_err(err)
}
fn sweep(c: &Connection, data: &FsPath, now: i64) -> Res<()> {
    let tx = rusqlite::Transaction::new_unchecked(c, rusqlite::TransactionBehavior::Immediate)
        .map_err(err)?;
    let ids = tx
        .prepare("SELECT id FROM reports WHERE deleted=0 AND status='fixed' AND delete_after<=?1")
        .map_err(err)?
        .query_map([now], |r| r.get::<_, String>(0))
        .map_err(err)?
        .collect::<Result<Vec<_>, _>>()
        .map_err(err)?;
    for id in ids {
        if remove_bundle(data, &id).is_err() {
            eprintln!("reports: attachment removal deferred");
        }
    }
    tx.commit().map_err(err)
}

enum RequestError {
    Transit,
    Refused(StatusCode),
}
impl From<RequestError> for String {
    fn from(error: RequestError) -> Self {
        match error {
            RequestError::Transit => "reports request failed".into(),
            RequestError::Refused(status) => {
                format!("reports request refused (HTTP {})", status.as_u16())
            }
        }
    }
}

struct Worker {
    client: reqwest::Client,
    url: String,
    token: String,
}
impl Worker {
    fn new(url: &str, token: &str) -> Res<Self> {
        let u = reqwest::Url::parse(url).map_err(|_| "invalid reports URL")?;
        if !(u.scheme() == "https" || (u.scheme() == "http" && u.host_str() == Some("127.0.0.1")))
            || u.query().is_some()
            || u.fragment().is_some()
            || !u.username().is_empty()
            || u.password().is_some()
        {
            return Err("invalid reports URL".into());
        }
        Ok(Self {
            client: reqwest::Client::builder()
                .no_proxy()
                .redirect(reqwest::redirect::Policy::none())
                .timeout(std::time::Duration::from_secs(600))
                .build()
                .map_err(err)?,
            url: url.trim_end_matches('/').into(),
            token: token.into(),
        })
    }
    fn configured() -> Res<Option<Self>> {
        let url = std::env::var("FIXTURE_REPORTS_URL")
            .ok()
            .or_else(|| {
                std::fs::read_to_string("/etc/fixture-reports.env")
                    .ok()
                    .and_then(|s| {
                        s.lines().find_map(|line| {
                            line.trim()
                                .strip_prefix("FIXTURE_REPORTS_URL=")
                                .map(|v| v.trim().trim_matches('"').trim_matches('\'').to_owned())
                        })
                    })
            })
            .filter(|s| !s.trim().is_empty());
        let token = match std::fs::read_to_string("/etc/fixture-reports.token") {
            Ok(t) => Some(t),
            Err(e) if e.kind() == std::io::ErrorKind::NotFound => None,
            Err(_) => return Err("cannot read reports token".into()),
        };
        match (url, token) {
            (Some(u), Some(t)) if !t.trim().is_empty() => Self::new(&u, t.trim()).map(Some),
            _ => Ok(None),
        }
    }
    async fn send(
        &self,
        method: reqwest::Method,
        path: &str,
        body: Option<Value>,
    ) -> Result<reqwest::Response, RequestError> {
        let mut req = self
            .client
            .request(method, format!("{}{path}", self.url))
            .bearer_auth(&self.token);
        if let Some(body) = body {
            req = req.json(&body);
        }
        let r = req.send().await.map_err(|_| RequestError::Transit)?;
        if !r.status().is_success() {
            return Err(RequestError::Refused(r.status()));
        }
        Ok(r)
    }
    async fn remove(&self, path: &str) -> Res<()> {
        let r = self
            .client
            .delete(format!("{}{path}", self.url))
            .bearer_auth(&self.token)
            .send()
            .await
            .map_err(|_| "reports delete failed")?;
        if r.status().is_success() || r.status() == StatusCode::NOT_FOUND {
            Ok(())
        } else {
            Err(format!(
                "reports delete refused (HTTP {})",
                r.status().as_u16()
            ))
        }
    }
}
async fn read_json(mut response: reqwest::Response, cap: usize) -> Res<Value> {
    let mut bytes = Vec::new();
    while let Some(chunk) = response
        .chunk()
        .await
        .map_err(|_| "reports response failed")?
    {
        if bytes.len() + chunk.len() > cap {
            return Err("reports response too large".into());
        }
        bytes.extend_from_slice(&chunk);
    }
    serde_json::from_slice(&bytes).map_err(|_| "invalid reports response".into())
}
struct Temp(PathBuf);
impl Drop for Temp {
    fn drop(&mut self) {
        let _ = std::fs::remove_file(&self.0);
    }
}
async fn download(w: &Worker, data: &FsPath, r: &Record) -> Res<Temp> {
    let dest = bundle_path(data, &r.report_id)?;
    let folder = dest.parent().ok_or("invalid report folder")?;
    use std::os::unix::fs::DirBuilderExt;
    std::fs::DirBuilder::new()
        .recursive(true)
        .mode(0o700)
        .create(folder)
        .map_err(err)?;
    let tmp = Temp(folder.join(format!(".pull-{:032x}", rand::random::<u128>())));
    use std::os::unix::fs::OpenOptionsExt;
    let mut f = std::fs::OpenOptions::new()
        .write(true)
        .create_new(true)
        .mode(0o600)
        .open(&tmp.0)
        .map_err(err)?;
    let mut response = w
        .send(
            reqwest::Method::GET,
            &format!("/internal/reports/{}/bundle", r.report_id),
            None,
        )
        .await?;
    let cap = BUNDLE_CAP + 1024;
    if response.content_length().is_some_and(|n| n > cap) {
        return Err("report download too large".into());
    }
    let mut n = 0u64;
    let mut sha = Sha256::new();
    while let Some(chunk) = response
        .chunk()
        .await
        .map_err(|_| "report download failed")?
    {
        n += chunk.len() as u64;
        if n > cap {
            return Err("report download too large".into());
        }
        sha.update(&chunk);
        f.write_all(&chunk).map_err(err)?;
    }
    if n != r.stored_size
        || Some(format!("{:x}", sha.finalize())).as_deref() != r.stored_sha256.as_deref()
    {
        return Err("report size or checksum mismatch".into());
    }
    f.sync_all().map_err(err)?;
    Ok(tmp)
}
async fn pull_one(c: &Connection, data: &FsPath, w: &Worker, r: &Record) -> Res<()> {
    r.validate()?;
    let local: Option<(bool, bool)> = c
        .query_row(
            "SELECT deleted,pulled FROM reports WHERE id=?1",
            [&r.report_id],
            |r| Ok((r.get(0)?, r.get(1)?)),
        )
        .optional()
        .map_err(err)?;
    if local.as_ref().is_some_and(|r| r.0) {
        return w
            .remove(&format!("/internal/reports/{}/all", r.report_id))
            .await;
    }
    if r.consent.choice != "summary"
        && (r.bundle_size != Some(r.stored_size) || r.bundle_sha256 != r.stored_sha256)
    {
        register(c, r, Some("report size or checksum mismatch"))?;
        return Err("report size or checksum mismatch".into());
    }
    if local.is_some() {
        let same: bool=c.query_row("SELECT COALESCE(client_signature,signature)=?2 AND source_app=?3 AND source_format=?4 AND version=?5 AND os=?6 FROM reports WHERE id=?1",params![r.report_id,r.signature,r.source_app,r.source_format,r.dutchman_version,r.os],|row|row.get(0)).map_err(err)?;
        if !same {
            c.execute(
                "UPDATE reports SET pull_error='report metadata changed' WHERE id=?1",
                [&r.report_id],
            )
            .map_err(err)?;
            return Err("report metadata changed".into());
        }
    }
    let ready = local.as_ref().is_some_and(|row| row.1);
    if ready {
        let same: bool=c.query_row("SELECT bundle_size=?2 AND COALESCE(bundle_sha256,'')=COALESCE(?3,'') FROM reports WHERE id=?1",params![r.report_id,r.stored_size,r.stored_sha256],|row|row.get(0)).map_err(err)?;
        if !same {
            c.execute(
                "UPDATE reports SET pull_error='report metadata changed' WHERE id=?1",
                [&r.report_id],
            )
            .map_err(err)?;
            return Err("report metadata changed".into());
        }
    }
    if !ready {
        let tmp = if r.stored_size > 0 {
            match download(w, data, r).await {
                Ok(tmp) => Some(tmp),
                Err(e) => {
                    register(c, r, Some(&e))?;
                    return Err(e);
                }
            }
        } else {
            None
        };
        // Serialize the final rename with deletion, so an in-flight pull cannot
        // restore bytes after a deletion request.
        let tx = rusqlite::Transaction::new_unchecked(c, rusqlite::TransactionBehavior::Immediate)
            .map_err(err)?;
        let gone = tx
            .query_row(
                "SELECT EXISTS(SELECT 1 FROM reports WHERE id=?1 AND deleted=1)",
                [&r.report_id],
                |row| row.get::<_, bool>(0),
            )
            .map_err(err)?;
        if !gone {
            register_inner(&tx, r, None)?;
            if let Some(tmp) = tmp {
                let dest = bundle_path(data, &r.report_id)?;
                std::fs::rename(&tmp.0, &dest).map_err(err)?;
                let folder = dest.parent().ok_or("invalid report folder")?;
                std::fs::File::open(folder)
                    .and_then(|f| f.sync_all())
                    .map_err(err)?;
            }
        }
        tx.commit().map_err(err)?;
        if gone {
            return w
                .remove(&format!("/internal/reports/{}/all", r.report_id))
                .await;
        }
    }
    w.remove(&format!("/internal/reports/{}", r.report_id))
        .await
}
async fn flush(c: &Connection, w: &Worker) -> Res<()> {
    let rows = c
        .prepare("SELECT id,report_id FROM report_outbox ORDER BY id")
        .map_err(err)?
        .query_map([], |r| Ok((r.get::<_, i64>(0)?, r.get::<_, String>(1)?)))
        .map_err(err)?
        .collect::<Result<Vec<_>, _>>()
        .map_err(err)?;
    for (oid, id) in rows {
        if valid_id(&id)
            && w.remove(&format!("/internal/reports/{id}/all"))
                .await
                .is_ok()
        {
            c.execute("DELETE FROM report_outbox WHERE id=?1", [oid])
                .map_err(err)?;
        } else {
            eprintln!("reports: deletion deferred");
        }
    }
    Ok(())
}
async fn pull(c: &Connection, data: &FsPath, w: &Worker) -> Res<()> {
    flush(c, w).await?;
    let response = match w
        .send(reqwest::Method::GET, "/internal/reports?limit=50", None)
        .await
    {
        Ok(response) => response,
        Err(RequestError::Transit) => {
            eprintln!("reports: worker request failed in transit, will retry next run");
            return Ok(());
        }
        Err(RequestError::Refused(status))
            if status == StatusCode::TOO_MANY_REQUESTS || status.is_server_error() =>
        {
            eprintln!(
                "reports: worker busy (HTTP {}), will retry next run",
                status.as_u16()
            );
            return Ok(());
        }
        Err(error) => return Err(error.into()),
    };
    let list = read_json(response, 1024 * 1024).await?;
    let rows = list
        .as_array()
        .or_else(|| list.get("reports").and_then(Value::as_array))
        .ok_or("invalid report list")?;
    if rows.len() > 50 {
        return Err("too many reports".into());
    }
    for row in rows {
        match serde_json::from_value::<Record>(row.clone()) {
            Ok(r) => {
                if pull_one(c, data, w, &r).await.is_err() {
                    eprintln!("reports: one report could not be pulled");
                }
            }
            Err(_) => eprintln!("reports: invalid report skipped"),
        }
    }
    sweep(c, data, db::now())?;
    Ok(())
}

fn group_pairs(c: &Connection, group: i64) -> Res<Vec<Value>> {
    c.prepare("SELECT p.id,p.status FROM reports r JOIN pairs p ON p.report_id=r.id WHERE r.signature_group=?1 AND r.deleted=0 ORDER BY p.id LIMIT 20")
        .map_err(err)?.query_map([group], |r| Ok(json!({"id":r.get::<_,i64>(0)?,"status":r.get::<_,String>(1)?})))
        .map_err(err)?.collect::<Result<Vec<_>,_>>().map_err(err)
}

fn groups(c: &Connection, after: i64, limit: i64) -> Res<Vec<Value>> {
    let mut rows = c.prepare("SELECT g.id,g.seq,r.id,r.source_format,r.source_app,r.version,r.os,g.signature,(SELECT MAX(COALESCE(b.bundle_size,0)) FROM reports b WHERE b.signature_group=g.id AND b.deleted=0),(SELECT COUNT(*) FROM reports m WHERE m.signature_group=g.id AND m.deleted=0),g.status,g.fixed_in,g.confirmed FROM report_groups g JOIN reports r ON r.id=(SELECT MIN(id) FROM reports WHERE signature_group=g.id AND deleted=0) WHERE g.seq>?1 ORDER BY g.seq LIMIT ?2").map_err(err)?.query_map(params![after,limit.clamp(1,100)],|r| {
        let id:String=r.get(2)?;
        Ok(json!({"group":r.get::<_,i64>(0)?,"seq":r.get::<_,i64>(1)?,"report_id":id,"source_format":r.get::<_,String>(3)?,"source_app":r.get::<_,String>(4)?,"version":r.get::<_,String>(5)?,"os":r.get::<_,String>(6)?,"signature":r.get::<_,String>(7)?,"bundle_size":r.get::<_,u64>(8)?,"count":r.get::<_,i64>(9)?,"status":r.get::<_,String>(10)?,"fixed_in":r.get::<_,Option<String>>(11)?,"confirmed":r.get::<_,bool>(12)?,"admin_path":format!("reports/{id}")}))
    }).map_err(err)?.collect::<Result<Vec<Value>,_>>().map_err(err)?;
    for row in &mut rows {
        row["pairs"] = json!(group_pairs(c, row["group"].as_i64().unwrap_or(0))?);
    }
    Ok(rows)
}
fn detail(c: &Connection, id: &str) -> Res<Value> {
    c.query_row("SELECT id,received,version,os,source_format,source_app,signature,consent,bundle_size,bundle_sha256,status,fixed_in,signature_group,delete_after,deleted,pulled,pull_error,COALESCE((SELECT confirmed FROM report_groups WHERE id=reports.signature_group),0) FROM reports WHERE id=?1",[id],|r|Ok(json!({
        "id":r.get::<_,String>(0)?,"received":r.get::<_,i64>(1)?,"version":r.get::<_,Option<String>>(2)?,"os":r.get::<_,Option<String>>(3)?,"source_format":r.get::<_,Option<String>>(4)?,"source_app":r.get::<_,Option<String>>(5)?,"signature":r.get::<_,Option<String>>(6)?,"consent":r.get::<_,Option<String>>(7)?,"bundle_size":r.get::<_,Option<u64>>(8)?,"bundle_sha256":r.get::<_,Option<String>>(9)?,"status":r.get::<_,String>(10)?,"fixed_in":r.get::<_,Option<String>>(11)?,"group":r.get::<_,Option<i64>>(12)?,"delete_after":r.get::<_,Option<i64>>(13)?,"deleted":r.get::<_,bool>(14)?,"pulled":r.get::<_,bool>(15)?,"pull_error":r.get::<_,Option<String>>(16)?,"confirmed":r.get::<_,bool>(17)?
    }))).map_err(err)
}
fn known(c: &Connection) -> Res<Vec<Value>> {
    c.prepare("SELECT g.signature,g.status,g.fixed_in,COUNT(r.id) FROM report_groups g JOIN reports r ON r.signature_group=g.id AND r.deleted=0 WHERE g.confirmed=1 GROUP BY g.id ORDER BY g.signature")
        .map_err(err)?.query_map([], |r| Ok(json!({
            "signature":r.get::<_,String>(0)?,"status":r.get::<_,String>(1)?,
            "fixed_in":r.get::<_,Option<String>>(2)?,"count":r.get::<_,i64>(3)?
        }))).map_err(err)?.collect::<Result<Vec<_>,_>>().map_err(err)
}
fn fixes(c: &Connection, release: &str) -> Res<Vec<String>> {
    if !version(release) {
        return Err("Use a version with at most 40 characters and no spaces.".into());
    }
    c.prepare("SELECT r.id FROM reports r JOIN report_groups g ON g.id=r.signature_group WHERE r.deleted=0 AND g.status='fixed' AND g.fixed_in=?1 ORDER BY r.id").map_err(err)?.query_map([release],|row|row.get::<_,String>(0)).map_err(err)?.map(|r|r.map(|id|format!("{:x}",Sha256::digest(id.as_bytes())))).collect::<Result<Vec<_>,_>>().map_err(err)
}
// Only the digest is persisted; minting rotates the reader credential independently
// of the bot and workers. Refuse existing files (including symlinks).
fn reader_token(c: &Connection, out: &FsPath) -> Res<()> {
    use std::os::unix::fs::OpenOptionsExt;
    let token = crate::web::new_token();
    let mut file = std::fs::OpenOptions::new()
        .write(true)
        .create_new(true)
        .mode(0o600)
        .open(out)
        .map_err(|_| "cannot create reader token file (must not already exist)".to_string())?;
    let result = (|| {
        writeln!(file, "{token}").map_err(|_| "cannot write reader token file".to_string())?;
        file.sync_all()
            .map_err(|_| "cannot sync reader token file".to_string())?;
        db::set_setting(
            c,
            "report_reader_token_sha256",
            &format!("{:x}", Sha256::digest(token.as_bytes())),
        )
    })();
    if result.is_err() {
        let _ = std::fs::remove_file(out);
    }
    result
}

pub fn reader_authorized(c: &Connection, headers: &axum::http::HeaderMap) -> Res<bool> {
    use subtle::ConstantTimeEq;
    let supplied = headers
        .get(header::AUTHORIZATION)
        .and_then(|h| h.to_str().ok())
        .and_then(|h| h.strip_prefix("Bearer "))
        .unwrap_or("");
    let stored = db::setting(c, "report_reader_token_sha256")?;
    let digest = format!("{:x}", Sha256::digest(supplied.as_bytes()));
    Ok(stored.is_some_and(|s| bool::from(s.as_bytes().ct_eq(digest.as_bytes()))))
}

#[derive(Default, Deserialize)]
struct ReaderQuery {
    personal: Option<u8>,
    status: Option<String>,
    /// Unix seconds, inclusive. Lists are newest first, with id as the tie breaker.
    since: Option<i64>,
    limit: Option<i64>,
}
fn reader_detail(c: &Connection, data: &FsPath, id: &str, personal: bool) -> Res<Value> {
    let mut row = detail(c, id)?;
    let (kind, contact): (Option<String>, Option<String>) = c
        .query_row(
            "SELECT kind,discord_user_id FROM reports WHERE id=?1",
            [id],
            |r| Ok((r.get(0)?, r.get(1)?)),
        )
        .map_err(err)?;
    row["kind"] = json!(kind);
    row["signature_group"] = row["group"].clone();
    let path = bundle_path(data, id)?;
    row["bundle_path"] = if row["deleted"] != true && path.is_file() {
        json!(path)
    } else {
        Value::Null
    };
    if personal {
        row["discord_user_id"] = json!(contact);
    }
    let counts = c.prepare("SELECT status,fixed_in,kind,COUNT(*) FROM reports WHERE signature_group=?1 GROUP BY status,fixed_in,kind ORDER BY status,fixed_in,kind").map_err(err)?
        .query_map([row["signature_group"].as_i64()], |r| Ok(json!({
            "status":r.get::<_,String>(0)?, "fixed_in":r.get::<_,Option<String>>(1)?,
            "kind":r.get::<_,Option<String>>(2)?, "n":r.get::<_,i64>(3)?
        }))).map_err(err)?.collect::<Result<Vec<_>,_>>().map_err(err)?;
    row["group_counts"] = json!(counts);
    Ok(row)
}
fn reader_error(status: StatusCode, message: &str) -> Response {
    (
        status,
        [(header::CACHE_CONTROL, "no-store")],
        Json(json!({"error":message})),
    )
        .into_response()
}
fn reader_json(value: Value) -> Response {
    ([(header::CACHE_CONTROL, "no-store")], Json(value)).into_response()
}
async fn reader_show(
    State(st): State<Arc<AppState>>,
    Path(prefix): Path<String>,
    Query(q): Query<ReaderQuery>,
) -> R {
    if prefix.is_empty()
        || prefix.len() > 64
        || !prefix
            .bytes()
            .all(|b| b.is_ascii_digit() || (b'a'..=b'f').contains(&b))
    {
        return Ok(reader_error(
            StatusCode::BAD_REQUEST,
            "invalid report prefix",
        ));
    }
    let c = st.conn()?;
    let ids = c
        .prepare("SELECT id FROM reports WHERE id>=?1 AND id<(?1 || 'g') ORDER BY id LIMIT 2")
        .map_err(err)?
        .query_map([&prefix], |r| r.get::<_, String>(0))
        .map_err(err)?
        .collect::<Result<Vec<_>, _>>()
        .map_err(err)?;
    // A full ID wins even if another longer ID shares its prefix.
    let id = if ids.contains(&prefix) {
        &prefix
    } else {
        match ids.as_slice() {
            [id] => id,
            [] => return Ok(reader_error(StatusCode::NOT_FOUND, "report not found")),
            _ => {
                return Ok(reader_error(
                    StatusCode::CONFLICT,
                    "ambiguous report prefix",
                ))
            }
        }
    };
    Ok(reader_json(reader_detail(
        &c,
        &st.data_dir,
        id,
        q.personal == Some(1),
    )?))
}
async fn reader_list(State(st): State<Arc<AppState>>, Query(q): Query<ReaderQuery>) -> R {
    let c = st.conn()?;
    let ids = c.prepare("SELECT id FROM reports WHERE (?1 IS NULL OR status=?1) AND received>=?2 ORDER BY received DESC,id LIMIT ?3").map_err(err)?
        .query_map(params![q.status,q.since.unwrap_or(0),q.limit.unwrap_or(50).clamp(1,100)], |r| r.get::<_,String>(0)).map_err(err)?
        .collect::<Result<Vec<_>,_>>().map_err(err)?;
    let rows = ids
        .iter()
        .map(|id| reader_detail(&c, &st.data_dir, id, q.personal == Some(1)))
        .collect::<Res<Vec<_>>>()?;
    Ok(reader_json(json!({"reports":rows})))
}

pub async fn command(c: &Connection, data: &FsPath, args: &[String]) -> Res<()> {
    match args.first().map(String::as_str) {
        Some("reader-token") if args.len() == 3 && args[1] == "--out" => {
            reader_token(c, FsPath::new(&args[2]))
        }
        Some("pull") if args.len() == 1 => {
            sweep(c, data, db::now())?;
            let Some(w) = Worker::configured()? else {
                eprintln!("reports: URL or token absent; skipping pull");
                return Ok(());
            };
            pull(c, data, &w).await
        }
        Some("resign") if args.len() == 1 => {
            println!("{} checked pairs revisited", resign(c)?);
            Ok(())
        }
        Some("list") if args.len() == 1 => {
            let rows = c.prepare("SELECT id,status,deleted FROM reports ORDER BY received,id").map_err(err)?
                .query_map([], |r| Ok((r.get::<_,String>(0)?, r.get::<_,String>(1)?, r.get::<_,bool>(2)?)))
                .map_err(err)?.collect::<Result<Vec<_>,_>>().map_err(err)?;
            for (id,status,deleted) in rows {
                println!("{id} {status}{}", if deleted { " deleted" } else { "" });
            }
            Ok(())
        }
        Some("show") if args.len() == 2 => {
            println!("{}", serde_json::to_string_pretty(&detail(c, &args[1])?).map_err(err)?);
            Ok(())
        }
        Some("confirm" | "unconfirm") if args.len() == 2 => {
            set_confirmed(c, &args[1], args[0] == "confirm")
        }
        Some("known") if args.len() == 1 => {
            println!("{}", serde_json::to_string(&known(c)?).map_err(err)?);
            Ok(())
        }
        Some("fixes") if args.len() == 2 => {
            println!("{}", serde_json::to_string(&fixes(c, &args[1])?).map_err(err)?);
            Ok(())
        }
        Some("status") if (3..=4).contains(&args.len()) => {
            set_status(c, &args[1], &args[2], args.get(3).map(String::as_str))
        }
        Some("delete") if args.len() == 2 => delete(c, data, &args[1]),
        Some("ask") if args.len() == 3 => ask(c, &args[1], &args[2]),
        _ => Err("usage: fixture-portal reports reader-token --out PATH|pull|resign|list|known|show ID|confirm ID|unconfirm ID|status ID STATUS [VERSION]|delete ID|ask ID TEXT|fixes VERSION".into()),
    }
}

pub fn routes() -> Router<Arc<AppState>> {
    Router::new()
        .route("/api/reports", get(reader_list))
        .route("/api/reports/{id}", get(reader_show))
        .route("/api/bot/reports", get(bot_list))
        .route("/api/bot/reports/notices", get(bot_notices))
        .route("/api/bot/reports/claim", post(bot_claim))
        .route("/admin/{atoken}/reports", get(admin_list))
        .route("/admin/{atoken}/reports/{id}", get(admin_detail))
        .route("/admin/{atoken}/reports/{id}/bundle", get(admin_bundle))
        .route("/admin/{atoken}/reports/{id}/confirm", post(admin_confirm))
        .route(
            "/admin/{atoken}/reports/{id}/unconfirm",
            post(admin_unconfirm),
        )
        .route("/admin/{atoken}/reports/{id}/status", post(admin_status))
        .route("/admin/{atoken}/reports/{id}/ask", post(admin_ask))
        .route("/admin/{atoken}/reports/{id}/delete", post(admin_delete))
        .layer(DefaultBodyLimit::max(16 * 1024))
}
#[derive(Default, Deserialize)]
struct Cursor {
    after: Option<i64>,
    limit: Option<i64>,
}
async fn bot_list(State(st): State<Arc<AppState>>, Query(q): Query<Cursor>) -> R {
    let after = q.after.unwrap_or(0);
    let rows = groups(&*st.conn()?, after, q.limit.unwrap_or(50))?;
    let next = rows.last().and_then(|r| r["seq"].as_i64()).unwrap_or(after);
    Ok((
        [(header::CACHE_CONTROL, "no-store")],
        Json(json!({"reports":rows,"next":next})),
    )
        .into_response())
}
fn notices(c: &Connection, after: i64, limit: i64) -> Res<Vec<Value>> {
    c.prepare("SELECT seq,discord_user_id,report_id,kind,status,fixed_in,text FROM report_notices WHERE seq>?1 ORDER BY seq LIMIT ?2").map_err(err)?.query_map(params![after,limit.clamp(1,100)],|r|Ok(json!({"seq":r.get::<_,i64>(0)?,"discord_user_id":r.get::<_,String>(1)?,"report_id":r.get::<_,String>(2)?,"kind":r.get::<_,String>(3)?,"status":r.get::<_,String>(4)?,"fixed_in":r.get::<_,Option<String>>(5)?,"text":r.get::<_,Option<String>>(6)?}))).map_err(err)?.collect::<Result<Vec<_>,_>>().map_err(err)
}
async fn bot_notices(State(st): State<Arc<AppState>>, Query(q): Query<Cursor>) -> R {
    let after = q.after.unwrap_or(0);
    let rows = notices(&*st.conn()?, after, q.limit.unwrap_or(50))?;
    let next = rows.last().and_then(|r| r["seq"].as_i64()).unwrap_or(after);
    Ok((
        [(header::CACHE_CONTROL, "no-store")],
        Json(json!({"notices":rows,"next":next})),
    )
        .into_response())
}
#[derive(Deserialize)]
#[serde(deny_unknown_fields)]
struct Claim {
    report_id: String,
    code: String,
    discord_user_id: String,
}
async fn claim(st: &AppState, w: &Worker, c: Claim) -> Res<()> {
    if !valid_id(&c.report_id)
        || c.code.len() != 10
        || !c
            .code
            .bytes()
            .all(|b| b.is_ascii_uppercase() || (b'2'..=b'7').contains(&b))
        || !(1..=20).contains(&c.discord_user_id.len())
        || !c.discord_user_id.bytes().all(|b| b.is_ascii_digit())
    {
        return Err("claim failed".into());
    }
    let unavailable=st.conn().map_err(|_|"claim failed")?.query_row("SELECT EXISTS(SELECT 1 FROM reports WHERE id=?1 AND deleted=1) OR EXISTS(SELECT 1 FROM report_links WHERE report_id=?1)",[&c.report_id],|r|r.get::<_,bool>(0)).map_err(err)?;
    if unavailable {
        return Err("claim failed".into());
    }
    w.send(
        reqwest::Method::POST,
        &format!("/internal/reports/{}/claim", c.report_id),
        Some(json!({"code":c.code})),
    )
    .await?;
    let conn = st.conn().map_err(|_| "claim failed")?;
    let tx = conn.unchecked_transaction().map_err(err)?;
    if tx
        .query_row(
            "SELECT EXISTS(SELECT 1 FROM reports WHERE id=?1 AND deleted=1)",
            [&c.report_id],
            |r| r.get::<_, bool>(0),
        )
        .map_err(err)?
    {
        return Err("claim failed".into());
    }
    tx.execute(
        "INSERT INTO report_links(report_id,discord_user_id) VALUES(?1,?2)",
        params![c.report_id, c.discord_user_id],
    )
    .map_err(err)?;
    tx.execute(
        "UPDATE reports SET discord_user_id=?2 WHERE id=?1 AND deleted=0",
        params![c.report_id, c.discord_user_id],
    )
    .map_err(err)?;
    tx.commit().map_err(err)?;
    Ok(())
}
async fn bot_claim(
    State(st): State<Arc<AppState>>,
    body: Result<Json<Claim>, axum::extract::rejection::JsonRejection>,
) -> Response {
    let result = async {
        let Json(c) = body.map_err(|_| "claim failed")?;
        let w = Worker::configured()?.ok_or("claim failed")?;
        claim(&st, &w, c).await
    }
    .await;
    let (code, v) = if result.is_ok() {
        (StatusCode::OK, json!({"ok":true}))
    } else {
        (
            StatusCode::BAD_REQUEST,
            json!({"error":"Could not link this report."}),
        )
    };
    (code, [(header::CACHE_CONTROL, "no-store")], Json(v)).into_response()
}
fn private_html(title: &str, body: &str) -> Response {
    (
        [
            (header::CACHE_CONTROL, "no-store"),
            (header::REFERRER_POLICY, "no-referrer"),
        ],
        Html(page(title, "", body)),
    )
        .into_response()
}
fn confirmation_label(confirmed: bool) -> &'static str {
    if confirmed {
        "confirmed by replay"
    } else {
        "unverified"
    }
}
async fn admin_list(State(st): State<Arc<AppState>>, Path(token): Path<String>) -> R {
    st.admin(&token)?;
    let c = st.conn()?;
    let rows=c.prepare("SELECT id,status,source_format,version,deleted,pull_error,COALESCE((SELECT confirmed FROM report_groups WHERE id=reports.signature_group),0) FROM reports ORDER BY received DESC,id").map_err(err)?.query_map([],|r|Ok((r.get::<_,String>(0)?,r.get::<_,String>(1)?,r.get::<_,Option<String>>(2)?,r.get::<_,Option<String>>(3)?,r.get::<_,bool>(4)?,r.get::<_,Option<String>>(5)?,r.get::<_,bool>(6)?))).map_err(err)?.collect::<Result<Vec<_>,_>>().map_err(err)?;
    let mut body = format!(
        "<h1>Reports</h1><p><a href=\"/admin/{}\">Admin</a></p><ul>",
        esc(&token)
    );
    for (id, status, format, version, deleted, failure, confirmed) in rows {
        body.push_str(&format!(
            "<li><a href=\"/admin/{}/reports/{}\">{}</a> · {} · {} · {} · Signature: {}{}{}</li>",
            esc(&token),
            esc(&id),
            esc(&id),
            esc(&status),
            esc(format.as_deref().unwrap_or("")),
            esc(version.as_deref().unwrap_or("")),
            confirmation_label(confirmed),
            if deleted { " · deleted" } else { "" },
            if failure.is_some() {
                " · could not receive file"
            } else {
                ""
            }
        ));
    }
    body.push_str("</ul>");
    Ok(private_html("Reports", &body))
}
async fn admin_detail(
    State(st): State<Arc<AppState>>,
    Path((token, id)): Path<(String, String)>,
) -> R {
    st.admin(&token)?;
    let c = st.conn()?;
    let d = detail(&c, &id).map_err(|_| not_found())?;
    let root = format!("/admin/{}/reports/{}", esc(&token), esc(&id));
    let mut body=format!("<h1>Report {}</h1><p><a href=\"/admin/{}/reports\">Reports</a></p><p>Signature: {}</p><dl>",esc(&id),esc(&token),confirmation_label(d["confirmed"] == true));
    for key in [
        "received",
        "version",
        "os",
        "source_format",
        "source_app",
        "signature",
        "bundle_size",
        "bundle_sha256",
        "status",
        "fixed_in",
        "pull_error",
        "deleted",
    ] {
        let text = d[key].as_str().map(str::to_owned).unwrap_or_else(|| {
            if d[key].is_null() {
                String::new()
            } else {
                d[key].to_string()
            }
        });
        let label = match key {
            "received" => "Received",
            "version" => "Version",
            "os" => "Operating system",
            "source_format" => "Format",
            "source_app" => "App",
            "signature" => "Signature",
            "bundle_size" => "Size in bytes",
            "bundle_sha256" => "SHA-256",
            "status" => "Status",
            "fixed_in" => "Fixed in",
            "pull_error" => "Receiving error",
            "deleted" => "Deleted",
            _ => key,
        };
        body.push_str(&format!("<dt>{}</dt><dd>{}</dd>", esc(label), esc(&text)));
    }
    let public = d["consent"]
        .as_str()
        .and_then(|s| serde_json::from_str::<Consent>(s).ok())
        .is_some_and(|c| c.public_test);
    body.push_str(&format!(
        "<dt>Public test permission</dt><dd>{}</dd></dl>",
        if public { "Yes" } else { "No" }
    ));
    body.push_str("<h2>Attached submissions</h2><ul>");
    let attached = c
        .prepare("SELECT id,status FROM pairs WHERE report_id=?1 ORDER BY id")
        .map_err(err)?
        .query_map([&id], |r| Ok((r.get::<_, i64>(0)?, r.get::<_, String>(1)?)))
        .map_err(err)?
        .collect::<Result<Vec<_>, _>>()
        .map_err(err)?;
    for (pair, status) in attached {
        body.push_str(&format!(
            "<li><a href=\"/owner/pairs/{pair}\">Submission {pair}</a>: {}</li>",
            esc(&status)
        ));
    }
    body.push_str("</ul>");
    if d["deleted"] == false {
        let count: i64 = c
            .query_row(
                "SELECT COUNT(*) FROM reports WHERE signature_group=?1 AND deleted=0",
                [d["group"].as_i64()],
                |r| r.get(0),
            )
            .map_err(err)?;
        body.push_str(&format!("<p>Reports with this signature: {count}</p>"));
        let (action, label) = if d["confirmed"] == true {
            ("unconfirm", "Unconfirm")
        } else {
            ("confirm", "Confirm")
        };
        body.push_str(&format!(
            r#"<form method="post" action="{root}/{action}"><button>{label}</button></form>"#
        ));
        if bundle_path(&st.data_dir, &id)?.is_file() {
            body.push_str(&format!(
                "<p><a href=\"{root}/bundle\">Download attachment</a></p>"
            ));
        }
        body.push_str(&format!(r#"<form method="post" action="{root}/status"><label>Status <select name="status"><option>new</option><option>triaged</option><option>fixed</option><option>wontfix</option></select></label><label>Fixed in <input name="version" maxlength="40"></label><button>Save status</button></form><form method="post" action="{root}/ask"><label>Question <textarea name="text" maxlength="2000" required></textarea></label><button>Send question</button></form><form method="post" action="{root}/delete"><button>Delete report</button></form>"#));
    }
    Ok(private_html("Report", &body))
}
async fn admin_bundle(
    State(st): State<Arc<AppState>>,
    Path((token, id)): Path<(String, String)>,
) -> R {
    st.admin(&token)?;
    let d = detail(&*st.conn()?, &id).map_err(|_| not_found())?;
    if d["deleted"] == true {
        return Err(not_found());
    }
    let f = tokio::fs::File::open(bundle_path(&st.data_dir, &id)?)
        .await
        .map_err(|_| not_found())?;
    // Stream large files with bounded memory; no file content enters a page.
    let stream = futures_util::stream::try_unfold(f, |mut f| async move {
        use tokio::io::AsyncReadExt;
        let mut bytes = vec![0u8; 64 * 1024];
        let n = f.read(&mut bytes).await?;
        if n == 0 {
            Ok::<_, std::io::Error>(None)
        } else {
            bytes.truncate(n);
            Ok(Some((bytes, f)))
        }
    });
    Ok((
        [
            (header::CONTENT_TYPE, "application/octet-stream".to_owned()),
            (
                header::CONTENT_DISPOSITION,
                format!("attachment; filename=\"{id}-bundle\""),
            ),
            (header::CACHE_CONTROL, "no-store".into()),
            (header::X_CONTENT_TYPE_OPTIONS, "nosniff".into()),
        ],
        axum::body::Body::from_stream(stream),
    )
        .into_response())
}
#[derive(Deserialize)]
struct StatusForm {
    status: String,
    version: Option<String>,
}
#[derive(Deserialize)]
struct AskForm {
    text: String,
}
async fn admin_confirm(
    State(st): State<Arc<AppState>>,
    Path((token, id)): Path<(String, String)>,
) -> R {
    st.admin(&token)?;
    set_confirmed(&*st.conn()?, &id, true).map_err(|e| AppError(StatusCode::BAD_REQUEST, e))?;
    Ok(Redirect::to(&format!("/admin/{token}/reports/{id}")).into_response())
}
async fn admin_unconfirm(
    State(st): State<Arc<AppState>>,
    Path((token, id)): Path<(String, String)>,
) -> R {
    st.admin(&token)?;
    set_confirmed(&*st.conn()?, &id, false).map_err(|e| AppError(StatusCode::BAD_REQUEST, e))?;
    Ok(Redirect::to(&format!("/admin/{token}/reports/{id}")).into_response())
}
async fn admin_status(
    State(st): State<Arc<AppState>>,
    Path((token, id)): Path<(String, String)>,
    Form(f): Form<StatusForm>,
) -> R {
    st.admin(&token)?;
    set_status(
        &*st.conn()?,
        &id,
        &f.status,
        f.version.as_deref().filter(|s| !s.is_empty()),
    )
    .map_err(|e| AppError(StatusCode::BAD_REQUEST, e))?;
    Ok(Redirect::to(&format!("/admin/{token}/reports/{id}")).into_response())
}
async fn admin_ask(
    State(st): State<Arc<AppState>>,
    Path((token, id)): Path<(String, String)>,
    Form(f): Form<AskForm>,
) -> R {
    st.admin(&token)?;
    ask(&*st.conn()?, &id, &f.text).map_err(|e| AppError(StatusCode::BAD_REQUEST, e))?;
    Ok(Redirect::to(&format!("/admin/{token}/reports/{id}")).into_response())
}
async fn admin_delete(
    State(st): State<Arc<AppState>>,
    Path((token, id)): Path<(String, String)>,
) -> R {
    st.admin(&token)?;
    delete(&*st.conn()?, &st.data_dir, &id)?;
    Ok(Redirect::to(&format!("/admin/{token}/reports/{id}")).into_response())
}

#[cfg(test)]
mod tests {
    use super::*;
    use axum::{body::Body, extract::Request};
    use std::sync::{
        atomic::{AtomicBool, Ordering},
        Mutex,
    };
    struct Folder(PathBuf);
    impl Folder {
        fn new() -> Self {
            let p =
                std::env::temp_dir().join(format!("report-test-{:032x}", rand::random::<u128>()));
            std::fs::create_dir(&p).unwrap();
            Self(p)
        }
    }
    impl Drop for Folder {
        fn drop(&mut self) {
            let _ = std::fs::remove_dir_all(&self.0);
        }
    }
    fn record(id: &str, bytes: &[u8]) -> Value {
        json!({"schema":1,"report_id":id,"dutchman_version":"0.2.7","os":"linux","source_format":"cad","source_app":"Synthetic <app>","signature":"unverified <signature>","consent":{"choice":"bundle","text_version":1,"public_test":true},"bundle_size":bytes.len(),"bundle_sha256":format!("{:x}",Sha256::digest(bytes)),"received":100,"stored_size":bytes.len(),"stored_sha256":format!("{:x}",Sha256::digest(bytes))})
    }
    const A: &str = "0123456789abcdef";
    const B: &str = "1123456789abcdef";
    const C: &str = "2123456789abcdef";
    #[derive(Default)]
    struct Fake {
        records: Mutex<Vec<Value>>,
        bundles: Mutex<std::collections::HashMap<String, Vec<u8>>>,
        calls: Mutex<Vec<(String, String, Value)>>,
        fail: AtomicBool,
        list_status: Mutex<Option<StatusCode>>,
    }
    async fn fake(State(f): State<Arc<Fake>>, req: Request) -> Response {
        if req
            .headers()
            .get(header::AUTHORIZATION)
            .and_then(|h| h.to_str().ok())
            != Some("Bearer test-token")
        {
            return StatusCode::NOT_FOUND.into_response();
        }
        let method = req.method().to_string();
        let path = req.uri().path().to_owned();
        let body = axum::body::to_bytes(req.into_body(), 16384).await.unwrap();
        let body = serde_json::from_slice(&body).unwrap_or(Value::Null);
        f.calls
            .lock()
            .unwrap()
            .push((method.clone(), path.clone(), body));
        if path == "/internal/reports" && method == "GET" {
            if let Some(status) = *f.list_status.lock().unwrap() {
                return status.into_response();
            }
            return Json(json!({"reports":*f.records.lock().unwrap()})).into_response();
        }
        if method == "GET" && path.ends_with("/bundle") {
            let id = path.split('/').nth(3).unwrap();
            let bytes = f
                .bundles
                .lock()
                .unwrap()
                .get(id)
                .cloned()
                .unwrap_or_default();
            // Unknown length exercises the streaming cap too.
            return Body::from_stream(futures_util::stream::iter(
                bytes.into_iter().map(|b| Ok::<_, std::io::Error>(vec![b])),
            ))
            .into_response();
        }
        if f.fail.load(Ordering::SeqCst) {
            return StatusCode::SERVICE_UNAVAILABLE.into_response();
        }
        StatusCode::NO_CONTENT.into_response()
    }
    async fn server(f: Arc<Fake>) -> (Worker, tokio::task::JoinHandle<()>) {
        let l = tokio::net::TcpListener::bind("127.0.0.1:0").await.unwrap();
        let w = Worker::new(&format!("http://{}", l.local_addr().unwrap()), "test-token").unwrap();
        let task = tokio::spawn(async move {
            axum::serve(l, Router::new().fallback(fake).with_state(f))
                .await
                .unwrap();
        });
        (w, task)
    }
    #[tokio::test]
    async fn list_refusals_retry_only_transient_statuses() {
        for status in [
            StatusCode::SERVICE_UNAVAILABLE,
            StatusCode::TOO_MANY_REQUESTS,
            StatusCode::UNAUTHORIZED,
        ] {
            let c = db::open(FsPath::new(":memory:")).unwrap();
            let dir = Folder::new();
            // Keep a bundle to verify that a later refusal skips sweep.
            let folder = dir.0.join("reports").join(A);
            std::fs::create_dir_all(&folder).unwrap();
            let stale = folder.join(".pull-abandoned");
            std::fs::write(&stale, b"keep").unwrap();
            let f = Arc::new(Fake::default());
            *f.list_status.lock().unwrap() = Some(status);
            let (w, task) = server(f).await;
            let result = pull(&c, &dir.0, &w).await;
            if status == StatusCode::UNAUTHORIZED {
                assert!(result.unwrap_err().contains("HTTP 401"));
            } else {
                result.unwrap();
            }
            assert_eq!(
                c.query_row("SELECT COUNT(*) FROM reports", [], |r| r.get::<_, i64>(0))
                    .unwrap(),
                0
            );
            c.execute(
                "INSERT INTO reports(id,received,status,delete_after) VALUES (?1,0,'fixed',0)",
                [A],
            )
            .unwrap();
            let _ = pull(&c, &dir.0, &w).await;
            assert!(stale.exists());
            task.abort();
        }
    }
    #[tokio::test]
    async fn delete_refusal_includes_status() {
        let f = Arc::new(Fake::default());
        f.fail.store(true, Ordering::SeqCst);
        let (w, task) = server(f).await;
        assert_eq!(
            w.remove("/internal/reports/test").await.unwrap_err(),
            "reports delete refused (HTTP 503)"
        );
        task.abort();
    }
    #[tokio::test]
    async fn pull_verifies_each_report_and_repeats_only_delete() {
        let c = db::open(FsPath::new(":memory:")).unwrap();
        let dir = Folder::new();
        let f = Arc::new(Fake::default());
        let mut bad = record(A, b"bad");
        bad["stored_sha256"] = json!("0".repeat(64));
        bad["bundle_sha256"] = bad["stored_sha256"].clone();
        let mut invalid = record(C, b"bad");
        invalid["report_id"] = json!("../../outside");
        *f.records.lock().unwrap() = vec![bad, invalid, record(B, b"good")];
        f.bundles.lock().unwrap().insert(A.into(), b"bad".to_vec());
        f.bundles.lock().unwrap().insert(B.into(), b"good".to_vec());
        let (w, task) = server(f.clone()).await;
        pull(&c, &dir.0, &w).await.unwrap();
        assert_eq!(
            detail(&c, A).unwrap()["pull_error"],
            "report size or checksum mismatch"
        );
        assert!(!bundle_path(&dir.0, A).unwrap().exists());
        assert_eq!(
            std::fs::read(bundle_path(&dir.0, B).unwrap()).unwrap(),
            b"good"
        );
        assert!(!f
            .calls
            .lock()
            .unwrap()
            .iter()
            .any(|(m, p, _)| m == "DELETE" && p.ends_with(A)));
        f.calls.lock().unwrap().clear();
        *f.records.lock().unwrap() = vec![record(B, b"good")];
        pull(&c, &dir.0, &w).await.unwrap();
        assert!(!f
            .calls
            .lock()
            .unwrap()
            .iter()
            .any(|(m, p, _)| m == "GET" && p.ends_with("/bundle")));
        // Pull only stores and groups: follow-ups require an explicit status or ask action.
        assert_eq!(
            c.query_row("SELECT COUNT(*) FROM report_notices", [], |r| r
                .get::<_, i64>(0))
                .unwrap(),
            0
        );
        assert!(f
            .calls
            .lock()
            .unwrap()
            .iter()
            .all(|(method, _, _)| method != "POST"));
        assert_eq!(groups(&c, 0, 50).unwrap().len(), 1);
        assert_eq!(groups(&c, 0, 50).unwrap()[0]["count"], 2);
        assert!(groups(&c, 0, 50).unwrap()[0].get("consent").is_none());
        task.abort();
    }
    #[tokio::test]
    async fn summary_needs_no_download_and_deleted_reports_stay_empty() {
        let c = db::open(FsPath::new(":memory:")).unwrap();
        let dir = Folder::new();
        let f = Arc::new(Fake::default());
        let mut summary = record(A, b"abc");
        summary["consent"]["choice"] = json!("summary");
        summary.as_object_mut().unwrap().remove("bundle_size");
        summary.as_object_mut().unwrap().remove("bundle_sha256");
        summary["stored_size"] = json!(0);
        summary["stored_sha256"] = Value::Null;
        *f.records.lock().unwrap() = vec![summary];
        let (w, task) = server(f.clone()).await;
        pull(&c, &dir.0, &w).await.unwrap();
        assert_eq!(detail(&c, A).unwrap()["pulled"], true);
        let folder = dir.0.join("reports").join(A);
        std::fs::create_dir_all(&folder).unwrap();
        std::fs::write(folder.join(".pull-abandoned"), b"abc").unwrap();
        delete(&c, &dir.0, A).unwrap();
        assert!(!folder.exists());
        pull(&c, &dir.0, &w).await.unwrap();
        assert!(detail(&c, A).unwrap()["signature"].is_null());
        assert!(!f
            .calls
            .lock()
            .unwrap()
            .iter()
            .any(|(m, p, _)| m == "GET" && p.ends_with("/bundle")));
        task.abort();
    }
    #[test]
    fn file_kind_and_consent_are_refused() {
        let mut v = record(A, b"abc");
        v["kind"] = json!("file");
        assert!(serde_json::from_value::<Record>(v).is_err());
        let mut v = record(A, b"abc");
        v["consent"]["choice"] = json!("file");
        assert!(serde_json::from_value::<Record>(v)
            .unwrap()
            .validate()
            .is_err());
    }
    #[test]
    fn hostile_metadata_is_rejected_before_paths_or_storage() {
        for (key, value) in [
            ("report_id", json!("../escape")),
            ("source_app", json!("bad\ntext")),
            ("signature", json!("x".repeat(301))),
            ("dutchman_version", json!("two words")),
            ("source_format", json!("CAD")),
            ("schema", json!(2)),
            ("stored_size", json!(BUNDLE_CAP + 1)),
        ] {
            let mut v = record(A, b"abc");
            v[key] = value;
            assert!(
                serde_json::from_value::<Record>(v)
                    .unwrap()
                    .validate()
                    .is_err(),
                "{key}"
            );
        }
        let mut v = record(A, b"abc");
        v["claim_hash"] = json!("0".repeat(64));
        assert!(serde_json::from_value::<Record>(v).is_err());
        assert!(bundle_path(FsPath::new("/tmp"), "../escape").is_err());
    }
    fn attached_pair(c: &Connection, report: Option<&str>, hash: &str) -> i64 {
        c.execute("INSERT OR IGNORE INTO volunteers(handle,token,created) VALUES('synthetic','synthetic-token',1)", []).unwrap();
        let vid: i64 = c
            .query_row(
                "SELECT id FROM volunteers WHERE handle='synthetic'",
                [],
                |r| r.get(0),
            )
            .unwrap();
        c.execute("INSERT INTO pairs(volunteer_id,source,program,native_ext,native_sha256,native_size,created,updated,report_id) VALUES(?1,'portal','synthetic','cad',?2,1,1,1,?3)", params![vid,hash,report]).unwrap();
        c.last_insert_rowid()
    }

    #[test]
    fn stop_normalization_removes_file_details() {
        for text in [
            "Failed face 12 in '/tmp/a 1.cad' id abcdef0123456789",
            "Failed face 87 in \"C:\\files\\b 2.cad\" id fedcba9876543210",
            "Failed face 34 in /tmp/c.cad id 123e4567-e89b-12d3-a456-426614174000",
            "Failed face -3.5 in relative/c.cad id 123e4567-e89b-12d3-a456-426614174000",
        ] {
            assert_eq!(normalize_stop(text), "failed face in id");
        }
        assert_ne!(
            normalize_stop("unsupported constraint"),
            normalize_stop("invalid topology")
        );
        assert_eq!(
            normalize_stop("missing `Part A` and \"Body B\""),
            "missing and"
        );
    }

    #[test]
    fn report_stop_functions_are_ready_when_reopening_storage() {
        let dir = Folder::new();
        let path = dir.0.join("portal.sqlite");
        {
            let c = db::open(&path).unwrap();
            let mut value = record(A, b"abc");
            value["signature"] = json!(CONVERTED_WITH_PROBLEM);
            register(&c, &serde_json::from_value(value).unwrap(), None).unwrap();
            let pair = attached_pair(&c, Some(A), "reopen");
            c.execute(
                "UPDATE pairs SET status='pass',checked_at=10 WHERE id=?1",
                [pair],
            )
            .unwrap();
        }
        let c = db::open(&path).unwrap();
        assert_eq!(
            detail(&c, A).unwrap()["signature"],
            "converted-with-problem: no stop found"
        );
        c.execute("UPDATE pairs SET stopped_step='decode',stopped_why='tool_error',status='fail',checked_at=11 WHERE report_id=?1", [A]).unwrap();
        assert_eq!(
            detail(&c, A).unwrap()["signature"],
            "converted-with-problem: decode / tool_error"
        );
    }

    #[test]
    fn checked_report_stops_group_and_backfill_idempotently() {
        let c = db::open(FsPath::new(":memory:")).unwrap();
        let ids = [A, B, C, "3123456789abcdef", "4123456789abcdef"];
        let mut pairs = Vec::new();
        for (i, id) in ids.iter().enumerate() {
            let mut value = record(id, b"abc");
            value["signature"] = json!(if i == 4 {
                "specific failure"
            } else {
                CONVERTED_WITH_PROBLEM
            });
            register(&c, &serde_json::from_value(value).unwrap(), None).unwrap();
            pairs.push(attached_pair(&c, Some(id), &format!("hash{i}")));
        }
        assert_eq!(detail(&c, A).unwrap()["signature"], CONVERTED_WITH_PROBLEM);
        let check = |pair, why: &str| {
            c.execute("UPDATE pairs SET status='fail',checked_at=10,stopped_step='rebuild',stopped_why=?2 WHERE id=?1", params![pair,why]).unwrap();
        };
        check(pairs[0], "face 12 rejected at /tmp/a.cad");
        check(pairs[1], "face 93 rejected at /tmp/b.cad");
        check(pairs[2], "unsupported constraint");
        check(pairs[4], "unsupported constraint");
        assert_eq!(
            detail(&c, A).unwrap()["group"],
            detail(&c, B).unwrap()["group"]
        );
        assert_ne!(
            detail(&c, A).unwrap()["group"],
            detail(&c, C).unwrap()["group"]
        );
        assert_eq!(
            detail(&c, ids[3]).unwrap()["signature"],
            CONVERTED_WITH_PROBLEM
        );
        assert_eq!(detail(&c, ids[4]).unwrap()["signature"], "specific failure");
        // Simulate a stored generic report from before the live triggers existed.
        c.execute_batch("DROP TRIGGER report_stop_pair_update;")
            .unwrap();
        c.execute(
            "UPDATE pairs SET status='pass',checked_at=11 WHERE id=?1",
            [pairs[3]],
        )
        .unwrap();
        migrate(&c).unwrap();
        resign(&c).unwrap();
        assert_eq!(
            detail(&c, ids[3]).unwrap()["signature"],
            "converted-with-problem: no stop found"
        );
        let before = groups(&c, 0, 100).unwrap();
        resign(&c).unwrap();
        assert_eq!(before, groups(&c, 0, 100).unwrap());
        assert_eq!(
            c.query_row(
                "SELECT COUNT(*) FROM report_groups WHERE signature=?1",
                [CONVERTED_WITH_PROBLEM],
                |r| r.get::<_, i64>(0)
            )
            .unwrap(),
            0
        );
        assert_eq!(
            c.query_row("SELECT COUNT(*) FROM report_notices", [], |r| r
                .get::<_, i64>(0))
                .unwrap(),
            0
        );
        // Late intake uses an already checked pair, too.
        let late = "5123456789abcdef";
        let pair = attached_pair(&c, Some(late), "late");
        check(pair, "unsupported constraint");
        let mut value = record(late, b"abc");
        value["signature"] = json!(CONVERTED_WITH_PROBLEM);
        register(&c, &serde_json::from_value(value).unwrap(), None).unwrap();
        assert_eq!(
            detail(&c, late).unwrap()["group"],
            detail(&c, C).unwrap()["group"]
        );
        assert_eq!(
            c.query_row(
                "SELECT COUNT(*) FROM report_groups WHERE signature=?1",
                [CONVERTED_WITH_PROBLEM],
                |r| r.get::<_, i64>(0)
            )
            .unwrap(),
            0
        );
        // A retry still compares the original client signature.
        let mut value = record(A, b"abc");
        value["signature"] = json!(CONVERTED_WITH_PROBLEM);
        register(&c, &serde_json::from_value(value).unwrap(), None).unwrap();
    }

    #[test]
    fn report_pairs_join_in_both_arrival_orders() {
        for report_first in [false, true] {
            let c = db::open(FsPath::new(":memory:")).unwrap();
            let record = serde_json::from_value(record(A, b"abc")).unwrap();
            if report_first {
                register(&c, &record, None).unwrap();
            }
            let pair = attached_pair(&c, Some(A), "first");
            if !report_first {
                assert!(groups(&c, 0, 50).unwrap().is_empty());
                register(&c, &record, None).unwrap();
            }
            let rows = groups(&c, 0, 50).unwrap();
            assert_eq!(rows.len(), 1);
            assert_eq!(rows[0]["pairs"], json!([{"id":pair,"status":"new"}]));
            // Repeating migration leaves exactly one copy of each trigger.
            migrate(&c).unwrap();
            assert_eq!(c.query_row("SELECT COUNT(*) FROM sqlite_master WHERE type='trigger' AND name LIKE 'pairs_report_%'", [], |r| r.get::<_,i64>(0)).unwrap(), 2);
        }
    }

    #[test]
    fn report_pairs_status_advances_only_the_matching_group() {
        let c = db::open(FsPath::new(":memory:")).unwrap();
        for (id, signature) in [(A, "first"), (B, "second")] {
            let mut r = record(id, b"abc");
            r["signature"] = json!(signature);
            register(&c, &serde_json::from_value(r).unwrap(), None).unwrap();
        }
        let before = groups(&c, 0, 50).unwrap()[1]["seq"].as_i64().unwrap();
        let pair = attached_pair(&c, Some(A), "first");
        let inserted = groups(&c, before, 50).unwrap();
        assert_eq!(inserted.len(), 1);
        assert_eq!(inserted[0]["report_id"], A);
        let seq = inserted[0]["seq"].as_i64().unwrap();
        c.execute("UPDATE pairs SET status='pass' WHERE id=?1", [pair])
            .unwrap();
        let changed = groups(&c, seq, 50).unwrap();
        assert_eq!(changed.len(), 1);
        assert_eq!(changed[0]["pairs"], json!([{"id":pair,"status":"pass"}]));
        let seq = changed[0]["seq"].as_i64().unwrap();
        c.execute(
            "UPDATE pairs SET status='pass',note='synthetic' WHERE id=?1",
            [pair],
        )
        .unwrap();
        assert!(groups(&c, seq, 50).unwrap().is_empty());
    }

    #[test]
    fn report_pairs_include_group_members_and_stop_at_twenty() {
        let c = db::open(FsPath::new(":memory:")).unwrap();
        for id in [A, B] {
            register(
                &c,
                &serde_json::from_value(record(id, b"abc")).unwrap(),
                None,
            )
            .unwrap();
        }
        for i in 0..22 {
            attached_pair(&c, Some(if i % 2 == 0 { A } else { B }), &i.to_string());
        }
        attached_pair(&c, Some("12345678901234567"), "unmatched");
        attached_pair(&c, None, "ordinary");
        let rows = groups(&c, 0, 50).unwrap();
        let pairs = rows[0]["pairs"].as_array().unwrap();
        assert_eq!(pairs.len(), 20);
        assert_eq!(pairs[0]["id"], 1);
        assert_eq!(pairs[19]["id"], 20);
    }

    #[test]
    fn confirmation_migration_preserves_existing_groups_and_repeats() {
        let c = Connection::open_in_memory().unwrap();
        c.execute_batch("CREATE TABLE pairs(report_id TEXT, status TEXT);
            CREATE TABLE report_groups(id INTEGER PRIMARY KEY, signature TEXT NOT NULL UNIQUE COLLATE BINARY, seq INTEGER NOT NULL, status TEXT NOT NULL DEFAULT 'new', fixed_in TEXT, delete_after INTEGER);
            INSERT INTO report_groups(signature,seq) VALUES('synthetic signature',7);").unwrap();
        migrate(&c).unwrap();
        migrate(&c).unwrap();
        let state: (bool, Option<i64>, i64) = c
            .query_row(
                "SELECT confirmed,confirmed_at,seq FROM report_groups",
                [],
                |r| Ok((r.get(0)?, r.get(1)?, r.get(2)?)),
            )
            .unwrap();
        assert_eq!(state, (false, None, 7));
    }

    #[tokio::test]
    async fn confirmation_controls_known_groups_and_advances_sequence() {
        let c = db::open(FsPath::new(":memory:")).unwrap();
        let dir = Folder::new();
        for id in [A, B] {
            register(
                &c,
                &serde_json::from_value(record(id, b"abc")).unwrap(),
                None,
            )
            .unwrap();
        }
        let mut other = record(C, b"abc");
        other["signature"] = json!("different signature");
        register(&c, &serde_json::from_value(other).unwrap(), None).unwrap();
        set_status(&c, A, "fixed", Some("0.3.0")).unwrap();
        assert!(known(&c).unwrap().is_empty());
        assert_eq!(groups(&c, 0, 50).unwrap()[0]["confirmed"], false);
        let seq = groups(&c, 0, 50).unwrap().last().unwrap()["seq"]
            .as_i64()
            .unwrap();
        command(&c, &dir.0, &["confirm".into(), B.into()])
            .await
            .unwrap();
        assert_eq!(
            known(&c).unwrap(),
            vec![
                json!({"signature":"unverified <signature>","status":"fixed","fixed_in":"0.3.0","count":2})
            ]
        );
        assert_eq!(detail(&c, A).unwrap()["confirmed"], true);
        let changed = groups(&c, seq, 50).unwrap();
        assert_eq!(changed.len(), 1);
        assert_eq!(changed[0]["confirmed"], true);
        let confirmed_seq = changed[0]["seq"].as_i64().unwrap();
        let confirmed_at: Option<i64> = c
            .query_row(
                "SELECT confirmed_at FROM report_groups WHERE signature='unverified <signature>'",
                [],
                |r| r.get(0),
            )
            .unwrap();
        assert!(confirmed_at.is_some());
        set_confirmed(&c, A, true).unwrap();
        assert!(groups(&c, confirmed_seq, 50).unwrap().is_empty());
        command(&c, &dir.0, &["unconfirm".into(), A.into()])
            .await
            .unwrap();
        assert!(known(&c).unwrap().is_empty());
        let changed = groups(&c, confirmed_seq, 50).unwrap();
        assert_eq!(changed.len(), 1);
        assert_eq!(changed[0]["confirmed"], false);
        let cleared: Option<i64> = c
            .query_row(
                "SELECT confirmed_at FROM report_groups WHERE signature='unverified <signature>'",
                [],
                |r| r.get(0),
            )
            .unwrap();
        assert_eq!(cleared, None);
        assert!(set_confirmed(&c, "missing", true).is_err());
        delete(&c, &dir.0, A).unwrap();
        assert!(set_confirmed(&c, A, true).is_err());
    }

    #[tokio::test]
    async fn admin_confirmation_updates_labels_and_requires_admin() {
        let dir = Folder::new();
        let st = Arc::new(
            crate::app_state(
                db::open(FsPath::new(":memory:")).unwrap(),
                dir.0.clone(),
                "a".repeat(64),
            )
            .unwrap(),
        );
        register(
            &st.conn().unwrap(),
            &serde_json::from_value(record(A, b"abc")).unwrap(),
            None,
        )
        .unwrap();
        let token = st.admin_token.clone();
        let html = |response: Response| async {
            String::from_utf8(
                axum::body::to_bytes(response.into_body(), 65536)
                    .await
                    .unwrap()
                    .to_vec(),
            )
            .unwrap()
        };
        let before = html(
            admin_detail(State(st.clone()), Path((token.clone(), A.into())))
                .await
                .unwrap(),
        )
        .await;
        assert!(before.contains("Signature: unverified"));
        assert!(before.contains(">Confirm</button>"));
        assert!(
            admin_confirm(State(st.clone()), Path(("invalid".into(), A.into())))
                .await
                .is_err()
        );
        admin_confirm(State(st.clone()), Path((token.clone(), A.into())))
            .await
            .unwrap();
        let detail = html(
            admin_detail(State(st.clone()), Path((token.clone(), A.into())))
                .await
                .unwrap(),
        )
        .await;
        assert!(detail.contains("Signature: confirmed by replay"));
        assert!(detail.contains(">Unconfirm</button>"));
        let list = html(
            admin_list(State(st.clone()), Path(token.clone()))
                .await
                .unwrap(),
        )
        .await;
        assert!(list.contains("Signature: confirmed by replay"));
        admin_unconfirm(State(st.clone()), Path((token.clone(), A.into())))
            .await
            .unwrap();
        let list = html(admin_list(State(st), Path(token)).await.unwrap()).await;
        assert!(list.contains("Signature: unverified"));
    }

    #[test]
    fn exact_groups_status_sequences_retention_and_tombstones() {
        let c = db::open(FsPath::new(":memory:")).unwrap();
        let dir = Folder::new();
        for id in [A, B] {
            register(
                &c,
                &serde_json::from_value(record(id, b"abc")).unwrap(),
                None,
            )
            .unwrap();
        }
        let first = groups(&c, 0, 50).unwrap();
        assert_eq!(first.len(), 1);
        assert_eq!(first[0]["count"], 2);
        let seq = first[0]["seq"].as_i64().unwrap();
        assert!(set_status(&c, A, "fixed", None).is_err());
        set_status(&c, A, "fixed", Some("0.3.0")).unwrap();
        assert_eq!(detail(&c, B).unwrap()["status"], "fixed");
        assert_eq!(groups(&c, seq, 50).unwrap().len(), 1);
        let later = groups(&c, seq, 50).unwrap()[0]["seq"].as_i64().unwrap();
        set_status(&c, B, "fixed", Some("0.3.0")).unwrap();
        assert!(groups(&c, later, 50).unwrap().is_empty());
        let file = bundle_path(&dir.0, A).unwrap();
        std::fs::create_dir_all(file.parent().unwrap()).unwrap();
        std::fs::write(&file, b"abc").unwrap();
        sweep(&c, &dir.0, db::now() + 29 * 86400).unwrap();
        assert!(file.exists());
        sweep(&c, &dir.0, db::now() + 31 * 86400).unwrap();
        assert!(!file.exists());
        delete(&c, &dir.0, A).unwrap();
        let d = detail(&c, A).unwrap();
        assert_eq!(d["deleted"], true);
        for k in [
            "signature",
            "source_app",
            "consent",
            "bundle_sha256",
            "group",
        ] {
            assert!(d[k].is_null(), "{k}");
        }
        assert_eq!(groups(&c, later, 50).unwrap()[0]["count"], 1);
        delete(&c, &dir.0, B).unwrap();
        assert_eq!(
            c.query_row("SELECT COUNT(*) FROM report_groups", [], |r| r
                .get::<_, i64>(0))
                .unwrap(),
            0
        );
    }
    #[tokio::test]
    async fn claim_links_before_intake_and_forwards_only_the_code() {
        let dir = Folder::new();
        let st = crate::app_state(
            db::open(FsPath::new(":memory:")).unwrap(),
            dir.0.clone(),
            "a".repeat(64),
        )
        .unwrap();
        let f = Arc::new(Fake::default());
        let (w, task) = server(f.clone()).await;
        let make = || Claim {
            report_id: A.into(),
            code: "ABCDEFGHIJ".into(),
            discord_user_id: "123456789012345678".into(),
        };
        f.fail.store(true, Ordering::SeqCst);
        assert!(claim(&st, &w, make()).await.is_err());
        assert_eq!(
            st.conn()
                .unwrap()
                .query_row("SELECT COUNT(*) FROM report_links", [], |r| r
                    .get::<_, i64>(0))
                .unwrap(),
            0
        );
        f.fail.store(false, Ordering::SeqCst);
        claim(&st, &w, make()).await.unwrap();
        assert!(claim(&st, &w, make()).await.is_err());
        register(
            &st.conn().unwrap(),
            &serde_json::from_value(record(A, b"abc")).unwrap(),
            None,
        )
        .unwrap();
        ask(&st.conn().unwrap(), A, "Describe the shape?").unwrap();
        assert_eq!(notices(&st.conn().unwrap(), 0, 50).unwrap().len(), 1);
        let calls = f.calls.lock().unwrap();
        assert!(calls.iter().all(|(m, p, b)| m == "POST"
            && p.ends_with("/claim")
            && *b == json!({"code":"ABCDEFGHIJ"})));
        task.abort();
    }

    #[tokio::test]
    async fn outbox_retries_only_deletion_status_and_questions_only_notify() {
        let c = db::open(FsPath::new(":memory:")).unwrap();
        let dir = Folder::new();
        let f = Arc::new(Fake::default());
        let (w, task) = server(f.clone()).await;
        register(
            &c,
            &serde_json::from_value(record(A, b"abc")).unwrap(),
            None,
        )
        .unwrap();
        assert!(ask(&c, A, "Describe the shape?").is_err());
        c.execute(
            "UPDATE reports SET discord_user_id='123456789012345678' WHERE id=?1",
            [A],
        )
        .unwrap();
        set_status(&c, A, "triaged", None).unwrap();
        ask(&c, A, "Describe the shape?").unwrap();
        flush(&c, &w).await.unwrap();
        assert!(f.calls.lock().unwrap().is_empty());
        let ns = notices(&c, 0, 50).unwrap();
        assert_eq!(ns.len(), 2);
        assert_eq!(ns[0]["kind"], "status");
        assert_eq!(ns[1]["kind"], "question");
        assert!(notices(&c, ns[1]["seq"].as_i64().unwrap(), 50)
            .unwrap()
            .is_empty());
        delete(&c, &dir.0, A).unwrap();
        f.fail.store(true, Ordering::SeqCst);
        flush(&c, &w).await.unwrap();
        assert_eq!(
            c.query_row("SELECT COUNT(*) FROM report_outbox", [], |r| r
                .get::<_, i64>(0))
                .unwrap(),
            1
        );
        f.fail.store(false, Ordering::SeqCst);
        flush(&c, &w).await.unwrap();
        assert_eq!(
            c.query_row("SELECT COUNT(*) FROM report_outbox", [], |r| r
                .get::<_, i64>(0))
                .unwrap(),
            0
        );
        assert!(f
            .calls
            .lock()
            .unwrap()
            .iter()
            .all(|(m, p, _)| m == "DELETE" && p.ends_with("/all")));
        assert!(notices(&c, 0, 50).unwrap().is_empty());
        task.abort();
    }
    #[test]
    fn fixes_hashes_every_member_of_matching_fixed_groups() {
        let c = db::open(FsPath::new(":memory:")).unwrap();
        for id in [A, B] {
            register(
                &c,
                &serde_json::from_value(record(id, b"abc")).unwrap(),
                None,
            )
            .unwrap();
        }
        let mut other = record(C, b"abc");
        other["signature"] = json!("different signature");
        register(&c, &serde_json::from_value(other).unwrap(), None).unwrap();
        set_status(&c, A, "fixed", Some("0.3.0")).unwrap();
        set_status(&c, C, "fixed", Some("0.4.0")).unwrap();
        assert_eq!(
            fixes(&c, "0.3.0").unwrap(),
            [A, B].map(|id| format!("{:x}", Sha256::digest(id.as_bytes())))
        );
        assert!(fixes(&c, "0.5.0").unwrap().is_empty());
        set_status(&c, B, "triaged", None).unwrap();
        assert!(fixes(&c, "0.3.0").unwrap().is_empty());
    }
}
