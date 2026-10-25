//! Private, single-design submissions shared by the portal and the bot.
use crate::{
    check, db,
    html::{date, esc, page},
    web::{AppError, AppState, MAX_BYTES_PER_VOLUNTEER},
};
use axum::{
    extract::{DefaultBodyLimit, Multipart, Path, Query, State},
    http::{header, HeaderMap, StatusCode},
    response::{Html, IntoResponse, Redirect, Response},
    routing::{get, post},
    Json, Router,
};
use rusqlite::{params, Connection};
use serde::Deserialize;
use serde_json::{json, Value};
use sha2::{Digest, Sha256};
use std::{path::PathBuf, sync::Arc};
use tokio::io::AsyncWriteExt;

#[cfg(test)]
pub type Inspector = fn(PathBuf, PathBuf, String) -> Result<(String, Option<String>), Error>;

pub const MAX_PAIR_BYTES: usize = 100 * 1024 * 1024;
const RULE: &str = "Send one CAD file and, if you have it, one STEP export of the same design.";
type St = State<Arc<AppState>>;
type Upload = Result<Multipart, axum::extract::multipart::MultipartRejection>;
type R = Result<Response, Error>;

pub struct Error(StatusCode, String);
impl IntoResponse for Error {
    fn into_response(self) -> Response {
        (self.0, Json(json!({"error": self.1}))).into_response()
    }
}
impl From<AppError> for Error {
    fn from(e: AppError) -> Self {
        Self(e.0, e.1)
    }
}
impl From<String> for Error {
    fn from(_: String) -> Self {
        Self(
            StatusCode::INTERNAL_SERVER_ERROR,
            "Could not save the submission.".into(),
        )
    }
}
impl From<std::io::Error> for Error {
    fn from(_: std::io::Error) -> Self {
        Self(
            StatusCode::INTERNAL_SERVER_ERROR,
            "Could not store the file.".into(),
        )
    }
}
fn bad(s: &str) -> Error {
    Error(StatusCode::BAD_REQUEST, s.into())
}
fn missing() -> Error {
    Error(StatusCode::NOT_FOUND, "Not found.".into())
}
fn sql(e: rusqlite::Error) -> String {
    e.to_string()
}

pub fn authorized(token: Option<&str>, headers: &HeaderMap) -> bool {
    use subtle::ConstantTimeEq;
    let Some(token) = token.filter(|t| !t.is_empty()) else {
        return false;
    };
    let supplied = headers
        .get(header::AUTHORIZATION)
        .and_then(|h| h.to_str().ok())
        .and_then(|s| s.strip_prefix("Bearer "))
        .unwrap_or("");
    Sha256::digest(token.as_bytes())
        .ct_eq(&Sha256::digest(supplied.as_bytes()))
        .into()
}
pub fn routes() -> Router<Arc<AppState>> {
    Router::new()
        .route("/v/{token}/files", get(portal_page).post(portal_post))
        .route("/api/bot/pairs", post(bot_post))
        .route("/api/bot/pairs/{id}", get(bot_get))
        .route("/api/bot/pairs/{id}/step", post(bot_step))
        .route("/api/check/pairs", get(check_list))
        .route("/api/check/pairs/{id}/{file}", get(check_file))
        .route("/api/check/pairs/{id}/status", post(check_status))
        .route("/admin/{token}/pairs/{id}/{file}", get(admin_file))
        .layer(DefaultBodyLimit::max(2 * MAX_PAIR_BYTES + 16384))
}

// A drop guard also cleans up on malformed multipart, cancellation, and decoder failure.
struct Temporary(PathBuf);
impl Drop for Temporary {
    fn drop(&mut self) {
        let _ = std::fs::remove_dir_all(&self.0);
    }
}
struct File {
    path: PathBuf,
    ext: String,
    hash: String,
    size: i64,
    step_schema: Option<String>,
}
struct Intake {
    temp: Temporary,
    native: File,
    step: Option<File>,
    consent: String,
    note: String,
    discord: Option<String>,
}
fn line(s: &str) -> String {
    s.chars()
        .filter(|c| !c.is_control() && !matches!(c, '\u{2028}' | '\u{2029}'))
        .collect()
}
/// Best-effort FILE_SCHEMA extraction from a bounded STEP header. Skip comments and
/// other quoted strings so descriptions cannot masquerade as schema declarations.
pub(crate) fn step_schema(header: &[u8]) -> Option<String> {
    let header = String::from_utf8_lossy(&header[..header.len().min(65536)]);
    let mut chars = header.chars().peekable();
    let mut tokens = Vec::new();
    while let Some(c) = chars.next() {
        if c.is_whitespace() {
            continue;
        }
        if c == '/' && chars.peek() == Some(&'*') {
            chars.next();
            while let Some(c) = chars.next() {
                if c == '*' && chars.peek() == Some(&'/') {
                    chars.next();
                    break;
                }
            }
            continue;
        }
        let quoted = matches!(c, '\'' | '"');
        let mut token = String::new();
        if quoted {
            loop {
                let c2 = chars.next()?;
                if c2 == c {
                    if chars.peek() != Some(&c) {
                        break;
                    }
                    chars.next();
                }
                token.push(c2);
            }
        } else {
            token.push(c);
            if c.is_ascii_alphabetic() || c == '_' {
                while chars
                    .peek()
                    .is_some_and(|c| c.is_ascii_alphanumeric() || *c == '_')
                {
                    token.push(chars.next()?);
                }
            }
        }
        tokens.push((quoted, token));
        if let [keyword, open, inner, name] =
            tokens.as_slice().get(tokens.len().saturating_sub(4)..)?
        {
            if !keyword.0
                && keyword.1.eq_ignore_ascii_case("FILE_SCHEMA")
                && !open.0
                && open.1 == "("
                && !inner.0
                && inner.1 == "("
                && name.0
            {
                let raw = name.1.trim();
                let upper = raw.to_ascii_uppercase();
                return Some(
                    if upper.contains("AP203") || upper.contains("CONFIG_CONTROL_DESIGN") {
                        "AP203".into()
                    } else if upper.contains("AUTOMOTIVE_DESIGN") || upper.contains("AP214") {
                        "AP214".into()
                    } else if upper.contains("AP242") {
                        "AP242".into()
                    } else {
                        raw.chars().take(60).collect()
                    },
                );
            }
        }
    }
    None
}

fn native_ext(ext: &str) -> bool {
    matches!(
        ext,
        "ipt"
            | "iam"
            | "f3d"
            | "f3z"
            | "sldprt"
            | "sldasm"
            | "prt"
            | "asm"
            | "catpart"
            | "catproduct"
            | "fcstd"
            | "3dm"
    )
}
struct UploadParts {
    temp: Temporary,
    files: std::collections::HashMap<String, File>,
    fields: std::collections::HashMap<String, String>,
}
async fn read_parts(
    st: &AppState,
    mut mp: Multipart,
    bot: bool,
    step_only: bool,
    cap: usize,
) -> Result<UploadParts, Error> {
    let root = st.data_dir.join("pairs");
    tokio::fs::create_dir_all(&root).await?;
    let temp = Temporary(root.join(format!(".incoming-{:032x}", rand::random::<u128>())));
    tokio::fs::create_dir(&temp.0).await?;
    let mut files = std::collections::HashMap::new();
    let mut seen_files = std::collections::HashSet::new();
    let mut fields = std::collections::HashMap::new();
    while let Some(mut f) = mp
        .next_field()
        .await
        .map_err(|e| Error(e.status(), "Could not read the upload.".into()))?
    {
        let name = f.name().unwrap_or("").to_string();
        if let Some(filename) = f.file_name() {
            if (step_only && name != "step")
                || !matches!(name.as_str(), "native" | "step")
                || !seen_files.insert(name.clone())
                || filename.contains(['/', '\\'])
            {
                return Err(bad(RULE));
            }
            // Browsers send an empty optional file input.
            if !step_only && filename.is_empty() && name == "step" {
                continue;
            }
            let ext = filename
                .rsplit_once('.')
                .map(|(_, e)| e.to_ascii_lowercase())
                .unwrap_or_default();
            if (name == "native" && !native_ext(&ext))
                || (name == "step" && !matches!(ext.as_str(), "step" | "stp"))
            {
                return Err(bad(RULE));
            }
            let path = temp.0.join(format!("{name}.{ext}"));
            let mut out = tokio::fs::OpenOptions::new()
                .create_new(true)
                .write(true)
                .mode(0o600)
                .open(&path)
                .await?;
            let mut hash = Sha256::new();
            let mut size = 0usize;
            let mut prefix = Vec::new();
            while let Some(chunk) = f
                .chunk()
                .await
                .map_err(|e| Error(e.status(), "Could not read the upload.".into()))?
            {
                size = size.saturating_add(chunk.len());
                if size > cap {
                    return Err(Error(
                        StatusCode::PAYLOAD_TOO_LARGE,
                        "Each file must be at most 100 MB.".into(),
                    ));
                }
                if name == "step" {
                    prefix.extend_from_slice(&chunk[..chunk.len().min(65536 - prefix.len())]);
                }
                hash.update(&chunk);
                out.write_all(&chunk).await?;
            }
            out.flush().await?;
            if size == 0 {
                return Err(bad("The CAD file is empty."));
            }
            files.insert(
                name,
                File {
                    path,
                    ext,
                    hash: format!("{:x}", hash.finalize()),
                    size: size as i64,
                    step_schema: step_schema(&prefix),
                },
            );
        } else {
            if (step_only && name != "discord_user_id")
                || !matches!(name.as_str(), "consent" | "note" | "discord_user_id")
                || (name == "discord_user_id" && !bot)
                || fields.contains_key(&name)
            {
                return Err(bad(RULE));
            }
            let mut bytes = Vec::new();
            while let Some(chunk) = f.chunk().await.map_err(|_| bad(RULE))? {
                if bytes.len() + chunk.len() > 2048 {
                    return Err(bad("The text field is too long."));
                }
                bytes.extend_from_slice(&chunk);
            }
            let text = String::from_utf8(bytes).map_err(|_| bad("Use plain text for the note."))?;
            fields.insert(name, text);
        }
    }
    Ok(UploadParts {
        temp,
        files,
        fields,
    })
}
fn discord_id(discord: Option<&str>) -> Result<(), Error> {
    if !discord
        .is_some_and(|s| (17..=20).contains(&s.len()) && s.bytes().all(|b| b.is_ascii_digit()))
    {
        return Err(bad("Invalid Discord user id."));
    }
    Ok(())
}
async fn read(st: &AppState, mp: Multipart, bot: bool, cap: usize) -> Result<Intake, Error> {
    let UploadParts {
        temp,
        mut files,
        mut fields,
    } = read_parts(st, mp, bot, false, cap).await?;
    let native = files.remove("native").ok_or_else(|| bad(RULE))?;
    let consent = fields.remove("consent").unwrap_or_else(|| "private".into());
    if !matches!(consent.as_str(), "private" | "cc0") {
        return Err(bad("Choose private or CC0 consent."));
    }
    let note = line(&fields.remove("note").unwrap_or_default());
    if note.chars().count() > 200 {
        return Err(bad("The note must be at most 200 characters."));
    }
    let discord = fields.remove("discord_user_id");
    if bot {
        discord_id(discord.as_deref())?;
    }
    Ok(Intake {
        temp,
        native,
        step: files.remove("step"),
        consent,
        note,
        discord,
    })
}

fn reported(v: &Value, ext: &str) -> Result<(String, Option<String>), Error> {
    let summary = v.get("summary").unwrap_or(v);
    let primary = summary.pointer("/identity/dialects/primary");
    let format = primary
        .and_then(|p| p.get("dialect"))
        .and_then(Value::as_str)
        .and_then(|d| d.split_once(':').map(|(f, _)| f))
        .or_else(|| {
            summary
                .pointer("/identity/format")
                .or_else(|| summary.get("format"))
                .and_then(Value::as_str)
        })
        .unwrap_or("");
    let valid = match ext {
        "ipt" | "iam" => format == "inventor",
        "f3d" | "f3z" => format == "f3d",
        "sldprt" => format == "sldprt",
        "prt" => matches!(format, "creo" | "nx"),
        "catpart" => format == "catia",
        "fcstd" => format == "fcstd",
        "3dm" => format == "rhino",
        "step" | "stp" => format == "step",
        _ => false,
    };
    if !valid {
        return Err(bad(
            "The detected format does not match the file extension.",
        ));
    }
    let program = match format {
        "inventor" => "Inventor",
        "f3d" => "Fusion",
        "sldprt" => "SolidWorks",
        "creo" => "Creo",
        "nx" => "NX",
        "catia" => "CATIA",
        "fcstd" => "FreeCAD",
        "rhino" => "Rhino",
        _ => "STEP",
    };
    // cadmpeg 0.6.3 exposes verbatim version declarations on the primary dialect.
    // Prefer the app's declaration; never infer a marketing release from a schema.
    let version = summary
        .get("version")
        .and_then(Value::as_str)
        .or_else(|| {
            let declared = primary?.get("declared")?;
            [
                "program_version",
                "sw_version",
                "ugii_version",
                "last_save_version",
                "legacy_ascii_product_release",
                "version_line",
                "file_version",
                "archive_version",
                "top_level_manifest_version",
                "rse_db_schema",
                "schema_version",
            ]
            .iter()
            .find_map(|key| declared.get(*key).and_then(Value::as_str))
        })
        .map(str::to_string);
    Ok((program.into(), version))
}
pub(crate) fn inspect(
    prog: PathBuf,
    path: PathBuf,
    ext: String,
) -> Result<(String, Option<String>), Error> {
    if matches!(ext.as_str(), "sldasm" | "asm" | "catproduct") {
        use std::io::Read;
        let mut prefix = [0; 1024];
        let n = std::fs::File::open(path)?.read(&mut prefix)?;
        let prefix = &prefix[..n];
        let (valid, program) = match ext.as_str() {
            "sldasm" => (prefix.starts_with(&[0xd0, 0xcf, 0x11, 0xe0]), "SolidWorks"),
            "asm" => (
                prefix.windows(6).any(|w| w == b"#UGC:1" || w == b"#UGC:2"),
                "Creo",
            ),
            _ => (prefix.starts_with(b"V5_CFV2\0"), "CATIA"),
        };
        return if valid {
            Ok((program.into(), None))
        } else {
            Err(bad(
                "The file does not have the expected CAD container signature.",
            ))
        };
    }
    let work = path.parent().ok_or_else(|| bad(RULE))?;
    let (ok, text) = check::run_sandboxed(
        work,
        60,
        &prog,
        &["inspect", "--json", path.to_str().ok_or_else(|| bad(RULE))?],
    );
    if !ok {
        return Err(bad("The CAD format could not be verified."));
    }
    reported(
        &serde_json::from_str(&text).map_err(|_| bad("The CAD format could not be verified."))?,
        &ext,
    )
}

async fn inspect_file(st: &AppState, file: &File) -> Result<(String, Option<String>), Error> {
    #[cfg(test)]
    let inspector = st.pair_inspector.unwrap_or(inspect);
    #[cfg(not(test))]
    let inspector = inspect;
    let prog = st.tools.cadmpeg_inventor.clone();
    let path = file.path.clone();
    let ext = file.ext.clone();
    tokio::task::spawn_blocking(move || inspector(prog, path, ext))
        .await
        .map_err(|_| bad("The CAD format could not be verified."))?
}

fn rows(c: &Connection) -> Result<Vec<Value>, String> {
    let mut q = c.prepare("SELECT id,volunteer_id,discord_user_id,source,program,version,native_ext,native_sha256,native_size,step_sha256,step_size,consent,note,status,reason,created,step_schema FROM pairs ORDER BY id DESC").map_err(sql)?;
    let result = q.query_map([], |r| Ok(json!({"id":r.get::<_,i64>(0)?, "volunteer_id":r.get::<_,Option<i64>>(1)?, "discord_user_id":r.get::<_,Option<String>>(2)?, "source":r.get::<_,String>(3)?, "program":r.get::<_,String>(4)?, "version":r.get::<_,Option<String>>(5)?, "native_ext":r.get::<_,String>(6)?, "native_sha256":r.get::<_,String>(7)?, "native_size":r.get::<_,i64>(8)?, "step_sha256":r.get::<_,Option<String>>(9)?, "step_size":r.get::<_,Option<i64>>(10)?, "consent":r.get::<_,String>(11)?, "note":r.get::<_,String>(12)?, "status":r.get::<_,String>(13)?, "reason":r.get::<_,Option<String>>(14)?, "created":r.get::<_,i64>(15)?, "step_schema":r.get::<_,Option<String>>(16)?}))).map_err(sql)?.collect::<Result<Vec<_>,_>>().map_err(sql);
    result
}
fn row(c: &Connection, id: i64) -> Result<Value, Error> {
    rows(c)?
        .into_iter()
        .find(|p| p["id"] == id)
        .ok_or_else(missing)
}
fn select(p: &Value, keys: &[&str]) -> Value {
    Value::Object(keys.iter().map(|k| ((*k).into(), p[*k].clone())).collect())
}
fn public(p: &Value, post: bool) -> Value {
    let mut v = select(
        p,
        &[
            "id",
            "program",
            "version",
            "consent",
            "status",
            "step_schema",
        ],
    );
    v["has_step"] = json!(!p["step_sha256"].is_null());
    if post {
        v["note_saved"] = json!(!p["note"].as_str().unwrap_or("").is_empty());
    } else {
        v["reason"] = p["reason"].clone();
    }
    v
}
async fn intake(
    st: &Arc<AppState>,
    mp: Multipart,
    volunteer: Option<i64>,
) -> Result<(Value, bool), Error> {
    let input = read(st, mp, volunteer.is_none(), MAX_PAIR_BYTES).await?;
    {
        let c = st.conn()?;
        if let Some(existing) = rows(&c)?.into_iter().find(|p| {
            let own = if let Some(id) = volunteer {
                p["volunteer_id"] == id
            } else {
                p["discord_user_id"].as_str() == input.discord.as_deref()
            };
            own && p["native_sha256"] == input.native.hash
        }) {
            return Ok((existing, false));
        }
    }
    // Keep decoder concurrency bounded, and keep all filesystem cleanup in the owning task.
    let _permit = st
        .checks
        .acquire()
        .await
        .map_err(|_| bad("Try again later."))?;
    let native = &input.native;
    let (program, version) = inspect_file(st, native).await?;
    if let Some(step) = &input.step {
        inspect_file(st, step).await?;
    }
    let mut c = st.conn()?;
    let tx = c
        .transaction_with_behavior(rusqlite::TransactionBehavior::Immediate)
        .map_err(sql)?;
    let own = |p: &&Value| {
        if let Some(id) = volunteer {
            p["volunteer_id"] == id
        } else {
            p["discord_user_id"].as_str() == input.discord.as_deref()
        }
    };
    let all = rows(&tx)?;
    if let Some(p) = all
        .iter()
        .filter(own)
        .find(|p| p["native_sha256"] == native.hash)
    {
        return Ok((p.clone(), false));
    }
    if all
        .iter()
        .filter(own)
        .filter(|p| p["created"].as_i64().unwrap_or(0) > db::now() - 86400)
        .count()
        >= 10
    {
        return Err(Error(
            StatusCode::TOO_MANY_REQUESTS,
            "You can send at most 10 pairs in 24 hours.".into(),
        ));
    }
    let size = native.size + input.step.as_ref().map(|s| s.size).unwrap_or(0);
    if let Some(id) = volunteer {
        if db::bytes_for(&tx, id)? + size > MAX_BYTES_PER_VOLUNTEER {
            return Err(bad("Your stored files would exceed the 2 GB limit."));
        }
    }
    let reason = matches!(native.ext.as_str(), "sldasm" | "asm" | "catproduct")
        .then_some("assembly, format not verified");
    tx.execute("INSERT INTO pairs(volunteer_id,discord_user_id,source,program,version,native_ext,native_sha256,native_size,step_sha256,step_size,consent,note,reason,created,updated,step_schema) VALUES(?1,?2,?3,?4,?5,?6,?7,?8,?9,?10,?11,?12,?13,?14,?14,?15)",params![volunteer,input.discord,if volunteer.is_some(){"portal"}else{"discord"},program,version,native.ext,native.hash,native.size,input.step.as_ref().map(|s| &s.hash),input.step.as_ref().map(|s| s.size),input.consent,input.note,reason,db::now(),input.step.as_ref().and_then(|s| s.step_schema.as_deref())]).map_err(sql)?;
    let id = tx.last_insert_rowid();
    let dest = Temporary(st.data_dir.join("pairs").join(id.to_string()));
    std::fs::create_dir(&dest.0)?;
    std::fs::rename(&native.path, dest.0.join(format!("native.{}", native.ext)))?;
    if let Some(step) = &input.step {
        std::fs::rename(&step.path, dest.0.join("step.step"))?;
    }
    let result = row(&tx, id)?;
    tx.commit().map_err(sql)?;
    // Committed files are retained; the incoming directory is still removed by its guard.
    // Disarm the guard without leaking the path allocation.
    let mut dest = dest;
    dest.0.clear();
    drop(input.temp);
    Ok((result, true))
}
async fn bot_post(State(st): St, mp: Upload) -> R {
    let mp = mp.map_err(|_| bad(RULE))?;
    let (p, new) = intake(&st, mp, None).await?;
    Ok((
        if new {
            StatusCode::CREATED
        } else {
            StatusCode::OK
        },
        [(header::CACHE_CONTROL, "no-store")],
        Json(public(&p, true)),
    )
        .into_response())
}
#[derive(Deserialize)]
struct DiscordQuery {
    discord_user_id: String,
}
async fn bot_get(State(st): St, Path(id): Path<i64>, Query(q): Query<DiscordQuery>) -> R {
    let p = row(&*st.conn()?, id)?;
    if p["discord_user_id"].as_str() != Some(&q.discord_user_id) {
        return Err(missing());
    }
    Ok((
        [(header::CACHE_CONTROL, "no-store")],
        Json(public(&p, false)),
    )
        .into_response())
}
// Check ownership before reporting either conflict, including after inspection.
fn step_target(c: &Connection, id: i64, discord: &str) -> Result<Value, Error> {
    let p = row(c, id)?;
    if p["discord_user_id"].as_str() != Some(discord) {
        return Err(missing());
    }
    if !p["step_sha256"].is_null() {
        return Err(Error(
            StatusCode::CONFLICT,
            "This pair already has a STEP export.".into(),
        ));
    }
    if p["created"].as_i64().unwrap_or(0) < db::now() - 86400 {
        return Err(Error(
            StatusCode::CONFLICT,
            "A STEP export can be added within 24 hours of sending the CAD file. Send the pair again with both files.".into(),
        ));
    }
    Ok(p)
}
async fn bot_step(State(st): St, Path(id): Path<i64>, mp: Upload) -> R {
    let mp = mp.map_err(|_| bad(RULE))?;
    let mut input = read_parts(&st, mp, true, true, MAX_PAIR_BYTES).await?;
    let discord = input.fields.remove("discord_user_id");
    discord_id(discord.as_deref())?;
    let discord = discord.as_deref().ok_or_else(|| bad(RULE))?;
    let step = input.files.remove("step").ok_or_else(|| bad(RULE))?;
    step_target(&*st.conn()?, id, discord)?;
    let _permit = st
        .checks
        .acquire()
        .await
        .map_err(|_| bad("Try again later."))?;
    inspect_file(&st, &step).await?;
    let mut c = st.conn()?;
    let tx = c
        .transaction_with_behavior(rusqlite::TransactionBehavior::Immediate)
        .map_err(sql)?;
    let p = step_target(&tx, id, discord)?;
    if let Some(volunteer) = p["volunteer_id"].as_i64() {
        if db::bytes_for(&tx, volunteer)? + step.size > MAX_BYTES_PER_VOLUNTEER {
            return Err(bad("Your stored files would exceed the 2 GB limit."));
        }
    }
    tx.execute("UPDATE pairs SET step_sha256=?1,step_size=?2,step_schema=?3,status='new',reason=NULL,metrics=NULL,losses=NULL,cadmpeg_rev=NULL,updated=?4 WHERE id=?5", params![step.hash,step.size,step.step_schema,db::now(),id]).map_err(sql)?;
    let result = row(&tx, id)?;
    let dest = st
        .data_dir
        .join("pairs")
        .join(id.to_string())
        .join("step.step");
    std::fs::rename(&step.path, &dest)?;
    if let Err(e) = tx.commit() {
        let _ = std::fs::remove_file(&dest);
        return Err(sql(e).into());
    }
    Ok((
        [(header::CACHE_CONTROL, "no-store")],
        Json(public(&result, false)),
    )
        .into_response())
}
#[derive(Deserialize)]
struct StatusQuery {
    status: Option<String>,
}
async fn check_list(State(st): St, Query(q): Query<StatusQuery>) -> R {
    let status = q.status.as_deref().unwrap_or("new");
    if !matches!(status, "new" | "checked" | "pass" | "partial" | "fail") {
        return Err(bad("Choose a valid status."));
    }
    let pairs: Vec<_> = rows(&*st.conn()?)?
        .iter()
        .filter(|p| p["status"] == status)
        .map(|p| {
            let mut v = select(
                p,
                &[
                    "id",
                    "program",
                    "version",
                    "native_ext",
                    "native_sha256",
                    "native_size",
                    "step_sha256",
                    "step_schema",
                    "created",
                ],
            );
            v["has_step"] = json!(!p["step_sha256"].is_null());
            v
        })
        .collect();
    Ok((
        [(header::CACHE_CONTROL, "no-store")],
        Json(json!({"pairs":pairs})),
    )
        .into_response())
}
async fn download(st: &AppState, id: i64, file: &str) -> R {
    let p = row(&*st.conn()?, id)?;
    let name = match file {
        "native" => format!("native.{}", p["native_ext"].as_str().ok_or_else(missing)?),
        "step" if !p["step_sha256"].is_null() => "step.step".into(),
        _ => return Err(missing()),
    };
    let f = tokio::fs::File::open(st.data_dir.join("pairs").join(id.to_string()).join(&name))
        .await
        .map_err(|_| missing())?;
    let stream = futures_util::stream::try_unfold(f, |mut f| async move {
        use tokio::io::AsyncReadExt;
        let mut buf = vec![0; 65536];
        let n = f.read(&mut buf).await?;
        if n == 0 {
            Ok::<_, std::io::Error>(None)
        } else {
            buf.truncate(n);
            Ok(Some((buf, f)))
        }
    });
    Ok((
        [
            (header::CONTENT_TYPE, "application/octet-stream".to_string()),
            (
                header::CONTENT_DISPOSITION,
                format!("attachment; filename=\"pair-{id}-{name}\""),
            ),
            (header::CACHE_CONTROL, "no-store".into()),
        ],
        axum::body::Body::from_stream(stream),
    )
        .into_response())
}
async fn check_file(State(st): St, Path((id, file)): Path<(i64, String)>) -> R {
    download(&st, id, &file).await
}
async fn admin_file(State(st): St, Path((token, id, file)): Path<(String, i64, String)>) -> R {
    st.admin(&token)?;
    download(&st, id, &file).await
}
#[derive(Deserialize)]
#[serde(deny_unknown_fields)]
struct Update {
    status: String,
    reason: String,
    cadmpeg_rev: String,
    metrics: serde_json::Map<String, Value>,
    losses: Vec<String>,
}
fn validate(u: &Update) -> Result<(), Error> {
    if !matches!(
        u.status.as_str(),
        "new" | "checked" | "pass" | "partial" | "fail"
    ) || u.reason.chars().count() > 300
        || u.reason
            .chars()
            .any(|c| c.is_control() || matches!(c, '\u{2028}' | '\u{2029}'))
        || u.cadmpeg_rev.is_empty()
        || u.cadmpeg_rev.chars().count() > 200
        || u.cadmpeg_rev.chars().any(char::is_control)
        || u.metrics.len() > 50
        || u.metrics.iter().any(|(k, v)| {
            k.chars().count() > 100 || k.chars().any(char::is_control) || !v.is_number()
        })
        || u.losses.len() > 50
        || u.losses
            .iter()
            .any(|s| s.chars().count() > 200 || s.chars().any(char::is_control))
    {
        return Err(bad("Use a valid status, a one-line reason of at most 300 characters, numeric metrics, and at most 50 short losses."));
    }
    Ok(())
}
async fn check_status(State(st): St, Path(id): Path<i64>, req: axum::extract::Request) -> R {
    let bytes = axum::body::to_bytes(req.into_body(), 32768)
        .await
        .map_err(|_| bad("The status body is too large."))?;
    let u: Update = serde_json::from_slice(&bytes).map_err(|_| bad("Invalid status body."))?;
    validate(&u)?;
    let n = st.conn()?.execute("UPDATE pairs SET status=?1,reason=?2,cadmpeg_rev=?3,metrics=?4,losses=?5,updated=?6 WHERE id=?7",params![u.status,u.reason,u.cadmpeg_rev,Value::Object(u.metrics).to_string(),json!(u.losses).to_string(),db::now(),id]).map_err(sql)?;
    if n == 0 {
        return Err(missing());
    }
    Ok(StatusCode::NO_CONTENT.into_response())
}
async fn portal_post(State(st): St, Path(token): Path<String>, mp: Upload) -> R {
    let v = st.volunteer(&token)?;
    let mp = mp.map_err(|_| bad(RULE))?;
    intake(&st, mp, Some(v.id)).await?;
    Ok(Redirect::to("/me/files").into_response())
}
fn text(p: &Value, key: &str) -> String {
    esc(p[key].as_str().unwrap_or(""))
}
async fn portal_page(State(st): St, Path(token): Path<String>) -> R {
    let v = st.volunteer(&token)?;
    let mut body = format!(
        r#"<h1>Your own files</h1><p>{RULE} No archives, folders, or multiple native files. Each file may be at most 100 MB. You may send 10 pairs in 24 hours.</p><form method="post" enctype="multipart/form-data" action="/me/files"><label>Native CAD file <input type="file" name="native" required></label><label>STEP export (optional) <input type="file" name="step" accept=".step,.stp"></label><p>STEP export: AP242 if your program offers it, otherwise AP214; solid (B-rep), not tessellated or mesh; same units as the design; one file for an assembly.</p><label><input type="radio" name="consent" value="private" checked> Private: only the team sees it</label><label><input type="radio" name="consent" value="cc0"> Public (CC0): may go in the public test collection</label><label>Note <input type="text" name="note" maxlength="200"></label><button>Send files</button></form><table><tr><th>ID</th><th>Program</th><th>Version</th><th>STEP</th><th>Consent</th><th>Status</th><th>Reason</th><th>Date</th></tr>"#
    );
    for p in rows(&*st.conn()?)?
        .iter()
        .filter(|p| p["volunteer_id"] == v.id)
    {
        body.push_str(&format!("<tr><td>{}</td><td>{}</td><td>{}</td><td>{}</td><td>{}</td><td>{}</td><td>{}</td><td>{}</td></tr>",p["id"],text(p,"program"),text(p,"version"),esc(p["step_schema"].as_str().unwrap_or("none")),text(p,"consent"),text(p,"status"),text(p,"reason"),date(p["created"].as_i64().unwrap_or(0))));
    }
    body.push_str("</table>");
    Ok((
        [(header::CACHE_CONTROL, "no-store")],
        Html(page(
            "Your own files",
            "<a href=\"/me\">My progress</a>",
            &body,
        )),
    )
        .into_response())
}
pub fn admin_html(st: &AppState, c: &Connection) -> Result<String, String> {
    let vols = db::volunteers(c)?;
    let mut s="<h2>Pairs</h2><div class=\"tbl\"><table><tr><th>ID</th><th>Source</th><th>Submitter</th><th>Program</th><th>Version</th><th>Consent</th><th>Status</th><th>Reason</th><th>STEP</th><th>Sizes (bytes)</th><th>Note</th><th>Files</th></tr>".to_string();
    for p in rows(c)? {
        let id = p["id"].as_i64().unwrap_or(0);
        let who = vols
            .iter()
            .find(|v| p["volunteer_id"] == v.id)
            .map(|v| esc(&v.handle))
            .unwrap_or_else(|| "Discord".into());
        let base = crate::web::aurl(st, &format!("/pairs/{id}"));
        s.push_str(&format!("<tr><td>{id}</td><td>{}</td><td>{who}</td><td>{}</td><td>{}</td><td>{}</td><td>{}</td><td>{}</td><td>{}</td><td>{} / {}</td><td>{}</td><td><a href=\"{base}/native\">Native</a>{}</td></tr>",text(&p,"source"),text(&p,"program"),text(&p,"version"),text(&p,"consent"),text(&p,"status"),text(&p,"reason"),esc(p["step_schema"].as_str().unwrap_or("none")),p["native_size"],p["step_size"],text(&p,"note"),if p["step_sha256"].is_null(){String::new()}else{format!(" · <a href=\"{base}/step\">STEP</a>")}));
    }
    s.push_str("</table></div>");
    Ok(s)
}

#[cfg(test)]
pub fn fixture_inspect(
    _: PathBuf,
    path: PathBuf,
    ext: String,
) -> Result<(String, Option<String>), Error> {
    reported(
        &serde_json::from_slice(&std::fs::read(path)?).map_err(|_| bad("Invalid fixture."))?,
        &ext,
    )
}
