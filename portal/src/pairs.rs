//! Private, single-design submissions shared by the portal and the bot.
pub(crate) mod bundles;
mod companions;
pub(crate) mod fetches;
mod links;
pub(crate) mod guard;
pub(crate) mod open;
mod owner;
mod send_page;
pub(crate) mod thumbnails;
pub(crate) mod uploader_result;
mod zipsplit;
pub(crate) use owner::gate as owner_gate;
pub(crate) use zipsplit::expand_existing;

use crate::{
    check, db,
    html::{date, esc},
    web::{AppError, AppState, MAX_BYTES_PER_VOLUNTEER},
};
use axum::{
    extract::{DefaultBodyLimit, Multipart, Path, Query, State},
    http::{header, HeaderMap, StatusCode},
    response::{Html, IntoResponse, Redirect, Response},
    routing::{get, post, put},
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

pub const MAX_PAIR_BYTES: usize = 500_000_000;
const RULE: &str =
    "Send one design file in any format and, if you have it, one STEP export of the same design.";
const DRAWING_RULE: &str = "Send a drawing with the part or assembly it shows and a DXF export of each sheet (or one .zip of them); a PDF is optional.";
/// How to export a drawing's sheets, everywhere we ask for them.
pub const DXF_SETTINGS: &str =
    "scale 1:1, millimeters, text kept as text (not exploded), AutoCAD 2000 or 2018 DXF";
const MAX_MODELS: usize = 20;
const MAX_SHEETS: usize = 50;
type St = State<Arc<AppState>>;
type Upload = Result<Multipart, axum::extract::multipart::MultipartRejection>;
type R = Result<Response, Error>;

#[derive(Debug)]
pub struct Error(pub(crate) StatusCode, pub(crate) String);
impl IntoResponse for Error {
    fn into_response(self) -> Response {
        let mut body = json!({"error": self.1});
        if let Some(code) = step_problem_code(&self.1) {
            body["step_problem"] = json!(code);
        }
        (self.0, Json(body)).into_response()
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
/// Why a STEP export can't be accepted, apart from the CAD file's own reasons. The code goes in
/// the JSON as `step_problem`; the text is the sentence a person reads.
pub(crate) const STEP_TOO_LARGE: &str =
    "The STEP export is over the 500 MB limit; send a smaller part's STEP, or the CAD file alone.";
pub(crate) const STEP_TIMEOUT: &str = "The STEP export took too long to check (over 60 seconds).";
pub(crate) const STEP_UNREADABLE: &str = "The STEP export could not be read as a STEP file.";
pub(crate) const STEP_NO_SOLIDS: &str =
    "The STEP export has no solid bodies (it holds only surfaces or a mesh).";
const STEP_PROBLEMS: [(&str, &str); 4] = [
    ("too_large", STEP_TOO_LARGE),
    ("timeout", STEP_TIMEOUT),
    ("unreadable", STEP_UNREADABLE),
    ("no_solids", STEP_NO_SOLIDS),
];
fn step_problem_code(message: &str) -> Option<&'static str> {
    STEP_PROBLEMS
        .iter()
        .find(|(_, text)| *text == message)
        .map(|(code, _)| *code)
}
#[cfg(test)]
pub(crate) fn step_error(message: &str) -> Error {
    bad(message)
}
fn is_step_ext(ext: &str) -> bool {
    matches!(ext, "step" | "stp")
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
pub fn resume_bundles(st: Arc<AppState>) {
    bundles::resume(st.clone());
    fetches::resume(st);
}

#[cfg(test)]
pub(crate) fn test_recover_bundles(st: Arc<AppState>) -> Result<(), Error> {
    bundles::recover(st)
}
#[cfg(test)]
pub(crate) fn test_process_bundle(st: &AppState, id: i64) -> Result<(), Error> {
    bundles::process(st, id)
}

pub fn routes() -> Router<Arc<AppState>> {
    Router::new()
        .route("/v/{token}/files", get(portal_page).post(portal_post))
        .route("/v/{token}/files/{id}/{file}", get(portal_file))
        .route("/api/bot/formats", get(bot_formats))
        .route("/api/bot/pairs", get(bot_list).post(bot_post))
        .route(
            "/api/bot/pairs/latest-note",
            post(bot_latest_note).layer(DefaultBodyLimit::max(MAX_NOTE_BYTES + 16384)),
        )
        .route("/api/bot/pairs/{id}/preview", get(bot_preview))
        .route("/api/check/pairs/{id}/preview", post(check_preview))
        .route("/api/bot/pairs/{id}", get(bot_get))
        .route("/api/bot/pairs/{id}/step", post(bot_step))
        .route("/api/bot/pairs/{id}/files", post(companions::upload))
        .route(
            "/api/bot/pairs/{id}/uploader-result",
            put(uploader_result::put).layer(DefaultBodyLimit::max(uploader_result::MAX_BODY_BYTES)),
        )
        .route("/v/{token}/files/{id}", get(companions::page))
        .route("/api/check/pairs", get(check_list))
        .route("/api/check/pairs/{id}/claim", post(check_claim))
        .route("/api/check/pairs/{id}/{file}", get(check_file))
        .route("/api/check/pairs/{id}/status", post(check_status))
        .route("/admin/{token}/pairs/{id}/{file}", get(admin_file))
        .route_layer(axum::middleware::from_fn(bundles::pace_upload))
        .layer(DefaultBodyLimit::max(MAX_PAIR_BYTES))
        .merge(fetches::routes())
        .merge(bundles::routes())
        .merge(links::routes())
        .merge(open::routes())
        .merge(owner::routes())
}

// A drop guard also cleans up on malformed multipart, cancellation, and decoder failure.
struct Temporary(PathBuf);
impl Drop for Temporary {
    fn drop(&mut self) {
        let _ = std::fs::remove_dir_all(&self.0);
    }
}
pub(crate) struct File {
    pub(crate) name: String,
    pub(crate) path: PathBuf,
    pub(crate) ext: String,
    pub(crate) hash: String,
    pub(crate) size: i64,
    pub(crate) step_schema: Option<String>,
    /// The first bytes, for the signature checks.
    pub(crate) head: Vec<u8>,
}
fn valid_report_id(id: &str) -> bool {
    (1..=64).contains(&id.len())
        && id
            .bytes()
            .all(|b| b.is_ascii_alphanumeric() || b"._-".contains(&b))
}

struct Intake {
    force_private: bool,
    report_id: Option<String>,
    temp: Temporary,
    native: File,
    step: Option<File>,
    companions: Vec<File>,
    /// A drawing's part or assembly files, its sheets (DXF, or one zip), and its optional PDF.
    models: Vec<File>,
    sheets: Vec<File>,
    pdf: Option<File>,
    /// The STEP part was over the file cap and was not kept.
    step_dropped: bool,
    consent: String,
    note: String,
    source_program: Option<String>,
    discord: Option<String>,
    discord_username: Option<String>,
    discord_display_name: Option<String>,
    /// Filed by the bot's operator on the person's behalf (`dutchy-submit`): not that person uploading,
    /// so it is outside their daily pair cap. Only the authenticated bot API can set it.
    operator: bool,
}
fn line(s: &str) -> String {
    s.chars()
        .filter(|c| !c.is_control() && !matches!(c, '\u{2028}' | '\u{2029}'))
        .collect()
}
fn clean_name(name: &str) -> String {
    line(name.rsplit(['/', '\\']).next().unwrap_or(""))
        .chars()
        .take(200)
        .collect()
}
fn preview_path(st: &AppState, id: i64) -> PathBuf {
    st.data_dir
        .join("pairs")
        .join(id.to_string())
        .join("preview.png")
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

/// Supplementary files: accepted and retained as notes, never counted as designs.
/// Unknown extensions and lone PDFs remain designs (CAD programs can export 3D PDF).
const NOT_DESIGNS: &[&str] = &[
    "csv", "tsv", "json", "jsonl", "html", "htm", "xml", "txt", "md", "log", "yaml", "yml", "ini",
    "cfg", "png", "jpg", "jpeg", "gif", "bmp", "webp", "svg", "doc", "docx", "xls", "xlsx", "ppt",
    "pptx", "rtf", "odt", "ods", "url", "lnk", "ds_store",
];
pub(crate) fn not_a_design(ext: &str) -> bool {
    NOT_DESIGNS.contains(&ext.to_ascii_lowercase().as_str())
}

/// Shared SQL filter for design counts and progress. `alias` is an internal table alias.
pub(crate) fn design_sql(alias: &str) -> String {
    let extensions = NOT_DESIGNS
        .iter()
        .map(|ext| format!("'{ext}'"))
        .collect::<Vec<_>>()
        .join(",");
    format!("{alias}.note_of IS NULL AND {alias}.refiled IS NULL AND {alias}.expanded IS NULL AND lower({alias}.native_ext) NOT IN ({extensions})")
}

/// A design submission: not a note on another pair, not a non-design file, and not Fixture
/// Builder output moved into the recipe intake.
fn is_design_pair(p: &Value) -> bool {
    p["note_of"].is_null()
        && p["refiled"].is_null()
        && p["expanded"].is_null()
        && !not_a_design(p["native_ext"].as_str().unwrap_or(""))
}

const NOTE_WINDOW: i64 = 7 * 86400;

fn same_owner(source: &Value, dest: &Value) -> bool {
    if !source["volunteer_id"].is_null() && !dest["volunteer_id"].is_null() {
        source["volunteer_id"] == dest["volunteer_id"]
    } else {
        !source["discord_user_id"].is_null() && source["discord_user_id"] == dest["discord_user_id"]
    }
}

/// Called inside the intake transaction so pending files and notes never enter a checker queue.
fn attach_supplementary(c: &Connection, id: i64) -> Result<(), Error> {
    let source = row(c, id)?;
    let now = source["created"].as_i64().ok_or_else(missing)?;
    let all = rows(c)?;
    let recent = |p: &&Value| {
        same_owner(&source, p)
            && p["created"]
                .as_i64()
                .is_some_and(|t| t >= now - NOTE_WINDOW && t <= now)
    };
    if not_a_design(source["native_ext"].as_str().unwrap_or("")) {
        if let Some(target) = all
            .iter()
            .filter(recent)
            .filter(|p| is_design_pair(p))
            .max_by_key(|p| (p["created"].as_i64(), p["id"].as_i64()))
        {
            attach_pair_note(c, id, target["id"].as_i64().ok_or_else(missing)?)?;
        }
    } else if is_design_pair(&source) {
        for pending in all.iter().filter(recent).filter(|p| {
            p["note_of"].is_null() && not_a_design(p["native_ext"].as_str().unwrap_or(""))
        }) {
            attach_pair_note(c, pending["id"].as_i64().ok_or_else(missing)?, id)?;
        }
    }
    Ok(())
}

fn native_ext(ext: &str) -> bool {
    crate::formats::format(ext).is_some()
}
/// A 2D drawing: Inventor (.idw, or .dwg), SolidWorks, Creo, and CATIA. A Fusion drawing comes as
/// a Fusion Archive (.f3z) and counts as one when DXF sheets come with it.
fn drawing_ext(ext: &str) -> bool {
    matches!(ext, "idw" | "dwg" | "slddrw" | "drw" | "catdrawing")
}
/// What a drawing may show: a native part or assembly.
fn model_ext(ext: &str) -> bool {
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
    )
}
/// A DXF sheet: text DXF has a SECTION near the top; binary DXF has its own sentinel.
fn looks_like_dxf(head: &[u8]) -> bool {
    head.starts_with(b"AutoCAD Binary DXF")
        || String::from_utf8_lossy(&head[..head.len().min(1024)]).contains("SECTION")
}
/// A file name safe to store as given (a drawing finds its part by name), else `fallback`.
fn stored_name(name: &str, fallback: String) -> String {
    if name.is_empty() || name.starts_with('.') || name.contains(['/', '\\', ':']) {
        fallback
    } else {
        name.to_string()
    }
}
/// The lower-case extension, with Creo's numbered saves (`p01a.prt.3`) read as `prt`.
pub(crate) fn extension(filename: &str) -> String {
    let lower = filename.to_ascii_lowercase();
    let mut parts = lower.rsplit('.');
    let last = parts.next().unwrap_or_default();
    match parts.next() {
        Some(base @ ("prt" | "asm" | "drw"))
            if !last.is_empty() && last.bytes().all(|c| c.is_ascii_digit()) =>
        {
            base.into()
        }
        Some(_) => last.into(),
        None => String::new(),
    }
}
struct UploadParts {
    temp: Temporary,
    files: std::collections::HashMap<String, File>,
    /// Repeatable file fields ("model", "dxf"), in the order sent.
    many: Vec<(String, File)>,
    fields: std::collections::HashMap<String, String>,
    /// The STEP part was over the file cap and was read through and discarded.
    step_dropped: bool,
}
async fn read_parts(
    st: &AppState,
    mp: Multipart,
    bot: bool,
    step_only: bool,
    cap: usize,
) -> Result<UploadParts, Error> {
    read_parts_budget(st, mp, bot, step_only, cap, None, false).await
}
async fn read_parts_budget(
    st: &AppState,
    mut mp: Multipart,
    bot: bool,
    step_only: bool,
    cap: usize,
    mut budget: Option<&mut links::Budget<'_>>,
    companions_only: bool,
) -> Result<UploadParts, Error> {
    let root = st.data_dir.join("pairs");
    tokio::fs::create_dir_all(&root).await?;
    let temp = Temporary(root.join(format!(".incoming-{:032x}", rand::random::<u128>())));
    tokio::fs::create_dir(&temp.0).await?;
    let mut files = std::collections::HashMap::new();
    let mut many: Vec<(String, File)> = Vec::new();
    let mut seen_files = std::collections::HashSet::new();
    let mut fields = std::collections::HashMap::new();
    let mut step_dropped = false;
    while let Some(mut f) = mp.next_field().await.map_err(|e| {
        Error(
            e.status(),
            "Could not read the upload (500 MB request limit).".into(),
        )
    })? {
        let name = f.name().unwrap_or("").to_string();
        if companions_only && (name != "companion" || f.file_name().is_none()) {
            return Err(bad(
                "Send one or more files in repeated companion fields, with no other fields.",
            ));
        }
        if let Some(filename) = f.file_name() {
            if budget.is_some() && !matches!(name.as_str(), "native" | "step" | "model") {
                return Err(bad(RULE));
            }
            let repeat = matches!(name.as_str(), "model" | "dxf" | "companion");
            if (step_only && name != "step")
                || !matches!(
                    name.as_str(),
                    "native" | "step" | "model" | "dxf" | "pdf" | "companion"
                )
                || (!repeat && !seen_files.insert(name.clone()))
            {
                return Err(bad(RULE));
            }
            // Browsers send an empty optional file input.
            if !step_only && filename.is_empty() && !matches!(name.as_str(), "native" | "companion")
            {
                continue;
            }
            let count = many.iter().filter(|(n, _)| *n == name).count();
            if (name == "model" && count >= MAX_MODELS) || (name == "dxf" && count >= MAX_SHEETS) {
                return Err(bad(DRAWING_RULE));
            }
            if name == "companion" {
                companions::validate_name(filename)?;
                if count >= companions::MAX_FILES {
                    return Err(bad("Send at most 100 companion files per request."));
                }
            }
            let saved_name = clean_name(filename);
            let filename = line(filename.rsplit(['/', '\\']).next().unwrap_or(""));
            let ext = extension(&filename);
            // Defer the .bin exception until all companions have arrived.
            if ext != "bin" && crate::upload_policy::blocked(&filename, &[], &[]) {
                return Err(bad(&crate::upload_policy::message(&saved_name)));
            }
            if (name == "step" && !matches!(ext.as_str(), "step" | "stp"))
                || (name == "model" && !model_ext(&ext) && !matches!(ext.as_str(), "gltf" | "bin"))
                || (name == "dxf" && !matches!(ext.as_str(), "dxf" | "zip"))
                || (name == "pdf" && ext != "pdf")
            {
                return Err(bad(if repeat || name == "pdf" {
                    DRAWING_RULE
                } else {
                    RULE
                }));
            }
            let path = temp.0.join(format!("{name}-{count}.{ext}"));
            let mut out = tokio::fs::OpenOptions::new()
                .create_new(true)
                .write(true)
                .mode(0o600)
                .open(&path)
                .await?;
            let mut hash = Sha256::new();
            let mut size = 0usize;
            let mut prefix = Vec::new();
            let mut charged = 0i64;
            let mut dropped = false;
            while let Some(chunk) = f.chunk().await.map_err(|e| {
                Error(
                    e.status(),
                    "Could not read the upload (500 MB request limit).".into(),
                )
            })? {
                if dropped {
                    continue;
                }
                size = size.saturating_add(chunk.len());
                let file_cap = if name == "companion" {
                    cap.min(crate::web::MAX_CAD_BYTES)
                } else {
                    cap
                };
                if size > file_cap {
                    if name == "companion" {
                        return Err(Error(
                            StatusCode::PAYLOAD_TOO_LARGE,
                            "Companion files must be at most 50 MiB.".into(),
                        ));
                    }
                    // An oversized STEP next to a CAD file is read through and discarded; the
                    // CAD file is still saved. Anywhere else the upload is refused.
                    if name == "step" && !step_only {
                        dropped = true;
                        if let Some(budget) = budget.as_deref_mut() {
                            budget.charge(-charged)?;
                        }
                        continue;
                    }
                    return Err(Error(
                        StatusCode::PAYLOAD_TOO_LARGE,
                        if name == "step" {
                            STEP_TOO_LARGE.into()
                        } else {
                            format!("{} exceeds the 500 MB file limit.", saved_name)
                        },
                    ));
                }
                if let Some(budget) = budget.as_deref_mut() {
                    budget.charge(chunk.len() as i64)?;
                    charged += chunk.len() as i64;
                }
                prefix.extend_from_slice(&chunk[..chunk.len().min(65536 - prefix.len())]);
                hash.update(&chunk);
                out.write_all(&chunk).await?;
            }
            out.flush().await?;
            if dropped {
                drop(out);
                let _ = tokio::fs::remove_file(&path).await;
                step_dropped = true;
                continue;
            }
            if size == 0 {
                return Err(bad(&format!("{} is empty.", saved_name)));
            }
            let file = File {
                name: saved_name,
                path,
                ext,
                hash: format!("{:x}", hash.finalize()),
                size: size as i64,
                step_schema: if name == "step" {
                    step_schema(&prefix)
                } else {
                    None
                },
                head: prefix[..prefix.len().min(1024)].to_vec(),
            };
            if repeat {
                many.push((name, file));
            } else {
                files.insert(name, file);
            }
        } else {
            if (step_only
                && !matches!(
                    name.as_str(),
                    "discord_user_id" | "discord_username" | "discord_display_name"
                ))
                || !matches!(
                    name.as_str(),
                    "consent"
                        | "report_id"
                        | "source_program"
                        | "note"
                        | "discord_user_id"
                        | "discord_username"
                        | "discord_display_name"
                        | "operator"
                )
                || (matches!(
                    name.as_str(),
                    "discord_user_id" | "discord_username" | "discord_display_name" | "operator"
                ) && !bot)
                || fields.contains_key(&name)
            {
                return Err(bad(RULE));
            }
            let mut bytes = Vec::new();
            while let Some(chunk) = f.chunk().await.map_err(|_| bad(RULE))? {
                if name != "report_id" && bytes.len() + chunk.len() > 2048 {
                    return Err(bad("The text field is too long."));
                }
                if name == "report_id" {
                    let keep = (65usize.saturating_sub(bytes.len())).min(chunk.len());
                    bytes.extend_from_slice(&chunk[..keep]);
                } else {
                    bytes.extend_from_slice(&chunk);
                }
            }
            let text = if name == "report_id" {
                String::from_utf8(bytes).unwrap_or_default()
            } else {
                String::from_utf8(bytes).map_err(|_| bad("Use plain text for the note."))?
            };
            fields.insert(name, text);
        }
    }
    let all: Vec<&File> = files.values().chain(many.iter().map(|(_, f)| f)).collect();
    let names: Vec<&str> = all.iter().map(|f| f.name.as_str()).collect();
    for file in &all {
        if crate::upload_policy::blocked(&file.name, &file.head, &names)
            || (file.ext == "bin" && !file.name.to_lowercase().ends_with(".bin"))
        {
            return Err(bad(&crate::upload_policy::message(&file.name)));
        }
    }
    Ok(UploadParts {
        temp,
        files,
        many,
        fields,
        step_dropped,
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
fn identity_field(value: Option<String>) -> Result<Option<String>, Error> {
    value
        .map(|value| {
            let trimmed = value.trim();
            if trimmed.is_empty()
                || trimmed.chars().count() > 100
                || value.chars().any(char::is_control)
            {
                return Err(bad(
                    "Use a Discord name of 1 to 100 characters without control characters.",
                ));
            }
            Ok(trimmed.to_string())
        })
        .transpose()
}

fn save_identity(
    c: &Connection,
    id: i64,
    username: Option<&str>,
    display_name: Option<&str>,
) -> Result<(), Error> {
    c.execute(
        "UPDATE pairs SET discord_username=COALESCE(?1,discord_username),discord_display_name=COALESCE(?2,discord_display_name) WHERE id=?3",
        params![username, display_name, id],
    )
    .map_err(sql)?;
    Ok(())
}

async fn read(st: &AppState, mp: Multipart, bot: bool, cap: usize) -> Result<Intake, Error> {
    read_budget(st, mp, bot, cap, None).await
}
async fn read_budget(
    st: &AppState,
    mp: Multipart,
    bot: bool,
    cap: usize,
    budget: Option<&mut links::Budget<'_>>,
) -> Result<Intake, Error> {
    let private_only = budget
        .as_ref()
        .is_some_and(|b| b.link.report_expires.is_some());
    let UploadParts {
        temp,
        mut files,
        many,
        mut fields,
        step_dropped,
    } = read_parts_budget(st, mp, bot, false, cap, budget, false).await?;
    let native = files.remove("native").ok_or_else(|| bad(RULE))?;
    if let Some(advice) = crate::formats::no_model_advice(&native.ext) {
        return Err(bad(advice));
    }
    let step = files.remove("step");
    let pdf = files.remove("pdf");
    let (companions, many): (Vec<_>, Vec<_>) =
        many.into_iter().partition(|(n, _)| n == "companion");
    let companions = companions.into_iter().map(|(_, f)| f).collect();
    let (models, sheets): (Vec<_>, Vec<_>) = many.into_iter().partition(|(n, _)| n == "model");
    let models: Vec<File> = models.into_iter().map(|(_, f)| f).collect();
    let sheets: Vec<File> = sheets.into_iter().map(|(_, f)| f).collect();
    let drawing = (drawing_ext(&native.ext) && (!models.is_empty() || !sheets.is_empty()))
        || (native.ext == "f3z" && !sheets.is_empty());
    let gltf_set = sheets.is_empty()
        && pdf.is_none()
        && !models.is_empty()
        && std::iter::once(&native)
            .chain(&models)
            .all(|f| matches!(f.ext.as_str(), "gltf" | "bin"));
    if !drawing && !gltf_set && (!models.is_empty() || !sheets.is_empty() || pdf.is_some()) {
        return Err(bad("A part or assembly comes with its STEP export; the DXF, PDF, and part files go with a drawing."));
    }
    if drawing {
        if models.iter().any(|f| !model_ext(&f.ext)) {
            return Err(bad(DRAWING_RULE));
        }
        // A Fusion Archive carries the design the drawing shows; other drawings need it beside them.
        if step.is_some() || sheets.is_empty() || (models.is_empty() && native.ext != "f3z") {
            return Err(bad(DRAWING_RULE));
        }
        if sheets.iter().any(|f| f.ext == "zip") && sheets.len() > 1 {
            return Err(bad(
                "Send the sheets as DXF files or as one .zip, not both.",
            ));
        }
        if sheets.iter().any(|f| {
            if f.ext == "zip" {
                !f.head.starts_with(b"PK\x03\x04")
            } else {
                !looks_like_dxf(&f.head)
            }
        }) {
            return Err(bad("A sheet file is not a DXF export (or a .zip of them)."));
        }
        if pdf.as_ref().is_some_and(|f| !f.head.starts_with(b"%PDF-")) {
            return Err(bad("The PDF is not a PDF file."));
        }
        let mut names = std::collections::HashSet::new();
        if !models
            .iter()
            .chain(sheets.iter())
            .all(|f| names.insert(f.name.to_lowercase()))
        {
            return Err(bad("Two of the files have the same name."));
        }
    }
    let consent = if private_only {
        "private".into()
    } else {
        fields.remove("consent").unwrap_or_else(|| "private".into())
    };
    if !matches!(consent.as_str(), "private" | "cc0") {
        return Err(bad("Choose private or CC0 consent."));
    }
    let note = line(&fields.remove("note").unwrap_or_default());
    if note.chars().count() > 200 {
        return Err(bad("The note must be at most 200 characters."));
    }
    let source_program = fields
        .remove("source_program")
        .map(|s| line(&s).trim().to_string())
        .filter(|s| !s.is_empty());
    if source_program
        .as_ref()
        .is_some_and(|s| s.chars().count() > 120)
    {
        return Err(bad("The source program must be at most 120 characters."));
    }
    let discord = fields.remove("discord_user_id");
    if bot {
        discord_id(discord.as_deref())?;
    }
    let discord_username = identity_field(fields.remove("discord_username"))?;
    let discord_display_name = identity_field(fields.remove("discord_display_name"))?;
    let operator = bot && fields.remove("operator").as_deref() == Some("1");
    Ok(Intake {
        force_private: false,
        operator,
        report_id: fields.remove("report_id").filter(|id| valid_report_id(id)),
        temp,
        native,
        step,
        companions,
        models,
        sheets,
        pdf,
        step_dropped,
        consent,
        note,
        source_program,
        discord,
        discord_username,
        discord_display_name,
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
        "pvz" => format == "pvz",
        "sat" | "sab" | "smt" | "smb" => format == "sat",
        "igs" | "iges" => format == "iges",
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
        "pvz" => "Creo View",
        "sat" => "ACIS",
        "iges" => "IGES",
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
    if drawing_ext(&ext) {
        return drawing_identity(&path, &ext);
    }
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
    let step = is_step_ext(&ext);
    // A STEP's own reasons are told apart from the CAD file's.
    let unverified = |step_reason: &str| {
        bad(if step {
            step_reason
        } else {
            "The CAD format could not be verified."
        })
    };
    // stdout alone and whole: a large STEP's report runs to hundreds of KB.
    let out = check::sandboxed_output(
        work,
        INSPECT_SECONDS,
        &prog,
        &["inspect", "--json", path.to_str().ok_or_else(|| bad(RULE))?],
    )
    .map_err(|_| bad("The CAD format could not be verified."))?;
    if !out.status.success() {
        // `timeout` exits 124, or 137 when it had to kill the process.
        return Err(
            if step && matches!(out.status.code(), Some(124 | 137) | None) {
                bad(STEP_TIMEOUT)
            } else {
                unverified(STEP_UNREADABLE)
            },
        );
    }
    let report = serde_json::from_slice(&out.stdout).map_err(|_| unverified(STEP_UNREADABLE))?;
    let identity =
        reported(&report, &ext).map_err(|e| if step { bad(STEP_UNREADABLE) } else { e })?;
    if step && !step_has_solids(&path)? {
        return Err(bad(STEP_NO_SOLIDS));
    }
    Ok(identity)
}

const INSPECT_SECONDS: u32 = 60;
/// STEP entities that make a closed solid body. A file with none holds only surfaces, curves, or a
/// mesh. Read whole (the upload is capped at 500 MB) in blocks, so the names that straddle two blocks are found.
const SOLID_ENTITIES: [&[u8]; 5] = [
    b"MANIFOLD_SOLID_BREP",
    b"BREP_WITH_VOIDS",
    b"FACETED_BREP",
    b"CSG_SOLID",
    b"ADVANCED_BREP_SHAPE_REPRESENTATION",
];
fn step_has_solids(path: &std::path::Path) -> std::io::Result<bool> {
    use std::io::Read;
    let mut file = std::fs::File::open(path)?;
    let overlap = SOLID_ENTITIES.iter().map(|n| n.len()).max().unwrap_or(0);
    let mut buf = vec![0u8; 1 << 20];
    let mut carry: Vec<u8> = Vec::new();
    loop {
        let n = file.read(&mut buf)?;
        if n == 0 {
            return Ok(false);
        }
        carry.extend_from_slice(&buf[..n]);
        carry.make_ascii_uppercase();
        if SOLID_ENTITIES
            .iter()
            .any(|name| carry.windows(name.len()).any(|w| w == *name))
        {
            return Ok(true);
        }
        let keep = carry.len().min(overlap);
        carry.drain(..carry.len() - keep);
    }
}

/// A drawing's program, from its container signature (nothing reads drawings yet). SolidWorks
/// drawings have more than one container across releases, so they are taken as sent.
fn drawing_identity(path: &std::path::Path, ext: &str) -> Result<(String, Option<String>), Error> {
    use std::io::Read;
    let mut prefix = [0; 64];
    let n = std::fs::File::open(path)?.read(&mut prefix)?;
    let prefix = &prefix[..n];
    let (valid, program) = match ext {
        "idw" => (prefix.starts_with(&[0xd0, 0xcf, 0x11, 0xe0]), "Inventor"),
        "dwg" => (prefix.starts_with(b"AC10"), "DWG"),
        "drw" => (
            prefix.windows(6).any(|w| w == b"#UGC:1" || w == b"#UGC:2"),
            "Creo",
        ),
        "catdrawing" => (prefix.starts_with(b"V5_CFV2\0"), "CATIA"),
        _ => (true, "SolidWorks"),
    };
    if valid {
        Ok((program.into(), None))
    } else {
        Err(bad(
            "The drawing does not have the expected CAD container signature.",
        ))
    }
}
async fn inspect_file(st: &AppState, file: &File) -> Result<(String, Option<String>), Error> {
    if !native_ext(&file.ext) && !drawing_ext(&file.ext) {
        return Ok(("unknown format".into(), None));
    }
    if !crate::formats::has_reader(&file.ext) && !drawing_ext(&file.ext) {
        return Ok((
            crate::formats::format(&file.ext)
                .map_or("unknown format", |f| f.program)
                .into(),
            None,
        ));
    }
    if drawing_ext(&file.ext) {
        return drawing_identity(&file.path, &file.ext);
    }
    #[cfg(test)]
    let inspector = st.pair_inspector.unwrap_or(inspect);
    #[cfg(not(test))]
    let inspector = inspect;
    let prog = st.tools.cadmpeg_inventor.clone();
    let path = file.path.clone();
    let ext = file.ext.clone();
    let step = is_step_ext(&file.ext);
    tokio::task::spawn_blocking(move || inspector(prog, path, ext))
        .await
        .map_err(|_| {
            bad(if step {
                STEP_UNREADABLE
            } else {
                "The CAD format could not be verified."
            })
        })?
}

fn rows(c: &Connection) -> Result<Vec<Value>, String> {
    let mut q = c.prepare("SELECT id,volunteer_id,COALESCE(discord_user_id,(SELECT discord_user_id FROM volunteers WHERE id=pairs.volunteer_id)),CASE WHEN link_id IS NOT NULL THEN 'link' ELSE source END,program,version,native_ext,native_sha256,native_size,step_sha256,step_size,consent,note,status,reason,created,step_schema,native_name,step_name,cadmpeg_rev,metrics,
        strftime('%Y-%m-%dT%H:%M:%SZ',created,'unixepoch') AS created_at,
        strftime('%Y-%m-%dT%H:%M:%SZ',checked_at,'unixepoch') AS checked_at,
        (SELECT handle FROM volunteers WHERE id=pairs.volunteer_id) AS portal_login,
        (SELECT github_username FROM volunteers WHERE id=pairs.volunteer_id OR
            (pairs.source='discord' AND discord_user_id=pairs.discord_user_id) ORDER BY id LIMIT 1) AS github_username,step_conflict,
        (SELECT COUNT(*) FROM pair_files WHERE pair_id=pairs.id AND role='model'),
        (SELECT COUNT(*) FROM pair_files WHERE pair_id=pairs.id AND role='sheet'),
        (SELECT COUNT(*) FROM pair_files WHERE pair_id=pairs.id AND role='pdf'),
        COALESCE(pairs.discord_username,(SELECT username FROM upload_links WHERE id=pairs.link_id),
            (SELECT discord_username FROM volunteers WHERE id=pairs.volunteer_id)),bundle_id,
        COALESCE(pairs.discord_display_name,(SELECT username FROM upload_links WHERE id=pairs.link_id),
            (SELECT handle FROM volunteers WHERE id=pairs.volunteer_id)),
        (pairs.is_test OR COALESCE((SELECT is_test FROM bundles WHERE id=pairs.bundle_id),0))
        ,COALESCE((SELECT SUM(size) FROM pair_files WHERE pair_id=pairs.id),0)
        ,source_program,preview_source,preview_reader,preview_renderer,checked_on,stopped_step,stopped_why,report_id,(SELECT signature_group FROM reports WHERE reports.id=pairs.report_id AND deleted=0),note_of,(SELECT COUNT(*) FROM pair_notes WHERE pair_id=pairs.id),updated,refiled,parent_pair_id,expanded,privacy_hit,privacy_scan FROM pairs ORDER BY id DESC").map_err(sql)?;
    let result = q.query_map([], |r| { let mut v = json!({"id":r.get::<_,i64>(0)?, "volunteer_id":r.get::<_,Option<i64>>(1)?, "discord_user_id":r.get::<_,Option<String>>(2)?, "source":r.get::<_,String>(3)?, "program":r.get::<_,String>(4)?, "version":r.get::<_,Option<String>>(5)?, "native_ext":r.get::<_,String>(6)?, "native_sha256":r.get::<_,String>(7)?, "native_size":r.get::<_,i64>(8)?, "step_sha256":r.get::<_,Option<String>>(9)?, "step_size":r.get::<_,Option<i64>>(10)?, "consent":r.get::<_,String>(11)?, "note":r.get::<_,String>(12)?, "status":r.get::<_,String>(13)?, "reason":r.get::<_,Option<String>>(14)?, "created":r.get::<_,i64>(15)?, "step_schema":r.get::<_,Option<String>>(16)?,
        "native_name":r.get::<_,Option<String>>(17)?, "step_name":r.get::<_,Option<String>>(18)?,
        "cadmpeg_rev":r.get::<_,Option<String>>(19)?,
        "metrics":r.get::<_,Option<String>>(20)?.and_then(|s| serde_json::from_str::<Value>(&s).ok()),
        "created_at":r.get::<_,Option<String>>(21)?, "checked_at":r.get::<_,Option<String>>(22)?,
        "portal_login":r.get::<_,Option<String>>(23)?, "github_username":r.get::<_,Option<String>>(24)?, "step_conflict":r.get::<_,Option<String>>(25)?,
        "models":r.get::<_,i64>(26)?, "sheets":r.get::<_,i64>(27)?, "has_pdf":r.get::<_,i64>(28)? > 0, "drawing":r.get::<_,i64>(27)? > 0,
        "discord_username":r.get::<_,Option<String>>(29)?, "bundle_id":r.get::<_,Option<i64>>(30)?, "discord_display_name":r.get::<_,Option<String>>(31)?, "is_test":r.get::<_,bool>(32)?, "extra_size":r.get::<_,i64>(33)?, "source_program":r.get::<_,Option<String>>(34)?, "preview_source":r.get::<_,Option<String>>(35)?, "preview_reader":r.get::<_,Option<String>>(36)?, "preview_renderer":r.get::<_,Option<String>>(37)?, "checked_on":r.get::<_,Option<String>>(38)?.and_then(|s| match s.as_str() { "large" => Some("large-file worker"), "public" => Some("public runner"), _ => None })});
        v["note_of"] = json!(r.get::<_,Option<i64>>(43)?);
        v["notes"] = json!(r.get::<_,i64>(44)?);
        v["updated"] = json!(r.get::<_,i64>(45)?);
        v["refiled"] = json!(r.get::<_,Option<String>>(46)?);
        v["parent_pair_id"] = json!(r.get::<_,Option<i64>>(47)?);
        v["expanded"] = json!(r.get::<_,Option<i64>>(48)?);
        v["privacy_hit"] = json!(r.get::<_, i64>(49)? != 0);
        v["privacy_scan"] = json!(r.get::<_, Option<i64>>(50)?);
        v["report_id"] = json!(r.get::<_,Option<String>>(41)?);
        v["report_group"] = json!(r.get::<_,Option<i64>>(42)?);
        // Only a pair a tool step stopped carries these; older rows and ordinary results do not.
        for (i, key) in [(39, "stopped_step"), (40, "stopped_why")] {
            if let Some(value) = r.get::<_, Option<String>>(i)? {
                v[key] = json!(value);
            }
        }
        Ok(v) }).map_err(sql)?.collect::<Result<Vec<_>,_>>().map_err(sql);
    let mut result = result?;
    for p in &mut result {
        let id = p["id"].as_i64().unwrap_or(0);
        p["companions"] = companions::metadata(c, id).map_err(|e| e.1)?;
    }
    Ok(result)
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
fn public(st: &AppState, p: &Value) -> Value {
    let mut v = select(
        p,
        &[
            "id",
            "program",
            "source_program",
            "report_id",
            "report_group",
            "version",
            "native_name",
            "native_size",
            "step_name",
            "step_size",
            "step_schema",
            "note",
            "notes",
            "note_of",
            "updated",
            "consent",
            "source",
            "status",
            "reason",
            "discord_user_id",
            "discord_username",
            "discord_display_name",
            "is_test",
            "refiled",
            "portal_login",
            "github_username",
            "created_at",
            "checked_at",
            "checked_on",
            "cadmpeg_rev",
            "preview_source",
            "preview_reader",
            "preview_renderer",
            "metrics",
            "drawing",
            "models",
            "sheets",
            "has_pdf",
            "companions",
        ],
    );
    if let Some(kind) = p.get("duplicate") {
        v["duplicate"] = kind.clone();
    }
    for key in [
        "step_problem",
        "step_note",
        "stopped_step",
        "stopped_why",
        "split_into",
    ] {
        if let Some(value) = p.get(key) {
            v[key] = value.clone();
        }
    }
    v["view_url"] = json!(format!(
        "{}/owner/pairs/{}",
        crate::admin_base_url(),
        p["id"]
    ));
    v["has_step"] = json!(!p["step_sha256"].is_null());
    v["preview_ready"] = json!(preview_path(st, p["id"].as_i64().unwrap_or(0)).is_file());
    v
}
// A Discord identity is a fallback only for submissions without a portal owner.
fn volunteer_owns(v: &db::Volunteer, owner: Option<i64>, discord: Option<&str>) -> bool {
    owner == Some(v.id)
        || (owner.is_none()
            && v.discord_user_id
                .as_deref()
                .filter(|id| !id.is_empty())
                .is_some_and(|id| Some(id) == discord))
}
async fn portal_file(State(st): St, Path((token, id, file)): Path<(String, i64, String)>) -> R {
    let v = st.volunteer(&token)?;
    let p = row(&*st.conn()?, id)?;
    if !volunteer_owns(
        &v,
        p["volunteer_id"].as_i64(),
        p["discord_user_id"].as_str(),
    ) {
        return Err(missing());
    }
    download(&st, id, &file).await
}
fn owns(p: &Value, volunteer: Option<i64>, discord: Option<&str>) -> bool {
    if let Some(id) = volunteer {
        p["volunteer_id"] == id
    } else {
        p["discord_user_id"].as_str() == discord
    }
}
fn duplicate(
    st: &AppState,
    tx: rusqlite::Transaction<'_>,
    p: &Value,
    step: Option<&File>,
    prepaid: bool,
) -> Result<Value, Error> {
    let mut result = p.clone();
    let kind = match step {
        None => "plain",
        Some(step) if p["step_sha256"].is_null() => {
            result = attach_step(st, tx, p, step, prepaid)?;
            result["duplicate"] = json!("step_added");
            return Ok(result);
        }
        Some(step) if p["step_sha256"] == step.hash => "same_step",
        Some(step) => {
            tx.execute(
                "UPDATE pairs SET step_conflict=?1 WHERE id=?2",
                params![
                    format!("{} | {} | {}", step.hash, step.name, date(db::now())),
                    p["id"].as_i64()
                ],
            )
            .map_err(sql)?;
            "step_conflict"
        }
    };
    tx.commit().map_err(sql)?;
    result["duplicate"] = json!(kind);
    Ok(result)
}
async fn intake(
    st: &Arc<AppState>,
    mp: Multipart,
    volunteer: Option<i64>,
) -> Result<(Value, bool), Error> {
    let input = read(st, mp, volunteer.is_none(), MAX_PAIR_BYTES).await?;
    save_input(st, input, volunteer, None).await
}
async fn save_input(
    st: &Arc<AppState>,
    input: Intake,
    volunteer: Option<i64>,
    link: Option<&links::Link>,
) -> Result<(Value, bool), Error> {
    save_fetched_input(st, input, volunteer, link, None).await
}
async fn save_fetched_input(
    st: &Arc<AppState>,
    input: Intake,
    volunteer: Option<i64>,
    link: Option<&links::Link>,
    fetch_id: Option<i64>,
) -> Result<(Value, bool), Error> {
    let mut problem = None;
    let (mut result, new) =
        save_checked_input(st, input, volunteer, link, fetch_id, &mut problem).await?;
    // The CAD file is kept when only the STEP fails; the reply says so.
    if let Some((code, text)) = problem {
        result["step_problem"] = json!(code);
        result["step_note"] = json!(format!("Saved without the STEP: {text}"));
    }
    Ok((result, new))
}
/// Pairs a new contributor (no accepted pair yet) may send per rolling 24 hours.
const NEW_CONTRIBUTOR_PAIRS_PER_DAY: usize = 10;
/// Pairs a contributor with at least one accepted pair may send per rolling 24 hours.
const TRUSTED_PAIRS_PER_DAY: usize = 200;
/// A pair counts as accepted once the checker looked at it and did not reject it: `pass`,
/// `partial` (opened, with losses) or the older plain `checked`. `new`, `large`, `public`
/// (still waiting), `fail` and `unknown` never count.
fn is_accepted_status(status: &str) -> bool {
    matches!(status, "pass" | "partial" | "checked")
}
/// The warm 429 text when sending one more pair would pass the daily limit, else `None`.
/// `created` is the creation time of every pair the person has; web and Discord count together.
fn cap_message(created: &[i64], accepted: bool, now: i64) -> Option<String> {
    let limit = if accepted {
        TRUSTED_PAIRS_PER_DAY
    } else {
        NEW_CONTRIBUTOR_PAIRS_PER_DAY
    };
    let mut recent: Vec<i64> = created
        .iter()
        .copied()
        .filter(|t| *t > now - 86400)
        .collect();
    if recent.len() < limit {
        return None;
    }
    recent.sort_unstable();
    // The pair that frees a slot is the oldest of the counted ones.
    let reset = recent[recent.len() - limit] + 86400;
    let seconds = reset - now;
    let hours = ((seconds + 1799) / 3600).max(1);
    let when = format!(
        "{} {:02}:{:02} UTC",
        date(reset),
        reset.rem_euclid(86400) / 3600,
        reset.rem_euclid(3600) / 60
    );
    let hours = if hours == 1 {
        "about 1 hour".to_string()
    } else {
        format!("about {hours} hours")
    };
    Some(format!(
        "Thank you, that's a lot of fixtures today! You've reached today's limit of {limit} pairs; you can send more from {when} (in {hours})."
    ))
}
async fn save_checked_input(
    st: &Arc<AppState>,
    mut input: Intake,
    volunteer: Option<i64>,
    link: Option<&links::Link>,
    fetch_id: Option<i64>,
    problem: &mut Option<(&'static str, String)>,
) -> Result<(Value, bool), Error> {
    let existing = rows(&*st.conn()?)?.into_iter().find(|p| {
        owns(p, volunteer, input.discord.as_deref()) && p["native_sha256"] == input.native.hash
    });
    // Keep decoder concurrency bounded, and inspect a new STEP before attaching it.
    let _permit = st
        .checks
        .acquire()
        .await
        .map_err(|_| bad("Try again later."))?;
    let native = &input.native;
    let identity = if existing.is_none() {
        Some(if drawing_ext(&native.ext) && input.sheets.is_empty() {
            ("unknown format".into(), None)
        } else if !input.sheets.is_empty() {
            inspect_file(st, native).await?
        } else {
            inspect_file(st, native).await.unwrap_or_else(|_| {
                (
                    crate::formats::program_for(&native.ext)
                        .unwrap_or_else(|| "unknown format".into()),
                    None,
                )
            })
        })
    } else {
        None
    };
    // A zip of several designs becomes one pair per design; see `zipsplit`.
    let split = if existing.is_none() && native.ext == "zip" {
        let work = st.clone();
        let path = native.path.clone();
        tokio::task::spawn_blocking(move || zipsplit::plan(&work, &path, bundles::MAX_UNPACKED))
            .await
            .map_err(|_| bad("Try again later."))?
    } else {
        zipsplit::Plan::Whole
    };
    if existing.as_ref().is_none_or(|p| p["step_sha256"].is_null()) {
        if input.step_dropped {
            *problem = Some(("too_large", STEP_TOO_LARGE.into()));
        }
        if let Some(step) = &input.step {
            if let Err(e) = inspect_file(st, step).await {
                let Some(code) = step_problem_code(&e.1) else {
                    return Err(e);
                };
                *problem = Some((code, e.1));
                // Without a STEP the pair is still a CAD file on its own.
                input.step = None;
            }
        }
    }
    // The privacy scan: every file received for this pair (the design, its STEP, drawing sheets and models, the PDF
    // and the companions), inflate-aware and bounded. A hit is accepted but kept private and never released.
    let scan = {
        let mut files: Vec<std::path::PathBuf> = Vec::new();
        if existing.is_none() {
            files.push(input.native.path.clone());
        }
        files.extend(input.step.iter().map(|f| f.path.clone()));
        files.extend(
            input
                .models
                .iter()
                .chain(&input.sheets)
                .chain(&input.pdf)
                .chain(&input.companions)
                .map(|f| f.path.clone()),
        );
        crate::privacy_scan::scan_files_blocking(files, crate::privacy_scan::Limits::INTAKE).await
    };
    let consent: &str = if scan.hold() { "private" } else { &input.consent };
    let mut c = st.conn()?;
    let tx = c
        .transaction_with_behavior(rusqlite::TransactionBehavior::Immediate)
        .map_err(sql)?;
    let own = |p: &&Value| owns(p, volunteer, input.discord.as_deref());
    let all = rows(&tx)?;
    if let Some(p) = all
        .iter()
        .filter(own)
        .find(|p| p["native_sha256"] == native.hash)
    {
        save_identity(
            &tx,
            p["id"].as_i64().ok_or_else(missing)?,
            input.discord_username.as_deref(),
            input.discord_display_name.as_deref(),
        )?;
        if input.force_private {
            tx.execute("UPDATE pairs SET consent='private',status=CASE WHEN status='public' THEN 'new' ELSE status END WHERE id=?1 OR parent_pair_id=?1", [p["id"].as_i64().ok_or_else(missing)?]).map_err(sql)?;
        }
        // A file added to an existing pair that holds a path makes the pair private too.
        if scan.hold() {
            db::set_privacy(
                &tx,
                "pairs",
                p["id"].as_i64().ok_or_else(missing)?,
                true,
                scan.state(),
            )
            .map_err(|e| Error(StatusCode::INTERNAL_SERVER_ERROR, e))?;
        }
        let p = &row(&tx, p["id"].as_i64().ok_or_else(missing)?)?;
        if let Some(link) = link {
            links::receipt(
                &tx,
                link,
                &native.name,
                native.size + input.step.as_ref().map_or(0, |f| f.size),
                "file",
                p["consent"].as_str().unwrap_or("private"),
            )?;
        }
        if let Some(fetch_id) = fetch_id {
            fetches::complete(
                &tx,
                fetch_id,
                Some(p["id"].as_i64().ok_or_else(missing)?),
                None,
            )?;
        }
        let mut kept = companions::store(st, &tx, p, &input.companions)?;
        let p = row(&tx, p["id"].as_i64().ok_or_else(missing)?)?;
        let result = duplicate(st, tx, &p, input.step.as_ref(), link.is_some())?;
        if let Some(guard) = &mut kept {
            guard.0.clear();
        }
        return Ok((result, false));
    }
    let (program, version) = identity.ok_or_else(|| bad("Try again later."))?;
    if link.is_none() && !input.operator {
        // A split zip counts as the designs it holds, not as the pair that keeps the zip.
        let mut created: Vec<i64> = all
            .iter()
            .filter(own)
            .filter(|p| p["expanded"].is_null())
            .filter_map(|p| p["created"].as_i64())
            .collect();
        created.extend(std::iter::repeat_n(
            db::now(),
            split.designs().saturating_sub(1),
        ));
        let accepted = all
            .iter()
            .filter(own)
            .any(|p| p["status"].as_str().is_some_and(is_accepted_status));
        if let Some(message) = cap_message(&created, accepted, db::now()) {
            return Err(Error(StatusCode::TOO_MANY_REQUESTS, message));
        }
    }
    let extras = || {
        input
            .models
            .iter()
            .chain(&input.sheets)
            .chain(&input.pdf)
            .chain(&input.companions)
    };
    let size = native.size
        + input.step.as_ref().map(|s| s.size).unwrap_or(0)
        + extras().map(|f| f.size).sum::<i64>()
        + split.bytes();
    if let Some(id) = volunteer {
        if db::bytes_for(&tx, id)? + size > MAX_BYTES_PER_VOLUNTEER {
            return Err(bad("Your stored files would exceed the 5 GB limit."));
        }
    }
    if volunteer.is_none() && link.is_none() && fetch_id.is_none() {
        let used: i64 = tx
            .query_row(
                "SELECT COALESCE(SUM(bytes_used),0) FROM discord_storage WHERE discord_user_id=?1",
                [input.discord.as_deref()],
                |r| r.get(0),
            )
            .map_err(sql)?;
        if used + size > MAX_BYTES_PER_VOLUNTEER {
            return Err(bad("Your stored files would exceed the 5 GB limit."));
        }
    }
    let reason = if !input.sheets.is_empty() {
        Some("drawing, checked by hand")
    } else {
        matches!(native.ext.as_str(), "sldasm" | "asm" | "catproduct")
            .then_some("assembly, format not verified")
    };
    tx.execute("INSERT INTO pairs(volunteer_id,discord_user_id,source,program,version,native_ext,native_sha256,native_size,step_sha256,step_size,consent,note,reason,created,updated,step_schema,native_name,step_name,report_id) VALUES(?1,?2,?3,?4,?5,?6,?7,?8,?9,?10,?11,?12,?13,?14,?14,?15,?16,?17,?18)",params![volunteer,input.discord,if volunteer.is_some(){"portal"}else{"discord"},program,version,native.ext,native.hash,native.size,input.step.as_ref().map(|s| &s.hash),input.step.as_ref().map(|s| s.size),consent,input.note,reason,db::now(),input.step.as_ref().and_then(|s| s.step_schema.as_deref()),native.name,input.step.as_ref().map(|s| &s.name),link.and_then(|l| l.report_id.as_deref()).or(input.report_id.as_deref())]).map_err(sql)?;
    let id = tx.last_insert_rowid();
    db::set_privacy(&tx, "pairs", id, scan.hold(), scan.state())
        .map_err(|e| Error(StatusCode::INTERNAL_SERVER_ERROR, e))?;
    tx.execute(
        "UPDATE pairs SET source_program=?1 WHERE id=?2",
        params![input.source_program, id],
    )
    .map_err(sql)?;
    save_identity(
        &tx,
        id,
        input.discord_username.as_deref(),
        input.discord_display_name.as_deref(),
    )?;
    if let Some(link) = link {
        tx.execute(
            "UPDATE pairs SET link_id=?1 WHERE id=?2",
            params![link.id, id],
        )
        .map_err(sql)?;
        links::receipt(&tx, link, &native.name, size, "file", consent)?;
    }
    let dest = Temporary(st.data_dir.join("pairs").join(id.to_string()));
    std::fs::create_dir_all(st.data_dir.join("pairs"))?;
    std::fs::create_dir(&dest.0)?;
    std::fs::rename(&native.path, dest.0.join(format!("native.{}", native.ext)))?;
    if let Some(step) = &input.step {
        std::fs::rename(&step.path, dest.0.join("step.step"))?;
    }
    // A drawing's files keep their own names: the drawing finds its part by name.
    for (role, dir, files) in [
        ("model", "models", &input.models),
        ("sheet", "sheets", &input.sheets),
    ] {
        for (seq, f) in files.iter().enumerate() {
            let name = stored_name(&f.name, format!("{role}-{}.{}", seq + 1, f.ext));
            std::fs::create_dir_all(dest.0.join(dir))?;
            std::fs::rename(&f.path, dest.0.join(dir).join(&name))?;
            add_file(&tx, id, role, seq, &name, f)?;
        }
    }
    if let Some(f) = &input.pdf {
        std::fs::rename(&f.path, dest.0.join("sheet.pdf"))?;
        add_file(&tx, id, "pdf", 0, &f.name, f)?;
    }
    let mut kept = companions::store(st, &tx, &row(&tx, id)?, &input.companions)?;
    let mut children_dirs = Vec::new();
    let children = match &split {
        zipsplit::Plan::Many { .. } => {
            zipsplit::add_children(st, &tx, id, &split, &mut children_dirs)?
        }
        zipsplit::Plan::Unusable(why) => {
            zipsplit::terminal(&tx, id, why)?;
            vec![]
        }
        zipsplit::Plan::Whole => vec![],
    };
    attach_supplementary(&tx, id)?;
    let mut result = row(&tx, id)?;
    if !children.is_empty() {
        result["split_into"] = json!(children.iter().map(|c| c.0).collect::<Vec<_>>());
    }
    if let Some(fetch_id) = fetch_id {
        tx.execute("UPDATE fetches SET owns_pair=1 WHERE id=?1", [fetch_id])
            .map_err(sql)?;
        fetches::complete(&tx, fetch_id, Some(id), None)?;
    }
    tx.commit().map_err(sql)?;
    if let Some(guard) = &mut kept {
        guard.0.clear();
    }
    // Committed files are retained; the incoming directory is still removed by its guard.
    // Disarm the guard without leaking the path allocation.
    let mut dest = dest;
    dest.0.clear();
    drop(input.temp);
    drop(c);
    for guard in &mut children_dirs {
        guard.0.clear();
    }
    thumbnails::schedule(st.data_dir.clone(), id, native.ext.clone());
    for (child, ext) in children {
        thumbnails::schedule(st.data_dir.clone(), child, ext);
    }
    Ok((result, true))
}
fn add_file(
    c: &Connection,
    id: i64,
    role: &str,
    seq: usize,
    name: &str,
    f: &File,
) -> Result<(), Error> {
    c.execute(
        "INSERT INTO pair_files(pair_id,role,seq,name,ext,sha256,size) VALUES(?1,?2,?3,?4,?5,?6,?7)",
        params![id, role, seq as i64, name, f.ext, f.hash, f.size],
    )
    .map_err(sql)?;
    Ok(())
}
/// A drawing's extra files: (role, seq, stored name, size), in order.
fn pair_files(c: &Connection, id: i64) -> Result<Vec<(String, i64, String, i64)>, Error> {
    let mut q = c
        .prepare("SELECT role,seq,name,size FROM pair_files WHERE pair_id=?1 ORDER BY role,seq")
        .map_err(sql)?;
    let out = q
        .query_map([id], |r| Ok((r.get(0)?, r.get(1)?, r.get(2)?, r.get(3)?)))
        .map_err(sql)?
        .collect::<Result<Vec<_>, _>>()
        .map_err(sql)?;
    Ok(out)
}
const MAX_NOTE_BYTES: usize = 10 * 1024 * 1024;

fn latest_note_pair(c: &Connection, user: &str, now: i64) -> Result<Option<i64>, String> {
    use rusqlite::OptionalExtension;
    c.query_row(
        &format!("SELECT id FROM pairs WHERE {} AND created>=?2 AND created<=?3 AND
         (discord_user_id=?1 OR volunteer_id IN (SELECT id FROM volunteers WHERE discord_user_id=?1))
         ORDER BY created DESC,id DESC LIMIT 1", design_sql("pairs")), params![user, now - NOTE_WINDOW, now], |r| r.get(0))
        .optional().map_err(sql)
}

async fn bot_latest_note(State(st): St, mp: Upload) -> R {
    let mut mp = mp.map_err(|_| bad("Send a note or an attachment."))?;
    let mut user = None;
    let mut note = None;
    let mut file = None;
    while let Some(mut field) = mp
        .next_field()
        .await
        .map_err(|_| bad("Could not read the note."))?
    {
        let key = field.name().unwrap_or("").to_string();
        let name = field.file_name().map(str::to_string);
        let cap = if key == "file" { MAX_NOTE_BYTES } else { 2048 };
        let mut bytes = Vec::new();
        while let Some(chunk) = field
            .chunk()
            .await
            .map_err(|_| bad("Could not read the note."))?
        {
            if chunk.len() > cap.saturating_sub(bytes.len()) {
                return Err(Error(
                    StatusCode::PAYLOAD_TOO_LARGE,
                    "Attachments must be at most 10 MiB, and notes at most 500 characters.".into(),
                ));
            }
            bytes.extend_from_slice(&chunk);
        }
        match key.as_str() {
            "discord_user_id" if user.is_none() => {
                user = Some(
                    String::from_utf8(bytes)
                        .map_err(|_| bad("Give a person to attach the note to."))?,
                )
            }
            "note" if note.is_none() => {
                note = Some(
                    String::from_utf8(bytes).map_err(|_| bad("Use plain text for the note."))?,
                )
            }
            "file" if file.is_none() => {
                let name = name
                    .filter(|s| !s.is_empty())
                    .ok_or_else(|| bad("Give the attachment a name."))?;
                if crate::upload_policy::blocked(&name, &bytes[..bytes.len().min(4096)], &[])
                    || crate::upload_policy::blocked(&clean_name(&name), &[], &[])
                {
                    return Err(bad(&crate::upload_policy::message(&name)));
                }
                file = Some((clean_name(&name), bytes));
            }
            _ => return Err(bad("Send each note field once.")),
        }
    }
    let user = user
        .filter(|s| (17..=20).contains(&s.len()) && s.bytes().all(|b| b.is_ascii_digit()))
        .ok_or_else(|| bad("Give a person to attach the note to."))?;
    let note = note.unwrap_or_default();
    if note.chars().count() > 500 || line(&note) != note {
        return Err(bad(
            "The note must be one plain line of at most 500 characters.",
        ));
    }
    if note.trim().is_empty() && file.is_none() {
        return Err(bad("Send a note or an attachment."));
    }
    // A note's attachment is received content as well: scanned, and a hit keeps its pair private for good.
    let scan = match &file {
        Some((_, bytes)) => {
            let _permit = st
                .checks
                .acquire()
                .await
                .map_err(|_| bad("Try again later."))?;
            Some(crate::privacy_scan::scan_bytes_blocking(bytes.clone(), crate::privacy_scan::Limits::INTAKE).await)
        }
        None => None,
    };
    let mut c = st.conn()?;
    let tx = c
        .transaction_with_behavior(rusqlite::TransactionBehavior::Immediate)
        .map_err(sql)?;
    let now = db::now();
    let pair = latest_note_pair(&tx, &user, now)?;
    let pair = pair.ok_or_else(|| {
        Error(
            StatusCode::NOT_FOUND,
            "No submission from the last seven days was found.".into(),
        )
    })?;
    let count: i64 = tx.query_row("SELECT COUNT(*) FROM pair_notes n JOIN pairs p ON p.id=n.pair_id
        WHERE n.created>?2 AND (p.discord_user_id=?1 OR p.volunteer_id IN (SELECT id FROM volunteers WHERE discord_user_id=?1))",
        params![user, now - 86400], |r| r.get(0)).map_err(sql)?;
    if count >= 50 {
        return Err(Error(
            StatusCode::TOO_MANY_REQUESTS,
            "You can add at most 50 notes in 24 hours.".into(),
        ));
    }
    let name = file.as_ref().map(|(name, _)| name.as_str());
    let ext = name.map(|name| {
        name.rsplit_once('.')
            .map_or("", |(_, ext)| ext)
            .to_ascii_lowercase()
    });
    let hash = file
        .as_ref()
        .map(|(_, bytes)| format!("{:x}", Sha256::digest(bytes)));
    tx.execute("INSERT INTO pair_notes(pair_id,note,file_name,ext,sha256,size,created) VALUES(?1,?2,?3,?4,?5,?6,?7)",
        params![pair, note, name, ext, hash, file.as_ref().map(|(_, b)| b.len() as i64), now]).map_err(sql)?;
    let id = tx.last_insert_rowid();
    if let Some(scan) = scan {
        flag_pair(&tx, pair, scan)?;
    }
    tx.execute(
        "UPDATE pairs SET updated=MAX(updated+1,?2) WHERE id=?1",
        params![pair, now],
    )
    .map_err(sql)?;
    let path = st
        .data_dir
        .join("pairs")
        .join(pair.to_string())
        .join("notes")
        .join(id.to_string());
    if let Some((_, bytes)) = file {
        use std::os::unix::fs::{DirBuilderExt, OpenOptionsExt};
        std::fs::DirBuilder::new()
            .recursive(true)
            .mode(0o700)
            .create(path.parent().ok_or_else(missing)?)?;
        let mut out = std::fs::OpenOptions::new()
            .write(true)
            .create_new(true)
            .mode(0o600)
            .open(&path)?;
        let result = (|| -> std::io::Result<()> {
            use std::io::Write;
            out.write_all(&bytes)?;
            out.sync_all()
        })();
        if let Err(e) = result {
            let _ = std::fs::remove_file(&path);
            return Err(e.into());
        }
    }
    if let Err(e) = tx.commit() {
        let _ = std::fs::remove_file(&path);
        return Err(sql(e).into());
    }
    Ok((
        StatusCode::CREATED,
        Json(json!({"pair_id":pair,"note_id":id})),
    )
        .into_response())
}

/// Reclassify a submission without moving or deleting any of its files.
/// A pair that was really Fixture Builder output, as `refile-as-fixtures` needs it.
pub(crate) struct RefileSource {
    pub id: i64,
    pub volunteer_id: Option<i64>,
    pub discord_user_id: Option<String>,
    pub discord_username: Option<String>,
    pub consent: String,
    pub created: i64,
    /// The stored design and the name it was sent as ("P04a.SLDPRT").
    pub native: PathBuf,
    pub native_name: String,
    /// Its STEP export, when one came with it, and the name it was sent as.
    pub step: Option<(PathBuf, String)>,
    pub refiled: Option<String>,
    pub is_test: bool,
}

pub(crate) fn refile_source(
    c: &Connection,
    data: &std::path::Path,
    id: i64,
) -> Result<RefileSource, String> {
    let p = row(c, id).map_err(|_| format!("no pair #{id}"))?;
    let text = |k: &str| p[k].as_str().map(str::to_string);
    let ext = text("native_ext").unwrap_or_default();
    let dir = data.join("pairs").join(id.to_string());
    let native_name = text("native_name").unwrap_or_else(|| format!("native.{ext}"));
    let step = p["step_sha256"].is_string().then(|| {
        let stem = native_name
            .rsplit_once('.')
            .map_or(native_name.as_str(), |x| x.0);
        (dir.join("step.step"), format!("{stem}.step"))
    });
    Ok(RefileSource {
        id,
        volunteer_id: p["volunteer_id"].as_i64(),
        discord_user_id: text("discord_user_id"),
        discord_username: text("discord_username"),
        consent: text("consent").unwrap_or_else(|| "private".into()),
        created: p["created"].as_i64().unwrap_or(0),
        native: dir.join(format!("native.{ext}")),
        native_name,
        step,
        refiled: text("refiled"),
        is_test: p["is_test"] == true,
    })
}

/// Marks a pair as Fixture Builder output moved into the recipe intake: from then on it is no
/// submission (owner queue, checkers, leaderboard, progress), and `what` says what it became.
pub(crate) fn mark_refiled(c: &Connection, id: i64, what: &str) -> Result<(), String> {
    let changed = c
        .execute(
            "UPDATE pairs SET refiled=?2,updated=MAX(updated+1,?3) WHERE id=?1 AND refiled IS NULL",
            params![id, what, db::now()],
        )
        .map_err(sql)?;
    if changed == 1 {
        Ok(())
    } else {
        Err(format!("pair #{id} is missing or already refiled"))
    }
}

pub fn pair_note_of(c: &mut Connection, id: i64, target: i64) -> Result<i64, String> {
    let tx = c
        .transaction_with_behavior(rusqlite::TransactionBehavior::Immediate)
        .map_err(sql)?;
    let note = attach_pair_note(&tx, id, target)?;
    tx.commit().map_err(sql)?;
    Ok(note)
}

fn attach_pair_note(c: &Connection, id: i64, target: i64) -> Result<i64, String> {
    let source = row(c, id).map_err(|e| e.1)?;
    let dest = row(c, target).map_err(|e| e.1)?;
    if id == target
        || !same_owner(&source, &dest)
        || !is_design_pair(&dest)
        || !source["note_of"].is_null()
    {
        return Err(
            "Choose two submissions from the same person; the target must be a design and neither may already be a note.".into(),
        );
    }
    // The submission becomes a note of the target: if it was held by the privacy scan, so is the target.
    let held: Option<(bool, Option<i64>)> = c
        .query_row("SELECT privacy_hit, privacy_scan FROM pairs WHERE id=?1", [id], |r| {
            Ok((r.get::<_, i64>(0)? != 0, r.get(1)?))
        })
        .map_err(sql)?
        .into();
    if let Some((true, scan)) = held {
        db::set_privacy(c, "pairs", target, true, scan.unwrap_or(crate::privacy_scan::SCAN_CAPPED))?;
    }
    let now = db::now();
    c.execute("INSERT INTO pair_notes(pair_id,note,file_name,ext,sha256,size,created,source_pair_id)
        SELECT ?2,note,COALESCE(native_name,'attachment'),native_ext,native_sha256,native_size,?3,id FROM pairs WHERE id=?1",
        params![id,target,now]).map_err(sql)?;
    let note = c.last_insert_rowid();
    c.execute(
        "UPDATE pairs SET note_of=?2,updated=MAX(updated+1,?3) WHERE id=?1",
        params![id, target, now],
    )
    .map_err(sql)?;
    c.execute(
        "UPDATE pairs SET updated=MAX(updated+1,?2) WHERE id=?1",
        params![target, now],
    )
    .map_err(sql)?;
    Ok(note)
}

fn notes_html(c: &Connection, pair: i64, base: &str) -> Result<String, Error> {
    let mut q = c
        .prepare("SELECT id,note,file_name FROM pair_notes WHERE pair_id=?1 ORDER BY id")
        .map_err(sql)?;
    let mut html = String::new();
    for item in q
        .query_map([pair], |r| {
            Ok((
                r.get::<_, i64>(0)?,
                r.get::<_, String>(1)?,
                r.get::<_, Option<String>>(2)?,
            ))
        })
        .map_err(sql)?
    {
        let (id, note, name) = item.map_err(sql)?;
        html.push_str(&format!("<p>{}", esc(&note)));
        if let Some(name) = name {
            html.push_str(&format!(
                " <a href=\"{base}/note-{id}\">Download {}</a>",
                esc(&name)
            ));
        }
        html.push_str("</p>");
    }
    Ok(html)
}

async fn note_download(st: &AppState, pair: i64, note: i64) -> R {
    let (name, ext, source): (String,String,Option<i64>) = st.conn()?.query_row(
        "SELECT file_name,ext,source_pair_id FROM pair_notes WHERE id=?1 AND pair_id=?2 AND file_name IS NOT NULL",
        params![note,pair], |r| Ok((r.get(0)?,r.get(1)?,r.get(2)?))).map_err(|_| missing())?;
    let path = match source {
        Some(id) => st
            .data_dir
            .join("pairs")
            .join(id.to_string())
            .join(format!("native.{ext}")),
        None => st
            .data_dir
            .join("pairs")
            .join(pair.to_string())
            .join("notes")
            .join(note.to_string()),
    };
    let f = tokio::fs::File::open(path).await.map_err(|_| missing())?;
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
    let name: String = name
        .chars()
        .map(|c| {
            if c.is_ascii_alphanumeric() || matches!(c, '.' | '-' | '_') {
                c
            } else {
                '_'
            }
        })
        .collect();
    Ok((
        [
            (header::CONTENT_TYPE, "application/octet-stream".to_string()),
            (
                header::CONTENT_DISPOSITION,
                format!("attachment; filename=\"{name}\""),
            ),
            (header::X_CONTENT_TYPE_OPTIONS, "nosniff".into()),
            (header::CACHE_CONTROL, "no-store".into()),
        ],
        axum::body::Body::from_stream(stream),
    )
        .into_response())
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
        Json(public(&st, &p)),
    )
        .into_response())
}
#[derive(Deserialize)]
struct DiscordQuery {
    discord_user_id: Option<String>,
}
async fn bot_get(State(st): St, Path(id): Path<i64>, Query(q): Query<DiscordQuery>) -> R {
    let p = row(&*st.conn()?, id)?;
    if matches!(p["source"].as_str(), Some("discord" | "link"))
        && q.discord_user_id
            .as_deref()
            .is_some_and(|id| p["discord_user_id"].as_str() != Some(id))
    {
        return Err(missing());
    }
    Ok(([(header::CACHE_CONTROL, "no-store")], Json(public(&st, &p))).into_response())
}
#[derive(Deserialize)]
struct ListQuery {
    after: Option<i64>,
    limit: Option<usize>,
}
async fn bot_formats() -> Response {
    (
        [(header::CACHE_CONTROL, "no-store")],
        Json(json!({"formats": crate::formats::FORMATS})),
    )
        .into_response()
}
async fn bot_list(State(st): St, Query(q): Query<ListQuery>) -> R {
    let pairs: Vec<_> = rows(&*st.conn()?)?
        .iter()
        .rev()
        .filter(|p| p["id"].as_i64().unwrap_or(0) > q.after.unwrap_or(0))
        .take(q.limit.unwrap_or(50).min(100))
        .map(|p| public(&st, p))
        .collect();
    Ok((
        [(header::CACHE_CONTROL, "no-store")],
        Json(json!({"pairs": pairs})),
    )
        .into_response())
}
const MAX_PREVIEW_BYTES: usize = 2 * 1024 * 1024;
#[derive(Deserialize, Default)]
struct PreviewQuery {
    source: Option<String>,
    /// The tools' own version lines, recorded so the card can say how the picture was made.
    reader: Option<String>,
    renderer: Option<String>,
}
fn tool_line(v: &Option<String>) -> Result<Option<&str>, Error> {
    match v.as_deref() {
        None => Ok(None),
        Some(s)
            if (1..=80).contains(&s.len())
                && s.starts_with(|c: char| c.is_ascii_alphabetic())
                && s.chars()
                    .all(|c| c.is_ascii_alphanumeric() || " .+-_()".contains(c)) =>
        {
            Ok(Some(s))
        }
        Some(_) => Err(bad("A tool version is one short plain line.")),
    }
}
async fn check_preview(
    State(st): St,
    Path(id): Path<i64>,
    Query(q): Query<PreviewQuery>,
    req: axum::extract::Request,
) -> R {
    let source = q.source.as_deref().unwrap_or("native");
    if !matches!(source, "native" | "step") {
        return Err(bad("Choose native or step as the preview source."));
    }
    let (reader, renderer) = (tool_line(&q.reader)?, tool_line(&q.renderer)?);
    row(&*st.conn()?, id)?;
    let png_type = req
        .headers()
        .get(header::CONTENT_TYPE)
        .is_some_and(|v| v == "image/png");
    let bytes = axum::body::to_bytes(req.into_body(), MAX_PREVIEW_BYTES)
        .await
        .map_err(|_| {
            Error(
                StatusCode::PAYLOAD_TOO_LARGE,
                "The preview must be at most 2 MB.".into(),
            )
        })?;
    if !png_type
        || bytes.len() < 33
        || !bytes.starts_with(b"\x89PNG\r\n\x1a\n")
        || bytes[8..12] != 13u32.to_be_bytes()
        || &bytes[12..16] != b"IHDR"
        || bytes[16..20] != 1200u32.to_be_bytes()
        || bytes[20..24] != 800u32.to_be_bytes()
    {
        return Err(bad("Use a 1200 by 800 PNG preview."));
    }
    let dest = preview_path(&st, id);
    // The drop guard removes the private staging directory on every exit path.
    let temp = Temporary(
        dest.parent()
            .ok_or_else(missing)?
            .join(format!(".preview-{:032x}", rand::random::<u128>())),
    );
    tokio::fs::create_dir(&temp.0).await?;
    let path = temp.0.join("preview.png");
    let mut out = tokio::fs::OpenOptions::new()
        .create_new(true)
        .write(true)
        .mode(0o600)
        .open(&path)
        .await?;
    out.write_all(&bytes).await?;
    out.flush().await?;
    tokio::fs::rename(&path, &dest).await?;
    st.conn()?
        .execute(
            "UPDATE pairs SET preview_source=?1, preview_reader=?2, preview_renderer=?3 WHERE id=?4",
            params![source, reader, renderer, id],
        )
        .map_err(sql)?;
    Ok(StatusCode::NO_CONTENT.into_response())
}
async fn preview(st: &AppState, id: i64) -> R {
    row(&*st.conn()?, id)?;
    let bytes = tokio::fs::read(preview_path(st, id))
        .await
        .map_err(|_| missing())?;
    Ok((
        [
            (header::CONTENT_TYPE, "image/png"),
            (header::CACHE_CONTROL, "no-store"),
        ],
        bytes,
    )
        .into_response())
}
async fn bot_preview(State(st): St, Path(id): Path<i64>) -> R {
    preview(&st, id).await
}
// Check ownership before reporting either conflict, including after inspection.
fn step_target(c: &Connection, id: i64, discord: &str) -> Result<Value, Error> {
    let p = row(c, id)?;
    if p["discord_user_id"].as_str() != Some(discord) {
        return Err(missing());
    }
    if p["drawing"] == true {
        return Err(Error(
            StatusCode::CONFLICT,
            "A drawing comes with DXF sheets, not a STEP export.".into(),
        ));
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
    let username = identity_field(input.fields.remove("discord_username"))?;
    let display_name = identity_field(input.fields.remove("discord_display_name"))?;
    let step = input.files.remove("step").ok_or_else(|| bad(RULE))?;
    step_target(&*st.conn()?, id, discord)?;
    let _permit = st
        .checks
        .acquire()
        .await
        .map_err(|_| bad("Try again later."))?;
    inspect_file(&st, &step).await?;
    // A STEP added later is received content too: scanned before anything is committed, and a hit (or a scan that
    // could not finish) keeps the whole pair private for good, even if it was sent as CC0.
    let scan = crate::privacy_scan::scan_files_blocking(
        vec![step.path.clone()],
        crate::privacy_scan::Limits::INTAKE,
    )
    .await;
    let mut c = st.conn()?;
    let tx = c
        .transaction_with_behavior(rusqlite::TransactionBehavior::Immediate)
        .map_err(sql)?;
    let p = step_target(&tx, id, discord)?;
    save_identity(&tx, id, username.as_deref(), display_name.as_deref())?;
    flag_pair(&tx, id, scan)?;
    let result = attach_step(&st, tx, &p, &step, false)?;
    Ok((
        [(header::CACHE_CONTROL, "no-store")],
        Json(public(&st, &result)),
    )
        .into_response())
}
/// Keeps a pair private for good when a scan of something added to it held. A clean scan changes nothing: it says
/// nothing about the files the pair already had.
pub(crate) fn flag_pair(c: &Connection, id: i64, scan: crate::privacy_scan::Scan) -> Result<(), Error> {
    if scan.hold() {
        db::set_privacy(c, "pairs", id, true, scan.state())
            .map_err(|e| Error(StatusCode::INTERNAL_SERVER_ERROR, e))?;
    }
    Ok(())
}
fn attach_step(
    st: &AppState,
    tx: rusqlite::Transaction<'_>,
    p: &Value,
    step: &File,
    prepaid: bool,
) -> Result<Value, Error> {
    let id = p["id"].as_i64().ok_or_else(missing)?;
    if let Some(volunteer) = p["volunteer_id"].as_i64() {
        if db::bytes_for(&tx, volunteer)? + step.size > MAX_BYTES_PER_VOLUNTEER {
            return Err(bad("Your stored files would exceed the 5 GB limit."));
        }
    }
    if !prepaid {
        if let Some(discord) = p["discord_user_id"].as_str() {
            let used: i64 = tx.query_row("SELECT COALESCE(SUM(bytes_used),0) FROM discord_storage WHERE discord_user_id=?1",[discord],|r| r.get(0)).map_err(sql)?;
            if used + step.size > MAX_BYTES_PER_VOLUNTEER {
                return Err(bad("Your stored files would exceed the 5 GB limit."));
            }
        }
        let link: Option<i64> = tx
            .query_row("SELECT link_id FROM pairs WHERE id=?1", [id], |r| r.get(0))
            .map_err(sql)?;
        if let Some(link) = link {
            if tx.execute("UPDATE upload_links SET bytes_used=bytes_used+?1 WHERE id=?2 AND bytes_used+?1<=?3",params![step.size,link,MAX_BYTES_PER_VOLUNTEER]).map_err(sql)? != 1 {
                return Err(bad("Your stored files would exceed the 5 GB limit."));
            }
        }
    }
    tx.execute("UPDATE pairs SET step_sha256=?1,step_size=?2,step_schema=?3,status='new',reason=NULL,metrics=NULL,losses=NULL,cadmpeg_rev=NULL,checked_at=NULL,checked_on=NULL,large_claimed_until=NULL,large_claims=NULL,stopped_step=NULL,stopped_why=NULL,preview_source=NULL,preview_reader=NULL,preview_renderer=NULL,updated=?4,step_name=?6 WHERE id=?5", params![step.hash,step.size,step.step_schema,db::now(),id,step.name]).map_err(sql)?;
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
    match std::fs::remove_file(preview_path(st, id)) {
        Ok(()) => {}
        Err(e) if e.kind() == std::io::ErrorKind::NotFound => {}
        Err(e) => return Err(e.into()),
    }
    Ok(result)
}
#[derive(Deserialize)]
struct StatusQuery {
    status: Option<String>,
}
pub(crate) fn large_allowed(st: &AppState, req: &axum::extract::Request) -> bool {
    let path = req.uri().path();
    if path == "/api/check/pairs" {
        return req.method() == axum::http::Method::GET;
    }
    let Some((id, action)) = path
        .strip_prefix("/api/check/pairs/")
        .and_then(|p| p.split_once('/'))
    else {
        return false;
    };
    let Ok(id) = id.parse::<i64>() else {
        return false;
    };
    let allowed = match req.method().as_str() {
        "POST" => matches!(action, "claim" | "status" | "preview"),
        "GET" => matches!(action, "native" | "step"),
        _ => false,
    };
    allowed
        && st
            .conn()
            .ok()
            .and_then(|c| {
                c.query_row(
                    "SELECT (status='large' OR (status='public' AND privacy_scan=1 AND privacy_hit=0)) FROM pairs WHERE id=?1",
                    [id],
                    |r| r.get::<_, bool>(0),
                )
                .ok()
            })
            .unwrap_or(false)
}
/// How long a claim on a large or public pair lasts: three tools at the worker's one-hour limit, plus margin.
const LARGE_LEASE_SECS: i64 = 4 * 3600;
/// Claims that ended without a result before a large pair is marked as failed.
const LARGE_MAX_CLAIMS: i64 = 3;
const LARGE_GAVE_UP: &str =
    "Too big to check for now: the large-file check stopped before it finished, three times.";
const PUBLIC_GAVE_UP: &str =
    "Could not check on the public runner: the check stopped before it finished, three times.";
async fn check_claim(State(st): St, Path(id): Path<i64>, headers: HeaderMap) -> R {
    if !authorized(st.large_check_token.as_deref(), &headers) {
        return Err(missing());
    }
    let c = st.conn()?;
    // A pair whose check never posted a result (the checker itself was stopped) is given up on
    // after a few tries rather than claimed again forever.
    c.execute("UPDATE pairs SET status='fail',reason=CASE status WHEN 'public' THEN ?5 ELSE ?1 END,large_claimed_until=NULL,large_claims=NULL,updated=?2,checked_at=?2,checked_on=CASE status WHEN 'public' THEN 'public' ELSE 'large-file worker' END WHERE id=?3 AND (status='large' OR (status='public' AND privacy_scan=1 AND privacy_hit=0)) AND COALESCE(large_claimed_until,0)<=?2 AND COALESCE(large_claims,0)>=?4", params![LARGE_GAVE_UP,db::now(),id,LARGE_MAX_CLAIMS,PUBLIC_GAVE_UP]).map_err(sql)?;
    let n = c.execute("UPDATE pairs SET large_claimed_until=?1,large_claims=COALESCE(large_claims,0)+1 WHERE id=?2 AND (status='large' OR (status='public' AND privacy_scan=1 AND privacy_hit=0)) AND COALESCE(large_claimed_until,0)<=?3", params![db::now()+LARGE_LEASE_SECS,id,db::now()]).map_err(sql)?;
    if n == 0 {
        return Ok(StatusCode::CONFLICT.into_response());
    }
    Ok(StatusCode::NO_CONTENT.into_response())
}
/// The cadmpeg commit the checker runs, from the note installed beside it
/// (`cadmpeg.VERSION`: "cadmpeg 0.6.7 at 65129d8f12e7 (…)"); `--version` alone names no commit.
pub(crate) fn cadmpeg_build_rev(tool: &std::path::Path) -> Option<String> {
    let note = std::fs::read_to_string(format!("{}.VERSION", tool.display())).ok()?;
    build_rev(&note)
}
fn build_rev(note: &str) -> Option<String> {
    let mut words = note.split_whitespace();
    while let Some(w) = words.next() {
        if w == "at" {
            // "at <rev>;" (the updater's note puts "; sha256 ..." right after it): the commit ends at the punctuation.
            let rev = words.next()?.trim_end_matches([';', ',', '.']);
            return ((7..=40).contains(&rev.len()) && rev.bytes().all(|b| b.is_ascii_hexdigit()))
                .then(|| rev.to_ascii_lowercase());
        }
    }
    None
}
async fn check_list(State(st): St, Query(q): Query<StatusQuery>, headers: HeaderMap) -> R {
    let large = authorized(st.large_check_token.as_deref(), &headers);
    // The worker token covers pairs waiting for the large-file worker and for the public runner.
    if large
        && q.status
            .as_deref()
            .is_some_and(|s| !matches!(s, "large" | "public"))
    {
        return Err(missing());
    }
    let status = q
        .status
        .as_deref()
        .unwrap_or(if large { "large" } else { "new" });
    if !matches!(
        status,
        "new" | "checked" | "pass" | "partial" | "fail" | "unknown" | "large" | "public"
    ) {
        return Err(bad("Choose a valid status."));
    }
    // No `new` pair waits unseen because the list leaves it out; see `zipsplit::mark_unlisted`.
    if status == "new" {
        zipsplit::mark_unlisted(&*st.conn()?, db::now())?;
    }
    let pairs: Vec<_> = rows(&*st.conn()?)?
        .iter()
        // Drawings are checked by hand; the checker compares parts with their STEP.
        .filter(|p| p["status"] == status && p["drawing"] != true && is_design_pair(p))
        // A pair is listed for the public runner only when its privacy scan finished clean: not scanned yet (or held)
        // pairs wait. (`large` is the team's own worker on a private pair, not a release.)
        .filter(|p| status != "public" || (p["privacy_scan"] == 1 && p["privacy_hit"] == false))
        .map(|p| {
            let mut v = select(
                p,
                &[
                    "id",
                    "program",
                    "version",
                    "is_test",
                    "consent",
                    "privacy_hit",
                    "privacy_scan",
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
    let c = st.conn()?;
    Ok((
        [(header::CACHE_CONTROL, "no-store")],
        Json(json!({"pairs":pairs, "versions": {"cadmpeg":db::setting(&c, "checker_cadmpeg")?, "cadmpeg_rev":cadmpeg_build_rev(&st.tools.cadmpeg_inventor), "solidcraft_cli":db::setting(&c, "checker_solidcraft_cli")?}})),
    )
        .into_response())
}
pub(crate) async fn download(st: &AppState, id: i64, file: &str) -> R {
    let p = row(&*st.conn()?, id)?;
    let (path, name) = match file {
        "native" => {
            let n = format!("native.{}", p["native_ext"].as_str().ok_or_else(missing)?);
            (n.clone(), n)
        }
        "step" if !p["step_sha256"].is_null() => ("step.step".into(), "step.step".into()),
        "pdf" if p["has_pdf"] == true => ("sheet.pdf".into(), "sheet.pdf".into()),
        _ if file.starts_with("nc-") || file.starts_with("post-") => {
            companions::download_path(&*st.conn()?, id, file)?
        }
        _ => {
            // "model-1", "sheet-2": a drawing's files, numbered from 1 in the order sent.
            let (role, n) = file.split_once('-').ok_or_else(missing)?;
            let n: i64 = n.parse().map_err(|_| missing())?;
            let dir = match role {
                "model" => "models",
                "sheet" => "sheets",
                _ => return Err(missing()),
            };
            let (_, _, stored, _) = pair_files(&*st.conn()?, id)?
                .into_iter()
                .find(|(r, seq, _, _)| r == role && *seq + 1 == n)
                .ok_or_else(missing)?;
            (format!("{dir}/{stored}"), format!("{file}-{stored}"))
        }
    };
    // The download name goes in a header: plain ASCII only.
    let name: String = name
        .chars()
        .map(|c| {
            if c.is_ascii_alphanumeric() || matches!(c, '.' | '-' | '_') {
                c
            } else {
                '_'
            }
        })
        .collect();
    let f = tokio::fs::File::open(st.data_dir.join("pairs").join(id.to_string()).join(&path))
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
            (header::X_CONTENT_TYPE_OPTIONS, "nosniff".into()),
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
    if file == "preview" {
        return preview(&st, id).await;
    }
    if let Some(note) = file.strip_prefix("note-") {
        return note_download(&st, id, note.parse().map_err(|_| missing())?).await;
    }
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
    reader: Option<String>,
    renderer: Option<String>,
    // Set by the large-file worker or the public runner when a tool step could not finish: which step, and why.
    #[serde(default)]
    stopped_step: Option<String>,
    #[serde(default)]
    stopped_why: Option<String>,
}
const STOPPED_STEPS: [&str; 4] = [
    "cadmpeg check",
    "cadmpeg measure",
    "cadmpeg convert",
    "solidcraft-cli eval",
];
const STOPPED_WHYS: [&str; 4] = ["time_limit", "memory_limit", "tool_error", "output_limit"];
fn validate(u: &Update) -> Result<(), Error> {
    if !matches!(
        u.status.as_str(),
        "new" | "checked" | "pass" | "partial" | "fail" | "unknown" | "large" | "public"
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
        || match (&u.stopped_step, &u.stopped_why) {
            (None, None) => false,
            (Some(step), Some(why)) => {
                !STOPPED_STEPS.contains(&step.as_str()) || !STOPPED_WHYS.contains(&why.as_str())
            }
            _ => true,
        }
    {
        return Err(bad("Use a valid status, a one-line reason of at most 300 characters, numeric metrics, and at most 50 short losses."));
    }
    Ok(())
}
async fn check_status(State(st): St, Path(id): Path<i64>, req: axum::extract::Request) -> R {
    let large = authorized(st.large_check_token.as_deref(), req.headers());
    let bytes = axum::body::to_bytes(req.into_body(), 32768)
        .await
        .map_err(|_| bad("The status body is too large."))?;
    let u: Update = serde_json::from_slice(&bytes).map_err(|_| bad("Invalid status body."))?;
    validate(&u)?;
    let reader = tool_line(&u.reader)?;
    let renderer = tool_line(&u.renderer)?;
    if large && matches!(u.status.as_str(), "large" | "public" | "new" | "checked") {
        return Err(bad("Post a final result."));
    }
    let c = st.conn()?;
    if !large {
        if let Some(reader) = reader {
            db::set_setting(&c, "checker_cadmpeg", reader)?;
        }
        if let Some(renderer) = renderer {
            db::set_setting(&c, "checker_solidcraft_cli", renderer)?;
        }
    }
    let n = c.execute("UPDATE pairs SET status=?1,reason=?2,cadmpeg_rev=?3,metrics=?4,losses=?5,updated=?6,checked_at=CASE WHEN ?1 != 'new' THEN ?6 ELSE checked_at END,checked_on=CASE WHEN ?8 THEN status ELSE NULL END,large_claimed_until=NULL,large_claims=NULL,stopped_step=?9,stopped_why=?10 WHERE id=?7 AND (NOT ?8 OR (status='large' OR (status='public' AND privacy_scan=1 AND privacy_hit=0))) AND NOT (?1='public' AND NOT (privacy_scan=1 AND privacy_hit=0))",params![u.status,u.reason,u.cadmpeg_rev,Value::Object(u.metrics).to_string(),json!(u.losses).to_string(),db::now(),id,large,u.stopped_step,u.stopped_why]).map_err(sql)?;
    if n == 0 {
        return Err(missing());
    }
    Ok(StatusCode::NO_CONTENT.into_response())
}
async fn portal_post(
    State(st): St,
    Path(token): Path<String>,
    headers: HeaderMap,
    mp: Upload,
) -> R {
    let v = st.volunteer(&token)?;
    let mp = mp.map_err(|_| bad(RULE))?;
    let input = read(&st, mp, false, MAX_PAIR_BYTES).await?;
    let (name, size) = send_page::summary(&input);
    let (p, _) = save_input(&st, input, Some(v.id), None).await?;
    if send_page::wants_json(&headers) {
        return Ok(send_page::success(&name, size, p["step_note"].as_str()));
    }
    let dest = p["duplicate"]
        .as_str()
        .map(|kind| format!("/me/files?duplicate={kind}"))
        .unwrap_or_else(|| "/me/files".into());
    Ok(Redirect::to(&dest).into_response())
}
fn text(p: &Value, key: &str) -> String {
    esc(p[key].as_str().unwrap_or(""))
}
#[derive(Deserialize)]
struct PageQuery {
    duplicate: Option<String>,
}
async fn portal_page(State(st): St, Path(token): Path<String>, Query(q): Query<PageQuery>) -> R {
    let v = st.volunteer(&token)?;
    let message = match q.duplicate.as_deref() {
        Some("plain") => Some("This CAD file was already sent. Your existing submission is unchanged."),
        Some("step_added") => Some("This CAD file was already sent. Your STEP export was added, and the pair will be checked again."),
        Some("same_step") => Some("This CAD file and STEP export were already sent. Your existing submission is unchanged."),
        Some("step_conflict") => Some("This CAD file already has a different STEP export. We kept the first export and recorded the conflict for the team."),
        _ => None,
    };
    let received = send_page::received(&*st.conn()?, Some(v.id), None)?;
    let mut companion_html = String::new();
    for p in rows(&*st.conn()?)?.iter().filter(|p| {
        volunteer_owns(
            &v,
            p["volunteer_id"].as_i64(),
            p["discord_user_id"].as_str(),
        )
    }) {
        let id = p["id"].as_i64().ok_or_else(missing)?;
        if let Some(files) = p["companions"].as_array().filter(|f| !f.is_empty()) {
            companion_html.push_str(&format!(
                "<h3><a href=\"/me/files/{id}\">Submission {id}</a> companions</h3><ul>"
            ));
            for f in files {
                companion_html.push_str(&format!(
                    "<li><a href=\"/me/files/{id}/{}\">{}</a> ({}, {} bytes)</li>",
                    text(f, "file"),
                    text(f, "original_name"),
                    text(f, "kind"),
                    f["size"]
                ));
            }
            companion_html.push_str("</ul>");
        }
    }
    Ok((
        [(header::CACHE_CONTROL, "no-store")],
        Html(
            send_page::render(
                "/me/files",
                "/me/files/bundle",
                true,
                &received,
                message,
                "",
            )
            .replace("</main>", &format!("{companion_html}</main>")),
        ),
    )
        .into_response())
}

pub fn admin_html(st: &AppState, c: &Connection) -> Result<String, String> {
    let vols = db::volunteers(c)?;
    let mut s="<h2>Pairs</h2><div class=\"tbl\"><table><tr><th>ID</th><th>Source</th><th>Submitter</th><th>Program</th><th>Version</th><th>Consent</th><th>Status</th><th>Reason</th><th>STEP</th><th>Sizes (bytes)</th><th>Note</th><th>Native name</th><th>STEP name</th><th>STEP conflict</th><th>Files</th></tr>".to_string();
    for p in rows(c)? {
        let id = p["id"].as_i64().unwrap_or(0);
        let who = vols
            .iter()
            .find(|v| p["volunteer_id"] == v.id)
            .map(|v| esc(&v.handle))
            .unwrap_or_else(|| "Discord".into());
        let base = crate::web::aurl(st, &format!("/pairs/{id}"));
        let preview = if preview_path(st, id).is_file() {
            format!(" · <small><a href=\"{base}/preview\">Preview</a></small>")
        } else {
            String::new()
        };
        let mut drawing = notes_html(c, id, &base).map_err(|e| e.1)?;
        for (role, seq, name, size) in pair_files(c, id).map_err(|e| e.1)? {
            let file = if role == "pdf" {
                "pdf".to_string()
            } else {
                format!("{role}-{}", seq + 1)
            };
            drawing.push_str(&format!(
                " · <a href=\"{base}/{file}\">{}</a> ({role}, {size} bytes)",
                esc(&name)
            ));
        }
        s.push_str(&format!("<tr><td>{id}</td><td>{}</td><td>{who}</td><td>{}</td><td>{}</td><td>{}</td><td>{}</td><td>{}</td><td>{}</td><td>{} / {}</td><td>{}</td><td>{}</td><td>{}</td><td>{}</td><td><a href=\"{base}/native\">Native</a>{}{drawing}{preview}</td></tr>",text(&p,"source"),text(&p,"program"),text(&p,"version"),text(&p,"consent"),text(&p,"status"),text(&p,"reason"),esc(p["step_schema"].as_str().unwrap_or("none")),p["native_size"],p["step_size"],text(&p,"note"),text(&p,"native_name"),text(&p,"step_name"),text(&p,"step_conflict"),if p["step_sha256"].is_null(){String::new()}else{format!(" · <a href=\"{base}/step\">STEP</a>")}));
    }
    s.push_str("</table></div>");
    s.push_str(&bundles::html(st, c, None).map_err(|e| e.1)?);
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

#[cfg(test)]
pub(crate) async fn test_bundle_receive(
    st: &AppState,
    mp: Multipart,
    vid: i64,
    cap: usize,
) -> Result<i64, Error> {
    bundles::receive(st, mp, Some(vid), cap).await
}

/// Validate the same bearer link before accepting transport chunks. Final intake rechecks it.
pub(crate) fn chunk_link(st: &AppState, token: &str) -> Result<i64, Error> {
    links::chunk_link(st, token)
}

pub(crate) fn link_preflight(st: &AppState, token: &str, headers: &HeaderMap) -> Result<(), Error> {
    links::preflight(st, token, headers)
}

#[cfg(test)]
mod bundle_tests {
    use super::*;
    #[test]
    fn pair_cap_by_accepted_status_and_reset_message() {
        let now = 1_800_000_000;
        // Only a pair the checker looked at and kept counts as accepted.
        for s in ["pass", "partial", "checked"] {
            assert!(is_accepted_status(s), "{s}");
        }
        for s in ["new", "fail", "unknown", "large", "public"] {
            assert!(!is_accepted_status(s), "{s}");
        }
        let day: Vec<i64> = (0..10).map(|i| now - 3 * 3600 + i).collect();
        assert_eq!(cap_message(&day[..9], false, now), None);
        let text = cap_message(&day, false, now).unwrap();
        assert!(
            text.starts_with("Thank you, that's a lot of fixtures today!"),
            "{text}"
        );
        assert!(text.contains("limit of 10 pairs"), "{text}");
        assert!(text.contains("(in about 21 hours)"), "{text}");
        // 10 is fine for someone accepted; the 201st is refused and resets when the oldest drops out.
        assert_eq!(cap_message(&day, true, now), None);
        let many: Vec<i64> = (0..200).map(|i| now - 86400 + 600 + i).collect();
        assert_eq!(cap_message(&many[..199], true, now), None);
        let text = cap_message(&many, true, now).unwrap();
        assert!(text.contains("limit of 200 pairs"), "{text}");
        assert!(text.contains("(in about 1 hour)"), "{text}");
        assert!(
            text.contains(&format!("from {} ", date(now + 600))),
            "{text}"
        );
        // Pairs older than 24 hours do not count.
        let old: Vec<i64> = (0..10).map(|i| now - 86400 - i).collect();
        assert_eq!(cap_message(&old, false, now), None);
    }
    use bundles::{classify, copy_entry, groups, stem, unpack};
    use std::io::Write;

    #[test]
    fn bundled_project_files_get_an_exact_reason_on_reopen() {
        let dir = temp();
        let path = dir.0.join("pairs.db");
        let c = db::open(&path).unwrap();
        c.execute_batch("PRAGMA foreign_keys=OFF;").unwrap();
        // Bundle 1 holds a part beside its project file; bundle 2 holds only a project file.
        for (bundle, ext, sha) in [(1, "IPT", "part"), (1, "IPJ", "with-models"), (2, "IPJ", "alone")] {
            c.execute(&format!("INSERT INTO pairs(discord_user_id,source,program,native_ext,native_sha256,native_size,native_name,created,updated,bundle_id,status,reason)
                VALUES('11111111111111111','discord','Inventor','{ext}','{sha}',1,'x.{ext}',1,1,{bundle},'unknown','unknown format')"), []).unwrap();
        }
        drop(c);
        let c = db::open(&path).unwrap();
        let row = |sha: &str| -> (String, String) {
            c.query_row("SELECT status,reason FROM pairs WHERE native_sha256=?1", [sha], |r| Ok((r.get(0)?, r.get(1)?))).unwrap()
        };
        assert_eq!(row("with-models"), ("unknown".into(), db::IPJ_WITH_MODELS.into()));
        let advice = crate::formats::no_model_advice("ipj").unwrap();
        assert_eq!(row("alone"), ("fail".into(), format!("no model inside: {advice}")));
        // Only project files change: the part keeps what its checker said.
        assert_eq!(row("part"), ("unknown".into(), "unknown format".into()));
        drop(c);
        let c = db::open(&path).unwrap();
        let again: (String, String) = c.query_row("SELECT status,reason FROM pairs WHERE native_sha256='with-models'", [], |r| Ok((r.get(0)?, r.get(1)?))).unwrap();
        assert_eq!(again, ("unknown".into(), db::IPJ_WITH_MODELS.into()));
    }

    #[test]
    fn settings_only_pairs_fail_on_reopen_and_show_advice() {
        let dir = temp();
        let path = dir.0.join("pairs.db");
        let c = db::open(&path).unwrap();
        c.execute("INSERT INTO pairs(discord_user_id,source,program,native_ext,native_sha256,native_size,native_name,created,updated)
            VALUES('11111111111111111','discord','Inventor','IPJ','settings',1,'project.IPJ',1,1)", []).unwrap();
        drop(c);
        let c = db::open(&path).unwrap();
        let (status, reason): (String, String) = c.query_row(
            "SELECT status,reason FROM pairs WHERE native_sha256='settings'", [],
            |r| Ok((r.get(0)?, r.get(1)?)),
        ).unwrap();
        c.execute("INSERT INTO pair_files(pair_id,role,seq,name,ext,sha256,size,kind,original_name,stored_path,created)
            VALUES(1,'project',0,'project.IPJ','ipj','project',1,'project','project.IPJ','companions/project.ipj',1)", []).unwrap();
        let advice = crate::formats::no_model_advice("ipj").unwrap();
        assert_eq!(status, "fail");
        assert_eq!(reason, format!("no model inside: {advice}"));
        assert!(!crate::upload_policy::blocked("project.IPJ", b"<Project/>", &[]));
        let zip = zip_at(&dir.0, &[("project.IPJ", b"<Project/>" )]);
        let entries = unpack(&zip, &dir.0.join("out"), 10000).unwrap();
        assert!(companions::validate_name("project.IPJ").is_ok());
        assert!(!entries[0].blocked);
        assert!(entries[0].file.path.exists());
        // Reopening is idempotent and preserves the failure explanation.
        drop(c);
        let c = db::open(&path).unwrap();
        assert_eq!(c.query_row("SELECT reason FROM pairs", [], |r| r.get::<_, String>(0)).unwrap(), reason);
    }

    #[test]
    fn notes_seven_day_boundary_is_inclusive() {
        let c = db::open(std::path::Path::new(":memory:")).unwrap();
        let now = 2_000_000;
        c.execute("INSERT INTO pairs(discord_user_id,source,program,native_ext,native_sha256,native_size,created,updated)
            VALUES('11111111111111111','discord','sample','cad','sample',1,?1,?1)", [now-7*86400]).unwrap();
        assert_eq!(
            latest_note_pair(&c, "11111111111111111", now).unwrap(),
            Some(1)
        );
        assert_eq!(
            latest_note_pair(&c, "11111111111111111", now + 1).unwrap(),
            None
        );
        assert_eq!(
            latest_note_pair(&c, "22222222222222222", now).unwrap(),
            None
        );
    }

    #[test]
    fn cadmpeg_build_rev_is_read_from_the_installed_note() {
        assert_eq!(
            super::build_rev(
                "cadmpeg 0.6.7 at 65129D8F12E7 (cadmpeg main), built from a fresh checkout"
            )
            .as_deref(),
            Some("65129d8f12e7")
        );
        assert_eq!(super::build_rev("cadmpeg 0.6.7 release"), None);
        assert_eq!(
            super::build_rev("cadmpeg 0.7.7 at bb7402d9c85c34e5fa448b8bafd4bb7caf7f6e20; sha256 55ef")
                .as_deref(),
            Some("bb7402d9c85c34e5fa448b8bafd4bb7caf7f6e20")
        );
        assert_eq!(super::build_rev("cadmpeg 0.6.7 at main"), None);
    }

    #[test]
    fn step_solids_are_found_across_read_blocks_and_surface_only_files_have_none() {
        let dir = std::env::temp_dir().join(format!("step-solids-{}", std::process::id()));
        std::fs::create_dir_all(&dir).unwrap();
        let solid = dir.join("solid.step");
        let mut data = vec![b' '; (1 << 20) - 5];
        data.extend_from_slice(b"#1=manifold_solid_brep('a',#2);");
        std::fs::write(&solid, data).unwrap();
        let surface = dir.join("surface.step");
        std::fs::write(&surface, b"#1=SHELL_BASED_SURFACE_MODEL('a',(#2));").unwrap();
        assert!(step_has_solids(&solid).unwrap());
        assert!(!step_has_solids(&surface).unwrap());
        std::fs::remove_dir_all(&dir).unwrap();
    }

    #[test]
    fn write_send_page_samples() {
        use send_page::Received;
        let dir = std::path::Path::new(env!("CARGO_MANIFEST_DIR")).join("target/page-samples");
        std::fs::create_dir_all(&dir).unwrap();
        let items = [
            Received {
                name: "Workshop designs.zip".into(),
                size: 153_301_811,
                created: db::now() - 60,
                consent: "private".into(),
                status: "unpacking".into(),
                left_out: 2,
                program: None,
                progress_token: None,
                reason: None,
                held: 0,
            },
            Received {
                name: "Housing.sldprt".into(),
                size: 26_004_685,
                created: db::now() - 3600,
                consent: "cc0".into(),
                status: "checked".into(),
                left_out: 0,
                program: None,
                progress_token: None,
                reason: None,
                held: 0,
            },
            Received {
                name: "<Bracket & base>.FCStd".into(),
                size: 8_808_038,
                created: db::now() - 86400,
                consent: "private".into(),
                status: "new".into(),
                left_out: 0,
                program: None,
                progress_token: None,
                reason: None,
                held: 0,
            },
            Received {
                name: "Held.ipt".into(),
                size: 1_000,
                created: db::now() - 7200,
                consent: "cc0".into(),
                status: "checked".into(),
                left_out: 0,
                program: None,
                progress_token: None,
                reason: None,
                held: 1,
            },
        ];
        // A file the privacy scan held back shows as private, with the neutral note and nothing it found.
        let page = send_page::render("/me/files", "/me/files/bundle", true, &items[3..], None, "");
        assert!(page.contains(crate::privacy_scan::PATH_NOTE));
        assert!(page.contains("data-consent=\"private\""));
        assert!(!page.contains("data-consent=\"cc0\""));
        for (name, volunteer, received) in [
            ("upload-empty.html", false, &[][..]),
            ("upload-received.html", false, &items[..]),
            ("volunteer.html", true, &items[..]),
        ] {
            let (files, bundle) = if volunteer {
                ("/me/files", "/me/files/bundle")
            } else {
                ("/u/sample/files", "/u/sample/bundle")
            };
            let offer = send_page::offer_html("/u/sample/volunteer", send_page::OfferState::Invite);
            let html = send_page::render(files, bundle, volunteer, received, None, &offer);
            assert!(html.contains("<title>Dutchman CAD · Send us files</title>"));
            assert!(html.contains("id=\"drop-zone\""));
            assert!(html.contains("<noscript>"));
            if !received.is_empty() {
                assert!(html.contains("&lt;Bracket &amp; base&gt;.FCStd"));
                assert!(!html.contains("<Bracket & base>"));
                assert!(html.contains(">checking</span>"));
                assert!(html.contains(">✓ checked</span>"));
                assert!(html.contains(">received</span>"));
            }
            std::fs::write(dir.join(name), html).unwrap();
        }
        let sample = send_page::render("/u/sample/files", "/u/sample/bundle", false, &[], None, "")
            .replacen(
                "<script>",
                "<script>history.replaceState(null, '', '#demo');",
                1,
            );
        assert!(sample.contains(&esc(&crate::formats::known_line())));
        assert!(sample.contains("New format, we'll still take it"));
        std::fs::write(dir.join("upload-unknown.html"), sample).unwrap();
        for (name, state) in [
            ("upload-requested.html", send_page::OfferState::Requested),
            ("upload-member.html", send_page::OfferState::Member),
        ] {
            let offer = send_page::offer_html("/u/sample/volunteer", state);
            let html = send_page::render(
                "/u/sample/files",
                "/u/sample/bundle",
                false,
                &items,
                None,
                &offer,
            );
            std::fs::write(dir.join(name), html).unwrap();
        }
    }

    #[test]
    fn bundle_blocks_programs_and_preserves_unknown_designs_and_gltf_buffers() {
        let dir = temp();
        let mut files = vec![
            ("future.cad2027".to_string(), b"design".to_vec()),
            ("renamed.cad".into(), b"MZprogram".to_vec()),
            ("a/mesh.bin".into(), b"buffer".to_vec()),
            ("a/mesh.gltf".into(), b"{}".to_vec()),
            ("b/mesh.bin".into(), b"buffer".to_vec()),
            ("fake/mesh.gltf".into(), b"MZ".to_vec()),
            ("fake/mesh.bin".into(), b"buffer".to_vec()),
        ];
        for ext in crate::upload_policy::BLOCKED_EXTENSIONS {
            files.push((
                format!("program.{}", ext.to_uppercase()),
                b"program".to_vec(),
            ));
        }
        let refs: Vec<_> = files
            .iter()
            .map(|(n, b)| (n.as_str(), b.as_slice()))
            .collect();
        let zip = zip_at(&dir.0, &refs);
        let entries = unpack(&zip, &dir.0.join("out"), 10000).unwrap();
        assert!(!entries[0].blocked);
        assert!(bundles::classify_final(&entries, &[0]).is_ok());
        assert!(!entries[2].blocked);
        assert!(!entries[3].blocked);
        for (i, entry) in entries.iter().enumerate() {
            if ![0, 2, 3].contains(&i) {
                assert!(entry.blocked, "{}", entry.original);
                assert!(!entry.file.path.exists());
            }
        }
    }

    fn zip_at(dir: &std::path::Path, files: &[(&str, &[u8])]) -> PathBuf {
        let path = dir.join("test.zip");
        let mut zip = zip::ZipWriter::new(std::fs::File::create(&path).unwrap());
        for (name, data) in files {
            zip.start_file(*name, zip::write::SimpleFileOptions::default())
                .unwrap();
            zip.write_all(data).unwrap();
        }
        zip.finish().unwrap();
        path
    }
    fn temp() -> Temporary {
        let t = Temporary(
            std::env::temp_dir().join(format!("bundle-test-{:032x}", rand::random::<u128>())),
        );
        std::fs::create_dir(&t.0).unwrap();
        t
    }
    fn embedded_case(ext: &str, bytes: &[u8]) -> Option<Vec<u8>> {
        let dir = temp();
        std::fs::write(dir.0.join(format!("native.{ext}")), bytes).unwrap();
        thumbnails::run(&dir.0, ext);
        let preview = std::fs::read(dir.0.join("preview.png")).ok();
        let status = std::fs::read_to_string(dir.0.join("embedded-preview.txt")).unwrap();
        assert_eq!(status.contains("no embedded thumbnail"), preview.is_none());
        preview
    }

    fn embedded_ole(name: &str, bytes: &[u8]) -> Vec<u8> {
        let mut ole = cfb::CompoundFile::create(std::io::Cursor::new(Vec::new())).unwrap();
        ole.create_stream(name).unwrap().write_all(bytes).unwrap();
        ole.into_inner().into_inner()
    }

    fn embedded_summary(payload: &[u8], format: u32) -> Vec<u8> {
        let mut bytes = vec![0; 48];
        bytes[..2].copy_from_slice(&0xfffeu16.to_le_bytes());
        bytes[24..28].copy_from_slice(&1u32.to_le_bytes());
        bytes[28..44].copy_from_slice(&[
            0xe0, 0x85, 0x9f, 0xf2, 0xf9, 0x4f, 0x68, 0x10, 0xab, 0x91, 0x08, 0x00, 0x2b, 0x27,
            0xb3, 0xd9,
        ]);
        bytes[44..48].copy_from_slice(&48u32.to_le_bytes());
        for n in [
            32 + payload.len() as u32,
            1,
            17,
            16,
            71,
            8 + payload.len() as u32,
            u32::MAX,
            format,
        ] {
            bytes.extend(n.to_le_bytes());
        }
        bytes.extend(payload);
        bytes
    }

    #[test]
    fn embedded_zip_thumbnails_and_nested_fusion() {
        use thumbnails::{fixture_png, fixture_zip};
        let png = fixture_png(2, 3);
        let larger = fixture_png(16, 16);
        assert_eq!(
            embedded_case(
                "fcstd",
                &fixture_zip(&[
                    ("Document.xml", b"design"),
                    ("thumbnails/Thumbnail.png", &png),
                ])
            ),
            Some(png.clone())
        );
        let f3d = fixture_zip(&[("Thumbnail.png", &png), ("Previews/preview.png", &larger)]);
        assert_eq!(embedded_case("f3d", &f3d), Some(larger.clone()));
        assert_eq!(
            embedded_case("f3z", &fixture_zip(&[("design.f3d", &f3d)])),
            Some(larger)
        );
        // Only the first nested design is inspected.
        assert!(embedded_case(
            "f3z",
            &fixture_zip(&[
                ("first.f3d", &fixture_zip(&[("design.dat", b"design")])),
                ("second.f3d", &f3d),
            ])
        )
        .is_none());
        let dir = temp();
        std::fs::write(
            dir.0.join("native.fcstd"),
            fixture_zip(&[("thumbnails/Thumbnail.png", &png)]),
        )
        .unwrap();
        std::fs::write(dir.0.join("preview.png"), b"checker preview").unwrap();
        thumbnails::run(&dir.0, "fcstd");
        assert_eq!(
            std::fs::read(dir.0.join("preview.png")).unwrap(),
            b"checker preview"
        );
    }

    #[test]
    fn embedded_ole_png_and_inventor_dib() {
        let png = thumbnails::fixture_png(2, 3);
        let ole = embedded_ole("/PreviewPNG", &png);
        for ext in ["sldprt", "sldasm", "slddrw"] {
            assert_eq!(embedded_case(ext, &ole), Some(png.clone()));
        }
        let summary = embedded_summary(&png, 0xc001);
        assert_eq!(
            embedded_case("ipt", &embedded_ole("/\u{5}SummaryInformation", &summary)),
            Some(png)
        );
        // A 2x2 bottom-up, padded 24-bit DIB: blue/white then red/green on disk.
        let mut dib = vec![0; 40];
        dib[..4].copy_from_slice(&40u32.to_le_bytes());
        dib[4..8].copy_from_slice(&2i32.to_le_bytes());
        dib[8..12].copy_from_slice(&2i32.to_le_bytes());
        dib[12..14].copy_from_slice(&1u16.to_le_bytes());
        dib[14..16].copy_from_slice(&24u16.to_le_bytes());
        dib.extend([255, 0, 0, 255, 255, 255, 0, 0, 0, 0, 255, 0, 255, 0, 0, 0]);
        let ole = embedded_ole("/\u{5}SummaryInformation", &embedded_summary(&dib, 8));
        for ext in ["ipt", "iam", "idw"] {
            let bytes = embedded_case(ext, &ole).unwrap();
            let mut reader = png::Decoder::new(bytes.as_slice()).read_info().unwrap();
            let mut pixels = vec![0; reader.output_buffer_size()];
            let info = reader.next_frame(&mut pixels).unwrap();
            assert_eq!((info.width, info.height), (2, 2));
            assert_eq!(pixels, [255, 0, 0, 0, 255, 0, 0, 0, 255, 255, 255, 255]);
        }
        for end in [0, 1, 16, 128, 511] {
            assert!(embedded_case("ipt", &ole[..end]).is_none());
        }
    }

    #[test]
    fn embedded_hostile_inputs_are_skipped() {
        use thumbnails::{fixture_png, fixture_zip};
        let png = fixture_png(2, 2);
        for bytes in [b"bad PNG".as_slice(), &png[..24]] {
            assert!(embedded_case(
                "fcstd",
                &fixture_zip(&[("thumbnails/Thumbnail.png", bytes)])
            )
            .is_none());
        }
        let mut bad_crc = png.clone();
        bad_crc[20] ^= 1;
        assert!(embedded_case("f3d", &fixture_zip(&[("preview.png", &bad_crc)])).is_none());
        let large = fixture_png(4097, 1);
        assert!(embedded_case("f3d", &fixture_zip(&[("preview.png", &large)])).is_none());
        let names: Vec<_> = (0..2001).map(|i| format!("empty-{i}")).collect();
        let mut files: Vec<_> = names.iter().map(|s| (s.as_str(), b"".as_slice())).collect();
        files[0] = ("preview.png", &png);
        assert!(embedded_case("f3d", &fixture_zip(&files)).is_none());
        let nested = fixture_zip(&files[..1000]);
        let mut outer = files[..1001].to_vec();
        outer[0] = ("first.f3d", &nested);
        assert!(embedded_case("f3z", &fixture_zip(&outer)).is_none());
        // Highly compressible thumbnail claims/decompresses to more than 16 MiB.
        let bomb = vec![0; 16 * 1024 * 1024 + 1];
        assert!(embedded_case("f3d", &fixture_zip(&[("preview.png", &bomb)])).is_none());
        // An uncompressed entry also exercises the 4 MiB compressed-size limit.
        let mut zip = zip::ZipWriter::new(std::io::Cursor::new(Vec::new()));
        zip.start_file(
            "preview.png",
            zip::write::SimpleFileOptions::default()
                .compression_method(zip::CompressionMethod::Stored),
        )
        .unwrap();
        zip.write_all(&vec![0; 4 * 1024 * 1024 + 1]).unwrap();
        assert!(embedded_case("f3d", &zip.finish().unwrap().into_inner()).is_none());
        let outer = fixture_zip(&[("preview.png", &png), ("broken.f3d", b"broken ZIP")]);
        assert!(embedded_case("f3z", &outer).is_none());
        // Forged directory counts are rejected before zip allocates its index.
        let mut forged = fixture_zip(&[("preview.png", &png)]);
        let end = forged.len() - 22;
        forged[end + 8..end + 12].fill(255);
        assert!(embedded_case("f3d", &forged).is_none());
        let mut ole = embedded_ole("/PreviewPNG", &png);
        ole[44..48].fill(255);
        assert!(embedded_case("sldprt", &ole).is_none());
        let mut over_cap = png;
        over_cap.resize(2 * 1024 * 1024 + 1, 0);
        assert!(embedded_case(
            "fcstd",
            &fixture_zip(&[("thumbnails/Thumbnail.png", &over_cap)])
        )
        .is_none());
        assert!(embedded_case("step", b"ISO-10303-21;").is_none());
    }

    #[test]
    fn bundle_names_drawing_sets_and_unambiguous_cross_folder_pairs() {
        let dir = temp();
        let path = zip_at(
            &dir.0,
            &[
                ("one/Bracket.f3z", b"fusion"),
                ("one/Bracket.f3d", b"model"),
                ("one/Bracket-Sheet1.dxf", b"0\nSECTION"),
                ("one/Bracket.pdf", b"%PDF-1"),
                ("two/Base.idw", &[0xd0, 0xcf, 0x11, 0xe0]),
                ("two/Base.ipt", b"model"),
                ("two/Base_Sheet 2.dxf", b"SECTION"),
                ("models/Pin.prt.3", b"native"),
                ("exports/PIN.stp", b"step"),
                ("readme.txt", b"keep"),
                ("__MACOSX/._Pin", b"junk"),
                ("one/.DS_Store", b"junk"),
                ("Thumbs.db", b"junk"),
            ],
        );
        let entries = unpack(&path, &dir.0.join("out"), 10000).unwrap();
        assert_eq!(entries.len(), 10);
        assert_eq!(stem(&entries[7]), "pin");
        let groups = groups(&entries);
        assert_eq!(
            groups
                .iter()
                .filter(|ids| classify(&entries, ids).is_ok())
                .count(),
            3
        );
        assert_eq!(
            groups
                .iter()
                .filter(|ids| classify(&entries, ids).is_err())
                .count(),
            1
        );
    }
    #[test]
    fn bundle_prefers_folders_and_keeps_nested_sheet_zips_whole() {
        let dir = temp();
        let nested = zip_at(&dir.0, &[("sheet.dxf", b"SECTION")]);
        let nested = std::fs::read(nested).unwrap();
        let path = zip_at(
            &dir.0,
            &[
                ("a/Part.f3z", b"drawing"),
                ("a/Part.dxf.zip", &nested),
                ("b/Part.f3z", b"other drawing"),
                ("b/Part-Sheet1.dxf", b"SECTION"),
                ("single.xyz", b"unknown"),
            ],
        );
        let entries = unpack(&path, &dir.0.join("out"), 10000).unwrap();
        assert_eq!(std::fs::read(&entries[1].file.path).unwrap(), nested);
        assert_eq!(entries.len(), 5);
        assert_eq!(stem(&entries[1]), "part");
        assert_eq!(
            groups(&entries)
                .iter()
                .filter(|g| classify(&entries, g).is_ok())
                .count(),
            2
        );
    }
    #[test]
    fn bundle_rejects_traversal_symlinks_and_size_bombs() {
        let dir = temp();
        let path = zip_at(&dir.0, &[("../evil", b"evil")]);
        assert!(unpack(&path, &dir.0.join("bad"), 100)
            .err()
            .unwrap()
            .1
            .contains("Unsafe"));
        assert!(!dir.0.parent().unwrap().join("evil").exists());
        let path = zip_at(&dir.0, &[("file", b"12345")]);
        assert!(unpack(&path, &dir.0.join("big"), 4).is_err());
        assert!(copy_entry(&mut &b"12345"[..], &mut Vec::new(), 4, 100).is_err());
        assert!(copy_entry(&mut &b"12345"[..], &mut Vec::new(), 5, 4).is_err());
        let path = dir.0.join("symlink.zip");
        let mut zip = zip::ZipWriter::new(std::fs::File::create(&path).unwrap());
        zip.add_symlink(
            "link",
            "/etc/passwd",
            zip::write::SimpleFileOptions::default(),
        )
        .unwrap();
        zip.finish().unwrap();
        assert!(unpack(&path, &dir.0.join("link"), 100).is_err());
        assert!(path.exists());
        let path = dir.0.join("many.zip");
        let mut zip = zip::ZipWriter::new(std::fs::File::create(&path).unwrap());
        for n in 0..5001 {
            zip.start_file(n.to_string(), zip::write::SimpleFileOptions::default())
                .unwrap();
        }
        zip.finish().unwrap();
        assert!(unpack(&path, &dir.0.join("many"), 100)
            .err()
            .unwrap()
            .1
            .contains("5000"));
    }
    #[test]
    fn bundle_ambiguous_fusion_and_optional_pdf() {
        let dir = temp();
        let path = zip_at(
            &dir.0,
            &[
                ("a/Part.f3z", b"drawing"),
                ("b/Part.f3z", b"model"),
                ("Part-1.dxf", b"SECTION"),
                ("Part sheet3.pdf", b"%PDF-"),
            ],
        );
        let entries = unpack(&path, &dir.0.join("out"), 1000).unwrap();
        assert_eq!(stem(&entries[2]), "part");
        assert_eq!(stem(&entries[3]), "part");
        assert!(groups(&entries)
            .iter()
            .all(|g| classify(&entries, g).is_err()));
    }
}
