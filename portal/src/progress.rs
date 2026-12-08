//! Private submission progress: bounded worker snapshots and deterministic changes.
use crate::{
    db,
    html::{date, esc},
    web::{AppError, AppState},
};
use axum::{
    body::to_bytes,
    extract::{Path, Request, State},
    http::{header, StatusCode},
    response::{Html, IntoResponse, Response},
    routing::{get, post, put},
    Json, Router,
};
use serde::{Deserialize, Serialize};
use serde_json::json;
use std::{
    collections::{BTreeMap, BTreeSet},
    sync::Arc,
};
type R = Result<Response, AppError>;
type WorkerResult = Result<Response, WorkerError>;
struct WorkerError(AppError);
impl IntoResponse for WorkerError {
    fn into_response(self) -> Response {
        let AppError(status, reason) = self.0;
        worker_error(status, &reason)
    }
}
impl From<AppError> for WorkerError {
    fn from(error: AppError) -> Self {
        Self(error)
    }
}
impl From<String> for WorkerError {
    fn from(error: String) -> Self {
        Self(AppError::from(error))
    }
}
pub(crate) fn worker_error(status: StatusCode, reason: &str) -> Response {
    (status, Json(json!({"error": reason}))).into_response()
}
// Also cover framework rejections (paths, methods, and body limits).
pub(crate) async fn worker_response(response: Response) -> Response {
    if response.status().is_success()
        || response
            .headers()
            .get(header::CONTENT_TYPE)
            .is_some_and(|v| v == "application/json")
    {
        return response;
    }
    let (mut parts, body) = response.into_parts();
    let bytes = to_bytes(body, 8192).await.unwrap_or_default();
    let reason = std::str::from_utf8(&bytes)
        .ok()
        .filter(|s| !s.is_empty())
        .unwrap_or_else(|| parts.status.canonical_reason().unwrap_or("request failed"));
    let json = worker_error(parts.status, reason);
    parts.headers.remove(header::CONTENT_LENGTH);
    parts.headers.insert(
        header::CONTENT_TYPE,
        header::HeaderValue::from_static("application/json"),
    );
    Response::from_parts(parts, json.into_body())
}
const MAX_BODY: usize = 2 * 1024 * 1024;
fn bad(s: &str) -> AppError {
    AppError(StatusCode::BAD_REQUEST, s.into())
}

#[derive(Clone, Debug, Serialize, Deserialize)]
#[serde(deny_unknown_fields)]
pub struct Snapshot {
    pub schema: String,
    pub submission: i64,
    pub sha256: String,
    pub measured_at: String,
    pub trigger: String,
    pub dutchman: Build,
    pub solidcraft: String,
    pub steps: Steps,
    pub features: Vec<Feature>,
    pub losses: Vec<Loss>,
}
#[derive(Clone, Debug, Serialize, Deserialize)]
#[serde(deny_unknown_fields)]
pub struct Build {
    pub version: String,
    pub commit: String,
    pub released: bool,
}
#[derive(Clone, Debug, Serialize, Deserialize)]
#[serde(deny_unknown_fields)]
pub struct Steps {
    pub opens: Opens,
    pub converts: Converts,
    pub step_match: Match,
    pub placements: Option<Placements>,
    pub history: History,
}
#[derive(Clone, Debug, Serialize, Deserialize)]
#[serde(deny_unknown_fields)]
pub struct Opens {
    pub ok: bool,
}
#[derive(Clone, Debug, Serialize, Deserialize)]
#[serde(deny_unknown_fields)]
pub struct Converts {
    pub ok: bool,
    pub mode: String,
}
#[derive(Clone, Debug, Serialize, Deserialize)]
#[serde(deny_unknown_fields)]
pub struct Match {
    pub status: String,
    pub has_step: bool,
}
#[derive(Clone, Debug, Serialize, Deserialize)]
#[serde(deny_unknown_fields)]
pub struct Placements {
    pub placed: u32,
    pub total: u32,
    pub assumed: u32,
}
#[derive(Clone, Debug, Serialize, Deserialize)]
#[serde(deny_unknown_fields)]
pub struct History {
    pub mapped: u32,
    pub rebuilt: u32,
    pub total: u32,
}
#[derive(Clone, Debug, Serialize, Deserialize)]
#[serde(deny_unknown_fields)]
pub struct Feature {
    pub ordinal: u32,
    pub name: String,
    pub kind: String,
    pub status: String,
    pub reason: String,
    pub loss_codes: Vec<String>,
}
#[derive(Clone, Debug, Serialize, Deserialize)]
#[serde(deny_unknown_fields)]
pub struct Loss {
    pub code: String,
    pub count: u32,
}
#[derive(Serialize, Deserialize)]
#[serde(deny_unknown_fields)]
pub struct LossLink {
    pub title: String,
    pub url: String,
}

fn bounded(v: &serde_json::Value, path: &str) -> Result<(), String> {
    match v {
        serde_json::Value::String(s) => {
            if s.len() > 2048 {
                return Err(format!("{path}: string exceeds 2048 bytes"));
            }
            if s.chars().any(|c| c.is_control()) {
                return Err(format!("{path}: control characters"));
            }
        }
        serde_json::Value::Array(a) => {
            if a.len() > 5000 {
                return Err(format!("{path}: list exceeds 5000 entries"));
            }
            for (i, v) in a.iter().enumerate() {
                bounded(v, &format!("{path}[{i}]"))?;
            }
        }
        serde_json::Value::Object(o) => {
            if o.len() > 5000 {
                return Err(format!("{path}: object exceeds 5000 entries"));
            }
            for (k, v) in o {
                if k.len() > 256 {
                    return Err(format!("{path}.{k}: key exceeds 256 bytes"));
                }
                bounded(v, &format!("{path}.{k}"))?;
            }
        }
        _ => {}
    }
    Ok(())
}
fn fields<T: serde::de::DeserializeOwned>(v: serde_json::Value) -> Result<T, String> {
    serde_path_to_error::deserialize(v).map_err(|e| format!("invalid field {e}"))
}
pub fn validate(bytes: &[u8]) -> Result<Snapshot, String> {
    if bytes.len() > MAX_BODY {
        return Err("snapshot exceeds 2 MiB".into());
    }
    let v: serde_json::Value = serde_json::from_slice(bytes).map_err(|_| "invalid JSON")?;
    bounded(&v, "snapshot")?;
    let s: Snapshot = fields(v)?;
    if s.schema != "dutchman.submission-progress/1" {
        return Err("unsupported schema".into());
    }
    if s.submission <= 0 {
        return Err("invalid submission: must be positive".into());
    }
    if s.sha256.len() != 64 || !s.sha256.bytes().all(|c| c.is_ascii_hexdigit()) {
        return Err("invalid sha256: expected 64 hexadecimal characters".into());
    }
    if !iso_time(&s.measured_at) {
        return Err("invalid measured_at".into());
    }
    for (field, valid) in [
        (
            "trigger",
            ["nightly", "main-merge", "release", "rc"].contains(&s.trigger.as_str()),
        ),
        (
            "steps.converts.mode",
            ["partial_history", "full_history", "geometry_only", "failed"]
                .contains(&s.steps.converts.mode.as_str()),
        ),
        (
            "steps.step_match.status",
            ["verified", "partial", "mismatch", "not_checked"]
                .contains(&s.steps.step_match.status.as_str()),
        ),
    ] {
        if !valid {
            return Err(format!("invalid {field}"));
        }
    }
    let h = &s.steps.history;
    for (field, count) in [("rebuilt", h.rebuilt), ("mapped", h.mapped)] {
        if count > h.total {
            return Err(format!("invalid steps.history.{field}: exceeds total"));
        }
    }
    if let Some(p) = &s.steps.placements {
        for (field, count) in [("placed", p.placed), ("assumed", p.assumed)] {
            if count > p.total {
                return Err(format!("invalid steps.placements.{field}: exceeds total"));
            }
        }
    }
    for (field, value) in [
        ("version", &s.dutchman.version),
        ("commit", &s.dutchman.commit),
    ] {
        if value.is_empty() {
            return Err(format!("invalid dutchman.{field}: is empty"));
        }
    }
    let mut seen = BTreeSet::new();
    for (i, f) in s.features.iter().enumerate() {
        let reason = if !seen.insert(f.ordinal) {
            Some("ordinal is duplicated")
        } else if f.name.is_empty() {
            Some("name is empty")
        } else if f.kind.is_empty() {
            Some("kind is empty")
        } else if f.loss_codes.len() > 64 {
            Some("loss_codes exceeds 64 entries")
        } else if !["rebuilt", "geometry", "blocked"].contains(&f.status.as_str()) {
            Some("status is unsupported")
        } else if f.status == "rebuilt" && !f.reason.is_empty() {
            Some("reason must be empty for rebuilt status")
        } else {
            None
        };
        if let Some(reason) = reason {
            return Err(format!("invalid feature: {reason} at index {i}"));
        }
    }
    Ok(s)
}
fn iso_time(s: &str) -> bool {
    let Ok(re) = regex::Regex::new(
        r"^(\d{4})-(\d{2})-(\d{2})T(\d{2}):(\d{2}):(\d{2})(?:\.\d{1,9})?(?:Z|[+-]([0-9]{2}):([0-9]{2}))$",
    ) else {
        return false;
    };
    let Some(c) = re.captures(s) else {
        return false;
    };
    if c.get(7)
        .is_some_and(|m| m.as_str().parse::<u32>().map_or(true, |n| n > 23))
        || c.get(8)
            .is_some_and(|m| m.as_str().parse::<u32>().map_or(true, |n| n > 59))
    {
        return false;
    }
    let nums: Vec<u32> = (1..=6)
        .filter_map(|i| c.get(i).and_then(|m| m.as_str().parse().ok()))
        .collect();
    if let [y, m, d, h, min, sec] = nums.as_slice() {
        let days = match m {
            1 | 3 | 5 | 7 | 8 | 10 | 12 => 31,
            4 | 6 | 9 | 11 => 30,
            2 => {
                if y % 4 == 0 && (y % 100 != 0 || y % 400 == 0) {
                    29
                } else {
                    28
                }
            }
            _ => 0,
        };
        *y > 0 && *d > 0 && *d <= days && *h < 24 && *min < 60 && *sec < 60
    } else {
        false
    }
}
/// Assumed placements count as unconfirmed until the STEP check verifies the shape.
fn unconfirmed(s: &Snapshot) -> u32 {
    match &s.steps.placements {
        Some(p) if s.steps.step_match.status != "verified" => p.assumed,
        _ => 0,
    }
}
fn placements_complete(s: &Snapshot) -> bool {
    s.steps
        .placements
        .as_ref()
        .is_some_and(|p| p.total > 0 && p.placed == p.total && unconfirmed(s) == 0)
}
pub fn milestones(s: &Snapshot) -> Vec<&'static str> {
    let mut out = Vec::new();
    if s.steps.step_match.status == "verified" {
        out.push("shape");
    }
    if placements_complete(s) {
        out.push("placed");
    }
    let h = &s.steps.history;
    for (n, label) in [
        (25, "history25"),
        (50, "history50"),
        (75, "history75"),
        (100, "history100"),
    ] {
        if h.total > 0 && u64::from(h.rebuilt) * 100 >= u64::from(h.total) * n {
            out.push(label);
        }
    }
    if s.dutchman.released {
        out.push("released");
    }
    out
}
fn kind_label(kind: &str) -> String {
    let s = kind.replace(['_', '-'], " ");
    let mut chars = s.chars();
    match chars.next() {
        Some(c) => c.to_uppercase().collect::<String>() + chars.as_str(),
        None => s,
    }
}
/// Plain text only. The caller associates each line with the snapshot's measured date.
pub fn changes(old: Option<&Snapshot>, new: &Snapshot) -> Vec<String> {
    let mut out = Vec::new();
    let mut kinds = BTreeMap::<String, usize>::new();
    let rebuilt: BTreeSet<_> = old
        .into_iter()
        .flat_map(|s| &s.features)
        .filter(|f| f.status == "rebuilt")
        .map(|f| (f.ordinal, f.kind.as_str()))
        .collect();
    for f in &new.features {
        if f.status == "rebuilt" && !rebuilt.contains(&(f.ordinal, f.kind.as_str())) {
            *kinds.entry(f.kind.clone()).or_default() += 1;
        }
    }
    let n: usize = kinds.values().sum();
    if n > 0 {
        // "1 more feature rebuilds", "3 more features rebuild".
        let noun = if n == 1 {
            "feature rebuilds"
        } else {
            "features rebuild"
        };
        let summary = if old.is_none() {
            format!("Now: {n} {noun}")
        } else {
            format!("{n} more {noun}")
        };
        out.push(format!(
            "{summary}: {}",
            kinds
                .iter()
                .map(|(k, n)| if *n > 1 {
                    format!("{} ×{n}", kind_label(k))
                } else {
                    kind_label(k)
                })
                .collect::<Vec<_>>()
                .join(", ")
        ));
    }
    if new.steps.opens.ok && !old.is_some_and(|s| s.steps.opens.ok) {
        out.push("Now opens in Dutchman".into());
    }
    if new.steps.step_match.status == "verified"
        && !old.is_some_and(|s| s.steps.step_match.status == "verified")
    {
        out.push("Shape now matches your STEP".into());
    }
    if let Some(p) = &new.steps.placements {
        if p.total > 0
            && placements_complete(new)
            && !old.is_some_and(|s| {
                placements_complete(s)
                    && s.steps
                        .placements
                        .as_ref()
                        .is_some_and(|o| o.total == p.total)
            })
        {
            out.push(format!("All {} parts placed", p.total));
        }
    }
    if new.dutchman.released
        && !old.is_some_and(|s| s.dutchman.released && s.dutchman.version == new.dutchman.version)
    {
        out.push(format!("Now in Dutchman {}", new.dutchman.version));
    }
    out
}

/// Dated, deterministic plain lines for the private card's change log.
pub fn dated_changes(old: Option<&Snapshot>, new: &Snapshot) -> Vec<String> {
    changes(old, new)
        .into_iter()
        .map(|line| format!("{}: {line}", new.measured_at))
        .collect()
}

pub fn routes() -> Router<Arc<AppState>> {
    Router::new()
        .route("/api/check/progress/pairs", get(worker_pairs))
        .route(
            "/api/check/progress/pairs/{id}/{file}",
            get(worker_download),
        )
        .route("/api/check/progress/loss-links", put(loss_links))
        .route("/api/check/progress/{id}", post(store))
        .route("/api/bot/progress", get(bot))
        .route("/s/{token}", get(private_page))
}
fn iso_created(t: i64) -> String {
    let seconds = t.rem_euclid(86400);
    format!(
        "{}T{:02}:{:02}:{:02}Z",
        date(t),
        seconds / 3600,
        seconds / 60 % 60,
        seconds % 60
    )
}
async fn worker_pairs(State(st): State<Arc<AppState>>) -> WorkerResult {
    let pairs=db::progress_pairs(&*st.conn()?)?.iter().map(|p|json!({"id":p.id,"sha256":p.sha256,"native_name":p.native_name,"native_ext":p.native_ext,"has_step":p.step_sha256.is_some(),"step_sha256":p.step_sha256,"created":iso_created(p.created)})).collect::<Vec<_>>();
    Ok((
        [(header::CACHE_CONTROL, "no-store")],
        Json(json!({"pairs":pairs})),
    )
        .into_response())
}
async fn worker_download(
    State(st): State<Arc<AppState>>,
    Path((id, file)): Path<(i64, String)>,
) -> WorkerResult {
    if !matches!(file.as_str(), "native" | "step")
        || !db::progress_pairs(&*st.conn()?)?.iter().any(|p| p.id == id)
    {
        return Ok(worker_error(StatusCode::NOT_FOUND, "not found"));
    }
    Ok(match crate::pairs::download(&st, id, &file).await {
        Ok(response) => response,
        Err(error) => error.into_response(),
    })
}
async fn body(req: Request) -> Result<axum::body::Bytes, AppError> {
    to_bytes(req.into_body(), MAX_BODY)
        .await
        .map_err(|_| bad("body exceeds 2 MiB or could not be read"))
}
async fn store(State(st): State<Arc<AppState>>, Path(id): Path<i64>, req: Request) -> WorkerResult {
    let bytes = body(req).await?;
    let s = validate(&bytes).map_err(|e| bad(&e))?;
    let c = st.conn()?;
    let Some(p) = db::progress_pairs(&c)?.into_iter().find(|p| p.id == id) else {
        return Ok(worker_error(StatusCode::NOT_FOUND, "not found"));
    };
    if s.submission != id {
        return Err(bad("submission does not match route").into());
    }
    if !s.sha256.eq_ignore_ascii_case(&p.sha256) {
        return Ok(worker_error(
            StatusCode::CONFLICT,
            "sha256 differs from pair",
        ));
    }
    let has_step = p.step_sha256.is_some();
    if s.steps.step_match.has_step != has_step
        || (has_step && s.steps.step_match.status == "not_checked")
    {
        let reason = if let Some(sha) = &p.step_sha256 {
            format!(
                "step mismatch: pair has a STEP (sha {sha}) but snapshot {}",
                if !s.steps.step_match.has_step {
                    "has_step=false"
                } else {
                    "step_match.status=not_checked"
                }
            )
        } else {
            "step mismatch: pair has no STEP but snapshot has_step=true".into()
        };
        return Ok(worker_error(StatusCode::CONFLICT, &reason));
    }
    let canonical = serde_json::to_string(&s).map_err(|_| bad("invalid snapshot"))?;
    db::progress_store(&c, id, &canonical)?;
    Ok(StatusCode::NO_CONTENT.into_response())
}
async fn loss_links(State(st): State<Arc<AppState>>, req: Request) -> WorkerResult {
    let bytes = body(req).await?;
    let v: serde_json::Value = serde_json::from_slice(&bytes).map_err(|_| bad("invalid JSON"))?;
    bounded(&v, "loss_links").map_err(|e| bad(&e))?;
    let links: BTreeMap<String, LossLink> = fields(v).map_err(|e| bad(&e))?;
    for (code, link) in &links {
        let reason = if code.is_empty() || code.len() > 256 {
            Some("code must contain 1 to 256 bytes")
        } else if link.title.is_empty() {
            Some("title is empty")
        } else if !link.url.starts_with("https://github.com/")
            || link.url.len() <= 19
            || link.url.chars().any(|c| c.is_whitespace() || c == '\\')
        {
            Some("url must be https://github.com/...")
        } else {
            None
        };
        if let Some(reason) = reason {
            return Err(bad(&format!("invalid loss_links[{code:?}]: {reason}")).into());
        }
    }
    db::progress_replace_links(&mut *st.conn()?, &links)?;
    Ok(StatusCode::NO_CONTENT.into_response())
}
fn snapshots(c: &rusqlite::Connection, id: i64) -> Result<Vec<Snapshot>, String> {
    db::progress_snapshots(c, id)?
        .iter()
        .map(|s| serde_json::from_str(s).map_err(|_| "invalid stored progress snapshot".into()))
        .collect()
}
async fn bot(State(st): State<Arc<AppState>>) -> R {
    let c = st.conn()?;
    let mut cards = Vec::new();
    for p in db::progress_pairs(&c)?
        .into_iter()
        .filter(|p| p.discord_user_id.is_some())
    {
        let token = db::progress_token(&c, p.id)?;
        let history = snapshots(&c, p.id)?;
        let latest = history.last();
        let steps = if let Some(s) = latest {
            json!({"received":true,"opens":s.steps.opens.ok,"step_match":s.steps.step_match.status,"placed":s.steps.placements.as_ref().map(|p|[p.placed.saturating_sub(unconfirmed(s)),p.total]),"assumed":unconfirmed(s),"history":[s.steps.history.rebuilt,s.steps.history.total],"released":if s.dutchman.released {Some(&s.dutchman.version)}else{None}})
        } else {
            json!({"received":true})
        };
        let now = latest.and_then(|s| changes(None, s).first().cloned());
        let latest_change = latest
            .zip(history.iter().rev().nth(1))
            .and_then(|(new, old)| changes(Some(old), new).first().cloned());
        let ext = p.native_ext.to_ascii_lowercase();
        let submission = p
            .bundle_id
            .map_or_else(|| format!("pair:{}", p.id), |id| format!("bundle:{id}"));
        cards.push(json!({"pair":p.id,"design":crate::formats::is_design(&ext),"submission":submission,"ext":ext,"has_step":p.step_sha256.is_some(),"discord_user_id":p.discord_user_id,"file":p.native_name,"url":format!("{}/s/{token}",crate::progress_base_url()),"measured_at":latest.map(|s|&s.measured_at),"steps":steps,"milestones":latest.map(milestones).unwrap_or_default(),"now":now,"latest_change":latest_change}));
    }
    Ok((
        [(header::CACHE_CONTROL, "no-store")],
        Json(json!({"cards":cards})),
    )
        .into_response())
}
async fn private_page(
    State(st): State<Arc<AppState>>,
    token: Result<Path<String>, axum::extract::rejection::PathRejection>,
) -> R {
    let Ok(Path(token)) = token else {
        return Ok(StatusCode::NOT_FOUND.into_response());
    };
    let (p, history, links) = {
        let c = st.conn()?;
        let Some(id) = db::progress_token_pair(&c, &token)? else {
            return Ok(StatusCode::NOT_FOUND.into_response());
        };
        let Some(p) = db::progress_pairs(&c)?.into_iter().find(|p| p.id == id) else {
            return Ok(StatusCode::NOT_FOUND.into_response());
        };
        let history = snapshots(&c, id)?;
        let links = db::progress_loss_links(&c)?;
        (p, history, links)
    };
    let mut h = format!(
        "<main class=\"progress-card\"><h1>Your file in Dutchman</h1><h2>{}</h2><p>Received {}</p>",
        esc(&p.native_name),
        date(p.created)
    );
    if p.step_sha256.is_some() {
        h.push_str(&format!(
            "<p>STEP reference: {}</p>",
            esc(p.step_name.as_deref().unwrap_or("step.step"))
        ));
    }
    if let Ok(bytes) =
        tokio::fs::read(st.data_dir.join(format!("pairs/{}/preview.png", p.id))).await
    {
        use base64::Engine;
        h.push_str(&format!("<img class=\"progress-preview\" alt=\"Preview of your file\" src=\"data:image/png;base64,{}\">",base64::engine::general_purpose::STANDARD.encode(bytes)));
    }
    h.push_str("<ol class=\"progress-steps\"><li>✅ Received</li>");
    if let Some(s) = history.last() {
        h.push_str(&format!("<li>{} Opens in Dutchman</li><li>{} Shape matches your STEP <span class=\"muted\">({})</span></li>",if s.steps.opens.ok {"✅"}else{"❌"},if s.steps.step_match.status=="verified" {"✅"}else{"🟡"},esc(&s.steps.step_match.status)));
        if let Some(p) = &s.steps.placements {
            let assumed = unconfirmed(s);
            if p.total == 0 {
                h.push_str("<li>🟡 Nothing to place yet: 0 of 0</li>");
            } else if assumed > 0 {
                h.push_str(&format!(
                    "<li>🔄 {} of {} parts confirmed in place, {} assumed</li>",
                    p.placed.saturating_sub(assumed),
                    p.total,
                    assumed
                ));
            } else {
                h.push_str(&format!(
                    "<li>{} Every part placed: {} of {}</li>",
                    if placements_complete(s) {
                        "✅"
                    } else {
                        "🟡"
                    },
                    p.placed,
                    p.total
                ));
            }
        }
        let f = &s.steps.history;
        h.push_str(&format!("<li>Editable history {} of {}<br><progress value=\"{}\" max=\"{}\" aria-label=\"Editable history\">{} of {}</progress></li><li>{} In a released Dutchman{}</li></ol>",f.rebuilt,f.total,f.rebuilt,f.total.max(1),f.rebuilt,f.total,if s.dutchman.released {"✅"}else{"🟡"},if s.dutchman.released {format!(" ({})",esc(&s.dutchman.version))}else{" — awaiting release".into()}));
        h.push_str("<h2>Features</h2><div class=\"tbl\"><table><thead><tr><th>Feature</th><th>Progress</th></tr></thead><tbody>");
        for f in &s.features {
            let status = match f.status.as_str() {
                "rebuilt" => "✅ rebuilt",
                "geometry" => "🟡 geometry only",
                _ => "❌ not yet",
            };
            h.push_str(&format!(
                "<tr><td>{}<br><span class=\"muted\">{}</span></td><td>{}<br>{}",
                esc(&f.name),
                esc(&kind_label(&f.kind)),
                status,
                esc(&f.reason)
            ));
            let link = f.loss_codes.iter().find_map(|code| {
                links.get(code).or_else(|| {
                    code.split_once('.')
                        .and_then(|(family, _)| links.get(family))
                })
            });
            if let Some(link) = link {
                h.push_str(&format!(
                    " <a href=\"{}\" rel=\"noreferrer\">{}</a>",
                    esc(&link.url),
                    esc(&link.title)
                ));
            }
            h.push_str("</td></tr>");
        }
        h.push_str("</tbody></table></div>");
    } else {
        h.push_str("<li>🟡 Opens in Dutchman — awaiting measurement</li><li>🟡 Shape matches your STEP — awaiting measurement</li><li>Editable history — awaiting measurement<progress value=\"0\" max=\"1\" aria-label=\"Editable history awaiting measurement\"></progress></li><li>🟡 In a released Dutchman — awaiting measurement</li></ol>");
    }
    h.push_str("<h2>Changes</h2><ul>");
    for (i, s) in history.iter().enumerate().rev() {
        for line in dated_changes(i.checked_sub(1).and_then(|n| history.get(n)), s) {
            h.push_str(&format!("<li>{}</li>", esc(&line)));
        }
    }
    if history.is_empty() {
        h.push_str("<li>Waiting for the first measurement.</li>");
    }
    h.push_str("</ul></main>");
    Ok((
        [
            ("X-Robots-Tag", "noindex, nofollow"),
            ("Cache-Control", "private, no-store"),
            ("Referrer-Policy", "no-referrer"),
        ],
        Html(crate::html::progress_page(&h)),
    )
        .into_response())
}
