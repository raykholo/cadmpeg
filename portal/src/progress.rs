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

#[cfg(test)]
mod tests {
    use super::*;

    fn snap() -> Snapshot {
        Snapshot {
            schema: "dutchman.submission-progress/1".into(),
            submission: 1,
            sha256: "a".repeat(64),
            measured_at: "2026-11-18T23:30:00Z".into(),
            trigger: "nightly".into(),
            dutchman: Build {
                version: "0.2.11".into(),
                commit: "0475e435".into(),
                released: false,
            },
            solidcraft: "0.44.1".into(),
            steps: Steps {
                opens: Opens { ok: false },
                converts: Converts {
                    ok: true,
                    mode: "partial_history".into(),
                },
                step_match: Match {
                    status: "partial".into(),
                    has_step: true,
                },
                placements: Some(Placements {
                    placed: 1,
                    total: 29,
                    assumed: 0,
                }),
                history: History {
                    mapped: 4,
                    rebuilt: 0,
                    total: 4,
                },
            },
            features: vec![],
            losses: vec![],
        }
    }

    fn feat(ordinal: u32, kind: &str, status: &str) -> Feature {
        Feature {
            ordinal,
            name: format!("F{ordinal}"),
            kind: kind.into(),
            status: status.into(),
            reason: if status == "rebuilt" { "" } else { "why" }.into(),
            loss_codes: vec![],
        }
    }

    fn json_of(s: &Snapshot) -> serde_json::Value {
        serde_json::to_value(s).unwrap()
    }

    fn check(v: &serde_json::Value) -> Result<Snapshot, String> {
        validate(v.to_string().as_bytes())
    }

    #[test]
    fn iso_time_accepts_and_rejects_exact_forms() {
        for ok in [
            "2026-11-18T23:30:00Z",
            "2026-11-18T23:30:00.123456789Z",
            "2026-11-18T23:30:00+05:30",
            "2026-11-18T23:30:00-00:00",
            "2024-02-29T00:00:00Z",
            "2000-02-29T23:59:59Z",
            "0001-01-01T00:00:00Z",
        ] {
            assert!(iso_time(ok), "{ok}");
        }
        for bad in [
            "",
            "2026-11-18",
            "2026-11-18 23:30:00Z",
            "2026-11-18T23:30:00",
            "2026-11-18T23:30:00z",
            "2026-11-18T24:00:00Z",
            "2026-11-18T23:60:00Z",
            "2026-11-18T23:30:60Z",
            "2026-13-01T00:00:00Z",
            "2026-00-10T00:00:00Z",
            "2026-01-00T00:00:00Z",
            "2026-04-31T00:00:00Z",
            "2026-02-29T00:00:00Z",
            "1900-02-29T00:00:00Z",
            "0000-01-01T00:00:00Z",
            "2026-11-18T23:30:00+24:00",
            "2026-11-18T23:30:00+05:60",
            "2026-11-18T23:30:00.Z",
            "2026-11-18T23:30:00.1234567890Z",
            " 2026-11-18T23:30:00Z",
            "2026-11-18T23:30:00Z\n",
            // Arabic-Indic digits must not pass as digits.
            "٢٠٢٦-11-18T23:30:00Z",
        ] {
            assert!(!iso_time(bad), "{bad:?}");
        }
    }

    #[test]
    fn iso_created_formats_epoch_seconds() {
        assert_eq!(iso_created(0), "1970-01-01T00:00:00Z");
        assert_eq!(iso_created(86_399), "1970-01-01T23:59:59Z");
        assert_eq!(iso_created(86_400), "1970-01-02T00:00:00Z");
        assert_eq!(iso_created(1_700_000_000), "2023-11-14T22:13:20Z");
        assert_eq!(iso_created(-1), "1969-12-31T23:59:59Z");
        assert_eq!(iso_created(-86_400), "1969-12-31T00:00:00Z");
        assert_eq!(iso_created(951_782_400), "2000-02-29T00:00:00Z");
    }

    #[test]
    fn kind_label_words() {
        assert_eq!(kind_label(""), "");
        assert_eq!(kind_label("split_body"), "Split body");
        assert_eq!(kind_label("base-feature"), "Base feature");
        assert_eq!(kind_label("a__b--c"), "A  b  c");
        assert_eq!(kind_label("x"), "X");
        assert_eq!(kind_label("Extrude"), "Extrude");
        assert_eq!(kind_label("éclat_ß"), "Éclat ß");
        assert_eq!(kind_label("ßeta"), "SSeta");
        assert_eq!(kind_label("日本_語"), "日本 語");
        assert_eq!(kind_label("<b>"), "<b>");
    }

    #[test]
    fn bounded_limits_are_exact() {
        let ok = |v: serde_json::Value| bounded(&v, "p");
        assert_eq!(ok(json!("a".repeat(2048))), Ok(()));
        assert_eq!(
            ok(json!("a".repeat(2049))),
            Err("p: string exceeds 2048 bytes".into())
        );
        // The limit counts bytes, not characters: 1025 two-byte characters is 2050 bytes.
        assert_eq!(ok(json!("é".repeat(1024))), Ok(()));
        assert!(ok(json!("é".repeat(1025))).is_err());
        assert_eq!(ok(json!("日本語")), Ok(()));
        assert_eq!(ok(json!("")), Ok(()));
        for c in ["\n", "\t", "\u{0}", "\u{7f}", "\u{85}"] {
            assert_eq!(
                ok(json!(format!("a{c}b"))),
                Err("p: control characters".into())
            );
        }
        assert_eq!(ok(json!(vec![0; 5000])), Ok(()));
        assert_eq!(
            ok(json!(vec![0; 5001])),
            Err("p: list exceeds 5000 entries".into())
        );
        assert_eq!(
            ok(json!({"a":["x","y\u{1}"]})),
            Err("p.a[1]: control characters".into())
        );
        let key = "k".repeat(257);
        let mut o = serde_json::Map::new();
        o.insert(key.clone(), json!(1));
        assert_eq!(
            bounded(&serde_json::Value::Object(o), "p"),
            Err(format!("p.{key}: key exceeds 256 bytes"))
        );
        let mut o = serde_json::Map::new();
        o.insert("k".repeat(256), json!(1));
        assert_eq!(bounded(&serde_json::Value::Object(o), "p"), Ok(()));
        let big: serde_json::Map<String, serde_json::Value> =
            (0..5001).map(|i| (i.to_string(), json!(0))).collect();
        assert_eq!(
            bounded(&serde_json::Value::Object(big), "p"),
            Err("p: object exceeds 5000 entries".into())
        );
        assert_eq!(ok(json!(null)), Ok(()));
        assert_eq!(ok(json!(1e308)), Ok(()));
    }

    #[test]
    fn validate_accepts_minimal_and_roundtrips() {
        let mut s = snap();
        s.steps.placements = None;
        let again = check(&json_of(&s)).unwrap();
        assert_eq!(json_of(&again), json_of(&s));
        assert!(again.features.is_empty() && again.losses.is_empty());
        assert!(again.steps.placements.is_none());
    }

    #[test]
    fn validate_required_and_unknown_fields() {
        let base = json_of(&snap());
        for key in [
            "schema",
            "submission",
            "sha256",
            "measured_at",
            "trigger",
            "dutchman",
            "solidcraft",
            "steps",
            "features",
            "losses",
        ] {
            let mut v = base.clone();
            v.as_object_mut().unwrap().remove(key);
            let e = check(&v).unwrap_err();
            assert!(e.starts_with("invalid field"), "{key}: {e}");
            assert!(e.contains(key), "{key}: {e}");
        }
        let mut v = base.clone();
        v["extra"] = json!(1);
        assert!(check(&v).unwrap_err().contains("extra"));
        let mut v = base.clone();
        v["steps"]["history"]["extra"] = json!(1);
        assert!(check(&v).unwrap_err().contains("steps.history.extra"));
        // placements may be absent or null, but not partial.
        let mut v = base.clone();
        v["steps"]["placements"] = json!(null);
        assert!(check(&v).unwrap().steps.placements.is_none());
        v["steps"]["placements"] = json!({"placed":1,"total":2});
        assert!(check(&v).unwrap_err().contains("steps.placements"));
    }

    #[test]
    fn validate_number_edges() {
        let base = json_of(&snap());
        let set = |p: &str, x: serde_json::Value| {
            let mut v = base.clone();
            *v.pointer_mut(p).unwrap() = x;
            check(&v)
        };
        assert_eq!(set("/submission", json!(0)).unwrap_err(), "invalid submission: must be positive");
        assert_eq!(set("/submission", json!(-5)).unwrap_err(), "invalid submission: must be positive");
        assert_eq!(set("/submission", json!(i64::MAX)).unwrap().submission, i64::MAX);
        assert!(set("/submission", json!(u64::MAX)).is_err());
        assert!(set("/submission", json!(1.5)).is_err());
        assert!(set("/submission", json!(null)).is_err());
        // u32 counts: the maximum is accepted, one more is rejected, negatives too.
        let max = u64::from(u32::MAX);
        let mut v = base.clone();
        v["steps"]["history"] = json!({"mapped":max,"rebuilt":max,"total":max});
        v["steps"]["placements"] = json!({"placed":max,"total":max,"assumed":max});
        let s = check(&v).unwrap();
        assert_eq!(s.steps.history.total, u32::MAX);
        v["steps"]["history"]["total"] = json!(max + 1);
        assert!(check(&v).is_err());
        let mut v = base.clone();
        v["steps"]["history"]["rebuilt"] = json!(-1);
        assert!(check(&v).is_err());
        // Zero counts are valid.
        let mut v = base.clone();
        v["steps"]["history"] = json!({"mapped":0,"rebuilt":0,"total":0});
        v["steps"]["placements"] = json!({"placed":0,"total":0,"assumed":0});
        assert!(check(&v).is_ok());
        // Each count over its total is named.
        for (p, f) in [
            ("/steps/history/rebuilt", "steps.history.rebuilt"),
            ("/steps/history/mapped", "steps.history.mapped"),
            ("/steps/placements/placed", "steps.placements.placed"),
            ("/steps/placements/assumed", "steps.placements.assumed"),
        ] {
            let total = if p.contains("history") { 4 } else { 29 };
            assert_eq!(
                set(p, json!(total + 1)).unwrap_err(),
                format!("invalid {f}: exceeds total")
            );
            assert!(set(p, json!(total)).is_ok(), "{p}");
        }
        // Loss counts are unconstrained apart from u32.
        let mut v = base.clone();
        v["losses"] = json!([{"code":"x","count":0},{"code":"y","count":u32::MAX}]);
        assert_eq!(check(&v).unwrap().losses[1].count, u32::MAX);
        v["losses"] = json!([{"code":"x","count":max + 1}]);
        assert!(check(&v).is_err());
    }

    #[test]
    fn validate_text_fields() {
        let base = json_of(&snap());
        let set = |p: &str, x: serde_json::Value| {
            let mut v = base.clone();
            *v.pointer_mut(p).unwrap() = x;
            check(&v)
        };
        assert_eq!(set("/schema", json!("dutchman.submission-progress/2")).unwrap_err(), "unsupported schema");
        assert_eq!(set("/trigger", json!("Nightly")).unwrap_err(), "invalid trigger");
        for t in ["nightly", "main-merge", "release", "rc"] {
            assert!(set("/trigger", json!(t)).is_ok());
        }
        assert_eq!(set("/steps/converts/mode", json!("")).unwrap_err(), "invalid steps.converts.mode");
        for m in ["partial_history", "full_history", "geometry_only", "failed"] {
            assert!(set("/steps/converts/mode", json!(m)).is_ok());
        }
        assert_eq!(set("/steps/step_match/status", json!("ok")).unwrap_err(), "invalid steps.step_match.status");
        for m in ["verified", "partial", "mismatch", "not_checked"] {
            assert!(set("/steps/step_match/status", json!(m)).is_ok());
        }
        assert_eq!(set("/dutchman/version", json!("")).unwrap_err(), "invalid dutchman.version: is empty");
        assert_eq!(set("/dutchman/commit", json!("")).unwrap_err(), "invalid dutchman.commit: is empty");
        assert_eq!(
            set("/sha256", json!("a".repeat(63))).unwrap_err(),
            "invalid sha256: expected 64 hexadecimal characters"
        );
        assert!(set("/sha256", json!("A".repeat(64))).is_ok());
        assert!(set("/sha256", json!("é".repeat(32))).is_err());
        assert_eq!(set("/measured_at", json!("yesterday")).unwrap_err(), "invalid measured_at");
        // An empty solidcraft string and a unicode version are tolerated.
        assert!(set("/solidcraft", json!("")).is_ok());
        assert_eq!(set("/dutchman/version", json!("0.2.11-β")).unwrap().dutchman.version, "0.2.11-β");
        assert!(validate(b"").unwrap_err() == "invalid JSON");
        assert!(validate(b"[]").unwrap_err().starts_with("invalid field"));
        assert!(validate(b"null").is_err());
        assert!(validate(&[0xff, 0xfe]).is_err());
        assert_eq!(validate(&vec![b' '; MAX_BODY + 1]).unwrap_err(), "snapshot exceeds 2 MiB");
    }

    #[test]
    fn validate_feature_rules_name_the_index() {
        let mut s = snap();
        s.features = vec![feat(1, "extrude", "rebuilt"), feat(2, "sketch", "blocked")];
        assert!(check(&json_of(&s)).is_ok());
        type FeatureCase = (&'static str, fn(&mut Vec<Feature>));
        let cases: [FeatureCase; 7] = [
            ("ordinal is duplicated", |f| f[1].ordinal = 1),
            ("name is empty", |f| f[1].name.clear()),
            ("kind is empty", |f| f[1].kind.clear()),
            ("loss_codes exceeds 64 entries", |f| {
                f[1].loss_codes = vec!["c".into(); 65]
            }),
            ("status is unsupported", |f| f[1].status = "done".into()),
            ("status is unsupported", |f| f[1].status = "Rebuilt".into()),
            ("reason must be empty for rebuilt status", |f| {
                f[1].status = "rebuilt".into()
            }),
        ];
        for (reason, edit) in cases {
            let mut t = s.clone();
            edit(&mut t.features);
            assert_eq!(
                check(&json_of(&t)).unwrap_err(),
                format!("invalid feature: {reason} at index 1")
            );
        }
        let mut t = s.clone();
        t.features[1].loss_codes = vec!["c".into(); 64];
        assert!(check(&json_of(&t)).is_ok());
        // Unicode names and reasons pass through untouched; ordinals may be 0 and unsorted.
        let mut t = s.clone();
        t.features = vec![feat(7, "extrude", "rebuilt"), feat(0, "sketch", "geometry")];
        t.features[0].name = "押し出し 🔩".into();
        t.features[1].reason = "ジオメトリのみ".into();
        let back = check(&json_of(&t)).unwrap();
        assert_eq!(back.features[0].name, "押し出し 🔩");
        assert_eq!(back.features[1].reason, "ジオメトリのみ");
        // A rebuilt feature with a reason, geometry with none: only the first is invalid.
        let mut t = s.clone();
        t.features[1] = feat(2, "sketch", "geometry");
        t.features[1].reason.clear();
        assert!(check(&json_of(&t)).is_ok());
        let mut t = s.clone();
        t.features = vec![feat(1, "x", "blocked"); 5001];
        assert!(check(&json_of(&t)).unwrap_err().contains("list exceeds 5000"));
        // Index is where the first problem sits, not the last.
        let mut t = s.clone();
        t.features = vec![feat(1, "a", "blocked"), feat(2, "", "blocked"), feat(2, "b", "blocked")];
        assert_eq!(
            check(&json_of(&t)).unwrap_err(),
            "invalid feature: kind is empty at index 1"
        );
    }

    #[test]
    fn milestones_every_branch() {
        let mut s = snap();
        assert!(milestones(&s).is_empty());
        s.steps.step_match.status = "verified".into();
        assert_eq!(milestones(&s), ["shape"]);
        s.dutchman.released = true;
        assert_eq!(milestones(&s), ["shape", "released"]);
        // History thresholds are inclusive and exact.
        let mut h = snap();
        for (rebuilt, total, expected) in [
            (0, 0, 0),
            (1, 4, 1),
            (49, 100, 1),
            (50, 100, 2),
            (74, 100, 2),
            (75, 100, 3),
            (99, 100, 3),
            (100, 100, 4),
            (1, 1, 4),
            (0, 1, 0),
        ] {
            h.steps.history.rebuilt = rebuilt;
            h.steps.history.total = total;
            assert_eq!(
                milestones(&h).len(),
                expected,
                "{rebuilt}/{total}: {:?}",
                milestones(&h)
            );
        }
        // Very large counts do not overflow the percentage arithmetic.
        h.steps.history = History {
            mapped: u32::MAX,
            rebuilt: u32::MAX,
            total: u32::MAX,
        };
        assert_eq!(
            milestones(&h),
            ["history25", "history50", "history75", "history100"]
        );
        h.steps.history.rebuilt = u32::MAX - 1;
        assert_eq!(milestones(&h), ["history25", "history50", "history75"]);
        h.steps.history.rebuilt = u32::MAX / 4;
        assert!(milestones(&h).is_empty());
        h.steps.history.rebuilt = u32::MAX / 4 + 1;
        assert_eq!(milestones(&h), ["history25"]);
    }

    #[test]
    fn placements_need_every_part_and_no_unconfirmed_assumption() {
        let mut s = snap();
        let set = |s: &mut Snapshot, placed, total, assumed| {
            s.steps.placements = Some(Placements { placed, total, assumed });
        };
        set(&mut s, 29, 29, 0);
        assert!(placements_complete(&s));
        assert_eq!(unconfirmed(&s), 0);
        set(&mut s, 29, 29, 3);
        assert!(!placements_complete(&s));
        assert_eq!(unconfirmed(&s), 3);
        s.steps.step_match.status = "verified".into();
        assert_eq!(unconfirmed(&s), 0);
        assert!(placements_complete(&s));
        set(&mut s, 28, 29, 0);
        assert!(!placements_complete(&s));
        s.steps.placements = None;
        assert_eq!(unconfirmed(&s), 0);
        assert!(!placements_complete(&s));
        // No parts at all is not "every part placed".
        set(&mut s, 0, 0, 0);
        assert!(!placements_complete(&s));
        assert!(!milestones(&s).contains(&"placed"));
        set(&mut s, u32::MAX, u32::MAX, 0);
        assert!(placements_complete(&s));
        assert!(milestones(&s).contains(&"placed"));
    }

    #[test]
    fn changes_first_measurement_and_unchanged() {
        let s = snap();
        assert!(changes(None, &s).is_empty());
        assert!(changes(Some(&s), &s).is_empty());
        assert!(dated_changes(None, &s).is_empty());
        let mut a = snap();
        a.features = vec![feat(1, "split_body", "rebuilt")];
        assert_eq!(changes(None, &a), ["Now: 1 feature rebuilds: Split body"]);
        assert_eq!(
            dated_changes(None, &a),
            ["2026-11-18T23:30:00Z: Now: 1 feature rebuilds: Split body"]
        );
        assert!(changes(Some(&a), &a).is_empty());
    }

    #[test]
    fn changes_group_kinds_sorted_with_counts() {
        let old = snap();
        let mut new = snap();
        new.features = vec![
            feat(1, "split_body", "rebuilt"),
            feat(2, "extrude", "rebuilt"),
            feat(3, "split_body", "rebuilt"),
            feat(4, "chamfer", "geometry"),
            feat(5, "日本", "rebuilt"),
            feat(6, "extrude", "rebuilt"),
            feat(7, "extrude", "rebuilt"),
        ];
        assert_eq!(
            changes(Some(&old), &new),
            ["6 more features rebuild: Extrude ×3, Split body ×2, 日本"]
        );
        // A feature that was rebuilt at the same ordinal and kind is not new.
        let mut next = new.clone();
        next.features.push(feat(8, "fillet", "rebuilt"));
        assert_eq!(changes(Some(&new), &next), ["1 more feature rebuilds: Fillet"]);
        // Same ordinal but a different kind counts as a new rebuilt feature.
        let mut kind = new.clone();
        kind.features[0].kind = "fillet".into();
        assert_eq!(changes(Some(&new), &kind), ["1 more feature rebuilds: Fillet"]);
        // Going back to geometry announces nothing.
        let mut back = new.clone();
        back.features[0].status = "geometry".into();
        assert!(changes(Some(&new), &back).is_empty());
        // Many features: the count is exact.
        let mut many = snap();
        many.features = (1..=5000).map(|i| feat(i, "sketch", "rebuilt")).collect();
        assert_eq!(
            changes(Some(&old), &many),
            ["5000 more features rebuild: Sketch ×5000"]
        );
    }

    #[test]
    fn changes_release_and_step_lines() {
        let old = snap();
        let mut new = snap();
        new.steps.opens.ok = true;
        new.steps.step_match.status = "verified".into();
        new.dutchman.released = true;
        assert_eq!(
            changes(Some(&old), &new),
            [
                "Now opens in Dutchman",
                "Shape now matches your STEP",
                "Now in Dutchman 0.2.11"
            ]
        );
        assert_eq!(changes(None, &new), changes(Some(&old), &new));
        // Losing a state announces nothing; regaining it announces again.
        assert!(changes(Some(&new), &old).is_empty());
        // A new released version is announced even when released before.
        let mut v2 = new.clone();
        v2.dutchman.version = "ß-9".into();
        assert_eq!(changes(Some(&new), &v2), ["Now in Dutchman ß-9"]);
        // Unreleased to unreleased with a new version: nothing.
        let mut u = snap();
        u.dutchman.version = "9".into();
        assert!(changes(Some(&old), &u).is_empty());
    }

    #[test]
    fn changes_all_parts_placed_line() {
        let mut old = snap();
        let mut new = snap();
        let set = |s: &mut Snapshot, placed, total, assumed| {
            s.steps.placements = Some(Placements { placed, total, assumed });
        };
        set(&mut new, 29, 29, 0);
        assert_eq!(changes(Some(&old), &new), ["All 29 parts placed"]);
        assert_eq!(changes(None, &new), ["All 29 parts placed"]);
        // The total changed while still complete: announced again.
        set(&mut old, 30, 30, 0);
        assert_eq!(changes(Some(&old), &new), ["All 29 parts placed"]);
        set(&mut old, 29, 29, 0);
        assert!(changes(Some(&old), &new).is_empty());
        // Zero parts: nothing to announce, now or earlier.
        set(&mut new, 0, 0, 0);
        assert!(changes(Some(&snap()), &new).is_empty());
        assert!(changes(None, &new).is_empty());
        // Assumed parts are not announced until confirmed.
        set(&mut new, 29, 29, 2);
        assert!(changes(Some(&snap()), &new).is_empty());
        new.steps.step_match.status = "verified".into();
        assert_eq!(
            changes(Some(&snap()), &new),
            ["Shape now matches your STEP", "All 29 parts placed"]
        );
        set(&mut new, u32::MAX, u32::MAX, 0);
        assert_eq!(
            changes(Some(&snap()), &new),
            [
                "Shape now matches your STEP".to_string(),
                format!("All {} parts placed", u32::MAX)
            ]
        );
    }

    #[test]
    fn dated_changes_prefix_every_line_with_the_new_date() {
        let old = snap();
        let mut new = snap();
        new.measured_at = "2026-12-01T08:00:00+02:00".into();
        new.steps.opens.ok = true;
        new.features = vec![feat(1, "x", "rebuilt")];
        assert_eq!(
            dated_changes(Some(&old), &new),
            [
                "2026-12-01T08:00:00+02:00: 1 more feature rebuilds: X",
                "2026-12-01T08:00:00+02:00: Now opens in Dutchman"
            ]
        );
    }

    #[test]
    fn worker_error_body_is_json() {
        let r = worker_error(StatusCode::CONFLICT, "sha256 differs");
        assert_eq!(r.status(), StatusCode::CONFLICT);
        assert_eq!(r.headers()[header::CONTENT_TYPE], "application/json");
    }

    async fn body_of(r: Response) -> String {
        String::from_utf8(to_bytes(r.into_body(), 1 << 20).await.unwrap().to_vec()).unwrap()
    }

    #[tokio::test]
    async fn worker_response_rewrites_plain_failures_as_json() {
        // Success and JSON failures pass through unchanged.
        let ok = worker_response((StatusCode::NO_CONTENT, "").into_response()).await;
        assert_eq!(ok.status(), StatusCode::NO_CONTENT);
        let json_err = worker_error(StatusCode::NOT_FOUND, "not found");
        let r = worker_response(json_err).await;
        assert_eq!(r.status(), StatusCode::NOT_FOUND);
        assert_eq!(body_of(r).await, r#"{"error":"not found"}"#);
        // A plain-text rejection becomes JSON carrying its text.
        let r = worker_response((StatusCode::PAYLOAD_TOO_LARGE, "too big").into_response()).await;
        assert_eq!(r.status(), StatusCode::PAYLOAD_TOO_LARGE);
        assert_eq!(r.headers()[header::CONTENT_TYPE], "application/json");
        assert_eq!(body_of(r).await, r#"{"error":"too big"}"#);
        // An empty body falls back to the status text.
        let r = worker_response(StatusCode::METHOD_NOT_ALLOWED.into_response()).await;
        assert_eq!(body_of(r).await, r#"{"error":"Method Not Allowed"}"#);
        // Non-UTF-8 text falls back too, and the stale length is dropped.
        let mut raw = (StatusCode::BAD_REQUEST, vec![0xffu8, 0xfe]).into_response();
        raw.headers_mut()
            .insert(header::CONTENT_LENGTH, header::HeaderValue::from_static("2"));
        let r = worker_response(raw).await;
        assert!(r.headers().get(header::CONTENT_LENGTH).is_none());
        assert_eq!(body_of(r).await, r#"{"error":"Bad Request"}"#);
        // A body past 8192 bytes is not echoed.
        let r = worker_response((StatusCode::BAD_REQUEST, "x".repeat(9000)).into_response()).await;
        assert_eq!(body_of(r).await, r#"{"error":"Bad Request"}"#);
        // Unicode text survives.
        let r = worker_response((StatusCode::BAD_REQUEST, "ファイル").into_response()).await;
        assert_eq!(body_of(r).await, r#"{"error":"ファイル"}"#);
    }

    #[test]
    fn worker_error_wrapper_maps_status_and_reason() {
        let r = WorkerError(AppError(StatusCode::BAD_REQUEST, "nope".into())).into_response();
        assert_eq!(r.status(), StatusCode::BAD_REQUEST);
        let r = WorkerError::from(String::from("boom")).into_response();
        assert!(r.status().is_client_error() || r.status().is_server_error());
    }
}
