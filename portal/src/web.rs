//! HTTP handlers: the volunteer flow and the admin pages.

use crate::ai::{self, Ai};
use crate::booklet::Booklet;
use crate::check::{self, Expect, ExpectFile, Measured, Outcome, Tools, Verdict};
use crate::db::{self, Question, Redo, Upload, Volunteer};
use crate::html::{ago, date, esc, esc_lines, page, page_with, strip_tags};
use crate::steps::{self, App, Kind, Step};
use axum::extract::{DefaultBodyLimit, Multipart, Path, Query, State};
use axum::http::{header, StatusCode};
mod builder;
pub use builder::{move_batch, refile_pairs, rerecord_batch, RefileArgs};
mod bulk;
mod remeasure;
pub use remeasure::remeasure;
mod recipes;
mod scoreboard;
use axum::response::{Html, IntoResponse, Redirect, Response};
use axum::routing::{get, post};
use axum::{Form, Json, Router};
use rusqlite::Connection;
use serde::{Deserialize, Serialize};
use sha2::{Digest, Sha256};
use std::collections::{BTreeMap, HashMap, HashSet};
use std::path::PathBuf;
use std::sync::{Arc, Mutex, MutexGuard, RwLock};
use std::time::SystemTime;

pub const MAX_CAD_BYTES: usize = 50 * 1024 * 1024;
pub const MAX_SHOT_BYTES: usize = 8 * 1024 * 1024;
/// Everything one volunteer may store with us (files they send again count too).
pub const MAX_BYTES_PER_VOLUNTEER: i64 = 5 * 1024 * 1024 * 1024;
/// Automatic checks that may run at once.
pub const MAX_CHECKS: usize = 2;
const MAX_TEXT: usize = 4000;

pub struct Content {
    pub booklet: Booklet,
    pub expect: HashMap<String, Expect>,
    pub revisions: crate::changes::History,
    stamp: (Option<SystemTime>, Option<SystemTime>),
}

pub struct AppState {
    pub db: Mutex<Connection>,
    pub booklet_path: PathBuf,
    pub expect_path: PathBuf,
    pub content: RwLock<Arc<Content>>,
    pub data_dir: PathBuf,
    pub tools: Tools,
    pub ai: Option<Ai>,
    pub bot: Option<Bot>,
    pub check_token: Option<String>,
    pub large_check_token: Option<String>,
    pub owner_logins: Vec<String>,
    #[cfg(test)]
    pub pair_inspector: Option<crate::pairs::Inspector>,
    pub admin_token: String,
    /// Limits how many automatic checks run at once (each decodes a CAD file).
    pub checks: tokio::sync::Semaphore,
    /// Run with one line ("intercom: <handle> sent a message (thread N)") when a volunteer
    /// writes on the intercom, to wake whoever answers. Never given the message itself.
    pub wake_cmd: Option<PathBuf>,
    /// When each thread last woke someone, so a burst of messages wakes once.
    pub last_wake: Mutex<HashMap<i64, std::time::Instant>>,
    pub report_reads: Mutex<std::collections::VecDeque<std::time::Instant>>,
}

pub struct Bot {
    token: String,
    ping_url: Option<reqwest::Url>,
    client: reqwest::Client,
}

impl Bot {
    pub fn from_env() -> Result<Option<Self>, String> {
        Self::configured(
            std::env::var("FIXTURE_BOT_TOKEN").ok(),
            std::env::var("FIXTURE_BOT_PING_URL").ok(),
        )
    }

    fn configured(token: Option<String>, ping_url: Option<String>) -> Result<Option<Self>, String> {
        let Some(token) = token.filter(|t| !t.is_empty()) else {
            return Ok(None);
        };
        let ping_url = ping_url
            .filter(|u| !u.is_empty())
            .map(|u| {
                reqwest::Url::parse(&u)
                    .ok()
                    .filter(|u| u.scheme() == "https" && u.host_str().is_some())
                    .ok_or("FIXTURE_BOT_PING_URL must be an https URL".to_string())
            })
            .transpose()?;
        let client = reqwest::Client::builder()
            .redirect(reqwest::redirect::Policy::none())
            .timeout(std::time::Duration::from_secs(5))
            .build()
            .map_err(|e| format!("bot client: {e}"))?;
        Ok(Some(Self {
            token,
            ping_url,
            client,
        }))
    }

    fn authorized(&self, headers: &axum::http::HeaderMap) -> bool {
        use subtle::ConstantTimeEq;
        let supplied = headers
            .get(header::AUTHORIZATION)
            .and_then(|h| h.to_str().ok())
            .and_then(|h| h.strip_prefix("Bearer "))
            .unwrap_or("");
        // Fixed-size digests keep the comparison independent of the token's length.
        Sha256::digest(supplied.as_bytes())
            .ct_eq(&Sha256::digest(self.token.as_bytes()))
            .into()
    }

    pub fn ping_started(
        &self,
        c: &Connection,
        id: i64,
    ) -> db::Res<Option<tokio::task::JoinHandle<()>>> {
        let Some(url) = self.ping_url.clone() else {
            return Ok(None);
        };
        let Some(username) = db::claim_started_ping(c, id)? else {
            return Ok(None);
        };
        let client = self.client.clone();
        let token = self.token.clone();
        Ok(Some(tokio::spawn(async move {
            let result = client
                .post(url)
                .bearer_auth(token)
                .json(&serde_json::json!({"event": "started", "discord_username": username}))
                .send()
                .await
                .and_then(|r| r.error_for_status());
            if let Err(e) = result {
                eprintln!("bot started ping: {}", e.without_url());
            }
        })))
    }
}

async fn bot_roster(State(st): St) -> R {
    let c = st.conn()?;
    let mut volunteers: Vec<_> = db::volunteers(&c)?.into_iter()
        .filter_map(|v| {
            let started = v.started();
            v.discord_username.map(|username| serde_json::json!({
                "discord_username": username, "discord_user_id": v.discord_user_id, "started": started,
            }))
        }).collect();
    volunteers.sort_by(|a, b| {
        a["discord_username"]
            .as_str()
            .cmp(&b["discord_username"].as_str())
    });
    Ok((
        [(header::CACHE_CONTROL, "no-store")],
        Json(serde_json::json!({"volunteers": volunteers})),
    )
        .into_response())
}

async fn bot_scoreboard(State(st): St) -> R {
    let c = st.conn()?;
    let content = st.content();
    let coverage = coverage_data(&c, &content.booklet)?;
    Ok((
        [(header::CACHE_CONTROL, "no-store")],
        Json(coverage.scoreboard),
    )
        .into_response())
}

/// Every volunteer with uploads, for the opt-in leaderboard: recipes made (each step whose
/// latest file is not an unresolved mismatch, so files checked by hand count), recipes checked
/// (latest file matched or was accepted), files sent, recipes made in the last 7 days, the
/// programs they made files in (most files first), and whether they chose to be shown.
/// Dutchy shows names only for `shown` volunteers; the rest are counted, never named.
/// `designs` counts the test designs each person sent through /upload, a DM, or a shared link
/// (intake pairs that aren't test pairs), each file once by content; people with designs but
/// no portal login get a row of their own, keyed by Discord id.
async fn bot_leaderboard(State(st): St) -> R {
    let c = st.conn()?;
    let tests: Vec<String> = format!(
        "demo,newbie-preview,ray-test,{}",
        db::setting(&c, "test_accounts")?.unwrap_or_default()
    )
    .split(',')
    .map(str::to_string)
    .collect();
    let (vols, ups) = db::leaderboard_rows(&c)?;
    // One person, one row: a design sent from Discord belongs to the volunteer with that
    // Discord id when there is one. The first sender of a file gets the credit.
    let mut seen = HashSet::new();
    let mut designs: HashMap<i64, usize> = HashMap::new();
    let mut outsiders: Vec<(String, Option<String>, usize)> = Vec::new();
    for (vid, user_id, username, sha) in db::leaderboard_designs(&c)? {
        if !seen.insert(sha) {
            continue;
        }
        let owner = vid.or_else(|| {
            vols.iter()
                .find(|v| v.3.is_some() && v.3 == user_id)
                .map(|v| v.0)
        });
        match (owner, user_id) {
            (Some(v), _) => *designs.entry(v).or_default() += 1,
            (None, Some(id)) => match outsiders.iter_mut().find(|o| o.0 == id) {
                Some(o) => {
                    o.2 += 1;
                    if o.1.is_none() {
                        o.1 = username;
                    }
                }
                None => outsiders.push((id, username, 1)),
            },
            (None, None) => {}
        }
    }
    let week_ago = db::now() - 7 * 86400;
    let mut rows = Vec::new();
    for (id, handle, username, user_id, shown) in vols {
        let mine: Vec<_> = ups.iter().filter(|u| u.0 == id).collect();
        let designed = designs.get(&id).copied().unwrap_or(0);
        if mine.is_empty() && designed == 0 {
            continue;
        }
        // Uploads are oldest first, so the last one per step is its latest try.
        let latest = |before: i64| {
            let mut by_step: HashMap<&str, (&str, bool)> = HashMap::new();
            for u in mine.iter().filter(|u| u.4 < before) {
                by_step.insert(u.1.as_str(), (u.2.as_str(), u.3));
            }
            by_step
        };
        let made_in = |m: &HashMap<&str, (&str, bool)>| -> HashSet<String> {
            m.iter()
                .filter(|(_, (v, kept))| *v != "mismatch" || *kept)
                .map(|(k, _)| k.to_string())
                .collect()
        };
        let now = latest(i64::MAX);
        let made = made_in(&now);
        let checked = now
            .values()
            .filter(|(v, kept)| *v == "match" || *kept)
            .count();
        let before = made_in(&latest(week_ago));
        let mut programs: Vec<(String, usize)> = Vec::new();
        for u in &mine {
            let Some(label) = Step::parse(&u.1).map(|s| s.app.label()) else {
                continue;
            };
            match programs.iter_mut().find(|(l, _)| *l == label) {
                Some((_, n)) => *n += 1,
                None => programs.push((label, 1)),
            }
        }
        programs.sort_by(|a, b| b.1.cmp(&a.1).then_with(|| a.0.cmp(&b.0)));
        rows.push(serde_json::json!({
            "discord_username": username,
            "discord_user_id": user_id,
            "portal_login": handle,
            "shown": shown,
            "made": made.len(),
            "checked": checked,
            "files": mine.len(),
            "week": made.difference(&before).count(),
            "programs": programs.into_iter().map(|p| p.0).collect::<Vec<_>>(),
            "designs": designed,
            "is_test": tests.contains(&handle),
        }));
    }
    for (user_id, username, n) in outsiders {
        rows.push(serde_json::json!({
            "discord_username": username,
            "discord_user_id": user_id,
            "portal_login": null,
            "shown": false,
            "made": 0,
            "checked": 0,
            "files": 0,
            "week": 0,
            "programs": [],
            "designs": n,
            "is_test": false,
        }));
    }
    Ok((
        [(header::CACHE_CONTROL, "no-store")],
        Json(serde_json::json!({"volunteers": rows})),
    )
        .into_response())
}

#[derive(Deserialize)]
struct BoardConsent {
    discord_user_id: String,
    show: bool,
}

/// A volunteer's own choice from Discord: 200 with their portal login, or 404 when nobody in
/// the portal has that Discord id.
async fn bot_leaderboard_consent(State(st): St, req: axum::extract::Request) -> R {
    let bytes = axum::body::to_bytes(req.into_body(), 1024)
        .await
        .map_err(|_| bad("Invalid consent body."))?;
    let b: BoardConsent =
        serde_json::from_slice(&bytes).map_err(|_| bad("Invalid consent body."))?;
    if !(17..=20).contains(&b.discord_user_id.len())
        || !b.discord_user_id.bytes().all(|x| x.is_ascii_digit())
    {
        return Err(bad("Invalid Discord user id."));
    }
    match db::set_leaderboard(&*st.conn()?, &b.discord_user_id, b.show)? {
        Some(handle) => {
            Ok(Json(serde_json::json!({"portal_login": handle, "shown": b.show})).into_response())
        }
        None => Ok(StatusCode::NOT_FOUND.into_response()),
    }
}

#[derive(Deserialize)]
struct UploadsQuery {
    after: Option<i64>,
    before: Option<i64>,
    limit: Option<i64>,
}

/// Volunteer uploads for the team dashboard, newest first: display fields only, no file bytes,
/// paths, tokens, or notes. `admin_path` is relative to the admin root, which stays secret.
async fn bot_uploads(State(st): St, Query(q): Query<UploadsQuery>) -> R {
    let c = st.conn()?;
    let tests = format!(
        "demo,newbie-preview,ray-test,{}",
        db::setting(&c, "test_accounts")?.unwrap_or_default()
    );
    let mut s = c
        .prepare(
            "SELECT u.id, strftime('%Y-%m-%dT%H:%M:%SZ', u.created, 'unixepoch'), v.handle,
                    v.discord_username, u.step, u.original_name, u.size, u.verdict, u.kept,
                    u.booklet, u.app_version,
                    instr(',' || ?4 || ',', ',' || v.handle || ',') > 0
             FROM uploads u JOIN volunteers v ON v.id = u.volunteer_id
             WHERE u.id > ?1 AND u.id < ?2 ORDER BY u.id DESC LIMIT ?3",
        )
        .map_err(|x| x.to_string())?;
    let limit = q.limit.unwrap_or(50).clamp(1, 100);
    let rows = s
        .query_map(
            rusqlite::params![
                q.after.unwrap_or(0),
                q.before.unwrap_or(i64::MAX),
                limit,
                tests
            ],
            |r| {
                let handle: String = r.get(2)?;
                let step: String = r.get(4)?;
                let verdict: String = r.get(7)?;
                let stated: Option<String> = r.get(10)?;
                let parsed = Step::parse(&step);
                let program = parsed.as_ref().map(|s| s.app.label());
                Ok(serde_json::json!({
                    "id": r.get::<_, i64>(0)?,
                    "uploaded_at": r.get::<_, String>(1)?,
                    "portal_login": handle,
                    "discord_username": r.get::<_, Option<String>>(3)?,
                    "program": program,
                    "version": upload_version(parsed.as_ref(), stated.as_deref()),
                    "recipe": parsed.as_ref().map(Step::file_id),
                    "booklet": r.get::<_, Option<String>>(9)?,
                    "file_name": r.get::<_, String>(5)?,
                    "size": r.get::<_, i64>(6)?,
                    "check": match verdict.as_str() {
                        "match" | "mismatch" | "not_needed" | "sample" => verdict.as_str(),
                        _ => "pending",
                    },
                    "checked_on": null,
                    "accepted": r.get::<_, bool>(8)?,
                    "admin_path": format!("v/{handle}"),
                    "is_test": r.get::<_, bool>(11)?,
                }))
            },
        )
        .map_err(|x| x.to_string())?
        .collect::<Result<Vec<_>, _>>()
        .map_err(|x| x.to_string())?;
    Ok((
        [(header::CACHE_CONTROL, "no-store")],
        Json(serde_json::json!({"uploads": rows})),
    )
        .into_response())
}

/// "Inventor 2027.1" from the flow and the version the volunteer typed ("Inventor 2027
/// (2027.1)"); the typed text as given when it has no release in brackets.
fn upload_version(step: Option<&Step>, stated: Option<&str>) -> Option<String> {
    let release = stated
        .and_then(|t| t.rsplit_once('(')?.1.strip_suffix(')'))
        .map(str::trim)
        .filter(|r| r.starts_with(|ch: char| ch.is_ascii_digit()));
    match (step, release, stated) {
        (Some(s), Some(r), _) => Some(format!("{} {r}", s.app.kind.label())),
        (_, _, Some(t)) if !t.trim().is_empty() => Some(t.trim().to_string()),
        (Some(s), _, _) => Some(s.app.label()),
        _ => None,
    }
}

#[derive(Deserialize)]
struct DiscordMatch {
    discord_username: String,
    discord_user_id: String,
}

async fn bot_match(State(st): St, req: axum::extract::Request) -> R {
    // Read after authentication, with a hard limit even for a streamed body.
    let bytes = axum::body::to_bytes(req.into_body(), 1024)
        .await
        .map_err(|_| bad("Invalid match body."))?;
    let m: DiscordMatch = serde_json::from_slice(&bytes).map_err(|_| bad("Invalid match body."))?;
    if !(17..=20).contains(&m.discord_user_id.len())
        || !m.discord_user_id.bytes().all(|b| b.is_ascii_digit())
    {
        return Err(bad("Invalid Discord user id."));
    }
    let c = st.conn()?;
    let code = match db::match_discord(&c, &m.discord_username, &m.discord_user_id)? {
        Some(true) => StatusCode::NO_CONTENT,
        Some(false) => StatusCode::CONFLICT,
        None => StatusCode::NOT_FOUND,
    };
    Ok(code.into_response())
}

fn save_apps(st: &AppState, id: i64, apps: &str, card: &str) -> Result<(), AppError> {
    let mut c = st.conn()?;
    let tx = c
        .transaction_with_behavior(rusqlite::TransactionBehavior::Immediate)
        .map_err(|e| format!("database: {e}"))?;
    db::set_card(&tx, id, card)?;
    db::set_apps(&tx, id, apps)?;
    tx.commit().map_err(|e| format!("database: {e}"))?;
    if let Some(bot) = &st.bot {
        bot.ping_started(&c, id)?;
    }
    Ok(())
}

fn mtime(p: &std::path::Path) -> Option<SystemTime> {
    std::fs::metadata(p).and_then(|m| m.modified()).ok()
}

pub fn load_content(
    booklet: &std::path::Path,
    expect: &std::path::Path,
) -> Result<Content, String> {
    let src =
        std::fs::read_to_string(booklet).map_err(|e| format!("{}: {e}", booklet.display()))?;
    let b = crate::booklet::parse(&src)?;
    let ex: ExpectFile = match std::fs::read_to_string(expect) {
        Ok(t) => serde_json::from_str(&t).map_err(|e| format!("{}: {e}", expect.display()))?,
        Err(_) => ExpectFile::default(),
    };
    let known = |id: &str| {
        let mut cs = id.chars();
        let letter = cs.next_back();
        b.recipe(cs.as_str()).is_some_and(|r| {
            letter == Some('a') || r.twins.iter().any(|t| letter == Some(t.letter))
        })
    };
    let shown = |id: &str| b.recipe(id).map(|r| r.rev);
    crate::changes::validate(&ex.revisions, &shown, &known)
        .map_err(|e| format!("{}: {e}", expect.display()))?;
    if let Some(r) = b
        .recipes
        .iter()
        .find(|r| r.rev != crate::changes::current(&ex.revisions, &r.id))
    {
        return Err(format!(
            "{}: the booklet shows {} as r{}, but expect.json has no history up to it",
            expect.display(),
            r.id,
            r.rev
        ));
    }
    Ok(Content {
        booklet: b,
        expect: ex.files.into_iter().collect(),
        revisions: ex.revisions,
        stamp: (mtime(booklet), mtime(expect)),
    })
}

#[derive(Debug)]
pub struct AppError(pub StatusCode, pub String);

impl IntoResponse for AppError {
    fn into_response(self) -> Response {
        let body = page(
            "Problem",
            "",
            &format!("<h1>Something went wrong</h1><p>{}</p><p><a href=\"javascript:history.back()\">Go back</a></p>", esc(&self.1)),
        );
        (self.0, Html(body)).into_response()
    }
}

impl From<String> for AppError {
    fn from(s: String) -> Self {
        AppError(StatusCode::INTERNAL_SERVER_ERROR, s)
    }
}

pub fn not_found() -> AppError {
    AppError(
        StatusCode::NOT_FOUND,
        "This link isn't valid. Ask for a new one.".into(),
    )
}

fn bad(msg: &str) -> AppError {
    AppError(StatusCode::BAD_REQUEST, msg.into())
}

type St = State<Arc<AppState>>;
type R = Result<Response, AppError>;

impl AppState {
    pub fn conn(&self) -> Result<MutexGuard<'_, Connection>, AppError> {
        self.db
            .lock()
            .map_err(|_| AppError(StatusCode::INTERNAL_SERVER_ERROR, "database lock".into()))
    }

    /// The booklet and expected values, re-read when either file changed on disk.
    pub fn content(&self) -> Arc<Content> {
        let cur = match self.content.read() {
            Ok(c) => c.clone(),
            Err(p) => p.into_inner().clone(),
        };
        let now = (mtime(&self.booklet_path), mtime(&self.expect_path));
        if now == cur.stamp {
            return cur;
        }
        match load_content(&self.booklet_path, &self.expect_path) {
            Ok(fresh) => {
                let fresh = Arc::new(fresh);
                if let Ok(mut w) = self.content.write() {
                    *w = fresh.clone();
                }
                fresh
            }
            Err(e) => {
                eprintln!("booklet reload failed, keeping the old one: {e}");
                cur
            }
        }
    }

    pub fn volunteer(&self, token: &str) -> Result<Volunteer, AppError> {
        if token.len() < 32 {
            return Err(not_found());
        }
        let c = self.conn()?;
        let v = db::volunteer_by_token(&c, token)?.ok_or_else(not_found)?;
        db::touch(&c, v.id)?;
        Ok(v)
    }

    pub fn admin(&self, token: &str) -> Result<(), AppError> {
        if token.len() >= 32 && token == self.admin_token {
            Ok(())
        } else {
            Err(not_found())
        }
    }
}

pub fn router(state: Arc<AppState>) -> Router {
    // The sign-in layer wraps the whole router, so it can map /me/… to the volunteer before
    // routing.
    Router::new()
        .fallback_service(routes(state.clone()))
        .layer(axum::middleware::from_fn_with_state(
            state.clone(),
            crate::chunks::receive,
        ))
        .layer(axum::middleware::from_fn_with_state(state, signin))
}

fn routes(state: Arc<AppState>) -> Router {
    Router::new()
        .route("/api/check/recipes/solidworks", get(solidworks_uploads))
        .route(
            "/api/check/recipes/solidworks/{id}",
            post(recheck_solidworks),
        )
        .route("/", get(root))
        .route(
            "/robots.txt",
            get(|| async { "User-agent: *\nDisallow: /\n" }),
        )
        .route("/api/bot/roster", get(bot_roster))
        .route("/api/bot/scoreboard", get(bot_scoreboard))
        .route("/api/bot/uploads", get(bot_uploads))
        .route("/api/bot/leaderboard", get(bot_leaderboard))
        .route(
            "/api/bot/leaderboard/consent",
            post(bot_leaderboard_consent),
        )
        .route("/api/bot/roster/match", post(bot_match))
        .route("/healthz", get(healthz))
        .route("/scoreboard", get(scoreboard::index))
        .route("/scoreboard/", get(scoreboard::index))
        .route("/scoreboard/{*path}", get(scoreboard::file))
        .route("/recipes", get(recipes::index))
        .route("/recipes/", get(recipes::index))
        .route("/recipes/{id}", get(recipes::recipe))
        .route("/booklet.pdf", get(booklet_pdf))
        .route("/cam-recipes.json", get(bulk::recipes))
        .route("/agents.txt", get(bulk::guide))
        .route("/drawings/{file}", get(reference_drawing))
        .route("/drawings/volunteer/{file}", get(volunteer_drawing))
        .route("/builders", get(builders_index))
        .route("/builders/", get(builders_index))
        .route("/builders/coverage.json", get(builders_coverage))
        .route("/builders/{app}", get(builder_guide))
        .route("/builders/{app}/", get(builder_guide))
        .route("/builders/{app}/{file}", get(builder_file))
        .route("/builders/{app}/{file}/", get(builder_subfolder_guide))
        .route("/builders/{app}/{file}/{leaf}", get(builder_subfolder_file))
        .route("/assets/fonts/{file}", get(font_file))
        .route(
            "/favicon.ico",
            get(|| async { icon("image/x-icon", FAVICON_ICO) }),
        )
        .route(
            "/favicon.svg",
            get(|| async { icon("image/svg+xml", FAVICON_SVG) }),
        )
        .route(
            "/favicon-32.png",
            get(|| async { icon("image/png", FAVICON_32) }),
        )
        .route(
            "/apple-touch-icon.png",
            get(|| async { icon("image/png", APPLE_TOUCH_ICON) }),
        )
        .route(
            "/og.png",
            get(|| async {
                (
                    [
                        (header::CONTENT_TYPE, "image/png"),
                        (header::CACHE_CONTROL, "public, max-age=86400"),
                    ],
                    OG_CARD,
                )
            }),
        )
        .route("/v/{token}", get(vol_home))
        .route("/v/{token}/card", post(vol_card))
        .route("/v/{token}/about", get(vol_about))
        .route("/v/{token}/apps", get(vol_apps_page).post(vol_apps))
        .route(
            "/v/{token}/flow/{app}",
            get(vol_flow).post(vol_flow_version),
        )
        .route("/v/{token}/flow/{app}/check", post(vol_version_check))
        .route("/v/{token}/toc/{app}", get(vol_toc))
        .route("/v/{token}/step/{step}", get(vol_step))
        .route("/v/{token}/step/{step}/upload", post(vol_upload))
        .route("/v/{token}/step/{step}/keep", post(vol_keep))
        .route("/v/{token}/step/{step}/skip", post(vol_skip))
        .route("/v/{token}/step/{step}/ask", post(vol_ask))
        .route("/v/{token}/step/{step}/thread", get(vol_thread))
        .route("/v/{token}/q/{qid}/person", post(vol_person))
        .route("/v/{token}/shot/{qid}", get(vol_shot))
        .route("/admin/{atoken}", get(admin_home))
        .route("/admin/{atoken}/invite", post(admin_invite))
        .route("/admin/{atoken}/activity", get(admin_activity))
        .route("/admin/{atoken}/changes", get(admin_changes))
        .route("/admin/{atoken}/changes/ask", post(admin_changes_ask))
        .route(
            "/admin/{atoken}/changes/dismiss",
            post(admin_changes_dismiss),
        )
        .route(
            "/admin/{atoken}/changes/recheck",
            post(admin_changes_recheck),
        )
        .route("/admin/{atoken}/v/{handle}", get(admin_vol))
        .route("/admin/{atoken}/v/{handle}/redo", post(admin_redo))
        .route(
            "/admin/{atoken}/v/{handle}/redo/{rid}/withdraw",
            post(admin_withdraw),
        )
        .route("/admin/{atoken}/q/{qid}/answer", post(admin_answer))
        .route("/admin/{atoken}/shot/{qid}", get(admin_shot))
        .route("/admin/{atoken}/file/{uid}", get(admin_file))
        .route("/admin/{atoken}/file/{uid}/{ext}", get(admin_file_export))
        .merge(crate::intercom::routes())
        .merge(crate::pairs::routes())
        .merge(bulk::routes())
        .merge(builder::routes())
        .merge(crate::progress::routes())
        .merge(crate::reports::routes())
        .layer(DefaultBodyLimit::max(MAX_CAD_BYTES + 1024 * 1024))
        .with_state(state)
}

/// The newest booklet PDF next to the booklet source: the one for the current version, else the
/// highest version there is. Returns its path and version.
fn latest_pdf(st: &AppState) -> Option<(PathBuf, String)> {
    let dir = st.booklet_path.parent()?;
    let current = st.content().booklet.version.clone();
    let named = |v: &str| dir.join(format!("cad-fixture-recipes-v{v}.pdf"));
    if named(&current).is_file() {
        return Some((named(&current), current));
    }
    let key = |v: &str| {
        v.split('.')
            .map(|n| n.parse::<u32>().unwrap_or(0))
            .collect::<Vec<_>>()
    };
    std::fs::read_dir(dir)
        .ok()?
        .filter_map(|e| e.ok()?.file_name().into_string().ok())
        .filter_map(|n| {
            Some(
                n.strip_prefix("cad-fixture-recipes-v")?
                    .strip_suffix(".pdf")?
                    .to_string(),
            )
        })
        .max_by_key(|v| key(v))
        .map(|v| (named(&v), v))
}

/// "Download the latest booklet (PDF) · v1.8, 2026-10-21", or nothing if there is no PDF.
fn booklet_link(st: &AppState) -> String {
    let Some((_, ver)) = latest_pdf(st) else {
        return String::new();
    };
    let b = &st.content().booklet;
    let date = if ver == b.version && !b.date.is_empty() {
        format!(", {}", esc(&b.date))
    } else {
        String::new()
    };
    format!(
        r#"<p class="booklet"><a href="{base}/booklet.pdf" download>Download the latest booklet (PDF)</a> <span class="muted">· v{}{date}</span></p>"#,
        esc(&ver),
        base = esc(&crate::base_url()),
    )
}

const BUILDER_APPS: [(&str, &str, &str, &str, &[&str]); 9] = [
    ("inventor", "Inventor", "Inventor 2016+", "Build native Inventor fixtures and matching STEP copies from the supported booklet recipes.", &["Inventor-builder-latest.zip", "build_inventor.vb", "build_inventor.py"]),
    ("solidworks", "SolidWorks", "SolidWorks 2024+, tested on 2026", "Build native SolidWorks fixtures and matching STEP copies from the supported booklet recipes.", &["FixtureBuilder.bas", "build_solidworks.py"]),
    ("solidedge", "Solid Edge", "Solid Edge 2026", "Build Ordered Solid Edge fixtures and matching STEP copies from the supported booklet recipes.", &["FixtureBuilder-SolidEdge.zip", "build_solidedge.ps1"]),
    ("fusion", "Fusion", "Current Fusion", "Build Fusion fixtures with features and a timeline, plus matching STEP copies.", &["FixtureBuilder.zip", "fixture_job.py"]),
    ("onshape", "Onshape", "Onshape (REST API)", "Build native Onshape Part Studio fixtures in a new private document, with your own API keys.", &["build_onshape.py"]),
    ("alibre", "Alibre Design", "Alibre Design 28 (tested on Expert 28.1.1)", "Build native Alibre Design parts and assemblies and matching STEP copies inside Alibre's own Script window, without touching a document you have open.", &["build_alibre.py"]),
    ("solidworks-cam", "SOLIDWORKS CAM", "SOLIDWORKS 2018+ with SOLIDWORKS CAM", "A CAM kit for SOLIDWORKS with CAM, run as macros.", &["FixtureBuilder-CAM.bas", "CamApiProbe.bas", "RUN-ME-FIRST.txt", "controlled-pairs.json"]),
    ("creo", "Creo Parametric", "Creo Parametric (Creo.JS kit)", "A Creo.JS builder kit: every Creo fixture with its steps and expected values, a checker that opens, measures and packs your files, and probes of what your Creo can script.", &["KIT.md", "build_creo.html", "creo_recipes.creojs", "creo_fixtures.json", "probe_creo.html", "probe_creo.ps1", "pack_creo.ps1"]),
    ("freecad", "FreeCAD", "FreeCAD 1.1+ (free)", "Build native FreeCAD fixtures with real PartDesign features and matching STEP copies, headless, from the supported booklet recipes.", &["build_freecad.py"]),
];

/// Folders inside a builder with their own guide and downloads: (app, folder, title, files). They live in the repository
/// at builders/<app>/<folder>/ (hand-written, not generated) and deploy.sh syncs them beside the builders/dist scripts.
const BUILDER_SUBFOLDERS: [(&str, &str, &str, &[&str]); 1] = [(
    "solidedge",
    "repro",
    "Solid Edge repro pairs for cadmpeg",
    &["build_repro.ps1"],
)];

fn builder_root(st: &AppState) -> Result<PathBuf, AppError> {
    Ok(st
        .booklet_path
        .parent()
        .ok_or_else(not_found)?
        .join("builders"))
}

fn builder_public(response: impl IntoResponse) -> Response {
    (
        [
            (header::CACHE_CONTROL, "no-cache"),
            (header::X_CONTENT_TYPE_OPTIONS, "nosniff"),
        ],
        response,
    )
        .into_response()
}

const BUILDER_STYLES: &str = r#"<style>
.wrap:has(.builder-home){max-width:1120px}
.builder-home{overflow-wrap:anywhere}
.builder-home section{scroll-margin-top:24px;margin-bottom:56px}
.builder-home h1{font-size:clamp(2.6rem,6vw,4.5rem);letter-spacing:-.045em;line-height:1.04;max-width:18ch}
.builder-home h2{font-size:1.8rem;letter-spacing:-.025em;margin:0 0 14px}
.builder-home h3{font-size:1.3rem;margin:0}
.builder-home p{max-width:72ch}
.builder-home .lede{font-size:1.3rem;line-height:1.5;max-width:48ch}
.builder-home .eyebrow{color:var(--accent);font-size:.8rem;letter-spacing:.12em;text-transform:uppercase;font-weight:600;margin:0 0 16px}
.builder-hero{padding:36px 0 40px;border-bottom:1px solid var(--line)}
.builder-home .btn{font-size:1rem;max-width:100%;box-sizing:border-box;white-space:normal;padding:12px 16px}
.builder-grid{display:grid;grid-template-columns:repeat(2,minmax(0,1fr));gap:20px;margin-top:24px}
.builder-grid .builder-card{display:flex;flex-direction:column;margin:0;padding:26px;min-width:0;border-top:3px solid var(--accent)}
.builder-card .builder-version{color:var(--accent);font-size:.95rem;margin:6px 0 0}
.builder-card ol{padding-left:22px;margin:4px 0 24px}
.builder-card li{padding-left:4px;margin:12px 0;line-height:1.55}
.builder-card code{white-space:normal;overflow-wrap:anywhere}
.builder-card .native-notice{color:var(--muted);font-size:.9rem}
.builder-card .command{list-style:none;margin-left:-22px;padding:12px;background:var(--bg);border:1px solid var(--line);border-radius:6px;font-size:.85rem}
.builder-actions{margin-top:auto;display:flex;align-items:flex-start;flex-direction:column;gap:16px}
.next-steps{display:grid;grid-template-columns:repeat(3,minmax(0,1fr));gap:28px;padding-left:22px}
.next-steps li{padding-left:4px}
.next-steps li::marker{color:var(--accent);font-weight:bold}
.next-steps h3{font-size:1.1rem}
.program-progress{display:grid;grid-template-columns:repeat(4,minmax(0,1fr));gap:16px;margin:24px 0}
.program-progress>div{padding:18px;background:var(--accent-soft);border-radius:8px}
.program-progress h3{font-size:1rem}.program-progress p{margin:10px 0 0}.program-progress strong{font-size:1.8rem;display:block;line-height:1.2}.program-progress span{display:block;color:var(--muted)}
.manual{padding:24px;border:1px solid var(--line);border-radius:12px;margin:32px 0}.builder-home .manual h2{font-size:1.3rem}
.builder-footer{margin-top:32px;font-size:.9rem}
.builder-actions a:not(.btn){display:inline-flex;align-items:center;min-height:44px}
header.top>span:last-child{display:flex;gap:18px;flex-wrap:wrap}
@media(max-width:640px){.builder-grid,.next-steps{grid-template-columns:1fr}.program-progress{grid-template-columns:repeat(2,minmax(0,1fr))}.builder-grid .builder-card{padding:22px}.builder-home section{margin-bottom:36px}.builder-hero{padding-top:20px}.next-steps{gap:16px}}
</style>"#;

fn builder_page(title: &str, body: &str) -> Response {
    let head = r#"<style>.builders{min-width:0;overflow-wrap:anywhere}.builders p>a:only-child,.builders li>a:only-child{display:inline-flex;align-items:center;min-height:44px}.builders .downloads{display:flex;flex-wrap:wrap;gap:12px;margin:20px 0}.builders .btn{box-sizing:border-box;max-width:100%;white-space:normal;font-size:1.1rem;padding:14px 20px}.builders li{margin:10px 0}.builders code{white-space:normal;overflow-wrap:anywhere}.builders ol,.builders ul{padding-left:24px}</style>"#;
    builder_public(Html(crate::html::fixture_page(
        title,
        &format!("{head}{BUILDER_STYLES}"),
        r#"<a href="/builders/">Fixture Builders</a>"#,
        &format!("<main class=\"builders\">{body}</main>"),
    )))
}

/// The privacy notice every builder guide carries, naming only that program's own native types.
fn native_notice(app: &str) -> String {
    let types = match app {
        "solidworks" | "solidworks-cam" => ".sldprt, .sldasm, .slddrw",
        "inventor" => ".ipt, .iam, .idw",
        "solidedge" => ".par, .asm, .psm, .dft",
        "fusion" => ".f3d",
        "freecad" => ".FCStd",
        "alibre" => ".AD_PRT, .AD_ASM",
        "creo" => ".prt, .asm",
        _ => "",
    };
    let tail = "carry your Windows user and computer name inside them; we keep native files private and publish only STEP and files we've checked clean.";
    if types.is_empty() {
        format!("Native CAD files {tail}")
    } else {
        format!("Native CAD files ({types}…) {tail}")
    }
}

// Short instructions mirror builders/dist/<app>/README.md. Share them between both entry pages.
/// The manual fallback on the front page and the builders index: the nine programs volunteers use by hand.
/// FreeCAD is not one of them; we generate the FreeCAD sets ourselves.
const HAND_PROGRAMS: &str = r#"<aside class="manual" aria-labelledby="hand-heading"><h2 id="hand-heading">Programs you use by hand</h2><p>No script for your program or version? You can still make files by hand in any of these programs. <a href="/booklet.pdf">Follow the recipe booklet (PDF)</a>, then upload through your private contributor link.</p><ul><li>Fusion</li><li>Inventor</li><li>SolidWorks</li><li>Creo</li><li>CATIA</li><li>NX</li><li>Solid Edge</li><li>Alibre Design</li></ul><p>We generate the FreeCAD and Onshape sets ourselves, so you never need to make them.</p></aside>"#;

fn builder_cards() -> String {
    let mut cards = String::from("<div class=\"builder-grid\">");
    for app in [
        "fusion",
        "inventor",
        "solidworks",
        "solidedge",
        "onshape",
        "freecad",
        "alibre",
        "creo",
        "solidworks-cam",
    ] {
        let (_, name, versions, _, _) = BUILDER_APPS.iter().find(|entry| entry.0 == app).unwrap();
        let (needs, file, steps) = match app {
            "fusion" => ("Windows or macOS. No separate Python install.", "FixtureBuilder.zip",
                "<li>Download and unzip. Keep the FixtureBuilder folder together. To build only some recipes, add a text file <code>recipes.txt</code> in it with their ids, such as <code>P01a M01a</code>.</li><li>In Design, open <b>Utilities → Scripts and Add-Ins</b> (or press <b>Shift+S</b>). Click <b>+</b>, choose <b>Script or add-in from device</b>, and pick the FixtureBuilder folder you unzipped (the chooser opens in Documents; look in Downloads).</li><li>Click the <b>play triangle</b> in the Run column of the FixtureBuilder row. It takes a few seconds per recipe; the full set about 10–30 minutes.</li><li>When it finishes, the zip is selected in Finder or Explorer and a box says how many recipes were built and gives the zip's path (in a new <code>FixtureBuilder-Fusion-…</code> folder inside <code>FixtureBuilder/out</code>). Click OK.</li><li>Send that zip to <b>Dutchy</b> in a Discord direct message.</li>"),
            "inventor" => ("Windows, with metric part and assembly templates. No Python install and no admin rights.", "Inventor-builder-latest.zip",
                "<li>Download the zip and unzip it (right-click, <b>Extract All</b>).</li><li>Start Inventor.</li><li>Double-click <b>Run.bat</b> in the new folder. When it finishes, Explorer shows the zip to send to <b>Dutchy</b> in a Discord direct message.</li><li>Prefer to paste a rule into Inventor? The full guide also has <code>build_inventor.vb</code> (iLogic) and <code>build_inventor.py</code>.</li>"),
            "solidworks" => ("Windows, default metric templates and Windows PowerShell to pack the zip.", "FixtureBuilder.bas",
                "<li>Download the module. In <b>Tools → Macro → New</b>, save <code>FixtureBuilder.swp</code> in a new folder.</li><li>In the Visual Basic editor, use <b>File → Import File</b> to import the downloaded module.</li><li>Click inside its <code>main</code> procedure, then <b>Run → Run Sub/UserForm</b>. Output goes to <code>Documents/FixtureBuilder</code>.</li>"),
            "onshape" => ("Python 3 and your own Onshape API keys (each build uses API calls from your yearly allowance).", "build_onshape.py",
                "<li>Download the script. In Onshape, create API keys under <b>My account → Developer → API keys</b>.</li><li>Set <code>ONSHAPE_ACCESS_KEY</code> and <code>ONSHAPE_SECRET_KEY</code> in your shell, then run:</li><li class=\"command\"><code>python3 build_onshape.py ./onshape-fixtures --max-calls 60</code></li><li>It builds in one new <b>private</b> document and stops if Onshape makes it public. Send us the new output folder's <code>results.json</code>.</li>"),
            "freecad" => ("FreeCAD 1.1+ (free), any system. No separate Python install.", "build_freecad.py",
                "<li>Download the script to a fresh folder.</li><li>Run it with FreeCAD's command-line program from a terminal (no FreeCAD window needed):</li><li class=\"command\"><code>FreeCADCmd build_freecad.py</code></li><li>Find the new folder in <code>FixtureBuilder/out</code> in your home folder; the last line the script prints gives its path. A full batch takes a few minutes.</li>"),
            "alibre" => ("Windows and Alibre Design installed and licensed. It runs inside Alibre's Script window: no PowerShell, no command window, no admin rights.", "build_alibre.py",
                "<li>Download the script to any folder. Start Alibre Design and open any part, or start a new one (the builder never changes it).</li><li>Open the Alibre Script window (<b>Add-Ons &gt; Alibre Script</b>), open <code>build_alibre.py</code> there and click <b>Run Script</b> (or press <b>Ctrl+R</b>).</li><li>Choose <b>Yes</b> at <b>Run in parts?</b> (about 20 recipes and one zip each; run it again for the next part) or <b>No</b> for everything at once.</li><li>The last box says <b>Attach this file in the DM:</b> and shows the zip it put on your Desktop. Send that zip to <b>Dutchy</b> in a Discord direct message.</li>"),
            "solidworks-cam" => ("Windows, SOLIDWORKS 2018 or newer with SOLIDWORKS CAM.", "RUN-ME-FIRST.txt",
                "<li>Download the four files from the full guide and run through <code>RUN-ME-FIRST.txt</code> first.</li><li>Import and run the probe macro <code>CamApiProbe.bas</code>, then import and run <code>FixtureBuilder-CAM.bas</code>.</li><li>Send the result ZIP to Dutchy in a Discord direct message.</li>"),
            "creo" => ("Windows, Creo Parametric with Creo.JS. Everything runs inside Creo: no PowerShell or terminal.", "KIT.md",
                "<li>Read the kit guide, then put <code>build_creo.html</code> and <a href=\"/builders/creo/creo_recipes.creojs\" download><code>creo_recipes.creojs</code></a> (where your code goes) in a new, empty folder, with <code>creojs.js</code> from your Creo.JS setup.</li><li>Set Creo's working directory to that folder, open <code>build_creo.html</code> in Creo's browser, type your release and click <b>Run</b>. It runs one part of about 20 designs at a time. Files you made by hand in the folder are opened and checked too.</li><li>Click <b>Make the zip</b>, pick the working folder, and save the zip on your Desktop. Attach it in a Discord direct message to Dutchy, then run the next part.</li>"),
            _ => ("Windows and Solid Edge 2026. It runs inside Solid Edge (Run Macro): no PowerShell, no command window, no admin rights.", "FixtureBuilder-SolidEdge.zip",
                "<li>Download <code>FixtureBuilder-SolidEdge.zip</code> and extract it (right-click, <b>Extract All</b>). It holds <code>FixtureBuilder-SolidEdge.exe</code> and <code>RUN-ME-FIRST.txt</code>.</li><li>Start Solid Edge 2026. Save and close your own documents first: the builder opens and closes its own documents in that window.</li><li>In Solid Edge: <b>Tools</b> tab, <b>Macros</b> group, <b>Run Macro</b>. Pick <code>FixtureBuilder-SolidEdge.exe</code> and click <b>Open</b>. The program is not code-signed: if Windows shows \"Windows protected your PC\", click <b>More info</b>, then <b>Run anyway</b>.</li><li>Choose <b>Yes</b> to build every recipe (about 15 minutes) or <b>No</b> to build in short parts of about 20 recipes, one zip each (best on a virtual machine that resets).</li><li>At the end a box says <b>Attach this file in the DM:</b> with the zip on your Desktop. Attach it in your Discord direct message to Dutchy. Where PowerShell is allowed, <code>build_solidedge.ps1</code> is the same builder as a console script.</li>"),
        };
        let notice = native_notice(app);
        cards.push_str(&format!(r#"<article class="panel builder-card"><header><h3>{name}</h3><p class="builder-version">{versions}</p></header><p><strong>You need:</strong> {needs}</p><ol>{steps}</ol><p class="quiet native-notice">{notice}</p><div class="builder-actions"><a class="btn" href="/builders/{app}/{file}" download>Download {file}</a><a href="/builders/{app}/">Full {name} guide →</a></div></article>"#));
    }
    cards.push_str("</div>");
    cards
}

async fn builders_index(State(_st): St) -> R {
    Ok(builder_page(
        "Fixture Builders",
        &format!(
            r#"<div class="builder-home"><p class="eyebrow">Build a batch in your CAD</p><h1>Fixture Builders</h1><p class="lede">Run a Fixture Builder script in your own CAD. It builds our standard test parts for you and saves native files, STEP copies and a zip.</p><p>Please use a licensed copy.</p><section aria-labelledby="choose-builder"><h2 id="choose-builder">Builders</h2><p>Save and close your own work first. Leave your CAD alone while the script runs. Read the full guide for output settings and limits. Partial batches help too.</p>{cards}</section><p><a href="/#next">Ready to upload? What happens next →</a></p>{hand}</div>"#,
            cards = builder_cards(),
            hand = HAND_PROGRAMS,
        ),
    ))
}

async fn builders_coverage(State(st): St) -> R {
    let bytes = std::fs::read(builder_root(&st)?.join("coverage.json")).map_err(|_| not_found())?;
    Ok(builder_public((
        [(header::CONTENT_TYPE, "application/json")],
        bytes,
    )))
}

async fn builder_guide(State(st): St, Path(app): Path<String>) -> R {
    let (_, name, _, _, files) = BUILDER_APPS
        .iter()
        .find(|entry| entry.0 == app)
        .ok_or_else(not_found)?;
    // generate.py copies builders/docs/<app>.md here; deploy syncs this distribution.
    let markdown = std::fs::read_to_string(builder_root(&st)?.join(&app).join("README.md"))
        .map_err(|_| not_found())?;
    let mut body = String::from(
        r#"<p><a href="/builders/">← All Fixture Builders</a></p><nav class="downloads" aria-label="Builder downloads">"#,
    );
    for file in *files {
        body.push_str(&format!(
            r#"<a class="btn" href="/builders/{app}/{file}" download="{file}">Download {file}</a>"#
        ));
    }
    body.push_str("</nav>");
    body.push_str(&builder_markdown(&markdown));
    Ok(builder_page(&format!("{name} Fixture Builder"), &body))
}

/// A deliberately small Markdown subset. All text and attributes are escaped;
/// links allow only web URLs, fragments and root-relative paths.
fn builder_inline(text: &str, depth: usize) -> String {
    if depth > 8 {
        return esc(text);
    }
    let mut out = String::new();
    let mut rest = text;
    while !rest.is_empty() {
        if let Some(after) = rest.strip_prefix('`') {
            if let Some(end) = after.find('`') {
                out.push_str(&format!("<code>{}</code>", esc(&after[..end])));
                rest = &after[end + 1..];
                continue;
            }
        }
        if let Some(after) = rest.strip_prefix('[') {
            if let Some(end) = after.find("](") {
                let url_start = &after[end + 2..];
                if let Some(url_end) = url_start.find(')') {
                    let url = &url_start[..url_end];
                    let safe = !url
                        .chars()
                        .any(|c| c.is_control() || c.is_whitespace() || c == '\\')
                        && (url.starts_with("https://")
                            || url.starts_with("http://")
                            || url.starts_with('#')
                            || (url.starts_with('/') && !url.starts_with("//")));
                    if safe {
                        out.push_str(&format!(
                            "<a href=\"{}\">{}</a>",
                            esc(url),
                            builder_inline(&after[..end], depth + 1)
                        ));
                        rest = &url_start[url_end + 1..];
                        continue;
                    }
                }
            }
        }
        let mut matched = false;
        for (marker, tag) in [("**", "strong"), ("__", "strong"), ("*", "em"), ("_", "em")] {
            if let Some(after) = rest.strip_prefix(marker) {
                if let Some(end) = after.find(marker).filter(|end| *end > 0) {
                    out.push_str(&format!(
                        "<{tag}>{}</{tag}>",
                        builder_inline(&after[..end], depth + 1)
                    ));
                    rest = &after[end + marker.len()..];
                    matched = true;
                    break;
                }
            }
        }
        if matched {
            continue;
        }
        let ch = rest.chars().next().unwrap();
        out.push_str(&esc(&ch.to_string()));
        rest = &rest[ch.len_utf8()..];
    }
    out
}

fn builder_markdown(markdown: &str) -> String {
    let mut out = String::new();
    let mut block = "";
    for line in markdown.lines() {
        let line = line.trim();
        let heading = line.bytes().take_while(|b| *b == b'#').count();
        let numbered = line
            .find(". ")
            .filter(|end| *end > 0 && line[..*end].bytes().all(|b| b.is_ascii_digit()));
        let item = line.strip_prefix("- ").or_else(|| line.strip_prefix("* "));
        let (kind, text) = if line.is_empty() {
            ("", "")
        } else if (1..=6).contains(&heading) && line.as_bytes().get(heading) == Some(&b' ') {
            ("heading", line[heading + 1..].trim())
        } else if let Some(text) = item {
            ("ul", text)
        } else if let Some(end) = numbered {
            ("ol", &line[end + 2..])
        } else {
            ("p", line)
        };
        if block != kind || kind == "heading" {
            match block {
                "p" => out.push_str("</p>"),
                "ul" => out.push_str("</li></ul>"),
                "ol" => out.push_str("</li></ol>"),
                _ => {}
            }
            match kind {
                "p" => out.push_str("<p>"),
                "ul" => out.push_str("<ul><li>"),
                "ol" => out.push_str("<ol><li>"),
                _ => {}
            }
        } else if kind == "ul" || kind == "ol" {
            out.push_str("</li><li>");
        } else if kind == "p" {
            out.push(' ');
        }
        if kind == "heading" {
            out.push_str(&format!(
                "<h{heading}>{}</h{heading}>",
                builder_inline(text, 0)
            ));
            block = "";
        } else {
            out.push_str(&builder_inline(text, 0));
            block = kind;
        }
    }
    match block {
        "p" => out.push_str("</p>"),
        "ul" => out.push_str("</li></ul>"),
        "ol" => out.push_str("</li></ol>"),
        _ => {}
    }
    out
}

/// A Fixture Builder script volunteers download (generated into builders/dist/<app>/ and synced beside the booklet
/// by deploy.sh). Only the builder apps and plain file names with the builder file types; served as downloads.
async fn builder_file(State(st): St, Path((app, file)): Path<(String, String)>) -> R {
    if BUILDER_APPS.iter().any(|entry| entry.0 == app) && file == "README.md" {
        return Ok(builder_public((
            StatusCode::MOVED_PERMANENTLY,
            [(header::LOCATION, format!("/builders/{app}/"))],
        )));
    }
    if BUILDER_SUBFOLDERS
        .iter()
        .any(|entry| entry.0 == app && entry.1 == file)
    {
        return Ok(builder_public((
            StatusCode::MOVED_PERMANENTLY,
            [(header::LOCATION, format!("/builders/{app}/{file}/"))],
        )));
    }
    let ext = file.rsplit_once('.').map(|(_, e)| e).unwrap_or("");
    if !matches!(
        app.as_str(),
        "inventor" | "solidworks" | "solidworks-cam" | "fusion" | "solidedge" | "onshape" | "freecad" | "alibre" | "creo"
    ) || file.is_empty()
        || file.len() > 120
        || file.starts_with('.')
        || !file
            .chars()
            .all(|c| c.is_ascii_alphanumeric() || matches!(c, '.' | '_' | '-'))
        || !matches!(
            ext,
            "vb" | "bas" | "py" | "ps1" | "md" | "txt" | "json" | "zip" | "html" | "creojs"
        )
    {
        return Err(not_found());
    }
    let path = st
        .booklet_path
        .parent()
        .ok_or_else(not_found)?
        .join("builders")
        .join(&app)
        .join(&file);
    let bytes = std::fs::read(path).map_err(|_| not_found())?;
    Ok(builder_download(bytes, &file, ext))
}

fn builder_download(bytes: Vec<u8>, file: &str, ext: &str) -> Response {
    let content_type = match ext {
        "json" => "application/json",
        "zip" => "application/zip",
        _ => "text/plain; charset=utf-8",
    };
    let disposition = format!("attachment; filename=\"{file}\"");
    (
        [
            (header::CONTENT_TYPE, content_type.to_string()),
            (header::CACHE_CONTROL, "no-cache".to_string()),
            (header::X_CONTENT_TYPE_OPTIONS, "nosniff".to_string()),
            (header::CONTENT_DISPOSITION, disposition),
        ],
        bytes,
    )
        .into_response()
}

/// The guide of a builder folder: its download buttons and README.md, e.g. /builders/solidedge/repro/.
async fn builder_subfolder_guide(State(st): St, Path((app, folder)): Path<(String, String)>) -> R {
    let (_, _, title, files) = BUILDER_SUBFOLDERS
        .iter()
        .find(|entry| entry.0 == app && entry.1 == folder)
        .ok_or_else(not_found)?;
    let markdown = std::fs::read_to_string(
        builder_root(&st)?
            .join(&app)
            .join(&folder)
            .join("README.md"),
    )
    .map_err(|_| not_found())?;
    let mut body = String::from(
        r#"<p><a href="/builders/">← All Fixture Builders</a></p><nav class="downloads" aria-label="Downloads">"#,
    );
    for file in *files {
        body.push_str(&format!(
            r#"<a class="btn" href="/builders/{app}/{folder}/{file}" download="{file}">Download {file}</a>"#
        ));
    }
    body.push_str("</nav>");
    body.push_str(&builder_markdown(&markdown));
    Ok(builder_page(title, &body))
}

/// A script in a builder folder, served as a download. Only the files named in BUILDER_SUBFOLDERS; the README is the guide page.
async fn builder_subfolder_file(
    State(st): St,
    Path((app, folder, file)): Path<(String, String, String)>,
) -> R {
    let (_, _, _, files) = BUILDER_SUBFOLDERS
        .iter()
        .find(|entry| entry.0 == app && entry.1 == folder)
        .ok_or_else(not_found)?;
    if file == "README.md" {
        return Ok(builder_public((
            StatusCode::MOVED_PERMANENTLY,
            [(header::LOCATION, format!("/builders/{app}/{folder}/"))],
        )));
    }
    if !files.contains(&file.as_str()) {
        return Err(not_found());
    }
    let ext = file.rsplit_once('.').map(|(_, e)| e).unwrap_or("");
    let bytes = std::fs::read(builder_root(&st)?.join(&app).join(&folder).join(&file))
        .map_err(|_| not_found())?;
    Ok(builder_download(bytes, &file, ext))
}

async fn reference_drawing(State(st): St, Path(file): Path<String>) -> R {
    let (id, ext) = file.rsplit_once('.').ok_or_else(not_found)?;
    if id.len() != 4
        || !id.as_bytes()[0].is_ascii_uppercase()
        || !id.as_bytes()[1..3].iter().all(u8::is_ascii_digit)
        || !id.as_bytes()[3].is_ascii_lowercase()
        || !matches!(ext, "png" | "pdf")
    {
        return Err(not_found());
    }
    let path = st
        .booklet_path
        .parent()
        .ok_or_else(not_found)?
        .join("drawings")
        .join(&file);
    let bytes = std::fs::read(path).map_err(|_| not_found())?;
    Ok((
        [
            (
                header::CONTENT_TYPE,
                if ext == "pdf" {
                    "application/pdf"
                } else {
                    "image/png"
                },
            ),
            (header::CACHE_CONTROL, "no-cache"),
            (header::X_CONTENT_TYPE_OPTIONS, "nosniff"),
        ],
        bytes,
    )
        .into_response())
}

/// One drawing a volunteer made for a recipe file, as listed in `recipe-drawings.json`.
#[derive(serde::Deserialize)]
struct VolunteerDrawing {
    recipe: String,
    file: String,
    credit: String,
    made_in: String,
}

/// The listed volunteer drawings (the file is compiled in; the PDFs live in `drawings/volunteer/`).
fn volunteer_drawings() -> &'static [VolunteerDrawing] {
    static LIST: std::sync::OnceLock<Vec<VolunteerDrawing>> = std::sync::OnceLock::new();
    LIST.get_or_init(|| {
        serde_json::from_str(include_str!("../recipe-drawings.json")).unwrap_or_default()
    })
}

/// Only a PDF named in `recipe-drawings.json` is served from `drawings/volunteer/`.
async fn volunteer_drawing(State(st): St, Path(file): Path<String>) -> R {
    if !volunteer_drawings().iter().any(|d| d.file == file) {
        return Err(not_found());
    }
    let path = st
        .booklet_path
        .parent()
        .ok_or_else(not_found)?
        .join("drawings")
        .join("volunteer")
        .join(&file);
    let bytes = std::fs::read(path).map_err(|_| not_found())?;
    Ok((
        [
            (header::CONTENT_TYPE, "application/pdf"),
            (header::CACHE_CONTROL, "no-cache"),
            (header::X_CONTENT_TYPE_OPTIONS, "nosniff"),
        ],
        bytes,
    )
        .into_response())
}

/// "Volunteer drawing" links for one recipe file, each credited to the handle the volunteer chose.
fn volunteer_drawing_links(file_id: &str) -> String {
    volunteer_drawings()
        .iter()
        .filter(|d| d.recipe == file_id)
        .map(|d| {
            format!(
                r#"<span class="drawing volunteer-drawing"> <a href="/drawings/volunteer/{}">Volunteer drawing</a> <small>({}, by {})</small></span>"#,
                esc(&d.file),
                esc(&d.made_in),
                esc(&d.credit)
            )
        })
        .collect()
}

/// Prefer the twin's drawing; identify a base reference explicitly. Volunteer drawings follow.
fn drawing_link(b: &crate::booklet::Booklet, s: &Step) -> String {
    let id = s.file_id();
    let volunteer = volunteer_drawing_links(&id);
    if let Some(link) = b.drawings.get(&id) {
        return format!("{link}{volunteer}");
    }
    let base = format!("{}a", s.recipe);
    let reference = b
        .drawings
        .get(&base)
        .map(|link| link.replace("</span>", &format!(" <small>(base {base})</small></span>")))
        .unwrap_or_default();
    format!("{reference}{volunteer}")
}

async fn booklet_pdf(State(st): St) -> R {
    let (path, ver) = latest_pdf(&st).ok_or_else(not_found)?;
    let bytes = std::fs::read(&path).map_err(|_| not_found())?;
    Ok((
        [
            (header::CONTENT_TYPE, "application/pdf".to_string()),
            (
                header::CONTENT_DISPOSITION,
                format!("attachment; filename=\"cad-fixture-recipes-v{ver}.pdf\""),
            ),
            (header::CACHE_CONTROL, "no-cache".to_string()),
        ],
        bytes,
    )
        .into_response())
}

/// Writes one line to the activity log; a failed write never stops the page.
pub fn log(st: &AppState, vid: i64, kind: &str, detail: &str) {
    if let Ok(c) = st.conn() {
        let _ = db::log_event(&c, vid, kind, detail);
    }
}

/// The link-preview fetcher behind a user agent, if it is one ("Discord").
fn preview_bot(ua: &str) -> Option<&'static str> {
    [
        ("Discordbot", "Discord"),
        ("Slackbot", "Slack"),
        ("Twitterbot", "Twitter"),
        ("facebookexternalhit", "Facebook"),
        ("TelegramBot", "Telegram"),
        ("WhatsApp", "WhatsApp"),
        ("LinkedInBot", "LinkedIn"),
        ("SkypeUriPreview", "Skype"),
        ("Iframely", "a link previewer"),
        ("bot", "a bot"),
    ]
    .iter()
    .find(|(k, _)| ua.to_ascii_lowercase().contains(&k.to_ascii_lowercase()))
    .map(|(_, n)| *n)
}

/// A short description of the browser, from its user agent ("Chrome on macOS").
fn browser(req: &axum::extract::Request) -> String {
    let ua = req
        .headers()
        .get(header::USER_AGENT)
        .and_then(|h| h.to_str().ok())
        .unwrap_or("");
    let name = ["Edg/", "OPR/", "Firefox/", "Chrome/", "Safari/"]
        .iter()
        .find(|k| ua.contains(*k))
        .map(|k| match *k {
            "Edg/" => "Edge",
            "OPR/" => "Opera",
            "Firefox/" => "Firefox",
            "Chrome/" => "Chrome",
            _ => "Safari",
        })
        .unwrap_or("a browser");
    let os = [
        ("Windows", "Windows"),
        ("Mac OS X", "macOS"),
        ("iPhone", "iPhone"),
        ("iPad", "iPad"),
        ("Android", "Android"),
        ("Linux", "Linux"),
    ]
    .iter()
    .find(|(k, _)| ua.contains(k))
    .map(|(_, v)| *v)
    .unwrap_or("an unknown system");
    format!("{name} on {os}")
}

/// The browser's sign-in cookie: a random session id (only its hash is stored).
const COOKIE: &str = "fx_session";

fn cookie_value(req: &axum::extract::Request, name: &str) -> Option<String> {
    req.headers()
        .get_all(header::COOKIE)
        .iter()
        .filter_map(|h| h.to_str().ok())
        .flat_map(|h| h.split(';'))
        .filter_map(|kv| kv.trim().split_once('='))
        .find(|(k, _)| *k == name)
        .map(|(_, v)| v.to_string())
        .filter(|v| v.len() == 64 && v.chars().all(|c| c.is_ascii_hexdigit()))
}

/// Secure cookies everywhere except plain-http loopback (local testing).
fn cookie_attrs(req: &axum::extract::Request) -> &'static str {
    let host = req
        .headers()
        .get(header::HOST)
        .and_then(|h| h.to_str().ok())
        .unwrap_or("");
    if host.starts_with("127.0.0.1") || host.starts_with("localhost") {
        "Path=/; HttpOnly; SameSite=Lax"
    } else {
        "Path=/; HttpOnly; Secure; SameSite=Lax"
    }
}

fn signed_out(status: StatusCode, msg: &str) -> Response {
    let body = page(
        "Sign in",
        "",
        &format!("<h1>Open your personal link</h1><p>{msg}</p>"),
    );
    (status, Html(body)).into_response()
}

/// Volunteers sign in by opening their private link: `/v/<link>/…` makes a session, sets a
/// cookie and redirects to the same page under `/me/…`, so the link leaves the address bar.
/// Opening the bare link without an HTML Accept header also sets the cookie, so a CLI
/// can submit the displayed /me forms using a cookie jar, without a pre-existing session.
/// `/me/…` is then served as that volunteer's `/v/<link>/…`. Requests that aren't page loads
/// (scripts, the chat's data, uploads from a page opened before) still work under `/v/`.
async fn signin(
    State(st): St,
    mut req: axum::extract::Request,
    next: axum::middleware::Next,
) -> Response {
    let path = req.uri().path().to_string();
    let large = crate::pairs::authorized(st.large_check_token.as_deref(), req.headers());
    if large && !path.starts_with("/api/check/") {
        return StatusCode::NOT_FOUND.into_response();
    }
    if path == "/owner" || path.starts_with("/owner/") {
        return crate::pairs::owner_gate(State(st), req, next).await;
    }
    if path.starts_with("/api/check/progress/") {
        if !large {
            return crate::progress::worker_error(StatusCode::NOT_FOUND, "not found");
        }
        return crate::progress::worker_response(next.run(req).await).await;
    }
    if path.starts_with("/api/check/") {
        if large {
            if !crate::pairs::large_allowed(&st, &req) {
                return StatusCode::NOT_FOUND.into_response();
            }
        } else if !crate::pairs::authorized(st.check_token.as_deref(), req.headers()) {
            return StatusCode::NOT_FOUND.into_response();
        }
        return next.run(req).await;
    }
    if path == "/api/reports" || path.starts_with("/api/reports/") {
        let authorized = st.conn().and_then(|c| {
            crate::reports::reader_authorized(&c, req.headers()).map_err(AppError::from)
        });
        match authorized {
            Ok(true) => (),
            Ok(false) => return StatusCode::NOT_FOUND.into_response(),
            Err(e) => return e.into_response(),
        }
        // A read budget shared by all holders of this credential, per portal process.
        // Keep it in memory so reading reports never mutates the database.
        {
            let mut reads = match st.report_reads.lock() {
                Ok(reads) => reads,
                Err(_) => return StatusCode::INTERNAL_SERVER_ERROR.into_response(),
            };
            let now = std::time::Instant::now();
            while reads
                .front()
                .is_some_and(|t| now.duration_since(*t).as_secs() >= 60)
            {
                reads.pop_front();
            }
            if reads.len() >= 120 {
                return (
                    StatusCode::TOO_MANY_REQUESTS,
                    [
                        (header::RETRY_AFTER, "60"),
                        (header::CACHE_CONTROL, "no-store"),
                    ],
                )
                    .into_response();
            }
            reads.push_back(now);
        }
        return next.run(req).await;
    }
    if path.starts_with("/api/bot/") {
        if !st
            .bot
            .as_ref()
            .is_some_and(|bot| bot.authorized(req.headers()))
        {
            return StatusCode::NOT_FOUND.into_response();
        }
        return next.run(req).await;
    }
    let query = req
        .uri()
        .query()
        .map(|q| format!("?{q}"))
        .unwrap_or_default();
    if path == "/me/signout" {
        if let (Some(sid), Ok(c)) = (cookie_value(&req, COOKIE), st.conn()) {
            if let Ok(Some(v)) = db::session_volunteer(&c, &sid) {
                let _ = db::log_event(&c, v.id, "sign-out", "signed out on this browser");
            }
            let _ = db::session_end(&c, &sid);
        }
        let mut r = signed_out(
            StatusCode::OK,
            "You're signed out on this browser. Your personal link signs you in again.",
        );
        if let Ok(v) = format!("{COOKIE}=; Max-Age=0; {}", cookie_attrs(&req)).parse() {
            r.headers_mut().insert(header::SET_COOKIE, v);
        }
        return r;
    }
    if path == "/me" || path.starts_with("/me/") {
        // "/me/" is the progress page, like "/me".
        let rest = if path == "/me/" { "" } else { &path[3..] };
        let token = cookie_value(&req, COOKIE)
            .and_then(|sid| {
                st.conn()
                    .ok()
                    .and_then(|c| db::session_volunteer(&c, &sid).ok().flatten())
            })
            .map(|v| v.token);
        let Some(token) = token else {
            let message = "This browser isn't signed in. Open the personal link we sent you; it signs you in here and takes you back to your pages.";
            if matches!(path.as_str(), "/me/files" | "/me/files/bundle")
                && req
                    .headers()
                    .get(header::ACCEPT)
                    .and_then(|v| v.to_str().ok())
                    .is_some_and(|v| v.contains("application/json"))
            {
                return (
                    StatusCode::UNAUTHORIZED,
                    axum::Json(serde_json::json!({"error":message})),
                )
                    .into_response();
            }
            return signed_out(StatusCode::UNAUTHORIZED, message);
        };
        if let Ok(u) = format!("/v/{token}{rest}{query}").parse() {
            *req.uri_mut() = u;
        }
        return next.run(req).await;
    }
    if let Some(after) = path.strip_prefix("/v/") {
        let (token, rest) = after
            .split_once('/')
            .map(|(t, r)| {
                (
                    t,
                    if r.is_empty() {
                        String::new()
                    } else {
                        format!("/{r}")
                    },
                )
            })
            .unwrap_or((after, String::new()));
        let page_load = req.method() == axum::http::Method::GET
            && !bulk::wants_json(req.headers())
            && req
                .headers()
                .get(header::ACCEPT)
                .and_then(|a| a.to_str().ok())
                .is_some_and(|a| a.contains("text/html"));
        // A chat app building a link preview (Discord, Slack, …) gets a plain page with the
        // front page's card: no sign-in, nothing about the volunteer.
        let agent = req
            .headers()
            .get(header::USER_AGENT)
            .and_then(|h| h.to_str().ok())
            .unwrap_or("")
            .to_string();
        if let Some(bot) = preview_bot(&agent).filter(|_| !bulk::wants_json(req.headers())) {
            if token.len() >= 32 {
                if let Ok(c) = st.conn() {
                    if let Ok(Some(v)) = db::volunteer_by_token(&c, token) {
                        let _ = db::log_event(
                            &c,
                            v.id,
                            "preview",
                            &format!("{bot} fetched their link for a preview"),
                        );
                    }
                }
            }
            return Html(crate::html::page_full(
                "CAD Fixture Recipes",
                &preview_tags(),
                "",
                "<h1>CAD Fixture Recipes</h1><p>A personal link to the CAD Fixture Recipes portal.</p>",
                false,
            ))
            .into_response();
        }
        if (page_load || (rest.is_empty() && req.method() == axum::http::Method::GET))
            && token.len() >= 32
        {
            let ua = browser(&req);
            let made = st.conn().ok().and_then(|c| {
                let v = db::volunteer_by_token(&c, token).ok().flatten()?;
                let sid = new_token();
                db::session_create(&c, v.id, &sid).ok()?;
                let _ = db::log_event(&c, v.id, "sign-in", &format!("opened their link ({ua})"));
                Some(sid)
            });
            if let Some(sid) = made {
                let attrs = cookie_attrs(&req);
                let mut r = if page_load {
                    Redirect::to(&format!("/me{rest}{query}")).into_response()
                } else {
                    next.run(req).await
                };
                if let Ok(v) = format!("{COOKIE}={sid}; Max-Age=31536000; {attrs}").parse() {
                    r.headers_mut().insert(header::SET_COOKIE, v);
                }
                return r;
            }
        }
    }
    next.run(req).await
}

/// Set when this process has been asked to stop: it finishes what's in flight, reports itself
/// unhealthy so the proxy sends new requests to the other copy, and ends its chat streams so
/// browsers reconnect there.
pub static STOPPING: std::sync::atomic::AtomicBool = std::sync::atomic::AtomicBool::new(false);

pub fn stopping() -> bool {
    STOPPING.load(std::sync::atomic::Ordering::Relaxed)
}

/// For the proxy's health check: 200 while serving and the database answers, 503 while stopping.
async fn healthz(State(st): St) -> Response {
    if stopping() {
        return (StatusCode::SERVICE_UNAVAILABLE, "stopping").into_response();
    }
    match st
        .conn()
        .map(|c| c.query_row("SELECT 1", [], |r| r.get::<_, i64>(0)).is_ok())
    {
        Ok(true) => (StatusCode::OK, "ok").into_response(),
        _ => (StatusCode::SERVICE_UNAVAILABLE, "database").into_response(),
    }
}

/// The Dutchman ship mark as favicon files (from the Dutchman app's own logo artwork, Apache-2.0).
const FAVICON_ICO: &[u8] = include_bytes!("../assets/favicon.ico");
const FAVICON_SVG: &[u8] = include_bytes!("../assets/favicon.svg");
const FAVICON_32: &[u8] = include_bytes!("../assets/favicon-32.png");
const APPLE_TOUCH_ICON: &[u8] = include_bytes!("../assets/apple-touch-icon.png");

fn icon(content_type: &'static str, bytes: &'static [u8]) -> impl IntoResponse {
    (
        [
            (header::CONTENT_TYPE, content_type),
            (header::CACHE_CONTROL, "public, max-age=86400"),
        ],
        bytes,
    )
}

/// The fonts the pages use (assets/fonts/), served by the portal itself. Each file name carries
/// the upstream font version, so they are cached for a year and never revalidated.
const FONT_FILES: &[(&str, &str, &[u8])] = &[
    (
        "plex-sans-v23-latin.woff2",
        "font/woff2",
        include_bytes!("../assets/fonts/plex-sans-v23-latin.woff2"),
    ),
    (
        "plex-mono-v23-400-latin.woff2",
        "font/woff2",
        include_bytes!("../assets/fonts/plex-mono-v23-400-latin.woff2"),
    ),
    (
        "plex-mono-v23-500-latin.woff2",
        "font/woff2",
        include_bytes!("../assets/fonts/plex-mono-v23-500-latin.woff2"),
    ),
    (
        "archivo-v25-latin.woff2",
        "font/woff2",
        include_bytes!("../assets/fonts/archivo-v25-latin.woff2"),
    ),
    (
        "OFL-IBM-Plex.txt",
        "text/plain; charset=utf-8",
        include_bytes!("../assets/fonts/OFL-IBM-Plex.txt"),
    ),
    (
        "OFL-Archivo.txt",
        "text/plain; charset=utf-8",
        include_bytes!("../assets/fonts/OFL-Archivo.txt"),
    ),
];

async fn font_file(Path(file): Path<String>) -> Response {
    match FONT_FILES.iter().find(|(name, _, _)| *name == file) {
        Some((_, content_type, bytes)) => (
            [
                (header::CONTENT_TYPE, *content_type),
                (header::CACHE_CONTROL, "public, max-age=31536000, immutable"),
            ],
            *bytes,
        )
            .into_response(),
        None => StatusCode::NOT_FOUND.into_response(),
    }
}

/// The social preview card (assets/og-card.html, rendered to PNG). Our own drawing.
const OG_CARD: &[u8] = include_bytes!("../assets/og-card.png");

/// Link-preview tags for the front page (Discord, chat apps, social sites).
fn preview_tags() -> String {
    let base = "https://fixtures.dutchmancad.xyz";
    let (title, desc) = (
        "CAD Fixture Recipes",
        "Run a Fixture Builder script in your own CAD to build standard test parts for open CAD readers. Download builders for Fusion, Inventor, SolidWorks and Solid Edge.",
    );
    format!(
        r##"<meta name="description" content="{desc}"><meta property="og:type" content="website"><meta property="og:site_name" content="CAD Fixture Recipes"><meta property="og:title" content="{title}"><meta property="og:description" content="{desc}"><meta property="og:url" content="{base}/"><meta property="og:image" content="{base}/og.png?v=3"><meta property="og:image:width" content="1200"><meta property="og:image:height" content="630"><meta property="og:image:alt" content="A small block with a check mark, and the words CAD Fixture Recipes"><meta name="twitter:card" content="summary_large_image"><meta name="twitter:title" content="{title}"><meta name="twitter:description" content="{desc}"><meta name="twitter:image" content="{base}/og.png?v=3"><meta name="theme-color" content="#1f6f5c">"##,
        base = esc(&base),
    )
}

/// Anonymous counts, aggregated across versions from the scoreboard's live data.
fn front_progress(c: &Connection, b: &Booklet) -> String {
    let Ok(data) = coverage_data(c, b) else {
        return String::new();
    };
    let mut out =
        String::from(r#"<div class="program-progress" aria-label="Live progress by program">"#);
    for name in ["Fusion", "Inventor", "SolidWorks", "Solid Edge"] {
        let Some(program) = data.scoreboard.programs.iter().find(|p| p.program == name) else {
            continue;
        };
        let received: usize = program.versions.iter().map(|v| v.counts.received).sum();
        let checked: usize = program.versions.iter().map(|v| v.counts.checked).sum();
        out.push_str(&format!(r#"<div><h3>{name}</h3><p><strong>{received}</strong> received <span>· {checked} checked</span></p></div>"#));
    }
    out.push_str("</div><p class=\"muted\">Live counts of distinct recipe files across versions. Repeat uploads count once per recipe and version.</p>");
    out
}

async fn root(State(st): St) -> Html<String> {
    let progress = st
        .conn()
        .map(|c| front_progress(&c, &st.content().booklet))
        .unwrap_or_default();
    Html(crate::html::fixture_page(
        "CAD Fixture Recipes",
        &format!("{}{BUILDER_STYLES}", preview_tags()),
        r##"<a href="/recipes">Recipes</a><a href="/builders/">Fixture Builders</a><a href="/scoreboard">Progress scoreboard</a>"##,
        &format!(
            r##"<main class="builder-home">
<section class="builder-hero" aria-labelledby="intro"><p class="eyebrow">CAD Fixture Recipes</p><h1 id="intro">Your CAD.<br>Our test parts.<br>One script.</h1><p class="lede">Run a Fixture Builder script in your own CAD. It builds our standard test parts for you.</p><p>Download, run, then upload the zip. No coding needed.</p><a class="btn" href="#programs">Choose your program ↓</a></section>
<section id="programs" aria-labelledby="program-heading"><h2 id="program-heading">Builders</h2><p>Please use a licensed copy.</p><p>Save and close your own work first. Leave your CAD alone while the script runs. The builders save native files, STEP copies and a zip. Partial batches help too.</p>{cards}</section>
<section id="next" aria-labelledby="next-heading"><p class="eyebrow">From your machine to the test collection</p><h2 id="next-heading">What happens next</h2><ol class="next-steps"><li><h3>Upload your files</h3><p>Join <a href="https://discord.gg/yTcseBEdeu">Discord</a> and type <b>/volunteer</b> for your private contributor link. Send the builder's zip to <b>Dutchy</b> in a direct message and say you used the Fixture Builder; Dutchy reads your program version from the zip. Prefer not to use Discord? Post the zip yourself to your private link's <b>/builder</b> address (multipart field <b>bundle</b>, optional <b>consent</b> private or cc0); it answers with a JSON receipt. (Your private page's <b>bulk upload</b> address is only for CAM design files.)</p></li><li><h3>Privacy comes first</h3><p>Before a Fusion file is released as CC0 it is checked for names, paths and email addresses. A file that does not pass is kept, but stays private.</p></li><li><h3>You choose what becomes public</h3><p>Choose <b>CC0</b> consent to make your files public. Without it, files stay private for testing. Public files appear on the <a href="/scoreboard">progress scoreboard</a>.</p></li></ol></section>
<section aria-labelledby="why"><h2 id="why">Why it matters</h2><p>Open CAD readers need small files with known shapes to test against. These standard parts help cadmpeg and SolidCraft read native CAD files correctly, one feature at a time. Each program and version adds a useful test.</p>{progress}<p><a href="/recipes">Browse every recipe, its numbers and its status in each program →</a> · <a href="/scoreboard">See the progress scoreboard →</a></p></section>
{hand}
<footer class="builder-footer"><a href="https://fixtures.dutchmancad.xyz">fixtures.dutchmancad.xyz</a><p class="muted">Already helping and lost your link? Ask in <a href="https://discord.gg/yTcseBEdeu">Discord</a> for a new one.</p></footer></main>"##,
            cards = builder_cards(),
            hand = HAND_PROGRAMS,
        ),
    ))
}

// ---------- step status ----------

#[derive(Clone, Copy, PartialEq, Eq, Debug)]
enum Status {
    Todo,
    Done,
    Unchecked,
    Attention,
    Skipped,
    /// A person checked by hand that the booklet skips this recipe in this program.
    NotNeeded,
    /// Starts from a file that isn't done yet.
    Locked,
    /// The team asked for this file again.
    Redo,
}

#[derive(Clone, Copy, PartialEq, Eq, PartialOrd, Ord, Debug)]
enum Priority {
    Baseline,
    Needed,
    Covered,
}

impl Priority {
    fn heading(self) -> &'static str {
        match self {
            Self::Baseline => "1. Baseline",
            Self::Needed => "2. We need these",
            Self::Covered => "3. Already covered",
        }
    }

    fn explanation(self, app: App) -> String {
        match self {
            Self::Baseline => "Everyone does these.".into(),
            Self::Needed => format!("Nobody has sent these yet for {}.", app.label()),
            Self::Covered => "Do these at the end.".into(),
        }
    }
}

struct Progress {
    booklet: Booklet,
    steps: Vec<Step>,
    deps: HashMap<String, Vec<Step>>,
    status: HashMap<String, Status>,
    latest: HashMap<String, Upload>,
    /// Open redo requests by step key (the newest one per step).
    redos: HashMap<String, Redo>,
    /// The version each redone step is on (2 after the first redo), open or answered.
    versions: HashMap<String, i64>,
    /// The baseline every helper makes first (step keys), so builds can be compared.
    baseline: Vec<String>,
    /// How many other helpers have a file for each step: the least covered come first.
    others: HashMap<String, usize>,
    /// Covered files still needed here: a missing twin or assembly starts from them.
    bases: HashSet<String>,
    /// Groups ("fusion:F10") with a file nobody has sent yet: made whole, from their first file.
    needed_groups: HashSet<String>,
    /// Recipes this volunteer is asked to do first, in order (their own batch).
    focus: Vec<String>,
    /// Their plan across several flows, if the team set one.
    plan: Option<Plan>,
}

/// One volunteer's plan across their flows: every file in the main flow first, then only the
/// core files in each other flow. Set with `fixture-portal plan HANDLE FLOW FILE…`.
#[derive(Clone, Debug, PartialEq)]
pub struct Plan {
    /// The flow to make in full, e.g. "creo-13".
    pub main: String,
    /// The files every other flow needs, e.g. "P01a".
    pub core: Vec<String>,
}

impl Plan {
    /// Stored as "creo-13|P01a,P02a".
    pub fn parse(s: &str) -> Option<Plan> {
        let (main, core) = s.split_once('|')?;
        App::from_key(main)?;
        let core: Vec<String> = core
            .split(',')
            .map(|x| x.trim().to_string())
            .filter(|x| !x.is_empty())
            .collect();
        Some(Plan {
            main: main.to_string(),
            core,
        })
    }

    pub fn store(&self) -> String {
        format!("{}|{}", self.main, self.core.join(","))
    }
}

/// `fixture-portal plan HANDLE …`; none for everyone else.
pub fn plan_for(c: &Connection, volunteer: i64) -> Option<Plan> {
    db::setting(c, &format!("plan_{volunteer}"))
        .ok()
        .flatten()
        .and_then(|s| Plan::parse(&s))
}

impl Progress {
    fn of(&self, s: &Step) -> Status {
        self.status.get(&s.key()).copied().unwrap_or(Status::Todo)
    }

    fn priority(&self, s: &Step) -> Priority {
        if self.baseline.contains(&s.key()) {
            Priority::Baseline
        } else if self.needed_groups.contains(&s.group()) || self.bases.contains(&s.key()) {
            Priority::Needed
        } else {
            Priority::Covered
        }
    }

    /// This app's groups with a file nobody has sent yet and something left to make, in order.
    fn needed_groups_of(&self, app: App) -> Vec<String> {
        let mut out: Vec<String> = Vec::new();
        for s in self.app_steps(app) {
            let g = s.recipe.clone();
            if self.needed_groups.contains(&s.group())
                && !out.contains(&g)
                && self
                    .app_steps(app)
                    .iter()
                    .any(|x| x.recipe == g && !self.finished(x))
            {
                out.push(g);
            }
        }
        out
    }

    /// "F10 (a–h, 5 still needed)", linking to the group's first file still to make.
    fn group_chip(&self, v: &Volunteer, app: App, recipe: &str) -> String {
        let files: Vec<&Step> = self
            .app_steps(app)
            .into_iter()
            .filter(|s| s.recipe == recipe)
            .collect();
        let still = files
            .iter()
            .filter(|s| {
                !self.finished(s)
                    && !self.baseline.contains(&s.key())
                    && self.others.get(&s.key()).copied().unwrap_or(0) == 0
            })
            .count();
        let span = match (files.first(), files.last()) {
            (Some(a), Some(b)) if files.len() > 1 => format!("{}–{}, ", a.variant, b.variant),
            _ => String::new(),
        };
        let start = files.iter().find(|s| !self.finished(s)).or(files.first());
        format!(
            r#"<a class="chip" href="{}">{} <span class="muted">({span}{still} still needed)</span></a>"#,
            start
                .map(|s| vurl(v, &format!("/step/{}", s.key())))
                .unwrap_or_default(),
            esc(recipe)
        )
    }

    fn finished(&self, s: &Step) -> bool {
        matches!(
            self.of(s),
            Status::Done | Status::Unchecked | Status::NotNeeded
        )
    }

    /// One small label beside the step page's title.
    fn label(&self, s: &Step) -> String {
        let label = if self.of(s) == Status::NotNeeded {
            return format!(
                r#"<span class="step-label">Not needed in {}</span>"#,
                esc(&s.app.label())
            );
        } else if self.finished(s) {
            "Done"
        } else {
            match self.priority(s) {
                Priority::Baseline => "Baseline",
                Priority::Needed => "We need this",
                Priority::Covered => "Already covered: do at the end",
            }
        };
        format!(r#"<span class="step-label">{label}</span>"#)
    }

    fn chip(&self, v: &Volunteer, s: &Step) -> String {
        format!(
            r#"<a class="chip {}" href="{}">{}{}</a>"#,
            chip_class(self.of(s)),
            vurl(v, &format!("/step/{}", s.key())),
            esc(&self.fid(s)),
            if self.finished(s) { " ✓" } else { "" }
        )
    }

    /// The file id with its redo version, e.g. "P04c" or "P04c-v2". A redone file never
    /// shares a name with the one it replaces, in their folder or in assemblies that use it.
    fn fid(&self, s: &Step) -> String {
        s.versioned_id(self.version(s))
    }

    /// The file name to save and drop, e.g. "P04c-v2.ipt".
    fn name(&self, s: &Step) -> String {
        s.file_name(self.version(s))
    }

    /// The name of the version before the current one (what a redo replaces).
    fn prev_fid(&self, s: &Step) -> String {
        s.versioned_id(self.version(s) - 1)
    }

    fn version(&self, s: &Step) -> i64 {
        self.versions.get(&s.key()).copied().unwrap_or(1)
    }

    /// The sets to do first: this volunteer's own batch in its order, then the sets the booklet
    /// marks high priority. The flag says whether it's from their batch.
    fn first_sets(&self) -> Vec<(&crate::booklet::Recipe, bool)> {
        let mine = self
            .focus
            .iter()
            .filter_map(|id| self.booklet.recipe(id))
            .map(|r| (r, true));
        let prio = self
            .booklet
            .recipes
            .iter()
            .filter(|r| r.priority && !self.focus.contains(&r.id))
            .map(|r| (r, false));
        mine.chain(prio).collect()
    }

    fn app_steps(&self, app: App) -> Vec<&Step> {
        self.steps.iter().filter(|s| s.app == app).collect()
    }

    /// True if the plan asks for this file: every file in the main flow, only the core files in
    /// the others. Without a plan, every file.
    fn wanted(&self, s: &Step) -> bool {
        if s.app.kind == Kind::Onshape { return self.latest.contains_key(&s.key()); }
        match &self.plan {
            None => true,
            Some(pl) => s.app.key() == pl.main || pl.core.contains(&s.file_id()),
        }
    }

    /// The files this app's flow asks for, in order.
    fn app_wanted(&self, app: App) -> Vec<&Step> {
        self.app_steps(app)
            .into_iter()
            .filter(|s| self.wanted(s))
            .collect()
    }

    /// The next file to do in this app's flow, starting after `current`.
    fn next_after(&self, app: App, current: Option<&str>) -> Option<&Step> {
        if app.kind == Kind::Onshape { return None; }
        let steps = self.app_steps(app);
        let start = current
            .and_then(|k| steps.iter().position(|s| s.key() == k))
            .map(|i| i + 1)
            .unwrap_or(0);
        let all: Vec<&Step> = steps[start..]
            .iter()
            .chain(steps[..start].iter())
            .copied()
            .filter(|s| self.wanted(s))
            .collect();
        let ready = |s: &Step, want: Status| self.of(s) == want && self.blockers(s).is_empty();
        // 0. This volunteer's own batch, recipe by recipe in the order asked.
        for id in &self.focus {
            for want in [Status::Redo, Status::Todo, Status::Attention] {
                if let Some(s) = all.iter().find(|s| s.recipe == *id && ready(s, want)) {
                    return Some(s);
                }
            }
        }
        // 1. The baseline everyone makes, 2. redos the team asked for (a twin waits for its
        // redone base), 3. Needed files, high-priority recipes first, 4. Covered files with the
        // fewest other helpers, 5. what was skipped.
        for want in [Status::Redo, Status::Todo, Status::Attention] {
            if let Some(s) = all
                .iter()
                .find(|s| self.priority(s) == Priority::Baseline && ready(s, want))
            {
                return Some(s);
            }
        }
        if let Some(s) = all.iter().find(|s| ready(s, Status::Redo)) {
            return Some(s);
        }
        for priority in [Priority::Needed, Priority::Covered] {
            let pick = steps
                .iter()
                .enumerate()
                .filter(|(_, s)| {
                    self.wanted(s)
                        && self.priority(s) == priority
                        && (ready(s, Status::Todo) || ready(s, Status::Attention))
                })
                .min_by_key(|(i, _)| *i);
            if let Some((_, s)) = pick {
                return Some(s);
            }
        }
        all.iter().find(|s| ready(s, Status::Skipped)).copied()
    }

    /// The files this one starts from that aren't done yet.
    fn blockers(&self, s: &Step) -> Vec<&Step> {
        self.deps
            .get(&s.key())
            .map(|d| {
                d.iter()
                    .filter(|x| {
                        !matches!(
                            self.of(x),
                            Status::Done | Status::Unchecked | Status::NotNeeded
                        )
                    })
                    .collect()
            })
            .unwrap_or_default()
    }

    /// Open redos in this app's order.
    fn open_redos(&self, app: Option<App>) -> Vec<(&Step, &Redo)> {
        self.steps
            .iter()
            .filter(|s| app.is_none_or(|a| s.app == a))
            .filter_map(|s| self.redos.get(&s.key()).map(|r| (s, r)))
            .collect()
    }

    fn done_count(&self) -> usize {
        self.steps
            .iter()
            .filter(|s| {
                matches!(
                    self.of(s),
                    Status::Done | Status::Unchecked | Status::NotNeeded
                )
            })
            .count()
    }

    fn app_done(&self, app: App) -> usize {
        self.app_wanted(app)
            .into_iter()
            .filter(|s| {
                matches!(
                    self.of(s),
                    Status::Done | Status::Unchecked | Status::NotNeeded
                )
            })
            .count()
    }
}

fn progress(c: &Connection, content: &Content, v: &Volunteer) -> Result<Progress, AppError> {
    let apps = steps::parse_apps(&v.apps);
    let mut steps = steps::steps_for(&content.booklet, &apps);
    // Recipe order, and inside a group a, b, c…, whatever each file's state.
    let pos: HashMap<&str, usize> = content
        .booklet
        .recipes
        .iter()
        .enumerate()
        .map(|(i, r)| (r.id.as_str(), i))
        .collect();
    steps.sort_by_key(|s| {
        (
            s.app.kind.flow_rank(s.recipe.chars().next().unwrap_or('?')),
            pos.get(s.recipe.as_str()).copied(),
            s.variant,
        )
    });
    let mut latest: HashMap<String, Upload> = HashMap::new();
    for u in db::uploads_for(c, v.id)? {
        // Samples remain in the upload history, but cannot satisfy or reopen a recipe.
        if u.verdict == "sample" {
            continue;
        }
        if u.step.starts_with("fusion:M")
            && matches!(
                ext_of(&u.stored_path).as_str(),
                "nc" | "tap" | "txt" | "tools"
            )
        {
            continue;
        }
        latest.insert(u.step.clone(), u);
    }
    let mut status = HashMap::new();
    for s in db::skips_for(c, v.id)? {
        status.insert(s, Status::Skipped);
    }
    for (k, u) in &latest {
        let st = match u.verdict.as_str() {
            "match" => Status::Done,
            "not_needed" => Status::NotNeeded,
            "mismatch" if u.kept => Status::Done,
            "mismatch" => Status::Attention,
            _ => Status::Unchecked,
        };
        status.insert(k.clone(), st);
    }
    // A redo is open until a newer file than the one we asked about arrives.
    let mut redos = HashMap::new();
    let mut versions = HashMap::new();
    for r in db::redos_for(c, v.id)? {
        let n = versions.entry(r.step.clone()).or_insert(1);
        *n = (*n).max(r.version);
        let newer = latest
            .get(&r.step)
            .is_some_and(|u| r.after_upload.is_none_or(|a| u.id > a));
        if !newer {
            status.insert(r.step.clone(), Status::Redo);
            redos.insert(r.step.clone(), r);
        }
    }
    // Lock what starts from an unfinished file. Dependencies come earlier in the order, so one
    // pass sees their final status.
    let mut deps = HashMap::new();
    for s in &steps {
        let d = steps::deps(&content.booklet, s);
        let has_upload = latest.contains_key(&s.key());
        let blocked = d.iter().any(|x| {
            !matches!(
                status.get(&x.key()),
                Some(Status::Done | Status::Unchecked | Status::NotNeeded)
            )
        });
        if blocked && !has_upload {
            status.insert(s.key(), Status::Locked);
        }
        deps.insert(s.key(), d);
    }
    let baseline: Vec<String> = apps
        .iter()
        .flat_map(|a| {
            baseline_for(c, a.kind)
                .into_iter()
                .map(move |id| format!("{}:{id}", a.key()))
        })
        .filter(|k| steps.iter().any(|s| s.key() == *k))
        .collect();
    let others = db::step_helpers(c, v.id)?;
    let bases = deps
        .iter()
        .filter(|(k, _)| {
            !baseline.contains(*k)
                && others.get(*k).copied().unwrap_or(0) == 0
                && !matches!(
                    status.get(*k),
                    Some(Status::Done | Status::Unchecked | Status::NotNeeded)
                )
        })
        .flat_map(|(_, d)| d.iter().map(|b| b.key()))
        .collect();
    let needed_groups = steps
        .iter()
        .filter(|s| {
            !baseline.contains(&s.key())
                && others.get(&s.key()).copied().unwrap_or(0) == 0
                && !matches!(
                    status.get(&s.key()),
                    Some(Status::Done | Status::Unchecked | Status::NotNeeded)
                )
        })
        .map(|s| s.group())
        .collect();
    let focus = focus_for(c, v.id);
    let plan = plan_for(c, v.id);
    Ok(Progress {
        booklet: content.booklet.clone(),
        steps,
        deps,
        status,
        latest,
        redos,
        versions,
        baseline,
        others,
        bases,
        needed_groups,
        focus,
        plan,
    })
}

fn chip_class(s: Status) -> &'static str {
    match s {
        Status::Todo => "",
        Status::Done => "done",
        Status::Unchecked => "unchecked",
        Status::Attention => "attn",
        Status::Skipped => "skip",
        Status::NotNeeded => "notneeded",
        Status::Locked => "locked",
        Status::Redo => "redo",
    }
}

// ---------- volunteer pages ----------

/// A volunteer's page address. Pages live under /me (the browser is signed in by a cookie),
/// so the private link never shows in the address bar, history, or screenshots.
fn vurl(_v: &Volunteer, rest: &str) -> String {
    format!("/me{rest}")
}

fn top_right(v: &Volunteer) -> String {
    format!(
        r#"<a href="{base}/booklet.pdf" download>Booklet (PDF)</a> · <a href="{}">My progress</a> · <a href="/me/files">Your own files</a> · <a href="/me/signout" class="muted">Sign out</a>{}"#,
        vurl(v, ""),
        crate::intercom::loader(v),
        base = esc(&crate::base_url()),
    )
}

async fn vol_home(State(st): St, Path(token): Path<String>) -> R {
    let v = st.volunteer(&token)?;
    let content = st.content();
    if v.card.is_none() {
        return Ok(Html(card_page(&v, &content.booklet)).into_response());
    }
    if steps::parse_apps(&v.apps).is_empty() {
        return Ok(Html(apps_page(
            &v,
            &coverage_html(
                &*st.conn()?,
                &st.content().booklet,
                &steps::parse_apps(&v.apps),
            ),
        ))
        .into_response());
    }
    let c = st.conn()?;
    let p = progress(&c, &content, &v)?;
    let qs = db::questions_for(&c, v.id, None)?;
    drop(c);
    let versions = card_versions(&v);
    let mut body = format!(
        r#"<h1>Hi {h}</h1><p class="muted">Booklet version {ver}. Each app is its own flow: one file per screen, in order. Press Continue, or click any box to jump to that file.</p>"#,
        h = esc(&v.handle),
        ver = esc(&content.booklet.version)
    );
    body.push_str(&booklet_link(&st));
    // A plan replaces Start here: it says exactly what to make, in which flow.
    match plan_panel(&p, &v) {
        Some(h) => body.push_str(&h),
        None => body.push_str(&priority_panel(&p, &v)),
    }
    body.push_str(&redo_panel(&p, &v));
    for app in steps::parse_apps(&v.apps) {
        if app.kind == Kind::Onshape {
            body.push_str(&onshape_own_designs(&v));
            body.push_str(&format!("<p>{} previously submitted recipe files done.</p>", p.app_done(app)));
            continue;
        }
        let total = p.app_wanted(app).len();
        let done = p.app_done(app);
        let pct = (done * 100).checked_div(total).unwrap_or(0);
        let ver = versions
            .get(&app.key())
            .map(|x| x.strip_prefix(&app.label()).unwrap_or(x).trim().to_string())
            .filter(|x| !x.is_empty())
            .map(|x| format!(" <span class=\"muted\">· {}</span>", esc(&x)))
            .unwrap_or_default();
        body.push_str(&format!(
            r#"<div class="panel"><h2 style="margin-top:0">{label}{ver}</h2><b>{done} of {total} files done</b><div class="meter"><i style="width:{pct}%"></i></div>
<p class="muted">Upload each file on its own screen. Also keep a copy of every file in <span class="mono">{folder}</span> as your backup.</p>"#,
            label = app.label(),
            folder = esc(&folder_name(&v, app))
        ));
        body.push_str(&fresh_release_note(app));
        if app.kind == Kind::Fusion {
            body.push_str(r#"<p>CAM: <a href="/agents.txt">Agent guide (plain text)</a> · <a href="/cam-recipes.json">Recipes (JSON)</a>. Send one ZIP to your private link's <span class="mono">/bulk</span> address.</p>"#);
        }
        let core_only = p.plan.as_ref().is_some_and(|pl| pl.main != app.key());
        if core_only {
            body.push_str(&format!(
                r#"<p>Your plan asks for only these {total} files in {}, each made fresh in it. Leave the rest of its list.</p>"#,
                app.label()
            ));
        }
        // This volunteer's own batch that this app still has files left in.
        for (r, mine) in p
            .first_sets()
            .into_iter()
            .filter(|(_, mine)| !core_only && *mine)
        {
            let left: Vec<&Step> = p
                .app_steps(app)
                .into_iter()
                .filter(|s| {
                    s.recipe == r.id
                        && !matches!(
                            p.of(s),
                            Status::Done | Status::Unchecked | Status::NotNeeded
                        )
                })
                .collect();
            if let Some(first) = left.first() {
                body.push_str(&format!(
                    r#"<p><span class="prio">{}</span><a href="{}"><b>{} {}</b></a>: {} file{} left. These help us most right now.</p>"#,
                    if mine { "For you" } else { "High priority" },
                    vurl(&v, &format!("/step/{}", first.key())),
                    esc(&r.id),
                    steps::title(&r.id),
                    left.len(),
                    if left.len() == 1 { "" } else { "s" },
                ));
            }
        }
        match p.next_after(app, None) {
            Some(n) => body.push_str(&format!(
                r#"<div class="row"><a class="btn" href="{}">{} {}: {}</a></div>"#,
                vurl(&v, &format!("/flow/{}", app.key())),
                if done == 0 { "Start" } else { "Continue" },
                app.label(),
                esc(&p.name(n))
            )),
            None if core_only => body.push_str(&format!(
                "<p class=\"ok\"><b>{}: all the files your plan asks for are in. Thank you!</b></p>",
                app.label()
            )),
            None => body.push_str(&format!(
                "<p class=\"ok\"><b>{} flow done. Thank you!</b> Everything you uploaded is already with us, so there's nothing more to send. Keep your backup folder until we confirm the set.</p>",
                app.label()
            )),
        }
        body.push_str(&format!(
            r#" <a class="btn ghost" href="{}">Browse all {} files</a></div>"#,
            vurl(&v, &format!("/toc/{}", app.key())),
            p.app_steps(app).len()
        ));
    }
    let answered: Vec<&Question> = qs
        .iter()
        .filter(|q| q.answer.is_some() || q.ai_answer.is_some())
        .collect();
    if !answered.is_empty() {
        body.push_str("<h2>Answers to your questions</h2>");
        for q in answered.iter().rev().take(5) {
            if let Some(s) = Step::parse(&q.step) {
                body.push_str(&format!(
                    r#"<p><a href="{}#questions">{} ({})</a>: {}</p>"#,
                    vurl(&v, &format!("/step/{}", s.key())),
                    esc(&s.file_id()),
                    s.app.label(),
                    esc(&truncate(&q.text, 80))
                ));
            }
        }
    }
    body.push_str(&format!(
        r#"<p class="muted" style="margin-top:20px">Green: done. Blue-gray: received, we check it by hand. Red: needs another look. Purple: we asked for it again. Yellow: skipped. Faded: waits for the file it starts from.</p>
<p class="linkrow"><a href="{}">Add or remove an app</a> · <a href="{}">{}</a></p>"#,
        vurl(&v, "/apps"),
        vurl(&v, "/about"),
        if card_json(&v).get("cc0").and_then(|x| x.as_bool()).unwrap_or(false) {
            "Your files: public test collection (CC0). Change"
        } else {
            "Your files: private, testing only. Change"
        }
    ));
    body.push_str(&coverage_html(
        &*st.conn()?,
        &st.content().booklet,
        &steps::parse_apps(&v.apps),
    ));
    let qs_general: Vec<Question> = qs.iter().filter(|q| q.step == "general").cloned().collect();
    // Trusted volunteers have the team chat for anything general.
    if !v.trusted {
        body.push_str(&widget(
            &v,
            "general",
            "General question",
            &qs_general,
            false,
        ));
    }
    Ok(Html(page("My progress", &top_right(&v), &body)).into_response())
}

/// One volunteer's own batch: recipe ids they're asked to do first, in order. Set with
/// `fixture-portal focus HANDLE RECIPE…`; empty for everyone else.
pub fn focus_for(c: &Connection, volunteer: i64) -> Vec<String> {
    db::setting(c, &format!("focus_{volunteer}"))
        .ok()
        .flatten()
        .unwrap_or_default()
        .split(',')
        .map(|x| x.trim().to_string())
        .filter(|x| !x.is_empty())
        .collect()
}

/// The baseline for an app: the few files every helper makes first, so different builds can be
/// compared on the same parts. Set with `fixture-portal baseline KIND ID…`; these are the defaults.
pub fn baseline_for(c: &Connection, kind: Kind) -> Vec<String> {
    let set = db::setting(c, &format!("baseline_{}", kind.key()))
        .ok()
        .flatten();
    match set {
        Some(s) => s
            .split(',')
            .map(|x| x.trim().to_string())
            .filter(|x| !x.is_empty())
            .collect(),
        None => match kind {
            Kind::Fusion => ["F01a", "F01b", "F03a", "F07a", "F10a"],
            Kind::Onshape => ["O01a", "O02a", "O04a", "O06a", "O09a"],
            Kind::Inventor
            | Kind::SolidWorks
            | Kind::Creo
            | Kind::Catia
            | Kind::Nx
            | Kind::SolidEdge
            | Kind::Alibre => ["P01a", "P01b", "P03a", "S01a", "A01a"],
        }
        .iter()
        .map(|x| x.to_string())
        .collect(),
    }
}

/// "Your plan": the main flow in full first, then the core files in each other flow, with
/// where to go next. None without a plan.
fn onshape_own_designs(v: &Volunteer) -> String {
    format!(r#"<div class="panel"><h2>Onshape: send your own design</h2><p>Our builder makes all the Onshape fixtures (O, P and X), so you don't need to draw them. What helps most is an <span class="mono">.onshape-bundle</span> of one of your own designs that Dutchman doesn't convert properly.</p><p>In Dutchman, choose the Onshape option, paste the Part Studio tab's address (<span class="mono">cad.onshape.com/documents/.../w/.../e/...</span>), and connect Onshape the first time. Dutchman saves the bundle beside the design. CAD Lifeboat can also make the bundle. Your keys stay on your computer; never upload them or paste them into the portal.</p><p><a class="btn" href="{}">Upload your own design bundle</a></p><p>Previously submitted recipe files still count and remain in your upload history.</p></div>"#, vurl(v, "/files"))
}

fn plan_panel(p: &Progress, v: &Volunteer) -> Option<String> {
    let pl = p.plan.as_ref()?;
    let apps = steps::parse_apps(&v.apps);
    let main = apps.iter().copied().find(|a| a.key() == pl.main)?;
    if main.kind == Kind::Onshape { return Some(onshape_own_designs(v)); }
    let others: Vec<App> = apps.iter().copied().filter(|a| *a != main && a.kind != Kind::Onshape).collect();
    let (done, total) = (p.app_done(main), p.app_wanted(main).len());
    let chip = |s: &Step| p.chip(v, s);
    let main_next = p.next_after(main, None);
    let mut h = format!(
        r#"<div class="panel prio-panel"><h2 style="margin-top:0"><span class="prio">For you</span>Your plan</h2><ol class="plan">
<li><b>First, all of {l}.</b> Work down its list in order, every file. <span class="muted">{done} of {total} done.</span>{btn}</li>"#,
        l = main.label(),
        btn = main_next
            .map(|n| format!(
                r#"<div class="row"><a class="btn" href="{}">{} {}: {}</a></div>"#,
                vurl(v, &format!("/step/{}", n.key())),
                if done == 0 { "Start" } else { "Continue" },
                main.label(),
                esc(&p.name(n))
            ))
            .unwrap_or_else(|| " <b class=\"ok\">Done, thank you!</b>".to_string()),
    );
    if !others.is_empty() {
        let names: Vec<String> = others.iter().map(|a| a.label()).collect();
        let mut rows = String::new();
        for a in &others {
            let want = p.app_wanted(*a);
            let left = want
                .iter()
                .filter(|s| {
                    !matches!(
                        p.of(s),
                        Status::Done | Status::Unchecked | Status::NotNeeded
                    )
                })
                .count();
            rows.push_str(&format!(
                r#"<div class="planrow"><b>{}</b> {} <span class="muted">{}</span></div>"#,
                a.label(),
                want.iter().map(|s| chip(s)).collect::<Vec<_>>().join(" "),
                if left == 0 {
                    "all in".to_string()
                } else {
                    format!("{left} left")
                }
            ));
        }
        h.push_str(&format!(
            r#"<li><b>Then, in each of {}:</b> only these {} files. {FRESH_RELEASE_RULE} Leave the rest of those lists.{rows}</li>"#,
            oxford(&names),
            pl.core.len()
        ));
    }
    h.push_str("</ol></div>");
    Some(h)
}

/// "A, B, and C".
fn oxford(items: &[String]) -> String {
    match items {
        [] => String::new(),
        [a] => a.clone(),
        [a, b] => format!("{a} and {b}"),
        [rest @ .., last] => format!("{}, and {last}", rest.join(", ")),
    }
}

/// The baseline, missing files, and covered files (last) for each chosen flow.
fn priority_panel(p: &Progress, v: &Volunteer) -> String {
    let mut rows = String::new();
    let mine: Vec<_> = p.first_sets().into_iter().filter(|(_, m)| *m).collect();
    let focus = set_rows(p, v, &mine, &mut None);
    if !focus.is_empty() {
        rows.push_str(&format!("<ul>{focus}</ul>"));
    }
    for app in steps::parse_apps(&v.apps) {
        if app.kind == Kind::Onshape { continue; }
        rows.push_str(&format!("<h3>{}</h3><ol class=\"plan\">", app.label()));
        let mut current = false;
        // Needed files come as whole groups, each started from its first file.
        let groups = p.needed_groups_of(app);
        for priority in [Priority::Baseline, Priority::Needed, Priority::Covered] {
            let files: Vec<_> = p
                .app_steps(app)
                .into_iter()
                .filter(|s| p.priority(s) == priority)
                .collect();
            let left = files
                .iter()
                .filter(|s| {
                    !matches!(
                        p.of(s),
                        Status::Done | Status::Unchecked | Status::NotNeeded
                    )
                })
                .count();
            let state = if left == 0 {
                "done"
            } else if !current {
                current = true;
                "current"
            } else {
                ""
            };
            let chips = match priority {
                Priority::Baseline => files
                    .iter()
                    .map(|s| p.chip(v, s))
                    .collect::<Vec<_>>()
                    .join(" "),
                Priority::Needed => groups
                    .iter()
                    .take(6)
                    .map(|g| p.group_chip(v, app, g))
                    .collect::<Vec<_>>()
                    .join(" "),
                Priority::Covered => format!(
                    r#"<a href="{}">See the full list</a>"#,
                    vurl(v, &format!("/toc/{}", app.key()))
                ),
            };
            let more = if priority == Priority::Needed && groups.len() > 6 {
                format!(
                    r#" <a href="{}">and {} more groups</a>"#,
                    vurl(v, &format!("/toc/{}", app.key())),
                    groups.len() - 6
                )
            } else {
                String::new()
            };
            rows.push_str(&format!(r#"<li class="{state}"><b>{tick}{title}</b> <span class="muted">({left} left)</span><div class="muted">{explanation}</div><div class="chips">{chips}{more}</div></li>"#,
                tick = if left == 0 { "✓ " } else { "" },
                title = priority.heading(),
                explanation = esc(&priority.explanation(app)),
            ));
        }
        rows.push_str("</ol>");
        if let Some(s) = p.next_after(app, None) {
            rows.push_str(&format!(
                r#"<div class="row"><a class="btn" href="{}">Start with {}</a></div>"#,
                vurl(v, &format!("/step/{}", s.key())),
                esc(&p.name(s))
            ));
        }
    }
    format!(r#"<div class="panel prio-panel"><h2 style="margin-top:0">Start here</h2>{rows}</div>"#)
}

/// The "Start here" rows for a list of sets, each with the files left and where to begin.
fn set_rows<'a>(
    p: &'a Progress,
    v: &Volunteer,
    sets: &[(&crate::booklet::Recipe, bool)],
    start: &mut Option<&'a Step>,
) -> String {
    let mut rows = String::new();
    for (r, mine) in sets {
        let left: Vec<&Step> = p
            .steps
            .iter()
            .filter(|s| {
                s.recipe == r.id
                    && s.app.kind != Kind::Onshape
                    && !matches!(
                        p.of(s),
                        Status::Done | Status::Unchecked | Status::NotNeeded
                    )
            })
            .collect();
        let Some(first) = left.first() else { continue };
        let ready = left.iter().find(|s| p.blockers(s).is_empty());
        *start = start.or(ready.copied());
        let waits = match ready {
            Some(_) => String::new(),
            None => p
                .blockers(first)
                .first()
                .map(|b| format!(r#" <span class="muted">(after {})</span>"#, esc(&p.fid(b))))
                .unwrap_or_default(),
        };
        rows.push_str(&format!(
            r#"<li>{}<a href="{}"><b>{} {}</b></a> <span class="muted">{}</span>{waits}: {} file{} left. {} {}</li>"#,
            if *mine { r#"<span class="prio">For you</span>"# } else { "" },
            vurl(v, &format!("/step/{}", first.key())),
            esc(&r.id),
            steps::title(&r.id),
            first.app.label(),
            left.len(),
            if left.len() == 1 { "" } else { "s" },
            // What the set is about: the recipe's first sentence, or its second when the first only
            // says which file it starts from ("Copy of F10a, …").
            strip_tags(&r.make_html)
                .split(". ")
                .find(|x| !x.starts_with("Copy of "))
                .map(|x| format!("{}.", esc(x.trim_end_matches('.'))))
                .unwrap_or_default(),
            drawing_link(&p.booklet, first)
        ));
    }
    rows
}

/// "We'd like these again": the open redo requests, each with its reason, and where to start.
fn redo_panel(p: &Progress, v: &Volunteer) -> String {
    let open: Vec<_> = p.open_redos(None).into_iter().filter(|(s, _)| s.app.kind != Kind::Onshape).collect();
    if open.is_empty() {
        return String::new();
    }
    let mut h = format!(
        r#"<div class="panel redo-panel"><h2 style="margin-top:0">We'd like {} again</h2><p>Your first versions stay with us. Redo each one from the recipe on its screen and drop it there; files that start from another wait until that one is redone. Each redo gets a new name ending in <span class="mono">-v2</span>, so keep your first files as they are.</p><ol class="redolist">"#,
        if open.len() == 1 {
            "one file".to_string()
        } else {
            format!("{} files", open.len())
        }
    );
    let link = |s: &Step| {
        format!(
            r#"<a class="mono" href="{}"><b>{}</b></a>"#,
            vurl(v, &format!("/step/{}", s.key())),
            esc(&p.fid(s)),
        )
    };
    // A twin waiting for its own redone 'a' is listed under that 'a'.
    let waits_on_own_a = |s: &Step| {
        s.variant != 'a'
            && p.blockers(s)
                .iter()
                .any(|b| b.recipe == s.recipe && b.variant == 'a')
    };
    // A twin asked for because its 'a' was redone, now that the new 'a' is in.
    let remade = |s: &Step, r: &Redo| {
        s.variant != 'a'
            && !waits_on_own_a(s)
            && r.reason
                .starts_with(&format!("{}a is being redone", s.recipe))
    };
    let mut listed: Vec<String> = Vec::new();
    for (s, r) in &open {
        if waits_on_own_a(s) || listed.contains(&s.key()) {
            continue;
        }
        if remade(s, r) {
            let set: Vec<&Step> = open
                .iter()
                .filter(|(t, tr)| t.app == s.app && t.recipe == s.recipe && remade(t, tr))
                .map(|(t, _)| *t)
                .collect();
            if set.len() > 1 {
                listed.extend(set.iter().map(|t| t.key()));
                h.push_str(&format!(
                    r#"<li>{} <span class="muted">{}</span><br>Your new {} is in. Open it, make each twin's one change again, and save each under its new name.</li>"#,
                    set.iter().map(|t| link(t)).collect::<Vec<_>>().join(", "),
                    s.app.label(),
                    esc(&p.fid(&Step { app: s.app, recipe: s.recipe.clone(), variant: 'a' }))
                ));
                continue;
            }
        }
        let waits = p
            .blockers(s)
            .first()
            .map(|b| format!(r#" <span class="muted">(after {})</span>"#, esc(&p.fid(b))))
            .unwrap_or_default();
        h.push_str(&format!(
            r#"<li>{} <span class="muted">{}</span>{waits}<br>{}"#,
            link(s),
            s.app.label(),
            esc(&r.reason)
        ));
        let twins: Vec<String> = open
            .iter()
            .filter(|(t, _)| t.app == s.app && t.recipe == s.recipe && waits_on_own_a(t))
            .map(|(t, _)| link(t))
            .collect();
        if !twins.is_empty() {
            h.push_str(&format!(
                r#"<br><span class="muted">Then its twins</span> {}<span class="muted">: open the new {}, make each twin's one change again, and save each under its new name.</span>"#,
                twins.join(", "),
                esc(&p.fid(s))
            ));
        }
        h.push_str("</li>");
    }
    h.push_str("</ol>");
    if let Some((s, _)) = open.iter().find(|(s, _)| p.blockers(s).is_empty()) {
        h.push_str(&format!(
            r#"<div class="row"><a class="btn" href="{}">Start with {}</a></div>"#,
            vurl(v, &format!("/step/{}", s.key())),
            esc(&p.name(s))
        ));
    }
    h.push_str("</div>");
    h
}

pub fn truncate(s: &str, n: usize) -> String {
    if s.chars().count() <= n {
        s.to_string()
    } else {
        format!("{}…", s.chars().take(n).collect::<String>())
    }
}

/// Three small pictures of the whole job: build, make the twin, and upload it to be checked.
/// Our own drawings; no app screenshots or icons.
const WELCOME_ART: &str = r##"<div class="steps3">
<figure class="art"><svg viewBox="10 72 180 150" role="img" aria-label="A small block, 20 by 30 by 10 millimeters">
<polygon points="110,88 165.4,120 82.3,168 26.9,136" fill="#e2efe9" stroke="#1d2321" stroke-width="1.5"/>
<polygon points="26.9,168 82.3,200 82.3,168 26.9,136" fill="#c9dfd5" stroke="#1d2321" stroke-width="1.5"/>
<polygon points="165.4,152 82.3,200 82.3,168 165.4,120" fill="#b3d1c4" stroke="#1d2321" stroke-width="1.5"/>
<text x="96" y="218" text-anchor="middle" class="lbl">20 × 30 × 10 mm</text>
</svg><figcaption><b>1 · Build a tiny part</b>Follow the recipe on screen. Example: <span class="mono">P01a</span> is a 20 × 30 mm rectangle pulled up 10 mm.</figcaption></figure>
<figure class="art"><svg viewBox="10 72 180 150" role="img" aria-label="The same block, now 12 millimeters tall">
<polygon points="110,81.6 165.4,113.6 82.3,161.6 26.9,129.6" fill="#e2efe9" stroke="#1d2321" stroke-width="1.5"/>
<polygon points="26.9,168 82.3,200 82.3,161.6 26.9,129.6" fill="#c9dfd5" stroke="#1d2321" stroke-width="1.5"/>
<polygon points="165.4,152 82.3,200 82.3,161.6 165.4,113.6" fill="#b3d1c4" stroke="#1d2321" stroke-width="1.5"/>
<line x1="82.3" y1="161.6" x2="82.3" y2="200" stroke="#1f6f5c" stroke-width="4"/>
<text x="90" y="216" class="lbl acc">10 → 12</text><text x="20" y="216" class="lbl">height</text>
</svg><figcaption><b>2 · Make its twin</b>Open <span class="mono">P01a</span>, change one thing, <i>Save As</i> <span class="mono">P01b</span>. Here: 10 mm becomes 12 mm.</figcaption></figure>
<figure class="art"><svg viewBox="10 30 180 170" role="img" aria-label="An upload box with a green tick: P01b matches the recipe">
<rect x="18" y="40" width="164" height="120" rx="12" fill="#fff" stroke="#d9dfdb" stroke-width="1.5"/>
<rect x="18" y="40" width="6" height="120" rx="3" fill="#1f6f5c"/>
<rect x="40" y="58" width="74" height="22" rx="11" fill="#f6f7f5" stroke="#d9dfdb"/>
<text x="51" y="73" class="mono-t">P01b.ipt</text>
<path d="M150 80 v-22 m-8 8 l8 -8 l8 8" fill="none" stroke="#5b6662" stroke-width="2.5" stroke-linecap="round" stroke-linejoin="round"/>
<circle cx="56" cy="122" r="14" fill="#1f6f5c"/>
<path d="M49 122 l5 5 l9 -10" fill="none" stroke="#fff" stroke-width="3" stroke-linecap="round" stroke-linejoin="round"/>
<text x="78" y="119" class="lbl">Matches</text><text x="78" y="134" class="lbl">the recipe</text>
<text x="100" y="186" text-anchor="middle" class="lbl">checked in seconds</text>
</svg><figcaption><b>3 · Upload it here</b>We check it right away. If something's off, you'll see what and why. Then on to the next one.</figcaption></figure>
</div>"##;

/// The rules, one row each, in plain words, with a small drawing of our own.
const RULES: &str = r##"<div class="rulebox">
<div class="rrow"><svg viewBox="0 0 80 64" aria-hidden="true"><path d="M30 10 L30 50 L40 41 L47 56 L54 53 L47 38 L60 38 Z" fill="#fff" stroke="#1d2321" stroke-width="1.8" stroke-linejoin="round"/></svg>
<div><b>By hand, from the default millimeter template</b><p>Start each new part from your app's standard metric (mm) template, and build it yourself: no scripts, macros, plugins, AI tools, or downloaded or library parts. Templates carry their own materials and settings into the file, so the default keeps everyone's files comparable. Using a different one? That's fine, just tell us when you pick your app.</p></div></div>
<div class="rrow"><svg viewBox="0 0 80 64" aria-hidden="true">
<line x1="24" y1="30" x2="53" y2="13" stroke="#1d2321" stroke-width="1.5" marker-end="url(#ar)"/><line x1="25" y1="32" x2="52" y2="32" stroke="#1d2321" stroke-width="1.5" marker-end="url(#ar)"/><line x1="24" y1="34" x2="53" y2="51" stroke="#1d2321" stroke-width="1.5" marker-end="url(#ar)"/>
<circle cx="15" cy="32" r="10" fill="#1f6f5c"/><text x="15" y="36.5" class="gw">a</text>
<circle cx="64" cy="10" r="8.5" fill="#e2efe9" stroke="#1d2321"/><text x="64" y="14" class="g">b</text>
<circle cx="64" cy="32" r="8.5" fill="#e2efe9" stroke="#1d2321"/><text x="64" y="36" class="g">c</text>
<circle cx="64" cy="54" r="8.5" fill="#e2efe9" stroke="#1d2321"/><text x="64" y="58" class="g">d</text></svg>
<div><b>Every twin starts from a</b><p>Make <span class="mono">P04a</span> and save it. For <span class="mono">P04b</span>, open <span class="mono">P04a</span>, change the one thing, and <i>Save As</i> <span class="mono">P04b</span>. For <span class="mono">P04c</span>, open <span class="mono">P04a</span> again, not <span class="mono">P04b</span>. Each twin then differs from <span class="mono">a</span> by exactly one change, which is how we find where that change lives in the file.</p></div></div>
<div class="rrow"><svg viewBox="0 0 80 64" aria-hidden="true"><rect x="22" y="20" width="28" height="38" fill="none" stroke="#1d2321" stroke-width="2"/>
<line x1="23" y1="14" x2="49" y2="14" stroke="#1f6f5c" stroke-width="1.3" marker-start="url(#ar)" marker-end="url(#ar)"/><text x="36" y="10" class="gs">20</text>
<line x1="57" y1="21" x2="57" y2="57" stroke="#1f6f5c" stroke-width="1.3" marker-start="url(#ar)" marker-end="url(#ar)"/><text x="68" y="42" class="gs">30</text>
<circle cx="36" cy="39" r="2.6" fill="#1d2321"/></svg>
<div><b>Fully constrain every sketch</b><p>Dimension or constrain every line and point until nothing can move, including the point a hole sits on: snap it to a projected point, or dimension it from the origin. A point dropped by eye looks the same but is stored differently.</p></div></div>
<div class="rrow"><svg viewBox="0 0 80 64" aria-hidden="true"><rect x="10" y="22" width="60" height="28" fill="#e2efe9" stroke="#1d2321" stroke-width="1.5"/>
<ellipse cx="40" cy="22" rx="7" ry="2.6" fill="#fff" stroke="#1d2321" stroke-width="1.3"/><line x1="33" y1="22" x2="33" y2="50" stroke="#1d2321" stroke-dasharray="3 2"/><line x1="47" y1="22" x2="47" y2="50" stroke="#1d2321" stroke-dasharray="3 2"/>
<text x="40" y="12" class="gs">Hole tool</text></svg>
<div><b>Use the tool the recipe names</b><p>The file records <i>how</i> a shape was made, not just the shape. A hole made with the Hole tool and one cut with an extrude look identical but are stored completely differently. If you can't use the named tool, do it your way and say so in the note when you upload.</p></div></div>
<div class="rrow"><svg viewBox="0 0 80 64" aria-hidden="true"><path d="M8 16 h20 l6 6 h38 v34 H8 Z" fill="#e2efe9" stroke="#1d2321" stroke-width="1.5" stroke-linejoin="round"/>
<rect x="18" y="30" width="24" height="9" rx="2" fill="#fff" stroke="#1d2321"/><rect x="18" y="42" width="24" height="9" rx="2" fill="#fff" stroke="#1d2321"/><rect x="46" y="30" width="20" height="9" rx="2" fill="#fff" stroke="#1d2321"/></svg>
<div><b>Keep every file in one folder too</b><p>Make one folder per app, like <span class="mono">Fixtures-Inventor-2025</span>, and save every file there with the name shown (<span class="mono">P04c.ipt</span>). You still upload each file on its own screen as you go; the folder is your backup in case an upload fails or gets lost. It's also where twins open from and where assemblies find their parts. In Inventor, use the default project.</p></div></div>
</div>"##;

fn card_json(v: &Volunteer) -> serde_json::Value {
    v.card
        .as_deref()
        .and_then(|c| serde_json::from_str(c).ok())
        .unwrap_or_else(|| serde_json::json!({}))
}

/// The welcome page (first visit) and the "about you" settings page (later visits).
fn card_page(v: &Volunteer, b: &Booklet) -> String {
    let card = card_json(v);
    let first = v.card.is_none();
    let credit = card.get("credit").and_then(|x| x.as_str()).unwrap_or("");
    let cc0 = card.get("cc0").and_then(|x| x.as_bool()).unwrap_or(false);
    let intro = if first {
        format!(
            r#"<h1>Hi {h}, thanks for helping</h1>
<p class="lede">You'll make tiny CAD parts by hand, each one a small change from the last. They become test files that teach an open-source CAD importer to read real designs correctly.</p>
{WELCOME_ART}
<div class="panel"><b>What to expect</b><ul>
<li>One file per screen, in order. Most take 1 to 3 minutes.</li>
<li>Upload each file on its screen as you go, and keep a copy of every file in one folder as a backup.</li>
<li>Do as many as you like and stop anytime. This link remembers where you were.</li>
<li>Stuck? Each file's screen has a <b>Questions</b> box under the drop zone; it takes a question and a screenshot.</li>
</ul></div>
<h2>The rules</h2>{defs}{RULES}
<h2>One last thing before you start</h2>"#,
            h = esc(&v.handle),
            defs = b.fig_defs
        )
    } else {
        "<h1>About you</h1>".to_string()
    };
    let body = format!(
        r#"{intro}
<form method="post" action="{act}" class="panel">
<label for="credit">Name or handle to thank you by <span class="muted">(optional)</span></label>
<input type="text" id="credit" name="credit" maxlength="120" value="{credit}" placeholder="leave empty to stay anonymous">
<label class="check"><input type="checkbox" name="cc0" value="yes"{checked}> <span><b>Add my files to the public test collection</b> <span class="muted">(optional)</span><br>
<span class="muted">This puts them in the public domain (<a href="https://creativecommons.org/publicdomain/zero/1.0/" target="_blank" rel="noopener">CC0</a>) so other open-source projects can test with them too. Only tick it if your license lets you share what you make: education and trial licenses often don't. Unticked, we use your files privately for testing only.</span></span></label>
<p class="muted">By starting, you confirm you'll build the parts yourself in the app, without downloaded or library parts.</p>
<div class="row"><button>{btn}</button></div></form>"#,
        act = vurl(v, "/card"),
        credit = esc(credit),
        checked = if cc0 { " checked" } else { "" },
        btn = if first { "Let's start" } else { "Save" }
    );
    page(
        if first { "Welcome" } else { "About you" },
        &top_right(v),
        &body,
    )
}

#[derive(Deserialize)]
struct CardForm {
    credit: Option<String>,
    cc0: Option<String>,
}

async fn vol_card(State(st): St, Path(token): Path<String>, Form(f): Form<CardForm>) -> R {
    let v = st.volunteer(&token)?;
    let mut card = card_json(&v);
    if !card.is_object() {
        card = serde_json::json!({});
    }
    if card.get("versions").is_none() {
        card["versions"] = serde_json::json!({});
    }
    if card.get("date").is_none() {
        card["date"] = serde_json::Value::String(date(db::now()));
        card["booklet"] = serde_json::Value::String(st.content().booklet.version.clone());
    }
    card["by_hand"] = serde_json::Value::Bool(true);
    card["cc0"] = serde_json::Value::Bool(f.cc0.as_deref() == Some("yes"));
    card["credit"] =
        serde_json::Value::String(truncate(f.credit.as_deref().unwrap_or("").trim(), 120));
    db::set_card(&*st.conn()?, v.id, &card.to_string())?;
    log(
        &st,
        v.id,
        "profile",
        &format!(
            "saved their card: {}, files {}",
            if card["credit"].as_str().unwrap_or("").is_empty() {
                "anonymous".to_string()
            } else {
                format!("credit \"{}\"", card["credit"].as_str().unwrap_or(""))
            },
            if card["cc0"].as_bool().unwrap_or(false) {
                "public (CC0)"
            } else {
                "private"
            }
        ),
    );
    Ok(Redirect::to(&vurl(&v, "")).into_response())
}

async fn vol_about(State(st): St, Path(token): Path<String>) -> R {
    let v = st.volunteer(&token)?;
    Ok(Html(card_page(&v, &st.content().booklet)).into_response())
}

#[derive(Default, Serialize)]
struct CoverageCounts {
    received: usize,
    checked: usize,
    total: usize,
}

#[derive(Serialize)]
struct ScoreVersion {
    key: String,
    label: String,
    #[serde(flatten)]
    counts: CoverageCounts,
    series: BTreeMap<char, CoverageCounts>,
}

#[derive(Serialize)]
struct ScoreProgram {
    program: &'static str,
    versions: Vec<ScoreVersion>,
}

#[derive(Serialize)]
struct WantedFlow {
    label: String,
    why: &'static str,
}

#[derive(Serialize)]
struct Scoreboard {
    schema: u32,
    booklet: String,
    programs: Vec<ScoreProgram>,
    wanted: Vec<WantedFlow>,
}

struct CoverageData {
    // Selected flows remain visible in the HTML, including sets without uploads.
    sets: HashMap<App, Vec<(i64, usize)>>,
    scoreboard: Scoreboard,
    totals: HashMap<App, usize>,
}

/// Aggregate once for both presentations. Only anonymous counts reach the bot.
fn coverage_data(c: &Connection, b: &Booklet) -> db::Res<CoverageData> {
    let (apps, uploads) = db::coverage_rows(c)?;
    let mut sets: HashMap<App, Vec<(i64, usize)>> = HashMap::new();
    for (vid, list) in &apps {
        for a in steps::parse_apps(list) {
            sets.entry(a).or_default().push((*vid, 0));
        }
    }
    let mut seen = HashSet::new();
    let mut latest = HashMap::new();
    for u in uploads {
        if let Some(s) = Step::parse(&u.step) {
            latest.insert(u.step.clone(), (u.checked, u.not_needed));
            if u.not_needed {
                continue;
            }
            if seen.insert((u.volunteer_id, u.step)) {
                let list = sets.entry(s.app).or_default();
                match list.iter_mut().find(|(v, _)| *v == u.volunteer_id) {
                    Some((_, n)) => *n += 1,
                    None => list.push((u.volunteer_id, 1)),
                }
            }
        }
    }
    let mut totals = HashMap::new();
    let mut programs = Vec::new();
    let mut wanted = Vec::new();
    const CORE: [&str; 9] = [
        "P01a", "P02a", "P03a", "P04a", "P05a", "S01a", "S02a", "A01a", "A02a",
    ];
    for kind in Kind::ALL {
        // At most three wanted flows per program, so one program's many years can't fill the list.
        let mut kind_wanted = 0;
        let mut flows: Vec<App> = kind
            .years()
            .into_iter()
            .map(|y| App {
                kind,
                year: Some(y),
            })
            .collect();
        if kind.years().is_empty() || sets.contains_key(&App { kind, year: None }) {
            flows.push(App { kind, year: None });
        }
        let mut versions = Vec::new();
        for a in flows {
            let list = sets.get(&a).map(Vec::as_slice).unwrap_or_default();
            let mut counts = CoverageCounts::default();
            let mut series: BTreeMap<char, CoverageCounts> = BTreeMap::new();
            let mut core_missing = false;
            for step in steps::steps_for(b, &[a]) {
                let group = b
                    .recipe(&step.recipe)
                    .ok_or_else(|| format!("Missing recipe: {}", step.recipe))?
                    .group;
                let series_counts = series.entry(group).or_default();
                let received = latest.get(&step.key());
                // Not needed in this program: like a booklet skip, it is not asked for at all.
                if received.is_some_and(|r| r.1) {
                    continue;
                }
                let received = received.map(|r| r.0);
                for n in [&mut counts, series_counts] {
                    n.total += 1;
                    n.received += usize::from(received.is_some());
                    n.checked += usize::from(received == Some(true));
                }
                // Fusion's flow holds the common files too, but its core requirement stays what it
                // was before they were added: a Fusion volunteer's F files never read as "missing".
                core_missing |= a.kind != Kind::Fusion
                    && CORE.contains(&step.file_id().as_str())
                    && received.is_none();
            }
            totals.insert(a, counts.total);
            let why = if list.is_empty() && a.year.is_some() {
                Some("no files yet")
            } else if counts.received > 0 && core_missing {
                Some("core files missing")
            } else {
                None
            };
            if let Some(why) = why {
                if wanted.len() < 12 && kind_wanted < 3 {
                    kind_wanted += 1;
                    wanted.push(WantedFlow {
                        label: a.label(),
                        why,
                    });
                }
            }
            if counts.received > 0 {
                versions.push(ScoreVersion {
                    key: a.key(),
                    label: a.label(),
                    counts,
                    series,
                });
            }
        }
        programs.push(ScoreProgram {
            program: kind.label(),
            versions,
        });
    }
    Ok(CoverageData {
        sets,
        totals,
        scoreboard: Scoreboard {
            schema: 1,
            booklet: b.version.clone(),
            programs,
            wanted,
        },
    })
}

/// Which app years the project has, across everyone: per app a section, with a tile per year
/// (helpers and how complete their sets are) or, for Fusion, one bar per helper's set. Counts
/// only, never names.
fn coverage_html(c: &Connection, b: &Booklet, mine: &[App]) -> String {
    let Ok(CoverageData { sets, totals, .. }) = coverage_data(c, b) else {
        return String::new();
    };
    let total = |a: App| totals.get(&a).copied().unwrap_or(0).max(1);
    let bar = |n: usize, t: usize| {
        let pct = (n * 100 / t).min(100);
        format!(
            r#"<span class="cbar"><i style="width:{pct}%"></i></span><span class="cnum">{n} of {t}</span>"#
        )
    };
    let mut out = String::new();
    for kind in Kind::ALL {
        let mut body = String::new();
        if kind.years().is_empty() {
            let a = App { kind, year: None };
            let mut list: Vec<(i64, usize)> = sets.get(&a).cloned().unwrap_or_default();
            list.sort_by_key(|(_, n)| std::cmp::Reverse(*n));
            for (i, (_, n)) in list.iter().enumerate() {
                body.push_str(&format!(
                    r#"<div class="cset"><span class="clabel">Set {}</span>{}</div>"#,
                    i + 1,
                    bar(*n, total(a))
                ));
            }
            if list.is_empty() {
                body.push_str(r#"<p class="muted">No sets yet.</p>"#);
            }
            body.push_str(&format!(
                r#"<p class="cnote">{} updates every month and each build can store files a little differently, so several sets from different people are worth more than one.</p>"#,
                kind.label()
            ));
            let cls = if mine.contains(&a) { " mine" } else { "" };
            out.push_str(&format!(r#"<section class="capp{cls}"><h3>{} <span class="muted">{} set{}</span></h3>{body}</section>"#, kind.label(), list.len(), if list.len() == 1 { "" } else { "s" }));
            continue;
        }
        let mut have = 0;
        for y in kind.years() {
            let a = App {
                kind,
                year: Some(y),
            };
            let list = sets.get(&a).cloned().unwrap_or_default();
            let cls = if mine.contains(&a) { " mine" } else { "" };
            if list.is_empty() {
                body.push_str(&format!(
                    r#"<div class="ctile wanted{cls}"><b>{y}</b><span>wanted</span></div>"#
                ));
                continue;
            }
            have += 1;
            let best = list.iter().map(|(_, n)| *n).max().unwrap_or(0);
            body.push_str(&format!(
                r#"<div class="ctile{cls}"><b>{y}</b><span>{} helper{}</span>{}</div>"#,
                list.len(),
                if list.len() == 1 { "" } else { "s" },
                bar(best, total(a))
            ));
        }
        out.push_str(&format!(
            r#"<section class="capp"><h3>{} <span class="muted">{have} of {} {}s</span></h3><div class="ctiles">{body}</div></section>"#,
            kind.label(),
            kind.years().len(),
            kind.year_word()
        ));
    }
    format!(
        r#"<div class="panel coverage"><h2 style="margin-top:0">Who's making what</h2><p class="muted">Across all helpers{}. Each year stores files a little differently, so a "wanted" year is especially welcome. Bars show the most complete set.</p>{out}</div>"#,
        if mine.is_empty() {
            ""
        } else {
            " (yours are outlined)"
        }
    )
}

fn apps_page(v: &Volunteer, coverage: &str) -> String {
    let have: Vec<String> = steps::parse_apps(&v.apps)
        .into_iter()
        .map(|a| a.key())
        .collect();
    let card = card_json(v);
    let field = |obj: &str, k: &str| {
        card.pointer(&format!("/{obj}/{k}"))
            .and_then(|x| x.as_str())
            .unwrap_or("")
            .to_string()
    };
    let mut boxes = String::new();
    for kind in Kind::ALL {
        let k = kind.key();
        let tpl = field("templates", k);
        let mut tpls = String::new();
        for (val, label) in [
            ("default metric", "the default metric (mm) one"),
            (
                "another template",
                "some other one (customized, or from work or school)",
            ),
            ("not sure", "not sure"),
        ] {
            tpls.push_str(&format!(
                r#"<option value="{val}"{}>{label}</option>"#,
                if tpl == val { " selected" } else { "" }
            ));
        }
        let tpl_field = format!(
            r#"<label for="{k}_tpl">Starting template</label><select id="{k}_tpl" name="{k}_tpl">{tpls}</select>"#
        );
        if kind.years().is_empty() {
            // Fusion and Onshape: one flow, no years.
            let (detail_label, placeholder) = if kind == Kind::Onshape {
                (
                    r#"Onshape plan <span class="muted">(optional; send bundles of your own problem designs; our builder makes the fixtures)</span>"#,
                    "e.g. Free, Standard, or Education",
                )
            } else {
                (
                    r#"Fusion version <span class="muted">(Help → About; Fusion updates monthly, so there's no year)</span>"#,
                    "e.g. 2705.1.30",
                )
            };
            boxes.push_str(&format!(
                r#"<div class="appcard"><label class="check big"><input type="checkbox" name="{k}" value="yes"{c}> <span>{l}</span></label>
<div class="appfields"><label for="{k}_detail">{detail_label}</label>
<input type="text" id="{k}_detail" name="{k}_detail" maxlength="200" value="{d}" placeholder="{placeholder}">{tpl_field}</div></div>"#,
                l = kind.label(),
                c = if have.iter().any(|h| h == k) { " checked" } else { "" },
                d = esc(&field("details", k)),
            ));
            continue;
        }
        // Inventor, SolidWorks, Creo, CATIA, NX, Solid Edge, and Alibre Design: each year or release is its own flow.
        let mut years = String::new();
        let mut details = String::new();
        for y in kind.years() {
            let fk = App {
                kind,
                year: Some(y),
            }
            .key();
            let on = have.contains(&fk);
            years.push_str(&format!(
                r#"<label class="check yearbox"><input type="checkbox" name="{fk}" value="yes" data-year="{fk}"{}> <span>{}{}</span></label>"#,
                if on { " checked" } else { "" },
                if kind == Kind::Catia { format!("V5-6R{y}") } else if matches!(kind, Kind::Nx | Kind::Alibre) { format!("{} {y}", kind.label()) } else { y.to_string() },
                kind.release_year(y).filter(|_| kind != Kind::Catia)
                    .map(|ry| format!(r#" <span class="muted">({ry})</span>"#))
                    .unwrap_or_default()
            ));
            details.push_str(&format!(
                r#"<div class="yeardetail" data-for="{fk}"{hidden}><label for="{fk}_detail">{l}: exact version <span class="muted">(optional, Help → About)</span></label><input type="text" id="{fk}_detail" name="{fk}_detail" maxlength="200" value="{d}" placeholder="{ph}"></div>"#,
                hidden = if on { "" } else { " hidden" },
                l = App { kind, year: Some(y) }.label(),
                d = esc(&field("details", &fk)),
                ph = match kind {
                    Kind::Inventor => "e.g. 2025.5, build 498",
                    Kind::Creo => "e.g. 12.2.0.0",
                    Kind::Nx => "e.g. NX 2412",
                    Kind::SolidEdge => "e.g. Solid Edge 2026",
                    Kind::Alibre => "e.g. Alibre Design 28",
                    Kind::Catia => "e.g. 3DEXPERIENCE R2024x, saved as V5-6R2024",
                    _ => "e.g. 2024 SP3",
                },
            ));
        }
        boxes.push_str(&format!(
            r#"<div class="appcard yearcard"><b class="apphead">{l}</b><p class="muted" style="margin:4px 0 8px">Tick every {w} you'll make files in.{hint} Each {w} is its own set of files, with its own list and progress, so make each set in that {w} only. {FRESH_RELEASE_RULE}</p>
<div class="years">{years}</div><div class="appfields">{details}{tpl_field}</div></div>"#,
            l = kind.label(),
            w = kind.year_word(),
            hint = if kind == Kind::Catia { " For 3DEXPERIENCE exports, choose the V5 release the files target." } else { "" },
        ));
    }
    page(
        "Your apps",
        &top_right(v),
        &format!(
            r#"<h1>Which apps, and which years?</h1><p>Pick each app and year you can use. The year matters a lot to us: each year stores files a little differently, and that's exactly what we're testing. If you have two years of Inventor, tick both: you'll get two separate sets, "Inventor 2022" and "Inventor 2025".</p>
{coverage}<form method="post" action="{}">{boxes}<div class="row"><button>Continue</button></div></form>
<script>document.querySelectorAll("input[data-year]").forEach(function(c){{var d=document.querySelector('.yeardetail[data-for="'+c.dataset.year+'"]');c.addEventListener("change",function(){{if(d)d.hidden=!c.checked}})}});</script>"#,
            vurl(v, "/apps")
        ),
    )
}

async fn vol_apps_page(State(st): St, Path(token): Path<String>) -> R {
    let v = st.volunteer(&token)?;
    Ok(Html(apps_page(
        &v,
        &coverage_html(
            &*st.conn()?,
            &st.content().booklet,
            &steps::parse_apps(&v.apps),
        ),
    ))
    .into_response())
}

async fn vol_apps(
    State(st): St,
    Path(token): Path<String>,
    Form(f): Form<HashMap<String, String>>,
) -> R {
    let v = st.volunteer(&token)?;
    let mut card = card_json(&v);
    for obj in ["versions", "years", "details", "templates"] {
        if !card.get(obj).map(|x| x.is_object()).unwrap_or(false) {
            card[obj] = serde_json::json!({});
        }
    }
    let get = |name: &str| {
        f.get(name)
            .map(|x| truncate(x.trim(), 200))
            .unwrap_or_default()
    };
    let mut keys = Vec::new();
    for kind in Kind::ALL {
        let flows: Vec<App> = if kind.years().is_empty() {
            vec![App { kind, year: None }]
        } else {
            kind.years()
                .into_iter()
                .map(|y| App {
                    kind,
                    year: Some(y),
                })
                .collect()
        };
        let tpl = get(&format!("{}_tpl", kind.key()));
        for app in flows {
            let k = app.key();
            if f.get(&k).map(String::as_str) != Some("yes") {
                continue;
            }
            let detail = get(&format!("{k}_detail"));
            // Onshape has no version to give: it updates itself in the browser.
            if app.year.is_none() && kind != Kind::Onshape && detail.is_empty() {
                return Err(bad(&format!(
                    "Please give your {} version (Help → About).",
                    kind.label()
                )));
            }
            let version = if detail.is_empty() {
                app.label()
            } else {
                format!("{} ({detail})", app.label())
            };
            card["versions"][&k] = serde_json::Value::String(version);
            card["years"][&k] =
                serde_json::Value::String(app.year.map(|y| y.to_string()).unwrap_or_default());
            card["details"][&k] = serde_json::Value::String(detail);
            card["templates"][&k] = serde_json::Value::String(if tpl.is_empty() {
                "default metric".into()
            } else {
                tpl.clone()
            });
            card["templates"][kind.key()] = card["templates"][&k].clone();
            keys.push(k);
        }
    }
    if keys.is_empty() {
        return Err(bad(
            "Pick at least one app (and, for Inventor, SolidWorks, or Solid Edge, its year; for Creo, CATIA, NX, or Alibre Design, its release).",
        ));
    }
    save_apps(&st, v.id, &keys.join(","), &card.to_string())?;
    let labels: Vec<String> = keys
        .iter()
        .filter_map(|k| App::from_key(k))
        .map(|a| a.label())
        .collect();
    log(&st, v.id, "apps", &format!("apps: {}", labels.join(", ")));
    Ok(Redirect::to(&vurl(&v, "")).into_response())
}

/// Volunteers set up before years were part of a flow have "inventor" with the year on their
/// card; this makes it "inventor-2025" (their files, redos, skips, and questions move with it).
/// Safe to run at every start.
pub fn migrate_flow_years(c: &Connection) -> Result<usize, String> {
    let mut moved = 0;
    for v in db::volunteers(c)? {
        let mut card = card_json(&v);
        let mut apps = Vec::new();
        let mut changed = false;
        for app in steps::parse_apps(&v.apps) {
            let year = card
                .pointer(&format!("/years/{}", app.kind.key()))
                .and_then(|x| x.as_str())
                .and_then(|y| y.parse::<u16>().ok());
            match (app.year, year) {
                (None, Some(y)) if app.kind.years().contains(&y) => {
                    let to = App {
                        kind: app.kind,
                        year: Some(y),
                    };
                    db::rename_flow(c, v.id, &app.key(), &to.key())?;
                    for obj in ["versions", "years", "details", "templates"] {
                        if let Some(x) = card.get(obj).and_then(|o| o.get(app.kind.key())).cloned()
                        {
                            card[obj][to.key()] = x;
                        }
                    }
                    if let Some(o) = card.get_mut("versions").and_then(|o| o.as_object_mut()) {
                        o.remove(app.kind.key());
                    }
                    apps.push(to.key());
                    changed = true;
                    moved += 1;
                }
                _ => apps.push(app.key()),
            }
        }
        if changed {
            db::set_card(c, v.id, &card.to_string())?;
            db::set_apps(c, v.id, &apps.join(","))?;
        }
    }
    Ok(moved)
}

/// How long a confirmed app build counts as this session's.
const VERSION_SESSION_SECS: i64 = 6 * 3600;

/// Whether to ask "still this build?" before the next upload: only for apps that update
/// themselves (Fusion), once per session of work.
fn version_stale(v: &Volunteer, app: App) -> bool {
    if app.kind != Kind::Fusion {
        return false;
    }
    let checked = card_json(v)
        .pointer(&format!("/checked/{}", app.key()))
        .and_then(|x| x.as_i64())
        .unwrap_or(0);
    db::now() - checked > VERSION_SESSION_SECS
}

/// Shown in place of the drop box until the build is confirmed; it says the drop box comes next,
/// so nobody takes it for the end of the page.
fn version_check_html(v: &Volunteer, app: App, back: &str, file_id: &str) -> String {
    let card = card_json(v);
    let detail = card
        .pointer(&format!("/details/{}", app.key()))
        .and_then(|x| x.as_str())
        .unwrap_or("")
        .to_string();
    format!(
        r#"<div class="dropzone vcheck"><div class="big">One step before you drop {file}</div>
<p>Did {label} update since your last visit? It updates itself, so to be sure: open <b>Help → About</b>, copy the build and paste it here. We note it on every file. We only ask once per session, and it takes about ten seconds.</p>
<form method="post" action="{act}" class="vform"><input type="hidden" name="back" value="{back}"><label for="vver">{label} build, from Help → About{last}</label><input type="text" id="vver" name="version" required maxlength="200" autocomplete="off" placeholder="paste it here"><button>Save and show the drop box</button></form>
<p class="muted">The drop box for {file} opens here next, and on every other page this session.</p></div>"#,
        file = esc(file_id),
        label = app.kind.label(),
        last = if detail.is_empty() {
            String::new()
        } else {
            format!(
                r#" <span class="muted">(last time: {})</span>"#,
                esc(&detail)
            )
        },
        act = vurl(v, &format!("/flow/{}/check", app.key())),
        back = esc(back),
    )
}

#[derive(Deserialize)]
struct CheckForm {
    version: String,
    back: Option<String>,
}

/// "That's my build": confirms (or changes) the app build for this session. A change keeps the
/// old build in the card's history, so files made before it stay labeled with it.
async fn vol_version_check(
    State(st): St,
    Path((token, app)): Path<(String, String)>,
    Form(f): Form<CheckForm>,
) -> R {
    let v = st.volunteer(&token)?;
    let app = app_of(&v, &app)?;
    let ver = truncate(f.version.trim(), 200);
    if ver.is_empty() {
        return Err(bad("Please give the build from Help → About."));
    }
    let mut card = card_json(&v);
    for obj in ["versions", "details", "checked", "version_history"] {
        if !card.get(obj).map(|x| x.is_object()).unwrap_or(false) {
            card[obj] = serde_json::json!({});
        }
    }
    let k = app.key();
    let old = card["details"]
        .get(&k)
        .and_then(|x| x.as_str())
        .unwrap_or("")
        .to_string();
    if old != ver {
        if !old.is_empty() {
            if !card["version_history"]
                .get(&k)
                .map(|x| x.is_array())
                .unwrap_or(false)
            {
                card["version_history"][&k] = serde_json::json!([]);
            }
            if let Some(h) = card["version_history"][&k].as_array_mut() {
                h.push(serde_json::json!({"build": old, "until": db::now()}));
            }
        }
        card["details"][&k] = serde_json::Value::String(ver.clone());
        card["versions"][&k] = serde_json::Value::String(format!("{} {ver}", app.label()));
    }
    card["checked"][&k] = serde_json::Value::from(db::now());
    db::set_card(&*st.conn()?, v.id, &card.to_string())?;
    log(
        &st,
        v.id,
        "build",
        &if old == ver {
            format!("confirmed {} {ver}", app.label())
        } else {
            format!(
                "{} build changed: {} → {ver}",
                app.label(),
                if old.is_empty() { "?" } else { &old }
            )
        },
    );
    let back = f
        .back
        .filter(|b| Step::parse(b).is_some_and(|s| s.app == app))
        .map(|b| format!("/step/{b}"))
        .unwrap_or_default();
    Ok(Redirect::to(&vurl(&v, &back)).into_response())
}

const FRESH_RELEASE_RULE: &str = "Make each file fresh in this release: start a new part there, don't open and re-save a file from another release. Derive twins from this release's own base, as usual.";

fn fresh_release_note(app: App) -> String {
    if app.year.is_some() {
        format!("<p>{FRESH_RELEASE_RULE}</p>")
    } else {
        String::new()
    }
}

/// The backup folder we suggest for a flow, e.g. "Fixtures-Inventor-2025".
fn folder_name(_v: &Volunteer, app: App) -> String {
    format!("Fixtures-{}", app.label().replace(' ', "-"))
}

fn card_versions(v: &Volunteer) -> HashMap<String, String> {
    v.card
        .as_deref()
        .and_then(|c| serde_json::from_str::<serde_json::Value>(c).ok())
        .and_then(|j| j.get("versions").cloned())
        .and_then(|x| serde_json::from_value::<HashMap<String, String>>(x).ok())
        .unwrap_or_default()
}

fn app_of(v: &Volunteer, key: &str) -> Result<App, AppError> {
    let app = App::from_key(key).ok_or_else(not_found)?;
    if !steps::parse_apps(&v.apps).contains(&app) {
        return Err(not_found());
    }
    Ok(app)
}

/// Start or continue one app's flow: ask its version once, then go to its next file.
async fn vol_flow(State(st): St, Path((token, app)): Path<(String, String)>) -> R {
    let v = st.volunteer(&token)?;
    let app = app_of(&v, &app)?;
    if !card_versions(&v).contains_key(&app.key()) {
        let body = format!(
            r#"<h1>{l} flow</h1><form method="post" action="{act}" class="panel">
{fresh}
<p>One question first: which version of {l} are you using? Files from different versions look different inside, so this matters to us.</p>
<label for="ver">{l} version <span class="muted">(Help → About shows it)</span></label><input type="text" id="ver" name="version" required maxlength="300" placeholder="e.g. {ph}">
<label for="tpl">Starting template <span class="muted">(optional)</span></label><select id="tpl" name="template"><option value="">the default metric (mm) one</option><option value="another template">some other one (customized, or from work or school)</option><option>not sure</option></select>
<div class="row"><button>Start</button></div></form>"#,
            l = app.label(),
            fresh = fresh_release_note(app),
            act = vurl(&v, &format!("/flow/{}", app.key())),
            ph = match app.kind {
                Kind::Inventor => "Inventor Professional 2025.5 (build 498)",
                Kind::Fusion => "Fusion 2705.1.30",
                Kind::SolidWorks => "SolidWorks 2024 SP3",
                Kind::Creo => "Creo Parametric 12.2.0.0",
                Kind::Nx => "NX 2412",
                Kind::SolidEdge => "Solid Edge 2026",
                Kind::Alibre => "Alibre Design 28",
                Kind::Onshape => "Onshape (current)",
                Kind::Catia => "3DEXPERIENCE R2024x, saved as V5-6R2024",
            }
        );
        return Ok(Html(page(&app.label(), &top_right(&v), &body)).into_response());
    }
    let content = st.content();
    let c = st.conn()?;
    let p = progress(&c, &content, &v)?;
    Ok(match p.next_after(app, None) {
        Some(s) => Redirect::to(&vurl(&v, &format!("/step/{}", s.key()))),
        None => Redirect::to(&vurl(&v, "")),
    }
    .into_response())
}

#[derive(Deserialize)]
struct VersionForm {
    version: String,
    template: Option<String>,
}

async fn vol_flow_version(
    State(st): St,
    Path((token, app)): Path<(String, String)>,
    Form(f): Form<VersionForm>,
) -> R {
    let v = st.volunteer(&token)?;
    let app = app_of(&v, &app)?;
    let ver = truncate(f.version.trim(), 300);
    if ver.is_empty() {
        return Err(bad("Please give the version."));
    }
    let mut card: serde_json::Value = v
        .card
        .as_deref()
        .and_then(|c| serde_json::from_str(c).ok())
        .unwrap_or_default();
    if !card.get("versions").map(|x| x.is_object()).unwrap_or(false) {
        card["versions"] = serde_json::json!({});
    }
    card["versions"][app.key()] = serde_json::Value::String(ver.clone());
    if !card
        .get("templates")
        .map(|x| x.is_object())
        .unwrap_or(false)
    {
        card["templates"] = serde_json::json!({});
    }
    let tpl = truncate(f.template.as_deref().unwrap_or("").trim(), 100);
    card["templates"][app.key()] = serde_json::Value::String(if tpl.is_empty() {
        "default metric".into()
    } else {
        tpl
    });
    db::set_card(&*st.conn()?, v.id, &card.to_string())?;
    log(
        &st,
        v.id,
        "build",
        &format!("{} version: {ver}", app.label()),
    );
    Ok(Redirect::to(&vurl(&v, &format!("/flow/{}", app.key()))).into_response())
}

fn step_of(content: &Content, key: &str) -> Result<Step, AppError> {
    let s = Step::parse(key).ok_or_else(not_found)?;
    if !steps::is_valid(&content.booklet, &s) {
        return Err(not_found());
    }
    Ok(s)
}

/// The figures one file needs: a twin's own (S02d: Fig. 3), else its recipe's.
fn step_figs(r: Option<&crate::booklet::Recipe>, s: &Step) -> Vec<u32> {
    let Some(r) = r else { return vec![] };
    if s.variant != 'a' {
        if let Some(t) = r
            .twins
            .iter()
            .find(|t| t.letter == s.variant)
            .filter(|t| !t.figs.is_empty())
        {
            return t.figs.clone();
        }
    }
    r.figs.clone()
}

/// The part of the booklet's coordinates note that applies to this file: the sheet for sheet
/// metal, the block when the recipe names positions, else nothing.
fn coords_for(b: &Booklet, s: &Step) -> Option<String> {
    let r = b.recipe(&s.recipe)?;
    let (block, sheet) = match b.coords_html.find("The sheet") {
        Some(i) => (b.coords_html[..i].trim(), b.coords_html[i..].trim()),
        None => (b.coords_html.trim(), ""),
    };
    if steps::section(&r.id) == "Sheet metal" {
        return Some(sheet.to_string()).filter(|x| !x.is_empty());
    }
    // The block's coordinates name nothing in an assembly or a drawing set.
    if matches!(r.group, 'A' | 'D') {
        return None;
    }
    let twins: String = r
        .twins
        .iter()
        .map(|t| t.html.as_str())
        .collect::<Vec<_>>()
        .join(" ");
    let text = strip_tags(&format!("{} {} {twins}", r.make_html, r.how_html));
    let named = regex::Regex::new(r"[xyz] = |[xyz] [−+\-]?\d|\(-?−?\d+, ")
        .is_ok_and(|re| re.is_match(&text));
    Some(block.to_string()).filter(|x| named && !x.is_empty())
}

/// "Before you save, check": the values the automatic check compares, so a volunteer can see
/// them in the app first. Only what the answer key fixes; nothing for a file checked by hand.
fn expect_line(e: Option<&Expect>, kind: Kind) -> Option<String> {
    let e = e?;
    let num = |v: f64| check::fmt_num(v).replace('-', "−");
    let mut parts = Vec::new();
    if let Some(v) = e.volume {
        let where_ = match kind {
            Kind::Inventor => "iProperties, Physical tab",
            Kind::Fusion => "right-click the body, Properties",
            Kind::SolidWorks => "Evaluate, Mass Properties",
            Kind::Creo => "Analysis, Mass Properties",
            Kind::Nx => "Analysis, Measure Bodies",
            Kind::SolidEdge => "Inspect, Physical Properties",
            Kind::Alibre => "Tools, Physical Properties",
            Kind::Onshape => "the Part Studio's Mass properties tool",
            Kind::Catia => "Measure Inertia (Measure toolbar)",
        };
        parts.push(format!("volume {} mm³ ({where_})", num(v)));
    }
    if kind == Kind::SolidWorks {
        if let Some(sheet) = &e.solidworks_sheet {
            for (label, value, unit) in [
                ("thickness", sheet.thickness, " mm"),
                ("bend radius", sheet.bend_radius, " mm"),
                ("K-factor", sheet.k_factor, ""),
            ] {
                if let Some(value) = value {
                    parts.push(format!("{label} {}{unit}", num(value)));
                }
            }
        }
    }
    if let Some(bb) = &e.bbox {
        let axes: Vec<String> = ["x", "y", "z"]
            .iter()
            .enumerate()
            .filter_map(|(i, a)| match (bb[0][i], bb[1][i]) {
                (Some(lo), Some(hi)) => Some(format!("{a} {} to {}", num(lo), num(hi))),
                (None, Some(hi)) => Some(format!("{a} up to {}", num(hi))),
                (Some(lo), None) => Some(format!("{a} from {}", num(lo))),
                (None, None) => None,
            })
            .collect();
        if !axes.is_empty() {
            parts.push(format!("it spans {}", axes.join(", ")));
        }
    }
    if let Some(s) = e.size {
        parts.push(format!(
            "it measures {} × {} × {} (X × Y × Z)",
            num(s[0]),
            num(s[1]),
            num(s[2])
        ));
    }
    if let Some([l, w]) = e.flat {
        parts.push(format!(
            "the flat pattern measures {} × {} (its Extents)",
            num(l),
            num(w)
        ));
    }
    if parts.is_empty() {
        return None;
    }
    let list = match parts.len() {
        1 => parts.remove(0),
        2 => parts.join(" and "),
        _ => {
            let last = parts.pop().unwrap_or_default();
            format!("{}, and {last}", parts.join(", "))
        }
    };
    Some(format!(
        r#"<p class="expect-line"><b>Before you save, check:</b> {}.</p>"#,
        esc(&list)
    ))
}

/// The goal line and the numbered steps for one file, as HTML (from the trusted booklet).
fn step_items(p: &Progress, s: &Step, folder: &str) -> (String, Vec<String>) {
    if s.app.kind == Kind::Onshape { return ("Our builder now makes this Onshape fixture. Your previous submissions still count.".into(), vec![]); }
    let b = &p.booklet;
    let Some(r) = b.recipe(&s.recipe) else {
        return (String::new(), vec![]);
    };
    let name = format!(r#"<b class="mono">{}</b>"#, esc(&p.name(s)));
    // Another file of theirs by id, under its current (redo) name.
    let theirs = |id: &str| {
        Step::parse(&format!("{}:{id}", s.app.key()))
            .map(|x| p.fid(&x))
            .unwrap_or_else(|| id.to_string())
    };
    let folder = format!(r#"<span class="mono">{}</span>"#, esc(folder));
    let mut items = Vec::new();
    let goal;
    if s.variant == 'a' {
        goal = r.make_html.clone();
        // "Copy of P01a. …", "S01a + Flange …": open that file and save it under the new name first.
        let plain = strip_tags(&r.make_html);
        let base = plain
            .strip_prefix("Copy of ")
            .unwrap_or(&plain)
            .split(|c: char| !c.is_ascii_alphanumeric())
            .next()
            .filter(|w| {
                w.len() == 4
                    && w.chars().next().is_some_and(|c| "PSAFXEDM".contains(c))
                    && w[1..3].chars().all(|c| c.is_ascii_digit())
            })
            .map(str::to_string);
        // Creo's Save As leaves the original open, so work on in the copy.
        let copy = if s.app.kind == Kind::Creo {
            format!("<i>Save a Copy</i> as {name}, then open that copy")
        } else {
            format!("<i>Save As</i> {name} straight away, then open that copy")
        };
        if let Some(base) = &base {
            items.push(format!(
                r#"Open <b class="mono">{}</b> from your {folder} folder and {copy}."#,
                esc(&theirs(base))
            ));
        } else if p.redos.contains_key(&s.key()) {
            items.push(format!(
                r#"To fix your first version: open <b class="mono">{}</b> and {copy}, so the first one stays as it is. Or start fresh below."#,
                esc(&p.prev_fid(s))
            ));
        }
        if r.group == 'S' && !b.sheet_intro.is_empty() {
            items.push(b.sheet_intro.clone());
        }
        if matches!(r.group, 'X' | 'E') && !b.history_intro.is_empty() {
            items.push(b.history_intro.clone());
        }
        if steps::fusion_history(&r.id) && !b.fusion_history_intro.is_empty() {
            items.push(b.fusion_history_intro.clone());
        }
        if r.group == 'M' && !b.cam_intro.is_empty() {
            items.push(format!("{}<p><a href=\"/agents.txt\">Agent guide (plain text)</a> · <a href=\"/cam-recipes.json\">CAM recipes (JSON)</a></p>", b.cam_intro));
        }
        if r.group == 'D' && !b.drawings_intro.is_empty() {
            items.push(b.drawings_intro.clone());
        }
        if r.group == 'A' && !b.asm_intro.is_empty() {
            items.push(format!(
                "Open the part files from your {folder} folder. {}",
                b.asm_intro
            ));
        }
        if s.app.kind == Kind::Onshape {
            items.push(format!(
                r#"Create a new Onshape document named <b class="mono">{}</b>, units millimeters, and work in its Part Studio."#,
                esc(&p.fid(s))
            ));
        }
        if s.app.kind.mapped() || uses_common_table(s.app.kind, r) {
            items.extend(map_items(b, s.app.kind, r));
        } else {
            items.extend(
                how_steps(&r.how_html)
                    .into_iter()
                    .take_while(|x| !x.starts_with(TWIN_HOW)),
            );
        }
        if s.app.kind == Kind::Catia {
            items.push(format!(
                "Save or export it as {name} in your {folder} folder."
            ));
        } else if s.app.kind == Kind::Onshape {
            items.push(format!(
                "Make {name} from the document with the Onshape option in Dutchman (the booklet's Onshape section says how), and drop it below."
            ));
        } else if base.is_some() {
            items.push(format!("Save {name}."));
        } else {
            items.push(format!("Save as {name} in your {folder} folder."));
        }
    } else {
        // Most twins start from a; a few say "from <b>c</b>" (F10f) or "new design" (F14b).
        let twin_html = r
            .twins
            .iter()
            .find(|t| t.letter == s.variant)
            .map(|t| t.html.as_str())
            .unwrap_or("");
        if steps::twin_is_fresh(r, s.variant) {
            let what = twin_html
                .trim_start_matches("new design")
                .trim_start_matches([':', ',', ' ']);
            goal = format!(
                r#"A new design, related to <b class="mono">{}a</b> (step 2)."#,
                esc(&r.id)
            );
            items.push("Start a new design (File → New Design), units mm.".to_string());
            items.push(format!("Make this: <b>{what}</b>."));
            items.push(format!("Save as {name} in your {folder} folder."));
            return (goal, items);
        }
        let base = steps::twin_base(r, s.variant);
        let twin = r
            .twins
            .iter()
            .find(|t| t.letter == s.variant)
            .map(|t| t.html.as_str())
            .unwrap_or("");
        let twin = twin
            .strip_prefix(&format!("from <b>{base}</b>"))
            .map(|t| t.trim_start_matches([':', ',', ' ']))
            .unwrap_or(twin);
        let base_id = format!("{}{base}", r.id);
        goal = format!(
            r#"The same {} as <b class="mono">{}</b>, with one change (step 4)."#,
            if s.is_drawing() { "drawing" } else { "part" },
            esc(&base_id)
        );
        items.push(format!(
            r#"Open <b class="mono">{}</b> from your {folder} folder{}."#,
            esc(&theirs(&base_id)),
            if base == 'a' {
                " (not another twin)"
            } else {
                ""
            }
        ));
        items.push(if s.app.kind == Kind::Creo {
            format!("<i>Save a Copy</i> as {name} in the same folder.")
        } else if s.app.kind == Kind::Catia {
            format!("Save or export it as {name} in the same folder.")
        } else {
            format!("<i>Save As</i> {name} in the same folder.")
        });
        items.push(format!("Open the copy {name}."));
        items.push(format!("Change only this: <b>{twin}</b>."));
        items.push("Save.".to_string());
    }
    if s.is_drawing() {
        // In place of the plain save: the drawing, its exports, and (for a drawing saved as its
        // own file) the part it names beside it.
        items.pop();
        if s.app.kind == Kind::Fusion {
            items.push("Export its sheets from the drawing's Export panel as a DXF (and a PDF if you like), then the drawing itself from the web: in the Data Panel, Open on the Web, open the drawing, Export → Fusion Archive.".to_string());
        }
        let mut files = vec![name.clone()];
        let mut optional = Vec::new();
        for (field, exts, _) in s.companions() {
            let file = format!(
                r#"<b class="mono">{}.{}</b>"#,
                esc(&p.fid(s)),
                exts.first().copied().unwrap_or("")
            );
            if Step::companion_required(field) {
                files.push(file);
            } else {
                optional.push(file);
            }
        }
        let part = steps::deps(b, s)
            .into_iter()
            .find(|d| !d.is_drawing())
            .filter(|_| s.app.kind != Kind::Fusion);
        items.push(format!(
            "Put {} in your {folder} folder{}{}.",
            and_list(&files),
            part.map(|d| format!(r#", beside <b class="mono">{}</b>"#, esc(&p.name(&d))))
                .unwrap_or_default(),
            if optional.is_empty() {
                String::new()
            } else {
                format!(" ({} too, if you have it)", and_list(&optional))
            }
        ));
    }
    if s.is_cam() {
        for (field, exts, _) in s.companions() {
            items.push(format!(
                "Send <b class=\"mono\">{}.{}</b> with the design{}.",
                esc(&p.fid(s)),
                exts[0],
                if Step::companion_required(field) {
                    ""
                } else {
                    " if you have it"
                }
            ));
        }
    }
    (goal, items)
}

/// "a", "a and b", "a, b, and c".
fn and_list(xs: &[String]) -> String {
    match xs {
        [] => String::new(),
        [a] => a.clone(),
        [a, b] => format!("{a} and {b}"),
        [rest @ .., last] => format!("{}, and {last}", rest.join(", ")),
    }
}

/// Recipe ids a tool-mapping row names, e.g. "(P03, P07, P08)", "(A02–A04)", "(S02d/e)".
fn row_ids(cell: &str) -> Vec<String> {
    let Ok(re) =
        regex::Regex::new(r"([PSAFDXE])(\d\d)(?:[a-z](?:/[a-z])*)?(?:\s*[–-]\s*[PSAFDXE]?(\d\d))?")
    else {
        return vec![];
    };
    let mut out = Vec::new();
    for c in re.captures_iter(cell) {
        let (Some(g), Some(n)) = (
            c.get(1),
            c.get(2).and_then(|m| m.as_str().parse::<u32>().ok()),
        ) else {
            continue;
        };
        let end = c
            .get(3)
            .and_then(|m| m.as_str().parse::<u32>().ok())
            .unwrap_or(n);
        for k in n..=end.min(n + 20) {
            out.push(format!("{}{:02}", g.as_str(), k));
        }
    }
    out
}

/// Fusion and Onshape make the common recipes (P, S, A, X, E) through a tool table, not Inventor's How.
/// Fusion also makes the D04 and D06 parts that way.
fn uses_common_table(kind: Kind, r: &crate::booklet::Recipe) -> bool {
    (matches!(kind, Kind::Fusion | Kind::Onshape) && matches!(r.group, 'P' | 'S' | 'A' | 'X' | 'E'))
        || (kind == Kind::Fusion && matches!(r.id.as_str(), "D04" | "D06"))
}

/// For SolidWorks, Creo, CATIA, NX, Solid Edge, or Alibre Design: the booklet's tool-mapping rows that this recipe needs.
fn map_items(b: &Booklet, kind: Kind, r: &crate::booklet::Recipe) -> Vec<String> {
    const STOP: [&str; 12] = [
        "plane",
        "planes",
        "work",
        "sketch",
        "face",
        "command",
        "features",
        "coordinates",
        "written",
        "recipe",
        "says",
        "normal",
    ];
    let text = format!("{} {}", strip_tags(&r.make_html), strip_tags(&r.how_html)).to_lowercase();
    let mut out = vec![format!("Use these {} tools for this part:", kind.label())];
    let table = b.mapping(kind).map(|(_, t)| t).unwrap_or("");
    let Ok(row) = regex::Regex::new(r"(?s)<tr><td>(.*?)</td><td>(.*?)</td></tr>") else {
        return out;
    };
    for (i, c) in row.captures_iter(table).enumerate() {
        let (Some(k), Some(vv)) = (c.get(1), c.get(2)) else {
            continue;
        };
        let key = strip_tags(k.as_str());
        let ids = row_ids(&key);
        let wanted = if i == 0 {
            true
        } else if key.starts_with("Sheet Metal Defaults") {
            r.group == 'S'
        } else if !ids.is_empty() {
            ids.contains(&r.id)
        } else {
            key.split(|ch: char| !ch.is_alphanumeric())
                .map(str::to_lowercase)
                .filter(|w| w.len() >= 4 && !STOP.contains(&w.as_str()))
                .any(|w| text.contains(&w))
        };
        if wanted {
            out.push(format!("<b>{}</b>: {}", k.as_str(), vv.as_str()));
        }
    }
    out
}

/// Where a recipe's How turns from the `a` file to its twins.
const TWIN_HOW: &str = "For each twin";

/// On a twin's screen, the recipe's "For each twin, …" part of How (F12) as one short note,
/// without the "open the a file" the numbered steps already say.
fn twin_how(b: &Booklet, s: &Step) -> Option<String> {
    if s.variant == 'a' || s.app.kind.mapped() {
        return None;
    }
    let r = b.recipe(&s.recipe)?;
    let parts: Vec<String> = how_steps(&r.how_html)
        .into_iter()
        .skip_while(|x| !x.starts_with(TWIN_HOW))
        .collect();
    let mut text = parts.join(" ");
    if text.is_empty() {
        return None;
    }
    // "For each twin, open F12a, right-click …" → "Right-click …"
    if let Some(rest) = text
        .strip_prefix(TWIN_HOW)
        .and_then(|t| t.trim_start_matches(',').trim_start().strip_prefix("open "))
    {
        if let Some((_, after)) = rest.split_once(", ") {
            let mut c = after.chars();
            text = c
                .next()
                .map(|f| f.to_uppercase().collect::<String>() + c.as_str())
                .unwrap_or_default();
        }
    }
    Some(text)
}

fn how_steps(how: &str) -> Vec<String> {
    // "Fig. 1" is a reference, not the end of a step.
    const FIG: &str = "Fig.\u{a0}";
    how.replace("Fig. ", FIG)
        .split(". ")
        .map(|p| p.trim().trim_end_matches('.').trim().replace(FIG, "Fig. "))
        .filter(|p| !p.is_empty())
        .map(|p| format!("{p}."))
        .collect()
}

fn step_text(p: &Progress, s: &Step) -> String {
    let b = &p.booklet;
    let mut t = format!("App: {}. File: {}.\n", s.app.label(), p.name(s));
    if let Some(r) = b.recipe(&s.recipe) {
        t.push_str(&format!(
            "Recipe {}: {}\nHow: {}\n",
            r.id,
            strip_tags(&r.make_html),
            strip_tags(&r.how_html)
        ));
        if s.variant != 'a' {
            if let Some(tw) = r.twins.iter().find(|t| t.letter == s.variant) {
                t.push_str(&format!(
                    "This is twin {}: open {}, change only: {}, then Save As {}.\n",
                    s.variant,
                    Step::parse(&format!(
                        "{}:{}{}",
                        s.app.key(),
                        r.id,
                        steps::twin_base(r, s.variant)
                    ))
                    .map(|a| p.fid(&a))
                    .unwrap_or_default(),
                    strip_tags(&tw.html),
                    p.name(s)
                ));
            }
        }
        let intro = match (s.app, r.group) {
            (_, 'S') => strip_tags(&b.sheet_intro),
            (_, 'X' | 'E') => strip_tags(&b.history_intro),
            (_, 'F') if steps::fusion_history(&r.id) => strip_tags(&b.fusion_history_intro),
            (_, 'A') => strip_tags(&b.asm_intro),
            (_, 'D') => strip_tags(&b.drawings_intro),
            (_, 'O') => strip_tags(&b.onshape_intro),
            (_, 'M') => strip_tags(&b.cam_intro),
            _ => String::new(),
        };
        if !intro.is_empty() {
            t.push_str(&format!("Section note: {intro}\n"));
        }
        if matches!(r.group, 'P' | 'F' | 'S' | 'X' | 'E') {
            t.push_str(&format!("Coordinates: {}\n", strip_tags(&b.coords_html)));
        }
        if let Some((intro, table)) = b
            .mapping(s.app.kind)
            .filter(|_| s.app.kind.mapped() || uses_common_table(s.app.kind, r))
        {
            t.push_str(&format!(
                "{} mapping: {}\n{}\n",
                s.app.kind.label(),
                strip_tags(intro),
                strip_tags(table)
            ));
        }
    }
    t
}

fn outcome_html(u: &Upload, o: &Outcome, v: &Volunteer, s: &Step, content: &Content) -> String {
    let (cls, head) = match o.verdict {
        Verdict::Match => ("ok", "Matches the recipe"),
        Verdict::Mismatch if u.kept => ("note", "Kept as it is, with your note"),
        Verdict::Mismatch => ("bad", "Not quite yet"),
        Verdict::Unchecked => ("ok", "Received"),
        Verdict::Unreadable => ("note", "Received; our reader couldn't open it"),
        Verdict::NotNeeded => ("neutral", ""),
        Verdict::Sample => ("neutral", "Version sample"),
    };
    let head = if o.verdict == Verdict::NotNeeded {
        format!("Not needed in {}", s.app.label())
    } else {
        head.to_string()
    };
    let rev = made_rev(content, s, u);
    let newer = crate::changes::after(&content.revisions, &s.recipe, rev);
    let made = if newer.is_empty() {
        String::new()
    } else {
        format!(" · made from {} r{rev}", esc(&s.recipe))
    };
    let mut h = format!(
        r#"<div class="result {cls}" id="result"><b>{head}.</b> {}<br><span class="muted">{} · uploaded {}{made}</span>"#,
        esc(&o.summary),
        esc(&u.original_name),
        ago(u.created)
    );
    if u.consent == "cc0" {
        // Released only once the privacy scan finished clean; until then it is waiting for that check.
        h.push_str(if u.privacy_scan == Some(1) && !u.privacy_hit {
            r#"<br><small class="muted">CC0: you released this file publicly</small>"#
        } else {
            r#"<br><small class="muted">CC0: your file is waiting for the privacy check before it is released</small>"#
        });
    }
    if u.privacy_hit {
        h.push_str(&format!(
            r#"<br><small class="muted" id="privacy-note">{}</small>"#,
            esc(privacy_note(u.privacy_scan))
        ));
    }
    if !o.notes.is_empty() {
        h.push_str("<ul>");
        for n in &o.notes {
            h.push_str(&format!("<li>{}</li>", esc(n)));
        }
        h.push_str("</ul>");
    }
    if let Some(last) = newer.last() {
        h.push_str(&format!(
            r#"<p style="margin:8px 0 2px"><b>Updated since your file</b> (r{rev} to r{}):</p><ul>"#,
            last.rev
        ));
        for r in &newer {
            h.push_str(&format!("<li>r{}: {}</li>", r.rev, esc(&r.what)));
        }
        h.push_str("</ul><p class=\"muted\" style=\"margin:2px 0 6px\">Your file still counts. If an update needs a new file, we'll ask for it here.</p>");
    }
    if o.verdict == Verdict::Mismatch && !u.kept {
        h.push_str(&format!(
            r#"<p style="margin:6px 0">Fix it and drop the new file below. Or keep this one and tell us why:</p>
<form method="post" action="{}" class="row" style="margin:0"><input type="hidden" name="upload_id" value="{}"><input type="text" name="note" required maxlength="1000" placeholder="e.g. made from b, or my app has no such option" style="flex:1;min-width:180px"><button class="ghost">Keep it</button></form>"#,
            vurl(v, &format!("/step/{}/keep", s.key())),
            u.id
        ));
    }
    h.push_str("</div>");
    h
}

fn thread_html(v: &Volunteer, qs: &[Question]) -> (String, bool, usize) {
    let mut h = String::new();
    let mut pending = false;
    let mut answers = 0;
    for q in qs {
        h.push_str(&format!(
            r#"<div class="msg me"><div class="who">You · {}</div>{}"#,
            ago(q.created),
            esc_lines(&q.text)
        ));
        if q.screenshot.is_some() {
            h.push_str(&format!(
                r#"<img src="{}" alt="Your screenshot">"#,
                vurl(v, &format!("/shot/{}", q.id))
            ));
        }
        h.push_str("</div>");
        if q.status == "ai_pending" {
            pending = true;
            h.push_str(r#"<div class="msg"><div class="who">Helper</div><span class="muted">Thinking… a few seconds.</span></div>"#);
        }
        if let Some(a) = &q.ai_answer {
            answers += 1;
            h.push_str(&format!(
                r#"<div class="msg"><div class="who">Helper (AI)</div>{}</div>"#,
                esc_lines(a)
            ));
        }
        if let Some(a) = &q.answer {
            answers += 1;
            h.push_str(&format!(
                r#"<div class="msg"><div class="who">Team</div>{}</div>"#,
                esc_lines(a)
            ));
        } else if q.status == "open" {
            pending = true;
            h.push_str(r#"<p class="muted" style="margin:2px 0">A person will answer here. Carry on meanwhile; this updates by itself.</p>"#);
        } else if q.status == "ai_answered" {
            h.push_str(&format!(
                r#"<form method="post" action="{}"><button class="ghost" style="padding:5px 10px;font-size:.88rem">Still stuck? Ask a person</button></form>"#,
                vurl(v, &format!("/q/{}/person", q.id))
            ));
        }
    }
    (h, pending, answers)
}

/// The questions box (`ctx` is a step key or "general"): `inline` on a file's screen (a section under the drop zone), otherwise a
/// floating button with a panel (the progress page, for volunteers without the team chat).
fn widget(v: &Volunteer, ctx: &str, ctx_label: &str, qs: &[Question], inline: bool) -> String {
    let (thread, pending, answers) = thread_html(v, qs);
    let thread = if thread.is_empty() {
        r#"<p class="empty">Stuck, or something unclear? Ask here; a screenshot helps.</p>"#
            .to_string()
    } else {
        thread
    };
    let js = |s: String| serde_json::to_string(&s).unwrap_or_else(|_| "\"\"".into());
    format!(
        r##"<div id="hw"{cls}>{toggle}<div id="hw-panel" hidden role="{role}" aria-label="Questions">
<div class="hw-head"><div><b>{title}</b> <small>· we'll answer here</small></div>{close}</div>
<div id="hw-thread">{thread}</div>
<form id="hw-form"><textarea id="hw-text" name="text" maxlength="{MAX_TEXT}" placeholder="What's unclear? What do you see?" required></textarea>
<div id="hw-drop"><label class="pick">Attach a screenshot<input type="file" id="hw-file" accept="image/png,image/jpeg,image/webp,image/gif" hidden></label> <span class="muted">or paste one</span></div>
<div class="err" id="hw-err"></div>
<div class="row"><span class="muted" style="font-size:.82rem">Enter sends · Shift+Enter: new line</span><button>Send</button></div></form></div>
{button}</div>
<script>
(function(){{
var W=document.getElementById("hw"),btn=document.getElementById("hw-btn"),panel=document.getElementById("hw-panel"),th=document.getElementById("hw-thread");
var form=document.getElementById("hw-form"),ta=document.getElementById("hw-text"),dz=document.getElementById("hw-drop"),fi=document.getElementById("hw-file"),err=document.getElementById("hw-err");
var askUrl={ask},threadUrl={turl},pending={pending},answers={answers},shot=null,timer=null,dzText=dz.innerHTML;
function seen(){{try{{return parseInt(localStorage.getItem("hw-seen")||"0",10)}}catch(e){{return 0}}}}
function markSeen(){{try{{localStorage.setItem("hw-seen",String(answers))}}catch(e){{}}W.classList.remove("unread")}}
function badge(){{if(panel.hidden&&answers>seen())W.classList.add("unread");else if(!panel.hidden)markSeen()}}
function open(o){{if(!btn){{if(o)ta.focus();return}}panel.hidden=!o;btn.setAttribute("aria-expanded",o?"true":"false");try{{localStorage.setItem("hw-open",o?"1":"0")}}catch(e){{}}if(o){{markSeen();th.scrollTop=th.scrollHeight;ta.focus()}}}}
if(btn){{btn.onclick=function(){{open(panel.hidden)}};var hc=document.getElementById("hw-close");if(hc)hc.onclick=function(){{open(false)}}}}
th.scrollTop=th.scrollHeight;
if(location.hash==="#questions")open(true);else if(btn&&!W.classList.contains("inline"))try{{if(localStorage.getItem("hw-open")==="1")open(true)}}catch(e){{}}
badge();
function setShot(f){{if(!f||!/^image\//.test(f.type)){{err.textContent="Screenshots must be images.";return}}shot=f;err.textContent="";dz.classList.add("has");dz.textContent="Screenshot attached: "+(f.name||"pasted image")+" · click to remove";}}
dz.addEventListener("click",function(e){{if(shot&&e.target===dz){{shot=null;dz.classList.remove("has");dz.innerHTML=dzText;rebind()}}}});
function rebind(){{fi=document.getElementById("hw-file");if(fi)fi.onchange=function(){{setShot(fi.files[0])}}}}rebind();
["dragenter","dragover"].forEach(function(t){{dz.addEventListener(t,function(e){{e.preventDefault();e.stopPropagation();dz.classList.add("over")}})}});
dz.addEventListener("dragleave",function(){{dz.classList.remove("over")}});
dz.addEventListener("drop",function(e){{e.preventDefault();e.stopPropagation();dz.classList.remove("over");if(e.dataTransfer.files.length)setShot(e.dataTransfer.files[0])}});
panel.addEventListener("drop",function(e){{e.stopPropagation()}});
ta.addEventListener("paste",function(e){{var it=(e.clipboardData||{{}}).items||[];for(var i=0;i<it.length;i++){{if(it[i].kind==="file"&&/^image\//.test(it[i].type)){{setShot(it[i].getAsFile());e.preventDefault();return}}}}}});
ta.addEventListener("keydown",function(e){{if(e.key==="Enter"&&!e.shiftKey){{e.preventDefault();form.requestSubmit()}}}});
function refresh(){{clearTimeout(timer);fetch(threadUrl,{{cache:"no-store"}}).then(function(r){{return r.json()}}).then(function(d){{th.innerHTML=d.html||th.innerHTML;pending=d.pending;answers=d.answers;th.scrollTop=th.scrollHeight;badge();if(pending)timer=setTimeout(refresh,5000)}}).catch(function(){{timer=setTimeout(refresh,15000)}})}}
if(pending)timer=setTimeout(refresh,4000);
th.addEventListener("submit",function(e){{e.preventDefault();fetch(e.target.action,{{method:"POST"}}).then(refresh)}});
form.addEventListener("submit",function(e){{e.preventDefault();if(!ta.value.trim())return;var fd=new FormData();fd.append("text",ta.value);if(shot)fd.append("screenshot",shot,shot.name||"screenshot.png");
err.textContent="Sending…";fetch(askUrl,{{method:"POST",body:fd}}).then(function(r){{if(!r.ok)return r.text().then(function(t){{var p=new DOMParser().parseFromString(t,"text/html").querySelector("p");throw new Error(p?p.textContent:"Couldn't send.")}});
ta.value="";shot=null;dz.classList.remove("has");dz.innerHTML=dzText;rebind();err.textContent="";refresh()}}).catch(function(x){{err.textContent=x.message}})}});
}})();
</script>"##,
        cls = if inline { r#" class="inline""# } else { "" },
        role = if inline { "region" } else { "dialog" },
        title = esc(ctx_label),
        close = if inline {
            ""
        } else {
            r#"<button type="button" id="hw-close" aria-label="Close">×</button>"#
        },
        // Inline: one quiet line that unfolds the box in place. Floating: the round button.
        toggle = if inline {
            format!(
                r#"<button type="button" id="hw-btn" class="hw-toggle" aria-expanded="false">{}<span class="dot"></span></button>"#,
                if qs.is_empty() {
                    "Question about this file?".to_string()
                } else {
                    format!("Your questions about this file ({})", qs.len())
                }
            )
        } else {
            String::new()
        },
        button = if inline {
            ""
        } else {
            r#"<button type="button" id="hw-btn" aria-expanded="false">Questions? Ask us<span class="dot"></span></button>"#
        },
        ask = js(vurl(v, &format!("/step/{ctx}/ask"))),
        turl = js(vurl(v, &format!("/step/{ctx}/thread"))),
        pending = if pending { "true" } else { "false" },
    )
}

/// One app's table of contents, ordered by the strongest label among each set's files left.
/// Sets name the files they start from and assemblies list the parts they use.
fn toc_html(p: &Progress, v: &Volunteer, app: App, current: Option<&str>) -> String {
    let steps = p.app_steps(app);
    let mut recipes: Vec<String> = Vec::new();
    for s in &steps {
        if !recipes.contains(&s.recipe) {
            recipes.push(s.recipe.clone());
        }
    }
    let mut parent_file: HashMap<String, String> = HashMap::new();
    let mut uses: HashMap<String, Vec<String>> = HashMap::new();
    for r in &recipes {
        let a = Step {
            app,
            recipe: r.clone(),
            variant: 'a',
        };
        let deps = p.deps.get(&a.key()).cloned().unwrap_or_default();
        let same = deps
            .iter()
            .find(|d| steps::section(&d.recipe) == steps::section(r) && &d.recipe != r);
        if let Some(d) = same {
            parent_file.insert(r.clone(), d.file_id());
        }
        // Parts the set uses that its parent set doesn't already use.
        let inherited: Vec<String> = same
            .map(|d| {
                p.deps
                    .get(&d.key())
                    .cloned()
                    .unwrap_or_default()
                    .iter()
                    .map(|x| x.file_id())
                    .collect()
            })
            .unwrap_or_default();
        let other: Vec<String> = deps
            .iter()
            .filter(|d| Some(&d.recipe) != same.map(|x| &x.recipe))
            .map(|d| d.file_id())
            .filter(|f| !inherited.contains(f))
            .collect();
        if !other.is_empty() {
            uses.insert(r.clone(), other);
        }
    }
    #[allow(clippy::too_many_arguments)]
    fn set_html(
        r: &str,
        parent_file: &HashMap<String, String>,
        uses: &HashMap<String, Vec<String>>,
        steps: &[&Step],
        p: &Progress,
        v: &Volunteer,
        current: Option<&str>,
        // In "We need these", a group's baseline file is listed once more, grayed, for its place.
        in_baseline: bool,
    ) -> String {
        let b = &p.booklet;
        let mut h = format!(
            r#"<div class="tset root"><div class="thead"><span class="tid">{}</span><b>{}</b>"#,
            esc(r),
            esc(steps::title(r))
        );
        if let Some(pf) = parent_file.get(r) {
            h.push_str(&format!(r#"<span class="tag">from {}</span>"#, esc(pf)));
        }
        if let Some(u) = uses.get(r) {
            h.push_str(&format!(
                r#"<span class="tag">uses {}</span>"#,
                esc(&u.join(", "))
            ));
        }
        h.push_str(r#"</div><div class="tfiles">"#);
        let rec = b.recipe(r);
        let lead_in =
            regex::Regex::new(r"^(Copy of [PSAFXEDM]\d\d[a-z]\.\s*|[PSAFXEDM]\d\d[a-z]\s*\+\s*)");
        for s in steps.iter().filter(|s| s.recipe == r) {
            let desc = if s.variant == 'a' {
                // The recipe in brief, without the "Copy of P01a." / "S01a +" lead-in the tags show.
                let make = rec.map(|rc| strip_tags(&rc.make_html)).unwrap_or_default();
                let make = make.split(" Fig.").next().unwrap_or("").trim().to_string();
                let cut = lead_in
                    .as_ref()
                    .map(|re| re.replace(&make, "").to_string())
                    .unwrap_or(make);
                truncate(&cut, 70)
            } else {
                rec.and_then(|rc| rc.twins.iter().find(|t| t.letter == s.variant))
                    .map(|t| truncate(&strip_tags(&t.html), 60))
                    .unwrap_or_default()
            };
            let elsewhere = in_baseline && p.priority(s) == Priority::Baseline;
            let desc = if elsewhere {
                "in Baseline above".to_string()
            } else {
                desc
            };
            h.push_str(&format!(
                r#"<a class="tfile {cls}{here}" href="{href}" title="{title}"><span class="fid">{fid}</span><span class="tdesc">{desc}</span></a>"#,
                cls = if elsewhere { "locked" } else { chip_class(p.of(s)) },
                here = if Some(s.key().as_str()) == current { " here" } else { "" },
                href = vurl(v, &format!("/step/{}", s.key())),
                title = esc(&desc),
                fid = esc(&s.file_id()),
                desc = esc(&desc),
            ));
            h.push_str(&drawing_link(b, s));
        }
        h.push_str("</div></div>");
        h
    }
    let mut out = String::from(r#"<div class="tocsections">"#);
    for priority in [Priority::Baseline, Priority::Needed, Priority::Covered] {
        // Each file sits in its own group, so a set can show up in more than one; the counts
        // then match Start here.
        let files: Vec<&Step> = steps
            .iter()
            .copied()
            .filter(|s| p.priority(s) == priority)
            .collect();
        let n = files.len();
        let done = files.iter().filter(|s| p.finished(s)).count();
        out.push_str(&format!(
            r#"<section class="tocsec"><h3>{tick}{title} <span class="muted">({left} left)</span></h3><p class="muted">{explanation}</p>"#,
            tick = if done == n { "✓ " } else { "" },
            title = priority.heading(),
            left = n - done,
            explanation = esc(&priority.explanation(app)),
        ));
        // A needed group is shown whole, from its first file, even where that file is covered.
        let shown: Vec<&Step> = steps
            .iter()
            .copied()
            .filter(|s| {
                p.priority(s) == priority
                    || (priority == Priority::Needed && p.needed_groups.contains(&s.group()))
            })
            .collect();
        for r in recipes
            .iter()
            .filter(|r| shown.iter().any(|s| &s.recipe == *r))
        {
            out.push_str(&set_html(
                r,
                &parent_file,
                &uses,
                &shown,
                p,
                v,
                current,
                priority == Priority::Needed,
            ));
        }
        out.push_str("</section>");
    }
    out.push_str("</div>");
    out
}

const TOC_LEGEND: &str = r#"<p class="tlegend"><span class="tfile done"><span class="fid">done</span></span><span class="tfile unchecked"><span class="fid">received</span></span><span class="tfile attn"><span class="fid">needs a look</span></span><span class="tfile redo"><span class="fid">asked again</span></span><span class="tfile skip"><span class="fid">skipped</span></span><span class="tfile"><span class="fid">to do</span></span><span class="tfile locked"><span class="fid">waits for its base</span></span></p>"#;

async fn vol_toc(State(st): St, Path((token, app)): Path<(String, String)>) -> R {
    let v = st.volunteer(&token)?;
    let app = app_of(&v, &app)?;
    if app.kind == Kind::Onshape {
        return Ok(Html(page("Onshape", &top_right(&v), &onshape_own_designs(&v))).into_response());
    }
    let content = st.content();
    let c = st.conn()?;
    let p = progress(&c, &content, &v)?;
    drop(c);
    let ver = card_versions(&v)
        .get(&app.key())
        .cloned()
        .unwrap_or_else(|| app.label());
    let next = p.next_after(app, None).map(|n| {
        format!(
            r#"<a class="btn" href="{}">Continue: {}</a>"#,
            vurl(&v, &format!("/step/{}", n.key())),
            esc(&p.name(n))
        )
    });
    let body = format!(
        r#"<div class="stephead"><h1>Contents</h1><span class="where">{ver} · {done} of {total} files done</span><span class="spacer"></span>{next}</div>
<p class="muted" style="max-width:none">Files are grouped: the baseline everyone does, the files we still need, then files already covered, which come last. The tags show which files a set starts from or uses. Click any file to open it.</p>{fresh}{TOC_LEGEND}{toc}"#,
        ver = esc(&ver),
        done = p.app_done(app),
        total = p.app_wanted(app).len(),
        next = next.unwrap_or_default(),
        toc = toc_html(&p, &v, app, None),
        fresh = fresh_release_note(app),
    );
    Ok(Html(page_with("Contents", &top_right(&v), &body, true)).into_response())
}

const UPLOAD_ICON: &str = r##"<svg viewBox="0 0 64 64" aria-hidden="true"><path d="M14 44v8h36v-8" fill="none" stroke="#1f6f5c" stroke-width="4" stroke-linecap="round" stroke-linejoin="round"/><path d="M32 40V12M20 24l12-12 12 12" fill="none" stroke="#1f6f5c" stroke-width="4" stroke-linecap="round" stroke-linejoin="round"/></svg>"##;

async fn vol_step(State(st): St, Path((token, key)): Path<(String, String)>) -> R {
    let v = st.volunteer(&token)?;
    let content = st.content();
    let b = &content.booklet;
    let s = step_of(&content, &key)?;
    let c = st.conn()?;
    let p = progress(&c, &content, &v)?;
    if s.app.kind == Kind::Onshape {
        let mut body = onshape_own_designs(&v);
        body.push_str(&format!("<h2>{}: previous submissions</h2>", esc(&s.file_id())));
        for u in db::uploads_for(&c, v.id)?.iter().filter(|u| u.step == s.key()) {
            if let Ok(o) = serde_json::from_str::<Outcome>(&u.outcome) {
                body.push_str(&outcome_html(u, &o, &v, &s, &content));
            }
        }
        return Ok(Html(page("Onshape", &top_right(&v), &body)).into_response());
    }
    let qs = db::questions_for(&c, v.id, Some(&s.key()))?;
    let samples = db::uploads_for(&c, v.id)?;
    drop(c);
    let app_steps = p.app_steps(s.app);
    let pos = app_steps
        .iter()
        .position(|x| x.key() == s.key())
        .unwrap_or(0);
    let folder = folder_name(&v, s.app);

    // Header: file, where we are, this recipe's files, previous/next, skip.
    let mut chips = String::new();
    let files: Vec<_> = app_steps.iter().filter(|x| x.recipe == s.recipe).collect();
    for x in files {
        chips.push_str(&format!(
            r#"<a class="chip {}{}" href="{}">{}</a>"#,
            chip_class(p.of(x)),
            if x.key() == s.key() { " here" } else { "" },
            vurl(&v, &format!("/step/{}", x.key())),
            esc(&x.file_id())
        ));
    }
    let prev = pos.checked_sub(1).and_then(|i| app_steps.get(i)).map(|x| {
        format!(
            r#"<a class="btn ghost" href="{}">← {}</a>"#,
            vurl(&v, &format!("/step/{}", x.key())),
            esc(&x.file_id())
        )
    });
    let next = app_steps.get(pos + 1).map(|x| {
        format!(
            r#"<a class="btn ghost" href="{}">{} →</a>"#,
            vurl(&v, &format!("/step/{}", x.key())),
            esc(&x.file_id())
        )
    });
    let skip = if p.latest.contains_key(&s.key()) || p.of(&s) == Status::Locked {
        String::new()
    } else {
        format!(
            r#"<form method="post" action="{}"><button class="ghost" title="Skips this file and the ones that start from it">Skip for now</button></form>"#,
            vurl(&v, &format!("/step/{}/skip", s.key()))
        )
    };
    let mut body = format!(
        r##"<div class="stephead"><button type="button" class="ghost" id="toc-open" aria-controls="tocd" title="All files (C)">☰ Contents</button><h1>{fid}</h1>{badge}<span class="where">{app} · file {n} of {total}</span><span class="chips">{chips}</span><span class="spacer"></span>{prev}{next}{skip}</div>
<div id="tocback" hidden></div><aside id="tocd" hidden aria-label="Contents"><div class="tochead"><b>{app} contents</b><a href="{toc}">Open as a page</a><button type="button" class="ghost" id="toc-close" aria-label="Close">×</button></div>{legend}{tree}</aside>
<script>
(function(){{var d=document.getElementById("tocd"),bk=document.getElementById("tocback");
function show(o){{d.hidden=!o;bk.hidden=!o;if(o){{var h=d.querySelector(".tfile.here");if(h)h.scrollIntoView({{block:"center",inline:"nearest"}});d.scrollLeft=0}}}}
document.getElementById("toc-open").onclick=function(){{show(d.hidden)}};document.getElementById("toc-close").onclick=function(){{show(false)}};bk.onclick=function(){{show(false)}};
if(location.hash==="#contents")show(true);
document.addEventListener("keydown",function(e){{var t=e.target.tagName;if(t==="INPUT"||t==="TEXTAREA")return;if(e.key==="Escape")show(false);if(e.key==="c"||e.key==="C")show(d.hidden)}});}})();
</script>"##,
        app = s.app.label(),
        toc = vurl(&v, &format!("/toc/{}", s.app.key())),
        legend = TOC_LEGEND,
        tree = toc_html(&p, &v, s.app, Some(&s.key())),
        fid = esc(&s.file_id()),
        badge = p.label(&s),
        n = pos + 1,
        total = app_steps.len(),
        prev = prev.unwrap_or_default(),
        next = next.unwrap_or_default(),
    );

    if s.app.kind == Kind::Onshape { body.push_str(&onshape_own_designs(&v)); }
    // Column 1: the goal and numbered steps.
    let (mut goal, items) = step_items(&p, &s, &folder);
    let how_note = twin_how(b, &s)
        .map(|h| format!(r#"<p class="how-note"><b>How:</b> {h}</p>"#))
        .unwrap_or_default();
    if let Some(only) = b.recipe(&s.recipe).and_then(|r| r.only.as_deref()) {
        goal = format!(r#"<span class="only">{} only</span>{goal}"#, esc(only));
    }
    if b.recipe(&s.recipe).is_some_and(|r| r.priority) {
        goal = format!(r#"<span class="prio">High priority</span>{goal}"#);
    }
    let check_line = expect_line(content.expect.get(&s.file_id()), s.app.kind).unwrap_or_default();
    let r = b.recipe(&s.recipe);
    let mut list = String::new();
    for it in &items {
        list.push_str(&format!("<li>{it}</li>"));
    }
    // A redo: why, in one line above the steps (the steps already say what to make).
    let redo = p.redos.get(&s.key());
    let redo_line = redo
        .map(|r| {
            let first = p
                .latest
                .get(&s.key())
                .map(|u| format!(" · first version {}{}", esc(&p.prev_fid(&s)), u.booklet.as_deref().map(|b| format!(", booklet {}", esc(b))).unwrap_or_default()))
                .unwrap_or_default();
            format!(r#"<p class="redo-line"><b>We'd like this one again:</b> {} <span class="muted">Asked {}{first}.</span></p>"#, esc(&r.reason), ago(r.created))
        })
        .unwrap_or_default();
    let figs_for = step_figs(r, &s);
    let coords = coords_for(b, &s)
        .map(|c| format!(r#"<p class="coords"><b>Coordinates.</b> {c}</p>"#))
        .unwrap_or_default();
    let drawing = drawing_link(b, &s);
    let steps_col = format!(
        r#"<div class="col"><div class="card2">{redo_line}{fresh}<p class="goal">{goal}</p><ol class="bigsteps">{list}</ol>{how_note}{check_line}{drawing}</div>{}</div>"#,
        if figs_for.is_empty() {
            coords.as_str()
        } else {
            ""
        },
        fresh = fresh_release_note(s.app)
    );

    // Column 2: the figures this file needs, if any.
    let figs: Vec<&String> = figs_for.iter().filter_map(|n| b.figures.get(n)).collect();
    let fig_col = if figs.is_empty() {
        String::new()
    } else {
        let mut f = String::from(r#"<div class="col figcol">"#);
        f.push_str(&b.fig_defs);
        for x in &figs {
            f.push_str(x);
        }
        f.push_str(&coords);
        f.push_str("</div>");
        f
    };

    // Column 3: the result (if uploaded) and the drop zone; questions fold up underneath.
    let mut drop_col = String::from(r#"<div class="col dropcol">"#);
    let mut done_ok = false;
    for u in samples {
        if u.step == s.key() && u.verdict == "sample" {
            if let Ok(o) = serde_json::from_str::<Outcome>(&u.outcome) {
                drop_col.push_str(&outcome_html(&u, &o, &v, &s, &content));
            }
        }
    }
    if let Some(u) = p.latest.get(&s.key()) {
        if let Ok(o) = serde_json::from_str::<Outcome>(&u.outcome) {
            if redo.is_none() {
                drop_col.push_str(&outcome_html(u, &o, &v, &s, &content));
                done_ok = o.verdict != Verdict::Mismatch || u.kept;
                let companions: Vec<_> = exports_of(&st, &u.stored_path)
                    .into_iter()
                    .map(|ext| format!("{}.{}", esc(&p.fid(&s)), ext))
                    .collect();
                if !companions.is_empty() {
                    drop_col.push_str(&format!(
                        "<p>Received with it: {}.</p>",
                        and_list(&companions)
                    ));
                }
            }
        }
    }
    if done_ok {
        match p.next_after(s.app, Some(&s.key())) {
            Some(n) => drop_col.push_str(&format!(
                r#"<a class="btn next" href="{}">Next: {} →</a>"#,
                vurl(&v, &format!("/step/{}", n.key())),
                esc(&p.name(n))
            )),
            None => drop_col.push_str(&format!(
                r#"<a class="btn next" href="{}">All done: see your progress</a>"#,
                vurl(&v, "")
            )),
        }
    }
    let blockers = p.blockers(&s);
    if !blockers.is_empty() {
        let first = blockers[0];
        let why = match p.of(first) {
            Status::Attention => format!(
                "{} needs another look first: fix it, or keep it with a note.",
                first.file_id()
            ),
            Status::Redo => format!(
                "Redo {} first, then make this one again from the new {}.",
                first.file_id(),
                p.fid(first)
            ),
            Status::Skipped | Status::Locked => {
                format!("You skipped {}, so this one waits for it.", first.file_id())
            }
            _ => format!("Do {} first.", first.file_id()),
        };
        let names: Vec<String> = blockers
            .iter()
            .map(|b| format!(r#"<b class="mono">{}</b>"#, esc(&b.file_id())))
            .collect();
        drop_col.push_str(&format!(
            r##"<div class="dropzone locked"><svg viewBox="0 0 64 64" aria-hidden="true"><rect x="14" y="28" width="36" height="26" rx="4" fill="none" stroke="#5b6662" stroke-width="4"/><path d="M22 28v-8a10 10 0 0 1 20 0v8" fill="none" stroke="#5b6662" stroke-width="4"/></svg>
<div class="big">Not yet</div><p>{fid} starts from {names}. {why}</p>
<div class="row" style="justify-content:center"><a class="btn" href="{go}">Go to {first}</a>{skip}</div></div>"##,
            fid = esc(&s.file_id()),
            names = names.join(" and "),
            why = esc(&why),
            go = vurl(&v, &format!("/step/{}", first.key())),
            first = esc(&first.file_id()),
            skip = match p.next_after(s.app, Some(&s.key())).filter(|n| n.key() != first.key()) {
                Some(n) => format!(r#"<a class="btn ghost" href="{}">Do {} instead</a>"#, vurl(&v, &format!("/step/{}", n.key())), esc(&n.file_id())),
                None => String::new(),
            }
        ));
        drop_col.push_str(&widget(
            &v,
            &s.key(),
            &format!("Questions about {}", s.file_id()),
            &qs,
            true,
        ));
        drop_col.push_str("</div>");
        body.push_str(&format!(
            r#"<div class="stepgrid{}">{steps_col}{fig_col}{drop_col}</div>"#,
            if figs.is_empty() { " nofig" } else { "" }
        ));

        return Ok(Html(page_with(&s.file_id(), &top_right(&v), &body, true)).into_response());
    }
    // Fusion updates itself: once a session, confirm the build before dropping files.
    if version_stale(&v, s.app) {
        drop_col.push_str(&version_check_html(&v, s.app, &s.key(), &s.file_id()));
        drop_col.push_str(&widget(
            &v,
            &s.key(),
            &format!("Questions about {}", s.file_id()),
            &qs,
            true,
        ));
        drop_col.push_str("</div>");
        body.push_str(&format!(
            r#"<div class="stepgrid{}">{steps_col}{fig_col}{drop_col}</div>"#,
            if figs.is_empty() { " nofig" } else { "" }
        ));
        return Ok(Html(page_with(&s.file_id(), &top_right(&v), &body, true)).into_response());
    }
    // Creo numbers its saves; CATIA and Alibre use mixed-case extensions. Let these through file
    // pickers with case-sensitive filters; the drop box and server check the extension.
    let mut accept: Vec<String> = if matches!(s.app.kind, Kind::Creo | Kind::Catia | Kind::Alibre) {
        vec![]
    } else {
        s.extensions().iter().map(|e| format!(".{e}")).collect()
    };
    // Companion exports go in the same drop as the design.
    let drawing = s.is_drawing();
    let multiple = !s.companions().is_empty();
    if !accept.is_empty() {
        for (_, exts, _) in s.companions() {
            accept.extend(exts.iter().map(|e| format!(".{e}")));
        }
    }
    drop_col.push_str(&format!(
        r#"<div class="dropzone" id="drop">{UPLOAD_ICON}<div class="big">{verb}</div><div class="name">{name}</div>
<div class="muted">{from}</div>
<div class="dz-actions"><label class="pick">{choose}<input type="file" id="cad-file" accept="{acc}"{multi} hidden></label><span class="muted">·</span><button type="button" class="linkish" id="note-open">Add a note</button></div>
<input type="text" id="cad-note" maxlength="1000" hidden placeholder="Did anything differently? Say so here, then drop the file"><div class="err" id="drop-err"></div></div>"#,
        verb = if redo.is_some() { "Drop the redone" } else if p.latest.contains_key(&s.key()) { "Drop a new version of" } else { "Drop" },
        name = {
            let mut names = vec![esc(&p.name(&s))];
            for (field, exts, _) in s.companions() {
                if Step::companion_required(field) {
                    names.push(format!("{}.{}", esc(&p.fid(&s)), exts.first().copied().unwrap_or("")));
                }
            }
            and_list(&names)
        },
        from = if drawing || s.is_cam() {
            format!("all at once, from your {} folder · checked by hand", esc(&folder))
        } else {
            format!("from your {} folder · checked in seconds", esc(&folder))
        },
        choose = if multiple { "Choose the files" } else { "Choose the file" },
        multi = if multiple { " multiple" } else { "" },
        acc = accept.join(","),
    ));
    drop_col.push_str(&widget(
        &v,
        &s.key(),
        &format!("Questions about {}", s.file_id()),
        &qs,
        true,
    ));
    drop_col.push_str("</div>");

    body.push_str(&format!(
        r##"<div class="stepgrid{nofig}">{steps_col}{fig_col}{drop_col}</div><div id="dragveil"></div>
<script>
(function(){{
var zone=document.getElementById("drop"),input=document.getElementById("cad-file"),err=document.getElementById("drop-err"),note=document.getElementById("cad-note");
var upUrl={up},here={here},exts={exts},extras={extras},depth=0,busy=false;
function hasFiles(e){{var t=e.dataTransfer&&e.dataTransfer.types;return t&&Array.prototype.indexOf.call(t,"Files")>=0}}
function inWidget(e){{var w=document.getElementById("hw");return w&&w.contains(e.target)}}
document.addEventListener("dragenter",function(e){{if(!hasFiles(e)||inWidget(e))return;depth++;document.body.classList.add("dragging")}});
document.addEventListener("dragleave",function(e){{if(!hasFiles(e))return;depth=Math.max(0,depth-1);if(!depth)document.body.classList.remove("dragging")}});
document.addEventListener("dragover",function(e){{if(hasFiles(e))e.preventDefault()}});
document.addEventListener("drop",function(e){{if(!hasFiles(e))return;e.preventDefault();depth=0;document.body.classList.remove("dragging");if(inWidget(e))return;send(e.dataTransfer.files)}});
input.onchange=function(){{send(input.files)}};
document.getElementById("note-open").onclick=function(){{note.hidden=false;this.hidden=true;note.focus()}};
function extOf(f){{return f.name.toLowerCase().replace(/\.(prt|asm)\.\d+$/,".$1").split(".").pop()||""}}
function send(list){{if(!list||!list.length||busy)return;var files=Array.prototype.slice.call(list),f=files[0],got=[];
if(extras.length){{f=files.filter(function(x){{return exts.indexOf(extOf(x))>=0}})[0];
var miss=!f;extras.forEach(function(c){{var x=files.filter(function(y){{return c[1].indexOf(extOf(y))>=0}})[0];if(x)got.push([c[0],x]);else if(c[2])miss=true}});
if(miss){{err.textContent="Drop the design and its exports together ("+[exts].concat(extras.map(function(c){{return c[1]}})).map(function(e){{return "."+e.join(" or .")}}).join(", ")+"): select them all, then drop or choose them.";return}}}}
var ext=extOf(f);
if(exts.indexOf(ext)<0){{err.textContent="This screen needs a ."+exts.join(" or .")+" file; that one is ."+ext+".";return}}
busy=true;err.textContent="";zone.classList.add("busy");zone.querySelector(".big").textContent="Uploading and checking…";
var fd=new FormData();fd.append("file",f,f.name);got.forEach(function(g){{fd.append(g[0],g[1],g[1].name)}});if(note.value.trim())fd.append("note",note.value.trim());
portalUpload(upUrl,fd).then(function(r){{if(r.ok){{location.href=here+"?t="+Date.now()+"#result";return}}
return r.text().then(function(t){{var p=new DOMParser().parseFromString(t,"text/html").querySelector("p");throw new Error(p?p.textContent:"Upload failed.")}})}})
.catch(function(x){{busy=false;zone.classList.remove("busy");zone.querySelector(".big").textContent="Drop";err.textContent=x.message+" Your copy in the folder is safe; try again."}})}}
}})();
</script>"##,
        nofig = if figs.is_empty() { " nofig" } else { "" },
        up = serde_json::to_string(&vurl(&v, &format!("/step/{}/upload", s.key()))).unwrap_or_default(),
        here = serde_json::to_string(&vurl(&v, &format!("/step/{}", s.key()))).unwrap_or_default(),
        exts = serde_json::to_string(&s.extensions()).unwrap_or_default(),
        extras = serde_json::to_string(
            &s.companions()
                .iter()
                .map(|(field, exts, _)| (*field, *exts, Step::companion_required(field)))
                .collect::<Vec<_>>()
        )
        .unwrap_or_default(),
    ));

    Ok(Html(page_with(&s.file_id(), &top_right(&v), &body, true)).into_response())
}

/// A question's context: a file screen, or "general" (the progress page).
fn ctx_of(content: &Content, key: &str) -> Result<Option<Step>, AppError> {
    if key == "general" {
        Ok(None)
    } else {
        step_of(content, key).map(Some)
    }
}

async fn vol_thread(State(st): St, Path((token, key)): Path<(String, String)>) -> R {
    let v = st.volunteer(&token)?;
    let content = st.content();
    let ctx = ctx_of(&content, &key)?;
    let ctx_key = ctx
        .as_ref()
        .map(|s| s.key())
        .unwrap_or_else(|| "general".into());
    let qs = db::questions_for(&*st.conn()?, v.id, Some(&ctx_key))?;
    let (html, pending, answers) = thread_html(&v, &qs);
    Ok(
        Json(serde_json::json!({"html": html, "pending": pending, "answers": answers}))
            .into_response(),
    )
}

/// Whether an uploaded file's name is `want`, ignoring case, spaces, dashes, and underscores
/// ("p04c v2.ipt" is "P04c-v2.ipt").
fn same_name(got: &str, want: &str) -> bool {
    let norm = |n: &str| {
        save_number(n)
            .0
            .chars()
            .filter(|c| c.is_ascii_alphanumeric() || *c == '.')
            .collect::<String>()
            .to_ascii_lowercase()
    };
    norm(got) == norm(want)
}

/// The extension, lower case; a Creo save number is not one ("p01a.prt.3" is .prt).
pub fn ext_of(name: &str) -> String {
    save_number(name)
        .0
        .rsplit_once('.')
        .map(|(_, e)| e.to_ascii_lowercase())
        .unwrap_or_default()
}

/// Creo numbers every save of a part or assembly: "p01a.prt.3" is "p01a.prt", save 3. Any other
/// name is itself, save 0.
fn save_number(name: &str) -> (&str, u32) {
    if let Some((base, n)) = name.rsplit_once('.') {
        let creo = base.to_ascii_lowercase();
        if !n.is_empty()
            && n.len() <= 6
            && n.bytes().all(|b| b.is_ascii_digit())
            && (creo.ends_with(".prt") || creo.ends_with(".asm"))
        {
            return (base, n.parse().unwrap_or(0));
        }
    }
    (name, 0)
}

pub fn safe_handle(h: &str) -> String {
    h.chars()
        .map(|c| {
            if c.is_ascii_alphanumeric() || c == '-' || c == '_' {
                c
            } else {
                '_'
            }
        })
        .collect()
}

pub fn hex(bytes: &[u8]) -> String {
    bytes.iter().map(|b| format!("{b:02x}")).collect()
}

pub struct Parts {
    pub file: Option<(String, Vec<u8>)>,
    /// Companion exports, by form field.
    pub extras: HashMap<String, (String, Vec<u8>)>,
    pub fields: HashMap<String, String>,
}

pub async fn read_multipart(
    mut mp: Multipart,
    file_field: &str,
    cap: usize,
) -> Result<Parts, AppError> {
    let mut out = Parts {
        file: None,
        extras: HashMap::new(),
        fields: HashMap::new(),
    };
    while let Some(field) = mp
        .next_field()
        .await
        .map_err(|e| bad(&format!("upload failed: {e}")))?
    {
        let name = field.name().unwrap_or("").to_string();
        if name == file_field || matches!(name.as_str(), "pdf" | "dxf" | "tools" | "nc") {
            let fname = field.file_name().unwrap_or("").to_string();
            let data = field
                .bytes()
                .await
                .map_err(|e| bad(&format!("upload failed: {e}")))?;
            if data.len() > cap {
                return Err(bad("That file is too large."));
            }
            if !data.is_empty() {
                if name == file_field {
                    out.file = Some((fname, data.to_vec()));
                } else {
                    out.extras.insert(name, (fname, data.to_vec()));
                }
            }
        } else {
            let text = field
                .text()
                .await
                .map_err(|e| bad(&format!("upload failed: {e}")))?;
            out.fields.insert(name, truncate(&text, MAX_TEXT));
        }
    }
    Ok(out)
}

async fn vol_upload(State(st): St, Path((token, key)): Path<(String, String)>, mp: Multipart) -> R {
    let v = st.volunteer(&token)?;
    let parts = read_multipart(mp, "file", MAX_CAD_BYTES).await?;
    save_step_file(&st, &v, &key, parts, true).await?;
    Ok(Redirect::to(&vurl(&v, &format!("/step/{key}#result"))).into_response())
}

async fn save_step_file(
    st: &AppState,
    v: &Volunteer,
    key: &str,
    mut parts: Parts,
    notice: bool,
) -> Result<i64, AppError> {
    let content = st.content();
    let s = step_of(&content, &key)?;
    if !steps::parse_apps(&v.apps).contains(&s.app) {
        return Err(bad("This file is not in your chosen apps."));
    }
    {
        let c = st.conn()?;
        let p = progress(&c, &content, &v)?;
        let blockers = p.blockers(&s);
        if !blockers.is_empty() {
            let names: Vec<String> = blockers.iter().map(|b| b.file_id()).collect();
            return Err(bad(&format!(
                "{} starts from {}. Do that first.",
                s.file_id(),
                names.join(" and ")
            )));
        }
    }
    if version_stale(&v, s.app) {
        return Err(bad(&format!(
            "Please confirm your {} build first (Help → About), on this file's page.",
            s.app.kind.label()
        )));
    }
    let (orig, bytes) = parts
        .file
        .take()
        .ok_or_else(|| bad("Pick a file to upload."))?;
    let ext = ext_of(&orig);
    let auxiliary = s.is_cam()
        && (matches!(ext.as_str(), "nc" | "tap" | "txt")
            || (s.file_id() == "M02a" && ext == "tools"));
    if !s.extensions().contains(&ext.as_str()) && !auxiliary {
        return Err(bad(&format!(
            "This step needs a .{} file; that one is .{}.",
            s.extensions().join(" or ."),
            if ext.is_empty() { "?" } else { &ext }
        )));
    }
    if bytes.is_empty() {
        return Err(bad("Pick a file to upload."));
    }
    if bytes.len() > MAX_CAD_BYTES {
        return Err(bad("That file is too large."));
    }
    if crate::upload_policy::blocked(&orig, &bytes[..bytes.len().min(1024)], &[]) {
        return Err(bad("blocked: program or script"));
    }
    if auxiliary && ext == "tools" && steps::cam_name(&orig) != Some(steps::CamName::Library) {
        return Err(bad("Name the tool library M02a.tools."));
    }
    if auxiliary
        && ext != "tools"
        && !matches!(steps::cam_name(&orig), Some(steps::CamName::Program { id, .. }) if id == s.file_id())
    {
        return Err(bad(
            "Name the NC program <ID>__<post>.nc, .tap, or .txt, using a lower-case post slug.",
        ));
    }
    let mut extras: Vec<(String, Vec<u8>)> = Vec::new();
    for (field, exts, _) in s.companions().iter().filter(|_| !auxiliary) {
        let Some((xname, xbytes)) = parts.extras.remove(*field) else {
            if !Step::companion_required(field) {
                continue;
            }
            return Err(bad(&format!(
                "Send the .{} export with it: select all the files together.",
                exts.join(" or .")
            )));
        };
        if xbytes.is_empty() || xbytes.len() > MAX_CAD_BYTES {
            return Err(bad("The export is empty or too large."));
        }
        let xext = ext_of(&xname);
        let looks_right = match xext.as_str() {
            "pdf" => xbytes.starts_with(b"%PDF-"),
            "zip" => xbytes.starts_with(b"PK"),
            _ => true,
        };
        if crate::upload_policy::blocked(&xname, &xbytes[..xbytes.len().min(1024)], &[]) {
            return Err(bad("blocked: program or script"));
        }
        if *field == "nc"
            && s.is_cam()
            && !matches!(steps::cam_name(&xname), Some(steps::CamName::Program { id, .. }) if id == s.file_id())
        {
            return Err(bad(
                "Name the NC program <ID>__<post>.nc, .tap, or .txt, using a lower-case post slug.",
            ));
        }
        if !exts.contains(&xext.as_str()) || !looks_right {
            return Err(bad(&format!(
                "{xname} isn't a .{} export for this recipe.",
                exts.join(" or .")
            )));
        }
        extras.push((xext, xbytes));
    }
    let sha = hex(&Sha256::digest(&bytes));
    {
        let c = st.conn()?;
        let p = progress(&c, &content, &v)?;
        if !auxiliary && p.redos.contains_key(&s.key()) {
            // A redo saved under the old name has replaced their first file (and, for a part,
            // changed every assembly that uses it). Ask for the new name.
            if !same_name(&orig, &p.name(&s)) {
                return Err(bad(&format!(
                    "Save the redo as {} (a new name), so your {} stays as it is, then drop that file.",
                    p.name(&s),
                    p.prev_fid(&s)
                )));
            }
            // A redo that comes back byte for byte the same is the old file renamed.
            if p.latest.get(&s.key()).is_some_and(|u| u.sha256 == sha) {
                return Err(bad(&format!(
                    "That's your {} again, byte for byte. Make the change from the recipe, save, then drop the new file.",
                    p.prev_fid(&s)
                )));
            }
        }
    }
    let note = parts
        .fields
        .get("note")
        .map(|n| n.trim())
        .filter(|n| !n.is_empty());
    let extra_len: usize = extras.iter().map(|x| x.1.len()).sum();
    if db::bytes_for(&*st.conn()?, v.id)? + (bytes.len() + extra_len) as i64
        > MAX_BYTES_PER_VOLUNTEER
    {
        return Err(bad("You've sent us a lot of files already, more than we have room for. Ask us in the help box and we'll make space."));
    }
    let id = store_upload_noticed(
        &st,
        &content,
        &v,
        &s,
        Incoming {
            orig: &orig,
            bytes: &bytes,
            extras: &extras,
            note,
            booklet: &content.booklet.version,
            app_version: None,
        },
        notice,
    )
    .await?;
    if let Some(bot) = &st.bot {
        bot.ping_started(&*st.conn()?, v.id)?;
    }
    let verdict = db::upload(&*st.conn()?, id)?
        .map(|u| u.verdict)
        .unwrap_or_default();
    log(
        &st,
        v.id,
        "upload",
        &format!(
            "{} ({}): {verdict}{}",
            s.key(),
            truncate(&orig, 60),
            note.map(|n| format!(", note: {}", truncate(n, 80)))
                .unwrap_or_default()
        ),
    );
    Ok(id)
}

/// Records a folder of files a volunteer sent before the portal, in booklet order (so a twin's
/// base is in before the twin). Files already recorded byte for byte are left alone. With
/// `keep_note`, files that don't match are kept with that note, as the volunteer would.
pub async fn import_folder(
    st: &AppState,
    v: &Volunteer,
    dir: &std::path::Path,
    booklet: &str,
    keep_note: Option<&str>,
    flow: Option<&str>,
) -> Result<Vec<String>, String> {
    let apps = import_apps(v, flow)?;
    let files = folder_files(dir)?;
    let plan = ImportPlan {
        booklet,
        keep_note,
        apps,
        ..ImportPlan::default()
    };
    Ok(import_files(st, v, &files, &plan)
        .await?
        .iter()
        .map(Imported::line)
        .collect())
}

/// Which of a volunteer's flows a folder of files belongs to: the one named, else each app once
/// (refusing when two apps share an extension and the files could be either).
pub(crate) fn import_apps(v: &Volunteer, flow: Option<&str>) -> Result<Vec<App>, String> {
    let mut apps = steps::parse_apps(&v.apps);
    if let Some(f) = flow {
        apps.retain(|a| a.key() == f);
        if apps.is_empty() {
            return Err(format!(
                "{} has no flow {f} (they have: {})",
                v.handle, v.apps
            ));
        }
    } else if apps
        .iter()
        .enumerate()
        .any(|(i, a)| apps[..i].iter().any(|b| b.kind == a.kind))
    {
        return Err(format!(
            "{} has more than one year of the same app ({}); say which with --flow",
            v.handle, v.apps
        ));
    }
    if flow.is_none()
        && apps.iter().any(|a| a.kind == Kind::Nx)
        && apps.iter().any(|a| a.kind == Kind::Creo)
    {
        return Err(
            "NX and Creo both use .prt; choose the files' app and release with --flow".into(),
        );
    }
    if flow.is_none()
        && apps.iter().any(|a| a.kind == Kind::SolidEdge)
        && apps.iter().any(|a| a.kind == Kind::Creo)
    {
        return Err(
            "Solid Edge and Creo both use .asm; choose the files' app and year or release with --flow".into(),
        );
    }
    Ok(apps)
}

/// The regular files directly in a folder, by lower-case name.
pub(crate) fn folder_files(
    dir: &std::path::Path,
) -> Result<HashMap<String, std::path::PathBuf>, String> {
    let mut files = HashMap::new();
    for e in std::fs::read_dir(dir).map_err(|e| format!("{}: {e}", dir.display()))? {
        let path = e.map_err(|e| e.to_string())?.path();
        if let Some(n) = path.file_name().and_then(|n| n.to_str()) {
            if path.is_file() {
                files.insert(n.to_ascii_lowercase(), path.clone());
            }
        }
    }
    Ok(files)
}

/// How a set of recipe files is recorded: by `import` (a folder sent outside the portal) and by
/// Fixture Builder output (the bot API and `refile-as-fixtures`), through the same steps.
#[derive(Default)]
pub(crate) struct ImportPlan<'a> {
    /// The booklet version the files were made with.
    pub booklet: &'a str,
    /// Keep files that don't match, with this note.
    pub keep_note: Option<&'a str>,
    /// The flows the files belong to.
    pub apps: Vec<App>,
    /// Record only these file ids (lower case, "p04a"); the others are left out with
    /// `left_out_why`. None records every recipe file found.
    pub only: Option<&'a HashSet<String>>,
    pub left_out_why: &'a str,
    /// Keep a STEP export with the same name beside each design (builder output saves one).
    pub step_beside: bool,
    /// A note on every upload recorded.
    pub note: Option<&'a str>,
    /// The app version the files were made with, instead of the one on their card.
    pub app_version: Option<&'a str>,
}

/// What happened to one file of an import.
#[derive(Debug, Clone, PartialEq)]
pub(crate) enum Imported {
    Recorded {
        key: String,
        upload: i64,
        verdict: String,
        kept: bool,
    },
    /// The same bytes were already recorded for this step.
    Already {
        key: String,
        upload: i64,
    },
    Skipped {
        key: String,
        why: String,
    },
    /// A file that is no recipe file of these flows, or an older copy of one.
    LeftOut {
        name: String,
        older: bool,
    },
}

impl Imported {
    pub fn line(&self) -> String {
        match self {
            Imported::Recorded {
                key, verdict, kept, ..
            } => format!(
                "{key}: {verdict}{}",
                if *kept { " (kept with the note)" } else { "" }
            ),
            Imported::Already { key, .. } => format!("{key}: already in"),
            Imported::Skipped { key, why } => format!("{key}: {why}"),
            Imported::LeftOut { name, older: false } => {
                format!("not a file in their apps' list, left out: {name}")
            }
            Imported::LeftOut { name, older: true } => {
                format!("an older copy (a newer -vN is in the folder), left out: {name}")
            }
        }
    }
}

/// Records recipe files (lower-case name to path) for a volunteer in booklet order, so a twin's
/// base is in before the twin. Files already recorded byte for byte are left alone.
pub(crate) async fn import_files(
    st: &AppState,
    v: &Volunteer,
    files: &HashMap<String, std::path::PathBuf>,
    plan: &ImportPlan<'_>,
) -> Result<Vec<Imported>, String> {
    let content = st.content();
    let by_step = import_names(files.keys());
    let mut out = Vec::new();
    let mut used = std::collections::HashSet::new();
    for s in steps::steps_for(&content.booklet, &plan.apps) {
        let Some((name, path)) = s.extensions().iter().find_map(|e| {
            let n = format!("{}.{e}", s.file_id()).to_ascii_lowercase();
            let name = by_step.get(&n)?;
            files.get(name).map(|p| (name.clone(), p.clone()))
        }) else {
            continue;
        };
        let stem = name
            .rsplit_once('.')
            .map_or(name.as_str(), |x| x.0)
            .to_string();
        if plan
            .only
            .is_some_and(|only| !only.contains(&s.file_id().to_ascii_lowercase()))
        {
            used.insert(name);
            for e in ["step", "stp"] {
                used.insert(format!("{stem}.{e}"));
            }
            out.push(Imported::Skipped {
                key: s.key(),
                why: plan.left_out_why.to_string(),
            });
            continue;
        }
        let mut extras = Vec::new();
        let mut missing = false;
        for (field, exts, _) in s.companions() {
            if let Some((e, pp)) = exts
                .iter()
                .find_map(|e| files.get(&format!("{stem}.{e}")).map(|pp| (*e, pp)))
            {
                used.insert(format!("{stem}.{e}"));
                extras.push((
                    e.to_string(),
                    std::fs::read(pp).map_err(|e| format!("{}: {e}", pp.display()))?,
                ));
            } else if Step::companion_required(field) {
                missing = true;
            }
        }
        if missing {
            out.push(Imported::Skipped {
                key: s.key(),
                why: "its exports aren't all beside it, skipped".into(),
            });
            continue;
        }
        if plan.step_beside {
            if let Some((e, pp)) = ["step", "stp"]
                .iter()
                .find_map(|e| files.get(&format!("{stem}.{e}")).map(|pp| (*e, pp)))
            {
                used.insert(format!("{stem}.{e}"));
                extras.push((
                    "step".to_string(),
                    std::fs::read(pp).map_err(|e| format!("{}: {e}", pp.display()))?,
                ));
            }
        }
        used.insert(name);
        let bytes = std::fs::read(&path).map_err(|e| format!("{}: {e}", path.display()))?;
        if bytes.len() > MAX_CAD_BYTES {
            out.push(Imported::Skipped {
                key: s.key(),
                why: "too large, skipped".into(),
            });
            continue;
        }
        let sha = hex(&Sha256::digest(&bytes));
        {
            let c = st.conn().map_err(|e| e.1)?;
            if let Some(u) = db::uploads_for(&c, v.id)?
                .iter()
                .find(|u| u.step == s.key() && u.sha256 == sha)
            {
                out.push(Imported::Already {
                    key: s.key(),
                    upload: u.id,
                });
                continue;
            }
        }
        let orig = path
            .file_name()
            .and_then(|n| n.to_str())
            .unwrap_or_default()
            .to_string();
        let id = store_upload(
            st,
            &content,
            v,
            &s,
            Incoming {
                orig: &orig,
                bytes: &bytes,
                extras: &extras,
                note: plan.note,
                booklet: plan.booklet,
                app_version: plan.app_version,
            },
        )
        .await
        .map_err(|e| e.1)?;
        let ping = match &st.bot {
            Some(bot) => bot.ping_started(&*st.conn().map_err(|e| e.1)?, v.id)?,
            None => None,
        };
        if let Some(ping) = ping {
            let _ = ping.await;
        }
        let c = st.conn().map_err(|e| e.1)?;
        let verdict = db::upload(&c, id)?.map(|u| u.verdict).unwrap_or_default();
        let kept = match plan.keep_note {
            Some(n) if verdict == "mismatch" => {
                db::keep_upload(&c, v.id, id, n)?;
                true
            }
            _ => false,
        };
        out.push(Imported::Recorded {
            key: s.key(),
            upload: id,
            verdict,
            kept,
        });
    }
    let mut unused: Vec<&String> = files.keys().filter(|n| !used.contains(*n)).collect();
    unused.sort();
    let newer: std::collections::HashSet<&String> = by_step.values().collect();
    for n in unused {
        out.push(Imported::LeftOut {
            name: n.clone(),
            older: !newer.contains(n),
        });
    }
    Ok(out)
}

/// For a folder of file names (matched without case), which one to import for each "id.ext": a redo saved as
/// "S03a-v2.ipt" counts as S03a, and the highest version wins over the plain name. Creo's
/// numbered saves ("p01a.prt.3") count too, the newest save winning within a version.
fn import_names<'a>(names: impl Iterator<Item = &'a String>) -> HashMap<String, String> {
    let mut best: HashMap<String, ((u32, u32), String)> = HashMap::new();
    for n in names {
        let lower = n.to_ascii_lowercase();
        let (plain, save) = save_number(&lower);
        let Some((stem, ext)) = plain.rsplit_once('.') else {
            continue;
        };
        let (id, ver) = match stem.rsplit_once("-v") {
            Some((id, v)) if !v.is_empty() && v.bytes().all(|b| b.is_ascii_digit()) => {
                (id, v.parse().unwrap_or(0))
            }
            _ => (stem, 1),
        };
        let key = format!("{id}.{ext}");
        if best.get(&key).is_none_or(|(v, _)| (ver, save) > *v) {
            best.insert(key, ((ver, save), n.clone()));
        }
    }
    best.into_iter().map(|(k, (_, n))| (k, n)).collect()
}

/// A file arriving for a step, from the drop box or an import.
pub struct Incoming<'a> {
    pub orig: &'a str,
    pub bytes: &'a [u8],
    /// Companion exports as (extension, bytes), kept beside the design under the same name.
    pub extras: &'a [(String, Vec<u8>)],
    pub note: Option<&'a str>,
    /// The booklet version it was made with.
    pub booklet: &'a str,
    /// The app version it was made with, when known better than the volunteer's card (a
    /// Fixture Builder run reports its own).
    pub app_version: Option<&'a str>,
}

/// Stores a file, runs the automatic check, and records the upload. Returns its id.
pub async fn store_upload(
    st: &AppState,
    content: &Content,
    v: &Volunteer,
    s: &Step,
    up: Incoming<'_>,
) -> Result<i64, AppError> {
    store_upload_noticed(st, content, v, s, up, true).await
}

async fn store_upload_noticed(
    st: &AppState,
    content: &Content,
    v: &Volunteer,
    s: &Step,
    up: Incoming<'_>,
    notice: bool,
) -> Result<i64, AppError> {
    let (orig, bytes) = (up.orig, up.bytes);
    // The recipe revision it was made from: today's, or the one an older booklet had.
    let rev = crate::changes::rev_at(&content.revisions, &s.recipe, up.booklet);
    // A few checks at a time; the rest wait their turn.
    let _permit = st
        .checks
        .acquire()
        .await
        .map_err(|e| format!("check queue: {e}"))?;
    let ext = ext_of(orig);
    let sha = hex(&Sha256::digest(bytes));
    let dir = st.data_dir.join("uploads").join(safe_handle(&v.handle));
    std::fs::create_dir_all(&dir).map_err(|e| format!("storage: {e}"))?;
    let stored = dir.join(format!(
        "{}-{}-{}-{:032x}.{}",
        db::now(),
        &sha[..8],
        s.file_id(),
        rand::random::<u128>(),
        ext
    ));
    std::fs::write(&stored, bytes).map_err(|e| format!("storage: {e}"))?;
    for (e, x) in up.extras {
        std::fs::write(stored.with_extension(e), x).map_err(|e| format!("storage: {e}"))?;
    }
    // The privacy scan covers the design and every companion export kept beside it. It is bounded in time and
    // memory, and runs off the async threads.
    let scan = {
        let mut files = vec![stored.clone()];
        files.extend(up.extras.iter().map(|(e, _)| stored.with_extension(e)));
        crate::privacy_scan::scan_files_blocking(files, crate::privacy_scan::Limits::INTAKE).await
    };
    if s.is_cam() && !matches!(ext.as_str(), "f3d" | "f3z") {
        let outcome = Outcome {
            verdict: Verdict::Unchecked,
            summary: "Got it. We check CAM exports by hand.".into(),
            notes: vec![],
            measured: None,
            solidworks: None,
            internal: String::new(),
        };
        return record_upload(st, v, s, &up, &stored, &sha, rev, &outcome, notice, scan);
    }
    if s.app.kind == Kind::SolidWorks && !s.is_drawing() && !s.is_assembly() {
        let work = st
            .data_dir
            .join("work")
            .join(format!("sw-{}-{}", db::now(), &sha[..12]));
        let tools = Tools {
            cadmpeg_inventor: st.tools.cadmpeg_inventor.clone(),
            cadmpeg_f3d: st.tools.cadmpeg_f3d.clone(),
            solidcraft_cli: st.tools.solidcraft_cli.clone(),
            timeout_secs: st.tools.timeout_secs,
        };
        let input = stored.clone();
        let decoded = tokio::task::spawn_blocking(move || {
            let result = check::solidworks::decode(&tools, &input, &work);
            let _ = std::fs::remove_dir_all(&work);
            result
        })
        .await
        .map_err(|e| format!("check task: {e}"))?;
        let outcome = solidworks_outcome(content, s, rev, decoded);
        return record_upload(st, v, s, &up, &stored, &sha, rev, &outcome, notice, scan);
    }
    // Drawings and mapped apps are taken as sent and reviewed by hand. In particular,
    // NX parts and assemblies share .prt with Creo parts; do not infer the app from it.
    if s.is_drawing() || s.app.kind.mapped() {
        let outcome = Outcome {
            verdict: Verdict::Unchecked,
            summary: if s.is_drawing() {
                "Got it. We check drawings by hand for now.".into()
            } else if s.is_assembly() && s.app.kind == Kind::SolidWorks {
                "Got it. Our reader has no assembly view yet, so we check assemblies by hand."
                    .into()
            } else {
                format!(
                    "Got it. We check {} files by hand for now.",
                    s.app.kind.label()
                )
            },
            notes: vec![],
            measured: None,
            solidworks: None,
            internal: String::new(),
        };
        return record_upload(st, v, s, &up, &stored, &sha, rev, &outcome, notice, scan);
    }

    let work = st
        .data_dir
        .join("work")
        .join(format!("{}-{}", db::now(), &sha[..12]));
    let tools_inv = st.tools.cadmpeg_inventor.clone();
    let tools_f3d = st.tools.cadmpeg_f3d.clone();
    let cli = st.tools.solidcraft_cli.clone();
    let timeout = st.tools.timeout_secs;
    let stored2 = stored.clone();
    let ext2 = ext.clone();
    let work2 = work.clone();
    let decoded = tokio::task::spawn_blocking(move || {
        let t = Tools {
            cadmpeg_inventor: tools_inv,
            cadmpeg_f3d: tools_f3d,
            solidcraft_cli: cli,
            timeout_secs: timeout,
        };
        let r = check::decode(&t, &stored2, &ext2, &work2);
        let _ = std::fs::remove_dir_all(&work2);
        r
    })
    .await
    .map_err(|e| format!("check task: {e}"))?;

    let outcome = match decoded {
        Ok((m, log)) => {
            let (verdict, summary, notes) = if s.is_assembly() {
                (
                    Verdict::Unchecked,
                    "Got it. We check assemblies by hand for now.".to_string(),
                    vec![],
                )
            } else {
                judge_upload(&*st.conn()?, content, v, s, &m, rev)?
            };
            Outcome {
                verdict,
                summary,
                notes,
                measured: Some(m),
                solidworks: None,
            internal: log,
            }
        }
        // CAM archives may carry data the reader does not support yet. Geometry, when
        // readable, is compared above; setups, tools, and operations are reviewed by hand.
        Err(log) if s.is_cam() => Outcome {
            verdict: Verdict::Unchecked,
            summary: "Got it. We check CAM setups, tools, and operations by hand.".into(),
            notes: vec![],
            measured: None,
            solidworks: None,
            internal: log,
        },
        // Onshape bundles are new to our reader, and O01 is a sketch with no solid: never
        // tell the volunteer it failed.
        Err(log) if s.app.kind == Kind::Onshape => Outcome {
            verdict: Verdict::Unchecked,
            summary: "Got it. We check this one by hand.".into(),
            notes: vec![],
            measured: None,
            solidworks: None,
            internal: log,
        },
        Err(log) if s.is_assembly() => Outcome {
            verdict: Verdict::Unchecked,
            summary: "Got it. We check assemblies by hand for now.".into(),
            notes: vec![],
            measured: None,
            solidworks: None,
            internal: log,
        },
        Err(log) => Outcome {
            verdict: Verdict::Unreadable,
            summary: "Our reader couldn't open this one yet. That's on our side, not yours; we'll look at it. Carry on with the next file.".into(),
            notes: vec![],
            measured: None,
            solidworks: None,
            internal: log,
        },
    };
    record_upload(st, v, s, &up, &stored, &sha, rev, &outcome, notice, scan)
}

/// Saves a stored upload's row and wakes the team when it's a file they're waiting for.
#[allow(clippy::too_many_arguments)]
fn record_upload(
    st: &AppState,
    v: &Volunteer,
    s: &Step,
    up: &Incoming<'_>,
    stored: &std::path::Path,
    sha: &str,
    rev: u32,
    outcome: &Outcome,
    notice: bool,
    scan: crate::privacy_scan::Scan,
) -> Result<i64, AppError> {
    let verdict = serde_json::to_value(outcome.verdict)
        .ok()
        .and_then(|v| v.as_str().map(str::to_string))
        .unwrap_or_else(|| "unchecked".into());
    let outcome_json = serde_json::to_string(outcome).map_err(|e| format!("outcome: {e}"))?;
    let versions = card_versions(v);
    let id = db::insert_upload(
        &*st.conn()?,
        &db::NewUpload {
            volunteer_id: v.id,
            step: &s.key(),
            original_name: &truncate(up.orig, 200),
            stored_path: &rel_path(&st.data_dir, stored),
            sha256: sha,
            size: up.bytes.len() as i64,
            verdict: &verdict,
            outcome: &outcome_json,
            note: up.note,
            booklet: up.booklet,
            app_version: up
                .app_version
                .or_else(|| versions.get(&s.app.key()).map(String::as_str)),
            rev,
        },
    )?;
    // Flag the file before anything can release it: a hit (or a scan that could not finish) is kept, but private.
    db::set_privacy(&*st.conn()?, "uploads", id, scan.hold(), scan.state())?;
    // A file the team is waiting for: wake them (handle, step, and upload number only).
    if notice && crate::intercom::watched(&*st.conn()?).contains(&s.file_id()) {
        crate::intercom::send_wake(st, &crate::intercom::upload_wake_line(v, &s.key(), id));
    }
    Ok(id)
}

/// Judge a measured file: the recipe as the revision it was made from gave it, the recipe's
/// other variants (for "you started from the wrong file"), and the volunteer's own base file
/// (for "did the change save?").
fn judge_upload(
    c: &Connection,
    content: &Content,
    v: &Volunteer,
    s: &Step,
    m: &Measured,
    made: u32,
) -> Result<(Verdict, String, Vec<String>), AppError> {
    judge_upload_with_measurements(c, content, v, s, m, made, &HashMap::new())
}

fn judge_upload_with_measurements(
    c: &Connection,
    content: &Content,
    v: &Volunteer,
    s: &Step,
    m: &Measured,
    made: u32,
    fresh: &HashMap<i64, Measured>,
) -> Result<(Verdict, String, Vec<String>), AppError> {
    let expect = content.expect.get(&s.file_id());
    let base: Option<(String, Measured)> = match expect.and_then(|e| e.differs_from.clone()) {
        Some(letter) => {
            let base_key = format!("{}:{}{}", s.app.key(), s.recipe, letter);
            let p = progress(c, content, v)?;
            p.latest
                .get(&base_key)
                .and_then(|u| {
                    fresh.get(&u.id).cloned().or_else(|| {
                        serde_json::from_str::<Outcome>(&u.outcome)
                            .ok()
                            .and_then(|o| o.measured)
                    })
                })
                .map(|m| (format!("{}{}", s.recipe, letter), m))
        }
        None => None,
    };
    let siblings: Vec<(String, Expect)> = content
        .booklet
        .recipe(&s.recipe)
        .map(|r| {
            std::iter::once('a')
                .chain(r.twins.iter().map(|t| t.letter))
                .filter_map(|l| {
                    let id = format!("{}{}", r.id, l);
                    content.expect.get(&id).map(|e| (id, e.clone()))
                })
                .collect()
        })
        .unwrap_or_default();
    Ok(crate::changes::judge_at(
        &s.file_id(),
        m,
        expect,
        &siblings,
        base.as_ref().map(|(id, m)| (id.as_str(), m)),
        &s.recipe,
        made,
        &content.revisions,
    ))
}

#[derive(Deserialize)]
struct KeepForm {
    upload_id: i64,
    note: String,
}

async fn vol_keep(
    State(st): St,
    Path((token, key)): Path<(String, String)>,
    Form(f): Form<KeepForm>,
) -> R {
    let v = st.volunteer(&token)?;
    let content = st.content();
    let s = step_of(&content, &key)?;
    let note = truncate(f.note.trim(), 1000);
    if note.is_empty() {
        return Err(bad("Please add a short note."));
    }
    let c = st.conn()?;
    db::keep_upload(&c, v.id, f.upload_id, &note)?;
    let _ = db::log_event(
        &c,
        v.id,
        "keep",
        &format!("kept {} as it is: {}", s.key(), truncate(&note, 100)),
    );
    let p = progress(&c, &content, &v)?;
    let to = match p.next_after(s.app, Some(&s.key())) {
        Some(n) => vurl(&v, &format!("/step/{}", n.key())),
        None => vurl(&v, ""),
    };
    Ok(Redirect::to(&to).into_response())
}

async fn vol_skip(State(st): St, Path((token, key)): Path<(String, String)>) -> R {
    let v = st.volunteer(&token)?;
    let content = st.content();
    let s = step_of(&content, &key)?;
    let c = st.conn()?;
    let p = progress(&c, &content, &v)?;
    if !p.latest.contains_key(&s.key()) {
        db::skip(&c, v.id, &s.key())?;
        let _ = db::log_event(&c, v.id, "skip", &format!("skipped {}", s.key()));
    }
    let p = progress(&c, &content, &v)?;
    let to = match p.next_after(s.app, Some(&s.key())) {
        Some(n) => vurl(&v, &format!("/step/{}", n.key())),
        None => vurl(&v, ""),
    };
    Ok(Redirect::to(&to).into_response())
}

pub fn sniff_image(b: &[u8]) -> Option<(&'static str, &'static str)> {
    if b.starts_with(&[0x89, b'P', b'N', b'G']) {
        Some(("image/png", "png"))
    } else if b.starts_with(&[0xFF, 0xD8, 0xFF]) {
        Some(("image/jpeg", "jpg"))
    } else if b.starts_with(b"GIF8") {
        Some(("image/gif", "gif"))
    } else if b.len() > 12 && &b[0..4] == b"RIFF" && &b[8..12] == b"WEBP" {
        Some(("image/webp", "webp"))
    } else {
        None
    }
}

fn mime_for(path: &str) -> &'static str {
    match ext_of(path).as_str() {
        "png" => "image/png",
        "jpg" => "image/jpeg",
        "gif" => "image/gif",
        "webp" => "image/webp",
        _ => "application/octet-stream",
    }
}

async fn vol_ask(State(st): St, Path((token, key)): Path<(String, String)>, mp: Multipart) -> R {
    let v = st.volunteer(&token)?;
    let content = st.content();
    let ctx = ctx_of(&content, &key)?;
    let ctx_key = ctx
        .as_ref()
        .map(|s| s.key())
        .unwrap_or_else(|| "general".into());
    let parts = read_multipart(mp, "screenshot", MAX_SHOT_BYTES).await?;
    let text = parts
        .fields
        .get("text")
        .map(|t| t.trim().to_string())
        .unwrap_or_default();
    if text.is_empty() {
        return Err(bad("Please write your question."));
    }
    let mut shot_path: Option<(String, &'static str, Vec<u8>)> = None;
    if let Some((_, bytes)) = parts.file {
        let (mime, ext) = sniff_image(&bytes)
            .ok_or_else(|| bad("Screenshots must be PNG, JPEG, GIF, or WebP."))?;
        let dir = st.data_dir.join("shots").join(safe_handle(&v.handle));
        std::fs::create_dir_all(&dir).map_err(|e| format!("storage: {e}"))?;
        let sha = hex(&Sha256::digest(&bytes));
        let p = dir.join(format!("{}-{}.{}", db::now(), &sha[..12], ext));
        std::fs::write(&p, &bytes).map_err(|e| format!("storage: {e}"))?;
        shot_path = Some((rel_path(&st.data_dir, &p), mime, bytes));
    }
    let status = if st.ai.is_some() {
        "ai_pending"
    } else {
        "open"
    };
    let (qid, thread, check_text, base_txt) = {
        let c = st.conn()?;
        let qid = db::insert_question(
            &c,
            v.id,
            &ctx_key,
            &text,
            shot_path.as_ref().map(|s| s.0.as_str()),
            status,
        )?;
        let _ = db::log_event(
            &c,
            v.id,
            "question",
            &format!(
                "asked about {ctx_key}{}: {}",
                if shot_path.is_some() {
                    " (with a screenshot)"
                } else {
                    ""
                },
                truncate(&text, 120)
            ),
        );
        let thread: Vec<(String, String)> = db::questions_for(&c, v.id, Some(&ctx_key))?
            .into_iter()
            .filter(|q| q.id != qid)
            .filter_map(|q| q.answer.or(q.ai_answer).map(|a| (q.text, a)))
            .collect();
        let p = progress(&c, &content, &v)?;
        let check_text = p
            .latest
            .get(&ctx_key)
            .and_then(|u| serde_json::from_str::<Outcome>(&u.outcome).ok())
            .map(|o| {
                let mut t = format!("{:?}: {}", o.verdict, o.summary);
                for n in o.notes {
                    t.push_str(&format!("\n- {n}"));
                }
                t
            });
        let base_txt = ctx.as_ref().map(|s| step_text(&p, s));
        (qid, thread, check_text, base_txt)
    };
    if st.ai.is_some() {
        let st2 = st.clone();
        let versions = card_versions(&v);
        let step_txt = match &ctx {
            Some(s) => {
                let mut t = base_txt.unwrap_or_default();
                if let Some(ver) = versions.get(&s.app.key()) {
                    t.push_str(&format!("Their {} version: {ver}\n", s.app.label()));
                }
                t
            }
            None => format!(
                "A general question from the progress page, not about one file. Their apps: {}.\nThe rules: {}\n",
                versions.values().cloned().collect::<Vec<_>>().join(", "),
                strip_tags(RULES)
            ),
        };
        let version = content.booklet.version.clone();
        tokio::spawn(async move {
            let Some(ai) = st2.ai.as_ref() else { return };
            let cx = ai::Context {
                booklet_version: &version,
                step_text: &step_txt,
                check_text: check_text.as_deref(),
                thread: &thread,
                question: &text,
                screenshot: shot_path.as_ref().map(|(_, m, b)| (*m, b.as_slice())),
            };
            let result = ai.answer(&cx).await;
            let Ok(c) = st2.db.lock() else { return };
            let _ = match result {
                Ok((answer, needs)) => db::set_ai_answer(&c, qid, &answer, needs),
                Err(e) => {
                    eprintln!("AI helper failed on question {qid}: {e}");
                    db::escalate(&c, v.id, qid)
                }
            };
        });
    }
    Ok(StatusCode::NO_CONTENT.into_response())
}

async fn vol_person(State(st): St, Path((token, qid)): Path<(String, i64)>) -> R {
    let v = st.volunteer(&token)?;
    let c = st.conn()?;
    let q = db::question(&c, qid)?
        .filter(|q| q.volunteer_id == v.id)
        .ok_or_else(not_found)?;
    db::escalate(&c, v.id, qid)?;
    let _ = q;
    Ok(StatusCode::NO_CONTENT.into_response())
}

/// A stored file's path as recorded: relative to the data folder, so the folder can move.
fn rel_path(data_dir: &std::path::Path, p: &std::path::Path) -> String {
    p.strip_prefix(data_dir)
        .unwrap_or(p)
        .to_string_lossy()
        .into_owned()
}

fn image_response(st: &AppState, path: &str) -> R {
    let bytes = std::fs::read(st.data_dir.join(path)).map_err(|_| not_found())?;
    Ok((
        [
            (header::CONTENT_TYPE, mime_for(path)),
            (header::X_CONTENT_TYPE_OPTIONS, "nosniff"),
            (header::CACHE_CONTROL, "private, max-age=3600"),
            (header::CONTENT_SECURITY_POLICY, "default-src 'none'"),
        ],
        bytes,
    )
        .into_response())
}

async fn vol_shot(State(st): St, Path((token, qid)): Path<(String, i64)>) -> R {
    let v = st.volunteer(&token)?;
    let q = db::question(&*st.conn()?, qid)?
        .filter(|q| q.volunteer_id == v.id)
        .ok_or_else(not_found)?;
    image_response(&st, q.screenshot.as_deref().ok_or_else(not_found)?)
}

// ---------- admin ----------

pub fn aurl(st: &AppState, rest: &str) -> String {
    format!("/admin/{}{}", st.admin_token, rest)
}

/// The admin overview: what's happening right now, in one view. Five numbers, what needs the
/// team, a card per volunteer (status, stage, progress per set, what's next, last action),
/// coverage and the latest events. The page refreshes it in place every 20 seconds.
fn overview_html(
    st: &AppState,
    c: &Connection,
    content: &Content,
    vols: &[Volunteer],
) -> Result<String, AppError> {
    let now = db::now();
    let tests: Vec<String> = db::setting(c, "test_accounts")?
        .unwrap_or_default()
        .split(',')
        .map(str::to_string)
        .collect();
    let open_q = db::open_questions(c)?;
    let watched = crate::intercom::watched(c);
    let mut needs = Vec::new();
    let mut cards: Vec<(i64, String)> = Vec::new();
    let mut test_cards = String::new();
    let (mut online, mut today, mut waiting, mut redos_open) = (0, 0, 0usize, 0usize);
    for v in vols {
        let p = progress(c, content, v)?;
        let is_test = tests.contains(&v.handle);
        let seen = v.last_seen.map(|t| now - t);
        let unread = db::ic_unread(c, v.id, "vol")? as usize;
        let qs = open_q.iter().filter(|q| q.volunteer_id == v.id).count();
        let attn: Vec<&Step> = p
            .steps
            .iter()
            .filter(|s| p.of(s) == Status::Attention)
            .collect();
        if !is_test {
            online += seen.is_some_and(|s| s < 300) as usize;
            today += seen.is_some_and(|s| s < 86_400) as usize;
            waiting += unread + qs;
            redos_open += p.redos.len();
            let who = format!(
                r#"<a href="{}">{}</a>"#,
                aurl(st, &format!("/v/{}", esc(&v.handle))),
                esc(&v.handle)
            );
            if unread > 0 {
                needs.push(format!(
                    r#"<li><span class="ev ev-chat">chat</span> {who}: {unread} unread message{} · <a href="{}">answer</a></li>"#,
                    if unread == 1 { "" } else { "s" },
                    aurl(st, &format!("/intercom/{}", esc(&v.handle)))
                ));
            }
            if qs > 0 {
                needs.push(format!(r#"<li><span class="ev ev-question">question</span> {who}: {qs} waiting for a person (below)</li>"#));
            }
            for s in &attn {
                if p.latest
                    .get(&s.key())
                    .is_some_and(|u| now - u.created < 86_400)
                {
                    needs.push(format!(r#"<li><span class="ev ev-upload">check</span> {who}: {} doesn't match the recipe yet (they can redo or keep it)</li>"#, esc(&s.key())));
                }
            }
            for u in p.latest.values().filter(|u| now - u.created < 86_400) {
                if Step::parse(&u.step).is_some_and(|s| watched.contains(&s.file_id())) {
                    needs.push(format!(r#"<li><span class="ev ev-redo">watched</span> {who} sent {} ({}) · {}</li>"#, esc(&u.step), esc(&u.verdict), ago(u.created)));
                }
            }
        }
        // Where they are.
        let uploads = p.latest.len();
        let all_done = !p.steps.is_empty() && p.done_count() == p.steps.len();
        let stage = match (v.card.is_some(), v.apps.is_empty(), uploads, all_done) {
            (_, _, _, true) => "all done",
            (false, _, _, _) if v.last_seen.is_none() => "invited, link not opened",
            (false, _, _, _) => "opened the link",
            (true, true, _, _) => "picking apps",
            (true, false, 0, _) => "set up, no files yet",
            _ => "making files",
        };
        let (dot, state) = match seen {
            Some(s) if s < 300 => ("on", "online now".to_string()),
            Some(s) if s < 86_400 => ("today", format!("seen {}", ago(now - s))),
            Some(s) => ("away", format!("seen {}", ago(now - s))),
            None => ("never", "not yet".to_string()),
        };
        let mut sets = String::new();
        for app in steps::parse_apps(&v.apps) {
            let all = p.app_wanted(app);
            let done = p.app_done(app);
            let pct = if all.is_empty() {
                0
            } else {
                done * 100 / all.len()
            };
            let next = p
                .next_after(app, None)
                .map(|n| format!(r#" · next <span class="mono">{}</span>"#, esc(&p.fid(n))))
                .unwrap_or_default();
            sets.push_str(&format!(
                r#"<div class="vset"><span class="vapp">{}</span><span class="cbar"><i style="width:{pct}%"></i></span><span class="cnum">{done} of {} done{next}</span></div>"#,
                esc(&app.label()),
                all.len()
            ));
        }
        let last = db::events(c, Some(v.id), 1)?
            .into_iter()
            .next()
            .map(|e| format!(r#"<p class="vlast"><span class="ev ev-{k}">{k}</span> {} <span class="muted">· {}</span></p>"#, esc(&truncate(&e.detail, 110)), ago(e.created), k = esc(&e.kind)))
            .unwrap_or_default();
        let mut badges = String::new();
        if unread > 0 {
            badges.push_str(&format!(r#"<span class="vb chat">{unread} unread</span>"#));
        }
        if qs > 0 {
            badges.push_str(&format!(
                r#"<span class="vb q">{qs} question{}</span>"#,
                if qs == 1 { "" } else { "s" }
            ));
        }
        if !p.redos.is_empty() {
            badges.push_str(&format!(
                r#"<span class="vb redo">{} redo{} open</span>"#,
                p.redos.len(),
                if p.redos.len() == 1 { "" } else { "s" }
            ));
        }
        if !attn.is_empty() {
            badges.push_str(&format!(
                r#"<span class="vb attn">{} to look at</span>"#,
                attn.len()
            ));
        }
        if v.trusted {
            badges.push_str(r#"<span class="vb plain">chat on</span>"#);
        }
        let card = format!(
            r#"<div class="vcard {dot}"><div class="vhead"><span class="dot {dot}"></span><a href="{link}"><b>{h}</b></a><span class="muted vstate">{state}</span></div><p class="vstage">{stage} · {uploads} file{s} sent</p>{sets}<div class="vbadges">{badges}</div>{last}</div>"#,
            link = aurl(st, &format!("/v/{}", esc(&v.handle))),
            h = esc(&v.handle),
            s = if uploads == 1 { "" } else { "s" },
        );
        if is_test {
            test_cards.push_str(&card);
        } else {
            cards.push((seen.unwrap_or(i64::MAX), card));
        }
    }
    cards.sort_by_key(|(s, _)| *s);
    let files_today = db::uploads_since(c, now - 86_400)?;
    let kpi = |n: String, label: &str, hot: bool| {
        format!(
            r#"<div class="kpi{}"><b>{n}</b><span>{label}</span></div>"#,
            if hot { " hot" } else { "" }
        )
    };
    let mut h = String::from(r#"<div id="ov">"#);
    let sugg = redo_suggestions(c, content)?.len();
    if sugg > 0 {
        needs.push(format!(
            r#"<li><span class="ev ev-redo">booklet</span> {sugg} file{} made from an earlier recipe revision {} today's recipe · <a href="{}">review the redos</a></li>"#,
            if sugg == 1 { "" } else { "s" },
            if sugg == 1 { "doesn't meet" } else { "don't meet" },
            aurl(st, "/changes")
        ));
    }
    h.push_str(r#"<div class="kpis">"#);
    h.push_str(&kpi(online.to_string(), "online now", online > 0));
    h.push_str(&kpi(today.to_string(), "active today", false));
    h.push_str(&kpi(files_today.to_string(), "files today", false));
    h.push_str(&kpi(waiting.to_string(), "waiting on you", waiting > 0));
    h.push_str(&kpi(redos_open.to_string(), "redos open", false));
    h.push_str("</div>");
    h.push_str(&format!(
        r#"<div class="panel needs"><h2 style="margin-top:0">Needs you</h2>{}</div>"#,
        if needs.is_empty() {
            r#"<p class="muted">Nothing right now.</p>"#.to_string()
        } else {
            format!("<ul>{}</ul>", needs.join(""))
        }
    ));
    h.push_str(&format!(
        r#"<h2>Volunteers</h2><div class="vcards">{}</div>"#,
        cards.into_iter().map(|(_, c)| c).collect::<String>()
    ));
    if !test_cards.is_empty() {
        h.push_str(&format!(r#"<details class="tests"><summary>Test accounts</summary><div class="vcards">{test_cards}</div></details>"#));
    }
    // The latest events as a compact feed: time, who, what.
    let mut feed = String::from(r#"<ul class="feed">"#);
    for e in db::events(c, None, 18)? {
        let who = vols
            .iter()
            .find(|v| v.id == e.volunteer_id)
            .map(|v| v.handle.as_str())
            .unwrap_or("?");
        feed.push_str(&format!(
            r#"<li><time data-t="{t}" data-short>{a}</time><a href="{l}">{w}</a><span class="ev ev-{k}">{k}</span><span class="fd">{d}</span></li>"#,
            t = e.created,
            a = ago(e.created),
            l = aurl(st, &format!("/v/{}", esc(who))),
            w = esc(who),
            k = esc(&e.kind),
            d = esc(&truncate(&e.detail, 140)),
        ));
    }
    feed.push_str("</ul>");
    h.push_str(&format!(
        r#"<div class="ovcols"><div class="panel"><h2 style="margin-top:0">Latest <a class="muted" style="font-size:.9rem" href="{}">all activity</a></h2>{feed}</div><div>{}</div></div>"#,
        aurl(st, "/activity"),
        coverage_html(c, &content.booklet, &[])
    ));
    h.push_str(&format!(
        r#"<p class="muted ovtime">Updated {} · refreshes every 20 seconds</p></div>"#,
        r#"<time data-t-now></time>"#
    ));
    Ok(h)
}

async fn admin_home(State(st): St, Path(atoken): Path<String>) -> R {
    st.admin(&atoken)?;
    let content = st.content();
    let c = st.conn()?;
    let vols = db::volunteers(&c)?;
    let open = db::open_questions(&c)?;
    let recent = db::recent_uploads(&c, 30)?;
    let recent_q = db::recent_questions(&c, 15)?;
    let mut by_id: HashMap<i64, Volunteer> = HashMap::new();
    let mut body = format!(
        r#"<h1>Portal admin</h1><p class="muted">Booklet {} · AI helper {} · <a href="{ic}">Intercom</a>{ic_unread} · <a href="{act}">Activity</a> · <a href="{chg}">Recipe revisions</a></p>{overview}
<script>(function(){{function times(){{var n=document.querySelector("[data-t-now]");if(n)n.textContent=new Date().toLocaleTimeString([],{{hour:"2-digit",minute:"2-digit",second:"2-digit"}});
document.querySelectorAll("time[data-t]").forEach(function(t){{var d=new Date(1000*t.dataset.t);var today=d.toDateString()===new Date().toDateString();t.textContent=("short" in t.dataset&&today)?d.toLocaleTimeString([],{{hour:"2-digit",minute:"2-digit"}}):d.toLocaleString([],{{month:"short",day:"numeric",hour:"2-digit",minute:"2-digit"}});t.title=d.toString()}})}}times();
setInterval(function(){{if(document.hidden)return;fetch(location.href,{{cache:"no-store"}}).then(function(r){{return r.text()}}).then(function(t){{var d=new DOMParser().parseFromString(t,"text/html").getElementById("ov");if(d){{document.getElementById("ov").innerHTML=d.innerHTML;times()}}}}).catch(function(){{}})}},20000)}})();</script>
<h2>Details</h2>
<form method="post" action="{invite}" class="panel"><label for="h">Invite a volunteer (handle)</label><input type="text" id="h" name="handle" required maxlength="40" pattern="[A-Za-z0-9_\-]+">
<div class="row"><button>Create link</button></div></form>"#,
        esc(&content.booklet.version),
        if st.ai.is_some() {
            "on"
        } else {
            "off (questions go to the queue)"
        },
        ic = aurl(&st, "/intercom"),
        ic_unread = match db::ic_threads(&c)?.iter().map(|t| t.2).sum::<i64>() {
            0 => String::new(),
            n => format!(" <b>({n} unread)</b>"),
        },
        invite = aurl(&st, "/invite"),
        act = aurl(&st, "/activity"),
        chg = aurl(&st, "/changes"),
        overview = overview_html(&st, &c, &content, &vols)?,
    );
    body.push_str(&format!(
        "<p><a href=\"/admin/{}/reports\">Reports</a></p>",
        esc(&st.admin_token)
    ));
    body.push_str(&crate::pairs::admin_html(&st, &c)?);
    for m in st.tools.missing() {
        body.push_str(&format!(
            r#"<p class="note"><b>Decoder missing:</b> <span class="mono">{}</span>. Every upload it handles reads "couldn't open" until it's back.</p>"#,
            esc(&m)
        ));
    }
    body.push_str(r#"<h2>Volunteers</h2><div class="tbl"><table><thead><tr><th>Handle</th><th>Apps</th><th>Public</th><th>Done</th><th>Needs a look</th><th>Redos open</th><th>Unreadable</th><th>Open Qs</th><th>Last seen</th></tr></thead><tbody>"#);
    for v in &vols {
        let p = progress(&c, &content, v)?;
        let attn = p
            .steps
            .iter()
            .filter(|s| p.of(s) == Status::Attention)
            .count();
        let unread = p
            .latest
            .values()
            .filter(|u| u.verdict == "unreadable")
            .count();
        let oq = open.iter().filter(|q| q.volunteer_id == v.id).count();
        body.push_str(&format!(
            r#"<tr><td><a href="{}">{}</a>{}</td><td>{}</td><td>{}</td><td>{} / {}</td><td>{}</td><td>{}</td><td>{}</td><td>{}</td><td>{}</td></tr>"#,
            aurl(&st, &format!("/v/{}", esc(&v.handle))),
            esc(&v.handle),
            if v.card.is_none() { " <span class=\"muted\">(no card yet)</span>" } else { "" },
            esc(&v.apps),
            if card_json(v).get("cc0").and_then(|x| x.as_bool()).unwrap_or(false) { "CC0" } else { "private" },
            p.done_count(),
            p.steps.len(),
            attn,
            p.redos.len(),
            unread,
            oq,
            v.last_seen.map(ago).unwrap_or_else(|| "never".into())
        ));
        by_id.insert(v.id, v.clone());
    }
    body.push_str("</tbody></table></div>");

    body.push_str(&format!("<h2>Waiting for a person ({})</h2>", open.len()));
    if open.is_empty() {
        body.push_str("<p class=\"muted\">Nothing waiting.</p>");
    }
    for q in &open {
        body.push_str(&admin_question(&st, q, by_id.get(&q.volunteer_id)));
    }
    body.push_str("<h2>Recent questions</h2>");
    for q in recent_q.iter().filter(|q| q.status != "open") {
        let h = by_id
            .get(&q.volunteer_id)
            .map(|v| v.handle.as_str())
            .unwrap_or("?");
        body.push_str(&format!(
            r#"<p><b>{}</b> · {} · {} · <span class="muted">{}</span><br>{}</p>"#,
            esc(h),
            esc(&q.step),
            esc(&q.status),
            ago(q.created),
            esc(&truncate(&q.text, 160))
        ));
    }
    body.push_str(r#"<h2>Recent uploads</h2><div class="tbl"><table><thead><tr><th>When</th><th>Who</th><th>File</th><th>Result</th><th>Summary</th></tr></thead><tbody>"#);
    for u in &recent {
        let h = by_id
            .get(&u.volunteer_id)
            .map(|v| v.handle.as_str())
            .unwrap_or("?");
        let o: Option<Outcome> = serde_json::from_str(&u.outcome).ok();
        body.push_str(&format!(
            r#"<tr><td>{}</td><td>{}</td><td><a href="{}">{}</a>{}{}</td><td>{}{}</td><td>{}</td></tr>"#,
            ago(u.created),
            esc(h),
            aurl(&st, &format!("/file/{}", u.id)),
            esc(&u.step),
            upload_consent_label(u),
            export_links(&st, u),
            esc(&u.verdict),
            if u.kept { " (kept)" } else { "" },
            esc(&o.map(|o| {
                let mut t = o.summary;
                for n in o.notes {
                    t.push(' ');
                    t.push_str(&n);
                }
                t
            })
            .unwrap_or_default())
        ));
    }
    body.push_str("</tbody></table></div>");
    Ok(Html(page_with("Admin", "", &body, true)).into_response())
}

fn admin_question(st: &AppState, q: &Question, v: Option<&Volunteer>) -> String {
    let h = v.map(|v| v.handle.as_str()).unwrap_or("?");
    let mut o = format!(
        r#"<div class="panel"><b>{}</b> · {} · <span class="muted">{} · #{}</span><p>{}</p>"#,
        esc(h),
        esc(&q.step),
        ago(q.created),
        q.id,
        esc_lines(&q.text)
    );
    if q.screenshot.is_some() {
        o.push_str(&format!(
            r#"<p><a href="{}" target="_blank" rel="noopener">Screenshot</a></p>"#,
            aurl(st, &format!("/shot/{}", q.id))
        ));
    }
    if let Some(a) = &q.ai_answer {
        o.push_str(&format!(
            r#"<p class="muted"><b>AI said:</b> {}</p>"#,
            esc_lines(a)
        ));
    }
    o.push_str(&format!(
        r#"<form method="post" action="{}"><textarea name="text" required maxlength="{MAX_TEXT}"></textarea><div class="row"><button>Send answer</button></div></form></div>"#,
        aurl(st, &format!("/q/{}/answer", q.id))
    ));
    o
}

#[derive(Deserialize)]
struct InviteForm {
    handle: String,
}

pub fn new_token() -> String {
    use rand::RngCore;
    let mut b = [0u8; 32];
    rand::rngs::OsRng.fill_bytes(&mut b);
    hex(&b)
}

pub fn valid_handle(h: &str) -> bool {
    !h.is_empty()
        && h.len() <= 40
        && h.chars()
            .all(|c| c.is_ascii_alphanumeric() || c == '_' || c == '-')
}

/// The activity log as a table: when (shown in the viewer's time zone), who, what.
fn activity_table(
    st: &AppState,
    events: &[db::Event],
    vols: &[Volunteer],
    with_who: bool,
) -> String {
    if events.is_empty() {
        return r#"<p class="muted">Nothing yet.</p>"#.to_string();
    }
    let mut h = format!(
        r#"<div class="tbl"><table class="activity"><thead><tr><th>When</th>{}<th>What</th><th></th></tr></thead><tbody>"#,
        if with_who { "<th>Who</th>" } else { "" }
    );
    for e in events {
        let who = vols
            .iter()
            .find(|v| v.id == e.volunteer_id)
            .map(|v| v.handle.as_str())
            .unwrap_or("?");
        h.push_str(&format!(
            r#"<tr><td class="when"><time data-t="{t}">{d}</time> <span class="muted">{ago}</span></td>{who}<td><span class="ev ev-{k}">{k}</span></td><td>{detail}</td></tr>"#,
            t = e.created,
            d = date(e.created),
            ago = ago(e.created),
            who = if with_who { format!(r#"<td><a href="{}">{}</a></td>"#, aurl(st, &format!("/activity?v={}", esc(who))), esc(who)) } else { String::new() },
            k = esc(&e.kind),
            detail = esc(&e.detail),
        ));
    }
    h.push_str("</tbody></table></div>");
    // Local time for whoever reads it.
    h.push_str(r#"<script>document.querySelectorAll("time[data-t]").forEach(function(t){var d=new Date(1000*t.dataset.t);t.textContent=d.toLocaleString([], {month:"short",day:"numeric",hour:"2-digit",minute:"2-digit"});t.title=d.toString()});</script>"#);
    h
}

#[derive(Deserialize)]
struct ActivityQuery {
    v: Option<String>,
    n: Option<i64>,
}

async fn admin_activity(
    State(st): St,
    Path(atoken): Path<String>,
    Query(q): Query<ActivityQuery>,
) -> R {
    st.admin(&atoken)?;
    let c = st.conn()?;
    let vols = db::volunteers(&c)?;
    let who =
        q.v.as_deref()
            .and_then(|h| vols.iter().find(|v| v.handle == h));
    let n = q.n.unwrap_or(300).clamp(1, 5000);
    let events = db::events(&c, who.map(|v| v.id), n)?;
    let mut filter = format!(
        r#"<p>Show: <a href="{}">{}</a>"#,
        aurl(&st, "/activity"),
        if who.is_none() {
            "<b>everyone</b>"
        } else {
            "everyone"
        }
    );
    for v in &vols {
        filter.push_str(&format!(
            r#" · <a href="{}">{}</a>"#,
            aurl(&st, &format!("/activity?v={}", esc(&v.handle))),
            if who.is_some_and(|w| w.id == v.id) {
                format!("<b>{}</b>", esc(&v.handle))
            } else {
                esc(&v.handle)
            }
        ));
    }
    filter.push_str("</p>");
    let body = format!(
        r#"<h1>Activity{}</h1><p class="muted">Sign-ins, profile and app changes, build checks, uploads, keeps, skips, questions, chat, replies, redo requests, and notification changes. Newest first; the latest {n}.</p>{filter}{}"#,
        who.map(|v| format!(": {}", esc(&v.handle)))
            .unwrap_or_default(),
        activity_table(&st, &events, &vols, who.is_none())
    );
    Ok(Html(page(
        "Activity",
        &format!(r#"<a href="{}">Admin</a>"#, aurl(&st, "")),
        &body,
    ))
    .into_response())
}

#[derive(Deserialize)]
struct ChangeForm {
    /// "*" asks for every suggestion.
    handle: String,
    #[serde(default)]
    step: String,
    /// The revision that asks for the new file.
    #[serde(default)]
    rev: u32,
}

async fn admin_changes(State(st): St, Path(atoken): Path<String>) -> R {
    st.admin(&atoken)?;
    let content = st.content();
    let c = st.conn()?;
    let sugg = redo_suggestions(&c, &content)?;
    let form = |what: &str, sg: &Suggestion, label: &str, class: &str| {
        format!(
            r#"<form method="post" action="{}" style="display:inline"><input type="hidden" name="handle" value="{}"><input type="hidden" name="step" value="{}"><input type="hidden" name="rev" value="{}"><button class="{class}">{label}</button></form>"#,
            aurl(&st, &format!("/changes/{what}")),
            esc(&sg.handle),
            esc(&sg.key),
            sg.change
        )
    };
    let rows: String = sugg
        .iter()
        .map(|sg| {
            format!(
                r#"<tr><td><a href="{}">{}</a></td><td><code>{}</code></td><td>r{}</td><td>r{}: {}</td><td>{}{}</td><td style="white-space:nowrap">{} {}</td></tr>"#,
                aurl(&st, &format!("/v/{}", esc(&sg.handle))),
                esc(&sg.handle),
                esc(&sg.key),
                sg.made,
                sg.change,
                esc(&sg.what),
                esc(&sg.redo),
                if sg.twins { " <span class=\"muted\">(and its twins)</span>" } else { "" },
                form("ask", sg, "Ask", ""),
                form("dismiss", sg, "Don't ask", "ghost")
            )
        })
        .collect();
    let suggestions = if sugg.is_empty() {
        "<p>None. Every file made from an earlier revision either still meets the recipe, has a redo open, or was turned down.</p>".to_string()
    } else {
        format!(
            r#"<form method="post" action="{}"><input type="hidden" name="handle" value="*"><button>Ask for all {}</button></form>
<table><tr><th>Who</th><th>File</th><th>Made from</th><th>Revision since</th><th>They'd be asked</th><th></th></tr>{rows}</table>"#,
            aurl(&st, "/changes/ask"),
            sugg.len()
        )
    };
    let record: String = content
        .revisions
        .iter()
        .flat_map(|(recipe, revs)| revs.iter().map(move |r| (recipe, r)))
        .map(|(recipe, r)| {
            let files: Vec<String> = r
                .files
                .iter()
                .map(|(id, f)| {
                    let mut t = esc(id);
                    if !f.also.is_empty() {
                        t.push_str(" <span class=\"muted\">(earlier answer kept)</span>");
                    }
                    if f.unchecked_before {
                        t.push_str(" <span class=\"muted\">(earlier files by hand)</span>");
                    }
                    t
                })
                .collect();
            format!(
                r#"<tr><td><b>{}</b> r{}</td><td>{}</td><td>v{}</td><td>{}</td><td>{}</td></tr>"#,
                esc(recipe),
                r.rev,
                r.kind.label(),
                esc(&r.booklet),
                esc(&r.what),
                files.join(", ")
            )
        })
        .collect();
    let body = format!(
        r#"<h1>Recipe revisions</h1>
<p class="muted">Each recipe has its own revision (r2, r3 under its ID in the booklet); the others are r1. Every file keeps the revision it was made from and is judged by the recipe as that revision gave it, so an older file stays a data point, and a change to one recipe never dates the others. A revision is wording only (files made before it are still right), a new file (the recipe now asks for something different), or new twins. A file made before a new-file revision is suggested for a redo only when it doesn't also meet today's recipe.</p>
<h2>Redo suggestions</h2>{suggestions}
<h2>Re-check stored files</h2><p class="muted">Judges every stored file again from its measurements, by the revision it was made from. Runs by itself when the answer key changes; nothing is decoded again.</p>
<form method="post" action="{}"><input type="hidden" name="handle" value="*"><button class="ghost">Re-check now</button></form>
<h2>Every revision</h2><table><tr><th>Recipe</th><th>Kind</th><th>Booklet</th><th>What changed</th><th>Files</th></tr>{record}</table>"#,
        aurl(&st, "/changes/recheck")
    );
    Ok(Html(crate::html::page_with(
        "Recipe revisions",
        &format!(r#"<a href="{}">Admin</a>"#, aurl(&st, "")),
        &body,
        true,
    ))
    .into_response())
}

async fn admin_changes_ask(
    State(st): St,
    Path(atoken): Path<String>,
    Form(f): Form<ChangeForm>,
) -> R {
    st.admin(&atoken)?;
    let content = st.content();
    let c = st.conn()?;
    for sg in redo_suggestions(&c, &content)?.iter().filter(|sg| {
        f.handle == "*" || (sg.handle == f.handle && sg.key == f.step && sg.change == f.rev)
    }) {
        // A twin may already have been asked for with its base file.
        let v = db::volunteer_by_handle(&c, &sg.handle)?.ok_or_else(not_found)?;
        if progress(&c, &content, &v)?.redos.contains_key(&sg.key) {
            continue;
        }
        ask_suggested(&c, &content, sg)?;
    }
    Ok(Redirect::to(&aurl(&st, "/changes")).into_response())
}

async fn admin_changes_dismiss(
    State(st): St,
    Path(atoken): Path<String>,
    Form(f): Form<ChangeForm>,
) -> R {
    st.admin(&atoken)?;
    let c = st.conn()?;
    let v = db::volunteer_by_handle(&c, &f.handle)?.ok_or_else(not_found)?;
    db::dismiss_change(&c, v.id, &f.step, &format!("r{}", f.rev))?;
    Ok(Redirect::to(&aurl(&st, "/changes")).into_response())
}

async fn admin_changes_recheck(State(st): St, Path(atoken): Path<String>) -> R {
    st.admin(&atoken)?;
    let content = st.content();
    let c = st.conn()?;
    recheck(&c, &content, None)?;
    Ok(Redirect::to(&aurl(&st, "/changes")).into_response())
}

async fn admin_invite(State(st): St, Path(atoken): Path<String>, Form(f): Form<InviteForm>) -> R {
    st.admin(&atoken)?;
    let handle = f.handle.trim();
    if !valid_handle(handle) {
        return Err(bad("Handles use letters, digits, -, and _ only."));
    }
    let c = st.conn()?;
    if db::volunteer_by_handle(&c, handle)?.is_none() {
        db::create_volunteer(&c, handle, &new_token())?;
    }
    Ok(Redirect::to(&aurl(&st, &format!("/v/{handle}"))).into_response())
}

async fn admin_vol(State(st): St, Path((atoken, handle)): Path<(String, String)>) -> R {
    st.admin(&atoken)?;
    let content = st.content();
    let c = st.conn()?;
    let v = db::volunteer_by_handle(&c, &handle)?.ok_or_else(not_found)?;
    let p = progress(&c, &content, &v)?;
    let qs = db::questions_for(&c, v.id, None)?;
    let all = db::uploads_for(&c, v.id)?;
    drop(c);
    let base = crate::base_url();
    let mut body = format!(
        r#"<p><a href="{}">← Admin</a></p><h1>{}</h1>
<div class="panel"><b>Their link</b> (send it privately):<br><code>{}/v/{}</code></div>"#,
        aurl(&st, ""),
        esc(&v.handle),
        esc(base.trim_end_matches('/')),
        esc(&v.token)
    );
    if let Some(pl) = &p.plan {
        body.push_str(&format!(
            r#"<p><b>Their plan:</b> all of {}, then {} in each other flow <span class="muted">(fixture-portal plan {} …)</span></p>"#,
            esc(&App::from_key(&pl.main).map(|a| a.label()).unwrap_or_default()),
            esc(&pl.core.join(" ")),
            esc(&v.handle)
        ));
    }
    if !p.focus.is_empty() {
        body.push_str(&format!(
            r#"<p><b>Their own batch, first in their flow:</b> {} <span class="muted">(fixture-portal focus {} …)</span></p>"#,
            esc(&p.focus.join(" ")),
            esc(&v.handle)
        ));
    }
    match &v.card {
        Some(card) => {
            let j: serde_json::Value = serde_json::from_str(card).unwrap_or_default();
            body.push_str("<h2>Card</h2><div class=\"panel\">");
            for k in ["credit", "date", "booklet"] {
                let val = j.get(k).and_then(|x| x.as_str()).unwrap_or("");
                body.push_str(&format!("<p><b>{k}:</b> {}</p>", esc_lines(val)));
            }
            for (app, ver) in card_versions(&v) {
                let tpl = j
                    .pointer(&format!("/templates/{app}"))
                    .and_then(|x| x.as_str())
                    .unwrap_or("?");
                body.push_str(&format!(
                    "<p><b>{}:</b> {} · template: {}</p>",
                    esc(&app),
                    esc(&ver),
                    esc(tpl)
                ));
            }
            let cc0 = j.get("cc0").and_then(|x| x.as_bool()).unwrap_or(false);
            body.push_str(&format!(
                "<p><b>Public collection (CC0):</b> {}</p></div>",
                if cc0 {
                    "yes"
                } else {
                    "no, private testing only"
                }
            ));
        }
        None => body.push_str("<p class=\"note\">No card yet.</p>"),
    }
    {
        let c = st.conn()?;
        body.push_str(&format!(
            r#"<h2>Activity <a class="muted" style="font-size:.9rem" href="{}">all of it</a></h2>{}"#,
            aurl(&st, &format!("/activity?v={}", esc(&v.handle))),
            activity_table(&st, &db::events(&c, Some(v.id), 50)?, std::slice::from_ref(&v), false)
        ));
    }
    let open: Vec<_> = p.open_redos(None).into_iter().filter(|(s, _)| s.app.kind != Kind::Onshape).collect();
    body.push_str(&format!("<h2>Redos asked ({})</h2>", open.len()));
    if open.is_empty() {
        body.push_str(r#"<p class="muted">None open. Ask for one from a file's row below.</p>"#);
    }
    for (s, r) in &open {
        body.push_str(&format!(
            r#"<div class="panel"><b class="mono">{}</b> · as <span class="mono">{}</span> · <span class="muted">asked {}</span><p style="margin:4px 0">{}</p><form method="post" action="{}"><button class="ghost">Withdraw</button></form></div>"#,
            esc(&s.key()),
            esc(&p.name(s)),
            ago(r.created),
            esc(&r.reason),
            aurl(&st, &format!("/v/{}/redo/{}/withdraw", esc(&v.handle), r.id))
        ));
    }
    // The builds each set was made with; more than one is worth knowing about.
    let mut builds = String::new();
    for app in steps::parse_apps(&v.apps) {
        let mut seen: Vec<(String, usize)> = Vec::new();
        for u in p
            .latest
            .values()
            .filter(|u| Step::parse(&u.step).is_some_and(|s| s.app == app))
        {
            let b = u
                .app_version
                .clone()
                .unwrap_or_else(|| "not recorded".into());
            match seen.iter_mut().find(|(x, _)| *x == b) {
                Some((_, n)) => *n += 1,
                None => seen.push((b, 1)),
            }
        }
        if seen.is_empty() {
            continue;
        }
        let list: Vec<String> = seen
            .iter()
            .map(|(b, n)| format!("{} ({n})", esc(b)))
            .collect();
        builds.push_str(&format!(
            r#"<li><b>{}</b>: {}{}</li>"#,
            esc(&app.label()),
            list.join(", "),
            if seen.iter().filter(|(b, _)| b != "not recorded").count() > 1 {
                r#" <span class="note">more than one build</span>"#
            } else {
                ""
            }
        ));
    }
    if !builds.is_empty() {
        body.push_str(&format!("<h2>Builds used</h2><ul>{builds}</ul>"));
    }
    body.push_str(&format!(
        r#"<h2>Files ({} / {} done)</h2><div class="tbl"><table><thead><tr><th>Step</th><th>Status</th><th>Latest</th><th>Measured</th><th>Notes</th></tr></thead><tbody>"#,
        p.done_count(),
        p.steps.len()
    ));
    for s in &p.steps {
        let u = p.latest.get(&s.key());
        let o: Option<Outcome> = u.and_then(|u| serde_json::from_str(&u.outcome).ok());
        let n_versions = all.iter().filter(|x| x.step == s.key()).count();
        let mut extra = u
            .and_then(|u| u.note.as_ref())
            .map(|n| format!("<br><i>Their note:</i> {}", esc(n)))
            .unwrap_or_default();
        if let Some(b) = u.and_then(|u| u.booklet.as_ref()) {
            extra.push_str(&format!(
                "<br><span class=\"muted\">booklet {}</span>",
                esc(b)
            ));
        }
        if u.is_some() && !p.redos.contains_key(&s.key()) {
            extra.push_str(&redo_form(&st, &v, &p, s));
        }
        body.push_str(&format!(
            "<tr><td class=\"mono\">{}</td><td>{:?}</td><td>{}</td><td>{}</td><td>{}{}</td></tr>",
            esc(&s.key()),
            p.of(s),
            u.map(|u| format!(
                r#"<a href="{}">{}</a>{}{}{} · {}"#,
                aurl(&st, &format!("/file/{}", u.id)),
                esc(&u.verdict),
                upload_consent_label(u),
                export_links(&st, u),
                if n_versions > 1 {
                    format!(" (v{n_versions})")
                } else {
                    String::new()
                },
                ago(u.created)
            ))
            .unwrap_or_default(),
            o.as_ref()
                .and_then(|o| o.measured.as_ref())
                .map(|m| format!(
                    "V {} · x {}…{} y {}…{} z {}…{} · {} faces",
                    check::fmt_num(m.volume),
                    check::fmt_num(m.bbox[0][0]),
                    check::fmt_num(m.bbox[1][0]),
                    check::fmt_num(m.bbox[0][1]),
                    check::fmt_num(m.bbox[1][1]),
                    check::fmt_num(m.bbox[0][2]),
                    check::fmt_num(m.bbox[1][2]),
                    m.faces
                ))
                .unwrap_or_default(),
            esc(&o.as_ref().map(|o| o.notes.join(" ")).unwrap_or_default()),
            extra
        ));
        if let Some(o) = &o {
            if !o.internal.is_empty() {
                body.push_str(&format!(
                    "<tr><td></td><td colspan=\"4\"><details><summary>decoder log</summary><pre style=\"white-space:pre-wrap;font-size:.8rem\">{}</pre></details></td></tr>",
                    esc(&o.internal)
                ));
            }
        }
    }
    body.push_str("</tbody></table></div><h2>Questions</h2>");
    for q in qs.iter().rev() {
        body.push_str(&admin_question(&st, q, Some(&v)));
        if let Some(a) = &q.answer {
            body.push_str(&format!(
                "<p class=\"ok\"><b>Answered:</b> {}</p>",
                esc_lines(a)
            ));
        }
    }
    Ok(Html(page(&v.handle, "", &body)).into_response())
}

/// The small "ask for this file again" form on an admin file row.
fn redo_form(st: &AppState, v: &Volunteer, p: &Progress, s: &Step) -> String {
    let twins = twins_of(p, s);
    format!(
        r#"<details><summary>Ask for a redo</summary><form method="post" action="{}"><input type="hidden" name="step" value="{}"><textarea name="reason" required maxlength="1000" placeholder="What to change, in plain words. The volunteer sees this."></textarea>{}<div class="row"><button>Ask for a redo</button></div></form></details>"#,
        aurl(st, &format!("/v/{}/redo", esc(&v.handle))),
        esc(&s.key()),
        if twins.is_empty() {
            String::new()
        } else {
            let ids: Vec<String> = twins.iter().map(|t| t.file_id()).collect();
            format!(
                r#"<label class="check"><input type="checkbox" name="twins" value="yes" checked> <span>Also redo {} from the new {}</span></label>"#,
                esc(&ids.join(", ")),
                esc(&s.file_id())
            )
        }
    )
}

/// The twins of an 'a' file that were uploaded (they need redoing when their base is).
fn twins_of<'a>(p: &'a Progress, s: &Step) -> Vec<&'a Step> {
    if s.variant != 'a' {
        return vec![];
    }
    p.steps
        .iter()
        .filter(|t| {
            t.app == s.app
                && t.recipe == s.recipe
                && t.variant != 'a'
                && p.latest.contains_key(&t.key())
        })
        .collect()
}

/// Ask a volunteer for a file again (and, for an 'a', its uploaded twins). Used by the admin
/// page and the `redo` command. Returns the step keys asked for.
pub fn ask_redo(
    c: &Connection,
    content: &Content,
    v: &Volunteer,
    key: &str,
    reason: &str,
    twins: bool,
) -> Result<Vec<String>, String> {
    let reason = truncate(reason.trim(), 1000);
    if reason.is_empty() {
        return Err("give a reason; the volunteer sees it".into());
    }
    let s = Step::parse(key)
        .filter(|s| steps::is_valid(&content.booklet, s))
        .ok_or_else(|| format!("no file {key}"))?;
    if !steps::parse_apps(&v.apps).contains(&s.app) {
        return Err(format!("{} doesn't do {}", v.handle, s.app.label()));
    }
    let p = progress(c, content, v).map_err(|e| e.1)?;
    let u = p
        .latest
        .get(&s.key())
        .ok_or_else(|| format!("{} hasn't uploaded {} yet", v.handle, s.file_id()))?;
    let mut asked = vec![s.key()];
    db::insert_redo(c, v.id, &s.key(), &reason, Some(u.id))?;
    // The name a twin's redo asks for, one version up from what it is on now.
    let next = |x: &Step| x.file_name(p.version(x) + 1);
    if twins {
        for t in twins_of(&p, &s) {
            let Some(tu) = p.latest.get(&t.key()) else {
                continue;
            };
            let why = format!(
                "{a} is being redone. Once the new {na} is uploaded, open it, make this twin's one change again, and Save As {f}.",
                a = s.file_id(),
                na = s.versioned_id(p.version(&s) + 1),
                f = next(t)
            );
            db::insert_redo(c, v.id, &t.key(), &why, Some(tu.id))?;
            asked.push(t.key());
        }
    }
    Ok(asked)
}

/// A file made before a booklet change that asks for a new one, and that doesn't meet today's
/// recipe either: what we'd ask the volunteer to do.
pub struct Suggestion {
    pub handle: String,
    pub key: String,
    /// The recipe revision it was made from, and the revision since that asks for a new file.
    pub made: u32,
    pub change: u32,
    pub what: String,
    pub redo: String,
    pub twins: bool,
}

/// The recipe revision a stored file was made from.
fn made_rev(content: &Content, s: &Step, u: &Upload) -> u32 {
    u.rev.unwrap_or_else(|| match u.booklet.as_deref() {
        Some(b) => crate::changes::rev_at(&content.revisions, &s.recipe, b),
        None => crate::changes::current(&content.revisions, &s.recipe),
    })
}

/// Redo suggestions from the recipes' revisions. Left out: test accounts, files that also
/// meet today's recipe, files with a redo already open, and suggestions the team turned down.
pub fn redo_suggestions(c: &Connection, content: &Content) -> Result<Vec<Suggestion>, AppError> {
    let tests: Vec<String> = db::setting(c, "test_accounts")?
        .unwrap_or_default()
        .split(',')
        .map(str::to_string)
        .collect();
    let mut out = Vec::new();
    for v in db::volunteers(c)? {
        if tests.contains(&v.handle) {
            continue;
        }
        let p = progress(c, content, &v)?;
        for s in &p.steps {
            let (Some(u), false) = (p.latest.get(&s.key()), p.redos.contains_key(&s.key())) else {
                continue;
            };
            let fid = s.file_id();
            let made = made_rev(content, s, u);
            let Some((ch, fc)) =
                crate::changes::touching(&content.revisions, &s.recipe, &fid, made)
                    .into_iter()
                    .rfind(|(ch, _)| ch.kind == crate::changes::Kind::Remake)
            else {
                continue;
            };
            let meets_today = serde_json::from_str::<Outcome>(&u.outcome)
                .ok()
                .and_then(|o| o.measured)
                .is_some_and(|m| {
                    check::judge(&fid, &m, content.expect.get(&fid), &[], None).0 == Verdict::Match
                });
            if meets_today || db::change_dismissed(c, v.id, &s.key(), &format!("r{}", ch.rev))? {
                continue;
            }
            out.push(Suggestion {
                handle: v.handle.clone(),
                key: s.key(),
                made,
                change: ch.rev,
                what: ch.what.clone(),
                redo: fc.redo.clone().unwrap_or_default(),
                twins: fc.twins,
            });
        }
    }
    Ok(out)
}

fn solidworks_outcome(
    content: &Content,
    s: &Step,
    made: u32,
    decoded: Result<(check::solidworks::Readings, String), String>,
) -> Outcome {
    match decoded {
        Ok((readings, log)) => {
            let (verdict, summary, notes) = check::solidworks::judge(&s.file_id(), &readings,
                content.expect.get(&s.file_id()), made, &content.revisions);
            Outcome { verdict, summary, notes, measured: readings.measured(), solidworks: Some(readings), internal: log }
        }
        Err(log) => Outcome { verdict: Verdict::Unchecked,
            summary: "Got it. Our reader can't tell the volume, bounding box or sheet-metal settings from this file yet.".into(),
            notes: vec![], measured: None, solidworks: None, internal: log },
    }
}

async fn solidworks_uploads(State(st): St) -> R {
    let c = st.conn()?;
    let mut ids = Vec::new();
    for v in db::volunteers(&c)? {
        for u in db::uploads_for(&c, v.id)? {
            if Step::parse(&u.step)
                .is_some_and(|s| s.app.kind == Kind::SolidWorks && !s.is_drawing())
            {
                ids.push(u.id);
            }
        }
    }
    Ok(axum::Json(ids).into_response())
}

/// The pair worker has no access to recipe storage. Recheck one recipe in the portal's sandbox,
/// holding neither the database lock nor a request thread while the decoder runs.
async fn recheck_solidworks(State(st): St, Path(id): Path<i64>) -> R {
    let _permit = st
        .checks
        .acquire()
        .await
        .map_err(|e| format!("check queue: {e}"))?;
    let content = st.content();
    let u = {
        let c = st.conn()?;
        db::upload(&c, id)?.ok_or_else(not_found)?
    };
    let s = Step::parse(&u.step)
        .filter(|s| s.app.kind == Kind::SolidWorks && !s.is_drawing())
        .ok_or_else(not_found)?;
    // A hand verdict stands: re-reading the file must not replace it.
    if hand_checked(&u.outcome) {
        return Ok(StatusCode::NO_CONTENT.into_response());
    }
    let made = made_rev(&content, &s, &u);
    let o = if s.is_assembly() {
        Outcome {
            verdict: Verdict::Unchecked,
            summary: "Got it. Our reader has no assembly view yet, so we check assemblies by hand."
                .into(),
            notes: vec![],
            measured: None,
            solidworks: None,
            internal: String::new(),
        }
    } else {
        let input = st.data_dir.join(&u.stored_path);
        let work = st
            .data_dir
            .join("work")
            .join(format!("sw-recheck-{id}-{}", new_token()));
        let tools = Tools {
            cadmpeg_inventor: st.tools.cadmpeg_inventor.clone(),
            cadmpeg_f3d: st.tools.cadmpeg_f3d.clone(),
            solidcraft_cli: st.tools.solidcraft_cli.clone(),
            timeout_secs: st.tools.timeout_secs,
        };
        let decoded = tokio::task::spawn_blocking(move || {
            let result = check::solidworks::decode(&tools, &input, &work);
            let _ = std::fs::remove_dir_all(&work);
            result
        })
        .await
        .map_err(|e| format!("check task: {e}"))?;
        solidworks_outcome(&content, &s, made, decoded)
    };
    let name = serde_json::to_value(o.verdict)
        .ok()
        .and_then(|v| v.as_str().map(str::to_owned))
        .unwrap_or_default();
    let json = serde_json::to_string(&o).map_err(|e| format!("outcome: {e}"))?;
    db::set_outcome(&*st.conn()?, id, &name, &json)?;
    Ok(StatusCode::NO_CONTENT.into_response())
}

/// The word a person gives `fixture-portal verdict UPLOAD <word> NOTE`.
pub fn hand_verdict_word(word: Option<&str>) -> Result<&'static str, String> {
    match word {
        Some("match") => Ok("match"),
        Some("mismatch") => Ok("mismatch"),
        Some("not_needed") => Ok("not_needed"),
        Some("sample") => Ok("sample"),
        _ => Err("say match, mismatch, not_needed or sample".into()),
    }
}

/// The sentence a hand verdict puts in the upload's outcome.
pub fn hand_verdict_summary(verdict: &str) -> &'static str {
    match verdict {
        "match" => "Checked by hand: it matches the recipe.",
        "sample" => "Checked by hand: a version sample, not a recipe file.",
        "not_needed" => {
            "Checked by hand: not needed in this program (the booklet skips this recipe here)."
        }
        _ => "Checked by hand: it doesn't match the recipe yet.",
    }
}

/// Whether a person recorded this upload's verdict by hand (`fixture-portal verdict`). A hand
/// verdict is the final word: rechecks and re-reads never replace it.
fn hand_checked(outcome: &str) -> bool {
    serde_json::from_str::<serde_json::Value>(outcome)
        .map(|o| o.get("checked_by_hand").is_some_and(|t| !t.is_null()))
        .unwrap_or(false)
}

/// Judge recipe files from cached measurements and queue old Fusion pair failures for the
/// worker's visibility comparison. Hand verdicts are left alone.
pub fn recheck(
    c: &Connection,
    content: &Content,
    only: Option<i64>,
) -> Result<Vec<String>, AppError> {
    let mut changed = remeasure::queue_fusion_pair_rechecks(c, only, None, false)?;
    for v in db::volunteers(c)? {
        if only.is_some_and(|id| id != v.id) {
            continue;
        }
        for u in db::uploads_for(c, v.id)? {
            let Some(s) = Step::parse(&u.step) else {
                continue;
            };
            if (s.app.kind.mapped() && s.app.kind != Kind::SolidWorks)
                || s.is_assembly()
                || hand_checked(&u.outcome)
            {
                continue;
            }
            let Ok(mut o) = serde_json::from_str::<Outcome>(&u.outcome) else {
                continue;
            };
            if let Some(readings) = &o.solidworks {
                let made = made_rev(content, &s, &u);
                let (verdict, summary, notes) = check::solidworks::judge(
                    &s.file_id(),
                    readings,
                    content.expect.get(&s.file_id()),
                    made,
                    &content.revisions,
                );
                (o.verdict, o.summary, o.notes) = (verdict, summary, notes);
                let json = serde_json::to_string(&o).map_err(|e| format!("outcome: {e}"))?;
                if json != u.outcome {
                    let name = serde_json::to_value(o.verdict)
                        .ok()
                        .and_then(|v| v.as_str().map(str::to_owned))
                        .unwrap_or_default();
                    db::set_outcome(c, u.id, &name, &json)?;
                    changed.push(format!("{} {}: {} -> {name}", v.handle, u.step, u.verdict));
                }
                continue;
            }
            let Some(m) = o.measured.clone() else {
                continue;
            };
            let made = made_rev(content, &s, &u);
            let (verdict, summary, notes) = judge_upload(c, content, &v, &s, &m, made)?;
            if verdict == o.verdict && summary == o.summary && notes == o.notes {
                continue;
            }
            let was = u.verdict.clone();
            (o.verdict, o.summary, o.notes) = (verdict, summary, notes);
            let name = serde_json::to_value(o.verdict)
                .ok()
                .and_then(|x| x.as_str().map(str::to_string))
                .unwrap_or_else(|| "unchecked".into());
            let json = serde_json::to_string(&o).map_err(|e| format!("outcome: {e}"))?;
            db::set_outcome(c, u.id, &name, &json)?;
            changed.push(format!(
                "{} {} (r{made}): {was} -> {name}",
                v.handle, u.step
            ));
        }
    }
    Ok(changed)
}

/// Reads stored files again that our reader couldn't open, with today's cadmpeg (after a reader
/// fix), and records the new result: a measured file is judged like a new upload. Files that
/// still don't open keep their result. One line per file whose result changed.
/// A stored file to read again with today's reader: one it couldn't open, or a CAM part that was
/// sent to the by-hand check without a measurement (its geometry was never compared). Mapped apps
/// and drawings are never read.
fn needs_redecode(u: &db::Upload, s: &Step) -> bool {
    if s.app.kind.mapped() || s.is_drawing() || hand_checked(&u.outcome) {
        return false;
    }
    let unmeasured = || {
        serde_json::from_str::<serde_json::Value>(&u.outcome)
            .map(|o| o.get("measured").is_none_or(|m| m.is_null()))
            .unwrap_or(true)
    };
    u.verdict == "unreadable" || (s.is_cam() && u.verdict == "unchecked" && unmeasured())
}

pub fn redecode(st: &AppState, only: Option<i64>) -> Result<Vec<String>, AppError> {
    let content = st.content();
    let c = st.conn()?;
    let mut changed = Vec::new();
    for v in db::volunteers(&c)? {
        if only.is_some_and(|id| id != v.id) {
            continue;
        }
        for u in db::uploads_for(&c, v.id)? {
            let Some(s) = Step::parse(&u.step) else {
                continue;
            };
            if !needs_redecode(&u, &s) {
                continue;
            }
            let stored = st.data_dir.join(&u.stored_path);
            let ext = ext_of(&u.original_name);
            let work = st
                .data_dir
                .join("work")
                .join(format!("redecode-{}-{}", db::now(), u.id));
            let decoded = check::decode(&st.tools, &stored, &ext, &work);
            let _ = std::fs::remove_dir_all(&work);
            let Ok((m, log)) = decoded else {
                continue;
            };
            let made = made_rev(&content, &s, &u);
            let (verdict, summary, notes) = if s.is_assembly() {
                (
                    Verdict::Unchecked,
                    "Got it. We check assemblies by hand for now.".to_string(),
                    vec![],
                )
            } else {
                judge_upload(&c, &content, &v, &s, &m, made)?
            };
            let o = Outcome {
                verdict,
                summary,
                notes,
                measured: Some(m),
                solidworks: None,
                internal: log,
            };
            let name = serde_json::to_value(o.verdict)
                .ok()
                .and_then(|x| x.as_str().map(str::to_string))
                .unwrap_or_else(|| "unchecked".into());
            let json = serde_json::to_string(&o).map_err(|e| format!("outcome: {e}"))?;
            db::set_outcome(&c, u.id, &name, &json)?;
            changed.push(format!(
                "{} {} (upload {}): {} -> {name}",
                v.handle, u.step, u.id, u.verdict
            ));
        }
    }
    Ok(changed)
}

/// When the answer key (expect.json, with the recipes' revisions) or the booklet changed since
/// the last re-check, judge every stored file again. Both copies of the portal may run it; it
/// gives the same result twice.
pub fn recheck_if_key_changed(st: &AppState) -> Result<Option<Vec<String>>, AppError> {
    let content = st.content();
    let key = std::fs::read(&st.expect_path).unwrap_or_default();
    let stamp = format!(
        "{}:{}",
        hex(&Sha256::digest(&key))
            .chars()
            .take(16)
            .collect::<String>(),
        content.booklet.version
    );
    let c = st.conn()?;
    backfill_revs(&c, &content)?;
    if db::setting(&c, "rechecked_key")?.as_deref() == Some(stamp.as_str()) {
        return Ok(None);
    }
    let changed = recheck(&c, &content, None)?;
    db::set_setting(&c, "rechecked_key", &stamp)?;
    Ok(Some(changed))
}

/// Records the recipe revision of files stored before revisions were (from their booklet
/// version and the recipes' history). Safe to run at every start.
pub fn backfill_revs(c: &Connection, content: &Content) -> Result<usize, AppError> {
    let rows = db::uploads_without_rev(c)?;
    for (id, step, booklet) in &rows {
        let Some(s) = Step::parse(step) else {
            continue;
        };
        let rev = match booklet.as_deref() {
            Some(b) => crate::changes::rev_at(&content.revisions, &s.recipe, b),
            None => crate::changes::current(&content.revisions, &s.recipe),
        };
        db::set_rev(c, *id, rev)?;
    }
    Ok(rows.len())
}

/// Every stored file as a data point: where it is, what it was made from, and what it is.
pub fn dataset(
    c: &Connection,
    content: &Content,
    data_dir: &std::path::Path,
    only: Option<i64>,
) -> Result<Vec<serde_json::Value>, AppError> {
    let mut out = Vec::new();
    for v in db::volunteers(c)? {
        if only.is_some_and(|id| id != v.id) {
            continue;
        }
        for u in db::uploads_for(c, v.id)? {
            let o = serde_json::from_str::<Outcome>(&u.outcome).ok();
            let rev = Step::parse(&u.step).map(|s| made_rev(content, &s, &u));
            out.push(serde_json::json!({
                "upload": u.id,
                "consent": u.consent,
                "volunteer": v.handle,
                "step": u.step,
                "path": data_dir.join(&u.stored_path),
                "rev": rev,
                "booklet": u.booklet,
                "app_version": u.app_version,
                "verdict": u.verdict,
                "summary": o.as_ref().map(|o| o.summary.clone()),
                "notes": o.as_ref().map(|o| o.notes.clone()),
                "solidworks": o.as_ref().and_then(|o| o.solidworks.clone()),
                "measured": o.and_then(|o| o.measured),
                "note": u.note,
            }));
        }
    }
    let mut q = c.prepare("SELECT p.id,p.volunteer_id,v.handle,p.consent,f.kind,f.original_name,f.stored_path,f.sha256,f.size,f.created FROM pair_files f JOIN pairs p ON p.id=f.pair_id LEFT JOIN volunteers v ON v.id=p.volunteer_id OR (p.volunteer_id IS NULL AND v.discord_user_id=p.discord_user_id) WHERE f.kind IS NOT NULL AND (?1 IS NULL OR v.id=?1) ORDER BY p.id,f.role,f.seq").map_err(|e| bad(&e.to_string()))?;
    let companions = q.query_map([only], |r| {
        let id: i64 = r.get(0)?;
        let stored: String = r.get(6)?;
        Ok(serde_json::json!({"pair":id,"volunteer":r.get::<_,Option<String>>(2)?,
            "consent":r.get::<_,String>(3)?,"kind":r.get::<_,String>(4)?,
            "original_name":r.get::<_,String>(5)?,"path":data_dir.join("pairs").join(id.to_string()).join(stored),
            "sha256":r.get::<_,String>(7)?,"size":r.get::<_,i64>(8)?,"created":r.get::<_,i64>(9)?}))
    }).map_err(|e| bad(&e.to_string()))?.collect::<Result<Vec<_>,_>>().map_err(|e| bad(&e.to_string()))?;
    out.extend(companions);
    Ok(out)
}

/// Ask for one suggested redo, and log it.
fn ask_suggested(
    c: &Connection,
    content: &Content,
    sg: &Suggestion,
) -> Result<Vec<String>, AppError> {
    let v = db::volunteer_by_handle(c, &sg.handle)?.ok_or_else(not_found)?;
    let asked = ask_redo(c, content, &v, &sg.key, &sg.redo, sg.twins).map_err(|e| bad(&e))?;
    let _ = db::log_event(
        c,
        v.id,
        "redo",
        &format!(
            "team asked for {} again (r{}): {}",
            asked.join(", "),
            sg.change,
            truncate(&sg.redo, 100)
        ),
    );
    Ok(asked)
}

/// A step key from "inventor:A01a", or a bare "A01a" when only one of the volunteer's apps has it.
pub fn resolve_step(content: &Content, v: &Volunteer, file: &str) -> Result<String, String> {
    if file.contains(':') {
        return Ok(file.to_string());
    }
    let hits: Vec<String> = steps::parse_apps(&v.apps)
        .into_iter()
        .map(|a| format!("{}:{file}", a.key()))
        .filter(|k| Step::parse(k).is_some_and(|s| steps::is_valid(&content.booklet, &s)))
        .collect();
    match hits.as_slice() {
        [one] => Ok(one.clone()),
        [] => Err(format!("{} has no file {file}", v.handle)),
        _ => Err(format!(
            "{file} is in more than one of {}'s apps; write it as {}",
            v.handle,
            hits.join(" or ")
        )),
    }
}

#[derive(Deserialize)]
struct RedoForm {
    step: String,
    reason: String,
    twins: Option<String>,
}

async fn admin_redo(
    State(st): St,
    Path((atoken, handle)): Path<(String, String)>,
    Form(f): Form<RedoForm>,
) -> R {
    st.admin(&atoken)?;
    let content = st.content();
    let c = st.conn()?;
    let v = db::volunteer_by_handle(&c, &handle)?.ok_or_else(not_found)?;
    let asked = ask_redo(
        &c,
        &content,
        &v,
        &f.step,
        &f.reason,
        f.twins.as_deref() == Some("yes"),
    )
    .map_err(|e| bad(&e))?;
    let _ = db::log_event(
        &c,
        v.id,
        "redo",
        &format!(
            "team asked for {} again: {}",
            asked.join(", "),
            truncate(&f.reason, 100)
        ),
    );
    Ok(Redirect::to(&aurl(&st, &format!("/v/{handle}"))).into_response())
}

async fn admin_withdraw(
    State(st): St,
    Path((atoken, handle, rid)): Path<(String, String, i64)>,
) -> R {
    st.admin(&atoken)?;
    let c = st.conn()?;
    let v = db::volunteer_by_handle(&c, &handle)?.ok_or_else(not_found)?;
    db::withdraw_redo(&c, v.id, rid)?;
    let _ = db::log_event(&c, v.id, "redo", &format!("team withdrew redo #{rid}"));
    Ok(Redirect::to(&aurl(&st, &format!("/v/{handle}"))).into_response())
}

#[derive(Deserialize)]
struct AnswerForm {
    text: String,
}

async fn admin_answer(
    State(st): St,
    Path((atoken, qid)): Path<(String, i64)>,
    Form(f): Form<AnswerForm>,
) -> R {
    st.admin(&atoken)?;
    let text = truncate(f.text.trim(), MAX_TEXT);
    if text.is_empty() {
        return Err(bad("Empty answer."));
    }
    db::answer(&*st.conn()?, qid, &text)?;
    Ok(Redirect::to(&aurl(&st, "")).into_response())
}

async fn admin_shot(State(st): St, Path((atoken, qid)): Path<(String, i64)>) -> R {
    st.admin(&atoken)?;
    let q = db::question(&*st.conn()?, qid)?.ok_or_else(not_found)?;
    image_response(&st, q.screenshot.as_deref().ok_or_else(not_found)?)
}

/// Companion exports kept beside a recipe upload, those that exist.
fn exports_of(st: &AppState, stored_path: &str) -> Vec<&'static str> {
    let stored = st.data_dir.join(stored_path);
    ["pdf", "dxf", "zip", "tools", "nc", "tap", "txt"]
        .into_iter()
        .filter(|e| ext_of(stored_path) != *e && stored.with_extension(e).is_file())
        .collect()
}

/// The neutral line shown for a file that is held private by the privacy scan. It never says what was found.
pub(crate) fn privacy_note(scan: Option<i64>) -> &'static str {
    if scan == Some(crate::privacy_scan::SCAN_CAPPED) {
        crate::privacy_scan::INCOMPLETE_NOTE
    } else {
        crate::privacy_scan::PATH_NOTE
    }
}

fn upload_consent_label(u: &Upload) -> &'static str {
    if u.consent == "cc0" {
        " · <small>CC0</small>"
    } else {
        ""
    }
}

/// Links to a recipe upload's exports, for the admin tables.
fn export_links(st: &AppState, u: &db::Upload) -> String {
    exports_of(st, &u.stored_path)
        .into_iter()
        .map(|e| {
            format!(
                r#" · <a href="{}">{e}</a>"#,
                aurl(st, &format!("/file/{}/{e}", u.id))
            )
        })
        .collect()
}

async fn admin_file_export(
    State(st): St,
    Path((atoken, uid, ext)): Path<(String, i64, String)>,
) -> R {
    st.admin(&atoken)?;
    let u = db::upload(&*st.conn()?, uid)?.ok_or_else(not_found)?;
    let e = exports_of(&st, &u.stored_path)
        .into_iter()
        .find(|e| *e == ext)
        .ok_or_else(not_found)?;
    let bytes = std::fs::read(st.data_dir.join(&u.stored_path).with_extension(e))
        .map_err(|_| not_found())?;
    let name = format!(
        "{}.{e}",
        Step::parse(&u.step)
            .map(|s| s.file_id())
            .unwrap_or_default()
    );
    let (kind, disp) = if e == "pdf" {
        ("application/pdf", "inline")
    } else {
        ("application/octet-stream", "attachment")
    };
    Ok((
        [
            (header::CONTENT_TYPE, kind.to_string()),
            (
                header::CONTENT_DISPOSITION,
                format!("{disp}; filename=\"{name}\""),
            ),
            (header::X_CONTENT_TYPE_OPTIONS, "nosniff".to_string()),
        ],
        bytes,
    )
        .into_response())
}

async fn admin_file(State(st): St, Path((atoken, uid)): Path<(String, i64)>) -> R {
    st.admin(&atoken)?;
    let u = db::upload(&*st.conn()?, uid)?.ok_or_else(not_found)?;
    let bytes = std::fs::read(st.data_dir.join(&u.stored_path)).map_err(|_| not_found())?;
    let name = format!(
        "{}.{}",
        Step::parse(&u.step)
            .map(|s| s.file_id())
            .unwrap_or_default(),
        ext_of(&u.stored_path)
    );
    Ok((
        [
            (header::CONTENT_TYPE, "application/octet-stream".to_string()),
            (
                header::CONTENT_DISPOSITION,
                format!("attachment; filename=\"{name}\""),
            ),
            (header::X_CONTENT_TYPE_OPTIONS, "nosniff".to_string()),
        ],
        bytes,
    )
        .into_response())
}

#[cfg(test)]
mod tests {
    #[test]
    fn nested_archive_answer_loads_with_booklet_revision() {
        let content = load_content(
            std::path::Path::new("../recipes.html"),
            std::path::Path::new("../expect.json"),
        )
        .expect("booklet and answer key must agree");
        let e = &content.expect["F43a"];
        assert!(e
            .manual
            .as_deref()
            .is_some_and(|text| text.contains("three external links")));
        assert_eq!(content.booklet.recipe("F43").unwrap().rev, 2);
        assert_eq!(e.size, Some([30.0, 20.0, 10.0]));
    }

    use super::*;

    async fn scoreboard_get(st: &Arc<AppState>, path: &str) -> Response {
        use tower::ServiceExt;
        router(st.clone())
            .oneshot(
                axum::http::Request::get(path)
                    .body(axum::body::Body::empty())
                    .unwrap(),
            )
            .await
            .unwrap()
    }

    #[tokio::test]
    async fn scoreboard_serves_only_public_assets_without_auth() {
        let st = pair_state();
        let dir = st.data_dir.join("scoreboard");
        std::fs::create_dir_all(dir.join("assets")).unwrap();
        for (file, content, mime) in [
            (
                "index.html",
                "<html>Fixture history</html>",
                "text/html; charset=utf-8",
            ),
            ("assets/chart.png", "png bytes", "image/png"),
            ("assets/counts.json", "{\"total\":42}", "application/json"),
            (
                "assets/style.css",
                "body { color: green; }",
                "text/css; charset=utf-8",
            ),
        ] {
            std::fs::write(dir.join(file), content).unwrap();
            let mut paths = vec![format!("/scoreboard/{file}")];
            if file == "index.html" {
                paths.extend(["/scoreboard".into(), "/scoreboard/".into()]);
            }
            for path in paths {
                let response = scoreboard_get(&st, &path).await;
                assert_eq!(response.status(), StatusCode::OK, "{path}");
                assert_eq!(response.headers()[header::CONTENT_TYPE], mime);
                assert_eq!(
                    response.headers()[header::CACHE_CONTROL],
                    "public, max-age=300"
                );
                assert!(!response.headers().contains_key(header::SET_COOKIE));
                assert_eq!(
                    axum::body::to_bytes(response.into_body(), 1024)
                        .await
                        .unwrap(),
                    content
                );
            }
        }
        std::fs::create_dir_all(dir.join("why")).unwrap();
        std::fs::create_dir_all(dir.join("empty")).unwrap();
        std::fs::write(dir.join("why/index.html"), "<html>Why</html>").unwrap();
        let response = scoreboard_get(&st, "/scoreboard/why/").await;
        assert_eq!(response.status(), StatusCode::OK);
        assert_eq!(
            response.headers()[header::CONTENT_TYPE],
            "text/html; charset=utf-8"
        );
        assert_eq!(
            axum::body::to_bytes(response.into_body(), 1024)
                .await
                .unwrap(),
            "<html>Why</html>"
        );
        let response = scoreboard_get(&st, "/scoreboard/why").await;
        assert_eq!(response.status(), StatusCode::PERMANENT_REDIRECT);
        assert_eq!(response.headers()[header::LOCATION], "/scoreboard/why/");
        for path in [
            "/scoreboard/nope/",
            "/scoreboard/nope",
            "/scoreboard/empty/",
            "/scoreboard/empty",
            "/scoreboard/assets/",
            "/scoreboard/../",
            "/scoreboard/%2e%2e/",
            "/scoreboard/why/../../",
            "/scoreboard/why//",
            "/scoreboard/..%5c/",
            "/scoreboard/%2f/",
            "/scoreboard/%2fetc/",
        ] {
            assert_eq!(
                scoreboard_get(&st, path).await.status(),
                StatusCode::NOT_FOUND,
                "{path}"
            );
        }
        std::fs::write(dir.join("private.txt"), "not an allowed extension").unwrap();
        std::fs::write(dir.join("script.js"), "not an allowed extension").unwrap();
        std::fs::write(st.data_dir.join("private.html"), "private data").unwrap();
        std::fs::create_dir(dir.join("directory.html")).unwrap();
        for path in [
            "/scoreboard/../private.html",
            "/scoreboard/%2e%2e/private.html",
            "/scoreboard/assets/%2e%2e/%2e%2e/private.html",
            "/scoreboard/%2fetc/passwd.html",
            "/scoreboard/..%5cprivate.html",
            "/scoreboard/private.txt",
            "/scoreboard/script.js",
            "/scoreboard/assets",
            "/scoreboard/directory.html",
            "/scoreboard/missing.json",
            "/private.html",
            "/data/private.html",
        ] {
            assert_eq!(
                scoreboard_get(&st, path).await.status(),
                StatusCode::NOT_FOUND,
                "{path}"
            );
        }
        let request = axum::http::Request::post("/scoreboard/index.html")
            .body(axum::body::Body::from("overwrite"))
            .unwrap();
        use tower::ServiceExt;
        assert_eq!(
            router(st.clone()).oneshot(request).await.unwrap().status(),
            StatusCode::METHOD_NOT_ALLOWED
        );
        assert_eq!(
            std::fs::read_to_string(dir.join("index.html")).unwrap(),
            "<html>Fixture history</html>"
        );
        std::fs::remove_dir_all(&st.data_dir).unwrap();
    }

    #[tokio::test]
    async fn scoreboard_is_404_until_published() {
        let st = pair_state();
        for path in ["/scoreboard", "/scoreboard/", "/scoreboard/index.html"] {
            assert_eq!(
                scoreboard_get(&st, path).await.status(),
                StatusCode::NOT_FOUND
            );
        }
        std::fs::create_dir(st.data_dir.join("scoreboard")).unwrap();
        assert_eq!(
            scoreboard_get(&st, "/scoreboard").await.status(),
            StatusCode::NOT_FOUND
        );
        std::fs::remove_dir_all(&st.data_dir).unwrap();
    }

    #[cfg(unix)]
    #[tokio::test]
    async fn scoreboard_refuses_symlinks_escaping_publication_directory() {
        use std::os::unix::fs::symlink;
        let st = pair_state();
        let dir = st.data_dir.join("scoreboard");
        let private = st.data_dir.join("private");
        std::fs::create_dir(&dir).unwrap();
        std::fs::create_dir(&private).unwrap();
        std::fs::write(private.join("index.html"), "private data").unwrap();
        symlink(private.join("index.html"), dir.join("leak.html")).unwrap();
        symlink(&private, dir.join("leak")).unwrap();
        for path in [
            "/scoreboard/leak.html",
            "/scoreboard/leak/index.html",
            "/scoreboard/leak/",
            "/scoreboard/leak",
        ] {
            assert_eq!(
                scoreboard_get(&st, path).await.status(),
                StatusCode::NOT_FOUND
            );
        }
        std::fs::remove_dir_all(&dir).unwrap();
        symlink(&private, &dir).unwrap();
        assert_eq!(
            scoreboard_get(&st, "/scoreboard").await.status(),
            StatusCode::NOT_FOUND
        );
        std::fs::remove_dir_all(&st.data_dir).unwrap();
    }

    async fn chunk_post(
        st: &Arc<AppState>,
        path: &str,
        id: &str,
        index: usize,
        total: usize,
        size: usize,
        bytes: Vec<u8>,
        sha: Option<&str>,
        cookie: Option<&str>,
    ) -> Response {
        use tower::ServiceExt;
        let digest = hex(&Sha256::digest(&bytes));
        let mut req = axum::http::Request::post(format!("{path}/part"))
            .header(
                header::CONTENT_TYPE,
                "multipart/form-data; boundary=pairs-boundary",
            )
            .header(header::ACCEPT, "application/json")
            .header("x-upload-id", id)
            .header("x-upload-index", index.to_string())
            .header("x-upload-total", total.to_string())
            .header("x-upload-size", size.to_string())
            .header("x-upload-sha256", sha.unwrap_or(&digest));
        if let Some(cookie) = cookie {
            req = req.header(header::COOKIE, cookie);
        }
        router(st.clone())
            .oneshot(req.body(axum::body::Body::from(bytes)).unwrap())
            .await
            .unwrap()
    }

    #[tokio::test]
    async fn chunk_routes_reject_malformed_requests_and_report_storage_errors() {
        use tower::ServiceExt;
        let st = pair_state();
        let path = format!("{}/files", upload_link_path(&st).await);
        for (route, index, expected) in [
            (
                format!("{path}/part"),
                "not-a-number",
                StatusCode::BAD_REQUEST,
            ),
            (
                format!("{path}/part"),
                "18446744073709551616",
                StatusCode::BAD_REQUEST,
            ),
            ("/unknown/part".to_string(), "0", StatusCode::NOT_FOUND),
            ("/unknown".to_string(), "0", StatusCode::NOT_FOUND),
        ] {
            let req = axum::http::Request::post(route)
                .header("x-upload-id", "01234567-89ab-cdef-0123-456789abcdef")
                .header("x-upload-index", index)
                .body(axum::body::Body::empty())
                .unwrap();
            assert_eq!(
                router(st.clone()).oneshot(req).await.unwrap().status(),
                expected
            );
        }
        // A storage failure is a server error, rather than a panic or a bad-input response.
        std::fs::write(st.data_dir.join("chunks"), b"not a directory").unwrap();
        let response = chunk_post(
            &st,
            &path,
            "01234567-89ab-cdef-0123-456789abcdef",
            0,
            1,
            1,
            vec![1],
            None,
            None,
        )
        .await;
        assert_eq!(response.status(), StatusCode::INTERNAL_SERVER_ERROR);
        assert_eq!(response.headers()[header::CACHE_CONTROL], "no-store");
        assert_eq!(response.headers()[header::REFERRER_POLICY], "no-referrer");
        assert_eq!(response.headers()["x-robots-tag"], "noindex");
        assert!(pair_json(response).await["error"].is_string());
        std::fs::remove_dir_all(&st.data_dir).unwrap();
    }

    #[tokio::test]
    async fn chunk_upload_checks_order_sizes_hash_auth_and_replays_normal_intake() {
        let (st, second_instance) = bundle_copies();
        let path = format!("{}/files", upload_link_path(&st).await);
        let id = "01234567-89ab-cdef-0123-456789abcdef";
        let body = pair_body(
            &[("native", "chunk.prt", r#"{"format":"creo","version":"1"}"#)],
            &[("consent", "private"), ("note", "from chunks")],
        )
        .into_bytes();
        let cut = body.len() / 2;
        let first = body[..cut].to_vec();
        let last = body[cut..].to_vec();
        // No unauthenticated staging, including the session-based route.
        for (path, status) in [
            ("/u/unknown/files", StatusCode::GONE),
            ("/v/unknown/files", StatusCode::NOT_FOUND),
            ("/me/files", StatusCode::UNAUTHORIZED),
        ] {
            assert_eq!(
                chunk_post(&st, path, id, 0, 2, body.len(), first.clone(), None, None)
                    .await
                    .status(),
                status
            );
        }
        assert!(!st.data_dir.join("chunks").exists());
        assert_eq!(
            chunk_post(&st, &path, id, 1, 2, body.len(), last.clone(), None, None)
                .await
                .status(),
            StatusCode::BAD_REQUEST
        );
        assert_eq!(
            chunk_post(
                &st,
                &path,
                id,
                0,
                2,
                640 * 1024 * 1024 + 1,
                first.clone(),
                None,
                None
            )
            .await
            .status(),
            StatusCode::BAD_REQUEST
        );
        assert_eq!(
            chunk_post(
                &st,
                &path,
                id,
                0,
                2,
                body.len(),
                first.clone(),
                Some(&"0".repeat(64)),
                None
            )
            .await
            .status(),
            StatusCode::BAD_REQUEST
        );
        // The raw part cap is enforced independently of the declared assembly size.
        assert_eq!(
            chunk_post(
                &st,
                &path,
                id,
                0,
                2,
                128 * 1024 * 1024,
                vec![0; crate::chunks::PART_BYTES + 1],
                None,
                None
            )
            .await
            .status(),
            StatusCode::BAD_REQUEST
        );
        let partial = chunk_post(&st, &path, id, 0, 2, body.len(), first.clone(), None, None).await;
        assert_eq!(partial.status(), StatusCode::OK);
        assert_eq!(pair_json(partial).await["partial"], true);
        // A repeated or skipped index cannot silently append or replace bytes.
        assert_eq!(
            chunk_post(&st, &path, id, 0, 2, body.len(), first, None, None)
                .await
                .status(),
            StatusCode::BAD_REQUEST
        );
        assert_eq!(
            chunk_post(
                &st,
                &path,
                id,
                1,
                2,
                body.len(),
                vec![0; body.len()],
                None,
                None
            )
            .await
            .status(),
            StatusCode::BAD_REQUEST
        );
        let response = chunk_post(
            &second_instance,
            &path,
            id,
            1,
            2,
            body.len(),
            last,
            None,
            None,
        )
        .await;
        assert_eq!(response.status(), StatusCode::OK);
        let received = pair_json(response).await;
        assert_eq!(received["ok"], true);
        let pair_id: i64 = st.conn().unwrap().query_row("SELECT id FROM pairs WHERE native_name='chunk.prt' AND note='from chunks' AND consent='private'", [], |r| r.get(0)).unwrap();
        assert_eq!(
            std::fs::read(st.data_dir.join(format!("pairs/{pair_id}/native.prt"))).unwrap(),
            br#"{"format":"creo","version":"1"}"#
        );
        let single = upload_link_files(
            &st,
            path.strip_suffix("/files").unwrap(),
            &[("native", "chunk.prt", r#"{"format":"creo","version":"1"}"#)],
            &[("consent", "private"), ("note", "from chunks")],
        )
        .await;
        assert_eq!(single.status(), StatusCode::OK);
        assert!(upload_link_html(single).await.contains("chunk.prt"));
        assert_eq!(received["name"], "chunk.prt");
        assert_eq!(
            received["size"],
            br#"{"format":"creo","version":"1"}"#.len()
        );
        assert_eq!(
            st.conn()
                .unwrap()
                .query_row("SELECT COUNT(*) FROM pairs", [], |r| r.get::<_, i64>(0))
                .unwrap(),
            1
        );
        assert!(!std::fs::read_dir(st.data_dir.join("chunks"))
            .unwrap()
            .flatten()
            .any(|e| e
                .path()
                .extension()
                .is_some_and(|ext| ext == "body" || ext == "json")));
        std::fs::remove_dir_all(&st.data_dir).unwrap();
    }

    #[tokio::test]
    async fn chunk_upload_works_with_volunteer_session_and_bundle_intake() {
        let st = pair_state();
        let v = bot_volunteer(&st, "chunk-helper", Some("helper"), "");
        let sid = new_token();
        db::session_create(&st.conn().unwrap(), v.id, &sid).unwrap();
        let cookie = format!("{COOKIE}={sid}");
        let zip = bundle_zip(&[("part.prt", br#"{"format":"creo","version":"2"}"#)]);
        let mut body = b"--pairs-boundary\r\nContent-Disposition: form-data; name=\"bundle\"; filename=\"chunk.zip\"\r\n\r\n".to_vec();
        body.extend(zip);
        body.extend(b"\r\n--pairs-boundary\r\nContent-Disposition: form-data; name=\"consent\"\r\n\r\nprivate\r\n--pairs-boundary--\r\n");
        let cut = body.len() / 2;
        let id = "01234567-89ab-cdef-0123-456789abcdef";
        assert_eq!(
            chunk_post(
                &st,
                "/me/files/bundle",
                id,
                0,
                2,
                body.len(),
                body[..cut].to_vec(),
                None,
                Some(&cookie)
            )
            .await
            .status(),
            StatusCode::OK
        );
        let response = chunk_post(
            &st,
            "/me/files/bundle",
            id,
            1,
            2,
            body.len(),
            body[cut..].to_vec(),
            None,
            Some(&cookie),
        )
        .await;
        assert_eq!(response.status(), StatusCode::OK);
        let result = pair_json(response).await;
        assert_eq!(result["ok"], true);
        let bundle: i64 = st
            .conn()
            .unwrap()
            .query_row(
                "SELECT id FROM bundles WHERE original_name='chunk.zip'",
                [],
                |r| r.get(0),
            )
            .unwrap();
        assert_eq!(bundle_finished(&st, bundle).await.0, "done");
        assert_eq!(
            st.conn()
                .unwrap()
                .query_row(
                    "SELECT COUNT(*) FROM pairs WHERE bundle_id=?1 AND volunteer_id=?2",
                    rusqlite::params![bundle, v.id],
                    |r| r.get::<_, i64>(0)
                )
                .unwrap(),
            1
        );
        std::fs::remove_dir_all(&st.data_dir).unwrap();
    }

    #[tokio::test]
    async fn public_pages_and_bot_links_use_public_base_even_behind_origin_host() {
        use tower::ServiceExt;
        let st = pair_state();
        let v = bot_volunteer(&st, "public-helper", Some("helper"), "");
        let link = pair_json(upload_link_create(&st, "12345678901234567").await).await;
        let url = link["url"].as_str().unwrap();
        assert!(url.starts_with(&format!("{}/u/", crate::base_url())));
        assert!(!link.to_string().contains("tailb5574c"));
        let private_path = &url[url.find("/u/").unwrap()..];
        for path in [
            "/".to_string(),
            format!("/v/{}", v.token),
            format!("/v/{}/files", v.token),
            private_path.to_string(),
        ] {
            let request = axum::http::Request::get(&path)
                .header(header::HOST, "untrusted-origin.invalid")
                .header("x-forwarded-host", "attacker.invalid")
                .body(axum::body::Body::empty())
                .unwrap();
            let r = router(st.clone()).oneshot(request).await.unwrap();
            assert_eq!(r.status(), StatusCode::OK, "{path}");
            let html = String::from_utf8(
                axum::body::to_bytes(r.into_body(), 1_000_000)
                    .await
                    .unwrap()
                    .to_vec(),
            )
            .unwrap();
            assert!(!html.contains("tailb5574c"), "{path}");
            assert!(!html.contains("untrusted-origin.invalid"));
            assert!(!html.contains("attacker.invalid"));
            assert!(
                html.contains("window.portalUpload = async function"),
                "{path}"
            );
            if path == "/" {
                assert!(html.contains("content=\"https://fixtures.dutchmancad.xyz/og.png"));
            }
        }
        std::fs::remove_dir_all(&st.data_dir).unwrap();
    }

    #[tokio::test]
    async fn reports_routes_are_private_and_claim_failures_are_identical() {
        use tower::ServiceExt;
        let st = bot_state(Some("bot-secret"));
        for path in [
            "/api/bot/reports",
            "/api/bot/reports/notices",
            "/api/bot/reports/claim",
        ] {
            let req = axum::http::Request::builder()
                .method(if path.ends_with("claim") {
                    "POST"
                } else {
                    "GET"
                })
                .uri(path)
                .body(axum::body::Body::empty())
                .unwrap();
            assert_eq!(
                router(st.clone()).oneshot(req).await.unwrap().status(),
                StatusCode::NOT_FOUND
            );
        }
        for path in ["/api/bot/reports", "/api/bot/reports/notices"] {
            let req = axum::http::Request::get(path)
                .header(header::AUTHORIZATION, "Bearer bot-secret")
                .body(axum::body::Body::empty())
                .unwrap();
            let r = router(st.clone()).oneshot(req).await.unwrap();
            assert_eq!(r.status(), StatusCode::OK);
            assert_eq!(r.headers()[header::CACHE_CONTROL], "no-store");
        }
        let mut replies = vec![];
        for body in [
            "{}",
            "not json",
            r#"{"report_id":"../../bad","code":"bad","discord_user_id":"invalid"}"#,
        ] {
            let req = axum::http::Request::post("/api/bot/reports/claim")
                .header(header::AUTHORIZATION, "Bearer bot-secret")
                .header(header::CONTENT_TYPE, "application/json")
                .body(axum::body::Body::from(body))
                .unwrap();
            let r = router(st.clone()).oneshot(req).await.unwrap();
            assert_eq!(r.status(), StatusCode::BAD_REQUEST);
            replies.push(axum::body::to_bytes(r.into_body(), 4096).await.unwrap());
        }
        assert!(replies.windows(2).all(|p| p[0] == p[1]));
        for path in ["/api/reports", "/reports", "/admin/invalid/reports"] {
            let req = axum::http::Request::get(path)
                .body(axum::body::Body::empty())
                .unwrap();
            assert_eq!(
                router(st.clone()).oneshot(req).await.unwrap().status(),
                StatusCode::NOT_FOUND
            );
        }
    }

    #[tokio::test]
    async fn report_reader_token_file_auth_rotation_and_scope() {
        use std::os::unix::fs::PermissionsExt;
        let st = pair_state();
        let out = st.data_dir.join("reader-token");
        let mint = vec![
            "reader-token".into(),
            "--out".into(),
            out.to_str().unwrap().into(),
        ];
        crate::reports::command(&st.conn().unwrap(), &st.data_dir, &mint)
            .await
            .unwrap();
        assert_eq!(
            std::fs::metadata(&out).unwrap().permissions().mode() & 0o777,
            0o600
        );
        let token = std::fs::read_to_string(&out).unwrap();
        let stored = db::setting(&st.conn().unwrap(), "report_reader_token_sha256")
            .unwrap()
            .unwrap();
        assert_ne!(stored, token.trim());
        assert_eq!(
            stored,
            format!("{:x}", Sha256::digest(token.trim().as_bytes()))
        );
        assert!(
            crate::reports::command(&st.conn().unwrap(), &st.data_dir, &mint)
                .await
                .is_err()
        );
        for path in ["/api/reports", "/api/reports/abcd"] {
            for supplied in [
                None,
                Some("wrong"),
                Some("bot-secret"),
                Some("check-secret"),
            ] {
                assert_eq!(
                    bot_call(&st, path, supplied, None).await.status(),
                    StatusCode::NOT_FOUND
                );
            }
        }
        assert_eq!(
            bot_call(&st, "/api/reports", Some(token.trim()), None)
                .await
                .status(),
            StatusCode::OK
        );
        assert_eq!(
            bot_call(&st, "/api/bot/reports", Some(token.trim()), None)
                .await
                .status(),
            StatusCode::NOT_FOUND
        );
        std::fs::remove_file(&out).unwrap();
        crate::reports::command(&st.conn().unwrap(), &st.data_dir, &mint)
            .await
            .unwrap();
        assert_eq!(
            bot_call(&st, "/api/reports", Some(token.trim()), None)
                .await
                .status(),
            StatusCode::NOT_FOUND
        );
        std::fs::remove_dir_all(&st.data_dir).unwrap();
    }

    #[tokio::test]
    async fn report_reader_details_prefix_privacy_deleted_and_filters() {
        let st = pair_state();
        let c = st.conn().unwrap();
        db::set_setting(
            &c,
            "report_reader_token_sha256",
            &format!("{:x}", Sha256::digest(b"reader-secret")),
        )
        .unwrap();
        c.execute("INSERT INTO report_groups(id,signature,seq,confirmed) VALUES(1,'diagnostic signature',1,1)", []).unwrap();
        for (id, received, status) in [
            ("abcd000000000000", 10, "new"),
            ("abcd111111111111", 20, "triaged"),
        ] {
            c.execute("INSERT INTO reports(id,received,version,os,source_app,source_format,signature,signature_group,kind,consent,discord_user_id,pulled) VALUES(?1,?2,'1.0','linux','cad app','cad','diagnostic signature',1,'summary','{}','123456789012345678',1)", rusqlite::params![id,received]).unwrap();
            c.execute(
                "UPDATE reports SET status=?2 WHERE id=?1",
                rusqlite::params![id, status],
            )
            .unwrap();
        }
        let before = c.total_changes();
        drop(c);
        let folder = st.data_dir.join("reports/abcd000000000000");
        std::fs::create_dir_all(&folder).unwrap();
        std::fs::write(folder.join("bundle"), b"stored bundle").unwrap();
        let call = |path: &str| {
            let st = st.clone();
            let path = path.to_string();
            async move { bot_call(&st, &path, Some("reader-secret"), None).await }
        };
        assert_eq!(
            call("/api/reports/abcd").await.status(),
            StatusCode::CONFLICT
        );
        assert_eq!(
            call("/api/reports/ffff").await.status(),
            StatusCode::NOT_FOUND
        );
        assert_eq!(
            call("/api/reports/xyz").await.status(),
            StatusCode::BAD_REQUEST
        );
        let response = call("/api/reports/abcd0").await;
        assert_eq!(response.status(), StatusCode::OK);
        assert_eq!(response.headers()[header::CACHE_CONTROL], "no-store");
        let row = pair_json(response).await;
        assert_eq!(row["id"], "abcd000000000000");
        assert_eq!(row["signature_group"], 1);
        assert_eq!(row["group"], 1);
        assert_eq!(row["confirmed"], true);
        assert_eq!(row["signature"], "diagnostic signature");
        assert_eq!(row["bundle_path"], serde_json::json!(folder.join("bundle")));
        assert_eq!(row["group_counts"].as_array().unwrap().len(), 2);
        for key in [
            "email",
            "ip",
            "ip_address",
            "user_agent",
            "contact",
            "discord_user_id",
        ] {
            assert!(row.get(key).is_none(), "{key}");
        }
        let personal = pair_json(call("/api/reports/abcd0?personal=1").await).await;
        assert_eq!(personal["discord_user_id"], "123456789012345678");
        let list = pair_json(call("/api/reports?status=triaged&since=15&limit=1").await).await;
        assert_eq!(list["reports"].as_array().unwrap().len(), 1);
        assert_eq!(list["reports"][0]["id"], "abcd111111111111");
        assert!(list["reports"][0].get("discord_user_id").is_none());
        let personal = pair_json(call("/api/reports?personal=1&limit=1").await).await;
        assert_eq!(
            personal["reports"][0]["discord_user_id"],
            "123456789012345678"
        );
        assert_eq!(st.conn().unwrap().total_changes(), before);
        crate::reports::command(
            &st.conn().unwrap(),
            &st.data_dir,
            &["delete".into(), "abcd000000000000".into()],
        )
        .await
        .unwrap();
        let gone = pair_json(call("/api/reports/abcd0?personal=1").await).await;
        assert_eq!(gone["deleted"], true);
        for key in [
            "signature",
            "bundle_path",
            "discord_user_id",
            "signature_group",
        ] {
            assert!(gone[key].is_null(), "{key}");
        }
        assert_eq!(gone["group_counts"], serde_json::json!([]));
        assert_eq!(
            bot_call(&st, "/api/reports/abcd1", Some("reader-secret"), Some("{}"))
                .await
                .status(),
            StatusCode::METHOD_NOT_ALLOWED
        );
        std::fs::remove_dir_all(&st.data_dir).unwrap();
    }

    #[tokio::test]
    async fn report_reader_rate_limit() {
        let st = pair_state();
        db::set_setting(
            &st.conn().unwrap(),
            "report_reader_token_sha256",
            &format!("{:x}", Sha256::digest(b"reader-secret")),
        )
        .unwrap();
        for _ in 0..120 {
            assert_eq!(
                bot_call(&st, "/api/reports", Some("reader-secret"), None)
                    .await
                    .status(),
                StatusCode::OK
            );
        }
        let limited = bot_call(&st, "/api/reports", Some("reader-secret"), None).await;
        assert_eq!(limited.status(), StatusCode::TOO_MANY_REQUESTS);
        assert_eq!(limited.headers()[header::RETRY_AFTER], "60");
        st.report_reads.lock().unwrap().clear();
        assert_eq!(
            bot_call(&st, "/api/reports", Some("reader-secret"), None)
                .await
                .status(),
            StatusCode::OK
        );
        std::fs::remove_dir_all(&st.data_dir).unwrap();
    }

    #[tokio::test]
    async fn reports_admin_escapes_text_and_serves_only_attachments() {
        use tower::ServiceExt;
        let st = pair_state();
        let id = "0123456789abcdef";
        st.conn()
            .unwrap()
            .execute(
                "INSERT INTO report_groups(signature,seq) VALUES('<script>synthetic</script>',1)",
                [],
            )
            .unwrap();
        st.conn().unwrap().execute("INSERT INTO reports(id,received,version,os,source_format,source_app,signature,consent,bundle_size,bundle_sha256,signature_group,kind,pulled) VALUES(?1,1,'0.2.7','linux','cad','<b>synthetic</b>','<script>synthetic</script>',?2,3,?3,1,'file',1)",rusqlite::params![id,r#"{"choice":"file","text_version":1,"public_test":true}"#,"0".repeat(64)]).unwrap();
        let dir = st.data_dir.join("reports").join(id);
        std::fs::create_dir_all(&dir).unwrap();
        std::fs::write(dir.join("bundle"), b"abc").unwrap();
        let path = format!("/admin/{}/reports/{id}", st.admin_token);
        let req = axum::http::Request::get(&path)
            .body(axum::body::Body::empty())
            .unwrap();
        let r = router(st.clone()).oneshot(req).await.unwrap();
        assert_eq!(r.status(), StatusCode::OK);
        let bytes = axum::body::to_bytes(r.into_body(), 200_000).await.unwrap();
        let text = std::str::from_utf8(&bytes).unwrap();
        assert!(text.contains("&lt;script&gt;synthetic&lt;/script&gt;"));
        assert!(!text.contains("<script>synthetic"));
        assert!(text.contains("Public test permission</dt><dd>Yes"));
        let req = axum::http::Request::get(format!("{path}/bundle"))
            .body(axum::body::Body::empty())
            .unwrap();
        let r = router(st.clone()).oneshot(req).await.unwrap();
        assert_eq!(
            r.headers()[header::CONTENT_TYPE],
            "application/octet-stream"
        );
        assert!(r.headers()[header::CONTENT_DISPOSITION]
            .to_str()
            .unwrap()
            .starts_with("attachment;"));
        assert_eq!(
            axum::body::to_bytes(r.into_body(), 32).await.unwrap(),
            "abc"
        );
        let req = axum::http::Request::post(format!("{path}/ask"))
            .header(header::CONTENT_TYPE, "application/x-www-form-urlencoded")
            .body(axum::body::Body::from("text=Describe+the+shape"))
            .unwrap();
        assert_eq!(
            router(st.clone()).oneshot(req).await.unwrap().status(),
            StatusCode::BAD_REQUEST
        );
        std::fs::remove_dir_all(&st.data_dir).unwrap();
    }

    fn pair_state() -> Arc<AppState> {
        let mut st = bot_state(Some("bot-secret"));
        let state = Arc::get_mut(&mut st).unwrap();
        state.data_dir =
            std::env::temp_dir().join(format!("fx-pairs-{:032x}", rand::random::<u128>()));
        std::fs::create_dir(&state.data_dir).unwrap();
        state.check_token = Some("check-secret".into());
        state.pair_inspector = Some(crate::pairs::fixture_inspect);
        st
    }

    #[tokio::test]
    async fn share_fetch_charges_shared_discord_storage_and_refunds_failure() {
        use crate::pairs::fetches::{run_next, test_network};
        let st = pair_state();
        let listener = tokio::net::TcpListener::bind("127.0.0.1:0").await.unwrap();
        let addr = listener.local_addr().unwrap();
        let app = Router::new().route("/design.cad", get(|| async { "12345" }));
        let server = tokio::spawn(async move {
            axum::serve(listener, app).await.unwrap();
        });
        st.conn().unwrap().execute("INSERT INTO upload_links(token_hash,discord_user_id,username,created,expires,bytes_used) VALUES(?1,'12345678901234567','helper',0,0,?2)",rusqlite::params![vec![7u8;32],MAX_BYTES_PER_VOLUNTEER-4]).unwrap();
        let body = serde_json::json!({"url":format!("http://{addr}/design.cad"),"discord_user_id":"12345678901234567","discord_username":"helper"}).to_string();
        let id =
            pair_json(bot_call(&st, "/api/bot/fetches", Some("bot-secret"), Some(&body)).await)
                .await["id"]
                .as_i64()
                .unwrap();
        assert!(run_next(st.clone(), test_network(1024)).await.unwrap());
        let result = pair_json(
            bot_call(
                &st,
                &format!("/api/bot/fetches/{id}"),
                Some("bot-secret"),
                None,
            )
            .await,
        )
        .await;
        assert_eq!(result["status"], "failed");
        assert!(result["reason"].as_str().unwrap().contains("5 GB"));
        let used: i64 = st.conn().unwrap().query_row("SELECT SUM(bytes_used) FROM discord_storage WHERE discord_user_id='12345678901234567'",[],|r|r.get(0)).unwrap();
        assert_eq!(used, MAX_BYTES_PER_VOLUNTEER - 4);
        assert!(!st.data_dir.join(format!(".fetch-{id}")).exists());
        server.abort();
    }

    #[tokio::test]
    async fn share_fetch_intake_recovery_and_failures() {
        use crate::pairs::fetches::{run_next, test_network, test_timing};
        use std::io::Write;
        let st = pair_state();
        let listener = tokio::net::TcpListener::bind("127.0.0.1:0").await.unwrap();
        let addr = listener.local_addr().unwrap();
        let mut zip = zip::ZipWriter::new(std::io::Cursor::new(Vec::new()));
        zip.start_file("design.newcad", zip::write::SimpleFileOptions::default())
            .unwrap();
        zip.write_all(b"synthetic zipped design").unwrap();
        let zip = zip.finish().unwrap().into_inner();
        let retries = Arc::new(std::sync::atomic::AtomicUsize::new(0));
        let denials = Arc::new(std::sync::atomic::AtomicUsize::new(0));
        let retry_count = retries.clone();
        let denial_count = denials.clone();
        let nameless_zip = zip.clone();
        let app = Router::new()
            .route(
                "/retry.cad",
                get(move || {
                    let count = retry_count.fetch_add(1, std::sync::atomic::Ordering::SeqCst);
                    async move {
                        if count < 2 {
                            (StatusCode::SERVICE_UNAVAILABLE, "internal secret")
                        } else {
                            (StatusCode::OK, "design")
                        }
                    }
                }),
            )
            .route(
                "/denied.cad",
                get(move || {
                    denial_count.fetch_add(1, std::sync::atomic::Ordering::SeqCst);
                    async { (StatusCode::FORBIDDEN, "internal secret") }
                }),
            )
            .route(
                "/slow.cad",
                get(|| async {
                    tokio::time::sleep(std::time::Duration::from_millis(100)).await;
                    "design"
                }),
            )
            .route("/design.newcad", get(|| async { "design bytes" }))
            .route(
                "/bundle.zip",
                get(move || {
                    let zip = zip.clone();
                    async move { zip }
                }),
            )
            .route(
                "/empty-name/",
                get(move || {
                    let data = nameless_zip.clone();
                    async move {
                        (
                            [(header::CONTENT_DISPOSITION, "attachment; filename=\"\"")],
                            data,
                        )
                    }
                }),
            )
            .route("/html", get(|| async { Html("<html>Sign in</html>") }))
            .route("/renamed.cad", get(|| async { "MZprogram" }))
            .route("/script.py", get(|| async { "print('hello')" }))
            .route("/declared.cad", get(|| async { "123456789" }))
            .route(
                "/streamed.cad",
                get(|| async {
                    axum::body::Body::from_stream(futures_util::stream::iter([
                        Ok::<_, std::io::Error>("1234"),
                        Ok("56789"),
                    ]))
                }),
            );
        let server = tokio::spawn(async move {
            axum::serve(listener, app).await.unwrap();
        });
        let request = |path: &str| {
            serde_json::json!({
                "url":format!("http://{addr}{path}"),"discord_user_id":"12345678901234567",
                "discord_username":"helper","consent":"cc0","note":"A bracket","report_id":"f0123456789abcdef"
            })
            .to_string()
        };
        for path in ["/api/bot/fetches", "/api/bot/fetches/1"] {
            for token in [None, Some("wrong")] {
                assert_eq!(
                    bot_call(&st, path, token, None).await.status(),
                    StatusCode::NOT_FOUND
                );
            }
        }
        assert_eq!(
            bot_call(&st, "/api/bot/fetches", Some("wrong"), Some("malformed"))
                .await
                .status(),
            StatusCode::NOT_FOUND
        );
        let body = request("/design.newcad");
        let response = bot_call(&st, "/api/bot/fetches", Some("bot-secret"), Some(&body)).await;
        assert_eq!(response.status(), StatusCode::ACCEPTED);
        let first = pair_json(response).await;
        let response = bot_call(&st, "/api/bot/fetches", Some("bot-secret"), Some(&body)).await;
        assert_eq!(response.status(), StatusCode::OK);
        assert_eq!(pair_json(response).await, first);
        // No POST-spawned task: a fresh worker scan resumes the durable queued row.
        {
            use std::os::fd::AsRawFd;
            let locks = st.data_dir.join("fetch-locks");
            std::fs::create_dir_all(&locks).unwrap();
            let lock = std::fs::File::create(locks.join("1")).unwrap();
            // SAFETY: this test owns the descriptor until the worker scan returns.
            assert_eq!(
                unsafe { libc::flock(lock.as_raw_fd(), libc::LOCK_EX | libc::LOCK_NB) },
                0
            );
            assert!(!run_next(st.clone(), test_network(1024)).await.unwrap());
        }
        assert!(run_next(st.clone(), test_network(1024)).await.unwrap());
        let fetched =
            pair_json(bot_call(&st, "/api/bot/fetches/1", Some("bot-secret"), None).await).await;
        assert_eq!(fetched["status"], "done", "{fetched}");
        let pair_id = fetched["pair_id"].as_i64().unwrap();
        let pair = pair_json(
            bot_call(
                &st,
                &format!("/api/bot/pairs/{pair_id}"),
                Some("bot-secret"),
                None,
            )
            .await,
        )
        .await;
        assert_eq!(pair["discord_user_id"], "12345678901234567");
        assert_eq!(pair["discord_username"], "helper");
        assert_eq!(pair["consent"], "cc0");
        assert_eq!(pair["source"], "discord");
        assert_eq!(pair["note"], "From a shared link: A bracket");
        assert_eq!(pair["report_id"], "f0123456789abcdef");
        let listed =
            pair_json(bot_call(&st, "/api/bot/pairs", Some("bot-secret"), None).await).await;
        assert_eq!(listed["pairs"][0]["id"], pair_id);
        for (path, limit, reason) in [
            ("/html", 1024, "can't be fetched automatically"),
            ("/renamed.cad", 1024, "Programs and scripts"),
            ("/script.py", 1024, "Programs and scripts"),
            ("/declared.cad", 8, "exceeds the download limit"),
            ("/streamed.cad", 8, "exceeds the download limit"),
        ] {
            let response = bot_call(
                &st,
                "/api/bot/fetches",
                Some("bot-secret"),
                Some(&request(path)),
            )
            .await;
            let id = pair_json(response).await["id"].as_i64().unwrap();
            assert!(run_next(st.clone(), test_network(limit)).await.unwrap());
            let result = pair_json(
                bot_call(
                    &st,
                    &format!("/api/bot/fetches/{id}"),
                    Some("bot-secret"),
                    None,
                )
                .await,
            )
            .await;
            assert_eq!(result["status"], "failed");
            assert!(
                result["reason"].as_str().unwrap().contains(reason),
                "{result}"
            );
            assert!(!result["finished_at"].is_null());
        }
        for (path, network, expected) in [
            ("/retry.cad", test_network(4096), "done"),
            ("/denied.cad", test_network(4096), "failed"),
            ("/slow.cad?read=1", test_timing(20, 1000), "failed"),
            ("/slow.cad?whole=1", test_timing(1000, 20), "failed"),
            ("/empty-name/", test_network(4096), "done"),
        ] {
            let response = bot_call(
                &st,
                "/api/bot/fetches",
                Some("bot-secret"),
                Some(&request(path)),
            )
            .await;
            let id = pair_json(response).await["id"].as_i64().unwrap();
            assert!(run_next(st.clone(), network).await.unwrap());
            let result = pair_json(
                bot_call(
                    &st,
                    &format!("/api/bot/fetches/{id}"),
                    Some("bot-secret"),
                    None,
                )
                .await,
            )
            .await;
            assert_eq!(result["status"], expected, "{path}: {result}");
            assert!(!result.to_string().contains("internal secret"));
            if path.contains("whole=1") {
                assert!(result["reason"].as_str().unwrap().contains("too long"));
            }
            if path == "/empty-name/" {
                assert_eq!(result["name"], "shared-file.zip");
                let bundle = result["bundle_id"].as_i64().unwrap();
                assert_eq!(bundle_finished(&st, bundle).await.0, "done");
                let attached: String = st
                    .conn()
                    .unwrap()
                    .query_row(
                        "SELECT report_id FROM pairs WHERE bundle_id=?1",
                        [bundle],
                        |r| r.get(0),
                    )
                    .unwrap();
                assert_eq!(attached, "f0123456789abcdef");
            }
        }
        assert_eq!(retries.load(std::sync::atomic::Ordering::SeqCst), 3);
        assert_eq!(denials.load(std::sync::atomic::Ordering::SeqCst), 1);
        // A lost process's reservation is reset only after its lease expires.
        let response = bot_call(
            &st,
            "/api/bot/fetches",
            Some("bot-secret"),
            Some(&request("/design.newcad?again=1")),
        )
        .await;
        let resumed_id = pair_json(response).await["id"].as_i64().unwrap();
        st.conn()
            .unwrap()
            .execute(
                "UPDATE fetches SET status='fetching',claimed_at=?2 WHERE id=?1",
                rusqlite::params![resumed_id, db::now()],
            )
            .unwrap();
        assert!(!run_next(st.clone(), test_network(1024)).await.unwrap());
        st.conn()
            .unwrap()
            .execute(
                "UPDATE fetches SET claimed_at=?2 WHERE id=?1",
                rusqlite::params![resumed_id, db::now() - 601],
            )
            .unwrap();
        assert!(run_next(st.clone(), test_network(1024)).await.unwrap());
        let resumed = pair_json(
            bot_call(
                &st,
                &format!("/api/bot/fetches/{resumed_id}"),
                Some("bot-secret"),
                None,
            )
            .await,
        )
        .await;
        assert_eq!(resumed["status"], "done");
        assert_eq!(resumed["pair_id"], pair_id);
        let response = bot_call(
            &st,
            "/api/bot/fetches",
            Some("bot-secret"),
            Some(&request("/bundle.zip")),
        )
        .await;
        let id = pair_json(response).await["id"].as_i64().unwrap();
        assert!(run_next(st.clone(), test_network(4096)).await.unwrap());
        let result = pair_json(
            bot_call(
                &st,
                &format!("/api/bot/fetches/{id}"),
                Some("bot-secret"),
                None,
            )
            .await,
        )
        .await;
        assert_eq!(result["status"], "done");
        assert!(result["bundle_id"].is_i64());
        let bundle = result["bundle_id"].as_i64().unwrap();
        assert_eq!(bundle_finished(&st, bundle).await.0, "done");
        let list = pair_json(
            bot_call(
                &st,
                "/api/bot/fetches?after=1&limit=2",
                Some("bot-secret"),
                None,
            )
            .await,
        )
        .await;
        assert_eq!(list["fetches"].as_array().unwrap().len(), 2);
        assert_eq!(list["fetches"][0]["id"], 2);
        server.abort();
    }

    #[tokio::test]
    async fn operator_pairs_skip_the_ten_a_day_cap_and_others_still_stop() {
        let st = pair_state();
        let post = |version: usize, operator: bool| {
            let st = st.clone();
            async move {
                let native = format!(r#"{{"format":"creo","version":"{version}"}}"#);
                let mut fields = vec![("discord_user_id", "12345678901234567")];
                if operator {
                    fields.push(("operator", "1"));
                }
                let body = pair_body(&[("native", "part.prt", &native)], &fields);
                let response = pair_call(
                    &st,
                    "POST",
                    "/api/bot/pairs",
                    Some("bot-secret"),
                    "multipart/form-data; boundary=pairs-boundary",
                    axum::body::Body::from(body),
                )
                .await;
                let status = response.status();
                (status, pair_json(response).await.to_string())
            }
        };
        for version in 1..=10 {
            let (status, body) = post(version, false).await;
            assert_eq!(status, StatusCode::CREATED, "post {version}: {body}");
        }
        assert_eq!(post(11, false).await.0, StatusCode::TOO_MANY_REQUESTS);
        // Filed by the operator on their behalf: not the person uploading, so no cap.
        for version in 12..=16 {
            let (status, body) = post(version, true).await;
            assert_eq!(
                status,
                StatusCode::CREATED,
                "operator post {version}: {body}"
            );
        }
        assert_eq!(post(17, false).await.0, StatusCode::TOO_MANY_REQUESTS);
        std::fs::remove_dir_all(&st.data_dir).unwrap();
    }

    #[tokio::test]
    async fn daily_pair_cap_is_ten_until_a_pair_is_accepted_then_two_hundred() {
        let st = pair_state();
        let discord = |n: u32| format!("{:017}", 10_000_000_000_000_000u64 + n as u64);
        let seed = |who: &str, statuses: &[&str], age: i64| {
            let c = st.conn().unwrap();
            for (i, status) in statuses.iter().enumerate() {
                c.execute("INSERT INTO pairs(discord_user_id,source,program,native_ext,native_sha256,native_size,status,created,updated) VALUES(?1,'discord','Creo','prt',?2,3,?3,?4,?4)",
                    rusqlite::params![who, format!("seed-{who}-{age}-{status}-{i}"), status, crate::db::now() - age]).unwrap();
            }
        };
        let post = |who: String, version: usize| {
            let st = st.clone();
            async move {
                let native = format!(r#"{{"format":"creo","version":"{version}"}}"#);
                let body = pair_body(
                    &[("native", "part.prt", &native)],
                    &[("discord_user_id", who.as_str())],
                );
                let response = pair_call(
                    &st,
                    "POST",
                    "/api/bot/pairs",
                    Some("bot-secret"),
                    "multipart/form-data; boundary=pairs-boundary",
                    axum::body::Body::from(body),
                )
                .await;
                let status = response.status();
                (status, pair_json(response).await)
            }
        };
        // Pending, refused, unknown and waiting pairs never make someone accepted.
        let new = discord(1);
        seed(
            &new,
            &[
                "new", "fail", "unknown", "large", "public", "new", "fail", "unknown", "large",
                "new",
            ],
            3600,
        );
        let (status, body) = post(new.clone(), 1).await;
        assert_eq!(status, StatusCode::TOO_MANY_REQUESTS, "{body}");
        let text = body.to_string();
        assert!(text.contains("limit of 10 pairs"), "{text}");
        // An accepted pair lifts the cap: the 11th and on go through, up to 200.
        let trusted = discord(2);
        seed(&trusted, &["partial"], 5 * 3600);
        seed(&trusted, &["new"; 9], 5 * 3600);
        for version in 2..=191 {
            let (status, body) = post(trusted.clone(), version).await;
            assert_eq!(status, StatusCode::CREATED, "post {version}: {body}");
        }
        let (status, body) = post(trusted.clone(), 192).await;
        assert_eq!(status, StatusCode::TOO_MANY_REQUESTS, "{body}");
        let message = body["error"]
            .as_str()
            .or(body["message"].as_str())
            .unwrap_or_default()
            .to_string();
        assert!(
            message.starts_with("Thank you, that's a lot of fixtures today!"),
            "{message}"
        );
        assert!(message.contains("limit of 200 pairs"), "{message}");
        assert!(message.contains(" UTC (in about 19 hours)"), "{message}");
        std::fs::remove_dir_all(&st.data_dir).unwrap();
    }

    #[tokio::test]
    async fn pairs_accept_complete_bodies_and_split_initial_boundaries() {
        let st = pair_state();
        for (version, cut) in [(1, None), (2, Some(1)), (3, Some(10))] {
            let native = format!(r#"{{"format":"creo","version":"{version}"}}"#);
            let body = pair_body(
                &[("native", "part.prt", &native)],
                &[("discord_user_id", "12345678901234567")],
            );
            let chunks = match cut {
                None => vec![Ok::<_, std::io::Error>(body.into_bytes())],
                Some(cut) => vec![
                    Ok(body.as_bytes()[..cut].to_vec()),
                    Ok(body.as_bytes()[cut..].to_vec()),
                ],
            };
            let response = pair_call(
                &st,
                "POST",
                "/api/bot/pairs",
                Some("bot-secret"),
                "multipart/form-data; boundary=pairs-boundary",
                axum::body::Body::from_stream(futures_util::stream::iter(chunks)),
            )
            .await;
            let status = response.status();
            let body = pair_json(response).await;
            assert_eq!(status, StatusCode::CREATED, "cut={cut:?}: {body}");
        }
        std::fs::remove_dir_all(&st.data_dir).unwrap();
    }

    async fn upload_link_create(st: &Arc<AppState>, user: &str) -> Response {
        bot_call(
            st,
            "/api/bot/upload-links",
            Some("bot-secret"),
            Some(&format!(
                r#"{{"discord_user_id":"{user}","username":"link-user"}}"#
            )),
        )
        .await
    }
    async fn upload_link_replace(st: &Arc<AppState>, user: &str) -> Response {
        bot_call(
            st,
            "/api/bot/upload-links",
            Some("bot-secret"),
            Some(&format!(
                r#"{{"discord_user_id":"{user}","username":"link-user","new":true}}"#
            )),
        )
        .await
    }
    async fn upload_link_path(st: &Arc<AppState>) -> String {
        let r = upload_link_create(st, "12345678901234567").await;
        assert_eq!(r.status(), StatusCode::CREATED);
        let v = pair_json(r).await;
        let url = v["url"].as_str().unwrap();
        url[url.find("/u/").unwrap()..].to_string()
    }
    async fn upload_link_files(
        st: &Arc<AppState>,
        path: &str,
        files: &[(&str, &str, &str)],
        fields: &[(&str, &str)],
    ) -> Response {
        pair_call(
            st,
            "POST",
            &format!("{path}/files"),
            None,
            "multipart/form-data; boundary=pairs-boundary",
            axum::body::Body::from(pair_body(files, fields)),
        )
        .await
    }
    async fn upload_link_html(r: Response) -> String {
        assert_eq!(r.headers()[header::CACHE_CONTROL], "no-store");
        assert_eq!(r.headers()[header::REFERRER_POLICY], "no-referrer");
        assert_eq!(r.headers()["x-robots-tag"], "noindex");
        assert!(!r.headers().contains_key(header::SET_COOKIE));
        String::from_utf8(
            axum::body::to_bytes(r.into_body(), 1_000_000)
                .await
                .unwrap()
                .to_vec(),
        )
        .unwrap()
    }
    fn upload_links_no_volunteer(st: &AppState) {
        let c = st.conn().unwrap();
        assert!(db::volunteers(&c).unwrap().is_empty());
        assert_eq!(
            c.query_row("SELECT COUNT(*) FROM sessions", [], |r| r.get::<_, i64>(0))
                .unwrap(),
            0
        );
    }
    #[tokio::test]
    async fn volunteer_offer_request_is_idempotent_and_bot_feed_is_private() {
        use tower::ServiceExt;
        let st = pair_state();
        let path = upload_link_path(&st).await;
        let post = |path: &str, accept: &str| {
            router(st.clone()).oneshot(
                axum::http::Request::builder()
                    .method("POST")
                    .uri(path)
                    .header(header::ACCEPT, accept)
                    .body(axum::body::Body::empty())
                    .unwrap(),
            )
        };
        let html = upload_link_html(bot_call(&st, &path, None, None).await).await;
        assert!(html.contains("Want to help more?"));
        assert!(html.contains("See what it involves"));
        assert!(html.contains(&format!("action=\"{path}/volunteer\"")));
        let response = post(&format!("{path}/volunteer"), "application/json")
            .await
            .unwrap();
        assert_eq!(response.status(), StatusCode::OK);
        let first = pair_json(response).await;
        assert_eq!(first["ok"], true);
        assert_eq!(first["already_volunteer"], false);
        assert!(first["message"]
            .as_str()
            .unwrap()
            .contains("Check your Discord DMs"));
        let response = post(&format!("{path}/volunteer"), "text/html")
            .await
            .unwrap();
        let html = upload_link_html(response).await;
        assert!(html.contains("Thanks! Check your Discord DMs"));
        assert!(!html.contains("id=\"volunteer-request\""));
        let response = upload_link_replace(&st, "12345678901234567").await;
        let replacement = pair_json(response).await;
        let url = replacement["url"].as_str().unwrap();
        let path = &url[url.find("/u/").unwrap()..];
        let response = post(&format!("{path}/volunteer"), "application/json")
            .await
            .unwrap();
        assert_eq!(pair_json(response).await, first);
        assert_eq!(
            st.conn()
                .unwrap()
                .query_row("SELECT COUNT(*) FROM volunteer_requests", [], |r| r
                    .get::<_, i64>(0))
                .unwrap(),
            1
        );
        for token in [None, Some("wrong")] {
            assert_eq!(
                bot_call(&st, "/api/bot/volunteer-requests", token, None)
                    .await
                    .status(),
                StatusCode::NOT_FOUND
            );
        }
        let feed = pair_json(
            bot_call(
                &st,
                "/api/bot/volunteer-requests?after=0",
                Some("bot-secret"),
                None,
            )
            .await,
        )
        .await;
        assert_eq!(feed["requests"].as_array().unwrap().len(), 1);
        assert_eq!(feed["requests"][0]["discord_user_id"], "12345678901234567");
        assert_eq!(feed["requests"][0]["username"], "link-user");
        assert_eq!(feed["next"], 1);
        let empty = pair_json(
            bot_call(
                &st,
                "/api/bot/volunteer-requests?after=1",
                Some("bot-secret"),
                None,
            )
            .await,
        )
        .await;
        assert_eq!(empty, serde_json::json!({"requests":[],"next":1}));
        assert_eq!(
            bot_call(
                &st,
                "/api/bot/volunteer-requests?after=-1",
                Some("bot-secret"),
                None
            )
            .await
            .status(),
            StatusCode::BAD_REQUEST
        );
        let response = post("/u/unknown/volunteer", "application/json")
            .await
            .unwrap();
        assert_eq!(response.status(), StatusCode::GONE);
        assert!(pair_json(response).await["error"].is_string());
        let v = bot_volunteer(&st, "existing-volunteer", Some("existing.user"), "");
        st.conn()
            .unwrap()
            .execute(
                "UPDATE volunteers SET discord_user_id='22345678901234567' WHERE id=?1",
                [v.id],
            )
            .unwrap();
        let existing = pair_json(upload_link_create(&st, "22345678901234567").await).await;
        let url = existing["url"].as_str().unwrap();
        let path = &url[url.find("/u/").unwrap()..];
        let html = upload_link_html(bot_call(&st, path, None, None).await).await;
        assert!(html.contains("already a fixture volunteer"));
        assert!(!html.contains("id=\"volunteer-request\""));
        let response = post(&format!("{path}/volunteer"), "application/json")
            .await
            .unwrap();
        let result = pair_json(response).await;
        assert_eq!(result["already_volunteer"], true);
        assert!(result["message"]
            .as_str()
            .unwrap()
            .contains("already a fixture volunteer"));
        assert_eq!(
            st.conn()
                .unwrap()
                .query_row("SELECT COUNT(*) FROM volunteer_requests", [], |r| r
                    .get::<_, i64>(0))
                .unwrap(),
            1
        );
        std::fs::remove_dir_all(&st.data_dir).unwrap();
    }

    #[tokio::test]
    async fn bot_pair_identity_is_stored_updated_and_escaped_for_owner() {
        let st = owner_state();
        let files = [("native", "one.prt", r#"{"format":"creo"}"#)];
        let fields = [
            ("discord_user_id", "12345678901234567"),
            ("discord_username", "draft.user"),
            ("discord_display_name", "Alex <CAD>"),
        ];
        let response = pair_upload(&st, &files, &fields).await;
        assert_eq!(response.status(), StatusCode::CREATED);
        let pair = pair_json(response).await;
        assert_eq!(pair["discord_username"], "draft.user");
        assert_eq!(pair["discord_display_name"], "Alex <CAD>");
        let html =
            owner_text(owner_call(&st, "/owner/pairs/1", Some("raykholo@github")).await).await;
        assert!(html.contains("Alex &lt;CAD&gt; <small>@draft.user</small>"));
        assert!(!html.contains("12345678901234567"));
        let duplicate = pair_upload(
            &st,
            &files,
            &[
                ("discord_user_id", "12345678901234567"),
                ("discord_username", "new.user"),
            ],
        )
        .await;
        assert_eq!(pair_json(duplicate).await["discord_username"], "new.user");
        let response = pair_call(
            &st,
            "POST",
            "/api/bot/pairs/1/step",
            Some("bot-secret"),
            "multipart/form-data; boundary=pairs-boundary",
            axum::body::Body::from(pair_body(
                &[("step", "one.step", r#"{"format":"step"}"#)],
                &[
                    ("discord_user_id", "12345678901234567"),
                    ("discord_username", "step.user"),
                ],
            )),
        )
        .await;
        assert_eq!(response.status(), StatusCode::OK);
        assert_eq!(pair_json(response).await["discord_username"], "step.user");
        let invalid = pair_upload(
            &st,
            &files,
            &[
                ("discord_user_id", "12345678901234567"),
                ("discord_username", "bad\nname"),
            ],
        )
        .await;
        assert_eq!(invalid.status(), StatusCode::BAD_REQUEST);
        std::fs::remove_dir_all(&st.data_dir).unwrap();
    }

    async fn put_result(st: &Arc<AppState>, id: i64, token: Option<&str>, body: &str) -> Response {
        pair_call(
            st,
            "PUT",
            &format!("/api/bot/pairs/{id}/uploader-result"),
            token,
            "application/json",
            axum::body::Body::from(body.to_string()),
        )
        .await
    }

    #[tokio::test]
    async fn uploader_result_endpoint_auth_validation_and_idempotency() {
        let st = owner_state();
        owner_seed(&st, 1, "new", "Fusion", "private");
        let good = r#"{"kind":"problem","text":"holes missing","dutchman_version":"0.4.0-rc.4","answered_at":1700000000}"#;
        for token in [None, Some("wrong"), Some("")] {
            assert_eq!(
                put_result(&st, 1, token, good).await.status(),
                StatusCode::NOT_FOUND
            );
        }
        let stored = |st: &Arc<AppState>| {
            st.conn()
                .unwrap()
                .query_row(
                    "SELECT kind,text,dutchman_version,answered_at FROM pair_uploader_results WHERE pair_id=1",
                    [],
                    |r| Ok((r.get::<_, String>(0)?, r.get::<_, String>(1)?, r.get::<_, Option<String>>(2)?, r.get::<_, i64>(3)?)),
                )
                .ok()
        };
        assert_eq!(stored(&st), None);
        assert_eq!(
            put_result(&st, 2, Some("bot-secret"), good).await.status(),
            StatusCode::NOT_FOUND
        );
        for body in [
            "nope",
            r#"{"kind":"fine"}"#,
            r#"{"kind":"problem"}"#,
            r#"{"kind":"problem","text":7}"#,
            r#"{"kind":"worked","dutchman_version":"0.4"}"#,
            r#"{"kind":"worked","answered_at":"soon"}"#,
        ] {
            let r = put_result(&st, 1, Some("bot-secret"), body).await;
            assert_eq!(r.status(), StatusCode::BAD_REQUEST, "{body}");
            assert!(pair_json(r).await["error"].is_string());
        }
        let long = format!(r#"{{"kind":"problem","text":"{}"}}"#, "x".repeat(1001));
        assert_eq!(
            put_result(&st, 1, Some("bot-secret"), &long).await.status(),
            StatusCode::BAD_REQUEST
        );
        let huge = format!(r#"{{"kind":"problem","text":"{}"}}"#, "x".repeat(20_000));
        assert_eq!(
            put_result(&st, 1, Some("bot-secret"), &huge).await.status(),
            StatusCode::PAYLOAD_TOO_LARGE
        );
        assert_eq!(stored(&st), None);
        // The same answer twice is one row, and the second reply says nothing changed hands.
        let first = put_result(&st, 1, Some("bot-secret"), good).await;
        assert_eq!(first.status(), StatusCode::OK);
        assert_eq!(first.headers()[header::CACHE_CONTROL], "no-store");
        let again = put_result(&st, 1, Some("bot-secret"), good).await;
        assert_eq!(again.status(), StatusCode::OK);
        let want = (
            "problem".to_string(),
            "holes missing".to_string(),
            Some("0.4.0-rc.4".to_string()),
            1_700_000_000,
        );
        assert_eq!(stored(&st), Some(want));
        // The latest answer wins; a late retry of an older one does not undo it.
        let newer = r#"{"kind":"worked","answered_at":1700000100}"#;
        assert_eq!(
            put_result(&st, 1, Some("bot-secret"), newer).await.status(),
            StatusCode::OK
        );
        assert_eq!(
            pair_json(put_result(&st, 1, Some("bot-secret"), good).await).await["stored"],
            false
        );
        assert_eq!(
            stored(&st),
            Some(("worked".into(), String::new(), None, 1_700_000_100))
        );
        assert_eq!(
            st.conn()
                .unwrap()
                .query_row("SELECT COUNT(*) FROM pair_uploader_results", [], |r| r
                    .get::<_, i64>(0))
                .unwrap(),
            1
        );
        // It is the uploader's own words: the bot's card row never carries them.
        assert_eq!(
            put_result(
                &st,
                1,
                Some("bot-secret"),
                good.replace("1700000000", "1700000200").as_str()
            )
            .await
            .status(),
            StatusCode::OK
        );
        for path in ["/api/bot/pairs/1", "/api/bot/pairs"] {
            let r = bot_call(&st, path, Some("bot-secret"), None).await;
            let body = owner_text(r).await;
            assert!(
                !body.contains("holes missing") && !body.contains("uploader"),
                "{path}"
            );
        }
        std::fs::remove_dir_all(&st.data_dir).unwrap();
    }

    #[tokio::test]
    async fn uploader_result_shows_on_owner_pages_escaped_and_filters() {
        let st = owner_state();
        owner_seed(&st, 1, "new", "Fusion", "private");
        owner_seed(&st, 2, "new", "Fusion", "private");
        owner_seed(&st, 3, "new", "Fusion", "private");
        let evil = "<script>alert(1)</script> & \"quoted\"";
        let body = serde_json::json!({"kind":"problem","text":evil,"dutchman_version":"0.4.0"})
            .to_string();
        assert_eq!(
            put_result(&st, 1, Some("bot-secret"), &body).await.status(),
            StatusCode::OK
        );
        assert_eq!(
            put_result(&st, 2, Some("bot-secret"), r#"{"kind":"worked"}"#)
                .await
                .status(),
            StatusCode::OK
        );
        let owner = Some("raykholo@github");
        let detail = owner_text(owner_call(&st, "/owner/pairs/1", owner).await).await;
        assert!(detail.contains("Their result"));
        assert!(detail.contains("Reported problem"));
        assert!(detail.contains("&lt;script&gt;alert(1)&lt;/script&gt; &amp; &quot;quoted&quot;"));
        assert!(!detail.contains("<script>alert(1)"));
        assert!(detail.contains("Dutchman 0.4.0"));
        let none = owner_text(owner_call(&st, "/owner/pairs/3", owner).await).await;
        assert!(!none.contains("Their result"));
        let list = owner_text(owner_call(&st, "/owner/pairs", owner).await).await;
        assert!(list.contains("<th>Their result</th>"));
        assert!(list.contains("Reported problem") && list.contains("Worked"));
        assert!(!list.contains("<script>alert(1)"));
        assert!(list.contains("3 submissions"));
        let problems =
            owner_text(owner_call(&st, "/owner/pairs?result=problem", owner).await).await;
        assert!(problems.contains("1 submissions"));
        assert!(problems.contains("href=\"/owner/pairs/1\""));
        assert!(!problems.contains("href=\"/owner/pairs/2\""));
        assert!(problems.contains("<option value=\"problem\" selected>Reported problem</option>"));
        let worked = owner_text(owner_call(&st, "/owner/pairs?result=worked", owner).await).await;
        assert!(
            worked.contains("href=\"/owner/pairs/2\"")
                && !worked.contains("href=\"/owner/pairs/1\"")
        );
        // Only signed-in owners see any of it.
        assert_eq!(
            owner_call(&st, "/owner/pairs/1", None).await.status(),
            StatusCode::NOT_FOUND
        );
        std::fs::remove_dir_all(&st.data_dir).unwrap();
    }

    #[tokio::test]
    async fn owner_hides_test_pairs_and_bundles_unless_requested() {
        let st = owner_state();
        owner_seed(&st, 1, "new", "Fusion", "private");
        owner_seed(&st, 2, "new", "Fusion", "private");
        let v = bot_volunteer(&st, "internal-tests", None, "");
        {
            let c = st.conn().unwrap();
            c.execute("UPDATE pairs SET is_test=1 WHERE id=1", [])
                .unwrap();
            c.execute("INSERT INTO bundles(id,volunteer_id,original_name,size,sha256,created,status,is_test) VALUES(1,?1,'internal-bundle.zip',3,'zip',1,'done',1)", [v.id]).unwrap();
            c.execute("UPDATE pairs SET bundle_id=1 WHERE id=2", [])
                .unwrap();
        }
        let hidden =
            owner_text(owner_call(&st, "/owner/pairs", Some("raykholo@github")).await).await;
        assert!(hidden.contains("0 submissions"));
        assert!(!hidden.contains("internal-bundle.zip"));
        let shown =
            owner_text(owner_call(&st, "/owner/pairs?tests=1", Some("raykholo@github")).await)
                .await;
        assert!(shown.contains("2 submissions"));
        assert!(shown.contains("internal-bundle.zip"));
        assert!(shown.contains("href=\"/owner/pairs/1\""));
        assert!(shown.contains("href=\"/owner/pairs/2\""));
        std::fs::remove_dir_all(&st.data_dir).unwrap();
    }

    #[tokio::test]
    async fn own_files_discord_listing_and_download_ownership() {
        use tower::ServiceExt;
        let st = pair_state();
        let v = bot_volunteer(&st, "own-files-helper", None, "");
        let other = bot_volunteer(&st, "other-files-helper", None, "");
        let sid = new_token();
        db::session_create(&st.conn().unwrap(), v.id, &sid).unwrap();
        let cases = [
            (1, None, Some("12345678901234567")),
            (2, None, Some("22345678901234567")),
            (3, None, Some("")),
            (4, None, None),
            (5, Some(v.id), None),
            // Even a matching Discord ID cannot override another portal owner.
            (6, Some(other.id), Some("12345678901234567")),
            (7, None, Some("12345678901234567")),
        ];
        {
            let c = st.conn().unwrap();
            c.execute("INSERT INTO upload_links(id,token_hash,discord_user_id,username,created,expires) VALUES(1,?1,'12345678901234567','helper',0,0)", [vec![7u8; 32]]).unwrap();
            // Include malformed legacy identities to verify that ownership fails closed.
            c.pragma_update(None, "ignore_check_constraints", true)
                .unwrap();
            for (id, owner, discord) in cases {
                c.execute("INSERT INTO pairs(id,volunteer_id,discord_user_id,source,program,native_ext,native_sha256,native_size,native_name,status,created,updated,link_id) VALUES(?1,?2,?3,?4,'Creo','prt',?5,3,?6,'pass',1,1,?7)", rusqlite::params![id,owner,discord,if owner.is_some() { "portal" } else { "discord" },format!("hash-{id}"),format!("file-{id}.prt"),owner.is_none().then_some(1)]).unwrap();
                c.execute("INSERT INTO bundles(id,volunteer_id,discord_user_id,link_id,original_name,size,sha256,created,status,summary) VALUES(?1,?2,?3,?4,?5,3,'zip',1,'done','{\"files\":[{\"name\":\"entry.prt\",\"reason\":\"kept\"}]}')",rusqlite::params![id,owner,discord,owner.is_none().then_some(1),format!("bundle-{id}.zip")]).unwrap();
            }
            c.execute("UPDATE pairs SET bundle_id=1 WHERE id=7", [])
                .unwrap();
            c.pragma_update(None, "ignore_check_constraints", false)
                .unwrap();
        }
        let progress = db::progress_token(&st.conn().unwrap(), 1).unwrap();
        let member_progress = db::progress_token(&st.conn().unwrap(), 7).unwrap();
        let forbidden_progress = db::progress_token(&st.conn().unwrap(), 2).unwrap();
        for (id, _, _) in cases {
            for path in [
                format!("pairs/{id}/native.prt"),
                format!("bundles/{id}/bundle.zip"),
                format!("bundles/{id}/files/0"),
            ] {
                let path = st.data_dir.join(path);
                std::fs::create_dir_all(path.parent().unwrap()).unwrap();
                std::fs::write(path, b"CAD").unwrap();
            }
        }
        for discord in [Some("12345678901234567"), Some(""), None] {
            st.conn()
                .unwrap()
                .execute(
                    "UPDATE volunteers SET discord_user_id=?1 WHERE id IN (?2,?3)",
                    rusqlite::params![discord, v.id, other.id],
                )
                .unwrap();
            for page in [format!("/v/{}/files", v.token), "/me/files".into()] {
                let response = router(st.clone())
                    .oneshot(
                        axum::http::Request::get(page)
                            .header(header::COOKIE, format!("{COOKIE}={sid}"))
                            .body(axum::body::Body::empty())
                            .unwrap(),
                    )
                    .await
                    .unwrap();
                assert_eq!(response.status(), StatusCode::OK);
                let html = owner_text(response).await;
                for (id, _, _) in cases {
                    let visible =
                        id == 5 || (matches!(id, 1 | 7) && discord == Some("12345678901234567"));
                    assert_eq!(
                        html.contains(&format!("file-{id}.prt")),
                        visible,
                        "pair {id}, discord {discord:?}"
                    );
                    assert_eq!(
                        html.contains(&format!("bundle-{id}.zip")),
                        visible,
                        "bundle {id}, discord {discord:?}"
                    );
                }
                assert!(html.contains("Creo"));
                assert!(html.contains("1970-01-01"));
                assert!(html.contains("checked"));
                assert_eq!(
                    html.contains(&format!("/s/{progress}")),
                    discord == Some("12345678901234567")
                );
                assert_eq!(
                    html.contains(&format!("/s/{member_progress}")),
                    discord == Some("12345678901234567")
                );
                assert!(!html.contains(&forbidden_progress));
            }
            for (id, _, _) in cases {
                let allowed =
                    id == 5 || (matches!(id, 1 | 7) && discord == Some("12345678901234567"));
                for prefix in [format!("/v/{}", v.token), "/me".into()] {
                    for suffix in [
                        format!("files/{id}/native"),
                        format!("bundles/{id}/zip"),
                        format!("bundles/{id}/0"),
                    ] {
                        let response = router(st.clone())
                            .oneshot(
                                axum::http::Request::get(format!("{prefix}/{suffix}"))
                                    .header(header::COOKIE, format!("{COOKIE}={sid}"))
                                    .body(axum::body::Body::empty())
                                    .unwrap(),
                            )
                            .await
                            .unwrap();
                        assert_eq!(
                            response.status(),
                            if allowed {
                                StatusCode::OK
                            } else {
                                StatusCode::NOT_FOUND
                            },
                            "{prefix}/{suffix}, discord {discord:?}"
                        );
                        if allowed {
                            assert_eq!(owner_text(response).await, "CAD");
                        }
                    }
                }
            }
        }
        std::fs::remove_dir_all(&st.data_dir).unwrap();
    }

    #[tokio::test]
    async fn send_pages_and_json_uploads_for_links_and_volunteers() {
        use tower::ServiceExt;
        let st = pair_state();
        let link = upload_link_path(&st).await;
        let v = bot_volunteer(&st, "send-page-helper", None, "");
        let sid = new_token();
        db::session_create(&st.conn().unwrap(), v.id, &sid).unwrap();
        let cookie = format!("{COOKIE}={sid}");
        let call = |method: &str, uri: &str, body: Vec<u8>, accept: &str| {
            router(st.clone()).oneshot(
                axum::http::Request::builder()
                    .method(method)
                    .uri(uri)
                    .header(header::COOKIE, &cookie)
                    .header(header::ACCEPT, accept)
                    .header(
                        header::CONTENT_TYPE,
                        "multipart/form-data; boundary=pairs-boundary",
                    )
                    .body(axum::body::Body::from(body))
                    .unwrap(),
            )
        };
        for (page, files, bundle) in [
            (
                link.clone(),
                format!("{link}/files"),
                format!("{link}/bundle"),
            ),
            (
                "/me/files".into(),
                "/me/files".into(),
                "/me/files/bundle".into(),
            ),
        ] {
            let response = call("GET", &page, Vec::new(), "text/html").await.unwrap();
            assert_eq!(response.status(), StatusCode::OK);
            let html = String::from_utf8(
                axum::body::to_bytes(response.into_body(), 1_000_000)
                    .await
                    .unwrap()
                    .to_vec(),
            )
            .unwrap();
            assert!(html.contains("Dutchman CAD</span>"));
            assert!(html.contains("Send us files</span>"));
            assert!(html.contains("id=\"drop-zone\""));
            assert!(html.contains("Nothing sent yet"));
            let fallback = html
                .split("<noscript>")
                .nth(1)
                .unwrap()
                .split("</noscript>")
                .next()
                .unwrap();
            for field in ["native", "step", "bundle", "note"] {
                assert!(fallback.contains(&format!("name=\"{field}\"")));
            }
            assert!(html.contains(&format!("action=\"{files}\"")));
            assert!(html.contains(&format!("action=\"{bundle}\"")));
            assert!(!html.contains("CAD Fixture Recipes"));
            if page == "/me/files" {
                assert!(html.contains("My progress"));
                assert!(html.contains("name=\"model\" multiple"));
            }
            let native = r#"{"format":"creo"}"#;
            let response = call(
                "POST",
                &files,
                pair_body(&[("native", "<model>.prt", native)], &[]).into_bytes(),
                "application/json",
            )
            .await
            .unwrap();
            assert_eq!(response.status(), StatusCode::OK);
            assert_eq!(
                pair_json(response).await,
                serde_json::json!({"ok":true,"name":"<model>.prt","size":native.len()}),
            );
            let response = call(
                "POST",
                &files,
                pair_body(&[("step", "alone.step", "ISO-10303-21;")], &[]).into_bytes(),
                "application/json",
            )
            .await
            .unwrap();
            assert_eq!(response.status(), StatusCode::BAD_REQUEST);
            assert!(pair_json(response).await["error"].is_string());
            for valid in [true, false] {
                let zip = if valid {
                    bundle_zip(&[])
                } else {
                    b"not a zip".to_vec()
                };
                let size = zip.len();
                let mut body = b"--pairs-boundary\r\nContent-Disposition: form-data; name=\"bundle\"; filename=\"<bundle>.zip\"\r\n\r\n".to_vec();
                body.extend(zip);
                body.extend(b"\r\n--pairs-boundary\r\nContent-Disposition: form-data; name=\"consent\"\r\n\r\ncc0\r\n--pairs-boundary--\r\n");
                let response = call("POST", &bundle, body, "application/json")
                    .await
                    .unwrap();
                if valid {
                    assert_eq!(response.status(), StatusCode::OK);
                    assert_eq!(
                        pair_json(response).await,
                        serde_json::json!({"ok":true,"name":"<bundle>.zip","size":size}),
                    );
                } else {
                    assert_eq!(response.status(), StatusCode::BAD_REQUEST);
                    assert!(pair_json(response).await["error"].is_string());
                }
            }
            let response = call("GET", &page, Vec::new(), "text/html").await.unwrap();
            let html = String::from_utf8(
                axum::body::to_bytes(response.into_body(), 1_000_000)
                    .await
                    .unwrap()
                    .to_vec(),
            )
            .unwrap();
            assert!(html.contains("&lt;model&gt;.prt"));
            assert!(html.contains("&lt;bundle&gt;.zip"));
            assert!(
                html.find("&lt;bundle&gt;.zip").unwrap() < html.find("&lt;model&gt;.prt").unwrap()
            );
            assert!(!html.contains("<model>"));
            assert!(!html.contains("<bundle>"));
        }
        let response = call(
            "POST",
            "/u/unknown/files",
            pair_body(&[], &[]).into_bytes(),
            "application/json",
        )
        .await
        .unwrap();
        assert_eq!(response.status(), StatusCode::GONE);
        assert!(pair_json(response).await["error"]
            .as_str()
            .unwrap()
            .contains("no longer works"));
        db::session_end(&st.conn().unwrap(), &sid).unwrap();
        let response = call("POST", "/me/files", Vec::new(), "application/json")
            .await
            .unwrap();
        assert_eq!(response.status(), StatusCode::UNAUTHORIZED);
        assert!(pair_json(response).await["error"].is_string());
        // Wait for the accepted bundles before removing their data directories.
        let _ = bundle_finished(&st, 1).await;
        let _ = bundle_finished(&st, 2).await;
        std::fs::remove_dir_all(&st.data_dir).unwrap();
    }

    async fn report_link_create(st: &Arc<AppState>, report: &str) -> Response {
        bot_call(st, "/api/bot/report-links", Some("bot-secret"), Some(&serde_json::json!({
            "discord_user_id":"12345678901234567", "username":"report-user", "report_id":report
        }).to_string())).await
    }
    async fn report_link_path(st: &Arc<AppState>, report: &str) -> String {
        let r = report_link_create(st, report).await;
        assert_eq!(r.status(), StatusCode::CREATED);
        let v = pair_json(r).await;
        assert!((db::now() + 72 * 3600 - 5..=db::now() + 72 * 3600)
            .contains(&v["expires"].as_i64().unwrap()));
        let url = v["url"].as_str().unwrap();
        let token = url.rsplit('/').next().unwrap();
        use base64::Engine;
        assert_eq!(
            base64::engine::general_purpose::URL_SAFE_NO_PAD
                .decode(token)
                .unwrap()
                .len(),
            32
        );
        use sha2::Digest;
        let hash = sha2::Sha256::digest(token.as_bytes());
        assert_eq!(
            st.conn()
                .unwrap()
                .query_row(
                    "SELECT token_hash FROM upload_links WHERE report_id=?1 AND revoked IS NULL",
                    [report],
                    |r| r.get::<_, Vec<u8>>(0)
                )
                .unwrap(),
            hash.as_slice()
        );
        url[url.find("/u/").unwrap()..].to_string()
    }
    #[tokio::test]
    async fn upload_links_report_mint_auth_validation_replacement_and_limit() {
        let st = pair_state();
        for token in [None, Some("wrong")] {
            assert_eq!(
                bot_call(&st, "/api/bot/report-links", token, Some("{}"))
                    .await
                    .status(),
                StatusCode::NOT_FOUND
            );
        }
        for report in ["".to_string(), "x".repeat(65), "bad/id".into(), "é".into()] {
            assert_eq!(
                report_link_create(&st, &report).await.status(),
                StatusCode::BAD_REQUEST
            );
        }
        for (id, username) in [
            ("bad", "report-user"),
            ("12345678901234567", " "),
            ("12345678901234567", "bad\nname"),
        ] {
            let body =
                serde_json::json!({"discord_user_id":id,"username":username,"report_id":"valid"})
                    .to_string();
            assert_eq!(
                bot_call(
                    &st,
                    "/api/bot/report-links",
                    Some("bot-secret"),
                    Some(&body)
                )
                .await
                .status(),
                StatusCode::BAD_REQUEST
            );
        }
        let permanent = upload_link_path(&st).await;
        let first = report_link_path(&st, "desktop.Report_1-abc").await;
        let second = report_link_path(&st, "desktop.Report_1-abc").await;
        assert_eq!(
            bot_call(&st, &first, None, None).await.status(),
            StatusCode::GONE
        );
        // Report ids come from user text: nobody can close another person's link with one.
        let other = serde_json::json!({
            "discord_user_id":"12345678901234568", "username":"other-user",
            "report_id":"desktop.Report_1-abc"
        })
        .to_string();
        let minted = bot_call(
            &st,
            "/api/bot/report-links",
            Some("bot-secret"),
            Some(&other),
        )
        .await;
        assert_eq!(minted.status(), StatusCode::CREATED);
        assert_eq!(
            bot_call(&st, &second, None, None).await.status(),
            StatusCode::OK
        );
        let third = report_link_path(&st, &"a".repeat(64)).await;
        let limited = report_link_create(&st, "desktop.Report_1-abc").await;
        assert_eq!(limited.status(), StatusCode::TOO_MANY_REQUESTS);
        assert!(pair_json(limited).await["error"].is_string());
        for path in [&permanent, &second, &third] {
            assert_eq!(
                bot_call(&st, path, None, None).await.status(),
                StatusCode::OK
            );
        }
        {
            let c = st.conn().unwrap();
            assert_eq!(c.query_row("SELECT COUNT(*) FROM upload_links WHERE report_id IS NOT NULL AND token IS NOT NULL", [], |r| r.get::<_,i64>(0)).unwrap(), 0);
            c.execute(
                "UPDATE upload_links SET created=?1 WHERE report_id IS NOT NULL",
                [db::now() - 86401],
            )
            .unwrap();
        }
        assert_eq!(
            report_link_create(&st, "rolled").await.status(),
            StatusCode::CREATED
        );
        assert_eq!(
            upload_link_replace(&st, "12345678901234567").await.status(),
            StatusCode::CREATED
        );
        assert_eq!(
            bot_call(&st, &third, None, None).await.status(),
            StatusCode::OK
        );
        std::fs::remove_dir_all(&st.data_dir).unwrap();
    }
    #[tokio::test]
    async fn upload_links_report_expiry_private_page_refund_and_parallel_claim() {
        let st = pair_state();
        let path = report_link_path(&st, "failure.card-1").await;
        let page = upload_link_html(bot_call(&st, &path, None, None).await).await;
        assert!(page.contains("This link works once, for one design with its STEP export, or one .zip. Only our team sees the file. It expires"));
        assert!(!page.contains("value=\"cc0\""));
        assert!(!page.contains("Become a volunteer"));
        assert!(!page.contains("/volunteer"));
        assert!(!page.contains("id=\"received\""));
        assert!(page.contains("data-private-only=\"true\""));
        assert_eq!(
            st.conn()
                .unwrap()
                .query_row("SELECT token IS NULL FROM upload_links", [], |r| r
                    .get::<_, bool>(0))
                .unwrap(),
            true
        );
        assert_eq!(
            pair_call(
                &st,
                "POST",
                &format!("{path}/volunteer"),
                None,
                "application/json",
                axum::body::Body::empty()
            )
            .await
            .status(),
            StatusCode::GONE
        );
        let failed = upload_link_files(&st, &path, &[], &[]).await;
        assert_eq!(failed.status(), StatusCode::BAD_REQUEST);
        assert_eq!(
            bot_call(&st, &path, None, None).await.status(),
            StatusCode::OK
        );
        let native = r#"{"format":"creo","version":"report"}"#;
        let files = [("native", "synthetic.prt", native)];
        let fields = [("consent", "cc0")];
        let (a, b) = tokio::join!(
            upload_link_files(&st, &path, &files, &fields),
            upload_link_files(&st, &path, &files, &fields)
        );
        assert!(
            (a.status() == StatusCode::OK && b.status() == StatusCode::GONE)
                || (b.status() == StatusCode::OK && a.status() == StatusCode::GONE)
        );
        assert_eq!(
            upload_link_files(&st, &path, &files, &fields)
                .await
                .status(),
            StatusCode::GONE
        );
        let unknown = upload_link_html(bot_call(&st, "/u/unknown", None, None).await).await;
        assert_eq!(
            upload_link_html(bot_call(&st, &path, None, None).await).await,
            unknown
        );
        let receipts =
            pair_json(bot_call(&st, "/api/bot/upload-receipts", Some("bot-secret"), None).await)
                .await;
        assert_eq!(receipts["receipts"].as_array().unwrap().len(), 1);
        assert_eq!(receipts["receipts"][0]["report_id"], "failure.card-1");
        let pair =
            pair_json(bot_call(&st, "/api/bot/pairs/1", Some("bot-secret"), None).await).await;
        assert_eq!(pair["report_id"], "failure.card-1");
        assert!(pair["report_group"].is_null());
        assert_eq!(receipts["receipts"][0]["consent"], "private");
        assert_eq!(
            st.conn()
                .unwrap()
                .query_row("SELECT consent FROM pairs", [], |r| r.get::<_, String>(0))
                .unwrap(),
            "private"
        );
        let expired = report_link_path(&st, "expired").await;
        st.conn()
            .unwrap()
            .execute(
                "UPDATE upload_links SET report_expires=?1 WHERE report_id='expired'",
                [db::now()],
            )
            .unwrap();
        for response in [
            bot_call(&st, &expired, None, None).await,
            upload_link_files(&st, &expired, &files, &fields).await,
        ] {
            assert_eq!(response.status(), StatusCode::GONE);
            assert_eq!(upload_link_html(response).await, unknown);
        }
        std::fs::remove_dir_all(&st.data_dir).unwrap();
    }
    #[tokio::test]
    async fn upload_links_report_bundle_pairs_keep_message_id() {
        let st = pair_state();
        let report = "12345678901234567";
        let path = report_link_path(&st, report).await;
        let zip = bundle_zip(&[("synthetic.prt", br#"{"format":"creo"}"#)]);
        let mut body = b"--pairs-boundary\r\nContent-Disposition: form-data; name=\"bundle\"; filename=\"synthetic.zip\"\r\n\r\n".to_vec();
        body.extend(zip);
        body.extend(b"\r\n--pairs-boundary--\r\n");
        let response = pair_call(
            &st,
            "POST",
            &format!("{path}/bundle"),
            None,
            "multipart/form-data; boundary=pairs-boundary",
            axum::body::Body::from(body),
        )
        .await;
        assert_eq!(response.status(), StatusCode::OK);
        assert_eq!(bundle_finished(&st, 1).await.0, "done");
        let pair =
            pair_json(bot_call(&st, "/api/bot/pairs/1", Some("bot-secret"), None).await).await;
        assert_eq!(pair["report_id"], report);
        assert!(pair["report_group"].is_null());
        std::fs::remove_dir_all(&st.data_dir).unwrap();
    }

    #[tokio::test]
    async fn upload_links_report_bundle_acceptance_closes_before_background_failure() {
        let st = pair_state();
        let path = report_link_path(&st, "bundle.failure").await;
        // Unpacking goes over the storage allowance, so the accepted ZIP fails in the background.
        let zip = bundle_zip(&[("too-big.txt", &[b'x'; 4096])]);
        st.conn()
            .unwrap()
            .execute(
                "UPDATE upload_links SET bytes_used=?1",
                [MAX_BYTES_PER_VOLUNTEER - zip.len() as i64 - 100],
            )
            .unwrap();
        let mut body = b"--pairs-boundary\r\nContent-Disposition: form-data; name=\"bundle\"; filename=\"synthetic.zip\"\r\n\r\n".to_vec();
        body.extend(zip);
        body.extend(b"\r\n--pairs-boundary\r\nContent-Disposition: form-data; name=\"consent\"\r\n\r\ncc0\r\n--pairs-boundary--\r\n");
        let response = pair_call(
            &st,
            "POST",
            &format!("{path}/bundle"),
            None,
            "multipart/form-data; boundary=pairs-boundary",
            axum::body::Body::from(body),
        )
        .await;
        assert_eq!(response.status(), StatusCode::OK);
        assert_eq!(
            bot_call(&st, &path, None, None).await.status(),
            StatusCode::GONE
        );
        assert_eq!(bundle_finished(&st, 1).await.0, "failed");
        assert_eq!(
            bot_call(&st, &path, None, None).await.status(),
            StatusCode::GONE
        );
        let c = st.conn().unwrap();
        assert_eq!(
            c.query_row("SELECT consent FROM bundles", [], |r| r.get::<_, String>(0))
                .unwrap(),
            "private"
        );
        assert_eq!(
            c.query_row("SELECT report_id FROM upload_receipts", [], |r| r
                .get::<_, String>(0))
                .unwrap(),
            "bundle.failure"
        );
        std::fs::remove_dir_all(&st.data_dir).unwrap();
    }

    #[tokio::test]
    async fn upload_links_creation_auth_hash_reuse_and_replacement_limit() {
        use base64::{engine::general_purpose::URL_SAFE_NO_PAD, Engine};
        let st = pair_state();
        for path in ["/api/bot/upload-links", "/api/bot/upload-receipts"] {
            assert_eq!(
                bot_call(
                    &st,
                    path,
                    None,
                    if path.ends_with("links") {
                        Some("{}")
                    } else {
                        None
                    }
                )
                .await
                .status(),
                StatusCode::NOT_FOUND
            );
        }
        for body in [
            "{}",
            r#"{"discord_user_id":"1","username":"user"}"#,
            r#"{"discord_user_id":"12345678901234567","username":" "}"#,
            r#"{"discord_user_id":"12345678901234567","username":"bad\nname"}"#,
        ] {
            let r = bot_call(&st, "/api/bot/upload-links", Some("bot-secret"), Some(body)).await;
            assert_eq!(r.status(), StatusCode::BAD_REQUEST);
            assert!(pair_json(r).await["error"].is_string());
        }
        let now = db::now();
        let r = upload_link_create(&st, "12345678901234567").await;
        assert_eq!(r.status(), StatusCode::CREATED);
        assert_eq!(r.headers()[header::CACHE_CONTROL], "no-store");
        let first = pair_json(r).await;
        assert_eq!(first["created"], true);
        assert!(first.get("expires_at").is_none());
        assert!(first["url"]
            .as_str()
            .unwrap()
            .starts_with(&format!("{}/u/", crate::base_url())));
        let token = first["url"].as_str().unwrap().rsplit('/').next().unwrap();
        assert_eq!(URL_SAFE_NO_PAD.decode(token).unwrap().len(), 32);
        let hash = Sha256::digest(token.as_bytes());
        {
            let c = st.conn().unwrap();
            let (stored, retained, created): (Vec<u8>, String, i64) = c
                .query_row(
                    "SELECT token_hash,token,created FROM upload_links WHERE token_hash=?1",
                    rusqlite::params![hash.as_slice()],
                    |r| Ok((r.get(0)?, r.get(1)?, r.get(2)?)),
                )
                .unwrap();
            assert_eq!(stored, hash.as_slice());
            assert_eq!(retained, token);
            assert!(created >= now);
        }
        // Both absent and explicit false reuse the same URL, without consuming replacements.
        let r = upload_link_create(&st, "12345678901234567").await;
        assert_eq!(r.status(), StatusCode::OK);
        let again = pair_json(r).await;
        assert_eq!(again["url"], first["url"]);
        assert_eq!(again["created"], false);
        let r = bot_call(
            &st,
            "/api/bot/upload-links",
            Some("bot-secret"),
            Some(r#"{"discord_user_id":"12345678901234567","username":"renamed","new":false}"#),
        )
        .await;
        assert_eq!(r.status(), StatusCode::OK);
        assert_eq!(pair_json(r).await, again);
        let mut previous = first;
        for _ in 0..3 {
            let r = upload_link_replace(&st, "12345678901234567").await;
            assert_eq!(r.status(), StatusCode::CREATED);
            let next = pair_json(r).await;
            assert_eq!(next["created"], true);
            assert_ne!(next["url"], previous["url"]);
            previous = next;
        }
        let limited = upload_link_replace(&st, "12345678901234567").await;
        assert_eq!(limited.status(), StatusCode::TOO_MANY_REQUESTS);
        assert!(pair_json(limited).await["error"].is_string());
        let r = upload_link_create(&st, "12345678901234567").await;
        assert_eq!(r.status(), StatusCode::OK);
        assert_eq!(pair_json(r).await["url"], previous["url"]);
        assert_eq!(
            upload_link_create(&st, "22345678901234567").await.status(),
            StatusCode::CREATED
        );
        st.conn()
            .unwrap()
            .execute(
                "UPDATE upload_link_replacements SET created=?1 WHERE id=1",
                [db::now() - 86401],
            )
            .unwrap();
        assert_eq!(
            upload_link_replace(&st, "12345678901234567").await.status(),
            StatusCode::CREATED
        );
        upload_links_no_volunteer(&st);
        std::fs::remove_dir_all(&st.data_dir).unwrap();
    }
    #[tokio::test]
    async fn upload_links_pages_hide_unknown_and_revoked_tokens_without_expiry() {
        let st = pair_state();
        let path = upload_link_path(&st).await;
        let good = bot_call(&st, &path, None, None).await;
        assert_eq!(good.status(), StatusCode::OK);
        let good = upload_link_html(good).await;
        assert!(good.contains("Private: only the Dutchman CAD team sees it."));
        assert!(good.contains("Public (CC0)"));
        assert_eq!(good.matches("value=\"private\" checked").count(), 3);
        let unknown = bot_call(&st, "/u/unknown", None, None).await;
        assert_eq!(unknown.status(), StatusCode::GONE);
        let expected = upload_link_html(unknown).await;
        assert!(expected.contains("This link no longer works. Type /upload in the Dutchman CAD Discord (or DM Dutchy) to get yours."));
        assert!(good.contains("This link is yours; keep it private."));
        assert!(good.contains("If it leaks, type /upload new in Discord to replace it."));
        assert!(!good.contains("7 days"));
        // Old creation and expiry timestamps do not disable a permanent link.
        st.conn()
            .unwrap()
            .execute_batch("UPDATE upload_links SET created=1,expires=2")
            .unwrap();
        assert_eq!(
            bot_call(&st, &path, None, None).await.status(),
            StatusCode::OK
        );
        let r = upload_link_replace(&st, "12345678901234567").await;
        assert_eq!(r.status(), StatusCode::CREATED);
        assert!(st
            .conn()
            .unwrap()
            .query_row(
                "SELECT revoked IS NOT NULL FROM upload_links WHERE id=1",
                [],
                |r| r.get::<_, bool>(0),
            )
            .unwrap());
        for suffix in ["", "/files", "/bundle"] {
            let r = if suffix.is_empty() {
                bot_call(&st, &path, None, None).await
            } else {
                pair_call(
                    &st,
                    "POST",
                    &format!("{path}{suffix}"),
                    None,
                    "multipart/form-data; boundary=pairs-boundary",
                    axum::body::Body::empty(),
                )
                .await
            };
            assert_eq!(r.status(), StatusCode::GONE);
            assert_eq!(upload_link_html(r).await, expected);
        }
        let r = upload_link_files(&st, "/u/unknown", &[], &[]).await;
        assert_eq!(r.status(), StatusCode::GONE);
        assert_eq!(upload_link_html(r).await, expected);
        // A link token is never a volunteer sign-in credential.
        let token = path.strip_prefix("/u/").unwrap();
        assert_eq!(
            bot_call(&st, &format!("/v/{token}/files"), None, None)
                .await
                .status(),
            StatusCode::NOT_FOUND
        );
        upload_links_no_volunteer(&st);
        std::fs::remove_dir_all(&st.data_dir).unwrap();
    }
    #[tokio::test]
    async fn upload_links_single_sets_use_discord_intake_and_receipts_page() {
        let mut st = pair_state();
        Arc::get_mut(&mut st).unwrap().pair_inspector = Some(|prog, path, ext| {
            if matches!(ext.as_str(), "stp" | "step") {
                Ok(("STEP".into(), None))
            } else {
                crate::pairs::fixture_inspect(prog, path, ext)
            }
        });
        let path = upload_link_path(&st).await;
        let step = "ISO-10303-21; HEADER; FILE_SCHEMA(('AP242')); ENDSEC;";
        for (i, consent, with_step) in [
            (1, "private", false),
            (2, "cc0", false),
            (3, "private", true),
            (4, "cc0", true),
        ] {
            let native = format!(r#"{{"format":"creo","version":"{i}"}}"#);
            let mut files = vec![("native", "<model>.prt", native.as_str())];
            if with_step {
                files.push(("step", "model.stp", step));
            }
            let r = upload_link_files(
                &st,
                &path,
                &files,
                &[("consent", consent), ("note", "<script>note</script>")],
            )
            .await;
            assert_eq!(r.status(), StatusCode::OK);
            let html = upload_link_html(r).await;
            assert!(html.contains("&lt;model&gt;.prt"));
            assert!(!html.contains("<model>"));
            assert!(html.contains(consent));
            let c = st.conn().unwrap();
            let (discord,vol,link,got_consent,schema,note): (String,Option<i64>,i64,String,Option<String>,String) = c.query_row("SELECT discord_user_id,volunteer_id,link_id,consent,step_schema,note FROM pairs WHERE id=?1",[i],|r|Ok((r.get(0)?,r.get(1)?,r.get(2)?,r.get(3)?,r.get(4)?,r.get(5)?))).unwrap();
            assert_eq!(discord, "12345678901234567");
            assert_eq!(vol, None);
            assert_eq!(link, 1);
            assert_eq!(got_consent, consent);
            assert_eq!(schema.as_deref(), with_step.then_some("AP242"));
            assert_eq!(note, "<script>note</script>");
        }
        // The bot's pair list names who sent a link upload, so its card never says "unknown".
        let r = pair_call(
            &st,
            "GET",
            "/api/bot/pairs",
            Some("bot-secret"),
            "application/json",
            axum::body::Body::empty(),
        )
        .await;
        let v = pair_json(r).await;
        let row = v["pairs"]
            .as_array()
            .unwrap()
            .iter()
            .find(|p| p["id"] == 1)
            .unwrap()
            .clone();
        assert_eq!(row["source"], "link");
        assert_eq!(row["discord_user_id"], "12345678901234567");
        assert!(row["discord_username"]
            .as_str()
            .is_some_and(|u| !u.is_empty()));
        let before: i64 = st
            .conn()
            .unwrap()
            .query_row("SELECT bytes_used FROM upload_links", [], |r| r.get(0))
            .unwrap();
        // Bad fields and repeated file fields fail without receipts or quota leaks. A file the
        // reader can't identify is still taken, as an unknown format.
        for (files, fields) in [
            (
                vec![("native", "a.prt", r#"{"format":"creo"}"#)],
                vec![("discord_user_id", "22345678901234567")],
            ),
            (
                vec![("native", "a.prt", "a"), ("native", "b.prt", "b")],
                vec![],
            ),
            (
                vec![("native", "a.prt", r#"{"format":"creo"}"#)],
                vec![("consent", "other")],
            ),
        ] {
            assert_eq!(
                upload_link_files(&st, &path, &files, &fields)
                    .await
                    .status(),
                StatusCode::BAD_REQUEST
            );
        }
        {
            let c = st.conn().unwrap();
            assert_eq!(
                c.query_row("SELECT bytes_used FROM upload_links", [], |r| r
                    .get::<_, i64>(0))
                    .unwrap(),
                before
            );
            assert_eq!(
                c.query_row("SELECT uploads_used FROM upload_links", [], |r| r
                    .get::<_, i64>(0))
                    .unwrap(),
                4
            );
            assert!(crate::pairs::admin_html(&st, &c)
                .unwrap()
                .contains("<td>link</td>"));
        }
        let first = pair_json(
            bot_call(
                &st,
                "/api/bot/upload-receipts?limit=2",
                Some("bot-secret"),
                None,
            )
            .await,
        )
        .await;
        assert_eq!(first["next"], 2);
        assert_eq!(first["receipts"].as_array().unwrap().len(), 2);
        assert_eq!(first["receipts"][0]["discord_user_id"], "12345678901234567");
        assert_eq!(first["receipts"][0]["file_name"], "<model>.prt");
        assert_eq!(first["receipts"][0]["kind"], "file");
        assert_eq!(first["receipts"][0]["consent"], "private");
        assert!(first["receipts"][0]["report_id"].is_null());
        let second = pair_json(
            bot_call(
                &st,
                "/api/bot/upload-receipts?after=2&limit=100",
                Some("bot-secret"),
                None,
            )
            .await,
        )
        .await;
        assert_eq!(second["next"], 4);
        assert_eq!(second["receipts"].as_array().unwrap().len(), 2);
        assert!(second["receipts"][0]["size"].as_i64().unwrap() > step.len() as i64);
        let last = pair_json(
            bot_call(
                &st,
                "/api/bot/upload-receipts?after=4",
                Some("bot-secret"),
                None,
            )
            .await,
        )
        .await;
        assert_eq!(last, serde_json::json!({"receipts":[],"next":4}));
        for query in ["?limit=0", "?limit=101", "?after=-1", "?after=bad"] {
            assert_eq!(
                bot_call(
                    &st,
                    &format!("/api/bot/upload-receipts{query}"),
                    Some("bot-secret"),
                    None
                )
                .await
                .status(),
                StatusCode::BAD_REQUEST
            );
        }
        let queued = pair_json(
            pair_call(
                &st,
                "GET",
                "/api/check/pairs",
                Some("check-secret"),
                "",
                axum::body::Body::empty(),
            )
            .await,
        )
        .await;
        assert_eq!(queued["pairs"].as_array().unwrap().len(), 4);
        upload_links_no_volunteer(&st);
        std::fs::remove_dir_all(&st.data_dir).unwrap();
    }

    #[tokio::test]
    async fn upload_links_bundle_ownership_consent_receipt_and_recovery() {
        let st = pair_state();
        let path = upload_link_path(&st).await;
        let native = br#"{"format":"creo","version":"bundle"}"#;
        let step = br#"{"format":"step","version":"export"}"#;
        for (i, consent) in [(1, "private"), (2, "cc0")] {
            let native = [native.as_slice(), if i == 1 { b" " } else { b"\n" }].concat();
            let zip = bundle_zip(&[
                ("model.prt", &native),
                ("model.stp", step),
                ("readme.txt", b"keep"),
            ]);
            let zip_size = zip.len() as i64;
            let unpacked_size = (native.len() + step.len() + 4) as i64;
            let mut body = b"--pairs-boundary\r\nContent-Disposition: form-data; name=\"bundle\"; filename=\"<bundle>.zip\"\r\n\r\n".to_vec();
            body.extend(zip);
            body.extend(format!("\r\n--pairs-boundary\r\nContent-Disposition: form-data; name=\"consent\"\r\n\r\n{consent}\r\n--pairs-boundary--\r\n").bytes());
            let r = pair_call(
                &st,
                "POST",
                &format!("{path}/bundle"),
                None,
                "multipart/form-data; boundary=pairs-boundary",
                axum::body::Body::from(body),
            )
            .await;
            assert_eq!(r.status(), StatusCode::OK);
            assert!(upload_link_html(r).await.contains("&lt;bundle&gt;.zip"));
            assert_eq!(bundle_finished(&st, i).await.0, "done");
            {
                let c = st.conn().unwrap();
                let (vol,discord,link,got_consent): (Option<i64>,String,i64,String) = c.query_row("SELECT volunteer_id,discord_user_id,link_id,consent FROM bundles WHERE id=?1",[i],|r|Ok((r.get(0)?,r.get(1)?,r.get(2)?,r.get(3)?))).unwrap();
                assert_eq!(vol, None);
                assert_eq!(discord, "12345678901234567");
                assert_eq!(link, 1);
                assert_eq!(got_consent, consent);
                let got_consent: String = c
                    .query_row("SELECT consent FROM pairs WHERE bundle_id=?1", [i], |r| {
                        r.get(0)
                    })
                    .unwrap();
                assert_eq!(got_consent, consent);
                assert_eq!(
                    c.query_row("SELECT extracted_size FROM bundles WHERE id=?1", [i], |r| r
                        .get::<_, i64>(0))
                        .unwrap(),
                    unpacked_size
                );
                assert!(crate::pairs::admin_html(&st, &c)
                    .unwrap()
                    .contains("link: 12345678901234567"));
            }
            // Reprocessing must release and replace extraction accounting, with one receipt.
            let before: i64 = st
                .conn()
                .unwrap()
                .query_row("SELECT bytes_used FROM upload_links", [], |r| r.get(0))
                .unwrap();
            assert!(before >= zip_size + unpacked_size);
            st.conn()
                .unwrap()
                .execute(
                    "UPDATE bundles SET status='unpacking',claimed_at=NULL WHERE id=?1",
                    [i],
                )
                .unwrap();
            crate::pairs::test_process_bundle(&st, i).unwrap();
            assert_eq!(
                st.conn()
                    .unwrap()
                    .query_row("SELECT bytes_used FROM upload_links", [], |r| r
                        .get::<_, i64>(0))
                    .unwrap(),
                before
            );
        }
        let feed =
            pair_json(bot_call(&st, "/api/bot/upload-receipts", Some("bot-secret"), None).await)
                .await;
        assert_eq!(feed["receipts"].as_array().unwrap().len(), 2);
        assert_eq!(feed["receipts"][0]["kind"], "bundle");
        assert_eq!(feed["receipts"][1]["consent"], "cc0");
        assert_eq!(feed["receipts"][0]["file_name"], "<bundle>.zip");
        upload_links_no_volunteer(&st);
        std::fs::remove_dir_all(&st.data_dir).unwrap();
    }
    #[tokio::test]
    async fn upload_links_storage_is_per_person_across_replacements_and_refunds_failures() {
        let st = pair_state();
        let old = upload_link_path(&st).await;
        let native = r#"{"format":"creo","version":"one"}"#;
        let start = MAX_BYTES_PER_VOLUNTEER - native.len() as i64 - 1;
        st.conn()
            .unwrap()
            .execute("UPDATE upload_links SET bytes_used=?1", [start])
            .unwrap();
        let r = upload_link_replace(&st, "12345678901234567").await;
        assert_eq!(r.status(), StatusCode::CREATED);
        let v = pair_json(r).await;
        let url = v["url"].as_str().unwrap();
        let path = &url[url.find("/u/").unwrap()..];
        assert_ne!(path, old);
        // The native fits, but adding STEP crosses the user's total across both links.
        let r = upload_link_files(
            &st,
            path,
            &[
                ("native", "a.prt", native),
                ("step", "a.stp", "ISO-10303-21;"),
            ],
            &[],
        )
        .await;
        assert_eq!(r.status(), StatusCode::TOO_MANY_REQUESTS);
        assert!(upload_link_html(r).await.contains("5 GB total"));
        {
            let c = st.conn().unwrap();
            assert_eq!(
                c.query_row("SELECT SUM(bytes_used) FROM upload_links", [], |r| r
                    .get::<_, i64>(0))
                    .unwrap(),
                start
            );
            assert_eq!(
                c.query_row("SELECT COUNT(*) FROM upload_link_uploads", [], |r| r
                    .get::<_, i64>(0))
                    .unwrap(),
                0
            );
            c.execute(
                "UPDATE upload_links SET bytes_used=?1 WHERE id=1",
                [MAX_BYTES_PER_VOLUNTEER - native.len() as i64],
            )
            .unwrap();
        }
        assert_eq!(
            upload_link_files(&st, path, &[("native", "a.prt", native)], &[])
                .await
                .status(),
            StatusCode::OK
        );
        // The page stays available at quota; uploading fails before streaming.
        assert_eq!(
            bot_call(&st, path, None, None).await.status(),
            StatusCode::OK
        );
        assert_eq!(
            upload_link_files(&st, path, &[("native", "a.prt", native)], &[])
                .await
                .status(),
            StatusCode::TOO_MANY_REQUESTS
        );
        assert_eq!(
            st.conn()
                .unwrap()
                .query_row("SELECT SUM(bytes_used) FROM upload_links", [], |r| r
                    .get::<_, i64>(0))
                .unwrap(),
            MAX_BYTES_PER_VOLUNTEER
        );
        // A different Discord user still has their own allowance.
        let r = upload_link_create(&st, "22345678901234567").await;
        let v = pair_json(r).await;
        let url = v["url"].as_str().unwrap();
        let other = &url[url.find("/u/").unwrap()..];
        assert_eq!(
            upload_link_files(&st, other, &[("native", "a.prt", native)], &[])
                .await
                .status(),
            StatusCode::OK
        );
        upload_links_no_volunteer(&st);
        std::fs::remove_dir_all(&st.data_dir).unwrap();
    }
    #[tokio::test]
    async fn upload_links_daily_upload_cap_is_per_person_and_rolls_over() {
        let st = pair_state();
        let old = upload_link_path(&st).await;
        let native = r#"{"format":"creo","version":"one"}"#;
        // Duplicates count as uploads, including those on the old link.
        for _ in 0..49 {
            assert_eq!(
                upload_link_files(&st, &old, &[("native", "a.prt", native)], &[])
                    .await
                    .status(),
                StatusCode::OK
            );
        }
        let r = upload_link_replace(&st, "12345678901234567").await;
        let v = pair_json(r).await;
        let url = v["url"].as_str().unwrap();
        let path = &url[url.find("/u/").unwrap()..];
        assert_eq!(
            upload_link_files(&st, path, &[("native", "a.prt", native)], &[])
                .await
                .status(),
            StatusCode::OK
        );
        let before: i64 = st
            .conn()
            .unwrap()
            .query_row("SELECT SUM(bytes_used) FROM upload_links", [], |r| r.get(0))
            .unwrap();
        assert_eq!(
            upload_link_files(&st, path, &[("native", "a.prt", native)], &[])
                .await
                .status(),
            StatusCode::TOO_MANY_REQUESTS
        );
        {
            let c = st.conn().unwrap();
            assert_eq!(
                c.query_row("SELECT COUNT(*) FROM upload_receipts", [], |r| r
                    .get::<_, i64>(0))
                    .unwrap(),
                50
            );
            assert_eq!(
                c.query_row("SELECT SUM(bytes_used) FROM upload_links", [], |r| r
                    .get::<_, i64>(0))
                    .unwrap(),
                before
            );
            c.execute(
                "UPDATE upload_link_uploads SET created=?1",
                [db::now() - 86401],
            )
            .unwrap();
        }
        // Lifetime counts over 50 do not block a later day's uploads.
        assert_eq!(
            upload_link_files(&st, path, &[("native", "a.prt", native)], &[])
                .await
                .status(),
            StatusCode::OK
        );
        assert_eq!(
            st.conn()
                .unwrap()
                .query_row("SELECT SUM(uploads_used) FROM upload_links", [], |r| r
                    .get::<_, i64>(0))
                .unwrap(),
            51
        );
        upload_links_no_volunteer(&st);
        std::fs::remove_dir_all(&st.data_dir).unwrap();
    }
    #[tokio::test]
    async fn upload_links_file_cap_is_streamed_and_rejects_over_500_mb() {
        let st = pair_state();
        let path = upload_link_path(&st).await;
        let head = b"--pairs-boundary\r\nContent-Disposition: form-data; name=\"native\"; filename=\"large.prt\"\r\n\r\n".to_vec();
        let dir = st.data_dir.clone();
        let chunks = std::iter::once(Ok::<_, std::io::Error>(head))
            .chain((0..478).map(move |i| {
                if i == 475 {
                    let incoming = std::fs::read_dir(dir.join("pairs"))
                        .unwrap()
                        .filter_map(Result::ok)
                        .find(|e| e.file_name().to_string_lossy().starts_with(".incoming-"))
                        .unwrap();
                    assert!(
                        std::fs::metadata(incoming.path().join("native-0.prt"))
                            .unwrap()
                            .len()
                            > 470 * 1024 * 1024
                    );
                }
                Ok(vec![b'x'; 1024 * 1024])
            }))
            .chain(std::iter::once(Ok(b"\r\n--pairs-boundary--\r\n".to_vec())));
        let r = pair_call(
            &st,
            "POST",
            &format!("{path}/files"),
            None,
            "multipart/form-data; boundary=pairs-boundary",
            axum::body::Body::from_stream(futures_util::stream::iter(chunks)),
        )
        .await;
        assert_eq!(r.status(), StatusCode::PAYLOAD_TOO_LARGE);
        let html = upload_link_html(r).await;
        assert!(html.contains("500 MB"));
        let c = st.conn().unwrap();
        assert_eq!(
            c.query_row("SELECT bytes_used FROM upload_links", [], |r| r
                .get::<_, i64>(0))
                .unwrap(),
            0
        );
        assert_eq!(
            c.query_row("SELECT uploads_used FROM upload_links", [], |r| r
                .get::<_, i64>(0))
                .unwrap(),
            0
        );
        assert_eq!(
            c.query_row("SELECT COUNT(*) FROM upload_receipts", [], |r| r
                .get::<_, i64>(0))
                .unwrap(),
            0
        );
        assert_eq!(
            std::fs::read_dir(st.data_dir.join("pairs"))
                .unwrap()
                .count(),
            0
        );
        drop(c);
        std::fs::remove_dir_all(&st.data_dir).unwrap();
    }

    #[tokio::test]
    async fn upload_links_bundle_extraction_cap_keeps_zip_and_refunds_reservation() {
        let st = pair_state();
        let _old = upload_link_path(&st).await;
        let zip = bundle_zip(&[("too-big.txt", &[b'x'; 4096])]);
        let size = zip.len() as i64;
        let before = MAX_BYTES_PER_VOLUNTEER - size - 100;
        st.conn()
            .unwrap()
            .execute("UPDATE upload_links SET bytes_used=?1", [before])
            .unwrap();
        // Extraction must include storage charged to a revoked link too.
        let r = upload_link_replace(&st, "12345678901234567").await;
        assert_eq!(r.status(), StatusCode::CREATED);
        let v = pair_json(r).await;
        let url = v["url"].as_str().unwrap();
        let path = &url[url.find("/u/").unwrap()..];
        let r = bundle_upload(&st, &format!("{path}/bundle"), zip).await;
        assert_eq!(r.status(), StatusCode::OK);
        let (status, summary) = bundle_finished(&st, 1).await;
        assert_eq!(status, "failed");
        assert!(summary["error"].as_str().unwrap().contains("storage limit"));
        assert!(st.data_dir.join("bundles/1/bundle.zip").exists());
        {
            let c = st.conn().unwrap();
            assert_eq!(
                c.query_row("SELECT SUM(bytes_used) FROM upload_links", [], |r| r
                    .get::<_, i64>(0))
                    .unwrap(),
                before + size
            );
            assert_eq!(
                c.query_row("SELECT extracted_size FROM bundles", [], |r| r
                    .get::<_, i64>(0))
                    .unwrap(),
                0
            );
            assert_eq!(
                c.query_row("SELECT COUNT(*) FROM upload_receipts", [], |r| r
                    .get::<_, i64>(0))
                    .unwrap(),
                1
            );
        }
        // A ZIP larger than the remaining allowance fails during reception, without a receipt.
        let r = bundle_upload(
            &st,
            &format!("{path}/bundle"),
            bundle_zip(&[("b.txt", b"b")]),
        )
        .await;
        assert_eq!(r.status(), StatusCode::TOO_MANY_REQUESTS);
        assert!(upload_link_html(r).await.contains("5 GB total"));
        assert_eq!(
            st.conn()
                .unwrap()
                .query_row("SELECT COUNT(*) FROM upload_receipts", [], |r| r
                    .get::<_, i64>(0))
                .unwrap(),
            1
        );
        upload_links_no_volunteer(&st);
        std::fs::remove_dir_all(&st.data_dir).unwrap();
    }
    #[tokio::test]
    async fn upload_links_migrate_hash_only_rows_and_preserve_old_urls_and_counts() {
        let mut st = pair_state();
        let path = st.data_dir.join("legacy.db");
        let old = rusqlite::Connection::open(&path).unwrap();
        old.execute_batch("CREATE TABLE upload_links(
            id INTEGER PRIMARY KEY, token_hash BLOB UNIQUE NOT NULL,
            discord_user_id TEXT NOT NULL, username TEXT NOT NULL,
            created INTEGER NOT NULL, expires INTEGER NOT NULL,
            bytes_used INTEGER NOT NULL DEFAULT 0, uploads_used INTEGER NOT NULL DEFAULT 0);
            CREATE TABLE upload_receipts(
            id INTEGER PRIMARY KEY AUTOINCREMENT, link_id INTEGER NOT NULL REFERENCES upload_links(id),
            discord_user_id TEXT NOT NULL, file_name TEXT NOT NULL, size INTEGER NOT NULL,
            kind TEXT NOT NULL, consent TEXT NOT NULL, created INTEGER NOT NULL);").unwrap();
        for token in ["old-first", "old-second"] {
            old.execute(
                "INSERT INTO upload_links(token_hash,discord_user_id,username,created,expires,bytes_used,uploads_used) VALUES(?1,'12345678901234567','legacy',1,2,100,1)",
                rusqlite::params![Sha256::digest(token.as_bytes()).as_slice()],
            ).unwrap();
        }
        old.execute("INSERT INTO upload_receipts(link_id,discord_user_id,file_name,size,kind,consent,created) VALUES(1,'12345678901234567','old.prt',100,'file','private',?1)", [db::now()]).unwrap();
        drop(old);
        // Reopening must not double-count migrated receipts.
        for _ in 0..2 {
            let c = db::open(&path).unwrap();
            assert_eq!(
                c.query_row("SELECT COUNT(*) FROM upload_link_uploads", [], |r| r
                    .get::<_, i64>(0))
                    .unwrap(),
                1
            );
            assert_eq!(
                c.query_row("SELECT SUM(bytes_used) FROM upload_links", [], |r| r
                    .get::<_, i64>(0))
                    .unwrap(),
                200
            );
        }
        Arc::get_mut(&mut st).unwrap().db = Mutex::new(db::open(&path).unwrap());
        assert_eq!(
            bot_call(&st, "/u/old-first", None, None).await.status(),
            StatusCode::OK
        );
        let r = upload_link_create(&st, "12345678901234567").await;
        assert_eq!(r.status(), StatusCode::OK);
        let current = pair_json(r).await;
        assert!(current["url"].as_str().unwrap().ends_with("/u/old-first"));
        assert_eq!(current["created"], false);
        assert_eq!(
            bot_call(&st, "/u/old-second", None, None).await.status(),
            StatusCode::OK
        );
        assert_eq!(
            pair_json(upload_link_create(&st, "12345678901234567").await).await,
            current
        );
        assert_eq!(
            upload_link_replace(&st, "12345678901234567").await.status(),
            StatusCode::CREATED
        );
        for token in ["old-first", "old-second"] {
            assert_eq!(
                bot_call(&st, &format!("/u/{token}"), None, None)
                    .await
                    .status(),
                StatusCode::GONE
            );
        }
        assert_eq!(
            st.conn()
                .unwrap()
                .query_row("SELECT SUM(bytes_used) FROM upload_links", [], |r| r
                    .get::<_, i64>(0))
                .unwrap(),
            200
        );
        std::fs::remove_dir_all(&st.data_dir).unwrap();
    }
    #[test]
    fn bundle_consent_migration_preserves_ownership_files_and_test_flags() {
        let path =
            std::env::temp_dir().join(format!("bundle-consent-{:032x}.db", rand::random::<u128>()));
        let c = db::open(&path).unwrap();
        db::create_volunteer(&c, "migration-helper", "migration-token").unwrap();
        c.execute_batch("PRAGMA foreign_keys=OFF;
          DROP TABLE bundles;
          CREATE TABLE bundles(
            id INTEGER PRIMARY KEY, volunteer_id INTEGER REFERENCES volunteers(id),
            original_name TEXT NOT NULL,size INTEGER NOT NULL,sha256 TEXT NOT NULL,
            created INTEGER NOT NULL,status TEXT NOT NULL CHECK(status IN ('unpacking','done','failed')),
            note TEXT NOT NULL DEFAULT '',summary TEXT NOT NULL DEFAULT '{}',extracted_size INTEGER NOT NULL DEFAULT 0,claimed_at INTEGER,
            link_id INTEGER REFERENCES upload_links(id),discord_user_id TEXT,
            consent TEXT NOT NULL DEFAULT 'private' CHECK(consent IN ('private','cc0')),
            CHECK((volunteer_id IS NOT NULL AND link_id IS NULL AND discord_user_id IS NULL AND consent='private')
              OR (volunteer_id IS NULL AND link_id IS NOT NULL AND discord_user_id IS NOT NULL)));
          CREATE INDEX bundles_volunteer ON bundles(volunteer_id,id);
          INSERT INTO bundles(id,volunteer_id,original_name,size,sha256,created,status) VALUES(1,1,'kept.zip',12,'zip',1,'done');
          INSERT INTO pairs(id,volunteer_id,source,program,native_ext,native_sha256,native_size,created,updated,bundle_id,note) VALUES(1,1,'portal','Creo','prt','part',3,1,1,1,'Internal test upload, not a submission.');
          INSERT INTO pair_files(pair_id,role,seq,name,ext,sha256,size) VALUES(1,'model',0,'part.prt','prt','part',3);").unwrap();
        drop(c);
        for _ in 0..2 {
            let c = db::open(&path).unwrap();
            c.execute("UPDATE bundles SET consent='cc0' WHERE id=1", [])
                .unwrap();
            assert_eq!(
                c.query_row("SELECT original_name FROM bundles WHERE id=1", [], |r| {
                    r.get::<_, String>(0)
                })
                .unwrap(),
                "kept.zip"
            );
            assert!(c
                .query_row("SELECT is_test FROM pairs WHERE id=1", [], |r| r
                    .get::<_, bool>(0))
                .unwrap());
            assert_eq!(
                c.query_row("SELECT COUNT(*) FROM pair_files WHERE pair_id=1", [], |r| r
                    .get::<_, i64>(0))
                    .unwrap(),
                1
            );
            assert!(c
                .execute("UPDATE bundles SET volunteer_id=NULL WHERE id=1", [])
                .is_err());
            assert!(c
                .execute("UPDATE bundles SET consent='invalid' WHERE id=1", [])
                .is_err());
            assert_eq!(
                c.query_row("SELECT COUNT(*) FROM pragma_foreign_key_check", [], |r| r
                    .get::<_, i64>(
                    0
                ))
                .unwrap(),
                0
            );
        }
        std::fs::remove_file(path).unwrap();
    }

    #[test]
    fn upload_links_migrate_existing_bundle_and_pair_foreign_keys() {
        let path =
            std::env::temp_dir().join(format!("link-migration-{:032x}.db", rand::random::<u128>()));
        let c = db::open(&path).unwrap();
        db::create_volunteer(&c, "old-volunteer", "old-token").unwrap();
        c.execute_batch("PRAGMA foreign_keys=OFF; DROP VIEW discord_storage;
          ALTER TABLE pairs DROP COLUMN link_id;
          DROP TABLE bundles;
          CREATE TABLE bundles(id INTEGER PRIMARY KEY,volunteer_id INTEGER NOT NULL REFERENCES volunteers(id),original_name TEXT NOT NULL,size INTEGER NOT NULL,sha256 TEXT NOT NULL,created INTEGER NOT NULL,status TEXT NOT NULL,note TEXT NOT NULL DEFAULT '',summary TEXT NOT NULL DEFAULT '{}',extracted_size INTEGER NOT NULL DEFAULT 0,claimed_at INTEGER);
          INSERT INTO bundles VALUES(1,1,'original.zip',10,'ziphash',1,'done','old note','{}',20,NULL);
          INSERT INTO pairs(id,volunteer_id,source,program,native_ext,native_sha256,native_size,created,updated,bundle_id) VALUES(1,1,'portal','Creo','prt','nativehash',20,1,1,1);
          INSERT INTO pair_files(pair_id,role,seq,name,ext,sha256,size) VALUES(1,'model',0,'part.prt','prt','modelhash',1);").unwrap();
        drop(c);
        for _ in 0..2 {
            let c = db::open(&path).unwrap();
            assert_eq!(
                c.query_row("SELECT original_name FROM bundles", [], |r| r
                    .get::<_, String>(0))
                    .unwrap(),
                "original.zip"
            );
            assert_eq!(
                c.query_row("SELECT bundle_id FROM pairs", [], |r| r.get::<_, i64>(0))
                    .unwrap(),
                1
            );
            assert_eq!(
                c.query_row("SELECT COUNT(*) FROM pair_files", [], |r| r
                    .get::<_, i64>(0))
                    .unwrap(),
                1
            );
            assert_eq!(
                c.query_row("SELECT COUNT(*) FROM pragma_foreign_key_check", [], |r| r
                    .get::<_, i64>(
                    0
                ))
                .unwrap(),
                0
            );
            assert_eq!(
                c.query_row("PRAGMA foreign_keys", [], |r| r.get::<_, i64>(0))
                    .unwrap(),
                1
            );
            assert_eq!(db::bytes_for(&c, 1).unwrap(), 30);
            // Volunteers choose private or public CC0 on the shared send page, so a volunteer bundle may be CC0.
            assert!(c.execute("INSERT INTO bundles(volunteer_id,original_name,size,sha256,created,status,consent) VALUES(1,'public.zip',1,'h',1,'done','cc0')",[]).is_ok());
            c.execute("DELETE FROM bundles WHERE original_name='public.zip'", [])
                .unwrap();
            assert!(c.execute("INSERT INTO bundles(original_name,size,sha256,created,status) VALUES('ownerless.zip',1,'h',1,'done')",[]).is_err());
        }
        std::fs::remove_file(path).unwrap();
    }

    #[tokio::test]
    async fn upload_links_have_their_own_allowance_and_bypass_the_dm_daily_limit() {
        let st = pair_state();
        let v = bot_volunteer(&st, "already-full", None, "");
        {
            let c = st.conn().unwrap();
            c.execute(
                "UPDATE volunteers SET discord_user_id='12345678901234567' WHERE id=?1",
                [v.id],
            )
            .unwrap();
            c.execute("INSERT INTO bundles(volunteer_id,original_name,size,sha256,created,status) VALUES(?1,'old.zip',?2,'h',0,'done')",rusqlite::params![v.id,MAX_BYTES_PER_VOLUNTEER]).unwrap();
        }
        let path = upload_link_path(&st).await;
        for i in 0..11 {
            let native = format!(r#"{{"format":"creo","version":"{i}"}}"#);
            assert_eq!(
                upload_link_files(&st, &path, &[("native", "part.prt", &native)], &[])
                    .await
                    .status(),
                StatusCode::OK
            );
        }
        let c = st.conn().unwrap();
        assert_eq!(db::volunteers(&c).unwrap().len(), 1);
        assert_eq!(db::bytes_for(&c, v.id).unwrap(), MAX_BYTES_PER_VOLUNTEER);
        assert_eq!(c.query_row("SELECT COUNT(*) FROM pairs WHERE volunteer_id IS NULL AND link_id=1 AND discord_user_id='12345678901234567'",[],|r|r.get::<_,i64>(0)).unwrap(),11);
        drop(c);
        std::fs::remove_dir_all(&st.data_dir).unwrap();
    }

    fn bundle_zip(files: &[(&str, &[u8])]) -> Vec<u8> {
        use std::io::{Cursor, Write};
        let mut zip = zip::ZipWriter::new(Cursor::new(Vec::new()));
        for (name, data) in files {
            zip.start_file(*name, zip::write::SimpleFileOptions::default())
                .unwrap();
            zip.write_all(data).unwrap();
        }
        zip.finish().unwrap().into_inner()
    }
    async fn bundle_upload(st: &Arc<AppState>, path: &str, zip: Vec<u8>) -> Response {
        let mut bytes=b"--pairs-boundary\r\nContent-Disposition: form-data; name=\"bundle\"; filename=\"training.zip\"\r\n\r\n".to_vec();
        bytes.extend(zip);
        bytes.extend(b"\r\n--pairs-boundary\r\nContent-Disposition: form-data; name=\"note\"\r\n\r\n<script>alert(1)</script>\r\n--pairs-boundary--\r\n");
        let chunks = bytes
            .chunks(97)
            .map(|c| Ok::<_, std::io::Error>(c.to_vec()))
            .collect::<Vec<_>>();
        pair_call(
            st,
            "POST",
            path,
            None,
            "multipart/form-data; boundary=pairs-boundary",
            axum::body::Body::from_stream(futures_util::stream::iter(chunks)),
        )
        .await
    }
    async fn bundle_finished(st: &AppState, id: i64) -> (String, serde_json::Value) {
        for _ in 0..500 {
            let (status, summary): (String, String) = st
                .conn()
                .unwrap()
                .query_row(
                    "SELECT status,summary FROM bundles WHERE id=?1",
                    [id],
                    |r| Ok((r.get(0)?, r.get(1)?)),
                )
                .unwrap();
            if status != "unpacking" {
                return (status, serde_json::from_str(&summary).unwrap());
            }
            tokio::time::sleep(std::time::Duration::from_millis(20)).await;
        }
        panic!("bundle background task did not finish");
    }
    fn bundle_copies() -> (Arc<AppState>, Arc<AppState>) {
        let mut one = pair_state();
        let state = Arc::get_mut(&mut one).unwrap();
        let path = state.data_dir.join("portal.db");
        state.db = Mutex::new(db::open(&path).unwrap());
        let mut two = crate::app_state(
            db::open(&path).unwrap(),
            state.data_dir.clone(),
            state.admin_token.clone(),
        )
        .unwrap();
        two.pair_inspector = Some(crate::pairs::fixture_inspect);
        (one, Arc::new(two))
    }
    fn pending_bundle(st: &AppState, vid: i64) -> Vec<u8> {
        let zip = bundle_zip(&[
            ("Part.prt", br#"{"format":"creo"}"#),
            ("Part.step", br#"{"format":"step"}"#),
            ("alone.txt", b"kept"),
        ]);
        st.conn().unwrap().execute("INSERT INTO bundles(id,volunteer_id,original_name,size,sha256,created,status) VALUES(1,?1,'training.zip',?2,?3,?4,'unpacking')",rusqlite::params![vid,zip.len() as i64,hex(&Sha256::digest(&zip)),db::now()]).unwrap();
        std::fs::create_dir_all(st.data_dir.join("bundles/1")).unwrap();
        std::fs::write(st.data_dir.join("bundles/1/bundle.zip"), &zip).unwrap();
        zip
    }
    #[tokio::test]
    async fn bundle_recovery_restarts_partial_files_pairs_and_reservation() {
        let (one, two) = bundle_copies();
        let v = bot_volunteer(&one, "restart-helper", None, "");
        let zip = pending_bundle(&one, v.id);
        std::fs::create_dir_all(one.data_dir.join("pairs/1")).unwrap();
        std::fs::write(one.data_dir.join("pairs/1/old-orphan"), b"old worker").unwrap();
        crate::pairs::test_process_bundle(&one, 1).unwrap();
        assert!(!one.data_dir.join("pairs/1/old-orphan").exists());
        let (_, before) = bundle_finished(&one, 1).await;
        assert_eq!(before["paired"].as_array().unwrap().len(), 2);
        let pair = before["paired"][0]["pair_id"].as_i64().unwrap();
        // Simulate a killed run after inserting a pair and reserving the whole budget.
        one.conn()
            .unwrap()
            .execute(
                "UPDATE bundles SET status='unpacking',claimed_at=?1,extracted_size=?2 WHERE id=1",
                rusqlite::params![db::now() - 3600, MAX_BYTES_PER_VOLUNTEER - zip.len() as i64],
            )
            .unwrap();
        std::fs::write(one.data_dir.join("bundles/1/files/partial"), b"partial").unwrap();
        std::fs::write(
            one.data_dir
                .join("pairs")
                .join(pair.to_string())
                .join("partial"),
            b"partial",
        )
        .unwrap();
        one.conn().unwrap().execute("INSERT INTO pair_files(pair_id,role,seq,name,ext,sha256,size) VALUES(?1,'model',0,'partial','prt','partial-hash',7)",[pair]).unwrap();
        // A file created before its pair transaction committed is tracked too.
        std::fs::create_dir_all(one.data_dir.join("pairs/999")).unwrap();
        std::fs::write(one.data_dir.join("pairs/999/partial"), b"partial").unwrap();
        std::fs::write(one.data_dir.join("bundles/1/pair-ids/999"), b"").unwrap();
        crate::pairs::test_recover_bundles(two.clone()).unwrap();
        // Both copies can scan the same expired row.
        crate::pairs::test_recover_bundles(one.clone()).unwrap();
        let (status, after) = bundle_finished(&two, 1).await;
        assert_eq!(status, "done", "{after}");
        assert_eq!(after["paired"].as_array().unwrap().len(), 2);
        assert_eq!(after["files"].as_array().unwrap().len(), 3);
        assert!(after["files"][2]["reason"]
            .as_str()
            .unwrap()
            .contains("paired"));
        assert!(!one.data_dir.join("bundles/1/files/partial").exists());
        assert!(!one
            .data_dir
            .join("pairs")
            .join(pair.to_string())
            .join("partial")
            .exists());
        assert!(!one.data_dir.join("pairs/999").exists());
        assert_eq!(
            std::fs::read(one.data_dir.join("bundles/1/bundle.zip")).unwrap(),
            zip
        );
        {
            let c = two.conn().unwrap();
            assert_eq!(
                c.query_row("SELECT COUNT(*) FROM pairs WHERE bundle_id=1", [], |r| r
                    .get::<_, i64>(0))
                    .unwrap(),
                2
            );
            assert_eq!(
                c.query_row("SELECT COUNT(*) FROM pair_files", [], |r| r
                    .get::<_, i64>(0))
                    .unwrap(),
                0
            );
            let (size, claim): (i64, Option<i64>) = c
                .query_row("SELECT extracted_size,claimed_at FROM bundles", [], |r| {
                    Ok((r.get(0)?, r.get(1)?))
                })
                .unwrap();
            assert_eq!(claim, None);
            assert_eq!(db::bytes_for(&c, v.id).unwrap(), zip.len() as i64 + size);
        }
        std::fs::remove_dir_all(&one.data_dir).unwrap();
    }
    #[tokio::test]
    async fn bundle_fresh_lease_is_not_recovered_or_processed() {
        let (one, two) = bundle_copies();
        let v = bot_volunteer(&one, "fresh-lease", None, "");
        pending_bundle(&one, v.id);
        let now = db::now();
        one.conn()
            .unwrap()
            .execute("UPDATE bundles SET claimed_at=?1 WHERE id=1", [now])
            .unwrap();
        std::fs::create_dir_all(one.data_dir.join("bundles/1/files")).unwrap();
        std::fs::write(one.data_dir.join("bundles/1/files/sentinel"), b"active").unwrap();
        crate::pairs::test_recover_bundles(two.clone()).unwrap();
        crate::pairs::test_process_bundle(&two, 1).unwrap();
        assert_eq!(
            std::fs::read(one.data_dir.join("bundles/1/files/sentinel")).unwrap(),
            b"active"
        );
        let row: (String, i64) = one
            .conn()
            .unwrap()
            .query_row("SELECT status,claimed_at FROM bundles", [], |r| {
                Ok((r.get(0)?, r.get(1)?))
            })
            .unwrap();
        assert_eq!(row, ("unpacking".into(), now));
        assert!(!one.data_dir.join("pairs").exists());
        std::fs::remove_dir_all(&one.data_dir).unwrap();
    }
    #[test]
    fn bundle_concurrent_copies_process_once_even_if_lease_expires() {
        use std::sync::{
            atomic::{AtomicUsize, Ordering},
            mpsc,
        };
        static INSPECTIONS: AtomicUsize = AtomicUsize::new(0);
        static BLOCK: Mutex<Option<(mpsc::Sender<()>, mpsc::Receiver<()>)>> = Mutex::new(None);
        fn inspector(
            prog: PathBuf,
            path: PathBuf,
            ext: String,
        ) -> Result<(String, Option<String>), crate::pairs::Error> {
            if ext == "prt" {
                INSPECTIONS.fetch_add(1, Ordering::SeqCst);
                let (entered, release) = BLOCK.lock().unwrap().take().unwrap();
                entered.send(()).unwrap();
                release
                    .recv_timeout(std::time::Duration::from_secs(10))
                    .unwrap();
            }
            crate::pairs::fixture_inspect(prog, path, ext)
        }
        let (mut one, mut two) = bundle_copies();
        Arc::get_mut(&mut one).unwrap().pair_inspector = Some(inspector);
        Arc::get_mut(&mut two).unwrap().pair_inspector = Some(inspector);
        let v = bot_volunteer(&one, "concurrent-bundle", None, "");
        pending_bundle(&one, v.id);
        let (entered, started) = mpsc::channel();
        let (release, finish) = mpsc::channel();
        *BLOCK.lock().unwrap() = Some((entered, finish));
        std::thread::scope(|scope| {
            let worker = scope.spawn(|| crate::pairs::test_process_bundle(&one, 1).unwrap());
            started
                .recv_timeout(std::time::Duration::from_secs(10))
                .unwrap();
            // A paused live worker must not be stolen even when its timestamp is stale.
            two.conn()
                .unwrap()
                .execute(
                    "UPDATE bundles SET claimed_at=?1 WHERE id=1",
                    [db::now() - 3600],
                )
                .unwrap();
            crate::pairs::test_process_bundle(&two, 1).unwrap();
            let deadline = std::time::Instant::now() + std::time::Duration::from_secs(5);
            loop {
                let claimed: i64 = two
                    .conn()
                    .unwrap()
                    .query_row("SELECT claimed_at FROM bundles WHERE id=1", [], |r| {
                        r.get(0)
                    })
                    .unwrap();
                if claimed >= db::now() - 1 {
                    break;
                }
                assert!(
                    std::time::Instant::now() < deadline,
                    "heartbeat did not renew the active worker's lease"
                );
                std::thread::sleep(std::time::Duration::from_millis(10));
            }
            release.send(()).unwrap();
            worker.join().unwrap();
        });
        assert_eq!(INSPECTIONS.load(Ordering::SeqCst), 1);
        // A later call for a completed bundle also does no work.
        crate::pairs::test_process_bundle(&two, 1).unwrap();
        assert_eq!(INSPECTIONS.load(Ordering::SeqCst), 1);
        let (status, summary): (String, String) = two
            .conn()
            .unwrap()
            .query_row("SELECT status,summary FROM bundles", [], |r| {
                Ok((r.get(0)?, r.get(1)?))
            })
            .unwrap();
        assert_eq!(status, "done");
        assert_eq!(
            serde_json::from_str::<serde_json::Value>(&summary).unwrap()["paired"]
                .as_array()
                .unwrap()
                .len(),
            2
        );
        assert_eq!(
            two.conn()
                .unwrap()
                .query_row("SELECT COUNT(*) FROM pairs", [], |r| r.get::<_, i64>(0))
                .unwrap(),
            2
        );
        std::fs::remove_dir_all(&one.data_dir).unwrap();
    }

    #[tokio::test]
    async fn bundles_stream_pair_keep_download_and_account_storage() {
        let st = pair_state();
        let v = bot_volunteer(&st, "bundle-helper", None, "");
        let path = format!("/v/{}/files/bundle", v.token);
        let zip = bundle_zip(&[
            (
                "one/Bracket.f3z",
                br#"{"format":"f3d","version":"drawing"}"#,
            ),
            ("one/Bracket.f3d", b"model"),
            ("one/Bracket-Sheet1.dxf", b"SECTION"),
            ("one/Bracket.pdf", b"%PDF-1"),
            ("two/Base.dwg", b"AC1024drawing"),
            ("two/Base.ipt", b"model"),
            ("two/Base_2.dxf", b"SECTION"),
            ("Pin.prt.3", br#"{"format":"creo"}"#),
            ("exports/PIN.step", br#"{"format":"step"}"#),
            ("<lone>.txt", b"keep"),
            ("__MACOSX/junk", b"skip"),
        ]);
        let zip_size = zip.len() as i64;
        assert_eq!(
            bundle_upload(&st, &path, zip.clone()).await.status(),
            StatusCode::SEE_OTHER
        );
        let (status, summary) = bundle_finished(&st, 1).await;
        assert_eq!(status, "done", "{summary}");
        assert_eq!(summary["paired"].as_array().unwrap().len(), 4);
        assert_eq!(summary["files"].as_array().unwrap().len(), 10);
        assert!(summary["files"][9]["reason"]
            .as_str()
            .unwrap()
            .contains("paired"));
        assert_eq!(
            std::fs::read(st.data_dir.join("bundles/1/bundle.zip")).unwrap(),
            zip
        );
        {
            let c = st.conn().unwrap();
            let (count, extras): (i64, i64) = c
                .query_row(
                    "SELECT COUNT(*),(SELECT COUNT(*) FROM pair_files) FROM pairs WHERE bundle_id=1",
                    [],
                    |r| Ok((r.get(0)?, r.get(1)?)),
                )
                .unwrap();
            assert_eq!((count, extras), (4, 5));
            let size: i64 = c
                .query_row("SELECT extracted_size FROM bundles", [], |r| r.get(0))
                .unwrap();
            assert_eq!(db::bytes_for(&c, v.id).unwrap(), zip_size + size);
            let html = crate::pairs::admin_html(&st, &c).unwrap();
            assert!(html.contains("&lt;script&gt;") && html.contains("&lt;lone&gt;"));
            assert!(!html.contains("<script>alert"));
        }
        for (path, expected) in [
            (format!("/v/{}/bundles/1/9", v.token), StatusCode::OK),
            (
                format!("/admin/{}/bundles/1/zip", st.admin_token),
                StatusCode::OK,
            ),
            ("/admin/wrong/bundles/1/zip".into(), StatusCode::NOT_FOUND),
        ] {
            assert_eq!(bot_call(&st, &path, None, None).await.status(), expected);
        }
        let other = bot_volunteer(&st, "other-helper", None, "");
        assert_eq!(
            bot_call(
                &st,
                &format!("/v/{}/bundles/1/zip", other.token),
                None,
                None
            )
            .await
            .status(),
            StatusCode::NOT_FOUND
        );
        assert_eq!(
            bundle_upload(&st, &path, b"not zip".to_vec())
                .await
                .status(),
            StatusCode::BAD_REQUEST
        );
        let unsafe_zip = bundle_zip(&[("../evil", b"evil")]);
        assert_eq!(
            bundle_upload(&st, &path, unsafe_zip.clone()).await.status(),
            StatusCode::SEE_OTHER
        );
        assert_eq!(bundle_finished(&st, 2).await.0, "failed");
        assert_eq!(
            std::fs::read(st.data_dir.join("bundles/2/bundle.zip")).unwrap(),
            unsafe_zip
        );
        st.conn()
            .unwrap()
            .execute(
                "UPDATE bundles SET extracted_size=?1 WHERE id=1",
                [MAX_BYTES_PER_VOLUNTEER],
            )
            .unwrap();
        assert_eq!(
            bundle_upload(&st, &path, zip).await.status(),
            StatusCode::BAD_REQUEST
        );
        std::fs::remove_dir_all(&st.data_dir).unwrap();
    }
    #[tokio::test]
    async fn bundle_upload_checks_file_cap_and_quota_after_streaming() {
        use axum::extract::FromRequest;
        let st = pair_state();
        let v = bot_volunteer(&st, "bundle-limits", None, "");
        let body=b"--pairs-boundary\r\nContent-Disposition: form-data; name=\"bundle\"; filename=\"a.zip\"\r\n\r\nPK\x03\x04larger-than-cap\r\n--pairs-boundary--\r\n".to_vec();
        let req = axum::http::Request::builder()
            .header(
                header::CONTENT_TYPE,
                "multipart/form-data; boundary=pairs-boundary",
            )
            .body(axum::body::Body::from(body))
            .unwrap();
        let mp = Multipart::from_request(req, &()).await.unwrap();
        let error = crate::pairs::test_bundle_receive(&st, mp, v.id, 8)
            .await
            .err()
            .unwrap()
            .into_response();
        assert_eq!(error.status(), StatusCode::PAYLOAD_TOO_LARGE);
        assert_eq!(
            std::fs::read_dir(st.data_dir.join("bundles"))
                .unwrap()
                .count(),
            0
        );
        // Change usage after the ZIP field, before the final boundary: the commit must recheck.
        let mut bytes=b"--pairs-boundary\r\nContent-Disposition: form-data; name=\"bundle\"; filename=\"a.zip\"\r\n\r\n".to_vec();
        bytes.extend(bundle_zip(&[("one.txt", b"kept")]));
        bytes.extend(
            b"\r\n--pairs-boundary\r\nContent-Disposition: form-data; name=\"note\"\r\n\r\n",
        );
        let next = st.clone();
        let chunks = futures_util::stream::iter([Ok::<_, std::io::Error>(bytes)]);
        let tail = futures_util::stream::once(async move {
            next.conn().unwrap().execute("INSERT INTO bundles(volunteer_id,original_name,size,sha256,created,status) VALUES(?1,'other.zip',?2,'hash',0,'done')",rusqlite::params![v.id,MAX_BYTES_PER_VOLUNTEER]).unwrap();
            Ok::<_, std::io::Error>(b"note\r\n--pairs-boundary--\r\n".to_vec())
        });
        use futures_util::StreamExt;
        let req = axum::http::Request::builder()
            .header(
                header::CONTENT_TYPE,
                "multipart/form-data; boundary=pairs-boundary",
            )
            .body(axum::body::Body::from_stream(chunks.chain(tail)))
            .unwrap();
        let mp = Multipart::from_request(req, &()).await.unwrap();
        assert_eq!(
            crate::pairs::test_bundle_receive(&st, mp, v.id, 10000)
                .await
                .err()
                .unwrap()
                .into_response()
                .status(),
            StatusCode::BAD_REQUEST
        );
        assert_eq!(
            std::fs::read_dir(st.data_dir.join("bundles"))
                .unwrap()
                .count(),
            0
        );
        std::fs::remove_dir_all(&st.data_dir).unwrap();
    }

    #[tokio::test]
    async fn bundle_route_streams_past_single_pair_body_limit_and_bot_guard() {
        let st = pair_state();
        let v = bot_volunteer(&st, "bundle-bot", None, "");
        st.conn()
            .unwrap()
            .execute(
                "UPDATE volunteers SET discord_user_id='12345678901234567' WHERE id=?1",
                [v.id],
            )
            .unwrap();
        assert_eq!(
            pair_call(
                &st,
                "POST",
                "/api/bot/pairs/bundle",
                None,
                "multipart/form-data; boundary=pairs-boundary",
                axum::body::Body::empty()
            )
            .await
            .status(),
            StatusCode::NOT_FOUND
        );
        let head=b"--pairs-boundary\r\nContent-Disposition: form-data; name=\"discord_user_id\"\r\n\r\n12345678901234567\r\n--pairs-boundary\r\nContent-Disposition: form-data; name=\"bundle\"; filename=\"large.zip\"\r\n\r\nPK\x03\x04".to_vec();
        let data_dir = st.data_dir.clone();
        let chunks = futures_util::stream::iter(
            std::iter::once(Ok::<_, std::io::Error>(head))
                .chain((0..101).map(|_| Ok(vec![0u8; 1024 * 1024]))),
        );
        let tail = futures_util::stream::once(async move {
            // Before sending the closing boundary, bytes must already be on disk.
            let incoming = std::fs::read_dir(data_dir.join("bundles"))
                .unwrap()
                .filter_map(Result::ok)
                .find(|e| e.file_name().to_string_lossy().starts_with(".incoming-"))
                .unwrap();
            assert!(
                std::fs::metadata(incoming.path().join("bundle.zip"))
                    .unwrap()
                    .len()
                    > 90 * 1024 * 1024
            );
            Ok::<_, std::io::Error>(b"\r\n--pairs-boundary--\r\n".to_vec())
        });
        use futures_util::StreamExt;
        let r = pair_call(
            &st,
            "POST",
            "/api/bot/pairs/bundle",
            Some("bot-secret"),
            "multipart/form-data; boundary=pairs-boundary",
            axum::body::Body::from_stream(chunks.chain(tail)),
        )
        .await;
        assert_eq!(r.status(), StatusCode::ACCEPTED);
        assert_eq!(bundle_finished(&st, 1).await.0, "failed");
        assert!(
            std::fs::metadata(st.data_dir.join("bundles/1/bundle.zip"))
                .unwrap()
                .len()
                > 100 * 1024 * 1024
        );
        std::fs::remove_dir_all(&st.data_dir).unwrap();
    }

    #[test]
    fn bundle_schema_migrates_old_pairs_without_double_counting() {
        let path =
            std::env::temp_dir().join(format!("bundle-migrate-{:032x}.db", rand::random::<u128>()));
        let c = db::open(&path).unwrap();
        db::create_volunteer(&c, "bundle-migrate", "token").unwrap();
        c.execute_batch("DROP VIEW discord_storage; ALTER TABLE pairs DROP COLUMN bundle_id;
            DROP TABLE bundles;
            INSERT INTO pairs(volunteer_id,source,program,native_ext,native_sha256,native_size,created,updated)
            VALUES(1,'portal','Creo','prt','hash',100,0,0);").unwrap();
        drop(c);
        let c = db::open(&path).unwrap();
        assert_eq!(db::bytes_for(&c, 1).unwrap(), 100);
        let bundle: Option<i64> = c
            .query_row("SELECT bundle_id FROM pairs", [], |r| r.get(0))
            .unwrap();
        assert_eq!(bundle, None);
        c.execute_batch("INSERT INTO bundles(id,volunteer_id,original_name,size,sha256,created,status,extracted_size) VALUES(1,1,'zip',200,'ziphash',0,'done',100);
            UPDATE pairs SET bundle_id=1;").unwrap();
        assert_eq!(db::bytes_for(&c, 1).unwrap(), 300);
        c.execute_batch("ALTER TABLE bundles DROP COLUMN claimed_at")
            .unwrap();
        drop(c);
        let c = db::open(&path).unwrap();
        assert_eq!(db::bytes_for(&c, 1).unwrap(), 300);
        assert_eq!(
            c.query_row("SELECT claimed_at FROM bundles", [], |r| r
                .get::<_, Option<i64>>(0))
                .unwrap(),
            None
        );
        drop(c);
        std::fs::remove_file(path).unwrap();
    }

    fn pair_body(files: &[(&str, &str, &str)], fields: &[(&str, &str)]) -> String {
        let mut body = String::new();
        for (name, filename, content) in files {
            body.push_str(&format!("--pairs-boundary\r\nContent-Disposition: form-data; name=\"{name}\"; filename=\"{filename}\"\r\n\r\n{content}\r\n"));
        }
        for (name, content) in fields {
            body.push_str(&format!("--pairs-boundary\r\nContent-Disposition: form-data; name=\"{name}\"\r\n\r\n{content}\r\n"));
        }
        body.push_str("--pairs-boundary--\r\n");
        body
    }

    async fn owner_call(st: &Arc<AppState>, path: &str, login: Option<&str>) -> Response {
        use tower::ServiceExt;
        let mut req = axum::http::Request::get(path);
        if let Some(login) = login {
            req = req.header("Tailscale-User-Login", login);
        }
        router(st.clone())
            .oneshot(req.body(axum::body::Body::empty()).unwrap())
            .await
            .unwrap()
    }

    async fn owner_text(r: Response) -> String {
        String::from_utf8(
            axum::body::to_bytes(r.into_body(), 2_000_000)
                .await
                .unwrap()
                .to_vec(),
        )
        .unwrap()
    }

    #[tokio::test]
    async fn fusion_hidden_body_note_is_stored_and_shown_on_pages_and_card() {
        use tower::ServiceExt;
        let st = owner_state();
        let v = bot_volunteer(&st, "fusion-hidden-helper", None, "fusion");
        let response = upload_link_files(
            &st,
            &format!("/v/{}", v.token),
            &[("native", "part.f3d", r#"{"format":"f3d"}"#)],
            &[],
        )
        .await;
        assert_eq!(response.status(), StatusCode::SEE_OTHER);
        let note = "1 hidden bodies in your design, so they aren't in its STEP (Fusion's STEP export skips hidden bodies)";
        let reason =
            format!("reads the same as its STEP reference (bodies, faces, volume, box). {note}");
        let report = serde_json::json!({"status":"pass","reason":reason,"cadmpeg_rev":"test","metrics":{"native_bodies":2,"step_bodies":1},"losses":[]}).to_string();
        assert_eq!(
            bot_call(
                &st,
                "/api/check/pairs/1/status",
                Some("check-secret"),
                Some(&report)
            )
            .await
            .status(),
            StatusCode::NO_CONTENT
        );
        let card =
            pair_json(bot_call(&st, "/api/bot/pairs/1", Some("bot-secret"), None).await).await;
        assert_eq!(card["reason"], reason);
        assert_eq!(card["status"], "pass");
        assert!(crate::pairs::admin_html(&st, &*st.conn().unwrap())
            .unwrap()
            .contains(&esc(note)));
        assert!(
            owner_text(owner_call(&st, "/owner/pairs/1", Some("raykholo@github")).await)
                .await
                .contains(&esc(note))
        );
        let signin = router(st.clone())
            .oneshot(
                axum::http::Request::get(format!("/v/{}/files", v.token))
                    .header(header::ACCEPT, "text/html")
                    .body(axum::body::Body::empty())
                    .unwrap(),
            )
            .await
            .unwrap();
        let cookie = signin.headers()[header::SET_COOKIE]
            .to_str()
            .unwrap()
            .split(';')
            .next()
            .unwrap();
        let page = router(st.clone())
            .oneshot(
                axum::http::Request::get("/me/files")
                    .header(header::COOKIE, cookie)
                    .body(axum::body::Body::empty())
                    .unwrap(),
            )
            .await
            .unwrap();
        assert_eq!(page.status(), StatusCode::OK);
        assert!(owner_text(page).await.contains(&esc(note)));
        // Bearer upload receipts use a different query from the volunteer's file list.
        let link = upload_link_path(&st).await;
        // Bearer uploads render their receipt directly; volunteer uploads redirect.
        let receipt = upload_link_files(
            &st,
            &link,
            &[(
                "native",
                "linked.f3d",
                r#"{"format":"f3d","version":"linked"}"#,
            )],
            &[],
        )
        .await;
        assert_eq!(receipt.status(), StatusCode::OK);
        assert!(upload_link_html(receipt).await.contains("linked.f3d"));
        assert_eq!(
            bot_call(
                &st,
                "/api/check/pairs/2/status",
                Some("check-secret"),
                Some(&report)
            )
            .await
            .status(),
            StatusCode::NO_CONTENT
        );
        let page = bot_call(&st, &link, None, None).await;
        assert_eq!(page.status(), StatusCode::OK);
        assert!(owner_text(page).await.contains(&esc(note)));
        std::fs::remove_dir_all(&st.data_dir).unwrap();
    }

    #[tokio::test]
    async fn fusion_pair_failures_are_requeued_by_remeasure_and_recheck() {
        let st = pair_state();
        let v = bot_volunteer(&st, "fusion-recheck-helper", None, "fusion");
        for (id, program, status) in [
            (1, "Fusion", "partial"),
            (2, "Inventor", "partial"),
            (3, "Fusion", "checked"),
            (4, "Fusion", "fail"),
        ] {
            owner_seed(&st, id, status, program, "private");
            st.conn().unwrap().execute("UPDATE pairs SET native_ext='f3d',native_name='F10e.f3d',source='portal',discord_user_id=NULL,volunteer_id=?2,step_sha256=CASE WHEN id=4 THEN NULL ELSE 'step' END,step_size=CASE WHEN id=4 THEN NULL ELSE 4 END WHERE id=?1",
                rusqlite::params![id, v.id]).unwrap();
        }
        let status = || {
            st.conn()
                .unwrap()
                .query_row("SELECT status FROM pairs WHERE id=1", [], |r| {
                    r.get::<_, String>(0)
                })
                .unwrap()
        };
        assert!(remeasure(&st, Some(v.id), Some("F01"), false)
            .await
            .unwrap()
            .iter()
            .all(|s| !s.contains("Fusion pair")));
        let dry = remeasure(&st, Some(v.id), Some("F10"), true).await.unwrap();
        assert!(dry
            .iter()
            .any(|s| s.contains("Fusion pair #1") && s.contains("dry-run")));
        assert_eq!(status(), "partial");
        let live = remeasure(&st, Some(v.id), Some("F10"), false)
            .await
            .unwrap();
        assert!(live.iter().any(|s| s.contains("Fusion pair #1")));
        assert_eq!(status(), "new");
        st.conn()
            .unwrap()
            .execute("UPDATE pairs SET status='partial' WHERE id=1", [])
            .unwrap();
        assert!(recheck(&*st.conn().unwrap(), &st.content(), Some(v.id))
            .unwrap()
            .iter()
            .any(|s| s.contains("Fusion pair #1")));
        assert_eq!(status(), "new");
        for (id, expected) in [(2, "partial"), (3, "checked"), (4, "fail")] {
            assert_eq!(
                st.conn()
                    .unwrap()
                    .query_row("SELECT status FROM pairs WHERE id=?1", [id], |r| r
                        .get::<_, String>(0))
                    .unwrap(),
                expected
            );
        }
        std::fs::remove_dir_all(&st.data_dir).unwrap();
    }

    fn owner_state() -> Arc<AppState> {
        let mut st = pair_state();
        Arc::get_mut(&mut st).unwrap().owner_logins = vec!["raykholo@github".into()];
        st
    }

    fn owner_seed(st: &AppState, id: i64, status: &str, program: &str, consent: &str) {
        st.conn().unwrap().execute(
            "INSERT INTO pairs(id,discord_user_id,source,program,version,native_ext,native_sha256,native_size,consent,status,note,created,updated,native_name,metrics,reason) VALUES(?1,'12345678901234567','discord',?2,'v<1>','ipt',?3,6,?4,?5,'<script>note</script>',?1,?1,'part<&>.ipt','{\"faces\":12}','reason <&>')",
            rusqlite::params![id,program,format!("hash-{id}"),consent,status],
        ).unwrap();
    }

    #[tokio::test]
    async fn owner_gate_requires_only_allowlisted_tailscale_identity() {
        use tower::ServiceExt;
        let mut st = owner_state();
        for path in [
            "/owner/pairs",
            "/owner/pairs/1",
            "/owner/pairs/1/native",
            "/owner/pairs/1/preview",
            "/owner/bundles/1/zip",
        ] {
            for login in [None, Some("other@github"), Some("")] {
                assert_eq!(
                    owner_call(&st, path, login).await.status(),
                    StatusCode::NOT_FOUND
                );
            }
        }
        assert_eq!(
            owner_call(&st, "/owner/pairs", Some("raykholo@github"))
                .await
                .status(),
            StatusCode::OK
        );
        let req = axum::http::Request::get("/owner/pairs")
            .header("Tailscale-User-Name", "raykholo@github")
            .header("X-Forwarded-User", "raykholo@github")
            .header(header::AUTHORIZATION, "Bearer bot-secret")
            .body(axum::body::Body::empty())
            .unwrap();
        assert_eq!(
            router(st.clone()).oneshot(req).await.unwrap().status(),
            StatusCode::NOT_FOUND
        );
        let req = axum::http::Request::get("/owner/pairs")
            .header("Tailscale-User-Login", "raykholo@github")
            .header("Tailscale-User-Login", "other@github")
            .body(axum::body::Body::empty())
            .unwrap();
        assert_eq!(
            router(st.clone()).oneshot(req).await.unwrap().status(),
            StatusCode::NOT_FOUND
        );
        Arc::get_mut(&mut st).unwrap().owner_logins.clear();
        assert_eq!(
            owner_call(&st, "/owner/pairs", Some("raykholo@github"))
                .await
                .status(),
            StatusCode::NOT_FOUND
        );
        std::fs::remove_dir_all(&st.data_dir).unwrap();
    }

    #[tokio::test]
    async fn owner_page_downloads_preview_and_bot_view_url() {
        let st = owner_state();
        owner_seed(&st, 1, "pass", "Inventor", "private");
        let v = bot_volunteer(
            &st,
            "owner-test",
            Some("12345678901234567"),
            "inventor-2025",
        );
        {
            let c = st.conn().unwrap();
            c.execute(
                "UPDATE volunteers SET discord_username='<b>drafter</b>' WHERE id=?1",
                [v.id],
            )
            .unwrap();
            // The page uses the same identity fields as bot rows (a portal handle here).
            c.execute("UPDATE pairs SET source='portal',volunteer_id=?1,discord_user_id=NULL,step_sha256='step',step_size=4 WHERE id=1", [v.id]).unwrap();
            c.execute("INSERT INTO bundles(id,volunteer_id,original_name,size,sha256,created,status,summary) VALUES(1,?1,'bundle<&>.zip',3,'zip',1,'done','{\"files\":[{\"name\":\"part<&>.ipt\",\"reason\":\"kept\"}]}')", [v.id]).unwrap();
            c.execute("UPDATE pairs SET bundle_id=1 WHERE id=1", [])
                .unwrap();
            for (role, name, ext) in [
                ("model", "model.ipt", "ipt"),
                ("sheet", "sheet.dxf", "dxf"),
                ("pdf", "sheet.pdf", "pdf"),
            ] {
                c.execute("INSERT INTO pair_files(pair_id,role,seq,name,ext,sha256,size) VALUES(1,?1,0,?2,?3,'extra',5)", rusqlite::params![role,name,ext]).unwrap();
            }
        }
        for (path, bytes) in [
            ("pairs/1/native.ipt", "native"),
            ("pairs/1/step.step", "step"),
            ("pairs/1/models/model.ipt", "model"),
            ("pairs/1/sheets/sheet.dxf", "sheet"),
            ("pairs/1/sheet.pdf", "pdf"),
            ("bundles/1/bundle.zip", "zip"),
            ("bundles/1/files/0", "entry"),
        ] {
            let path = st.data_dir.join(path);
            std::fs::create_dir_all(path.parent().unwrap()).unwrap();
            std::fs::write(path, bytes).unwrap();
        }
        let page = owner_call(&st, "/owner/pairs/1", Some("raykholo@github")).await;
        assert_eq!(page.status(), StatusCode::OK);
        assert_eq!(page.headers()[header::CACHE_CONTROL], "no-store");
        let html = owner_text(page).await;
        for expected in [
            "&lt;b&gt;drafter&lt;/b&gt;",
            "&lt;script&gt;note&lt;/script&gt;",
            "v&lt;1&gt;",
            "part&lt;&amp;&gt;.ipt",
            "reason &lt;&amp;&gt;",
            "Checker metrics",
            "faces",
            "Bundle 1",
            "1 file",
            "/owner/pairs/1/sheet-1",
            "/owner/bundles/1/zip",
        ] {
            assert!(html.contains(expected), "missing {expected}");
        }
        assert!(!html.contains("<script>note"));
        assert!(!html.contains(&st.admin_token));
        for (path, bytes) in [
            ("pairs/1/native", "native"),
            ("pairs/1/step", "step"),
            ("pairs/1/model-1", "model"),
            ("pairs/1/sheet-1", "sheet"),
            ("pairs/1/pdf", "pdf"),
            ("bundles/1/zip", "zip"),
            ("bundles/1/0", "entry"),
        ] {
            let r = owner_call(&st, &format!("/owner/{path}"), Some("raykholo@github")).await;
            assert_eq!(r.status(), StatusCode::OK, "{path}");
            assert!(r.headers()[header::CONTENT_DISPOSITION]
                .to_str()
                .unwrap()
                .starts_with("attachment; filename=\""));
            assert_eq!(r.headers()[header::CACHE_CONTROL], "no-store");
            assert_eq!(owner_text(r).await, bytes);
        }
        assert_eq!(
            owner_call(&st, "/owner/pairs/1/preview", Some("raykholo@github"))
                .await
                .status(),
            StatusCode::NOT_FOUND
        );
        std::fs::write(st.data_dir.join("pairs/1/preview.png"), b"existing PNG").unwrap();
        let r = owner_call(&st, "/owner/pairs/1/preview", Some("raykholo@github")).await;
        assert_eq!(r.headers()[header::CONTENT_TYPE], "image/png");
        assert_eq!(owner_text(r).await, "existing PNG");
        let html =
            owner_text(owner_call(&st, "/owner/pairs/1", Some("raykholo@github")).await).await;
        assert!(html.contains("src=\"/owner/pairs/1/preview\""));
        let r = pair_call(
            &st,
            "GET",
            "/api/bot/pairs",
            Some("bot-secret"),
            "",
            axum::body::Body::empty(),
        )
        .await;
        let rows = pair_json(r).await;
        assert_eq!(
            rows["pairs"][0]["view_url"],
            format!("{}/owner/pairs/1", crate::admin_base_url())
        );
        std::fs::remove_dir_all(&st.data_dir).unwrap();
    }

    #[tokio::test]
    async fn owner_dashboard_filters_and_pages_newest_first() {
        let st = owner_state();
        for id in 1..=52 {
            owner_seed(&st, id, "new", "Inventor", "private");
        }
        owner_seed(&st, 53, "pass", "Fusion", "cc0");
        let html = owner_text(owner_call(&st, "/owner/pairs", Some("raykholo@github")).await).await;
        assert!(
            html.find("href=\"/owner/pairs/53\"").unwrap()
                < html.find("href=\"/owner/pairs/52\"").unwrap()
        );
        assert!(!html.contains("href=\"/owner/pairs/3\""));
        assert!(html.contains("Next"));
        let html =
            owner_text(owner_call(&st, "/owner/pairs?page=2", Some("raykholo@github")).await).await;
        assert!(html.contains("href=\"/owner/pairs/1\""));
        assert!(!html.contains("href=\"/owner/pairs/4\""));
        assert!(html.contains("Previous"));
        for query in [
            "status=pass",
            "program=Fusion",
            "consent=cc0",
            "status=pass&program=Fusion&consent=cc0&route=discord",
        ] {
            let html = owner_text(
                owner_call(
                    &st,
                    &format!("/owner/pairs?{query}"),
                    Some("raykholo@github"),
                )
                .await,
            )
            .await;
            assert!(html.contains("href=\"/owner/pairs/53\""));
            assert!(!html.contains("href=\"/owner/pairs/52\""));
        }
        for query in [
            "route=portal",
            "route=bundle",
            "route=link",
            "status=fail",
            "program=Inventor&consent=cc0",
        ] {
            let html = owner_text(
                owner_call(
                    &st,
                    &format!("/owner/pairs?{query}"),
                    Some("raykholo@github"),
                )
                .await,
            )
            .await;
            assert!(html.contains("0 submissions"));
        }
        let html = owner_text(
            owner_call(
                &st,
                "/owner/pairs?program=Inventor&page=2",
                Some("raykholo@github"),
            )
            .await,
        )
        .await;
        assert!(html.contains("program=Inventor&amp;page=1"));
        std::fs::remove_dir_all(&st.data_dir).unwrap();
    }

    #[tokio::test]
    async fn upload_links_open_oauth_state_session_and_mock_callback() {
        use crate::pairs::open::*;
        use axum::http::HeaderMap;
        let st = pair_state();
        let now = db::now();
        let state = seal(&st, "state", serde_json::json!("nonce"), now + 600);
        assert!(valid_state(&st, &state, "nonce", now));
        assert!(!valid_state(&st, &state, "wrong", now));
        assert!(!valid_state(&st, &state, "nonce", now + 600));
        assert!(unseal(&st, "session", &state, now).is_none());
        assert!(unseal(&st, "state", &(state.clone() + "x"), now).is_none());
        let listener = tokio::net::TcpListener::bind("127.0.0.1:0").await.unwrap();
        let addr = listener.local_addr().unwrap();
        let app = axum::Router::new()
            .route(
                "/token",
                axum::routing::post(|body: String| async move {
                    assert!(body.contains("grant_type=authorization_code"));
                    assert!(body.contains("client_secret=secret"));
                    assert!(body.contains("code=code"));
                    axum::Json(serde_json::json!({"access_token":"test-token"}))
                }),
            )
            .route(
                "/user",
                axum::routing::get(|headers: HeaderMap| async move {
                    assert_eq!(headers[header::AUTHORIZATION], "Bearer test-token");
                    axum::Json(serde_json::json!({"id":"12345678901234567","username":"designer"}))
                }),
            );
        let server = tokio::spawn(async move {
            axum::serve(listener, app).await.unwrap();
        });
        let conf = Config {
            client_id: "client".into(),
            secret: Some("secret".into()),
            token_url: format!("http://{addr}/token"),
            user_url: format!("http://{addr}/user"),
        };
        st.conn().unwrap().execute_batch("CREATE TABLE IF NOT EXISTS upload_oauth_states(state TEXT PRIMARY KEY, expires INTEGER NOT NULL)").unwrap();
        st.conn()
            .unwrap()
            .execute(
                "INSERT INTO upload_oauth_states VALUES('nonce',?1)",
                [now + 600],
            )
            .unwrap();
        let mut headers = HeaderMap::new();
        headers.insert(
            header::COOKIE,
            format!("__Host-fx_upload_state={state}").parse().unwrap(),
        );
        let response = callback_with(
            &st,
            headers.clone(),
            Callback {
                code: Some("code".into()),
                state: Some("nonce".into()),
            },
            &conf,
        )
        .await
        .unwrap();
        assert!(response.status().is_redirection());
        let cookies: Vec<_> = response
            .headers()
            .get_all(header::SET_COOKIE)
            .iter()
            .map(|v| v.to_str().unwrap())
            .collect();
        assert_eq!(cookies.len(), 2);
        let session = cookies[0];
        for flag in [
            "HttpOnly",
            "Secure",
            "SameSite=Lax",
            "Max-Age=604800",
            "Path=/",
        ] {
            assert!(session.contains(flag));
        }
        let token = session
            .split(';')
            .next()
            .unwrap()
            .split_once('=')
            .unwrap()
            .1;
        let value = unseal(&st, "session", token, now).unwrap();
        assert_eq!(value["id"], "12345678901234567");
        assert!(unseal(&st, "session", token, now + 7 * 86400 + 1).is_none());
        assert!(callback_with(
            &st,
            headers,
            Callback {
                code: Some("code".into()),
                state: Some("nonce".into())
            },
            &conf
        )
        .await
        .is_err());
        server.abort();
        std::fs::remove_dir_all(&st.data_dir).unwrap();
    }

    #[tokio::test]
    async fn upload_links_open_secret_appears_without_restart_and_account_limit() {
        use crate::pairs::open::*;
        use axum::http::HeaderMap;
        let st = pair_state();
        let path = st.data_dir.join("client-secret");
        let missing = Config::read(&path, "client".into());
        assert!(!missing.open());
        let response = page_with(&st, HeaderMap::new(), &missing);
        assert_eq!(response.status(), StatusCode::OK);
        assert!(upload_link_html(response)
            .await
            .contains("Uploads here are not open yet"));
        std::fs::write(&path, "secret\n").unwrap();
        let present = Config::read(&path, "client".into());
        assert!(present.open());
        assert!(upload_link_html(page_with(&st, HeaderMap::new(), &present))
            .await
            .contains("Sign in with Discord"));
        std::fs::remove_file(&path).unwrap();
        assert!(!Config::read(&path, "client".into()).open());
        for _ in 0..5 {
            claim(&st, "12345678901234567", 10000).unwrap();
        }
        assert_eq!(
            claim(&st, "12345678901234567", 10000).unwrap_err().0,
            StatusCode::TOO_MANY_REQUESTS
        );
        claim(&st, "22345678901234567", 10000).unwrap();
        claim(&st, "12345678901234567", 13600).unwrap();
        for ext in ["ipt", "f3d", "step", "stp", "zip"] {
            assert!(allowed(ext));
        }
        for ext in ["exe", "txt", "js"] {
            assert!(!allowed(ext));
        }
        assert_eq!(crate::pairs::MAX_PAIR_BYTES, 500_000_000);
        std::fs::remove_dir_all(&st.data_dir).unwrap();
    }

    #[tokio::test]
    async fn upload_links_open_submission_is_private_and_credited_to_discord() {
        use crate::pairs::open::*;
        use axum::http::HeaderMap;
        use tower::ServiceExt;
        let st = pair_state();
        let conf = Arc::new(Config {
            client_id: "client".into(),
            secret: Some("secret".into()),
            token_url: String::new(),
            user_url: String::new(),
        });
        let handler_conf = conf.clone();
        let handler_st = st.clone();
        let base = axum::Router::new().route(
            "/upload",
            axum::routing::post(
                move |headers: HeaderMap,
                      mp: Result<
                    axum::extract::Multipart,
                    axum::extract::multipart::MultipartRejection,
                >| {
                    let st = handler_st.clone();
                    let conf = handler_conf.clone();
                    async move { upload_with(&st, headers, mp, &conf).await }
                },
            ),
        );
        let app = base.clone().layer(axum::extract::DefaultBodyLimit::max(
            crate::pairs::MAX_PAIR_BYTES,
        ));
        let token = seal(
            &st,
            "session",
            serde_json::json!({"id":"12345678901234567","username":"designer"}),
            db::now() + 604800,
        );
        for (file, code) in [
            ("bad.txt", StatusCode::BAD_REQUEST),
            ("part.prt", StatusCode::OK),
        ] {
            let body = pair_body(
                &[("native", file, r#"{"format":"creo","version":"1"}"#)],
                &[("note", "converter example")],
            );
            let req = axum::http::Request::post("/upload")
                .header(
                    header::CONTENT_TYPE,
                    "multipart/form-data; boundary=pairs-boundary",
                )
                .header(header::COOKIE, format!("__Host-fx_upload={token}"))
                .body(axum::body::Body::from(body))
                .unwrap();
            assert_eq!(app.clone().oneshot(req).await.unwrap().status(), code);
        }
        let pair =
            pair_json(bot_call(&st, "/api/bot/pairs/1", Some("bot-secret"), None).await).await;
        assert_eq!(pair["discord_user_id"], "12345678901234567");
        assert_eq!(pair["discord_username"], "designer");
        assert_eq!(pair["consent"], "private");
        assert_eq!(pair["source"], "discord");

        let dirty = pair_body(
            &[("native", "dirty.prt", r"C:\Users\alice\private.prt")],
            &[],
        );
        let req = axum::http::Request::post("/upload")
            .header(
                header::CONTENT_TYPE,
                "multipart/form-data; boundary=pairs-boundary",
            )
            .header(header::COOKIE, format!("__Host-fx_upload={token}"))
            .body(axum::body::Body::from(dirty))
            .unwrap();
        assert_eq!(
            app.clone().oneshot(req).await.unwrap().status(),
            StatusCode::OK
        );
        let held = pair_privacy(&st, 2);
        assert_eq!(held.0, "private");
        assert!(held.2);
        assert_eq!(held.3, Some(1));
        // Exercise multipart limit edges using the real intake handler with a small cap;
        // the production cap is asserted separately, avoiding three 500 MB fixtures.
        let edge_token = seal(
            &st,
            "session",
            serde_json::json!({"id":"22345678901234567","username":"edge"}),
            db::now() + 604800,
        );
        let body = pair_body(
            &[(
                "native",
                "edge.prt",
                r#"{"format":"creo","version":"edge"}"#,
            )],
            &[],
        );
        for (limit, expected) in [
            (body.len() - 1, StatusCode::PAYLOAD_TOO_LARGE),
            (body.len(), StatusCode::OK),
            (body.len() + 1, StatusCode::OK),
        ] {
            let req = axum::http::Request::post("/upload")
                .header(
                    header::CONTENT_TYPE,
                    "multipart/form-data; boundary=pairs-boundary",
                )
                .header(header::COOKIE, format!("__Host-fx_upload={edge_token}"))
                .body(axum::body::Body::from(body.clone()))
                .unwrap();
            assert_eq!(
                base.clone()
                    .layer(axum::extract::DefaultBodyLimit::max(limit))
                    .oneshot(req)
                    .await
                    .unwrap()
                    .status(),
                expected
            );
        }
        let req = axum::http::Request::post("/upload")
            .header(
                header::CONTENT_TYPE,
                "multipart/form-data; boundary=pairs-boundary",
            )
            .body(axum::body::Body::from(pair_body(
                &[("native", "part.prt", "x")],
                &[],
            )))
            .unwrap();
        assert_eq!(
            app.oneshot(req).await.unwrap().status(),
            StatusCode::UNAUTHORIZED
        );
        // The bot status endpoint uses the existing bot-token gate.
        assert_eq!(
            bot_call(&st, "/api/bot/upload-status", None, None)
                .await
                .status(),
            StatusCode::NOT_FOUND
        );
        let status =
            pair_json(bot_call(&st, "/api/bot/upload-status", Some("bot-secret"), None).await)
                .await;
        assert_eq!(status["url"], URL);
        assert!(status["open"].is_boolean());
        std::fs::remove_dir_all(&st.data_dir).unwrap();
    }

    #[tokio::test]
    async fn upload_review_admission_and_oauth_state_bound() {
        use crate::pairs::{guard, open};
        use tower::ServiceExt;
        assert_eq!(
            guard::check(4_999_999_999, 0, 0).unwrap_err().0,
            StatusCode::INSUFFICIENT_STORAGE
        );
        guard::check(5_000_000_000, 100, MAX_BYTES_PER_VOLUNTEER as u64 - 100).unwrap();
        assert_eq!(
            guard::check(5_000_000_000, 101, MAX_BYTES_PER_VOLUNTEER as u64 - 100)
                .unwrap_err()
                .0,
            StatusCode::PAYLOAD_TOO_LARGE
        );
        assert_eq!(
            guard::check(5_999_999_999, 3_000_000_000, 0).unwrap_err().0,
            StatusCode::INSUFFICIENT_STORAGE
        );
        let st = pair_state();
        let now = db::now();
        st.conn().unwrap().execute("WITH RECURSIVE n(x) AS (SELECT 1 UNION ALL SELECT x+1 FROM n WHERE x<2000) INSERT INTO upload_oauth_states SELECT 'state-'||x,?1 FROM n", [now+600]).unwrap();
        assert_eq!(
            open::reserve_state(&st, "overflow", now).unwrap_err().0,
            StatusCode::SERVICE_UNAVAILABLE
        );
        open::reserve_state(&st, "after-expiry", now + 600).unwrap();
        assert_eq!(
            st.conn()
                .unwrap()
                .query_row("SELECT COUNT(*) FROM upload_oauth_states", [], |r| r
                    .get::<_, i64>(0))
                .unwrap(),
            1
        );
        let path = upload_link_path(&st).await;
        st.conn()
            .unwrap()
            .execute(
                "UPDATE upload_links SET bytes_used=?1",
                [MAX_BYTES_PER_VOLUNTEER - 100],
            )
            .unwrap();
        let never_poll = || {
            axum::body::Body::from_stream(futures_util::stream::poll_fn(
                |_| -> std::task::Poll<Option<Result<Vec<u8>, std::io::Error>>> {
                    panic!("admission must not poll the body")
                },
            ))
        };
        let request = axum::http::Request::post(format!("{path}/files"))
            .header(
                header::CONTENT_TYPE,
                "multipart/form-data; boundary=pairs-boundary",
            )
            .header(header::CONTENT_LENGTH, "101")
            .body(never_poll())
            .unwrap();
        assert_eq!(
            router(st.clone()).oneshot(request).await.unwrap().status(),
            StatusCode::PAYLOAD_TOO_LARGE
        );
        std::fs::remove_dir_all(&st.data_dir).unwrap();
        let request = axum::http::Request::post(format!("{path}/files"))
            .header(
                header::CONTENT_TYPE,
                "multipart/form-data; boundary=pairs-boundary",
            )
            .body(never_poll())
            .unwrap();
        assert_eq!(
            router(st.clone()).oneshot(request).await.unwrap().status(),
            StatusCode::SERVICE_UNAVAILABLE
        );
    }

    #[tokio::test]
    async fn upload_review_production_http_pacing_rate_abort_and_chunked_cap() {
        use crate::pairs::open;
        use tokio::io::{AsyncReadExt, AsyncWriteExt};
        // This production-router test is the only test that changes these config variables.
        // Other upload tests use explicit Config values.
        struct EnvRestore(Vec<(&'static str, Option<std::ffi::OsString>)>);
        impl Drop for EnvRestore {
            fn drop(&mut self) {
                for (key, value) in &self.0 {
                    match value {
                        Some(value) => std::env::set_var(key, value),
                        None => std::env::remove_var(key),
                    }
                }
            }
        }
        let st = pair_state();
        let secret = st.data_dir.join("oauth-secret");
        std::fs::write(&secret, "test-secret").unwrap();
        let _restore = EnvRestore(
            [
                "FIXTURE_DISCORD_CLIENT_ID",
                "FIXTURE_DISCORD_CLIENT_SECRET_FILE",
            ]
            .into_iter()
            .map(|key| (key, std::env::var_os(key)))
            .collect(),
        );
        std::env::set_var("FIXTURE_DISCORD_CLIENT_ID", "test-client");
        std::env::set_var("FIXTURE_DISCORD_CLIENT_SECRET_FILE", &secret);
        let listener = tokio::net::TcpListener::bind("127.0.0.1:0").await.unwrap();
        let addr = listener.local_addr().unwrap();
        // No test replacement handlers or layers: exercise the production router and middleware.
        let app = router(st.clone());
        let server = tokio::spawn(async move {
            axum::serve(listener, app).await.unwrap();
        });
        let client = reqwest::Client::builder().no_proxy().build().unwrap();
        let token = open::seal(
            &st,
            "session",
            serde_json::json!({"id":"32345678901234567","username":"http-designer"}),
            db::now() + 604800,
        );
        let send = |file: &str| {
            client
                .post(format!("http://{addr}/upload"))
                .header(header::COOKIE, format!("__Host-fx_upload={token}"))
                .header(
                    header::CONTENT_TYPE,
                    "multipart/form-data; boundary=pairs-boundary",
                )
                .body(pair_body(
                    &[("native", file, r#"{"format":"creo","version":"http"}"#)],
                    &[],
                ))
        };
        assert_eq!(
            send("part.prt").send().await.unwrap().status(),
            reqwest::StatusCode::OK
        );
        assert_eq!(
            st.conn()
                .unwrap()
                .query_row("SELECT discord_user_id FROM pairs WHERE id=1", [], |r| {
                    r.get::<_, String>(0)
                })
                .unwrap(),
            "32345678901234567"
        );
        for _ in 0..4 {
            assert_eq!(
                send("bad.txt").send().await.unwrap().status(),
                reqwest::StatusCode::BAD_REQUEST
            );
        }
        assert_eq!(
            send("part.prt").send().await.unwrap().status(),
            reqwest::StatusCode::TOO_MANY_REQUESTS
        );
        st.conn()
            .unwrap()
            .execute(
                "UPDATE open_upload_attempts SET created=?1",
                [db::now() - 3600],
            )
            .unwrap();
        assert_eq!(
            send("part.prt").send().await.unwrap().status(),
            reqwest::StatusCode::OK
        );

        let size: i64 = st
            .conn()
            .unwrap()
            .query_row("SELECT native_size FROM pairs WHERE id=1", [], |r| r.get(0))
            .unwrap();
        st.conn()
            .unwrap()
            .execute(
                "UPDATE pairs SET native_size=?1 WHERE id=1",
                [MAX_BYTES_PER_VOLUNTEER - 100],
            )
            .unwrap();
        assert_eq!(
            send("part.prt").send().await.unwrap().status(),
            reqwest::StatusCode::PAYLOAD_TOO_LARGE
        );
        assert_eq!(
            st.conn()
                .unwrap()
                .query_row("SELECT COUNT(*) FROM open_upload_attempts", [], |r| r
                    .get::<_, i64>(0))
                .unwrap(),
            1
        );
        st.conn()
            .unwrap()
            .execute("UPDATE pairs SET native_size=?1 WHERE id=1", [size])
            .unwrap();

        let path = upload_link_path(&st).await;
        let incoming = || {
            std::fs::read_dir(st.data_dir.join("pairs"))
                .unwrap()
                .filter_map(Result::ok)
                .filter(|e| e.file_name().to_string_lossy().starts_with(".incoming-"))
                .map(|e| e.path())
                .collect::<Vec<_>>()
        };
        let mut socket = tokio::net::TcpStream::connect(addr).await.unwrap();
        let prefix = b"--pairs-boundary\r\nContent-Disposition: form-data; name=\"native\"; filename=\"aborted.prt\"\r\n\r\n";
        let headers = format!("POST {path}/files HTTP/1.1\r\nHost: localhost\r\nContent-Type: multipart/form-data; boundary=pairs-boundary\r\nContent-Length: 1000000\r\n\r\n");
        socket.write_all(headers.as_bytes()).await.unwrap();
        socket.write_all(prefix).await.unwrap();
        socket.write_all(&vec![b'x'; 65536]).await.unwrap();
        tokio::time::timeout(std::time::Duration::from_secs(10), async {
            loop {
                if incoming()
                    .iter()
                    .any(|p| std::fs::metadata(p.join("native-0.prt")).is_ok_and(|m| m.len() > 0))
                {
                    break;
                }
                tokio::time::sleep(std::time::Duration::from_millis(10)).await;
            }
        })
        .await
        .unwrap();
        // EOF partway through the declared body must clean the temporary directory and budget.
        socket.shutdown().await.unwrap();
        let mut response = Vec::new();
        let _ = socket.read_to_end(&mut response).await;
        tokio::time::timeout(std::time::Duration::from_secs(10), async {
            while !incoming().is_empty() {
                tokio::time::sleep(std::time::Duration::from_millis(10)).await;
            }
        })
        .await
        .unwrap();
        assert_eq!(
            st.conn()
                .unwrap()
                .query_row("SELECT bytes_used FROM upload_links WHERE id=1", [], |r| {
                    r.get::<_, i64>(0)
                })
                .unwrap(),
            0
        );

        let mut socket = tokio::net::TcpStream::connect(addr).await.unwrap();
        let headers = format!("POST {path}/files HTTP/1.1\r\nHost: localhost\r\nContent-Type: multipart/form-data; boundary=pairs-boundary\r\nTransfer-Encoding: chunked\r\nConnection: close\r\n\r\n");
        socket.write_all(headers.as_bytes()).await.unwrap();
        let (mut reader, mut writer) = socket.into_split();
        let response_task = tokio::spawn(async move {
            let mut response = Vec::new();
            let _ = reader.read_to_end(&mut response).await;
            response
        });
        let head = b"--pairs-boundary\r\nContent-Disposition: form-data; name=\"native\"; filename=\"too-big.prt\"\r\n\r\n";
        writer
            .write_all(format!("{:x}\r\n", head.len()).as_bytes())
            .await
            .unwrap();
        writer.write_all(head).await.unwrap();
        writer.write_all(b"\r\n").await.unwrap();
        let block = vec![b'x'; 1024 * 1024];
        for _ in 0..478 {
            if writer.write_all(b"100000\r\n").await.is_err()
                || writer.write_all(&block).await.is_err()
                || writer.write_all(b"\r\n").await.is_err()
            {
                break;
            }
        }
        let _ = writer.write_all(b"0\r\n\r\n").await;
        drop(writer);
        let response = tokio::time::timeout(std::time::Duration::from_secs(90), response_task)
            .await
            .unwrap()
            .unwrap();
        assert!(
            String::from_utf8_lossy(&response).starts_with("HTTP/1.1 413"),
            "{}",
            String::from_utf8_lossy(&response)
        );
        assert!(incoming().is_empty());
        server.abort();
        let _ = server.await;
        std::fs::remove_dir_all(&st.data_dir).unwrap();
    }

    async fn pair_call(
        st: &Arc<AppState>,
        method: &str,
        path: &str,
        token: Option<&str>,
        content_type: &str,
        body: axum::body::Body,
    ) -> Response {
        use tower::ServiceExt;
        let mut req = axum::http::Request::builder()
            .method(method)
            .uri(path)
            .header(header::CONTENT_TYPE, content_type);
        if let Some(t) = token {
            req = req.header(header::AUTHORIZATION, format!("Bearer {t}"));
        }
        router(st.clone())
            .oneshot(req.body(body).unwrap())
            .await
            .unwrap()
    }
    async fn pair_json(r: Response) -> serde_json::Value {
        serde_json::from_slice(
            &axum::body::to_bytes(r.into_body(), 1_000_000)
                .await
                .unwrap(),
        )
        .unwrap()
    }
    async fn pair_upload(
        st: &Arc<AppState>,
        files: &[(&str, &str, &str)],
        fields: &[(&str, &str)],
    ) -> Response {
        pair_call(
            st,
            "POST",
            "/api/bot/pairs",
            Some("bot-secret"),
            "multipart/form-data; boundary=pairs-boundary",
            axum::body::Body::from(pair_body(files, fields)),
        )
        .await
    }

    async fn latest_note(
        st: &Arc<AppState>,
        files: &[(&str, &str, &str)],
        fields: &[(&str, &str)],
    ) -> Response {
        pair_call(
            st,
            "POST",
            "/api/bot/pairs/latest-note",
            Some("bot-secret"),
            "multipart/form-data; boundary=pairs-boundary",
            axum::body::Body::from(pair_body(files, fields)),
        )
        .await
    }

    #[tokio::test]
    async fn pair_cam_companions_upload_list_download_and_stay_private() {
        let st = owner_state();
        let v = bot_volunteer(&st, "cam-owner", Some("cam-owner"), "");
        st.conn()
            .unwrap()
            .execute(
                "UPDATE volunteers SET discord_user_id='11111111111111111' WHERE id=?1",
                [v.id],
            )
            .unwrap();
        let fields = [("discord_user_id", "11111111111111111")];
        let r = pair_upload(
            &st,
            &[
                ("native", "sample.prt", r#"{"format":"creo","version":"7"}"#),
                ("companion", "sample__fanuc.nc", "G0 X0"),
                ("companion", "fanuc.cps", "description = 'post';"),
            ],
            &fields,
        )
        .await;
        assert_eq!(r.status(), StatusCode::CREATED);
        let p = pair_json(r).await;
        let id = p["id"].as_i64().unwrap();
        assert_eq!(p["companions"].as_array().unwrap().len(), 2);
        assert_eq!(p["consent"], "private");
        let path = format!("/api/bot/pairs/{id}/files");
        let upload = |files: &[(&str, &str, &str)]| pair_body(files, &[]);
        for auth in [None, Some("wrong")] {
            assert_eq!(
                pair_call(
                    &st,
                    "POST",
                    &path,
                    auth,
                    "multipart/form-data; boundary=pairs-boundary",
                    upload(&[("companion", "a.tap", "G1 X1")]).into()
                )
                .await
                .status(),
                StatusCode::NOT_FOUND
            );
        }
        let r = pair_call(
            &st,
            "POST",
            &path,
            Some("bot-secret"),
            "multipart/form-data; boundary=pairs-boundary",
            upload(&[
                ("companion", "a.tap", "G1 X1"),
                ("companion", "b.ngc", "G0"),
                ("companion", "c.gcode", "G0"),
                ("companion", "d.txt", "G0"),
            ])
            .into(),
        )
        .await;
        assert_eq!(r.status(), StatusCode::CREATED);
        let result = pair_json(r).await;
        assert_eq!(result["pair_id"], id);
        assert_eq!(result["files"].as_array().unwrap().len(), 6);
        for (name, body) in [
            ("bad.exe", "data"),
            ("bad.sh", "data"),
            ("bad.py", "data"),
            ("../bad.nc", "G0"),
            ("dir/bad.nc", "G0"),
            ("dir\\bad.cps", "data"),
            ("bad.nc", "MZpayload"),
            ("bad.cps", "#!/bin/sh"),
            ("empty.nc", ""),
        ] {
            let r = pair_call(
                &st,
                "POST",
                &path,
                Some("bot-secret"),
                "multipart/form-data; boundary=pairs-boundary",
                upload(&[("companion", "good.nc", "G0"), ("companion", name, body)]).into(),
            )
            .await;
            assert_eq!(r.status(), StatusCode::BAD_REQUEST, "{name}");
            assert!(pair_json(r).await["error"].is_string());
        }
        for body in [
            pair_body(&[], &[]),
            pair_body(&[("native", "a.nc", "G0")], &[]),
            pair_body(&[("companion", "a.nc", "G0")], &[("consent", "cc0")]),
        ] {
            let r = pair_call(
                &st,
                "POST",
                &path,
                Some("bot-secret"),
                "multipart/form-data; boundary=pairs-boundary",
                body.into(),
            )
            .await;
            assert_eq!(r.status(), StatusCode::BAD_REQUEST);
            assert!(pair_json(r).await["error"].is_string());
        }
        let r = pair_upload(
            &st,
            &[
                ("native", "other.prt", "other"),
                ("companion", "bad.py", "data"),
            ],
            &fields,
        )
        .await;
        assert_eq!(r.status(), StatusCode::BAD_REQUEST);
        let r = pair_call(
            &st,
            "POST",
            "/api/bot/pairs/99999/files",
            Some("bot-secret"),
            "multipart/form-data; boundary=pairs-boundary",
            upload(&[("companion", "a.nc", "G0")]).into(),
        )
        .await;
        assert_eq!(r.status(), StatusCode::NOT_FOUND);
        assert_eq!(
            st.conn()
                .unwrap()
                .query_row(
                    "SELECT COUNT(*) FROM pair_files WHERE pair_id=?1",
                    [id],
                    |r| r.get::<_, i64>(0)
                )
                .unwrap(),
            6
        );
        let owner_path = format!("/owner/pairs/{id}/nc-1");
        assert_eq!(
            owner_call(&st, &owner_path, None).await.status(),
            StatusCode::NOT_FOUND
        );
        assert_eq!(
            owner_text(owner_call(&st, &owner_path, Some("raykholo@github")).await).await,
            "G0 X0"
        );
        let html = owner_text(
            owner_call(&st, &format!("/owner/pairs/{id}"), Some("raykholo@github")).await,
        )
        .await;
        assert!(html.contains("sample__fanuc.nc"));
        assert!(html.contains("post · 21 bytes"));
        let page = pair_call(
            &st,
            "GET",
            &format!("/v/{}/files", v.token),
            None,
            "",
            axum::body::Body::empty(),
        )
        .await;
        assert!(owner_text(page).await.contains("sample__fanuc.nc"));
        assert_eq!(
            pair_call(
                &st,
                "GET",
                &format!("/v/{}/files/{id}/nc-1", v.token),
                None,
                "",
                axum::body::Body::empty()
            )
            .await
            .status(),
            StatusCode::OK
        );
        let other = bot_volunteer(&st, "other-cam", None, "");
        assert_eq!(
            pair_call(
                &st,
                "GET",
                &format!("/v/{}/files/{id}/nc-1", other.token),
                None,
                "",
                axum::body::Body::empty()
            )
            .await
            .status(),
            StatusCode::NOT_FOUND
        );
        let c = st.conn().unwrap();
        assert!(crate::pairs::admin_html(&st, &c)
            .unwrap()
            .contains("sample__fanuc.nc"));
        let data = dataset(&c, &st.content(), &st.data_dir, None).unwrap();
        let cam: Vec<_> = data.iter().filter(|r| r["pair"] == id).collect();
        assert_eq!(cam.len(), 6);
        for f in cam {
            assert_eq!(f["consent"], "private");
            assert!(std::path::Path::new(f["path"].as_str().unwrap()).is_file());
        }
        assert!(dataset(&c, &st.content(), &st.data_dir, Some(other.id))
            .unwrap()
            .iter()
            .all(|r| r["pair"] != id));
        assert_eq!(
            dataset(&c, &st.content(), &st.data_dir, Some(v.id))
                .unwrap()
                .iter()
                .filter(|r| r["pair"] == id)
                .count(),
            6
        );
        c.execute("UPDATE pairs SET consent='cc0' WHERE id=?1", [id])
            .unwrap();
        assert!(dataset(&c, &st.content(), &st.data_dir, None)
            .unwrap()
            .iter()
            .filter(|r| r["pair"] == id)
            .all(|r| r["consent"] == "cc0"));
        drop(c);
        // Repeating a native upload attaches its companions to the existing pair too.
        let r = pair_upload(
            &st,
            &[
                ("native", "sample.prt", r#"{"format":"creo","version":"7"}"#),
                ("companion", "repeat.nc", "G1"),
            ],
            &fields,
        )
        .await;
        assert_eq!(r.status(), StatusCode::OK);
        assert_eq!(
            pair_json(r).await["companions"].as_array().unwrap().len(),
            7
        );
        std::fs::remove_dir_all(&st.data_dir).unwrap();
    }

    async fn assert_supplementary_design_counts(st: &Arc<AppState>, expected: usize) {
        let c = st.conn().unwrap();
        assert_eq!(db::leaderboard_designs(&c).unwrap().len(), expected);
        assert_eq!(db::progress_pairs(&c).unwrap().len(), expected);
        // Recipe coverage reads uploads, so supplementary pairs must not add any rows.
        assert!(db::coverage_rows(&c).unwrap().1.is_empty());
        drop(c);
        let check =
            pair_json(bot_call(st, "/api/check/pairs", Some("check-secret"), None).await).await;
        assert_eq!(check["pairs"].as_array().unwrap().len(), expected);
        let progress =
            pair_json(bot_call(st, "/api/bot/progress", Some("bot-secret"), None).await).await;
        assert_eq!(progress["cards"].as_array().unwrap().len(), expected);
        let board =
            pair_json(bot_call(st, "/api/bot/leaderboard", Some("bot-secret"), None).await).await;
        let designs: u64 = board["volunteers"]
            .as_array()
            .unwrap()
            .iter()
            .map(|v| v["designs"].as_u64().unwrap())
            .sum();
        assert_eq!(designs, expected as u64);
        if let Some(login) = st.owner_logins.first() {
            let html = owner_text(owner_call(st, "/owner/pairs", Some(login)).await).await;
            assert!(html.contains(&format!("{expected} submissions")));
        }
    }

    #[tokio::test]
    async fn pairs_supplementary_indexes_attach_and_never_count() {
        let st = owner_state();
        let fields = [("discord_user_id", "11111111111111111")];
        let design = pair_json(
            pair_upload(
                &st,
                &[("native", "design.prt", r#"{"format":"creo"}"#)],
                &fields,
            )
            .await,
        )
        .await;
        assert_eq!(design["id"], 1);
        for (name, data) in [
            ("index.csv", "name,size"),
            ("index.html", "<html/>"),
            ("manifest.json", "{}"),
            ("notes.TXT", "supplement"),
        ] {
            let r = pair_upload(&st, &[("native", name, data)], &fields).await;
            assert_eq!(r.status(), StatusCode::CREATED);
            assert_eq!(pair_json(r).await["note_of"], 1);
            assert_supplementary_design_counts(&st, 1).await;
        }
        let duplicate = pair_upload(&st, &[("native", "manifest.json", "{}")], &fields).await;
        assert_eq!(duplicate.status(), StatusCode::OK);
        let c = st.conn().unwrap();
        assert_eq!(
            c.query_row("SELECT COUNT(*) FROM pair_notes WHERE pair_id=1", [], |r| r
                .get::<_, i64>(0))
                .unwrap(),
            4
        );
        drop(c);
        // Manual reclassification still supports a file of an unknown type.
        pair_upload(&st, &[("native", "extra.cad", "extra")], &fields).await;
        crate::pairs::pair_note_of(&mut st.conn().unwrap(), 6, 1).unwrap();
        assert_supplementary_design_counts(&st, 1).await;
        let html = owner_text(owner_call(&st, "/owner/pairs", Some("raykholo@github")).await).await;
        assert!(html.contains("1 submissions"));
        assert!(!html.contains("index.csv"));
        std::fs::remove_dir_all(&st.data_dir).unwrap();
    }

    #[tokio::test]
    async fn pairs_supplementary_pending_attach_to_next_design() {
        let st = owner_state();
        let fields = [("discord_user_id", "11111111111111111")];
        for (name, data) in [
            ("index.csv", "name,size"),
            ("index.html", "<html/>"),
            ("manifest.json", "{}"),
        ] {
            let r = pair_upload(&st, &[("native", name, data)], &fields).await;
            assert_eq!(r.status(), StatusCode::CREATED);
            assert!(pair_json(r).await["note_of"].is_null());
            assert_supplementary_design_counts(&st, 0).await;
        }
        assert_eq!(
            latest_note(
                &st,
                &[],
                &[
                    ("discord_user_id", "11111111111111111"),
                    ("note", "no design")
                ]
            )
            .await
            .status(),
            StatusCode::NOT_FOUND
        );
        // Another sender's design must not consume these pending files.
        pair_upload(
            &st,
            &[("native", "other.cad", "other")],
            &[("discord_user_id", "22222222222222222")],
        )
        .await;
        assert!(crate::pairs::pair_note_of(&mut st.conn().unwrap(), 4, 1).is_err());
        // Expired pending files stay supplementary; recent ones join the next design.
        st.conn()
            .unwrap()
            .execute(
                "UPDATE pairs SET created=?1 WHERE id=1",
                [db::now() - 7 * 86400 - 1],
            )
            .unwrap();
        let r = pair_upload(&st, &[("native", "solo.pdf", "%PDF-1")], &fields).await;
        assert_eq!(r.status(), StatusCode::CREATED);
        assert_eq!(pair_json(r).await["id"], 5);
        let c = st.conn().unwrap();
        assert_eq!(
            c.query_row("SELECT COUNT(*) FROM pairs WHERE note_of=5", [], |r| r
                .get::<_, i64>(0))
                .unwrap(),
            2
        );
        assert!(c
            .query_row("SELECT note_of FROM pairs WHERE id=1", [], |r| r
                .get::<_, Option<i64>>(0))
            .unwrap()
            .is_none());
        drop(c);
        assert_supplementary_design_counts(&st, 2).await;
        let r = pair_upload(
            &st,
            &[("native", "future.unknown", "future design")],
            &fields,
        )
        .await;
        assert_eq!(r.status(), StatusCode::CREATED);
        assert!(pair_json(r).await["note_of"].is_null());
        assert_supplementary_design_counts(&st, 3).await;
        // The latest design, rather than an older design or a note, receives new supplements.
        let r = pair_upload(&st, &[("native", "preview.svg", "<svg/>")], &fields).await;
        assert_eq!(pair_json(r).await["note_of"], 6);
        std::fs::remove_dir_all(&st.data_dir).unwrap();
    }

    #[tokio::test]
    async fn pairs_supplementary_respect_owner_and_design_window() {
        let st = pair_state();
        let v = bot_volunteer(&st, "supplement-owner", Some("maker"), "");
        db::match_discord(&st.conn().unwrap(), "maker", "11111111111111111").unwrap();
        let r = pair_call(
            &st,
            "POST",
            &format!("/v/{}/files", v.token),
            None,
            "multipart/form-data; boundary=pairs-boundary",
            axum::body::Body::from(pair_body(&[("native", "design.cad", "design")], &[])),
        )
        .await;
        assert_eq!(r.status(), StatusCode::SEE_OTHER);
        let fields = [("discord_user_id", "11111111111111111")];
        // The Discord sender and their linked portal volunteer are the same owner.
        let r = pair_upload(&st, &[("native", "first.svg", "<svg/>")], &fields).await;
        assert_eq!(pair_json(r).await["note_of"], 1);
        st.conn()
            .unwrap()
            .execute(
                "UPDATE pairs SET created=?1 WHERE id=1",
                [db::now() - 7 * 86400 - 1],
            )
            .unwrap();
        // A recent note cannot stand in for an expired design.
        let r = pair_upload(
            &st,
            &[("native", "second.svg", "<svg>second</svg>")],
            &fields,
        )
        .await;
        assert!(pair_json(r).await["note_of"].is_null());
        let c = st.conn().unwrap();
        c.execute(
            "UPDATE pairs SET created=?1 WHERE id=1",
            [db::now() - 7 * 86400 + 60],
        )
        .unwrap();
        drop(c);
        let r = pair_upload(&st, &[("native", "third.svg", "<svg>third</svg>")], &fields).await;
        assert_eq!(pair_json(r).await["note_of"], 1);
        assert_supplementary_design_counts(&st, 1).await;
        std::fs::remove_dir_all(&st.data_dir).unwrap();
    }

    #[tokio::test]
    async fn pairs_supplementary_pending_attach_to_bundle_design() {
        let st = pair_state();
        let v = bot_volunteer(&st, "supplement-bundle", Some("bundle-maker"), "");
        db::match_discord(&st.conn().unwrap(), "bundle-maker", "11111111111111111").unwrap();
        let r = pair_upload(
            &st,
            &[("native", "notes.txt", "bundle notes")],
            &[("discord_user_id", "11111111111111111")],
        )
        .await;
        assert_eq!(r.status(), StatusCode::CREATED);
        assert_supplementary_design_counts(&st, 0).await;
        let zip = bundle_zip(&[("design.prt", br#"{"format":"creo"}"#)]);
        assert_eq!(
            bundle_upload(&st, &format!("/v/{}/files/bundle", v.token), zip)
                .await
                .status(),
            StatusCode::SEE_OTHER
        );
        assert_eq!(bundle_finished(&st, 1).await.0, "done");
        let c = st.conn().unwrap();
        assert_eq!(
            c.query_row("SELECT note_of FROM pairs WHERE id=1", [], |r| r
                .get::<_, i64>(0))
                .unwrap(),
            2
        );
        drop(c);
        assert_supplementary_design_counts(&st, 1).await;
        // Replacing a partial bundle must retain and reattach a supplement from outside it.
        st.conn()
            .unwrap()
            .execute(
                "UPDATE bundles SET status='unpacking',claimed_at=NULL WHERE id=1",
                [],
            )
            .unwrap();
        crate::pairs::test_process_bundle(&st, 1).unwrap();
        assert_eq!(bundle_finished(&st, 1).await.0, "done");
        let c = st.conn().unwrap();
        assert_eq!(c.query_row("SELECT COUNT(*) FROM pair_notes WHERE source_pair_id=1 AND pair_id=(SELECT id FROM pairs WHERE bundle_id=1)", [], |r| r.get::<_, i64>(0)).unwrap(), 1);
        assert_eq!(
            std::fs::read(st.data_dir.join("pairs/1/native.txt")).unwrap(),
            b"bundle notes"
        );
        drop(c);
        assert_supplementary_design_counts(&st, 1).await;
        std::fs::remove_dir_all(&st.data_dir).unwrap();
    }

    #[tokio::test]
    async fn replacing_a_bundle_drops_its_pairs_uploader_results() {
        let st = pair_state();
        let v = bot_volunteer(&st, "result-bundle", None, "");
        let zip = bundle_zip(&[("design.prt", br#"{"format":"creo"}"#)]);
        assert_eq!(
            bundle_upload(&st, &format!("/v/{}/files/bundle", v.token), zip)
                .await
                .status(),
            StatusCode::SEE_OTHER
        );
        assert_eq!(bundle_finished(&st, 1).await.0, "done");
        let pair: i64 = st
            .conn()
            .unwrap()
            .query_row("SELECT id FROM pairs WHERE bundle_id=1", [], |r| r.get(0))
            .unwrap();
        let body = r#"{"kind":"problem","text":"old words"}"#;
        assert_eq!(
            put_result(&st, pair, Some("bot-secret"), body)
                .await
                .status(),
            StatusCode::OK
        );
        st.conn()
            .unwrap()
            .execute(
                "UPDATE bundles SET status='unpacking',claimed_at=NULL WHERE id=1",
                [],
            )
            .unwrap();
        crate::pairs::test_process_bundle(&st, 1).unwrap();
        assert_eq!(bundle_finished(&st, 1).await.0, "done");
        let c = st.conn().unwrap();
        let left: i64 = c
            .query_row("SELECT COUNT(*) FROM pair_uploader_results", [], |r| {
                r.get(0)
            })
            .unwrap();
        assert_eq!(left, 0);
        // A row whose pair is gone is never shown, even if one is left behind.
        c.execute(
            "INSERT INTO pair_uploader_results(pair_id,kind,text,answered_at,updated) VALUES(9999,'worked','',1,1)",
            [],
        )
        .unwrap();
        assert!(crate::pairs::uploader_result::all_for_test(&c).is_empty());
        drop(c);
        std::fs::remove_dir_all(&st.data_dir).unwrap();
    }

    #[tokio::test]
    async fn pairs_notes_attach_private_download_and_reclassify() {
        let mut st = pair_state();
        Arc::get_mut(&mut st).unwrap().owner_logins = vec!["owner@example.test".into()];
        let fields = [("discord_user_id", "11111111111111111")];
        assert_eq!(
            pair_upload(
                &st,
                &[("native", "sample.prt", r#"{"format":"creo","version":"7"}"#)],
                &fields
            )
            .await
            .status(),
            StatusCode::CREATED
        );
        st.conn()
            .unwrap()
            .execute("UPDATE pairs SET updated=0", [])
            .unwrap();
        let saved = latest_note(
            &st,
            &[("file", "../sample.svg", "<svg/>")],
            &[
                ("discord_user_id", "11111111111111111"),
                ("note", "<sample>"),
            ],
        )
        .await;
        assert_eq!(saved.status(), StatusCode::CREATED);
        assert_eq!(
            pair_json(saved).await,
            serde_json::json!({"pair_id":1,"note_id":1})
        );
        assert!(st.data_dir.join("pairs/1/notes/1").exists());
        let p = pair_json(bot_call(&st, "/api/bot/pairs/1", Some("bot-secret"), None).await).await;
        assert_eq!(p["notes"], 1);
        assert!(p["note_of"].is_null());
        assert!(p["updated"].as_i64().unwrap() > 0);
        let html = crate::pairs::admin_html(&st, &st.conn().unwrap()).unwrap();
        assert!(html.contains("&lt;sample&gt;"));
        let path = format!("/admin/{}/pairs/1/note-1", st.admin_token);
        let r = bot_call(&st, &path, None, None).await;
        assert_eq!(r.status(), StatusCode::OK);
        assert_eq!(r.headers()[header::X_CONTENT_TYPE_OPTIONS], "nosniff");
        assert_eq!(
            r.headers()[header::CONTENT_TYPE],
            "application/octet-stream"
        );
        assert_eq!(
            r.headers()[header::CONTENT_DISPOSITION],
            "attachment; filename=\"sample.svg\""
        );
        assert_eq!(
            bot_call(&st, "/api/check/pairs/1/note-1", Some("check-secret"), None)
                .await
                .status(),
            StatusCode::NOT_FOUND
        );
        assert_eq!(
            owner_call(&st, "/owner/pairs/1/note-1", Some("owner@example.test"))
                .await
                .status(),
            StatusCode::OK
        );
        assert_eq!(
            bot_call(&st, "/owner/pairs/1/note-1", None, None)
                .await
                .status(),
            StatusCode::NOT_FOUND
        );
        assert_eq!(
            pair_upload(
                &st,
                &[("native", "sample.txt", "supplement")],
                &[("discord_user_id", "11111111111111111"), ("note", "extra")]
            )
            .await
            .status(),
            StatusCode::CREATED
        );
        // Supplementary intake now performs the same reclassification automatically.
        let id = st
            .conn()
            .unwrap()
            .query_row(
                "SELECT id FROM pair_notes WHERE source_pair_id=2 AND pair_id=1",
                [],
                |r| r.get::<_, i64>(0),
            )
            .unwrap();
        assert!(crate::pairs::pair_note_of(&mut st.conn().unwrap(), 2, 1).is_err());
        assert!(crate::pairs::pair_note_of(&mut st.conn().unwrap(), 1, 2).is_err());
        let r = bot_call(
            &st,
            &format!("/admin/{}/pairs/1/note-{id}", st.admin_token),
            None,
            None,
        )
        .await;
        assert_eq!(r.status(), StatusCode::OK);
        assert_eq!(
            axum::body::to_bytes(r.into_body(), 100).await.unwrap(),
            "supplement"
        );
        assert!(st.data_dir.join("pairs/2/native.txt").exists());
        let p = pair_json(bot_call(&st, "/api/bot/pairs/2", Some("bot-secret"), None).await).await;
        assert_eq!(p["note_of"], 1);
        let check =
            pair_json(bot_call(&st, "/api/check/pairs", Some("check-secret"), None).await).await;
        assert_eq!(check["pairs"].as_array().unwrap().len(), 1);
        let follow = latest_note(
            &st,
            &[],
            &[
                ("discord_user_id", "11111111111111111"),
                ("note", "follow-up"),
            ],
        )
        .await;
        assert_eq!(pair_json(follow).await["pair_id"], 1);
        assert_eq!(
            bot_call(
                &st,
                &format!("/admin/{}/pairs/2/note-1", st.admin_token),
                None,
                None
            )
            .await
            .status(),
            StatusCode::NOT_FOUND
        );
        std::fs::remove_dir_all(&st.data_dir).unwrap();
    }

    #[tokio::test]
    async fn pairs_notes_latest_owner_and_seven_day_window() {
        let st = pair_state();
        let fields = [("discord_user_id", "11111111111111111")];
        assert_eq!(
            latest_note(
                &st,
                &[("file", "sample.jpg", "sample")],
                &[("discord_user_id", "11111111111111111"), ("note", "sample")]
            )
            .await
            .status(),
            StatusCode::NOT_FOUND
        );
        assert!(!st.data_dir.join("pairs").exists());
        assert_eq!(
            st.conn()
                .unwrap()
                .query_row("SELECT COUNT(*) FROM pair_notes", [], |r| r
                    .get::<_, i64>(0))
                .unwrap(),
            0
        );
        pair_upload(&st, &[("native", "sample.cad", "first")], &fields).await;
        pair_upload(
            &st,
            &[("native", "sample.cad", "second")],
            &[("discord_user_id", "22222222222222222")],
        )
        .await;
        let r = latest_note(
            &st,
            &[],
            &[("discord_user_id", "11111111111111111"), ("note", "sample")],
        )
        .await;
        assert_eq!(pair_json(r).await["pair_id"], 1);
        assert!(crate::pairs::pair_note_of(&mut st.conn().unwrap(), 2, 1).is_err());
        st.conn()
            .unwrap()
            .execute(
                "UPDATE pairs SET created=?1 WHERE id=1",
                [db::now() - 7 * 86400 - 1],
            )
            .unwrap();
        assert_eq!(
            latest_note(
                &st,
                &[],
                &[("discord_user_id", "11111111111111111"), ("note", "sample")]
            )
            .await
            .status(),
            StatusCode::NOT_FOUND
        );
        assert_eq!(
            st.conn()
                .unwrap()
                .query_row("SELECT COUNT(*) FROM pair_notes", [], |r| r
                    .get::<_, i64>(0))
                .unwrap(),
            1
        );
        st.conn()
            .unwrap()
            .execute(
                "UPDATE pairs SET created=?1 WHERE id=1",
                [db::now() - 7 * 86400 + 60],
            )
            .unwrap();
        assert_eq!(
            latest_note(
                &st,
                &[],
                &[("discord_user_id", "11111111111111111"), ("note", "edge")]
            )
            .await
            .status(),
            StatusCode::CREATED
        );
        std::fs::remove_dir_all(&st.data_dir).unwrap();
    }

    #[tokio::test]
    async fn pairs_notes_reject_oversize_blocked_text_and_limit() {
        let st = pair_state();
        assert_eq!(
            pair_call(
                &st,
                "POST",
                "/api/bot/pairs/latest-note",
                None,
                "multipart/form-data; boundary=pairs-boundary",
                axum::body::Body::from(pair_body(&[], &[]))
            )
            .await
            .status(),
            StatusCode::NOT_FOUND
        );
        pair_upload(
            &st,
            &[("native", "sample.cad", "first")],
            &[("discord_user_id", "11111111111111111")],
        )
        .await;
        let fields = [("discord_user_id", "11111111111111111")];
        for (name, body) in [
            ("sample.exe".into(), "data"),
            ("sample.jpg".into(), "MZdata"),
            (format!("{}.exe", "x".repeat(201)), "data"),
        ] {
            assert_eq!(
                latest_note(&st, &[("file", &name, body)], &fields)
                    .await
                    .status(),
                StatusCode::BAD_REQUEST
            );
        }
        let big = "x".repeat(10 * 1024 * 1024 + 1);
        assert_eq!(
            latest_note(&st, &[("file", "sample.jpg", &big)], &fields)
                .await
                .status(),
            StatusCode::PAYLOAD_TOO_LARGE
        );
        for text in ["x".repeat(501), "two\nlines".into()] {
            assert_eq!(
                latest_note(
                    &st,
                    &[],
                    &[("discord_user_id", "11111111111111111"), ("note", &text)]
                )
                .await
                .status(),
                StatusCode::BAD_REQUEST
            );
        }
        assert!(!st.data_dir.join("pairs/1/notes").exists());
        for _ in 0..50 {
            st.conn()
                .unwrap()
                .execute(
                    "INSERT INTO pair_notes(pair_id,note,created) VALUES(1,'sample',?1)",
                    [db::now()],
                )
                .unwrap();
        }
        assert_eq!(
            latest_note(
                &st,
                &[],
                &[("discord_user_id", "11111111111111111"), ("note", "sample")]
            )
            .await
            .status(),
            StatusCode::TOO_MANY_REQUESTS
        );
        std::fs::remove_dir_all(&st.data_dir).unwrap();
    }

    async fn pair_attach(
        st: &Arc<AppState>,
        id: i64,
        files: &[(&str, &str, &str)],
        fields: &[(&str, &str)],
    ) -> Response {
        pair_call(
            st,
            "POST",
            &format!("/api/bot/pairs/{id}/step"),
            Some("bot-secret"),
            "multipart/form-data; boundary=pairs-boundary",
            axum::body::Body::from(pair_body(files, fields)),
        )
        .await
    }

    #[tokio::test]
    async fn embedded_previews_after_direct_and_bundle_storage_use_existing_routes() {
        use crate::pairs::thumbnails::{fixture_png, fixture_zip};
        let mut st = owner_state();
        Arc::get_mut(&mut st).unwrap().pair_inspector =
            Some(|_, _, ext| Ok((if ext == "fcstd" { "FreeCAD" } else { "STEP" }.into(), None)));
        let png = fixture_png(12, 8);
        let native = fixture_zip(&[("thumbnails/Thumbnail.png", &png)]);
        let mut body = b"--pairs-boundary\r\nContent-Disposition: form-data; name=\"native\"; filename=\"part.FCStd\"\r\n\r\n".to_vec();
        body.extend(&native);
        body.extend(b"\r\n--pairs-boundary\r\nContent-Disposition: form-data; name=\"discord_user_id\"\r\n\r\n12345678901234567\r\n--pairs-boundary--\r\n");
        let response = pair_call(
            &st,
            "POST",
            "/api/bot/pairs",
            Some("bot-secret"),
            "multipart/form-data; boundary=pairs-boundary",
            body.into(),
        )
        .await;
        assert_eq!(response.status(), StatusCode::CREATED);
        let v = bot_volunteer(&st, "embedded-preview", None, "");
        // Different native hash from the direct upload, same embedded thumbnail.
        let bundle_native = fixture_zip(&[
            ("thumbnails/Thumbnail.png", &png),
            ("Document.xml", b"bundle"),
        ]);
        let bundle = bundle_zip(&[
            ("part.fcstd", &bundle_native),
            ("part.step", b"ISO-10303-21;"),
        ]);
        assert_eq!(
            bundle_upload(&st, &format!("/v/{}/files/bundle", v.token), bundle)
                .await
                .status(),
            StatusCode::SEE_OTHER
        );
        let (status, summary) = bundle_finished(&st, 1).await;
        assert_eq!(status, "done", "{summary}");
        assert_eq!(summary["paired"].as_array().unwrap().len(), 1);
        for id in [1, 2] {
            tokio::time::timeout(std::time::Duration::from_secs(10), async {
                loop {
                    if st
                        .data_dir
                        .join(format!("pairs/{id}/embedded-preview.txt"))
                        .is_file()
                    {
                        break;
                    }
                    tokio::time::sleep(std::time::Duration::from_millis(10)).await;
                }
            })
            .await
            .unwrap();
            let card = pair_json(
                bot_call(
                    &st,
                    &format!("/api/bot/pairs/{id}"),
                    Some("bot-secret"),
                    None,
                )
                .await,
            )
            .await;
            assert_eq!(card["preview_ready"], true);
            for response in [
                bot_call(
                    &st,
                    &format!("/api/bot/pairs/{id}/preview"),
                    Some("bot-secret"),
                    None,
                )
                .await,
                owner_call(
                    &st,
                    &format!("/owner/pairs/{id}/preview"),
                    Some("raykholo@github"),
                )
                .await,
            ] {
                assert_eq!(response.status(), StatusCode::OK);
                assert_eq!(response.headers()[header::CONTENT_TYPE], "image/png");
                assert_eq!(
                    axum::body::to_bytes(response.into_body(), 4096)
                        .await
                        .unwrap()
                        .as_ref(),
                    png
                );
            }
        }
        // The checker can still replace an automatically extracted image.
        let mut checker = b"\x89PNG\r\n\x1a\n".to_vec();
        checker.extend(13u32.to_be_bytes());
        checker.extend(b"IHDR");
        checker.extend(1200u32.to_be_bytes());
        checker.extend(800u32.to_be_bytes());
        checker.extend([8, 2, 0, 0, 0, 0, 0, 0, 0]);
        assert_eq!(
            pair_call(
                &st,
                "POST",
                "/api/check/pairs/1/preview",
                Some("check-secret"),
                "image/png",
                checker.clone().into()
            )
            .await
            .status(),
            StatusCode::NO_CONTENT
        );
        assert_eq!(
            std::fs::read(st.data_dir.join("pairs/1/preview.png")).unwrap(),
            checker
        );
        std::fs::remove_dir_all(&st.data_dir).unwrap();
    }

    #[tokio::test]
    async fn pairs_attach_step_success_and_conflicts() {
        use sha2::{Digest, Sha256};
        use std::os::unix::fs::PermissionsExt;
        let mut st = pair_state();
        Arc::get_mut(&mut st).unwrap().pair_inspector = Some(|prog, path, ext| {
            if ext == "stp" {
                assert!(std::fs::read(path).unwrap().starts_with(b"ISO-10303-21;"));
                Ok(("STEP".into(), None))
            } else {
                crate::pairs::fixture_inspect(prog, path, ext)
            }
        });
        let user = [("discord_user_id", "12345678901234567")];
        let step = "ISO-10303-21; HEADER; FILE_SCHEMA(('AP242')); ENDSEC;";
        for i in 0..10 {
            let native = format!(r#"{{"format":"creo","version":"{i}"}}"#);
            assert_eq!(
                pair_upload(&st, &[("native", "part.prt", &native)], &user)
                    .await
                    .status(),
                StatusCode::CREATED
            );
        }
        st.conn().unwrap().execute("UPDATE pairs SET status='fail',reason='Old result.',metrics='{}',losses='[]',cadmpeg_rev='old',updated=0,checked_at=60 WHERE id=1", []).unwrap();
        let r = pair_attach(&st, 1, &[("step", "part.STP", step)], &user).await;
        assert_eq!(r.status(), StatusCode::OK);
        assert_eq!(r.headers()[header::CACHE_CONTROL], "no-store");
        let attached = pair_json(r).await;
        assert_eq!(attached["status"], "new");
        assert!(attached["checked_at"].is_null());
        assert_eq!(attached["reason"], serde_json::Value::Null);
        assert_eq!(attached["has_step"], true);
        assert_eq!(attached["step_schema"], "AP242");
        let get = bot_call(
            &st,
            "/api/bot/pairs/1?discord_user_id=12345678901234567",
            Some("bot-secret"),
            None,
        )
        .await;
        assert_eq!(pair_json(get).await, attached);
        let path = st.data_dir.join("pairs/1/step.step");
        assert_eq!(std::fs::read(&path).unwrap(), step.as_bytes());
        assert_eq!(
            std::fs::metadata(path).unwrap().permissions().mode() & 0o777,
            0o600
        );
        {
            let c = st.conn().unwrap();
            c.query_row("SELECT step_sha256,step_size,step_schema,status,reason,metrics,losses,cadmpeg_rev,updated FROM pairs WHERE id=1", [], |r| {
                assert_eq!(r.get::<_, String>(0)?, format!("{:x}", Sha256::digest(step.as_bytes())));
                assert_eq!(r.get::<_, i64>(1)?, step.len() as i64);
                assert_eq!(r.get::<_, String>(2)?, "AP242");
                assert_eq!(r.get::<_, String>(3)?, "new");
                for i in 4..8 { assert!(r.get::<_, Option<String>>(i)?.is_none()); }
                assert!(r.get::<_, i64>(8)? > 0);
                Ok(())
            }).unwrap();
        }
        let files = [("step", "part.step", step)];
        for id in [1, 2, 999] {
            let r = pair_attach(&st, id, &files, &[("discord_user_id", "98765432109876543")]).await;
            assert_eq!(r.status(), StatusCode::NOT_FOUND);
            assert_eq!(pair_json(r).await["error"], "Not found.");
        }
        let r = pair_attach(&st, 1, &files, &user).await;
        assert_eq!(r.status(), StatusCode::CONFLICT);
        assert_eq!(
            pair_json(r).await["error"],
            "This pair already has a STEP export."
        );
        st.conn()
            .unwrap()
            .execute("UPDATE pairs SET created=created-86401 WHERE id=2", [])
            .unwrap();
        let r = pair_attach(&st, 2, &files, &user).await;
        assert_eq!(r.status(), StatusCode::CONFLICT);
        assert_eq!(pair_json(r).await["error"], "A STEP export can be added within 24 hours of sending the CAD file. Send the pair again with both files.");
        assert!(!st.data_dir.join("pairs/2/step.step").exists());
        assert!(std::fs::read_dir(st.data_dir.join("pairs"))
            .unwrap()
            .all(|e| !e
                .unwrap()
                .file_name()
                .to_string_lossy()
                .starts_with(".incoming-")));
        std::fs::remove_dir_all(&st.data_dir).unwrap();
    }

    #[tokio::test]
    async fn pairs_attach_step_rejects_invalid_multipart_and_formats() {
        let st = pair_state();
        let user = [("discord_user_id", "12345678901234567")];
        pair_upload(
            &st,
            &[("native", "part.prt", r#"{"format":"creo"}"#)],
            &user,
        )
        .await;
        let step = r#"{"format":"step"}"#;
        for files in [
            vec![("step", "part.prt", step)],
            vec![("step", "part.step", r#"{"format":"creo"}"#)],
            vec![("native", "part.prt", r#"{"format":"creo"}"#)],
            vec![("other", "part.step", step)],
            vec![("step", "part.step", step), ("step", "other.stp", step)],
            vec![("step", "part.step", step), ("native", "part.prt", step)],
            vec![],
        ] {
            let r = pair_attach(&st, 1, &files, &user).await;
            assert_eq!(r.status(), StatusCode::BAD_REQUEST);
            assert!(pair_json(r).await["error"].is_string());
        }
        for fields in [
            vec![],
            vec![("discord_user_id", "invalid")],
            vec![user[0], user[0]],
            vec![user[0], ("note", "extra")],
            vec![user[0], ("step", "text")],
        ] {
            assert_eq!(
                pair_attach(&st, 1, &[("step", "part.step", step)], &fields)
                    .await
                    .status(),
                StatusCode::BAD_REQUEST
            );
        }
        use futures_util::StreamExt;
        let head = "--pairs-boundary\r\nContent-Disposition: form-data; name=\"step\"; filename=\"big.step\"\r\n\r\n";
        let chunks = std::iter::once(Ok::<_, std::io::Error>(head.as_bytes().to_vec()))
            .chain((0..478).map(|_| Ok(vec![b'x'; 1024 * 1024])))
            .chain(std::iter::once(Ok(b"\r\n--pairs-boundary--\r\n".to_vec())));
        let r = pair_call(
            &st,
            "POST",
            "/api/bot/pairs/1/step",
            Some("bot-secret"),
            "multipart/form-data; boundary=pairs-boundary",
            axum::body::Body::from_stream(futures_util::stream::iter(chunks).boxed()),
        )
        .await;
        assert_eq!(r.status(), StatusCode::PAYLOAD_TOO_LARGE);
        let too_large = pair_json(r).await;
        assert!(too_large["error"].is_string());
        assert!(!st.data_dir.join("pairs/1/step.step").exists());
        assert_eq!(
            std::fs::read_dir(st.data_dir.join("pairs"))
                .unwrap()
                .count(),
            1
        );
        std::fs::remove_dir_all(&st.data_dir).unwrap();
    }

    #[tokio::test]
    async fn an_oversized_request_is_rejected_in_either_part_order() {
        use futures_util::StreamExt;
        let st = pair_state();
        let user = [("discord_user_id", "12345678901234567")];
        let path = upload_link_path(&st).await;
        let cad = r#"{"format":"creo","version":"1"}"#;
        let part = |name: &str, file: &str, body: Vec<Vec<u8>>| {
            let head = format!(
                "--pairs-boundary\r\nContent-Disposition: form-data; name=\"{name}\"; filename=\"{file}\"\r\n\r\n"
            );
            let mut v = vec![head.into_bytes()];
            v.extend(body);
            v.push(b"\r\n".to_vec());
            v
        };
        let big = || {
            (0..478)
                .map(|_| vec![b'x'; 1024 * 1024])
                .collect::<Vec<_>>()
        };
        let stream = |parts: Vec<Vec<Vec<u8>>>| {
            let mut chunks: Vec<Vec<u8>> = parts.into_iter().flatten().collect();
            chunks.push(b"--pairs-boundary--\r\n".to_vec());
            axum::body::Body::from_stream(
                futures_util::stream::iter(chunks.into_iter().map(Ok::<_, std::io::Error>)).boxed(),
            )
        };
        for (i, step_first) in [false, true].into_iter().enumerate() {
            let cad = cad.replace('1', &(i + 1).to_string());
            let native = part("native", "part.prt", vec![cad.clone().into_bytes()]);
            let step = part("step", "big.step", big());
            let note = part("discord_user_id", "", vec![user[0].1.as_bytes().to_vec()]);
            // A text field has no filename, so build it without one.
            let note = {
                let mut n = note;
                n[0] = b"--pairs-boundary\r\nContent-Disposition: form-data; name=\"discord_user_id\"\r\n\r\n".to_vec();
                n
            };
            let parts = if step_first {
                vec![note, step, native]
            } else {
                vec![note, native, step]
            };
            let r = pair_call(
                &st,
                "POST",
                "/api/bot/pairs",
                Some("bot-secret"),
                "multipart/form-data; boundary=pairs-boundary",
                stream(parts),
            )
            .await;
            assert_eq!(r.status(), StatusCode::PAYLOAD_TOO_LARGE);
        }
        assert!(!st.data_dir.join("pairs/1/step.step").exists());
        assert!(std::fs::read_dir(st.data_dir.join("pairs"))
            .unwrap()
            .all(|e| !e
                .unwrap()
                .file_name()
                .to_string_lossy()
                .starts_with(".incoming-")));
        // Rejected requests leave no charged storage.
        let native = part(
            "native",
            "link.prt",
            vec![br#"{"format":"creo","version":"9"}"#.to_vec()],
        );
        let r = pair_call(
            &st,
            "POST",
            &format!("{path}/files"),
            None,
            "multipart/form-data; boundary=pairs-boundary",
            stream(vec![part("step", "big.step", big()), native]),
        )
        .await;
        assert_eq!(r.status(), StatusCode::PAYLOAD_TOO_LARGE);
        let used: i64 = st
            .conn()
            .unwrap()
            .query_row("SELECT bytes_used FROM upload_links", [], |r| r.get(0))
            .unwrap();
        assert_eq!(used, 0);
        // An oversized CAD file still refuses the whole upload.
        let r = pair_call(
            &st,
            "POST",
            "/api/bot/pairs",
            Some("bot-secret"),
            "multipart/form-data; boundary=pairs-boundary",
            stream(vec![part("native", "big.prt", big())]),
        )
        .await;
        assert_eq!(r.status(), StatusCode::PAYLOAD_TOO_LARGE);
        std::fs::remove_dir_all(&st.data_dir).unwrap();
    }

    #[tokio::test]
    async fn step_problems_are_named_when_attaching_and_leave_the_cad_file_saved_on_submit() {
        use crate::pairs::{STEP_NO_SOLIDS, STEP_TIMEOUT, STEP_UNREADABLE};
        let mut st = pair_state();
        Arc::get_mut(&mut st).unwrap().pair_inspector = Some(|prog, path, ext| {
            if ext == "step" {
                match std::fs::read_to_string(&path)?.as_str() {
                    "timeout" => Err(crate::pairs::step_error(STEP_TIMEOUT)),
                    "unreadable" => Err(crate::pairs::step_error(STEP_UNREADABLE)),
                    "no_solids" => Err(crate::pairs::step_error(STEP_NO_SOLIDS)),
                    _ => Ok(("STEP".into(), None)),
                }
            } else {
                crate::pairs::fixture_inspect(prog, path, ext)
            }
        });
        let user = [("discord_user_id", "12345678901234567")];
        let native = ("native", "part.prt", r#"{"format":"creo"}"#);
        for (i, code) in ["timeout", "unreadable", "no_solids"]
            .into_iter()
            .enumerate()
        {
            // Submitting: the CAD file is kept, the STEP is not.
            let note = format!("note {i}");
            let fields = [user[0], ("note", note.as_str())];
            let cad = format!(r#"{{"format":"creo","version":"{i}"}}"#);
            let r = pair_upload(
                &st,
                &[("native", "part.prt", &cad), ("step", "part.step", code)],
                &fields,
            )
            .await;
            assert_eq!(r.status(), StatusCode::CREATED);
            let saved = pair_json(r).await;
            assert_eq!(saved["has_step"], false);
            assert_eq!(saved["step_problem"], code);
            assert!(saved["step_note"]
                .as_str()
                .unwrap()
                .starts_with("Saved without the STEP: "));
            // Attaching later: refused with the same code, the pair stays without a STEP.
            let id = saved["id"].as_i64().unwrap();
            let r = pair_attach(&st, id, &[("step", "part.step", code)], &user).await;
            assert_eq!(r.status(), StatusCode::BAD_REQUEST);
            let refused = pair_json(r).await;
            assert_eq!(refused["step_problem"], code);
            assert!(!refused["error"].as_str().unwrap().contains("CAD format"));
        }
        // A CAD file the reader refuses keeps its own reason, with no step_problem.
        let r = pair_upload(&st, &[native, ("step", "part.step", "invalid")], &user).await;
        assert!(pair_json(r).await.get("step_problem").is_none());
        // The send page hears the same note, so a person sees that the STEP wasn't kept.
        let path = upload_link_path(&st).await;
        let r = {
            use tower::ServiceExt;
            router(st.clone())
                .oneshot(
                    axum::http::Request::builder()
                        .method("POST")
                        .uri(format!("{path}/files"))
                        .header(header::ACCEPT, "application/json")
                        .header(
                            header::CONTENT_TYPE,
                            "multipart/form-data; boundary=pairs-boundary",
                        )
                        .body(axum::body::Body::from(pair_body(
                            &[
                                (
                                    "native",
                                    "link.prt",
                                    r#"{"format":"creo","version":"link"}"#,
                                ),
                                ("step", "link.step", "no_solids"),
                            ],
                            &[],
                        )))
                        .unwrap(),
                )
                .await
                .unwrap()
        };
        assert_eq!(r.status(), StatusCode::OK);
        let sent = pair_json(r).await;
        assert_eq!(sent["ok"], true);
        assert_eq!(
            sent["note"],
            format!("Saved without the STEP: {STEP_NO_SOLIDS}")
        );
        std::fs::remove_dir_all(&st.data_dir).unwrap();
    }

    #[tokio::test]
    async fn pairs_attach_step_uses_bot_guard() {
        let mut st = pair_state();
        for token in [None, Some("wrong"), Some("bot-secret")] {
            if token == Some("bot-secret") {
                Arc::get_mut(&mut st).unwrap().bot = None;
            }
            let r = pair_call(
                &st,
                "POST",
                "/api/bot/pairs/1/step",
                token,
                "text/plain",
                axum::body::Body::from("malformed"),
            )
            .await;
            assert_eq!(r.status(), StatusCode::NOT_FOUND);
            assert!(axum::body::to_bytes(r.into_body(), 1000)
                .await
                .unwrap()
                .is_empty());
        }
        std::fs::remove_dir_all(&st.data_dir).unwrap();
    }

    #[tokio::test]
    async fn pairs_duplicate_intake_keeps_or_adds_step() {
        use sha2::{Digest, Sha256};
        let mut st = pair_state();
        Arc::get_mut(&mut st).unwrap().pair_inspector = Some(|prog, path, ext| {
            if std::fs::read(&path)?.starts_with(b"ISO-10303-21;") {
                Ok(("STEP".into(), None))
            } else {
                crate::pairs::fixture_inspect(prog, path, ext)
            }
        });
        let user = [
            ("discord_user_id", "12345678901234567"),
            ("note", "Original note"),
        ];
        let native = ("native", "part.prt", r#"{"format":"creo"}"#);
        let step = (
            "step",
            "dir/export\t.stp",
            "ISO-10303-21; HEADER; FILE_SCHEMA(('AP242')); ENDSEC;",
        );
        let r = pair_upload(&st, &[native], &user).await;
        assert_eq!(r.status(), StatusCode::CREATED);
        let original = pair_json(r).await;
        assert!(original.get("duplicate").is_none());
        let r = pair_upload(&st, &[native], &user).await;
        assert_eq!(r.status(), StatusCode::OK);
        let plain = pair_json(r).await;
        assert_eq!(plain["duplicate"], "plain");
        assert_eq!(plain["has_step"], false);
        let mut expected = original.clone();
        expected["duplicate"] = serde_json::json!("plain");
        assert_eq!(plain, expected);
        st.conn().unwrap().execute_batch("UPDATE pairs SET created=created-172800,status='fail',reason='old',metrics='{}',losses='[]',cadmpeg_rev='old',checked_at=60;").unwrap();
        std::fs::write(st.data_dir.join("pairs/1/preview.png"), b"old preview").unwrap();
        // A bad replacement does not clear the original check or preview.
        assert_eq!(
            pair_upload(&st, &[native, ("step", "bad.step", "invalid")], &user)
                .await
                .status(),
            StatusCode::BAD_REQUEST
        );
        assert!(st.data_dir.join("pairs/1/preview.png").exists());
        let r = pair_upload(&st, &[native, step], &user).await;
        assert_eq!(r.status(), StatusCode::OK);
        let added = pair_json(r).await;
        assert_eq!(added["id"], 1);
        assert_eq!(added["duplicate"], "step_added");
        assert_eq!(added["has_step"], true);
        assert_eq!(added["step_name"], "export.stp");
        assert_eq!(added["step_schema"], "AP242");
        assert_eq!(added["status"], "new");
        assert_eq!(added["note"], "Original note");
        assert_eq!(added["preview_ready"], false);
        for key in ["reason", "metrics", "cadmpeg_rev", "checked_at"] {
            assert!(added[key].is_null(), "{key}");
        }
        assert!(!st.data_dir.join("pairs/1/preview.png").exists());
        let stored = st.data_dir.join("pairs/1/step.step");
        assert_eq!(std::fs::read_to_string(&stored).unwrap(), step.2);
        let r = pair_upload(&st, &[native, ("step", "renamed.stp", step.2)], &user).await;
        assert_eq!(r.status(), StatusCode::OK);
        let same = pair_json(r).await;
        expected = added.clone();
        expected["duplicate"] = serde_json::json!("same_step");
        assert_eq!(same, expected);
        let conflict = (
            "step",
            "folder/different\t.stp",
            r#"{"format":"step","version":"different"}"#,
        );
        let r = pair_upload(&st, &[native, conflict], &user).await;
        assert_eq!(r.status(), StatusCode::OK);
        expected["duplicate"] = serde_json::json!("step_conflict");
        assert_eq!(pair_json(r).await, expected);
        assert_eq!(std::fs::read_to_string(&stored).unwrap(), step.2);
        let c = st.conn().unwrap();
        let line: String = c
            .query_row("SELECT step_conflict FROM pairs WHERE id=1", [], |r| {
                r.get(0)
            })
            .unwrap();
        assert!(line.contains(&format!("{:x}", Sha256::digest(conflict.2.as_bytes()))));
        assert!(line.contains("different.stp"));
        assert!(line.contains(&crate::html::date(db::now())));
        assert!(!line.chars().any(char::is_control));
        assert!(crate::pairs::admin_html(&st, &c).unwrap().contains(&line));
        assert_eq!(
            c.query_row("SELECT COUNT(*) FROM pairs", [], |r| r.get::<_, i64>(0))
                .unwrap(),
            1
        );
        assert!(c
            .query_row("SELECT losses FROM pairs", [], |r| r
                .get::<_, Option<String>>(0))
            .unwrap()
            .is_none());
        drop(c);
        assert!(std::fs::read_dir(st.data_dir.join("pairs"))
            .unwrap()
            .all(|p| !p
                .unwrap()
                .file_name()
                .to_string_lossy()
                .starts_with(".incoming")));
        std::fs::remove_dir_all(&st.data_dir).unwrap();
    }

    #[tokio::test]
    async fn pairs_duplicate_page_adds_step_and_explains_each_case() {
        let st = pair_state();
        let v = bot_volunteer(&st, "pair-helper", None, "");
        let native = ("native", "part.prt", r#"{"format":"creo"}"#);
        let step = ("step", "export.step", r#"{"format":"step"}"#);
        // Sign in and use the actual /me/files form route with its session cookie.
        use tower::ServiceExt;
        let signin = router(st.clone())
            .oneshot(
                axum::http::Request::builder()
                    .uri(format!("/v/{}/files", v.token))
                    .header(header::ACCEPT, "text/html")
                    .body(axum::body::Body::empty())
                    .unwrap(),
            )
            .await
            .unwrap();
        let cookie = signin.headers()[header::SET_COOKIE]
            .to_str()
            .unwrap()
            .split(';')
            .next()
            .unwrap()
            .to_string();
        let call = |method: &str, uri: &str, body: String| {
            use tower::ServiceExt;
            router(st.clone()).oneshot(
                axum::http::Request::builder()
                    .method(method)
                    .uri(uri)
                    .header(header::COOKIE, &cookie)
                    .header(
                        header::CONTENT_TYPE,
                        "multipart/form-data; boundary=pairs-boundary",
                    )
                    .body(axum::body::Body::from(body))
                    .unwrap(),
            )
        };
        assert_eq!(
            call("POST", "/me/files", pair_body(&[native], &[]))
                .await
                .unwrap()
                .status(),
            StatusCode::SEE_OTHER
        );
        st.conn().unwrap().execute_batch("UPDATE pairs SET created=created-172800,status='fail',reason='old',metrics='{}',losses='[]',cadmpeg_rev='old',checked_at=60;").unwrap();
        std::fs::write(st.data_dir.join("pairs/1/preview.png"), b"old").unwrap();
        for (files, kind, message) in [
            (
                vec![native],
                "plain",
                "Your existing submission is unchanged.",
            ),
            (
                vec![native, step],
                "step_added",
                "Your STEP export was added",
            ),
            (
                vec![native, step],
                "same_step",
                "This CAD file and STEP export were already sent.",
            ),
            (
                vec![
                    native,
                    (
                        "step",
                        "other.step",
                        r#"{"format":"step","version":"other"}"#,
                    ),
                ],
                "step_conflict",
                "We kept the first export",
            ),
        ] {
            let response = call("POST", "/me/files", pair_body(&files, &[]))
                .await
                .unwrap();
            assert_eq!(response.status(), StatusCode::SEE_OTHER);
            let location = response.headers()[header::LOCATION].to_str().unwrap();
            assert_eq!(location, format!("/me/files?duplicate={kind}"));
            let response = call("GET", location, String::new()).await.unwrap();
            assert_eq!(response.status(), StatusCode::OK);
            let html = String::from_utf8(
                axum::body::to_bytes(response.into_body(), 100_000)
                    .await
                    .unwrap()
                    .to_vec(),
            )
            .unwrap();
            assert!(html.contains(message), "{kind}");
        }
        let card =
            pair_json(bot_call(&st, "/api/bot/pairs/1", Some("bot-secret"), None).await).await;
        assert_eq!(card["has_step"], true);
        assert_eq!(card["step_name"], "export.step");
        assert_eq!(card["status"], "new");
        assert!(card["checked_at"].is_null());
        assert!(!st.data_dir.join("pairs/1/preview.png").exists());
        assert_eq!(
            std::fs::read_to_string(st.data_dir.join("pairs/1/step.step")).unwrap(),
            step.2
        );
        std::fs::remove_dir_all(&st.data_dir).unwrap();
    }

    #[tokio::test]
    async fn pairs_report_group_lookup_preserves_list_order_and_cursor() {
        let st = pair_state();
        let report = "f0123456789abcdef";
        let first = pair_json(
            pair_upload(
                &st,
                &[("native", "synthetic.prt", r#"{"format":"creo"}"#)],
                &[
                    ("discord_user_id", "12345678901234567"),
                    ("report_id", report),
                ],
            )
            .await,
        )
        .await;
        assert_eq!(first["report_id"], report);
        assert!(first["report_group"].is_null());
        {
            let c = st.conn().unwrap();
            c.execute(
                "INSERT INTO report_groups(id,signature,seq) VALUES(1,'synthetic',1)",
                [],
            )
            .unwrap();
            c.execute(
                "INSERT INTO reports(id,received,signature_group) VALUES(?1,1,1)",
                [report],
            )
            .unwrap();
        }
        let second = pair_json(
            pair_upload(
                &st,
                &[(
                    "native",
                    "synthetic.prt",
                    r#"{"format":"creo","version":"2"}"#,
                )],
                &[
                    ("discord_user_id", "12345678901234567"),
                    ("report_id", report),
                ],
            )
            .await,
        )
        .await;
        assert_eq!(second["report_group"], 1);
        let rows = pair_json(bot_call(&st, "/api/bot/pairs", Some("bot-secret"), None).await).await;
        assert_eq!(rows["pairs"][0]["id"], 1);
        assert_eq!(rows["pairs"][1]["id"], 2);
        assert_eq!(rows["pairs"][0]["report_group"], 1);
        let rows = pair_json(
            bot_call(
                &st,
                "/api/bot/pairs?after=1&limit=1",
                Some("bot-secret"),
                None,
            )
            .await,
        )
        .await;
        assert_eq!(rows["pairs"].as_array().unwrap().len(), 1);
        assert_eq!(rows["pairs"][0]["id"], 2);
        let response = bot_call(
            &st,
            &format!("/admin/{}/reports/{report}", st.admin_token),
            None,
            None,
        )
        .await;
        assert_eq!(response.status(), StatusCode::OK);
        let html = String::from_utf8(
            axum::body::to_bytes(response.into_body(), 1_000_000)
                .await
                .unwrap()
                .to_vec(),
        )
        .unwrap();
        assert!(html.contains("href=\"/owner/pairs/1\""));
        assert!(html.contains("href=\"/owner/pairs/2\""));
        std::fs::remove_dir_all(&st.data_dir).unwrap();
    }

    #[tokio::test]
    async fn pairs_report_ids_invalid_values_are_ignored() {
        let st = pair_state();
        let long = "x".repeat(4096);
        for (i, report) in [
            "",
            "bad/id",
            "é",
            long.as_str(),
            "f0123456789abcdef",
            "desktop.Report_1-abc",
        ]
        .iter()
        .enumerate()
        {
            let native = format!(r#"{{"format":"creo","version":"{i}"}}"#);
            let response = pair_upload(
                &st,
                &[("native", "synthetic.prt", &native)],
                &[
                    ("discord_user_id", "12345678901234567"),
                    ("report_id", report),
                ],
            )
            .await;
            assert_eq!(response.status(), StatusCode::CREATED);
            let row = pair_json(response).await;
            if i < 4 {
                assert!(row["report_id"].is_null());
            } else {
                assert_eq!(row["report_id"], *report);
            }
            assert!(row["report_group"].is_null());
            let request = serde_json::json!({"url":format!("https://example.invalid/{i}"),"discord_user_id":"12345678901234567","discord_username":"synthetic","report_id":report}).to_string();
            let response =
                bot_call(&st, "/api/bot/fetches", Some("bot-secret"), Some(&request)).await;
            assert_eq!(response.status(), StatusCode::ACCEPTED);
            let id = pair_json(response).await["id"].as_i64().unwrap();
            let stored: Option<String> = st.conn().unwrap().query_row("SELECT report_id FROM upload_links WHERE id=(SELECT storage_link_id FROM fetches WHERE id=?1)",[id], |r| r.get(0)).unwrap();
            assert_eq!(stored.as_deref(), (i >= 4).then_some(*report));
        }
        for (i, report) in [
            serde_json::json!(42),
            serde_json::json!({}),
            serde_json::json!(true),
        ]
        .iter()
        .enumerate()
        {
            let request = serde_json::json!({"url":format!("https://example.invalid/typed-{i}"),"discord_user_id":"12345678901234567","discord_username":"synthetic","report_id":report}).to_string();
            assert_eq!(
                bot_call(&st, "/api/bot/fetches", Some("bot-secret"), Some(&request))
                    .await
                    .status(),
                StatusCode::ACCEPTED
            );
        }
        // Fetch accounting rows do not consume the allowance for report upload links.
        for _ in 0..3 {
            assert_eq!(
                report_link_create(&st, "synthetic").await.status(),
                StatusCode::CREATED
            );
        }
        std::fs::remove_dir_all(&st.data_dir).unwrap();
    }

    #[tokio::test]
    async fn pairs_cards_names_identity_list_and_preview() {
        use std::os::unix::fs::PermissionsExt;
        let st = pair_state();
        let v = bot_volunteer(&st, "card-helper", Some("helper_account"), "");
        db::match_discord(&st.conn().unwrap(), "helper_account", "12345678901234567").unwrap();
        crate::github_command(
            &st.conn().unwrap(),
            &["card-helper".into(), "helper-account".into()],
        )
        .unwrap();
        let user = [("discord_user_id", "12345678901234567")];
        let p = pair_json(
            pair_upload(
                &st,
                &[("native", "folder/sub/pa\trt.PRT", r#"{"format":"creo"}"#)],
                &user,
            )
            .await,
        )
        .await;
        assert_eq!(p["native_name"], "part.PRT");
        assert_eq!(p["github_username"], "helper-account");
        assert!(p["portal_login"].is_null());
        assert_eq!(
            pair_json(bot_call(&st, "/api/bot/pairs/1", Some("bot-secret"), None).await).await,
            p
        );
        let long = format!("{}.prt", "x".repeat(210));
        let p2 = pair_json(
            pair_upload(
                &st,
                &[("native", &long, r#"{"format":"creo","version":"2"}"#)],
                &user,
            )
            .await,
        )
        .await;
        assert_eq!(p2["native_name"].as_str().unwrap().chars().count(), 200);
        let portal = pair_body(&[("native", "own.prt", r#"{"format":"creo"}"#)], &[]);
        assert_eq!(
            pair_call(
                &st,
                "POST",
                &format!("/v/{}/files", v.token),
                None,
                "multipart/form-data; boundary=pairs-boundary",
                axum::body::Body::from(portal)
            )
            .await
            .status(),
            StatusCode::SEE_OTHER
        );
        let own =
            pair_json(bot_call(&st, "/api/bot/pairs/3", Some("bot-secret"), None).await).await;
        assert_eq!(own["portal_login"], "card-helper");
        assert_eq!(own["github_username"], "helper-account");
        // A volunteer's portal upload carries the Discord account on record for them.
        st.conn().unwrap().execute("UPDATE volunteers SET discord_user_id='42345678901234567',discord_username='card_helper' WHERE id=?1",[v.id]).unwrap();
        let own =
            pair_json(bot_call(&st, "/api/bot/pairs/3", Some("bot-secret"), None).await).await;
        assert_eq!(own["discord_user_id"], "42345678901234567");
        assert_eq!(own["discord_username"], "card_helper");
        // Additional rows exercise both the default and maximum page sizes without intake rate limits.
        st.conn().unwrap().execute_batch("WITH RECURSIVE n(x) AS (SELECT 4 UNION ALL SELECT x+1 FROM n WHERE x<105)
            INSERT INTO pairs(id,discord_user_id,source,program,native_ext,native_sha256,native_size,created,updated)
            SELECT x,'12345678901234567','discord','Creo','prt','hash-'||x,1,0,0 FROM n;").unwrap();
        for (query, count, first) in [
            ("", 50, 1),
            ("?limit=500", 100, 1),
            ("?after=2&limit=2", 2, 3),
            ("?after=104", 1, 105),
            ("?limit=0", 0, 0),
        ] {
            let list = pair_json(
                bot_call(
                    &st,
                    &format!("/api/bot/pairs{query}"),
                    Some("bot-secret"),
                    None,
                )
                .await,
            )
            .await;
            let rows = list["pairs"].as_array().unwrap();
            assert_eq!(rows.len(), count);
            if count > 0 {
                assert_eq!(rows[0]["id"], first);
            }
            assert!(rows
                .windows(2)
                .all(|r| r[0]["id"].as_i64() < r[1]["id"].as_i64()));
        }
        assert_eq!(
            bot_call(&st, "/api/bot/pairs", None, None).await.status(),
            StatusCode::NOT_FOUND
        );
        assert_eq!(
            bot_call(&st, "/api/bot/pairs/1/preview", Some("bot-secret"), None)
                .await
                .status(),
            StatusCode::NOT_FOUND
        );
        let mut png = b"\x89PNG\r\n\x1a\n".to_vec();
        png.extend(13u32.to_be_bytes());
        png.extend(b"IHDR");
        png.extend(1200u32.to_be_bytes());
        png.extend(800u32.to_be_bytes());
        png.extend([8, 2, 0, 0, 0, 0, 0, 0, 0]);
        let mut wrong = png.clone();
        wrong[16..20].copy_from_slice(&800u32.to_be_bytes());
        for (content_type, bytes, status) in [
            ("image/png", b"not PNG".to_vec(), StatusCode::BAD_REQUEST),
            ("image/png", wrong, StatusCode::BAD_REQUEST),
            (
                "application/octet-stream",
                png.clone(),
                StatusCode::BAD_REQUEST,
            ),
            (
                "image/png",
                vec![0; 2 * 1024 * 1024 + 1],
                StatusCode::PAYLOAD_TOO_LARGE,
            ),
            ("image/png", png.clone(), StatusCode::NO_CONTENT),
            ("image/png", png.clone(), StatusCode::NO_CONTENT),
        ] {
            let r = pair_call(
                &st,
                "POST",
                "/api/check/pairs/1/preview",
                Some("check-secret"),
                content_type,
                bytes.into(),
            )
            .await;
            assert_eq!(r.status(), status);
        }
        for token in [None, Some("bot-secret"), Some("wrong")] {
            assert_eq!(
                pair_call(
                    &st,
                    "POST",
                    "/api/check/pairs/1/preview",
                    token,
                    "image/png",
                    png.clone().into()
                )
                .await
                .status(),
                StatusCode::NOT_FOUND
            );
        }
        let card =
            pair_json(bot_call(&st, "/api/bot/pairs/1", Some("bot-secret"), None).await).await;
        assert_eq!(card["preview_source"], "native");
        for (query, status, expected) in [
            ("?source=step", StatusCode::NO_CONTENT, "step"),
            ("?source=invalid", StatusCode::BAD_REQUEST, "step"),
            ("?source=", StatusCode::BAD_REQUEST, "step"),
            ("?source=native", StatusCode::NO_CONTENT, "native"),
            ("?source=step", StatusCode::NO_CONTENT, "step"),
        ] {
            let response = pair_call(
                &st,
                "POST",
                &format!("/api/check/pairs/1/preview{query}"),
                Some("check-secret"),
                "image/png",
                png.clone().into(),
            )
            .await;
            assert_eq!(response.status(), status);
            let stored: Option<String> = st
                .conn()
                .unwrap()
                .query_row("SELECT preview_source FROM pairs WHERE id=1", [], |r| {
                    r.get(0)
                })
                .unwrap();
            assert_eq!(stored.as_deref(), Some(expected));
            let card =
                pair_json(bot_call(&st, "/api/bot/pairs/1", Some("bot-secret"), None).await).await;
            assert_eq!(card["preview_source"], expected);
            let list =
                pair_json(bot_call(&st, "/api/bot/pairs?limit=1", Some("bot-secret"), None).await)
                    .await;
            assert_eq!(list["pairs"][0]["preview_source"], expected);
        }
        // How the picture was made: the tools' own version lines, checked and kept.
        for (query, status) in [
            (
                "?source=native&reader=cadmpeg%200.6.7&renderer=solidcraft-cli%200.22.0",
                StatusCode::NO_CONTENT,
            ),
            ("?source=native&reader=%3Cb%3E", StatusCode::BAD_REQUEST),
        ] {
            let response = pair_call(
                &st,
                "POST",
                &format!("/api/check/pairs/1/preview{query}"),
                Some("check-secret"),
                "image/png",
                png.clone().into(),
            )
            .await;
            assert_eq!(response.status(), status);
        }
        let card =
            pair_json(bot_call(&st, "/api/bot/pairs/1", Some("bot-secret"), None).await).await;
        assert_eq!(card["preview_reader"], "cadmpeg 0.6.7");
        assert_eq!(card["preview_renderer"], "solidcraft-cli 0.22.0");
        let preview = bot_call(&st, "/api/bot/pairs/1/preview", Some("bot-secret"), None).await;
        assert_eq!(preview.status(), StatusCode::OK);
        assert_eq!(preview.headers()[header::CONTENT_TYPE], "image/png");
        assert_eq!(preview.headers()[header::CACHE_CONTROL], "no-store");
        assert_eq!(
            axum::body::to_bytes(preview.into_body(), 4096)
                .await
                .unwrap()
                .as_ref(),
            png
        );
        assert_eq!(
            std::fs::metadata(st.data_dir.join("pairs/1/preview.png"))
                .unwrap()
                .permissions()
                .mode()
                & 0o777,
            0o600
        );
        let card =
            pair_json(bot_call(&st, "/api/bot/pairs/1", Some("bot-secret"), None).await).await;
        assert_eq!(card["preview_ready"], true);
        let html = crate::pairs::admin_html(&st, &st.conn().unwrap()).unwrap();
        assert!(html.contains("part.PRT"));
        assert!(html.contains("/pairs/1/preview"));
        assert_eq!(
            bot_call(
                &st,
                &format!("/admin/{}/pairs/1/preview", st.admin_token),
                None,
                None
            )
            .await
            .status(),
            StatusCode::OK
        );
        assert_eq!(
            bot_call(&st, "/admin/wrong/pairs/1/preview", None, None)
                .await
                .status(),
            StatusCode::NOT_FOUND
        );
        let attached = pair_json(
            pair_attach(
                &st,
                1,
                &[("step", "dir/expo\trt.STP", r#"{"format":"step"}"#)],
                &user,
            )
            .await,
        )
        .await;
        assert_eq!(attached["step_name"], "export.STP");
        assert_eq!(attached["preview_ready"], false);
        assert!(!st.data_dir.join("pairs/1/preview.png").exists());
        assert_eq!(
            bot_call(&st, "/api/bot/pairs/1/preview", Some("bot-secret"), None)
                .await
                .status(),
            StatusCode::NOT_FOUND
        );
        std::fs::remove_dir_all(&st.data_dir).unwrap();
    }

    #[test]
    fn pairs_card_columns_migrate_without_inventing_names() {
        let path = std::env::temp_dir().join(format!(
            "fx-card-migration-{:032x}.db",
            rand::random::<u128>()
        ));
        let c = db::open(&path).unwrap();
        db::create_volunteer(&c, "card-helper", "private-token").unwrap();
        c.execute_batch("ALTER TABLE pairs DROP COLUMN native_name;
            ALTER TABLE pairs DROP COLUMN step_name;
            ALTER TABLE pairs DROP COLUMN step_conflict;
            ALTER TABLE pairs DROP COLUMN checked_at;
            ALTER TABLE volunteers DROP COLUMN github_username;
            INSERT INTO pairs(discord_user_id,source,program,native_ext,native_sha256,native_size,created,updated,status)
            VALUES('12345678901234567','discord','Creo','prt','hash',1,0,60,'pass');").unwrap();
        drop(c);
        let c = db::open(&path).unwrap();
        c.query_row(
            "SELECT native_name,step_name,checked_at,step_conflict FROM pairs",
            [],
            |r| {
                assert!(r.get::<_, Option<String>>(0)?.is_none());
                assert!(r.get::<_, Option<String>>(1)?.is_none());
                assert_eq!(r.get::<_, i64>(2)?, 60);
                assert!(r.get::<_, Option<String>>(3)?.is_none());
                Ok(())
            },
        )
        .unwrap();
        assert!(db::volunteer_by_handle(&c, "card-helper")
            .unwrap()
            .unwrap()
            .github_username
            .is_none());
        drop(c);
        let c = db::open(&path).unwrap();
        assert_eq!(
            c.query_row("SELECT COUNT(*) FROM pairs", [], |r| r.get::<_, i64>(0))
                .unwrap(),
            1
        );
        drop(c);
        std::fs::remove_file(path).unwrap();
    }

    #[test]
    fn pairs_github_cli_validation() {
        let st = pair_state();
        let v = bot_volunteer(&st, "card-helper", None, "");
        let c = st.conn().unwrap();
        for name in [
            "",
            "-a",
            "a-",
            "a--b",
            "a_b",
            "a.b",
            "a b",
            "é",
            &"a".repeat(40),
        ] {
            assert!(
                crate::github_command(&c, &[v.handle.clone(), name.into()]).is_err(),
                "{name}"
            );
        }
        for name in ["a", "A1-b2", &"a".repeat(39)] {
            crate::github_command(&c, &[v.handle.clone(), name.into()]).unwrap();
            assert_eq!(
                db::volunteer_by_id(&c, v.id)
                    .unwrap()
                    .unwrap()
                    .github_username
                    .as_deref(),
                Some(name)
            );
        }
        crate::github_command(&c, &[v.handle.clone(), "--clear".into()]).unwrap();
        assert!(db::volunteer_by_id(&c, v.id)
            .unwrap()
            .unwrap()
            .github_username
            .is_none());
        assert!(crate::github_command(&c, &[]).is_err());
        assert!(crate::github_command(&c, &["missing".into(), "valid".into()]).is_err());
        std::fs::remove_dir_all(&st.data_dir).unwrap();
    }

    #[test]
    fn pairs_step_schema_headers() {
        for (header, expected) in [
            ("FILE_SCHEMA(('CONFIG_CONTROL_DESIGN'));", Some("AP203")),
            ("file_schema ( ( 'ap203_schema' ) );", Some("AP203")),
            ("FILE_SCHEMA(('AUTOMOTIVE_DESIGN_CC2'));", Some("AP214")),
            ("FILE_SCHEMA(('ap214'));", Some("AP214")),
            (
                "FiLe_ScHeMa\n(\n(\n'AP242_MANAGED_MODEL_BASED_3D_ENGINEERING'\n)\n);",
                Some("AP242"),
            ),
            ("FILE_SCHEMA((\"ap242\"));", Some("AP242")),
            (
                "FILE_SCHEMA /* comment */ (('Future_Schema'));",
                Some("Future_Schema"),
            ),
            ("FILE_SCHEMA(('Future''Schema'));", Some("Future'Schema")),
            ("ISO-10303-21; HEADER; ENDSEC;", None),
            (
                "/* FILE_SCHEMA(('AP203')); */ 'FILE_SCHEMA((''AP214''));'",
                None,
            ),
            ("FILE_SCHEMA(('unterminated", None),
            ("", None),
        ] {
            assert_eq!(
                crate::pairs::step_schema(header.as_bytes()).as_deref(),
                expected,
                "{header}"
            );
        }
        let long = format!("FILE_SCHEMA(('{}'));", "é".repeat(70));
        assert_eq!(
            crate::pairs::step_schema(long.as_bytes()),
            Some("é".repeat(60))
        );
        let late = format!("{}FILE_SCHEMA(('AP242'));", " ".repeat(65536));
        assert_eq!(crate::pairs::step_schema(late.as_bytes()), None);
    }

    #[tokio::test]
    async fn pairs_step_schema_intake_and_responses() {
        let mut st = pair_state();
        Arc::get_mut(&mut st).unwrap().pair_inspector = Some(|prog, path, ext| {
            if ext == "stp" {
                Ok(("STEP".into(), None))
            } else {
                crate::pairs::fixture_inspect(prog, path, ext)
            }
        });
        for (i, schema) in [
            Some("AP203"),
            Some("AP214"),
            Some("AP242"),
            Some("Future_Schema"),
            None,
        ]
        .iter()
        .enumerate()
        {
            let native = format!(r#"{{"format":"creo","version":"{i}"}}"#);
            let header = schema
                .map(|s| format!("ISO-10303-21; HEADER; FILE_SCHEMA(('{}')); ENDSEC;", s))
                .unwrap_or_else(|| "ISO-10303-21; HEADER; ENDSEC;".into());
            let r = pair_upload(
                &st,
                &[
                    ("native", "part.prt", &native),
                    ("step", "part.stp", &header),
                ],
                &[("discord_user_id", "12345678901234567")],
            )
            .await;
            assert_eq!(r.status(), StatusCode::CREATED);
            let post = pair_json(r).await;
            let expected = serde_json::json!(schema);
            assert_eq!(post.get("step_schema"), Some(&expected));
            let id = post["id"].as_i64().unwrap();
            let get = pair_json(
                bot_call(
                    &st,
                    &format!("/api/bot/pairs/{id}?discord_user_id=12345678901234567"),
                    Some("bot-secret"),
                    None,
                )
                .await,
            )
            .await;
            assert_eq!(get.get("step_schema"), Some(&expected));
            let list =
                pair_json(bot_call(&st, "/api/check/pairs", Some("check-secret"), None).await)
                    .await;
            let row = list["pairs"]
                .as_array()
                .unwrap()
                .iter()
                .find(|p| p["id"] == id)
                .unwrap();
            assert_eq!(row.get("step_schema"), Some(&expected));
        }
        let html = crate::pairs::admin_html(&st, &st.conn().unwrap()).unwrap();
        assert!(html.contains("<th>STEP</th>"));
        assert!(html.contains("<td>AP242</td>"));
        assert!(html.contains("<td>Future_Schema</td>"));
        std::fs::remove_dir_all(&st.data_dir).unwrap();
    }

    #[tokio::test]
    async fn pairs_accept_duplicate_ownership_checker_and_admin() {
        use std::os::unix::fs::PermissionsExt;
        let st = pair_state();
        let files = [
            ("native", "part.PRT", r#"{"format":"creo","version":"7.0"}"#),
            ("step", "export.stp", r#"{"format":"step"}"#),
        ];
        let fields = [
            ("discord_user_id", "12345678901234567"),
            ("note", "a\nb\t<c>"),
            ("consent", "cc0"),
        ];
        let r = pair_upload(&st, &files, &fields).await;
        assert_eq!(r.status(), StatusCode::CREATED);
        let p = pair_json(r).await;
        let expected_keys = [
            "id",
            "program",
            "version",
            "has_step",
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
            "preview_ready",
            "preview_source",
            "preview_reader",
            "preview_renderer",
            "view_url",
            "metrics",
            "drawing",
            "models",
            "sheets",
            "has_pdf",
            "companions",
            "source_program",
            "report_id",
            "report_group",
        ];
        assert_eq!(p.as_object().unwrap().len(), expected_keys.len());
        for key in expected_keys {
            assert!(p.get(key).is_some(), "missing {key}");
        }
        assert_eq!(p["native_name"], "part.PRT");
        assert_eq!(p["step_name"], "export.stp");
        assert_eq!(p["native_size"], files[0].2.len());
        assert_eq!(p["step_size"], files[1].2.len());
        assert_eq!(p["note"], "ab<c>");
        assert_eq!(p["source"], "discord");
        assert_eq!(p["preview_ready"], false);
        assert_eq!(p.get("preview_source"), Some(&serde_json::Value::Null));
        assert!(p["created_at"].as_str().unwrap().ends_with('Z'));
        assert!(p["checked_at"].is_null());
        let r = pair_upload(&st, &files, &fields).await;
        assert_eq!(r.status(), StatusCode::OK);
        let mut duplicate = p.clone();
        duplicate["duplicate"] = serde_json::json!("same_step");
        assert_eq!(pair_json(r).await, duplicate);
        for file in ["native.prt", "step.step"] {
            assert_eq!(
                std::fs::metadata(st.data_dir.join("pairs/1").join(file))
                    .unwrap()
                    .permissions()
                    .mode()
                    & 0o777,
                0o600
            );
        }
        for (user, code) in [
            ("12345678901234567", StatusCode::OK),
            ("12345678901234568", StatusCode::NOT_FOUND),
        ] {
            let r = bot_call(
                &st,
                &format!("/api/bot/pairs/1?discord_user_id={user}"),
                Some("bot-secret"),
                None,
            )
            .await;
            assert_eq!(r.status(), code);
            if code == StatusCode::OK {
                let p = pair_json(r).await;
                assert_eq!(p["reason"], serde_json::Value::Null);
                assert_eq!(p.get("step_schema"), Some(&serde_json::Value::Null));
                assert_eq!(p["note"], "ab<c>");
            }
        }
        let list = pair_json(
            bot_call(
                &st,
                "/api/check/pairs?status=new",
                Some("check-secret"),
                None,
            )
            .await,
        )
        .await;
        assert_eq!(list["pairs"].as_array().unwrap().len(), 1);
        let keys = list["pairs"][0].as_object().unwrap();
        // Consent tells the VM checker which pairs go to the public runner.
        assert_eq!(keys.len(), 14);
        assert!(keys.contains_key("consent"));
        assert!(keys.contains_key("privacy_hit") && keys.contains_key("privacy_scan"));
        assert_eq!(keys["step_schema"], serde_json::Value::Null);
        assert!(!keys.contains_key("note"));
        assert!(!keys.contains_key("discord_user_id"));
        let r = bot_call(&st, "/api/check/pairs/1/native", Some("check-secret"), None).await;
        assert_eq!(r.status(), StatusCode::OK);
        assert_eq!(r.headers()[header::CACHE_CONTROL], "no-store");
        assert_eq!(
            r.headers()[header::CONTENT_TYPE],
            "application/octet-stream"
        );
        let r = bot_call(&st, &format!("/admin/{}", st.admin_token), None, None).await;
        assert_eq!(r.status(), StatusCode::OK);
        let html = String::from_utf8(
            axum::body::to_bytes(r.into_body(), 2_000_000)
                .await
                .unwrap()
                .to_vec(),
        )
        .unwrap();
        assert!(html.contains("<h2>Pairs</h2>"));
        assert!(html.contains("Discord</td>"));
        assert!(html.contains("ab&lt;c&gt;"));
        assert!(html.contains("/pairs/1/native"));
        for path in [
            "/pairs/1/native.prt",
            "/uploads/pairs/1/native.prt",
            "/api/check/pairs/1/native",
            "/api/bot/pairs/1/native",
            "/me/files/1/native",
            "/v/bad/files/1/native",
        ] {
            let r = bot_call(&st, path, None, None).await;
            assert!(
                matches!(r.status(), StatusCode::NOT_FOUND | StatusCode::UNAUTHORIZED),
                "{path}"
            );
        }
        let r = bot_call(
            &st,
            &format!("/admin/{}/pairs/1/native", st.admin_token),
            None,
            None,
        )
        .await;
        assert_eq!(r.status(), StatusCode::OK);
        let r = bot_call(
            &st,
            &format!("/admin/{}/pairs/1/native", "b".repeat(64)),
            Some("bot-secret"),
            None,
        )
        .await;
        assert_eq!(r.status(), StatusCode::NOT_FOUND);
        std::fs::remove_dir_all(&st.data_dir).unwrap();
    }

    #[tokio::test]
    async fn any_format_and_program_policy_on_every_single_set_route() {
        use tower::ServiceExt;
        let st = pair_state();
        let v = bot_volunteer(&st, "any-format-helper", None, "");
        let link = upload_link_path(&st).await;
        let signin = router(st.clone())
            .oneshot(
                axum::http::Request::get(format!("/v/{}/files", v.token))
                    .header(header::ACCEPT, "text/html")
                    .body(axum::body::Body::empty())
                    .unwrap(),
            )
            .await
            .unwrap();
        let cookie = signin.headers()[header::SET_COOKIE]
            .to_str()
            .unwrap()
            .split(';')
            .next()
            .unwrap()
            .to_string();
        let routes = [
            "/api/bot/pairs".to_string(),
            format!("/v/{}/files", v.token),
            "/me/files".to_string(),
            format!("{link}/files"),
        ];
        let call = |route: &str, body: Vec<u8>| {
            router(st.clone()).oneshot(
                axum::http::Request::post(route)
                    .header(header::AUTHORIZATION, "Bearer bot-secret")
                    .header(header::COOKIE, &cookie)
                    .header(header::ACCEPT, "application/json")
                    .header(
                        header::CONTENT_TYPE,
                        "multipart/form-data; boundary=pairs-boundary",
                    )
                    .body(axum::body::Body::from(body))
                    .unwrap(),
            )
        };
        for (i, route) in routes.iter().enumerate() {
            let name = format!("future-{i}.newformat");
            let data = format!("unique design {i}");
            let mut fields = vec![("source_program", "Future CAD <2027>")];
            if i == 0 {
                fields.push(("discord_user_id", "12345678901234567"));
            }
            let r = call(
                route,
                pair_body(&[("native", &name, &data)], &fields).into_bytes(),
            )
            .await
            .unwrap();
            assert!(r.status().is_success(), "{route}: {}", r.status());
            let (program, source): (String, String) = st
                .conn()
                .unwrap()
                .query_row(
                    "SELECT program,source_program FROM pairs WHERE native_name=?1",
                    [&name],
                    |r| Ok((r.get(0)?, r.get(1)?)),
                )
                .unwrap();
            assert_eq!(program, "unknown format");
            assert_eq!(source, "Future CAD <2027>");
            let bundle_route = if i == 3 {
                format!("{link}/bundle")
            } else {
                format!("{route}/bundle")
            };
            let r = call(
                route,
                pair_body(&[("native", "project.IPJ", "<Project/>")], &fields).into_bytes(),
            ).await.unwrap();
            assert_eq!(r.status(), StatusCode::BAD_REQUEST, "{route}");
            assert_eq!(pair_json(r).await["error"], crate::formats::no_model_advice("ipj").unwrap());
            for ext in crate::upload_policy::BLOCKED_EXTENSIONS {
                let name = format!("program.{}", ext.to_uppercase());
                let r = call(
                    route,
                    pair_body(&[("native", &name, "program")], &fields).into_bytes(),
                )
                .await
                .unwrap();
                assert_eq!(r.status(), StatusCode::BAD_REQUEST, "{route} {ext}");
                assert_eq!(
                    pair_json(r).await["error"],
                    crate::upload_policy::message(&name)
                );
                let r = call(
                    &bundle_route,
                    pair_body(&[("bundle", &name, "program")], &[]).into_bytes(),
                )
                .await
                .unwrap();
                assert_eq!(r.status(), StatusCode::BAD_REQUEST, "{bundle_route} {ext}");
                assert_eq!(
                    pair_json(r).await["error"],
                    crate::upload_policy::message(&name)
                );
            }
            for magic in [
                b"MZ".as_slice(),
                b"\x7fELF",
                b"\xfe\xed\xfa\xce",
                b"\xfe\xed\xfa\xcf",
                b"\xce\xfa\xed\xfe",
                b"\xcf\xfa\xed\xfe",
                b"\xca\xfe\xba\xbe\0\0\0\x02",
                b"\xca\xfe\xba\xbe\0\0\0\x3d",
            ] {
                let body = pair_body(&[("native", "renamed.cad", "MAGIC")], &fields);
                let offset = body.find("MAGIC").unwrap();
                let mut bytes = body.as_bytes()[..offset].to_vec();
                bytes.extend(magic);
                bytes.extend(&body.as_bytes()[offset + 5..]);
                let r = call(route, bytes).await.unwrap();
                assert_eq!(r.status(), StatusCode::BAD_REQUEST, "{route} {magic:?}");
            }
            for (name, data, reason) in [
                ("empty.cad", "", "empty"),
                ("buffer.bin", "buffer", "Programs and scripts"),
            ] {
                let r = call(
                    route,
                    pair_body(&[("native", name, data)], &fields).into_bytes(),
                )
                .await
                .unwrap();
                assert_eq!(r.status(), StatusCode::BAD_REQUEST);
                assert!(pair_json(r).await["error"]
                    .as_str()
                    .unwrap()
                    .contains(reason));
            }
        }
        let formats =
            pair_json(bot_call(&st, "/api/bot/formats", Some("bot-secret"), None).await).await;
        assert_eq!(
            formats["formats"],
            serde_json::to_value(crate::formats::FORMATS).unwrap()
        );
        assert_eq!(
            bot_call(&st, "/api/bot/formats", None, None).await.status(),
            StatusCode::NOT_FOUND
        );
        let rows = pair_json(bot_call(&st, "/api/bot/pairs", Some("bot-secret"), None).await).await;
        assert!(rows["pairs"]
            .as_array()
            .unwrap()
            .iter()
            .all(|p| p["source_program"] == "Future CAD <2027>"));
        std::fs::remove_dir_all(&st.data_dir).unwrap();
    }

    #[tokio::test]
    async fn standalone_exports_and_gltf_buffers_are_designs() {
        let st = owner_state();
        let fields = [("discord_user_id", "12345678901234567")];
        for (name, data, program) in [
            ("solo.step", r#"{"format":"step"}"#, "STEP"),
            ("solo.dxf", "SECTION", "unknown format"),
            ("solo.pdf", "%PDF-1", "unknown format"),
            ("no-extension", "design data", "unknown format"),
        ] {
            let r = pair_upload(&st, &[("native", name, data)], &fields).await;
            assert_eq!(r.status(), StatusCode::CREATED);
            assert_eq!(pair_json(r).await["program"], program);
        }
        let r = pair_upload(
            &st,
            &[
                ("native", "Mesh.bin", "buffer"),
                ("model", "mesh.gltf", "{}"),
            ],
            &fields,
        )
        .await;
        assert_eq!(r.status(), StatusCode::CREATED);
        let source = "x".repeat(121);
        let r = pair_upload(
            &st,
            &[("native", "future.cad", "future")],
            &[
                ("discord_user_id", "12345678901234567"),
                ("source_program", &source),
            ],
        )
        .await;
        assert_eq!(r.status(), StatusCode::BAD_REQUEST);
        for path in [
            "/api/check/pairs/1/native".to_string(),
            format!("/admin/{}/pairs/1/native", st.admin_token),
        ] {
            let r = bot_call(&st, &path, Some("check-secret"), None).await;
            assert_eq!(r.status(), StatusCode::OK);
            assert_eq!(
                r.headers()[header::CONTENT_TYPE],
                "application/octet-stream"
            );
            assert_eq!(r.headers()[header::X_CONTENT_TYPE_OPTIONS], "nosniff");
            assert!(r.headers()[header::CONTENT_DISPOSITION]
                .to_str()
                .unwrap()
                .starts_with("attachment;"));
        }
        let report = r#"{"status":"unknown","reason":"unknown format","cadmpeg_rev":"test","metrics":{},"losses":[]}"#;
        let r = pair_call(
            &st,
            "POST",
            "/api/check/pairs/2/status",
            Some("check-secret"),
            "application/json",
            axum::body::Body::from(report),
        )
        .await;
        assert_eq!(r.status(), StatusCode::NO_CONTENT);
        let unknown = pair_json(
            bot_call(
                &st,
                "/api/check/pairs?status=unknown",
                Some("check-secret"),
                None,
            )
            .await,
        )
        .await;
        assert_eq!(unknown["pairs"].as_array().unwrap().len(), 1);
        let r = owner_call(&st, "/owner/pairs/2/native", Some("raykholo@github")).await;
        assert_eq!(r.status(), StatusCode::OK);
        assert_eq!(
            r.headers()[header::CONTENT_TYPE],
            "application/octet-stream"
        );
        assert_eq!(r.headers()[header::X_CONTENT_TYPE_OPTIONS], "nosniff");
        assert!(r.headers()[header::CONTENT_DISPOSITION]
            .to_str()
            .unwrap()
            .starts_with("attachment;"));
        std::fs::remove_dir_all(&st.data_dir).unwrap();
    }

    #[tokio::test]
    async fn bundle_summary_keeps_allowed_files_and_lists_blocked_members() {
        let st = pair_state();
        let v = bot_volunteer(&st, "blocked-bundle-helper", None, "");
        let path = format!("/v/{}/files/bundle", v.token);
        let zip = bundle_zip(&[
            ("future.xyz", b"design"),
            ("program.EXE", b"data"),
            ("renamed.cad", b"MZprogram"),
            ("mesh.bin", b"buffer"),
            ("mesh.gltf", b"{}"),
        ]);
        assert_eq!(
            bundle_upload(&st, &path, zip).await.status(),
            StatusCode::SEE_OTHER
        );
        let (status, summary) = bundle_finished(&st, 1).await;
        assert_eq!(status, "done");
        for i in [1, 2] {
            assert_eq!(summary["files"][i]["reason"], "blocked: program or script");
            assert!(!st.data_dir.join(format!("bundles/1/files/{i}")).exists());
        }
        assert_eq!(summary["paired"].as_array().unwrap().len(), 2);
        assert_eq!(
            st.conn()
                .unwrap()
                .query_row(
                    "SELECT program FROM pairs WHERE native_name='future.xyz'",
                    [],
                    |r| r.get::<_, String>(0)
                )
                .unwrap(),
            "unknown format"
        );
        for file in ["zip", "0"] {
            let path = format!("/admin/{}/bundles/1/{file}", st.admin_token);
            let r = bot_call(&st, &path, None, None).await;
            assert_eq!(r.status(), StatusCode::OK);
            assert_eq!(
                r.headers()[header::CONTENT_TYPE],
                "application/octet-stream"
            );
            assert_eq!(r.headers()[header::X_CONTENT_TYPE_OPTIONS], "nosniff");
            assert!(r.headers()[header::CONTENT_DISPOSITION]
                .to_str()
                .unwrap()
                .starts_with("attachment;"));
        }
        std::fs::remove_dir_all(&st.data_dir).unwrap();
    }

    #[tokio::test]
    async fn pairs_reject_bad_intake_and_clean_files() {
        let st = pair_state();
        let native = r#"{"format":"creo"}"#;
        let cases = vec![
            vec![("native", "one.prt", native), ("native", "two.prt", native)],
            vec![("native", "one.exe", native)],
            vec![("native", "one.prt", native), ("other", "two.prt", native)],
            vec![("native", "one.prt", native), ("step", "one.stp", native)],
            vec![("step", "one.stp", r#"{"format":"step"}"#)],
        ];
        for files in cases {
            let r = pair_upload(&st, &files, &[("discord_user_id", "12345678901234567")]).await;
            assert_eq!(r.status(), StatusCode::BAD_REQUEST);
            assert!(pair_json(r).await["error"].is_string());
            assert_eq!(
                std::fs::read_dir(st.data_dir.join("pairs"))
                    .unwrap()
                    .count(),
                0
            );
        }
        let r = pair_call(
            &st,
            "POST",
            "/api/bot/pairs",
            Some("bot-secret"),
            "text/plain",
            axum::body::Body::from("invalid"),
        )
        .await;
        assert_eq!(r.status(), StatusCode::BAD_REQUEST);
        assert!(pair_json(r).await["error"].is_string());
        for fields in [
            vec![("discord_user_id", "short")],
            vec![
                ("discord_user_id", "12345678901234567"),
                ("consent", "public"),
            ],
            vec![("discord_user_id", "12345678901234567"), ("version", "7.0")],
        ] {
            assert_eq!(
                pair_upload(&st, &[("native", "one.prt", native)], &fields)
                    .await
                    .status(),
                StatusCode::BAD_REQUEST
            );
        }
        let head="--pairs-boundary\r\nContent-Disposition: form-data; name=\"native\"; filename=\"big.prt\"\r\n\r\n";
        let chunks = std::iter::once(Ok::<_, std::io::Error>(head.as_bytes().to_vec()))
            .chain((0..478).map(|_| Ok(vec![0; 1024 * 1024])))
            .chain(std::iter::once(Ok(b"\r\n--pairs-boundary--\r\n".to_vec())));
        let r = pair_call(
            &st,
            "POST",
            "/api/bot/pairs",
            Some("bot-secret"),
            "multipart/form-data; boundary=pairs-boundary",
            axum::body::Body::from_stream(futures_util::stream::iter(chunks)),
        )
        .await;
        assert_eq!(r.status(), StatusCode::PAYLOAD_TOO_LARGE);
        assert!(pair_json(r).await["error"].is_string());
        assert_eq!(
            std::fs::read_dir(st.data_dir.join("pairs"))
                .unwrap()
                .count(),
            0
        );
        std::fs::remove_dir_all(&st.data_dir).unwrap();
    }

    #[tokio::test]
    async fn pairs_take_a_drawing_with_its_part_and_sheets() {
        let st = pair_state();
        let user = [
            ("discord_user_id", "12345678901234567"),
            ("discord_username", "drawing.user"),
        ];
        let part = r#"{"format":"inventor"}"#;
        let dwg = ("native", "Bracket.dwg", "AC1032 drawing");
        let model = ("model", "Bracket.ipt", part);
        let sheet = ("dxf", "Sheet 1.dxf", "  0\nSECTION\n");
        let pdf = ("pdf", "Bracket.pdf", "%PDF-1.7 sheet");
        for files in [
            vec![dwg, model],
            vec![dwg, sheet],
            vec![dwg, model, sheet, ("step", "Bracket.stp", "{}")],
            vec![dwg, model, sheet, ("dxf", "sheets.zip", "PK\u{3}\u{4}zip")],
            vec![dwg, model, ("dxf", "Sheet 1.dxf", "not a drawing")],
            vec![dwg, model, sheet, ("pdf", "Bracket.pdf", "text")],
            vec![("native", "Bracket.ipt", part), sheet],
            vec![("native", "Bracket.dwg", "not a dwg"), model, sheet],
        ] {
            let r = pair_upload(&st, &files, &user).await;
            assert_eq!(r.status(), StatusCode::BAD_REQUEST, "{files:?}");
        }
        let r = pair_upload(&st, &[dwg, model, sheet, pdf], &user).await;
        assert_eq!(r.status(), StatusCode::CREATED);
        let p = pair_json(r).await;
        assert_eq!(p["discord_username"], "drawing.user");
        assert_eq!(
            (
                &p["program"],
                &p["drawing"],
                &p["models"],
                &p["sheets"],
                &p["has_pdf"]
            ),
            (
                &serde_json::json!("DWG"),
                &serde_json::json!(true),
                &serde_json::json!(1),
                &serde_json::json!(1),
                &serde_json::json!(true)
            )
        );
        let id = p["id"].as_i64().unwrap();
        let dir = st.data_dir.join("pairs").join(id.to_string());
        assert_eq!(
            std::fs::read_to_string(dir.join("models/Bracket.ipt")).unwrap(),
            part
        );
        assert!(dir.join("sheets/Sheet 1.dxf").is_file() && dir.join("sheet.pdf").is_file());
        // Drawings are checked by hand: the checker's list leaves them out, but it can fetch them.
        let list = pair_json(
            pair_call(
                &st,
                "GET",
                "/api/check/pairs",
                Some("check-secret"),
                "text/plain",
                axum::body::Body::empty(),
            )
            .await,
        )
        .await;
        assert!(list["pairs"].as_array().unwrap().is_empty());
        for (file, body) in [
            ("sheet-1", "  0\nSECTION\n"),
            ("model-1", part),
            ("pdf", "%PDF-1.7 sheet"),
        ] {
            let r = bot_call(
                &st,
                &format!("/api/check/pairs/{id}/{file}"),
                Some("check-secret"),
                None,
            )
            .await;
            assert_eq!(r.status(), StatusCode::OK);
            let bytes = axum::body::to_bytes(r.into_body(), 1024).await.unwrap();
            assert_eq!(bytes, body.as_bytes());
        }
        assert_eq!(
            bot_call(
                &st,
                &format!("/api/check/pairs/{id}/sheet-2"),
                Some("check-secret"),
                None
            )
            .await
            .status(),
            StatusCode::NOT_FOUND
        );
        let r = pair_attach(
            &st,
            id,
            &[("step", "Bracket.stp", r#"{"format":"step"}"#)],
            &user,
        )
        .await;
        assert_eq!(r.status(), StatusCode::CONFLICT);
        std::fs::remove_dir_all(&st.data_dir).unwrap();
    }

    #[tokio::test]
    async fn pairs_rate_limit_and_volunteer_storage() {
        let st = pair_state();
        let user = [("discord_user_id", "12345678901234567")];
        for i in 0..11 {
            let text = format!(r#"{{"format":"creo","version":"{i}"}}"#);
            let r = pair_upload(&st, &[("native", "one.prt", &text)], &user).await;
            assert_eq!(
                r.status(),
                if i < 10 {
                    StatusCode::CREATED
                } else {
                    StatusCode::TOO_MANY_REQUESTS
                }
            );
        }
        let r = pair_upload(
            &st,
            &[("native", "one.prt", r#"{"format":"creo","version":"0"}"#)],
            &user,
        )
        .await;
        assert_eq!(r.status(), StatusCode::OK);
        st.conn()
            .unwrap()
            .execute("UPDATE pairs SET created=created-86401", [])
            .unwrap();
        assert_eq!(
            pair_upload(
                &st,
                &[("native", "one.prt", r#"{"format":"creo","version":"11"}"#)],
                &user
            )
            .await
            .status(),
            StatusCode::CREATED
        );
        let v = bot_volunteer(&st, "pair-helper", None, "");
        let path = format!("/v/{}/files", v.token);
        let body = pair_body(&[("native", "one.FCStd", r#"{"format":"fcstd"}"#)], &[]);
        let r = pair_call(
            &st,
            "POST",
            &path,
            None,
            "multipart/form-data; boundary=pairs-boundary",
            axum::body::Body::from(body.clone()),
        )
        .await;
        assert_eq!(r.status(), StatusCode::SEE_OTHER);
        assert!(db::bytes_for(&st.conn().unwrap(), v.id).unwrap() > 0);
        let r = bot_call(&st, &path, None, None).await;
        let html = String::from_utf8(
            axum::body::to_bytes(r.into_body(), 100000)
                .await
                .unwrap()
                .to_vec(),
        )
        .unwrap();
        assert!(html.contains("Your own files"));
        assert!(html.contains("STEP: AP242 if available, otherwise AP214"));
        assert!(html.contains(crate::pairs::DXF_SETTINGS));
        // A Fusion design with linked components needs an .f3z: the page says how to export one.
        assert!(html.contains("Fusion Archive Files (*.f3z)"));
        assert!(html.contains("one.FCStd"));
        assert!(html.contains("id=\"received\""));
        assert!(html.contains("FreeCAD"));
        let received = html
            .split("<section id=\"received\">")
            .nth(1)
            .unwrap()
            .split("</section>")
            .next()
            .unwrap();
        assert!(!received.contains("one.prt"));
        assert!(received.contains("received</span>"));
        st.conn()
            .unwrap()
            .execute(
                "UPDATE pairs SET native_size=?1 WHERE volunteer_id=?2",
                rusqlite::params![MAX_BYTES_PER_VOLUNTEER, v.id],
            )
            .unwrap();
        let body = pair_body(&[("native", "two.prt", r#"{"format":"creo"}"#)], &[]);
        assert_eq!(
            pair_call(
                &st,
                "POST",
                &path,
                None,
                "multipart/form-data; boundary=pairs-boundary",
                axum::body::Body::from(body)
            )
            .await
            .status(),
            StatusCode::BAD_REQUEST
        );
        std::fs::remove_dir_all(&st.data_dir).unwrap();
    }

    #[tokio::test]
    async fn large_checker_scope_claims_and_provenance() {
        let mut st = pair_state();
        Arc::get_mut(&mut st).unwrap().large_check_token = Some("large-secret".into());
        pair_upload(
            &st,
            &[("native", "one.prt", r#"{"format":"creo"}"#)],
            &[("discord_user_id", "12345678901234567")],
        )
        .await;
        let token = Some("large-secret");
        for path in [
            "/",
            "/healthz",
            "/api/bot/pairs",
            "/api/bot/uploads",
            "/owner/pairs",
            "/api/check/pairs/1/native",
            "/api/check/pairs/1/step",
        ] {
            assert_eq!(
                bot_call(&st, path, token, None).await.status(),
                StatusCode::NOT_FOUND,
                "{path}"
            );
        }
        let report = serde_json::json!({"status":"pass","reason":"reads the same as its STEP reference (bodies, faces, volume, box)","cadmpeg_rev":"cadmpeg 1","reader":"cadmpeg 1","renderer":"solidcraft-cli 1","metrics":{},"losses":[]}).to_string();
        for (action, body) in [
            ("claim", ""),
            ("status", report.as_str()),
            ("preview", "bad"),
        ] {
            assert_eq!(
                bot_call(
                    &st,
                    &format!("/api/check/pairs/1/{action}"),
                    token,
                    Some(body)
                )
                .await
                .status(),
                StatusCode::NOT_FOUND
            );
        }
        st.conn()
            .unwrap()
            .execute("UPDATE pairs SET status='large'", [])
            .unwrap();
        assert_eq!(
            bot_call(&st, "/api/check/pairs?status=new", token, None)
                .await
                .status(),
            StatusCode::NOT_FOUND
        );
        let listed = pair_json(bot_call(&st, "/api/check/pairs", token, None).await).await;
        assert_eq!(listed["pairs"].as_array().unwrap().len(), 1);
        assert_eq!(
            bot_call(&st, "/api/check/pairs/1/native", token, None)
                .await
                .status(),
            StatusCode::OK
        );
        assert_eq!(
            bot_call(
                &st,
                "/api/check/pairs/1/claim",
                Some("check-secret"),
                Some("")
            )
            .await
            .status(),
            StatusCode::NOT_FOUND
        );
        for expected in [StatusCode::NO_CONTENT, StatusCode::CONFLICT] {
            assert_eq!(
                bot_call(&st, "/api/check/pairs/1/claim", token, Some(""))
                    .await
                    .status(),
                expected
            );
        }
        st.conn()
            .unwrap()
            .execute("UPDATE pairs SET large_claimed_until=?1", [db::now() - 1])
            .unwrap();
        assert_eq!(
            bot_call(&st, "/api/check/pairs/1/claim", token, Some(""))
                .await
                .status(),
            StatusCode::NO_CONTENT
        );
        // A pair claimed three times without a result is given up on, not claimed forever.
        st.conn()
            .unwrap()
            .execute(
                "UPDATE pairs SET large_claimed_until=?1,large_claims=3",
                [db::now() - 1],
            )
            .unwrap();
        assert_eq!(
            bot_call(&st, "/api/check/pairs/1/claim", token, Some(""))
                .await
                .status(),
            StatusCode::CONFLICT
        );
        let (status, reason): (String, String) = st
            .conn()
            .unwrap()
            .query_row("SELECT status,reason FROM pairs WHERE id=1", [], |r| {
                Ok((r.get(0)?, r.get(1)?))
            })
            .unwrap();
        assert_eq!(status, "fail");
        assert!(reason.contains("three times"));
        st.conn()
            .unwrap()
            .execute(
                "UPDATE pairs SET status='large',reason=NULL,large_claims=1,large_claimed_until=?1",
                [db::now() + 3600],
            )
            .unwrap();
        let mut png = b"\x89PNG\r\n\x1a\n".to_vec();
        png.extend(13u32.to_be_bytes());
        png.extend(b"IHDR");
        png.extend(1200u32.to_be_bytes());
        png.extend(800u32.to_be_bytes());
        png.resize(33, 0);
        assert_eq!(
            pair_call(
                &st,
                "POST",
                "/api/check/pairs/1/preview",
                token,
                "image/png",
                png.into()
            )
            .await
            .status(),
            StatusCode::NO_CONTENT
        );
        assert_eq!(
            bot_call(&st, "/api/check/pairs/1/status", token, Some(&report))
                .await
                .status(),
            StatusCode::NO_CONTENT
        );
        assert_eq!(
            st.conn()
                .unwrap()
                .query_row("SELECT checked_on FROM pairs WHERE id=1", [], |r| r
                    .get::<_, String>(0))
                .unwrap(),
            "large"
        );
        let pairs =
            pair_json(bot_call(&st, "/api/bot/pairs", Some("bot-secret"), None).await).await;
        assert_eq!(pairs["pairs"][0]["checked_on"], "large-file worker");
        assert_eq!(
            bot_call(&st, "/api/check/pairs/1/native", token, None)
                .await
                .status(),
            StatusCode::NOT_FOUND
        );
        assert_eq!(
            bot_call(
                &st,
                "/api/check/pairs/1/status",
                Some("check-secret"),
                Some(&report)
            )
            .await
            .status(),
            StatusCode::NO_CONTENT
        );
        let pairs =
            pair_json(bot_call(&st, "/api/bot/pairs", Some("bot-secret"), None).await).await;
        assert!(pairs["pairs"][0]["checked_on"].is_null());
        // An ordinary result carries no stopped step, and older rows show none.
        assert!(pairs["pairs"][0].get("stopped_step").is_none());
        // A large pair a tool step could not finish says which step and why.
        st.conn()
            .unwrap()
            .execute("UPDATE pairs SET status='large'", [])
            .unwrap();
        let stopped = |step: serde_json::Value, why: serde_json::Value| {
            let mut v = serde_json::json!({"status":"fail","reason":"Too big to check for now: SolidCraft ran out of memory reading the 263 MB STEP.","cadmpeg_rev":"cadmpeg 1","metrics":{},"losses":[]});
            if !step.is_null() {
                v["stopped_step"] = step;
            }
            if !why.is_null() {
                v["stopped_why"] = why;
            }
            v.to_string()
        };
        for bad in [
            stopped("solidcraft-cli eval".into(), serde_json::Value::Null),
            stopped(serde_json::Value::Null, "memory_limit".into()),
            stopped("rm -rf".into(), "memory_limit".into()),
            stopped("solidcraft-cli eval".into(), "because".into()),
        ] {
            assert_eq!(
                bot_call(&st, "/api/check/pairs/1/status", token, Some(&bad))
                    .await
                    .status(),
                StatusCode::BAD_REQUEST
            );
        }
        assert_eq!(
            bot_call(
                &st,
                "/api/check/pairs/1/status",
                token,
                Some(&stopped(
                    "solidcraft-cli eval".into(),
                    "memory_limit".into()
                ))
            )
            .await
            .status(),
            StatusCode::NO_CONTENT
        );
        assert_eq!(
            st.conn()
                .unwrap()
                .query_row(
                    "SELECT status,stopped_step,stopped_why FROM pairs WHERE id=1",
                    [],
                    |r| Ok((
                        r.get::<_, String>(0)?,
                        r.get::<_, String>(1)?,
                        r.get::<_, String>(2)?
                    ))
                )
                .unwrap(),
            (
                "fail".into(),
                "solidcraft-cli eval".into(),
                "memory_limit".into()
            )
        );
        let pairs =
            pair_json(bot_call(&st, "/api/bot/pairs", Some("bot-secret"), None).await).await;
        assert_eq!(pairs["pairs"][0]["stopped_step"], "solidcraft-cli eval");
        assert_eq!(pairs["pairs"][0]["stopped_why"], "memory_limit");
        assert!(pairs["pairs"][0]["reason"]
            .as_str()
            .unwrap()
            .starts_with("Too big to check for now: SolidCraft ran out of memory"));
        // A later ordinary result clears them.
        assert_eq!(
            bot_call(
                &st,
                "/api/check/pairs/1/status",
                Some("check-secret"),
                Some(&report)
            )
            .await
            .status(),
            StatusCode::NO_CONTENT
        );
        let pairs =
            pair_json(bot_call(&st, "/api/bot/pairs", Some("bot-secret"), None).await).await;
        assert!(pairs["pairs"][0].get("stopped_why").is_none());
        let listed = pair_json(bot_call(&st, "/api/check/pairs", token, None).await).await;
        assert_eq!(listed["versions"]["cadmpeg"], "cadmpeg 1");
        assert_eq!(listed["versions"]["solidcraft_cli"], "solidcraft-cli 1");
        std::fs::remove_dir_all(&st.data_dir).unwrap();
    }

    #[test]
    fn large_checker_migration_requeues_old_resource_failures_once() {
        let path =
            std::env::temp_dir().join(format!("fx-large-{:032x}.db", rand::random::<u128>()));
        let c = db::open(&path).unwrap();
        c.execute_batch("DELETE FROM settings WHERE key='large_pairs_migrated';
            ALTER TABLE pairs DROP COLUMN checked_on;
            ALTER TABLE pairs DROP COLUMN large_claimed_until;
            INSERT INTO pairs(discord_user_id,source,program,native_ext,native_sha256,native_size,created,updated,status,reason)
            VALUES('12345678901234567','discord','Synthetic CAD','prt','a',1,0,0,'fail','timed out 3 times'),
                  ('12345678901234567','discord','Synthetic CAD','prt','b',1,0,0,'fail','too large to check here'),
                  ('12345678901234567','discord','Synthetic CAD','prt','c',1,0,0,'fail','decode decode_failed');").unwrap();
        c.execute_batch("PRAGMA writable_schema=ON;
            UPDATE sqlite_master SET sql=replace(sql,',''large'',''public''','') WHERE type='table' AND name='pairs';
            PRAGMA writable_schema=OFF;").unwrap();
        drop(c);
        let c = db::open(&path).unwrap();
        let statuses: Vec<String> = c
            .prepare("SELECT status FROM pairs ORDER BY id")
            .unwrap()
            .query_map([], |r| r.get(0))
            .unwrap()
            .collect::<Result<_, _>>()
            .unwrap();
        assert_eq!(statuses, ["large", "large", "fail"]);
        c.execute(
            "UPDATE pairs SET status='fail',reason='timed out 3 times' WHERE id=1",
            [],
        )
        .unwrap();
        drop(c);
        let c = db::open(&path).unwrap();
        assert_eq!(
            c.query_row("SELECT status FROM pairs WHERE id=1", [], |r| r
                .get::<_, String>(0))
                .unwrap(),
            "fail"
        );
        drop(c);
        std::fs::remove_file(path).unwrap();
    }

    #[tokio::test]
    async fn public_runner_scope_claims_and_provenance() {
        let mut st = pair_state();
        Arc::get_mut(&mut st).unwrap().large_check_token = Some("large-secret".into());
        pair_upload(
            &st,
            &[("native", "one.prt", r#"{"format":"creo"}"#)],
            &[("discord_user_id", "12345678901234567")],
        )
        .await;
        let token = Some("large-secret");
        let report = serde_json::json!({"status":"pass","reason":"reads the same as its STEP reference (bodies, faces, volume, box)","cadmpeg_rev":"cadmpeg 1","reader":"cadmpeg 1","renderer":"solidcraft-cli 1","metrics":{},"losses":[]}).to_string();
        let handed = serde_json::json!({"status":"public","reason":"waiting for the public runner","cadmpeg_rev":"cadmpeg 1","metrics":{},"losses":[]}).to_string();
        // A pair still waiting for the VM checker is out of the worker's reach.
        assert_eq!(
            bot_call(&st, "/api/check/pairs/1/claim", token, Some(""))
                .await
                .status(),
            StatusCode::NOT_FOUND
        );
        // The VM checker hands a pair to "public".
        assert_eq!(
            bot_call(
                &st,
                "/api/check/pairs/1/status",
                Some("check-secret"),
                Some(&handed)
            )
            .await
            .status(),
            StatusCode::NO_CONTENT
        );
        // The worker token lists "public" pairs, with their consent, and refuses other statuses.
        assert_eq!(
            bot_call(&st, "/api/check/pairs?status=new", token, None)
                .await
                .status(),
            StatusCode::NOT_FOUND
        );
        let listed =
            pair_json(bot_call(&st, "/api/check/pairs?status=public", token, None).await).await;
        assert_eq!(listed["pairs"].as_array().unwrap().len(), 1);
        assert!(listed["pairs"][0]["consent"].is_string());
        assert_eq!(
            bot_call(&st, "/api/check/pairs/1/native", token, None)
                .await
                .status(),
            StatusCode::OK
        );
        // The same lease and claim count apply as for large pairs.
        for expected in [StatusCode::NO_CONTENT, StatusCode::CONFLICT] {
            assert_eq!(
                bot_call(&st, "/api/check/pairs/1/claim", token, Some(""))
                    .await
                    .status(),
                expected
            );
        }
        st.conn()
            .unwrap()
            .execute(
                "UPDATE pairs SET large_claimed_until=?1,large_claims=3",
                [db::now() - 1],
            )
            .unwrap();
        assert_eq!(
            bot_call(&st, "/api/check/pairs/1/claim", token, Some(""))
                .await
                .status(),
            StatusCode::CONFLICT
        );
        let (status, checked_on): (String, String) = st
            .conn()
            .unwrap()
            .query_row("SELECT status,checked_on FROM pairs WHERE id=1", [], |r| {
                Ok((r.get(0)?, r.get(1)?))
            })
            .unwrap();
        assert_eq!((status.as_str(), checked_on.as_str()), ("fail", "public"));
        // A public result posts, clears the claim, and records where it was checked.
        st.conn()
            .unwrap()
            .execute(
                "UPDATE pairs SET status='public',reason=NULL,large_claims=1,large_claimed_until=?1",
                [db::now() + 3600],
            )
            .unwrap();
        // The worker cannot hand a pair back to the queue it took it from.
        assert_eq!(
            bot_call(&st, "/api/check/pairs/1/status", token, Some(&handed))
                .await
                .status(),
            StatusCode::BAD_REQUEST
        );
        assert_eq!(
            bot_call(&st, "/api/check/pairs/1/status", token, Some(&report))
                .await
                .status(),
            StatusCode::NO_CONTENT
        );
        let (checked_on, until, claims): (String, Option<i64>, Option<i64>) = st
            .conn()
            .unwrap()
            .query_row(
                "SELECT checked_on,large_claimed_until,large_claims FROM pairs WHERE id=1",
                [],
                |r| Ok((r.get(0)?, r.get(1)?, r.get(2)?)),
            )
            .unwrap();
        assert_eq!((checked_on.as_str(), until, claims), ("public", None, None));
        let pairs =
            pair_json(bot_call(&st, "/api/bot/pairs", Some("bot-secret"), None).await).await;
        assert_eq!(pairs["pairs"][0]["checked_on"], "public runner");
        assert_eq!(
            bot_call(&st, "/api/check/pairs/1/native", token, None)
                .await
                .status(),
            StatusCode::NOT_FOUND
        );
        std::fs::remove_dir_all(&st.data_dir).unwrap();
    }

    #[test]
    fn public_status_migration_adds_the_status_to_older_tables() {
        let path =
            std::env::temp_dir().join(format!("fx-public-{:032x}.db", rand::random::<u128>()));
        let c = db::open(&path).unwrap();
        c.execute_batch("PRAGMA writable_schema=ON;
            UPDATE sqlite_master SET sql=replace(sql,',''public''','') WHERE type='table' AND name='pairs';
            PRAGMA writable_schema=OFF;").unwrap();
        drop(c);
        let c = db::open(&path).unwrap();
        c.execute("INSERT INTO pairs(discord_user_id,source,program,native_ext,native_sha256,native_size,created,updated,status) VALUES('12345678901234567','discord','Synthetic CAD','prt','a',1,0,0,'public')", []).unwrap();
        drop(c);
        std::fs::remove_file(path).unwrap();
    }

    #[tokio::test]
    async fn pairs_checker_guard_and_status_validation() {
        let mut st = pair_state();
        for configured in [false, true] {
            Arc::get_mut(&mut st).unwrap().check_token = configured.then(|| "check-secret".into());
            for auth in [
                None,
                Some("bot-secret"),
                Some("wrong"),
                Some("check-secret"),
            ] {
                if configured && auth == Some("check-secret") {
                    continue;
                }
                for (path, body) in [
                    ("/api/check/pairs", None),
                    ("/api/check/pairs/1/native", None),
                    ("/api/check/pairs/1/step", None),
                    ("/api/check/pairs/1/status", Some("bad")),
                ] {
                    assert_eq!(
                        bot_call(&st, path, auth, body).await.status(),
                        StatusCode::NOT_FOUND
                    );
                }
            }
        }
        pair_upload(
            &st,
            &[("native", "one.prt", r#"{"format":"creo"}"#)],
            &[("discord_user_id", "12345678901234567")],
        )
        .await;
        let valid = serde_json::json!({"status":"pass","reason":"Opens correctly.","cadmpeg_rev":"0.6.3","metrics":{"volume":1.5},"losses":["color"]});
        let mut invalid = Vec::new();
        for (key, value) in [
            ("status", serde_json::json!("done")),
            ("reason", serde_json::json!("x".repeat(301))),
            ("reason", serde_json::json!("two\nlines")),
            ("metrics", serde_json::json!({"x":"1"})),
            ("metrics", serde_json::json!({"x":{}})),
            ("losses", serde_json::json!(vec!["x"; 51])),
            ("losses", serde_json::json!(["x".repeat(201)])),
        ] {
            let mut v = valid.clone();
            v[key] = value;
            invalid.push(v);
        }
        let mut too_many = valid.clone();
        too_many["metrics"] = serde_json::Value::Object(
            (0..51)
                .map(|i| (i.to_string(), serde_json::json!(i)))
                .collect(),
        );
        invalid.push(too_many);
        for v in invalid {
            let r = bot_call(
                &st,
                "/api/check/pairs/1/status",
                Some("check-secret"),
                Some(&v.to_string()),
            )
            .await;
            assert_eq!(r.status(), StatusCode::BAD_REQUEST);
        }
        assert_eq!(
            bot_call(
                &st,
                "/api/check/pairs/1/status",
                Some("check-secret"),
                Some(&valid.to_string())
            )
            .await
            .status(),
            StatusCode::NO_CONTENT
        );
        let p = pair_json(
            bot_call(
                &st,
                "/api/bot/pairs/1?discord_user_id=12345678901234567",
                Some("bot-secret"),
                None,
            )
            .await,
        )
        .await;
        assert_eq!(p["status"], "pass");
        assert_eq!(p["metrics"], valid["metrics"]);
        assert_eq!(p["cadmpeg_rev"], valid["cadmpeg_rev"]);
        assert!(p["checked_at"].as_str().unwrap().ends_with('Z'));
        let mut requeue = valid.clone();
        requeue["status"] = serde_json::json!("new");
        bot_call(
            &st,
            "/api/check/pairs/1/status",
            Some("check-secret"),
            Some(&requeue.to_string()),
        )
        .await;
        let requeued =
            pair_json(bot_call(&st, "/api/bot/pairs/1", Some("bot-secret"), None).await).await;
        assert_eq!(requeued["checked_at"], p["checked_at"]);
        std::fs::remove_dir_all(&st.data_dir).unwrap();
    }

    #[test]
    fn pairs_assembly_signatures_and_cadmpeg_declarations() {
        let st = pair_state();
        let file = st.data_dir.join("fixture");
        for (ext, bytes, program) in [
            ("sldasm", &b"\xd0\xcf\x11\xe0rest"[..], "SolidWorks"),
            ("asm", &b"header #UGC:2 assembly"[..], "Creo"),
            ("catproduct", &b"V5_CFV2\0rest"[..], "CATIA"),
        ] {
            std::fs::write(&file, bytes).unwrap();
            let (got, version) =
                crate::pairs::inspect("/nonexistent".into(), file.clone(), ext.into())
                    .ok()
                    .unwrap();
            assert_eq!(got, program);
            assert_eq!(version, None);
            std::fs::write(&file, b"wrong signature").unwrap();
            assert!(
                crate::pairs::inspect("/nonexistent".into(), file.clone(), ext.into()).is_err()
            );
        }
        for (ext, format, key, version, program) in [
            ("prt", "creo", "version_line", "7.0", "Creo"),
            ("prt", "nx", "ugii_version", "2412", "NX"),
            ("ipt", "inventor", "rse_db_schema", "31", "Inventor"),
            ("catpart", "catia", "last_save_version", "V5R20", "CATIA"),
            ("sldprt", "sldprt", "sw_version", "2025", "SolidWorks"),
            ("pvz", "pvz", "file_version", "0303", "Creo View"),
            ("smt", "sat", "file_version", "7.0", "ACIS"),
            ("igs", "iges", "file_version", "5.3", "IGES"),
        ] {
            let data = serde_json::json!({"command":"inspect","summary":{"identity":{"classification":"classified","dialects":{"primary":{"dialect":format!("{format}:test"),"declared":{key:version}}}}}});
            std::fs::write(&file, data.to_string()).unwrap();
            let (got, v) = crate::pairs::fixture_inspect("unused".into(), file.clone(), ext.into())
                .ok()
                .unwrap();
            assert_eq!(got, program);
            assert_eq!(v.as_deref(), Some(version));
        }
        std::fs::remove_dir_all(&st.data_dir).unwrap();
    }

    #[test]
    fn pair_extensions_read_numbered_creo_saves() {
        for (name, ext) in [
            ("P01a.prt.3", "prt"),
            ("a01a.ASM.12", "asm"),
            ("P01a.CATPart", "catpart"),
            ("part.x.3", "3"),
            ("part.prt.", ""),
            ("part", ""),
        ] {
            assert_eq!(crate::pairs::extension(name), ext);
        }
    }

    fn bot_state(token: Option<&str>) -> Arc<AppState> {
        let mut st = crate::app_state(
            db::open(std::path::Path::new(":memory:")).unwrap(),
            std::env::temp_dir(),
            "a".repeat(64),
        )
        .unwrap();
        st.bot = Bot::configured(token.map(str::to_string), None).unwrap();
        Arc::new(st)
    }

    async fn cam_batch(st: &Arc<AppState>, token: &str, files: &[(&str, &[u8])]) -> Response {
        use tower::ServiceExt;
        let mut body = b"--batch-boundary\r\nContent-Disposition: form-data; name=\"bundle\"; filename=\"cam.zip\"\r\n\r\n".to_vec();
        body.extend(bundle_zip(files));
        body.extend(b"\r\n--batch-boundary--\r\n");
        let chunks = body
            .chunks(97)
            .map(|c| Ok::<_, std::io::Error>(c.to_vec()))
            .collect::<Vec<_>>();
        let request = axum::http::Request::post(format!("/v/{token}/bulk"))
            .header(
                header::CONTENT_TYPE,
                "multipart/form-data; boundary=batch-boundary",
            )
            .header(header::ACCEPT, "application/json")
            .body(axum::body::Body::from_stream(futures_util::stream::iter(
                chunks,
            )))
            .unwrap();
        router(st.clone()).oneshot(request).await.unwrap()
    }

    #[tokio::test]
    async fn cam_onboarding_from_link_alone_sets_cookie_and_accepts_card_app_and_build() {
        use tower::ServiceExt;
        let st = pair_state();
        let v = bot_volunteer(&st, "new-helper", None, "");
        let response = router(st.clone())
            .oneshot(
                axum::http::Request::get(format!("/v/{}", v.token))
                    .body(axum::body::Body::empty())
                    .unwrap(),
            )
            .await
            .unwrap();
        assert_eq!(response.status(), StatusCode::OK);
        let cookie = response.headers()[header::SET_COOKIE]
            .to_str()
            .unwrap()
            .split(';')
            .next()
            .unwrap()
            .to_string();
        let html = String::from_utf8(
            axum::body::to_bytes(response.into_body(), 1024 * 1024)
                .await
                .unwrap()
                .to_vec(),
        )
        .unwrap();
        assert!(html.contains("action=\"/me/card\""));
        assert!(html.contains("/booklet.pdf"));
        assert!(html.contains(
            "Files you send stay private; CC0 1.0 only if you tick the public dedication"
        ));
        assert!(html.contains("CC BY 4.0"));
        let browser = router(st.clone())
            .oneshot(
                axum::http::Request::get(format!("/v/{}", v.token))
                    .header(header::ACCEPT, "text/html")
                    .body(axum::body::Body::empty())
                    .unwrap(),
            )
            .await
            .unwrap();
        assert_eq!(browser.status(), StatusCode::SEE_OTHER);
        assert_eq!(browser.headers()[header::LOCATION], "/me");
        assert!(browser.headers().contains_key(header::SET_COOKIE));
        for (path, form, use_cookie) in [
            ("/me/card".to_string(), "credit=", true),
            (
                format!("/v/{}/apps", v.token),
                "fusion=yes&fusion_detail=2705.1.30&fusion_tpl=default+metric",
                false,
            ),
            (
                "/me/flow/fusion/check".to_string(),
                "version=2705.1.30",
                true,
            ),
        ] {
            let mut request = axum::http::Request::post(path)
                .header(header::CONTENT_TYPE, "application/x-www-form-urlencoded");
            if use_cookie {
                request = request.header(header::COOKIE, &cookie);
            }
            let response = router(st.clone())
                .oneshot(request.body(axum::body::Body::from(form)).unwrap())
                .await
                .unwrap();
            assert_eq!(response.status(), StatusCode::SEE_OTHER);
        }
        let v = st.volunteer(&v.token).unwrap();
        assert_eq!(v.apps, "fusion");
        assert_eq!(card_json(&v)["cc0"], false);
        assert!(!version_stale(&v, App::from_key("fusion").unwrap()));
        let receipt = pair_json(cam_batch(&st, &v.token, &[("M01a.f3d", b"dummy")]).await).await;
        assert_eq!(receipt["files"][0]["stored"], true);
        std::fs::remove_dir_all(&st.data_dir).unwrap();
    }

    #[tokio::test]
    async fn cam_bulk_errors_are_json_with_status_code_message_and_recovery_url() {
        use tower::ServiceExt;
        let st = pair_state();
        let v = bot_volunteer(&st, "new-helper", None, "");
        let response = cam_batch(&st, &v.token, &[("M01a.f3d", b"dummy")]).await;
        assert_eq!(response.status(), StatusCode::BAD_REQUEST);
        let error = pair_json(response).await;
        assert_eq!(error["status"], 400);
        assert_eq!(error["error"], "fusion_required");
        assert_eq!(error["fix_url"], format!("/v/{}/apps", v.token));
        assert!(error["message"].as_str().unwrap().contains("Fusion"));
        let v = bot_volunteer(&st, "fusion-helper", None, "fusion");
        for (method, path, content_type, body, status, code) in [
            ("POST", format!("/v/{}/bulk", v.token), "text/plain", "", 400, "request_rejected"),
            ("POST", format!("/v/{}/bulk", v.token), "multipart/form-data; boundary=x", "--x--\r\n", 400, "request_rejected"),
            ("POST", "/v/invalid/bulk".into(), "multipart/form-data; boundary=x", "--x--\r\n", 404, "not_found"),
            ("GET", format!("/v/{}/bulk/999", v.token), "text/plain", "", 404, "not_found"),
            ("GET", format!("/v/{}/bulk/not-a-number", v.token), "text/plain", "", 400, "request_rejected"),
            ("PUT", format!("/v/{}/bulk", v.token), "text/plain", "", 405, "method_not_allowed"),
            ("POST", format!("/v/{}/bulk", v.token), "multipart/form-data; boundary=x", "--x\r\nContent-Disposition: form-data; name=\"bundle\"; filename=\"bad.zip\"\r\n\r\nPK\x03\x04\r\n--x--\r\n", 400, "archive_rejected"),
        ] {
            let response = router(st.clone()).oneshot(axum::http::Request::builder()
                .method(method).uri(&path).header(header::ACCEPT, "application/json, text/html")
                .header(header::CONTENT_TYPE, content_type)
                .body(axum::body::Body::from(body)).unwrap()).await.unwrap();
            assert_eq!(response.status().as_u16(), status, "{path}");
            assert_eq!(response.headers()[header::CACHE_CONTROL], "no-store");
            assert_eq!(response.headers()[header::CONTENT_TYPE], "application/json");
            let error = pair_json(response).await;
            assert_eq!(error["status"], status);
            assert_eq!(error["error"], code);
            assert!(include_str!("../agents.txt").contains(&format!("- {code} (")));
            assert!(error["message"].is_string());
            assert!(error["fix_url"].as_str().unwrap().starts_with('/'));
            if code == "archive_rejected" {
                let id = error["batch"].as_i64().unwrap();
                let response = router(st.clone()).oneshot(axum::http::Request::get(format!("/v/{}/bulk/{id}", v.token))
                    .header(header::ACCEPT, "application/json").body(axum::body::Body::empty()).unwrap()).await.unwrap();
                assert_eq!(pair_json(response).await, error);
            }
        }
        std::fs::remove_dir_all(&st.data_dir).unwrap();
    }

    #[tokio::test]
    async fn cam_bulk_quota_and_storage_failures_are_json() {
        let st = pair_state();
        let v = bot_volunteer(&st, "fusion-helper", None, "fusion");
        fake_upload(&st.conn().unwrap(), v.id, "fusion:M01a");
        st.conn()
            .unwrap()
            .execute(
                "UPDATE uploads SET size=?1 WHERE volunteer_id=?2",
                rusqlite::params![MAX_BYTES_PER_VOLUNTEER, v.id],
            )
            .unwrap();
        let response = cam_batch(&st, &v.token, &[("M01a.f3d", b"dummy")]).await;
        assert_eq!(response.status(), StatusCode::BAD_REQUEST);
        let error = pair_json(response).await;
        assert_eq!(error["error"], "storage_limit");
        assert_eq!(error["status"], 400);
        assert_eq!(error["fix_url"], format!("/v/{}", v.token));
        st.conn()
            .unwrap()
            .execute("UPDATE uploads SET size=0 WHERE volunteer_id=?1", [v.id])
            .unwrap();
        std::fs::write(st.data_dir.join("bundles"), b"not a directory").unwrap();
        let response = cam_batch(&st, &v.token, &[("M01a.f3d", b"dummy")]).await;
        assert_eq!(response.status(), StatusCode::INTERNAL_SERVER_ERROR);
        let error = pair_json(response).await;
        assert_eq!(error["error"], "internal_error");
        assert_eq!(error["status"], 500);
        assert!(error["message"].as_str().unwrap().contains("Try again"));
        assert_eq!(error["fix_url"], format!("/v/{}", v.token));
        std::fs::remove_dir_all(&st.data_dir).unwrap();
    }

    #[test]
    fn booklet_and_licence_keep_private_files_separate_from_optional_cc0() {
        for text in [
            include_str!("../../recipes.html"),
            include_str!("../../LICENSE-booklet.md"),
        ] {
            assert!(text.contains("stay private"));
            assert!(text.contains("tick") && text.contains("public dedication"));
            assert!(text.contains("CC BY 4.0"));
            assert!(!text.contains("Files sent by volunteers: CC0 1.0"));
            assert!(!text.contains("each is dedicated to the public domain"));
        }
    }

    #[tokio::test]
    async fn cam_bulk_multiple_posts_and_rejected_members_keep_their_own_receipts() {
        let st = pair_state();
        let mut v = bot_volunteer(&st, "test", None, "fusion");
        v.card = Some(serde_json::json!({"checked":{"fusion":db::now()}}).to_string());
        db::set_card(&st.conn().unwrap(), v.id, v.card.as_deref().unwrap()).unwrap();
        let files: Vec<(&str, &[u8])> = vec![
            ("M01a__fanuc.nc", b"G0 X0"),
            ("M01a__haas.nc", b"G0 X0"),
            ("posts/fanuc.cps", b"post"),
            ("posts/haas.cps", b"post"),
            ("M01a.f3d", b"dummy"),
            ("M01a__missing.nc", b"G0 X0"),
            ("posts/evil.cps", b"MZprogram"),
            ("M01a__evil.nc", b"G0 X0"),
            ("M99a.f3d", b"dummy"),
            ("M03a.f3d", b"dummy"),
            ("M01b.f3d", b""),
            ("M01c.f3d", b"one"),
            ("m01C.F3D", b"two"),
            ("M01b__fanuc.txt", b"G0 X0"),
            (".DS_Store", b"metadata"),
        ];
        let receipt = pair_json(cam_batch(&st, &v.token, &files).await).await;
        let rows = receipt["files"].as_array().unwrap();
        assert_eq!(rows.len(), files.len());
        assert_eq!(receipt["summary"], "Stored 6 of 15 files.");
        for i in 0..5 {
            assert_eq!(rows[i]["stored"], true, "{}", rows[i]);
        }
        assert_eq!(rows[0]["post_processor"]["name"], "posts/fanuc.cps");
        assert_eq!(rows[1]["post_processor"]["name"], "posts/haas.cps");
        for i in 5..13 {
            assert_eq!(rows[i]["stored"], false, "{}", rows[i]);
            assert!(rows[i]["reason"].is_string());
        }
        assert_eq!(rows[6]["reason"], "blocked: program or script");
        assert!(rows[9]["reason"].as_str().unwrap().contains("M02a"));
        assert_eq!(rows[11]["reason"], "Duplicate file name in ZIP.");
        assert_eq!(rows[13]["stored"], true);
        assert_eq!(rows[14]["stored"], false);
        assert_eq!(rows[14]["reason"], "Unknown name in your Fusion steps.");
        assert_eq!(
            progress(&st.conn().unwrap(), &st.content(), &v)
                .unwrap()
                .latest
                .len(),
            1
        );
        assert_eq!(db::coverage_rows(&st.conn().unwrap()).unwrap().1.len(), 1);
        assert!(!db::step_helpers(&st.conn().unwrap(), -1)
            .unwrap()
            .contains_key("fusion:M01b"));
        let uploads = db::uploads_for(&st.conn().unwrap(), v.id).unwrap();
        assert_eq!(uploads.len(), 4);
        let paths: HashSet<_> = uploads.iter().map(|u| &u.stored_path).collect();
        assert_eq!(paths.len(), 4); // Equal program bytes must not overwrite another post's file.
        assert_eq!(
            db::wakes_after(&st.conn().unwrap(), 0, 100).unwrap().len(),
            1
        );
        // A stale build is refused by the same step check used for individual uploads.
        db::set_card(&st.conn().unwrap(), v.id, "{}").unwrap();
        let stale = pair_json(cam_batch(&st, &v.token, &[("M01a.f3d", b"dummy")]).await).await;
        assert_eq!(stale["files"][0]["stored"], false);
        assert!(stale["files"][0]["reason"]
            .as_str()
            .unwrap()
            .contains("confirm"));
        let other = bot_volunteer(&st, "other", None, "inventor-2025");
        assert_eq!(
            cam_batch(&st, &other.token, &[("M01a.f3d", b"dummy")])
                .await
                .status(),
            StatusCode::BAD_REQUEST
        );
        std::fs::remove_dir_all(&st.data_dir).unwrap();
    }

    #[tokio::test]
    async fn cam_bulk_thirty_files_share_single_upload_checks_and_private_receipts() {
        use tower::ServiceExt;
        let st = pair_state();
        let mut v = bot_volunteer(&st, "test", None, "fusion");
        v.card = Some(serde_json::json!({"checked":{"fusion":db::now()}}).to_string());
        db::set_card(&st.conn().unwrap(), v.id, v.card.as_deref().unwrap()).unwrap();
        db::set_setting(&st.conn().unwrap(), "watch_files", "M01a,M02a,M03a").unwrap();
        let own = steps::steps_for(&st.content().booklet, &[App::from_key("fusion").unwrap()]);
        assert_eq!(own.iter().filter(|s| s.is_cam()).count(), 25);
        // Leave out the three extra WCS corners (M01d-f) so the zip stays at 30 files.
        let mut names: Vec<String> = own
            .iter()
            .filter(|s| s.is_cam() && !["M01d", "M01e", "M01f"].contains(&s.file_id().as_str()))
            .map(|s| s.file_name(1))
            .collect();
        assert_eq!(names.len(), 22);
        names.extend(
            [
                "M02a.tools",
                "M03a__fanuc.nc",
                "m03A__fanuc.tap",
                "M01c__fanuc.txt",
                "posts/fanuc.cps",
                "unknown.f3d",
                "../M01a.f3d",
                "bad.sh",
            ]
            .map(str::to_string),
        );
        assert_eq!(names.len(), 30);
        names.reverse();
        let files: Vec<_> = names
            .iter()
            .map(|name| (name.as_str(), b"dummy".as_slice()))
            .collect();
        let response = cam_batch(&st, &v.token, &files).await;
        assert_eq!(response.status(), StatusCode::OK);
        let receipt = pair_json(response).await;
        let rows = receipt["files"].as_array().unwrap();
        assert_eq!(rows.len(), 30);
        assert_eq!(receipt["summary"], "Stored 27 of 30 files.");
        for row in rows {
            let name = row["name"].as_str().unwrap();
            match name {
                "unknown.f3d" => {
                    assert_eq!(row["stored"], false);
                    assert!(row["step"].is_null());
                    assert_eq!(row["reason"], "Unknown name in your Fusion steps.");
                }
                "../M01a.f3d" => {
                    assert_eq!(row["stored"], false);
                    assert!(row["reason"].as_str().unwrap().contains("Unsafe ZIP path"));
                }
                "bad.sh" => {
                    assert_eq!(row["stored"], false);
                    assert_eq!(row["reason"], "blocked: program or script");
                }
                "posts/fanuc.cps" => {
                    assert_eq!(row["stored"], true);
                    assert!(row["step"].is_null());
                }
                _ => {
                    assert_eq!(row["stored"], true, "{row}");
                    assert_eq!(row["verdict"], "unchecked");
                    assert!(row["step"].as_str().unwrap().starts_with("fusion:M"));
                    if name.contains("__") {
                        assert_eq!(row["post_processor"]["name"], "posts/fanuc.cps");
                    }
                }
            }
        }
        let uploads = db::uploads_for(&st.conn().unwrap(), v.id).unwrap();
        assert_eq!(uploads.len(), 26); // 22 designs, three programs, and one library; post is shared.
        for upload in &uploads {
            assert!(st.data_dir.join(&upload.stored_path).is_file());
            let booklet = crate::booklet::parse(include_str!("../../recipes.html")).unwrap();
            assert_eq!(upload.booklet.as_deref(), Some(booklet.version.as_str()));
            assert!(upload.rev.unwrap() >= 1);
            let outcome: Outcome = serde_json::from_str(&upload.outcome).unwrap();
            assert_eq!(outcome.verdict, Verdict::Unchecked);
        }
        let batch = receipt["batch"].as_i64().unwrap();
        let wakes = db::wakes_after(&st.conn().unwrap(), 0, 100).unwrap();
        assert_eq!(wakes.len(), 1);
        assert_eq!(
            wakes[0].1,
            format!("upload: test sent a batch of 30 files (batch {batch})")
        );
        let p = progress(&st.conn().unwrap(), &st.content(), &v).unwrap();
        assert_eq!(p.latest.len(), 22); // Exports never replace a design's outcome or finish a step.
                                        // The same primary file produces the same outcome through the ordinary endpoint.
        let before = uploads
            .iter()
            .find(|u| u.original_name == "M03a.f3d")
            .unwrap();
        let request = axum::http::Request::post(format!("/v/{}/step/fusion:M03a/upload", v.token))
            .header(
                header::CONTENT_TYPE,
                "multipart/form-data; boundary=pairs-boundary",
            )
            .body(axum::body::Body::from(pair_body(
                &[("file", "M03a.f3d", "dummy")],
                &[],
            )))
            .unwrap();
        assert_eq!(
            router(st.clone()).oneshot(request).await.unwrap().status(),
            StatusCode::SEE_OTHER
        );
        let after = db::uploads_for(&st.conn().unwrap(), v.id)
            .unwrap()
            .pop()
            .unwrap();
        assert_eq!(before.outcome, after.outcome);
        let path = format!("/v/{}/bulk/{batch}", v.token);
        let get = |path: String, accept: &str| {
            router(st.clone()).oneshot(
                axum::http::Request::get(path)
                    .header(header::ACCEPT, accept)
                    .body(axum::body::Body::empty())
                    .unwrap(),
            )
        };
        assert_eq!(
            pair_json(get(path.clone(), "application/json").await.unwrap()).await,
            receipt
        );
        let html_redirect = get(path, "text/html").await.unwrap();
        assert_eq!(html_redirect.status(), StatusCode::SEE_OTHER);
        let location = html_redirect.headers()[header::LOCATION].to_str().unwrap();
        assert_eq!(location, format!("/me/bulk/{batch}"));
        let cookie = html_redirect.headers()[header::SET_COOKIE]
            .to_str()
            .unwrap()
            .split(';')
            .next()
            .unwrap();
        let html_response = router(st.clone())
            .oneshot(
                axum::http::Request::get(location)
                    .header(header::ACCEPT, "text/html")
                    .header(header::COOKIE, cookie)
                    .body(axum::body::Body::empty())
                    .unwrap(),
            )
            .await
            .unwrap();
        assert_eq!(html_response.status(), StatusCode::OK);
        assert_eq!(html_response.headers()[header::CACHE_CONTROL], "no-store");
        let html = String::from_utf8(
            axum::body::to_bytes(html_response.into_body(), 1024 * 1024)
                .await
                .unwrap()
                .to_vec(),
        )
        .unwrap();
        assert_eq!(html.matches("<tr>").count(), 31);
        assert!(html.contains("../M01a.f3d"));
        let post_path = format!("/v/{}/bundles/{batch}/3", v.token);
        let post = get(post_path, "application/octet-stream").await.unwrap();
        assert_eq!(post.status(), StatusCode::OK);
        assert_eq!(
            &axum::body::to_bytes(post.into_body(), 1024).await.unwrap()[..],
            b"dummy"
        );
        let other = bot_volunteer(&st, "other", None, "fusion");
        assert_eq!(
            get(
                format!("/v/{}/bulk/{batch}", other.token),
                "application/json"
            )
            .await
            .unwrap()
            .status(),
            StatusCode::NOT_FOUND
        );
        for path in ["/agents.txt", "/cam-recipes.json"] {
            assert_eq!(
                get(path.into(), "application/json").await.unwrap().status(),
                StatusCode::OK
            );
        }
        std::fs::remove_dir_all(&st.data_dir).unwrap();
    }

    #[tokio::test]
    async fn cam_uploads_keep_required_tools_and_optional_nc_exports() {
        use tower::ServiceExt;
        let mut st = bot_state(None);
        let dir = std::env::temp_dir().join(format!("fx-cam-{:032x}", rand::random::<u128>()));
        std::fs::create_dir(&dir).unwrap();
        Arc::get_mut(&mut st).unwrap().data_dir = dir.clone();
        let mut v = bot_volunteer(&st, "test", None, "fusion");
        v.card = Some(serde_json::json!({"checked":{"fusion":db::now()}}).to_string());
        db::set_card(&st.conn().unwrap(), v.id, v.card.as_deref().unwrap()).unwrap();
        for id in ["M01a", "M05a"] {
            fake_upload(&st.conn().unwrap(), v.id, &format!("fusion:{id}"));
        }
        let send = |id: &str, files: &[(&str, &str, &str)]| {
            let req = axum::http::Request::post(format!("/v/{}/step/fusion:{id}/upload", v.token))
                .header(
                    header::CONTENT_TYPE,
                    "multipart/form-data; boundary=pairs-boundary",
                )
                .body(axum::body::Body::from(pair_body(files, &[])))
                .unwrap();
            router(st.clone()).oneshot(req)
        };
        assert_eq!(
            send("M02a", &[("file", "M02a.f3d", "design")])
                .await
                .unwrap()
                .status(),
            StatusCode::BAD_REQUEST
        );
        assert_eq!(
            send(
                "M02a",
                &[
                    ("file", "M02a.f3d", "design"),
                    ("tools", "M02a.txt", "library")
                ]
            )
            .await
            .unwrap()
            .status(),
            StatusCode::BAD_REQUEST
        );
        assert_eq!(
            send(
                "M02a",
                &[
                    ("file", "M02a.f3z", "design"),
                    ("tools", "M02a.tools", "library")
                ]
            )
            .await
            .unwrap()
            .status(),
            StatusCode::SEE_OTHER
        );
        assert_eq!(
            send("M11a", &[("file", "M11a.f3d", "post design")])
                .await
                .unwrap()
                .status(),
            StatusCode::SEE_OTHER
        );
        for ext in ["nc", "tap", "txt"] {
            let name = format!("M11b__haas.{ext}");
            let design = format!("post {ext}");
            assert_eq!(
                send(
                    "M11b",
                    &[("file", "M11b.f3d", &design), ("nc", &name, "G0 X0")]
                )
                .await
                .unwrap()
                .status(),
                StatusCode::SEE_OTHER
            );
        }
        let uploads = db::uploads_for(&st.conn().unwrap(), v.id).unwrap();
        for u in uploads.iter().filter(|u| {
            matches!(
                u.step.as_str(),
                "fusion:M02a" | "fusion:M11a" | "fusion:M11b"
            )
        }) {
            assert_eq!(u.verdict, "unchecked");
            assert!(u.outcome.contains("by hand"));
            let ext = if u.step == "fusion:M02a" {
                "tools"
            } else if u.step == "fusion:M11a" {
                continue;
            } else {
                *exports_of(&st, &u.stored_path).first().unwrap()
            };
            assert!(exports_of(&st, &u.stored_path).contains(&ext));
            assert!(dir.join(&u.stored_path).with_extension(ext).is_file());
        }
        let page = vol_step(
            State(st.clone()),
            Path((v.token.clone(), "fusion:M02a".into())),
        )
        .await
        .unwrap()
        .into_response();
        let html = String::from_utf8(
            axum::body::to_bytes(page.into_body(), usize::MAX)
                .await
                .unwrap()
                .to_vec(),
        )
        .unwrap();
        assert!(html.contains("M02a.tools") && html.contains("Received with it"));
        assert!(html.contains(" multiple") && html.contains(".tools"));
        assert!(html.contains("Manufacture") && html.contains("checked by hand"));
        std::fs::remove_dir_all(dir).unwrap();
    }

    #[tokio::test]
    async fn a_drawing_needs_its_exports_and_keeps_them_beside_it() {
        use tower::ServiceExt;
        let mut st = bot_state(None);
        let dir = std::env::temp_dir().join(format!("fx-draw-{:032x}", rand::random::<u128>()));
        std::fs::create_dir(&dir).unwrap();
        Arc::get_mut(&mut st).unwrap().data_dir = dir.clone();
        let v = bot_volunteer(&st, "drafter", None, "inventor-2025");
        fake_upload(&st.conn().unwrap(), v.id, "inventor-2025:D04a");
        let send = |files: &[(&str, &str, &str)]| {
            let req =
                axum::http::Request::post(format!("/v/{}/step/inventor-2025:D05a/upload", v.token))
                    .header(
                        header::CONTENT_TYPE,
                        "multipart/form-data; boundary=pairs-boundary",
                    )
                    .body(axum::body::Body::from(pair_body(files, &[])))
                    .unwrap();
            router(st.clone()).oneshot(req)
        };
        let alone = send(&[("file", "D05a.idw", "drawing")]).await.unwrap();
        assert_eq!(alone.status(), StatusCode::BAD_REQUEST);
        let not_pdf = send(&[("file", "D05a.idw", "drawing"), ("pdf", "D05a.pdf", "text")])
            .await
            .unwrap();
        assert_eq!(not_pdf.status(), StatusCode::BAD_REQUEST);
        let no_dxf = send(&[
            ("file", "D05a.idw", "drawing"),
            ("pdf", "D05a.pdf", "%PDF-1.7 sheet"),
        ])
        .await
        .unwrap();
        assert_eq!(no_dxf.status(), StatusCode::BAD_REQUEST);
        let ok = send(&[
            ("file", "D05a.idw", "drawing"),
            ("pdf", "D05a.pdf", "%PDF-1.7 sheet"),
            ("dxf", "D05a.dxf", "0\nSECTION"),
        ])
        .await
        .unwrap();
        assert_eq!(ok.status(), StatusCode::SEE_OTHER);
        {
            let c = st.conn().unwrap();
            let u = db::uploads_for(&c, v.id)
                .unwrap()
                .into_iter()
                .find(|u| u.step == "inventor-2025:D05a")
                .unwrap();
            assert_eq!(u.verdict, "unchecked");
            let stored = dir.join(&u.stored_path);
            assert_eq!(std::fs::read(&stored).unwrap(), b"drawing");
            assert_eq!(
                std::fs::read(stored.with_extension("pdf")).unwrap(),
                b"%PDF-1.7 sheet"
            );
            assert_eq!(exports_of(&st, &u.stored_path), ["pdf", "dxf"]);
        }
        // The PDF is optional: the drawing and its DXF are enough.
        let no_pdf = send(&[
            ("file", "D05a.idw", "drawing"),
            ("dxf", "D05a.dxf", "0\nSECTION"),
        ])
        .await
        .unwrap();
        assert_eq!(no_pdf.status(), StatusCode::SEE_OTHER);
        let _ = std::fs::remove_dir_all(&dir);
    }

    fn bot_volunteer(st: &AppState, handle: &str, username: Option<&str>, apps: &str) -> Volunteer {
        let c = st.conn().unwrap();
        db::create_volunteer(&c, handle, &format!("{handle:0>64}")).unwrap();
        let v = db::volunteer_by_handle(&c, handle).unwrap().unwrap();
        db::set_discord(&c, v.id, username).unwrap();
        db::set_apps(&c, v.id, apps).unwrap();
        db::volunteer_by_handle(&c, handle).unwrap().unwrap()
    }

    async fn bot_call(
        st: &Arc<AppState>,
        path: &str,
        token: Option<&str>,
        body: Option<&str>,
    ) -> Response {
        use tower::ServiceExt;
        let mut req = axum::http::Request::builder()
            .uri(path)
            .method(if body.is_some() { "POST" } else { "GET" });
        if let Some(token) = token {
            req = req.header(header::AUTHORIZATION, format!("Bearer {token}"));
        }
        router(st.clone())
            .oneshot(
                req.body(axum::body::Body::from(body.unwrap_or("").to_string()))
                    .unwrap(),
            )
            .await
            .unwrap()
    }

    #[tokio::test]
    async fn bot_roster_has_only_discord_fields_and_all_started_sources() {
        let st = bot_state(Some("secret"));
        bot_volunteer(&st, "hidden", None, "inventor-2025");
        let pending = bot_volunteer(&st, "pending", Some(" Z_HELPER "), "");
        db::touch(&st.conn().unwrap(), pending.id).unwrap();
        bot_volunteer(&st, "ready", Some("A_HELPER"), "fusion");
        let uploaded = bot_volunteer(&st, "uploaded", Some("b_helper"), "");
        fake_upload(&st.conn().unwrap(), uploaded.id, "fusion:P01a");
        let outside = bot_volunteer(&st, "outside", Some("c_helper"), "");
        db::set_contributed(&st.conn().unwrap(), outside.id, true).unwrap();
        db::match_discord(&st.conn().unwrap(), "a_helper", "123456789012345678").unwrap();
        let r = bot_call(&st, "/api/bot/roster", Some("secret"), None).await;
        assert_eq!(r.status(), StatusCode::OK);
        assert_eq!(r.headers()[header::CACHE_CONTROL], "no-store");
        assert!(!r.headers().contains_key(header::SET_COOKIE));
        assert!(!r
            .headers()
            .contains_key(header::ACCESS_CONTROL_ALLOW_ORIGIN));
        let bytes = axum::body::to_bytes(r.into_body(), 4096).await.unwrap();
        assert_eq!(
            serde_json::from_slice::<serde_json::Value>(&bytes).unwrap(),
            serde_json::json!({
                "volunteers": [
                    {"discord_username": "a_helper", "discord_user_id": "123456789012345678", "started": true},
                    {"discord_username": "b_helper", "discord_user_id": null, "started": true},
                    {"discord_username": "c_helper", "discord_user_id": null, "started": true},
                    {"discord_username": "z_helper", "discord_user_id": null, "started": false}
                ]
            })
        );
    }

    #[test]
    fn redecode_retries_unmeasured_cam_parts_but_not_measured_ones() {
        let st = bot_state(None);
        let v = bot_volunteer(&st, "cam-maker", None, "fusion");
        let c = st.conn().unwrap();
        fake_upload(&c, v.id, "fusion:M01a");
        fake_upload(&c, v.id, "fusion:M01b");
        fake_upload(&c, v.id, "fusion:F01a");
        c.execute_batch(
            r#"UPDATE uploads SET verdict='unchecked', outcome='{"verdict":"unchecked","summary":"","notes":[],"measured":null,"internal":""}' WHERE id IN (1, 3);
               UPDATE uploads SET verdict='unchecked', outcome='{"verdict":"unchecked","summary":"","notes":[],"measured":{"volume":1.0,"bbox":[[0,0,0],[1,1,1]],"bodies":1,"faces":6},"internal":""}' WHERE id = 2;"#,
        )
        .unwrap();
        let ups = db::uploads_for(&c, v.id).unwrap();
        let picked: Vec<bool> = ups
            .iter()
            .map(|u| needs_redecode(u, &Step::parse(&u.step).unwrap()))
            .collect();
        // M01a has no measurement; M01b has one; F01a isn't CAM.
        assert_eq!(picked, [true, false, false]);
    }

    // Exercise the real sandbox using executable stand-ins, as the worker's decode tests do.
    #[tokio::test]
    async fn remeasure_refreshes_geometry_preserves_hand_verdicts_and_dry_run() {
        use std::os::unix::fs::PermissionsExt;
        let probe = std::process::Command::new("bwrap")
            .args(["--ro-bind", "/", "/", "--unshare-all", "true"])
            .stderr(std::process::Stdio::null())
            .status()
            .is_ok_and(|s| s.success());
        if !probe {
            assert_ne!(
                std::env::var("FIXTURE_CHECK_REQUIRE_BWRAP").as_deref(),
                Ok("1")
            );
            eprintln!("SKIP sandbox: bwrap cannot create namespaces here");
            return;
        }
        let mut st = bot_state(None);
        let state = Arc::get_mut(&mut st).unwrap();
        // /tmp is hidden inside the sandbox; /var/tmp tools remain read-only and visible.
        state.data_dir =
            PathBuf::from("/var/tmp").join(format!("fx-remeasure-{:032x}", rand::random::<u128>()));
        std::fs::create_dir_all(&state.data_dir).unwrap();
        let reader = state.data_dir.join("reader");
        let evaluator = state.data_dir.join("evaluator");
        std::fs::write(
            &reader,
            r#"#!/bin/sh
case "$1" in
check) echo checked ;;
convert)
  case "$2" in *.step|*.stp) [ "$5 $6" = '--to step:ap214' ] || exit 1 ;; esac
  cp "$2" "$4" ;;
*) exit 1 ;;
esac
"#,
        )
        .unwrap();
        std::fs::write(&evaluator, "#!/bin/sh\n[ \"$*\" = 'eval out.step --json-out eval.json' ] || exit 1\ncp out.step eval.json\n").unwrap();
        for tool in [&reader, &evaluator] {
            std::fs::set_permissions(tool, std::fs::Permissions::from_mode(0o700)).unwrap();
        }
        state.tools = Tools {
            cadmpeg_inventor: reader.clone(),
            cadmpeg_f3d: reader,
            solidcraft_cli: evaluator,
            timeout_secs: 2,
        };
        let content = Arc::get_mut(state.content.get_mut().unwrap()).unwrap();
        content.expect.insert(
            "F01a".into(),
            Expect {
                volume: Some(6392.7),
                ..Default::default()
            },
        );
        content.expect.insert(
            "F01d".into(),
            Expect {
                volume: Some(6392.7),
                differs_from: Some("a".into()),
                ..Default::default()
            },
        );
        let v = bot_volunteer(&st, "remeasure-maker", None, "fusion");
        let other = bot_volunteer(&st, "other-maker", None, "fusion");
        let wrong = serde_json::json!({"verdict":"mismatch","summary":"old","notes":[],"internal":"old log","measured":{"bodies":1,"faces":6,"volume":392.66,"bbox":[[0,0,0],[1,1,1]]}});
        let eval = r#"{"bodies":[{"volume_mm3":392.7,"faces":6,"bbox":{"min":[0,0,0],"max":[1,1,1]}},{"volume_mm3":6000,"faces":6,"bbox":{"min":[0,0,0],"max":[20,20,20]}}]}"#;
        {
            let c = st.conn().unwrap();
            for (vid, step, name) in [
                (v.id, "fusion:F01a", "native.f3d"),
                (v.id, "fusion:F01b", "reference.step"),
                (v.id, "fusion:F02a", "outside.f3d"),
                (other.id, "fusion:F01a", "other.f3d"),
                (v.id, "fusion:F01c", "missing.f3d"),
                (v.id, "fusion:F01d", "twin.f3d"),
            ] {
                fake_upload(&c, vid, step);
                let id = c.last_insert_rowid();
                let mut outcome = wrong.clone();
                if id == 2 {
                    outcome["checked_by_hand"] = serde_json::json!({"by":"reviewer","at":123});
                    outcome["verdict"] = "match".into();
                }
                c.execute("UPDATE uploads SET original_name=?1,stored_path=?1,verdict=?2,outcome=?3 WHERE id=?4", rusqlite::params![name,outcome["verdict"].as_str().unwrap(),outcome.to_string(),id]).unwrap();
                if id != 5 {
                    std::fs::write(st.data_dir.join(name), eval).unwrap();
                }
            }
        }
        let snapshot = || {
            let c = st.conn().unwrap();
            let rows = c
                .prepare("SELECT id,verdict,outcome FROM uploads ORDER BY id")
                .unwrap()
                .query_map([], |r| {
                    Ok((
                        r.get::<_, i64>(0)?,
                        r.get::<_, String>(1)?,
                        r.get::<_, String>(2)?,
                    ))
                })
                .unwrap()
                .collect::<Result<Vec<_>, _>>()
                .unwrap();
            (rows, db::events(&c, None, 100).unwrap().len())
        };
        let before = snapshot();
        let dry = remeasure(&st, Some(v.id), Some("F01"), true).await.unwrap();
        assert_eq!(
            snapshot(),
            before,
            "dry-run changes neither uploads nor events"
        );
        assert!(
            dry.last()
                .unwrap()
                .contains("3 changed, 3 measured, 1 failed"),
            "{dry:?}"
        );
        let live = remeasure(&st, Some(v.id), Some("F01"), false)
            .await
            .unwrap();
        assert_eq!(&dry[..dry.len() - 1], &live[..live.len() - 1]);
        let after = snapshot();
        assert_eq!(after.0[0].1, "match");
        let updated: Outcome = serde_json::from_str(&after.0[0].2).unwrap();
        assert_eq!(updated.measured.unwrap().bodies, 2);
        assert!(updated.internal.contains("392.66"));
        let hand: serde_json::Value = serde_json::from_str(&after.0[1].2).unwrap();
        assert_eq!(after.0[1].1, "match");
        assert_eq!(hand["summary"], "old");
        assert_eq!(hand["checked_by_hand"]["by"], "reviewer");
        assert_eq!(hand["measured"]["volume"], 6392.7);
        assert_eq!(
            &after.0[2..5],
            &before.0[2..5],
            "filters and failures leave other uploads alone"
        );
        let twin: Outcome = serde_json::from_str(&after.0[5].2).unwrap();
        assert!(
            twin.notes.iter().any(|n| n.contains("identical")),
            "{twin:?}"
        );
        assert_eq!(after.1, before.1 + 4);
        let repeat = remeasure(&st, Some(v.id), Some("F01"), false)
            .await
            .unwrap();
        assert!(repeat
            .last()
            .unwrap()
            .contains("0 changed, 3 measured, 1 failed"));
        assert_eq!(
            std::fs::read_to_string(st.data_dir.join("native.f3d")).unwrap(),
            eval
        );
        std::fs::remove_dir_all(&st.data_dir).unwrap();
    }

    #[test]
    fn redecode_leaves_files_that_still_fail_and_every_other_result_alone() {
        let st = bot_state(None);
        let v = bot_volunteer(&st, "private-maker", None, "fusion,creo-7");
        {
            let c = st.conn().unwrap();
            fake_upload(&c, v.id, "fusion:F01a");
            fake_upload(&c, v.id, "fusion:F01b");
            fake_upload(&c, v.id, "creo-7:P01a");
            c.execute(
                "UPDATE uploads SET verdict = 'unreadable' WHERE id IN (2, 3)",
                [],
            )
            .unwrap();
        }
        // No reader is installed here, so F01b still doesn't open; the Creo file is never read.
        assert!(redecode(&st, None).unwrap().is_empty());
        let c = st.conn().unwrap();
        let verdicts: Vec<String> = db::uploads_for(&c, v.id)
            .unwrap()
            .into_iter()
            .map(|u| u.verdict)
            .collect();
        assert_eq!(verdicts, ["match", "unreadable", "unreadable"]);
    }

    #[tokio::test]
    async fn bot_leaderboard_counts_and_consent() {
        let st = bot_state(Some("secret"));
        let v = bot_volunteer(&st, "private-maker", Some("maker"), "inventor-2027");
        let quiet = bot_volunteer(&st, "private-quiet", Some("quiet"), "fusion");
        bot_volunteer(&st, "private-idle", Some("idle"), "fusion");
        {
            let c = st.conn().unwrap();
            db::match_discord(&c, "maker", "123456789012345678").unwrap();
            fake_upload(&c, v.id, "inventor-2027:P01a");
            fake_upload(&c, v.id, "inventor-2027:P01a");
            fake_upload(&c, v.id, "inventor-2027:P02a");
            c.execute("UPDATE uploads SET verdict = 'mismatch' WHERE id = 3", [])
                .unwrap();
            fake_upload(&c, v.id, "inventor-2025:P01a");
            c.execute(
                "UPDATE uploads SET created = created - 30 * 86400 WHERE id = 4",
                [],
            )
            .unwrap();
            // Checked by hand: made, not checked.
            fake_upload(&c, v.id, "inventor-2027:P03a");
            c.execute("UPDATE uploads SET verdict = 'unchecked' WHERE id = 5", [])
                .unwrap();
            fake_upload(&c, quiet.id, "fusion:F01a");
        }
        let json =
            pair_json(bot_call(&st, "/api/bot/leaderboard", Some("secret"), None).await).await;
        let rows = json["volunteers"].as_array().unwrap();
        assert_eq!(rows.len(), 2);
        let maker = &rows[0];
        assert_eq!(maker["discord_username"], "maker");
        assert_eq!(maker["shown"], false);
        // P02a's latest try is a mismatch, so it isn't made yet.
        assert_eq!(maker["made"], 3);
        assert_eq!(maker["checked"], 2);
        assert_eq!(maker["files"], 5);
        assert_eq!(maker["week"], 2);
        assert_eq!(
            maker["programs"],
            serde_json::json!(["Inventor 2027", "Inventor 2025"])
        );
        let body = r#"{"discord_user_id":"123456789012345678","show":true}"#;
        let r = bot_call(
            &st,
            "/api/bot/leaderboard/consent",
            Some("secret"),
            Some(body),
        )
        .await;
        assert_eq!(pair_json(r).await["portal_login"], "private-maker");
        let json =
            pair_json(bot_call(&st, "/api/bot/leaderboard", Some("secret"), None).await).await;
        assert_eq!(json["volunteers"][0]["shown"], true);
        assert_eq!(json["volunteers"][1]["shown"], false);
        let unknown = r#"{"discord_user_id":"999999999999999999","show":true}"#;
        let r = bot_call(
            &st,
            "/api/bot/leaderboard/consent",
            Some("secret"),
            Some(unknown),
        )
        .await;
        assert_eq!(r.status(), StatusCode::NOT_FOUND);
        let r = bot_call(
            &st,
            "/api/bot/leaderboard/consent",
            Some("secret"),
            Some(r#"{"discord_user_id":"x","show":true}"#),
        )
        .await;
        assert_eq!(r.status(), StatusCode::BAD_REQUEST);
        let r = bot_call(&st, "/api/bot/leaderboard", Some("wrong"), None).await;
        assert_eq!(r.status(), StatusCode::NOT_FOUND);
    }

    #[tokio::test]
    async fn bot_leaderboard_counts_designs_once_per_person() {
        let st = bot_state(Some("secret"));
        let v = bot_volunteer(&st, "private-maker", Some("maker"), "fusion");
        {
            let c = st.conn().unwrap();
            db::match_discord(&c, "maker", "123456789012345678").unwrap();
            let pair = |user: &str, name: &str, sha: &str, test: i64| {
                c.execute(
                    "INSERT INTO pairs(discord_user_id, discord_username, source, program, native_ext, native_sha256, native_size, is_test, created, updated)
                     VALUES(?1, ?2, 'discord', 'Fusion', 'f3d', ?3, 1, ?4, 0, 0)",
                    rusqlite::params![user, name, sha, test],
                )
                .unwrap();
            };
            // The volunteer's own Discord id: one row, with two designs.
            pair("123456789012345678", "maker", "a", 0);
            pair("123456789012345678", "maker", "b", 0);
            // Someone without a portal login; their copy of "a" counts for its first sender.
            pair("223456789012345678", "outsider", "c", 0);
            pair("223456789012345678", "outsider", "a", 0);
            // A test pair never counts.
            pair("323456789012345678", "tester", "d", 1);
            let _ = v;
        }
        let json =
            pair_json(bot_call(&st, "/api/bot/leaderboard", Some("secret"), None).await).await;
        let rows = json["volunteers"].as_array().unwrap();
        assert_eq!(rows.len(), 2);
        assert_eq!(rows[0]["portal_login"], "private-maker");
        assert_eq!(rows[0]["designs"], 2);
        assert_eq!(rows[0]["files"], 0);
        assert_eq!(rows[1]["discord_username"], "outsider");
        assert_eq!(rows[1]["portal_login"], serde_json::Value::Null);
        assert_eq!(rows[1]["designs"], 1);
        assert_eq!(rows[1]["made"], 0);
    }

    #[tokio::test]
    async fn bot_uploads_lists_display_fields_newest_first() {
        let st = bot_state(Some("secret"));
        let v = bot_volunteer(
            &st,
            "private-helper",
            Some("private-discord"),
            "inventor-2027",
        );
        let t = bot_volunteer(&st, "demo", None, "fusion");
        {
            let c = st.conn().unwrap();
            fake_upload(&c, v.id, "inventor-2027:P01a");
            c.execute(
                "UPDATE uploads SET app_version = 'Inventor 2027 (2027.1)', original_name = 'P01a.ipt'",
                [],
            )
            .unwrap();
            fake_upload(&c, v.id, "inventor-2027:P04c");
            c.execute(
                "UPDATE uploads SET verdict = 'unchecked' WHERE id = (SELECT MAX(id) FROM uploads)",
                [],
            )
            .unwrap();
            fake_upload(&c, t.id, "fusion:F01a");
        }
        let r = bot_call(&st, "/api/bot/uploads", Some("wrong"), None).await;
        assert_eq!(r.status(), StatusCode::NOT_FOUND);
        let r = bot_call(&st, "/api/bot/uploads", Some("secret"), None).await;
        assert_eq!(r.status(), StatusCode::OK);
        assert_eq!(r.headers()[header::CACHE_CONTROL], "no-store");
        let json = pair_json(r).await;
        let rows = json["uploads"].as_array().unwrap();
        assert_eq!(
            rows.iter()
                .map(|r| r["id"].as_i64().unwrap())
                .collect::<Vec<_>>(),
            [3, 2, 1]
        );
        assert_eq!(rows[0]["program"], "Fusion");
        assert_eq!(rows[0]["is_test"], true);
        assert_eq!(rows[1]["recipe"], "P04c");
        assert_eq!(rows[1]["check"], "pending");
        assert_eq!(rows[1]["version"], "Inventor 2027");
        let first = &rows[2];
        assert_eq!(first["portal_login"], "private-helper");
        assert_eq!(first["discord_username"], "private-discord");
        assert_eq!(first["program"], "Inventor 2027");
        assert_eq!(first["version"], "Inventor 2027.1");
        assert_eq!(first["recipe"], "P01a");
        assert_eq!(first["booklet"], "v1.2");
        assert_eq!(first["file_name"], "P01a.ipt");
        assert_eq!(first["size"], 1);
        assert_eq!(first["check"], "match");
        assert!(first.as_object().unwrap().contains_key("checked_on"));
        assert!(first["checked_on"].is_null());
        assert_eq!(first["admin_path"], "v/private-helper");
        assert_eq!(first["is_test"], false);
        let text = json.to_string();
        assert!(!text.contains(&st.admin_token));
        assert!(!text.contains("stored_path") && !text.contains("sha256"));
        let page = pair_json(
            bot_call(
                &st,
                "/api/bot/uploads?after=1&limit=1",
                Some("secret"),
                None,
            )
            .await,
        )
        .await;
        assert_eq!(page["uploads"][0]["id"], 3);
        assert_eq!(page["uploads"].as_array().unwrap().len(), 1);
        let older =
            pair_json(bot_call(&st, "/api/bot/uploads?before=2", Some("secret"), None).await).await;
        assert_eq!(older["uploads"].as_array().unwrap().len(), 1);
        assert_eq!(older["uploads"][0]["id"], 1);
    }

    #[tokio::test]
    async fn bot_scoreboard_shape_counts_and_privacy() {
        let st = bot_state(Some("secret"));
        let first = bot_volunteer(
            &st,
            "private-first",
            Some("private-discord"),
            "inventor-2027",
        );
        let second = bot_volunteer(&st, "private-second", None, "");
        bot_volunteer(
            &st,
            "private-selected",
            Some("private-pending"),
            "inventor-2027,inventor-2025",
        );
        let fusion = bot_volunteer(&st, "private-fusion", None, "");
        {
            let c = st.conn().unwrap();
            fake_upload(&c, first.id, "inventor-2027:P01a");
            fake_upload(&c, first.id, "inventor-2027:P01a");
            fake_upload(&c, second.id, "inventor-2027:P01a");
            // The newest upload across helpers determines the check, even after a pass.
            c.execute(
                "UPDATE uploads SET verdict = 'mismatch' WHERE id = (SELECT MAX(id) FROM uploads)",
                [],
            )
            .unwrap();
            fake_upload(&c, first.id, "inventor-2027:P02a");
            c.execute(
                "UPDATE uploads SET verdict = 'unchecked' WHERE id = (SELECT MAX(id) FROM uploads)",
                [],
            )
            .unwrap();
            fake_upload(&c, second.id, "inventor-2027:S01a");
            fake_upload(&c, first.id, "inventor-2026:A01a");
            fake_upload(&c, fusion.id, "fusion:F01a");
            db::set_setting(&c, "test_accounts", "private-configured").unwrap();
        }
        for handle in ["demo", "newbie-preview", "ray-test", "private-configured"] {
            let v = bot_volunteer(
                &st,
                handle,
                Some("private-test"),
                "inventor-2027,solidworks-2026",
            );
            fake_upload(&st.conn().unwrap(), v.id, "inventor-2027:P03a");
            fake_upload(&st.conn().unwrap(), v.id, "solidworks-2026:P01a");
        }
        let r = bot_call(&st, "/api/bot/scoreboard", Some("secret"), None).await;
        assert_eq!(r.status(), StatusCode::OK);
        assert_eq!(r.headers()[header::CACHE_CONTROL], "no-store");
        assert!(!r.headers().contains_key(header::SET_COOKIE));
        assert!(!r
            .headers()
            .contains_key(header::ACCESS_CONTROL_ALLOW_ORIGIN));
        let bytes = axum::body::to_bytes(r.into_body(), 65536).await.unwrap();
        let json: serde_json::Value = serde_json::from_slice(&bytes).unwrap();
        let c = st.conn().unwrap();
        let b = &st.content().booklet;
        let inventor = App::from_key("inventor-2027").unwrap();
        let steps = steps::steps_for(b, &[inventor]);
        let mut series = serde_json::Map::new();
        for group in ['P', 'S', 'A', 'X', 'E', 'D'] {
            series.insert(
                group.to_string(),
                serde_json::json!({
                    "received": match group { 'P' => 2, 'S' => 1, _ => 0 },
                    "checked": usize::from(group == 'S'),
                    "total": steps.iter().filter(|s| s.recipe.starts_with(group)).count(),
                }),
            );
        }
        assert_eq!(json["schema"], 1);
        assert_eq!(json["booklet"], b.version);
        assert_eq!(json.as_object().unwrap().len(), 4);
        let programs = json["programs"].as_array().unwrap();
        assert_eq!(programs.len(), Kind::ALL.len());
        for (p, kind) in programs.iter().zip(Kind::ALL) {
            assert_eq!(p.as_object().unwrap().len(), 2);
            assert_eq!(p["program"], kind.label());
        }
        assert_eq!(
            programs[0]["versions"][0],
            serde_json::json!({
                "key": "inventor-2027", "label": "Inventor 2027",
                "received": 3, "checked": 1, "total": steps.len(), "series": series,
            })
        );
        assert_eq!(programs[0]["versions"].as_array().unwrap().len(), 2);
        assert_eq!(programs[0]["versions"][1]["key"], "inventor-2026");
        assert_eq!(programs[1]["versions"][0]["series"]["F"]["received"], 1);
        for p in &programs[2..] {
            assert_eq!(p["versions"], serde_json::json!([]));
        }
        let wanted = json["wanted"].as_array().unwrap();
        assert_eq!(wanted.len(), 12);
        assert_eq!(
            wanted[0],
            serde_json::json!({"label": "Inventor 2027", "why": "core files missing"})
        );
        assert_eq!(
            wanted[1],
            serde_json::json!({"label": "Inventor 2026", "why": "core files missing"})
        );
        assert_eq!(
            wanted[2],
            serde_json::json!({"label": "Inventor 2024", "why": "no files yet"})
        );
        let inventor = wanted
            .iter()
            .filter(|w| w["label"].as_str().unwrap().starts_with("Inventor"))
            .count();
        assert_eq!(inventor, 3);
        assert!(wanted
            .contains(&serde_json::json!({"label": "SolidWorks 2026", "why": "no files yet"})));
        let text = std::str::from_utf8(&bytes).unwrap();
        for forbidden in [
            "private-",
            "demo",
            "newbie-preview",
            "ray-test",
            "discord",
            "handle",
            "name",
            "note",
            "P01a",
            "volunteer",
        ] {
            assert!(
                !text.contains(forbidden),
                "unexpected private data: {forbidden}"
            );
        }
        // The HTML still includes selected, empty sets; the API lists only flows with uploads.
        let html = coverage_html(&c, b, &[]);
        assert!(html.contains("<b>2027</b><span>3 helpers</span>"));
        assert!(html.contains("<b>2025</b><span>1 helper</span>"));
    }

    #[test]
    fn scoreboard_core_requirements_follow_the_flow() {
        let st = bot_state(Some("secret"));
        let v = bot_volunteer(&st, "private-core", None, "");
        let c = st.conn().unwrap();
        let b = &st.content().booklet;
        for id in [
            "P01a", "P02a", "P03a", "P04a", "P05a", "S01a", "S02a", "A01a", "A02a",
        ] {
            fake_upload(&c, v.id, &format!("inventor-2027:{id}"));
        }
        fake_upload(&c, v.id, "fusion:F01a");
        let data = coverage_data(&c, b).unwrap();
        assert!(!data
            .scoreboard
            .wanted
            .iter()
            .any(|w| w.label == "Inventor 2027"));
        // Fusion's flow holds the common P, S and A files, but its core requirement is unchanged: a
        // Fusion with only an F file sent is never "core files missing".
        assert!(!data.scoreboard.wanted.iter().any(|w| w.label == "Fusion"));
        assert_eq!(data.scoreboard.programs[0].versions[0].counts.checked, 9);
        // Explicitly accepted files count; an unchecked receipt alone does not.
        c.execute(
            "UPDATE uploads SET verdict = 'mismatch', kept = 1 WHERE step = 'inventor-2027:P01a'",
            [],
        )
        .unwrap();
        c.execute(
            "UPDATE uploads SET verdict = 'unchecked' WHERE step = 'inventor-2027:P02a'",
            [],
        )
        .unwrap();
        let data = coverage_data(&c, b).unwrap();
        assert_eq!(data.scoreboard.programs[0].versions[0].counts.checked, 8);
        assert_eq!(data.scoreboard.programs[0].versions[0].counts.received, 9);
    }

    #[tokio::test]
    async fn bot_routes_hide_disabled_and_unauthorized_requests() {
        assert!(Bot::configured(None, None).unwrap().is_none());
        assert!(Bot::configured(Some("".into()), None).unwrap().is_none());
        assert!(
            Bot::configured(Some("secret".into()), Some("http://example.invalid".into())).is_err()
        );
        for configured in [None, Some(""), Some("secret")] {
            let st = bot_state(configured);
            for auth in [None, Some("wrong"), Some("secret")] {
                if configured == Some("secret") && auth == Some("secret") {
                    continue;
                }
                for (path, body) in [
                    ("/api/bot/roster", None),
                    ("/api/bot/scoreboard", None),
                    ("/api/bot/roster/match", Some("malformed")),
                ] {
                    let r = bot_call(&st, path, auth, body).await;
                    assert_eq!(r.status(), StatusCode::NOT_FOUND);
                    let bytes = axum::body::to_bytes(r.into_body(), 4096).await.unwrap();
                    assert!(bytes.is_empty());
                }
            }
        }
    }

    #[tokio::test]
    async fn bot_matches_are_validated_and_never_overwritten() {
        let st = bot_state(Some("secret"));
        let v = bot_volunteer(&st, "helper", Some("HELPER_ACCOUNT"), "");
        for (body, code) in [
            (
                r#"{"discord_username":"HELPER_ACCOUNT","discord_user_id":"123456789012345678"}"#,
                204,
            ),
            (
                r#"{"discord_username":"helper_account","discord_user_id":"123456789012345678"}"#,
                204,
            ),
            (
                r#"{"discord_username":"helper_account","discord_user_id":"223456789012345678"}"#,
                409,
            ),
            (
                r#"{"discord_username":"missing","discord_user_id":"123456789012345678"}"#,
                404,
            ),
            (
                r#"{"discord_username":"helper_account","discord_user_id":"1234567890123456"}"#,
                400,
            ),
            (
                r#"{"discord_username":"helper_account","discord_user_id":"123456789012345678901"}"#,
                400,
            ),
            (
                r#"{"discord_username":"helper_account","discord_user_id":"12345678901234567x"}"#,
                400,
            ),
            (
                r#"{"discord_username":"helper_account","discord_user_id":123456789012345678}"#,
                400,
            ),
            (r#"{"discord_username":"helper_account"}"#, 400),
            ("{", 400),
        ] {
            assert_eq!(
                bot_call(&st, "/api/bot/roster/match", Some("secret"), Some(body))
                    .await
                    .status()
                    .as_u16(),
                code,
                "{body}"
            );
        }
        let large = " ".repeat(1025);
        assert_eq!(
            bot_call(&st, "/api/bot/roster/match", Some("secret"), Some(&large))
                .await
                .status(),
            StatusCode::BAD_REQUEST
        );
        let c = st.conn().unwrap();
        db::set_discord(&c, v.id, Some(" HELPER_ACCOUNT ")).unwrap();
        assert_eq!(
            db::volunteer_by_handle(&c, "helper")
                .unwrap()
                .unwrap()
                .discord_user_id
                .as_deref(),
            Some("123456789012345678")
        );
        db::set_discord(&c, v.id, Some("replacement")).unwrap();
        assert!(db::volunteer_by_handle(&c, "helper")
            .unwrap()
            .unwrap()
            .discord_user_id
            .is_none());
        db::set_discord(&c, v.id, None).unwrap();
        let cleared = db::volunteer_by_handle(&c, "helper").unwrap().unwrap();
        assert!(cleared.discord_username.is_none() && cleared.discord_user_id.is_none());
    }

    #[tokio::test]
    async fn bot_started_ping_fires_once_for_each_source() {
        let listener = tokio::net::TcpListener::bind("127.0.0.1:0").await.unwrap();
        let addr = listener.local_addr().unwrap();
        let (tx, mut rx) = tokio::sync::mpsc::unbounded_channel();
        let receiver = Router::new().route(
            "/",
            post(
                move |headers: axum::http::HeaderMap, Json(body): Json<serde_json::Value>| {
                    let tx = tx.clone();
                    async move {
                        tx.send((headers, body)).unwrap();
                        StatusCode::NO_CONTENT
                    }
                },
            ),
        );
        let server = tokio::spawn(async move { axum::serve(listener, receiver).await.unwrap() });
        let mut st = bot_state(Some("secret"));
        // Only the fake receiver uses HTTP; environment configuration requires HTTPS.
        Arc::get_mut(&mut st)
            .unwrap()
            .bot
            .as_mut()
            .unwrap()
            .ping_url = Some(format!("http://{addr}/").parse().unwrap());
        let v = bot_volunteer(&st, "helper", Some("helper_account"), "");
        let unnamed = bot_volunteer(&st, "unnamed", None, "");
        save_apps(&st, v.id, "", "{}").unwrap();
        save_apps(&st, unnamed.id, "fusion", "{}").unwrap();
        assert!(rx.try_recv().is_err());
        use tower::ServiceExt;
        for _ in 0..2 {
            let req = axum::http::Request::post(format!("/v/{}/apps", v.token))
                .header(header::CONTENT_TYPE, "application/x-www-form-urlencoded")
                .body(axum::body::Body::from("inventor-2025=yes"))
                .unwrap();
            let r = router(st.clone()).oneshot(req).await.unwrap();
            assert_eq!(r.status(), StatusCode::SEE_OTHER);
        }
        let (headers, body) = tokio::time::timeout(std::time::Duration::from_secs(2), rx.recv())
            .await
            .unwrap()
            .unwrap();
        assert_eq!(headers[header::AUTHORIZATION], "Bearer secret");
        assert_eq!(
            body,
            serde_json::json!({"event":"started", "discord_username":"helper_account"})
        );
        save_apps(&st, v.id, "", "{}").unwrap();
        save_apps(&st, v.id, "fusion", "{}").unwrap();
        for source in ["uploaded", "outside"] {
            let v = bot_volunteer(&st, source, Some(source), "");
            {
                let c = st.conn().unwrap();
                if source == "uploaded" {
                    fake_upload(&c, v.id, "fusion:P01a");
                } else {
                    crate::contributed_command(&c, &[source.into(), "on".into()]).unwrap();
                }
                let bot = st.bot.as_ref().unwrap();
                assert!(bot.ping_started(&c, v.id).unwrap().is_some());
                assert!(bot.ping_started(&c, v.id).unwrap().is_none());
            }
            let (headers, body) =
                tokio::time::timeout(std::time::Duration::from_secs(2), rx.recv())
                    .await
                    .unwrap()
                    .unwrap();
            assert_eq!(headers[header::AUTHORIZATION], "Bearer secret");
            assert_eq!(
                body,
                serde_json::json!({"event":"started", "discord_username":source})
            );
        }
        assert!(
            tokio::time::timeout(std::time::Duration::from_millis(150), rx.recv())
                .await
                .is_err()
        );
        server.abort();
    }

    #[test]
    fn contributed_command_validates_and_updates_the_started_rule() {
        let st = bot_state(None);
        let v = bot_volunteer(&st, "helper", Some("helper_account"), "");
        let c = st.conn().unwrap();
        let command = |args: &[&str]| {
            crate::contributed_command(&c, &args.iter().map(|s| s.to_string()).collect::<Vec<_>>())
        };
        assert!(!v.contributed && !v.started());
        assert_eq!(command(&["helper", "on"]).unwrap(), v.id);
        assert!(db::volunteer_by_id(&c, v.id).unwrap().unwrap().started());
        command(&["helper", "off"]).unwrap();
        assert!(!db::volunteer_by_id(&c, v.id).unwrap().unwrap().started());
        for args in [
            vec![],
            vec!["helper"],
            vec!["helper", "yes"],
            vec!["missing", "on"],
            vec!["helper", "on", "extra"],
        ] {
            assert!(command(&args).is_err());
        }
        assert!(!db::volunteer_by_id(&c, v.id).unwrap().unwrap().contributed);
        fake_upload(&c, v.id, "fusion:P01a");
        assert!(
            db::volunteer_by_id(&c, v.id).unwrap().unwrap().started(),
            "upload alone"
        );
        command(&["helper", "off"]).unwrap();
        assert!(db::volunteer_by_id(&c, v.id).unwrap().unwrap().started());
    }

    #[test]
    fn started_ping_claims_once_for_each_source_and_survives_resets() {
        let st = bot_state(None);
        for source in ["apps", "upload", "contributed"] {
            let v = bot_volunteer(&st, source, Some(source), "");
            let c = st.conn().unwrap();
            assert_eq!(db::claim_started_ping(&c, v.id).unwrap(), None);
            match source {
                "apps" => db::set_apps(&c, v.id, "fusion").unwrap(),
                "upload" => fake_upload(&c, v.id, "fusion:P01a"),
                _ => db::set_contributed(&c, v.id, true).unwrap(),
            }
            assert_eq!(
                db::claim_started_ping(&c, v.id).unwrap().as_deref(),
                Some(source)
            );
            assert!(
                db::volunteer_by_id(&c, v.id)
                    .unwrap()
                    .unwrap()
                    .started_ping_sent
            );
            assert_eq!(db::claim_started_ping(&c, v.id).unwrap(), None);
            db::set_apps(&c, v.id, "").unwrap();
            db::set_contributed(&c, v.id, false).unwrap();
            c.execute("DELETE FROM uploads WHERE volunteer_id=?1", [v.id])
                .unwrap();
            assert!(!db::volunteer_by_id(&c, v.id).unwrap().unwrap().started());
            db::set_contributed(&c, v.id, true).unwrap();
            db::set_discord(&c, v.id, None).unwrap();
            db::set_discord(&c, v.id, Some("replacement")).unwrap();
            assert_eq!(db::claim_started_ping(&c, v.id).unwrap(), None);
        }
        let unnamed = bot_volunteer(&st, "unnamed", None, "fusion");
        assert_eq!(
            db::claim_started_ping(&st.conn().unwrap(), unnamed.id).unwrap(),
            None
        );
        assert!(
            !db::volunteer_by_id(&st.conn().unwrap(), unnamed.id)
                .unwrap()
                .unwrap()
                .started_ping_sent
        );
    }

    #[test]
    fn an_import_takes_the_newest_redo_of_each_file() {
        let names: Vec<String> = [
            "s03a.ipt",
            "s03a-v2.ipt",
            "s03b-v3.ipt",
            "s03b-v2.ipt",
            "s01a.ipt",
            "a-vb.ipt",
        ]
        .iter()
        .map(|s| s.to_string())
        .collect();
        let m = import_names(names.iter());
        assert_eq!(m["s03a.ipt"], "s03a-v2.ipt");
        assert_eq!(m["s03b.ipt"], "s03b-v3.ipt");
        assert_eq!(m["s01a.ipt"], "s01a.ipt");
        assert_eq!(m["a-vb.ipt"], "a-vb.ipt", "only digits make a version");
    }

    #[test]
    fn catia_and_nx_extensions_and_imports_match_without_case() {
        for (name, ext) in [
            ("P01a.CATPart", "catpart"),
            ("p01a.cAtPaRt", "catpart"),
            ("A02a.CATProduct", "catproduct"),
            ("a02a.catPRODUCT", "catproduct"),
        ] {
            assert_eq!(ext_of(name), ext);
            let id = if ext == "catpart" { "P01a" } else { "A02a" };
            let s = Step::parse(&format!("catia-r2024:{id}")).unwrap();
            assert!(s.extensions().contains(&ext_of(name).as_str()));
            assert!(same_name(name, &s.file_name(1)));
        }
        for id in ["P01a", "S01a", "A02a"] {
            let step = Step::parse(&format!("nx-2412:{id}")).unwrap();
            let name = step.file_name(1);
            assert_eq!(ext_of(&name), "prt");
            assert!(same_name(&name.to_ascii_lowercase(), &name));
        }
        assert!(!same_name("P01a.CATPart", "P01a-v2.CATPart"));
        let names: Vec<String> = [
            "P01a.CATPart",
            "p01a-V2.catpart",
            "A02a.CATProduct",
            "A02a-v3.cAtPrOdUcT",
            "A02a.prt",
            "A02a-v2.PRT",
        ]
        .into_iter()
        .map(str::to_string)
        .collect();
        let m = import_names(names.iter());
        assert_eq!(m["p01a.catpart"], "p01a-V2.catpart");
        assert_eq!(m["a02a.catproduct"], "A02a-v3.cAtPrOdUcT");
        assert_eq!(m["a02a.prt"], "A02a-v2.PRT");
    }

    #[test]
    fn catia_steps_use_the_tool_table_and_save_wording() {
        let content = load_content(
            std::path::Path::new("../recipes.html"),
            std::path::Path::new("../expect.json"),
        )
        .unwrap();
        let c = db::open(std::path::Path::new(":memory:")).unwrap();
        db::create_volunteer(&c, "ca", &"5".repeat(64)).unwrap();
        let mut v = db::volunteer_by_handle(&c, "ca").unwrap().unwrap();
        db::set_apps(&c, v.id, "catia-r2024").unwrap();
        v.apps = "catia-r2024".into();
        let p = progress(&c, &content, &v).unwrap();
        for id in ["P01a", "P01b", "A02a"] {
            let s = Step::parse(&format!("catia-r2024:{id}")).unwrap();
            let (_, items) = step_items(&p, &s, "fixtures");
            let text = items.join(" ");
            assert!(
                text.contains("Save or export it as") && text.contains(&s.file_name(1)),
                "{text}"
            );
            if id == "P01a" {
                assert!(text.contains("Part Design → Pad"));
            }
        }
        let html = apps_page(&v, "");
        assert!(html.contains("catia-r2024") && html.contains("V5-6R2024"));
        assert!(html.contains("3DEXPERIENCE R2024x, saved as V5-6R2024"));
        let e = Expect {
            volume: Some(6000.0),
            ..Default::default()
        };
        assert!(expect_line(Some(&e), Kind::Catia)
            .unwrap()
            .contains("Measure Inertia (Measure toolbar)"));
    }

    #[test]
    fn onshape_is_on_the_picker_and_requests_own_problem_designs() {
        let st = bot_state(Some("secret"));
        let v = bot_volunteer(&st, "onshape-helper", None, "onshape");
        let content = st.content();
        let c = st.conn().unwrap();
        let p = progress(&c, &content, &v).unwrap();
        let app = App::from_key("onshape").unwrap();
        assert!(p.next_after(app, None).is_none());
        assert!(p.next_after(app, Some("onshape:O01a")).is_none());
        assert!(p.app_wanted(app).is_empty());
        assert!(p.app_steps(app).len() > 9); // Historical recipe identities remain valid.
        let step = Step::parse("onshape:O09a").unwrap();
        let (goal, items) = step_items(&p, &step, "fixtures");
        assert!(goal.contains("previous submissions still count"));
        assert!(items.is_empty());
        let text = onshape_own_designs(&v);
        for expected in ["Our builder", ".onshape-bundle", "CAD Lifeboat", "cad.onshape.com/documents/.../w/.../e/...", "keys stay on your computer", &vurl(&v, "/files")] {
            assert!(text.contains(expected), "{expected}");
        }
        let html = apps_page(&v, "");
        assert!(html.contains(r#"name="onshape" value="yes" checked"#));
        assert!(html.contains("Onshape plan") && !html.contains("name=\"onshape-"));
        let e = Expect {
            volume: Some(14098.21),
            ..Default::default()
        };
        assert!(expect_line(Some(&e), Kind::Onshape)
            .unwrap()
            .contains("Mass properties"));
        assert_eq!(baseline_for(&c, Kind::Onshape)[0], "O01a");
        assert!(content.expect.contains_key("O09a"));
        fake_upload(&c, v.id, "onshape:O09a");
        let p = progress(&c, &content, &v).unwrap();
        assert_eq!(p.app_done(app), 1);
        assert_eq!(p.done_count(), 1);
        assert!(p.next_after(app, None).is_none());
        assert!(priority_panel(&p, &v).find("/step/onshape:").is_none());
    }

    #[tokio::test]
    async fn old_onshape_step_explains_the_change_without_recipe_controls() {
        let st = bot_state(Some("secret"));
        let v = bot_volunteer(&st, "onshape-old-link", None, "onshape");
        let response = vol_step(State(st), Path((v.token.clone(), "onshape:O09a".into()))).await.unwrap();
        let html = owner_text(response).await;
        assert!(html.contains("Our builder makes all the Onshape fixtures"));
        assert!(html.contains(&vurl(&v, "/files")));
        assert!(!html.contains("Skip for now"));
        assert!(!html.contains("Symmetric"));
    }

    #[test]
    fn nx_steps_use_the_tool_table_and_release_fields() {
        let st = bot_state(Some("secret"));
        let v = bot_volunteer(&st, "nx-helper", None, "nx-2412,nx-12");
        let content = st.content();
        let c = st.conn().unwrap();
        db::set_setting(&c, &format!("focus_{}", v.id), "P14,A08,A09,S08").unwrap();
        let p = progress(&c, &content, &v).unwrap();
        let app = App::from_key("nx-2412").unwrap();
        assert_eq!(p.next_after(app, None).unwrap().key(), "nx-2412:P14a");
        assert!(priority_panel(&p, &v).contains("For you"));
        for (id, tool) in [
            ("P01a", "Extrude"),
            ("P11a", "Through Curves"),
            ("P14a", "Sweep Along Guide"),
            ("S01a", "Tab"),
            ("A02a", "Assembly Constraints"),
            ("A08a", "Arrangements"),
        ] {
            let step = Step::parse(&format!("nx-2412:{id}")).unwrap();
            let (_, items) = step_items(&p, &step, "fixtures");
            let text = items.join(" ");
            assert!(
                text.contains(tool) && text.contains(&step.file_name(1)),
                "{text}"
            );
        }
        let html = apps_page(&v, "");
        assert!(html.contains("nx-2412") && html.contains("NX 2412"));
        assert!(html.contains("placeholder=\"e.g. NX 2412\""));
        assert!(html.find("name=\"nx-2506\"").unwrap() < html.find("name=\"nx-2412\"").unwrap());
        let e = Expect {
            volume: Some(6000.0),
            ..Default::default()
        };
        assert!(expect_line(Some(&e), Kind::Nx)
            .unwrap()
            .contains("Analysis, Measure Bodies"));
        for key in ["nx-2412:P01a", "nx-12:A01a"] {
            fake_upload(&c, v.id, key);
        }
        let data = coverage_data(&c, &content.booklet).unwrap();
        let nx = data
            .scoreboard
            .programs
            .iter()
            .find(|p| p.program == "NX")
            .unwrap();
        assert_eq!(nx.versions.len(), 2);
        assert!(nx
            .versions
            .iter()
            .any(|v| v.label == "NX 2412" && v.counts.checked == 1));
        assert!(nx
            .versions
            .iter()
            .any(|v| v.label == "NX 12" && v.counts.checked == 1));
    }

    #[tokio::test]
    async fn nx_import_requires_a_flow_when_creo_shares_prt_and_keeps_nx_identity() {
        let mut st = bot_state(None);
        let dir = std::env::temp_dir().join(format!("fx-nx-{:032x}", rand::random::<u128>()));
        std::fs::create_dir(&dir).unwrap();
        Arc::get_mut(&mut st).unwrap().data_dir = dir.join("data");
        let v = bot_volunteer(&st, "nx-import", None, "creo-13,nx-2412");
        // No invented NX signature: recipe files are taken as sent for manual review.
        std::fs::write(dir.join("P01a.prt"), b"NX part as sent").unwrap();
        std::fs::write(dir.join("A01a.prt"), b"NX assembly as sent").unwrap();
        let version = st.content().booklet.version.clone();
        let err = import_folder(&st, &v, &dir, &version, None, None)
            .await
            .unwrap_err();
        assert!(err.contains("--flow"));
        assert!(db::uploads_for(&st.conn().unwrap(), v.id)
            .unwrap()
            .is_empty());
        import_folder(&st, &v, &dir, &version, None, Some("nx-2412"))
            .await
            .unwrap();
        let uploads = db::uploads_for(&st.conn().unwrap(), v.id).unwrap();
        assert_eq!(uploads.len(), 2);
        for u in uploads {
            assert!(u.step.starts_with("nx-2412:"));
            assert_eq!(u.verdict, "unchecked");
            assert!(u.outcome.contains("We check NX files by hand"));
            assert!(!u.outcome.contains("Creo"));
        }
        assert!(!st.data_dir.join("work").exists());
        std::fs::remove_dir_all(dir).unwrap();
    }

    const BUILDER_LOG: &str = "2026-11-21 10:07:16 builder=2026.11.21.2 recipe=setup step=Fixture Builder 2026.11.21.2 Erl=0 Err.Number=0 Err.Description=SolidWorks revision 34.4.0\n2026-11-21 10:07:23 builder=2026.11.21.2 recipe=P02a step=P02a: CreateCornerRectangle Erl=196 Err.Number=5 Err.Description=Rectangle creation failed\n";

    fn builder_results(rows: &[(&str, &str)]) -> String {
        serde_json::Value::Array(
            rows.iter()
                .map(|(id, status)| {
                    serde_json::json!({
                        "id": id, "status": status,
                        "error": if *status == "failed" { format!("{id}: Rectangle creation failed") } else { String::new() },
                        "files": if *status == "ok" { vec![format!("{id}.sldprt"), format!("{id}.step")] } else { vec![] },
                        "app": "SolidWorks", "version": "2026", "build": "4-0",
                        "mitigations": {"addtodb-always": {"count": 1}}, "seconds": 1.5,
                    })
                })
                .collect(),
        )
        .to_string()
    }

    async fn builder_post(
        st: &Arc<AppState>,
        token: Option<&str>,
        files: &[(&str, &str, &str)],
        fields: &[(&str, &str)],
    ) -> Response {
        pair_call(
            st,
            "POST",
            "/api/bot/builder-output",
            token,
            "multipart/form-data; boundary=pairs-boundary",
            axum::body::Body::from(pair_body(files, fields)),
        )
        .await
    }

    fn zip_of(entries: &[(&str, &[u8])]) -> Vec<u8> {
        use std::io::Write;
        let mut w = zip::ZipWriter::new(std::io::Cursor::new(Vec::new()));
        let opts = zip::write::SimpleFileOptions::default()
            .compression_method(zip::CompressionMethod::Stored);
        for (name, bytes) in entries {
            w.start_file(*name, opts).unwrap();
            w.write_all(bytes).unwrap();
        }
        w.finish().unwrap().into_inner()
    }

    async fn portal_builder_post(
        st: &Arc<AppState>,
        token: &str,
        zip: Option<&[u8]>,
        fields: &[(&str, &str)],
    ) -> Response {
        let mut body = Vec::new();
        for (k, v) in fields {
            body.extend_from_slice(
                format!("--pb\r\nContent-Disposition: form-data; name=\"{k}\"\r\n\r\n{v}\r\n")
                    .as_bytes(),
            );
        }
        if let Some(z) = zip {
            body.extend_from_slice(
                b"--pb\r\nContent-Disposition: form-data; name=\"bundle\"; filename=\"run.zip\"\r\nContent-Type: application/zip\r\n\r\n",
            );
            body.extend_from_slice(z);
            body.extend_from_slice(b"\r\n");
        }
        body.extend_from_slice(b"--pb--\r\n");
        pair_call(
            st,
            "POST",
            &format!("/v/{token}/builder"),
            None,
            "multipart/form-data; boundary=pb",
            axum::body::Body::from(body),
        )
        .await
    }

    fn portal_results() -> String {
        let mut rows: Vec<serde_json::Value> = serde_json::from_str(&builder_results(&[
            ("P01a", "ok"),
            ("P02a", "failed"),
            ("P03a", "not_scripted"),
            ("P04a", "skipped_built"),
            ("P05a", "skipped_built"),
        ]))
        .unwrap();
        rows[0]["probes"] = serde_json::json!([{"name": "mass", "ok": true, "error": ""}, "junk"]);
        rows[0]["probe_kept"] = serde_json::json!("mass");
        rows[0]["something_new"] = serde_json::json!({"x": 1});
        rows[3]["built_in"] = serde_json::json!("SolidWorks-2026-4-0");
        serde_json::Value::Array(rows).to_string()
    }

    #[tokio::test]
    async fn portal_builder_upload_records_a_run_and_is_idempotent() {
        let st = pair_state();
        let v = bot_volunteer(&st, "launcher-helper", None, "solidworks-2026");
        let token = v.token.clone();
        let results = portal_results();
        let zip = zip_of(&[
            ("results.json", results.as_bytes()),
            ("FixtureBuilder.log", BUILDER_LOG.as_bytes()),
            ("SolidWorks-2026-4-0/P01a.SLDPRT", b"sw part a"),
            ("SolidWorks-2026-4-0\\P01a.step", b"ISO-10303-21; a"),
            ("notes.txt", b"not a recipe file"),
        ]);
        let r = portal_builder_post(&st, &token, Some(&zip), &[]).await;
        assert_eq!(r.status(), StatusCode::CREATED);
        let j = pair_json(r).await;
        assert_eq!(j["counts"]["built"], 1);
        assert_eq!(j["counts"]["failed"], 1);
        assert_eq!(j["counts"]["not_scripted"], 1);
        assert_eq!(j["counts"]["skipped_built"], 2);
        assert_eq!(j["builder"], "2026.11.21.2");
        assert_eq!(j["app_version"], "2026 build 4-0");
        assert_eq!(j["consent"], "private");
        assert_eq!(j["already_recorded"], false);
        assert_eq!(j["uploads"].as_array().unwrap().len(), 1);
        assert_eq!(j["uploads"][0]["recipe"], "P01a");
        assert_eq!(j["left_out"], serde_json::json!(["notes.txt"]));
        let c = st.conn().unwrap();
        let (via, skipped): (String, i64) = c
            .query_row("SELECT via,skipped_built FROM builder_batches", [], |r| {
                Ok((r.get(0)?, r.get(1)?))
            })
            .unwrap();
        assert_eq!((via.as_str(), skipped), ("portal", 2));
        let built_in: Option<String> = c
            .query_row(
                "SELECT built_in FROM builder_results WHERE recipe='P04a'",
                [],
                |r| r.get(0),
            )
            .unwrap();
        assert_eq!(built_in.as_deref(), Some("SolidWorks-2026-4-0"));
        let (probes, kept): (String, String) = c
            .query_row(
                "SELECT probes,probe_kept FROM builder_results WHERE recipe='P01a'",
                [],
                |r| Ok((r.get(0)?, r.get(1)?)),
            )
            .unwrap();
        assert_eq!(kept, "mass");
        assert_eq!(
            serde_json::from_str::<serde_json::Value>(&probes).unwrap(),
            serde_json::json!([{"name": "mass", "ok": true, "error": ""}])
        );
        let uploads = db::uploads_for(&c, v.id).unwrap();
        assert_eq!(uploads.len(), 1);
        assert_eq!(uploads[0].consent, "private");
        drop(c);
        // The same results.json again: the existing batch, 200, nothing new.
        let r = portal_builder_post(&st, &token, Some(&zip), &[]).await;
        assert_eq!(r.status(), StatusCode::OK);
        let again = pair_json(r).await;
        assert_eq!(again["batch_id"], j["batch_id"]);
        assert_eq!(again["already_recorded"], true);
        assert_eq!(again["counts"], j["counts"]);
        assert_eq!(count(&st, "SELECT COUNT(*) FROM builder_batches"), 1);
        assert_eq!(count(&st, "SELECT COUNT(*) FROM uploads"), 1);
    }

    fn drawing_row(id: &str, status: &str) -> serde_json::Value {
        serde_json::json!({
            "id": id, "kind": "drawing", "status": status, "error": "",
            "files": [format!("{id}-drawing.slddrw")],
            "app": "SolidWorks", "version": "2026", "build": "4-0", "seconds": 0.5,
        })
    }

    #[test]
    fn drawing_companion_names_are_recognised_only_as_drawings() {
        use builder::drawing_file_id;
        for ext in ["slddrw", "idw", "dwg", "dft", "f2d", "pdf", "dxf", "SLDDRW"] {
            assert_eq!(
                drawing_file_id(&format!("P03a-drawing.{ext}")).as_deref(),
                Some("P03a"),
                "{ext}"
            );
        }
        assert_eq!(drawing_file_id("p03a-drawing.pdf").as_deref(), Some("P03a"));
        for name in [
            "P03a.sldprt",
            "P03a.pdf",
            "P03a-v2.slddrw",
            "P03a-drawing.sldprt",
            "P03-drawing.pdf",
            "P03a-drawing",
            "xP03a-drawing.pdf",
        ] {
            assert_eq!(drawing_file_id(name), None, "{name}");
        }
    }

    /// A drawing companion (file and results row) is kept beside the part but never counts as the part's
    /// model result, never becomes its upload, and does not collide with the model row of the same id.
    #[tokio::test]
    async fn portal_builder_drawing_companion_never_counts_as_the_models_result() {
        let st = pair_state();
        let v = bot_volunteer(&st, "drawing-helper", None, "solidworks-2026");
        let mut rows: Vec<serde_json::Value> =
            serde_json::from_str(&builder_results(&[("P01a", "ok"), ("P02a", "failed")])).unwrap();
        rows.push(drawing_row("P01a", "ok"));
        rows.push(drawing_row("P02a", "ok"));
        let results = serde_json::Value::Array(rows).to_string();
        let zip = zip_of(&[
            ("results.json", results.as_bytes()),
            ("P01a.SLDPRT", b"sw part a"),
            ("P01a.step", b"ISO-10303-21; a"),
            ("P01a-drawing.SLDDRW", b"drawing a"),
            ("P01a-drawing.pdf", b"%PDF-1.7 a"),
            ("P02a-drawing.slddrw", b"drawing of a part that failed"),
        ]);
        let r = portal_builder_post(&st, &v.token, Some(&zip), &[("consent", "cc0")]).await;
        assert_eq!(r.status(), StatusCode::CREATED);
        let j = pair_json(r).await;
        assert_eq!(j["counts"]["built"], 1);
        assert_eq!(j["counts"]["failed"], 1);
        assert_eq!(j["counts"]["drawings"], 2);
        assert_eq!(j["left_out"], serde_json::json!([]));
        // Only the model file became an upload; P02a's model failed, so its ok drawing doesn't make it built.
        assert_eq!(j["uploads"].as_array().unwrap().len(), 1);
        assert_eq!(j["uploads"][0]["recipe"], "P01a");
        let c = st.conn().unwrap();
        let kinds: Vec<(String, String, String, Option<i64>)> = c
            .prepare(
                "SELECT recipe,kind,status,upload_id FROM builder_results ORDER BY recipe,kind",
            )
            .unwrap()
            .query_map([], |r| Ok((r.get(0)?, r.get(1)?, r.get(2)?, r.get(3)?)))
            .unwrap()
            .collect::<Result<_, _>>()
            .unwrap();
        assert_eq!(kinds.len(), 4);
        assert!(kinds
            .iter()
            .filter(|k| k.1 == "drawing")
            .all(|k| k.3.is_none()));
        assert_eq!(
            kinds
                .iter()
                .filter(|k| k.1 == "model" && k.3.is_some())
                .count(),
            1
        );
        let dir: String = c
            .query_row("SELECT dir FROM builder_batches", [], |r| r.get(0))
            .unwrap();
        drop(c);
        assert_eq!(count(&st, "SELECT COUNT(*) FROM uploads"), 1);
        for name in [
            "P01a-drawing.SLDDRW",
            "P01a-drawing.pdf",
            "P02a-drawing.slddrw",
        ] {
            assert!(
                st.data_dir.join(&dir).join(name).exists(),
                "{name} is kept with the batch"
            );
        }
    }

    /// A zip of drawings only (FixtureDrawings-<Program>-<ver>.zip) is accepted like a builder zip, with
    /// the run's consent, its rows keeping their kind, and sent again it is the same batch.
    #[tokio::test]
    async fn portal_builder_takes_a_drawings_only_zip_and_keeps_kind() {
        let st = pair_state();
        let v = bot_volunteer(&st, "drawings-only", None, "solidworks-2026");
        let results = serde_json::Value::Array(vec![
            drawing_row("P03a", "ok"),
            drawing_row("P04a", "failed"),
        ])
        .to_string();
        let zip = zip_of(&[
            ("results.json", results.as_bytes()),
            ("P03a-drawing.slddrw", b"drawing"),
            ("notes.txt", b"left out"),
        ]);
        let r = portal_builder_post(&st, &v.token, Some(&zip), &[("consent", "cc0")]).await;
        assert_eq!(r.status(), StatusCode::CREATED);
        let j = pair_json(r).await;
        assert_eq!(j["consent"], "cc0");
        assert_eq!(j["counts"]["built"], 0);
        assert_eq!(j["counts"]["failed"], 0);
        assert_eq!(j["counts"]["drawings"], 1);
        assert_eq!(j["uploads"], serde_json::json!([]));
        assert_eq!(j["left_out"], serde_json::json!(["notes.txt"]));
        assert_eq!(count(&st, "SELECT COUNT(*) FROM uploads"), 0);
        assert_eq!(
            count(
                &st,
                "SELECT COUNT(*) FROM builder_results WHERE kind='drawing'"
            ),
            2
        );
        assert_eq!(
            count(
                &st,
                "SELECT COUNT(*) FROM builder_results WHERE kind='model'"
            ),
            0
        );
        let r = portal_builder_post(&st, &v.token, Some(&zip), &[]).await;
        assert_eq!(r.status(), StatusCode::OK);
        assert_eq!(pair_json(r).await["batch_id"], j["batch_id"]);
        assert_eq!(count(&st, "SELECT COUNT(*) FROM builder_batches"), 1);
        // The bot route keeps kind too, and an unknown kind or a repeated (id, kind) is refused.
        let bot = serde_json::Value::Array(vec![drawing_row("P03a", "ok")]).to_string();
        let files = [
            ("results", "results.json", bot.as_str()),
            ("file", "P03a-drawing.slddrw", "d2"),
        ];
        let r = builder_post(
            &st,
            Some("bot-secret"),
            &files,
            &[("discord_user_id", "123456789012345678")],
        )
        .await;
        assert_eq!(r.status(), StatusCode::CREATED);
        let j = pair_json(r).await;
        assert_eq!(
            (j["built"].as_u64(), j["drawings"].as_u64()),
            (Some(0), Some(1))
        );
        for rows in [
            serde_json::json!([{"id": "P03a", "kind": "sketch", "status": "ok", "app": "SolidWorks", "version": "2026"}]),
            serde_json::json!([drawing_row("P03a", "ok"), drawing_row("P03a", "ok")]),
        ] {
            let bad = rows.to_string();
            let r = builder_post(
                &st,
                Some("bot-secret"),
                &[("results", "results.json", bad.as_str())],
                &[("discord_user_id", "123456789012345678")],
            )
            .await;
            assert_eq!(r.status(), StatusCode::BAD_REQUEST);
        }
    }

    /// An Inventor run whose version carries an update ("2026.4") is Inventor 2026, and a refused run
    /// answers the bot in JSON with the reason (the bot shows it), never with the HTML error page.
    #[tokio::test]
    async fn bot_builder_takes_a_point_release_and_refuses_in_json() {
        let st = pair_state();
        let run = |version: &str| {
            let mut rows: Vec<serde_json::Value> =
                serde_json::from_str(&builder_results(&[("P01a", "not_scripted")])).unwrap();
            rows[0]["app"] = serde_json::json!("Inventor");
            rows[0]["version"] = serde_json::json!(version);
            serde_json::Value::Array(rows).to_string()
        };
        let point = run("2026.4");
        let r = builder_post(
            &st,
            Some("bot-secret"),
            &[("results", "results.json", point.as_str())],
            &[("discord_user_id", "123456789012345678")],
        )
        .await;
        assert_eq!(r.status(), StatusCode::CREATED);
        let unknown = run("1999");
        let r = builder_post(
            &st,
            Some("bot-secret"),
            &[("results", "results.json", unknown.as_str())],
            &[("discord_user_id", "123456789012345678")],
        )
        .await;
        assert_eq!(r.status(), StatusCode::BAD_REQUEST);
        let j = pair_json(r).await;
        let error = j["error"].as_str().unwrap_or_default();
        assert!(error.contains("no flow for (Inventor 1999)"), "{j}");
    }

    /// A re-send whose model files and results.json are unchanged but whose drawing file changed is a new
    /// batch, not "already recorded"; the same bytes again are the same batch.
    #[tokio::test]
    async fn portal_builder_resend_with_a_regenerated_drawing_is_a_new_batch() {
        let st = pair_state();
        let v = bot_volunteer(&st, "regen-helper", None, "solidworks-2026");
        let mut rows: Vec<serde_json::Value> =
            serde_json::from_str(&builder_results(&[("P01a", "ok")])).unwrap();
        rows.push(drawing_row("P01a", "ok"));
        let results = serde_json::Value::Array(rows).to_string();
        let zip_with = |drawing: &[u8]| {
            zip_of(&[
                ("results.json", results.as_bytes()),
                ("P01a.SLDPRT", b"sw part a"),
                ("P01a.step", b"ISO-10303-21; a"),
                ("P01a-drawing.slddrw", drawing),
            ])
        };
        let r = portal_builder_post(&st, &v.token, Some(&zip_with(b"drawing v1")), &[]).await;
        assert_eq!(r.status(), StatusCode::CREATED);
        let first = pair_json(r).await;
        let r = portal_builder_post(&st, &v.token, Some(&zip_with(b"drawing v1")), &[]).await;
        assert_eq!(r.status(), StatusCode::OK);
        assert_eq!(pair_json(r).await["batch_id"], first["batch_id"]);
        let r = portal_builder_post(&st, &v.token, Some(&zip_with(b"drawing v2")), &[]).await;
        assert_eq!(r.status(), StatusCode::CREATED);
        let second = pair_json(r).await;
        assert_ne!(second["batch_id"], first["batch_id"]);
        assert_eq!(second["counts"]["drawings"], 1);
        assert_eq!(count(&st, "SELECT COUNT(*) FROM builder_batches"), 2);
        assert_eq!(
            count(&st, "SELECT COUNT(*) FROM uploads"),
            1,
            "the model is not recorded twice"
        );
    }

    /// An ok drawing row with no file is stored and counted as failed; a drawing file no row lists is
    /// reported as unlisted; failed and not_scripted drawings stay apart; a file named by the id itself
    /// (D13a.slddrw) is the row's file.
    #[tokio::test]
    async fn portal_builder_checks_drawing_rows_against_the_files() {
        let st = pair_state();
        let v = bot_volunteer(&st, "xcheck-helper", None, "solidworks-2026");
        let mut rows = vec![
            drawing_row("P01a", "ok"),
            drawing_row("P02a", "ok"),
            drawing_row("P03a", "failed"),
            drawing_row("P04a", "not_scripted"),
            drawing_row("D13a", "ok"),
        ];
        rows[4]["files"] = serde_json::json!(["D13a.slddrw"]);
        let results = serde_json::Value::Array(rows).to_string();
        let zip = zip_of(&[
            ("results.json", results.as_bytes()),
            ("P01a-drawing.slddrw", b"drawing a"),
            ("D13a.slddrw", b"drawing d13a"),
            ("P09a-drawing.pdf", b"no row for this one"),
        ]);
        let r = portal_builder_post(&st, &v.token, Some(&zip), &[]).await;
        assert_eq!(r.status(), StatusCode::CREATED);
        let j = pair_json(r).await;
        assert_eq!(j["counts"]["drawings"], 2, "P01a and D13a have their files");
        assert_eq!(
            j["counts"]["drawings_failed"], 2,
            "P03a failed, P02a has no file"
        );
        assert_eq!(j["counts"]["drawings_not_scripted"], 1);
        assert_eq!(
            j["unlisted_drawings"],
            serde_json::json!(["p09a-drawing.pdf"])
        );
        let (status, error): (String, String) = st
            .conn()
            .unwrap()
            .query_row(
                "SELECT status,error FROM builder_results WHERE recipe='P02a' AND kind='drawing'",
                [],
                |r| Ok((r.get(0)?, r.get(1)?)),
            )
            .unwrap();
        assert_eq!(status, "failed");
        assert!(error.contains("no drawing file"), "{error}");
        // The bot route reports the same split.
        let bot = serde_json::Value::Array(vec![
            drawing_row("P05a", "ok"),
            drawing_row("P06a", "not_scripted"),
        ])
        .to_string();
        let r = builder_post(
            &st,
            Some("bot-secret"),
            &[("results", "results.json", bot.as_str())],
            &[("discord_user_id", "123456789012345678")],
        )
        .await;
        assert_eq!(r.status(), StatusCode::CREATED);
        let j = pair_json(r).await;
        assert_eq!(
            (
                j["drawings"].as_u64(),
                j["drawings_failed"].as_u64(),
                j["drawings_not_scripted"].as_u64()
            ),
            (Some(0), Some(1), Some(1))
        );
    }

    /// A Fusion Fixture Builder zip as the builder makes it: one folder named for the app version and
    /// build, `results.json` and `FixtureBuilder.log` inside it, designs named by recipe id.
    fn fusion_zip(builder_in_rows: bool, log: Option<&str>) -> Vec<u8> {
        let ids = ["M01a", "P01a", "P03a", "X01a", "E01a", "S10a"];
        let rows: Vec<serde_json::Value> = ids
            .iter()
            .map(|id| {
                let mut row = serde_json::json!({
                    "id": id, "status": "ok", "error": "", "app": "Fusion",
                    "version": "2706.1.17", "build": "17", "seconds": 1.5,
                    "files": [format!("{id}.f3d"), format!("{id}.step")],
                    "output_folder": "FixtureBuilder-Fusion-2026.11.22.7",
                });
                if builder_in_rows {
                    row["builder"] = serde_json::json!("2026.11.22.7");
                }
                row
            })
            .collect();
        let results = serde_json::Value::Array(rows).to_string();
        let dir = "Fusion-2706.1.17-17";
        let mut entries: Vec<(String, Vec<u8>)> =
            vec![(format!("{dir}/results.json"), results.into_bytes())];
        if let Some(l) = log {
            entries.push((format!("{dir}/FixtureBuilder.log"), l.as_bytes().to_vec()));
        }
        for id in ids {
            entries.push((
                format!("{dir}/{id}.f3d"),
                format!("fusion {id}").into_bytes(),
            ));
            entries.push((
                format!("{dir}/{id}.step"),
                format!("ISO-10303-21; {id}").into_bytes(),
            ));
        }
        let refs: Vec<(&str, &[u8])> = entries
            .iter()
            .map(|(n, b)| (n.as_str(), b.as_slice()))
            .collect();
        zip_of(&refs)
    }

    const FUSION_LOG: &str = "2026-11-22 21:40:02 builder=2026.11.22.7 recipe=setup step=Fixture Builder 2026.11.22.7 Fusion 2706.1.17 build 17 all recipes\n2026-11-22 21:40:09 builder=2026.11.22.7 recipe=M01a step=ok\n";

    #[tokio::test]
    async fn portal_fusion_builder_zip_reads_the_builder_version_and_explains_recipes_without_a_row(
    ) {
        let st = pair_state();
        // The builder's version comes from the rows, from the zipped log, or from both; "unknown"
        // is only for a zip that carries it nowhere.
        for (handle, rows, log, want) in [
            ("fusion-zip-rows", true, None, "2026.11.22.7"),
            ("fusion-zip-log", false, Some(FUSION_LOG), "2026.11.22.7"),
            ("fusion-zip-both", true, Some(FUSION_LOG), "2026.11.22.7"),
            ("fusion-zip-none", false, None, "unknown"),
        ] {
            let v = bot_volunteer(&st, handle, None, "fusion");
            let zip = fusion_zip(rows, log);
            let r = portal_builder_post(&st, &v.token, Some(&zip), &[]).await;
            assert_eq!(r.status(), StatusCode::CREATED, "{handle}");
            let j = pair_json(r).await;
            assert_eq!(j["builder"], want, "{handle}");
            assert_eq!(j["flow"], "fusion");
            assert_eq!(j["app_version"], "2706.1.17 build 17");
            assert_eq!(j["counts"]["built"], 6);
            // Fusion's flow holds the common P, X, E, S and A recipes with its F, D and M ones, so
            // five of the six built recipes are upload rows; S10a is marked Inventor only and stays
            // with the batch, and the receipt says in plain words why it has no row.
            let mut uploads: Vec<&str> = j["uploads"]
                .as_array()
                .unwrap()
                .iter()
                .map(|u| u["recipe"].as_str().unwrap())
                .collect();
            uploads.sort_unstable();
            assert_eq!(
                uploads,
                ["E01a", "M01a", "P01a", "P03a", "X01a"],
                "{handle}"
            );
            let not_stored = j["not_stored"].as_array().unwrap();
            let names: Vec<&str> = not_stored
                .iter()
                .map(|n| n["recipe"].as_str().unwrap())
                .collect();
            assert_eq!(names, ["S10a"], "{handle}");
            let why = not_stored[0]["why"].as_str().unwrap();
            assert!(why.contains("kept with this batch's files"), "{why}");
            assert!(
                why.contains("the Fusion list on the portal has no step for S10a"),
                "{why}"
            );
            assert_eq!(
                j["not_stored_note"],
                "6 recipes built: 5 stored as uploads, 1 kept with the batch's files without an upload row (see not_stored)."
            );
            let c = st.conn().unwrap();
            let stored_builder: String = c
                .query_row(
                    "SELECT builder FROM builder_batches WHERE volunteer_id=?1",
                    [v.id],
                    |r| r.get(0),
                )
                .unwrap();
            assert_eq!(stored_builder, want, "{handle}");
            // The note on the stored upload names the builder version too.
            let note: Option<String> = db::uploads_for(&c, v.id)
                .unwrap()
                .first()
                .and_then(|u| u.note.clone());
            assert!(note.unwrap_or_default().contains(want), "{handle}");
        }
    }

    /// A Fusion zip of the given recipe ids, every one marked ok in results.json; `files` are the
    /// zip's other entries (inside one folder), so a recipe can be built but its file left out.
    fn fusion_zip_of(ids: &[&str], files: &[(&str, Vec<u8>)]) -> Vec<u8> {
        let rows: Vec<serde_json::Value> = ids
            .iter()
            .map(|id| {
                serde_json::json!({
                    "id": id, "status": "ok", "error": "", "app": "Fusion",
                    "version": "2706.1.17", "build": "17", "seconds": 1.5,
                    "builder": "2026.11.22.7",
                })
            })
            .collect();
        let mut entries: Vec<(String, Vec<u8>)> = vec![(
            "Fusion-2706.1.17-17/results.json".into(),
            serde_json::Value::Array(rows).to_string().into_bytes(),
        )];
        for (n, b) in files {
            entries.push((format!("Fusion-2706.1.17-17/{n}"), b.clone()));
        }
        let refs: Vec<(&str, &[u8])> = entries
            .iter()
            .map(|(n, b)| (n.as_str(), b.as_slice()))
            .collect();
        zip_of(&refs)
    }

    #[tokio::test]
    async fn builder_receipt_says_why_a_built_recipe_has_no_upload_row() {
        let st = pair_state();
        let v = bot_volunteer(&st, "why-not-stored", None, "fusion");
        let big = vec![0u8; MAX_CAD_BYTES + 1];
        let zip = fusion_zip_of(
            &["P01a", "P03a", "M02a", "X01a", "S10a"],
            &[
                // P01a: built, but its file was left out of the zip (P01a.step alone is no design).
                ("P01a.step", b"ISO-10303-21; a".to_vec()),
                // P03a: too large.
                ("P03a.f3d", big),
                // M02a: the design is there, the tool library that must go with it is not.
                ("M02a.f3d", b"fusion m02a".to_vec()),
                // X01a: stored normally.
                ("X01a.f3d", b"fusion x01a".to_vec()),
                // S10a: no step in the Fusion list.
                ("S10a.f3d", b"fusion s10a".to_vec()),
            ],
        );
        let r = portal_builder_post(&st, &v.token, Some(&zip), &[]).await;
        assert_eq!(r.status(), StatusCode::CREATED);
        let j = pair_json(r).await;
        let why = |id: &str| -> String {
            j["not_stored"]
                .as_array()
                .unwrap()
                .iter()
                .find(|n| n["recipe"] == id)
                .unwrap_or_else(|| panic!("{id} not in {}", j["not_stored"]))["why"]
                .as_str()
                .unwrap()
                .to_string()
        };
        let left_out = why("P01a");
        assert!(
            left_out.contains("its file wasn't in the zip (left out before upload)"),
            "{left_out}"
        );
        assert!(left_out.contains("the build still counts"), "{left_out}");
        assert!(
            left_out.contains("Send the file again any time"),
            "{left_out}"
        );
        let large = why("P03a");
        assert!(large.contains("larger than 50 MB"), "{large}");
        assert!(large.contains("the build still counts"), "{large}");
        let companion = why("M02a");
        assert!(
            companion.contains("goes with it (.tools) wasn't in the zip"),
            "{companion}"
        );
        assert!(companion.contains("the build still counts"), "{companion}");
        let no_step = why("S10a");
        assert!(
            no_step.contains("list on the portal has no step for S10a"),
            "{no_step}"
        );
        assert!(no_step.contains("The build still counts"), "{no_step}");
        assert!(j["not_stored"]
            .as_array()
            .unwrap()
            .iter()
            .all(|n| n["recipe"] != "X01a"));
        // The same words when the receipt is read back by a re-post of the same zip.
        let r = portal_builder_post(&st, &v.token, Some(&zip), &[]).await;
        assert_eq!(r.status(), StatusCode::OK);
        let again = pair_json(r).await;
        assert_eq!(again["not_stored"], j["not_stored"]);
    }

    #[tokio::test]
    async fn move_batch_moves_rows_files_and_apps_and_rolls_back_failures() {
        let st = pair_state();
        let old = bot_volunteer(&st, "move-source", None, "fusion");
        let new = bot_volunteer(&st, "move-target", None, "");
        let zip = fusion_zip_of(&["P01a", "X01a"], &[
            ("P01a.f3d", b"fusion p".to_vec()),
            ("P01a.step", b"ISO-10303-21; p".to_vec()),
            ("X01a.f3d", b"fusion x".to_vec()),
            ("X01a.step", b"ISO-10303-21; x".to_vec()),
        ]);
        let response = portal_builder_post(&st, &old.token, Some(&zip), &[]).await;
        assert_eq!(response.status(), StatusCode::CREATED);
        let batch = pair_json(response).await["batch_id"].as_i64().unwrap();
        let paths: Vec<String> = {
            let c = st.conn().unwrap();
            let mut q = c.prepare("SELECT stored_path FROM uploads ORDER BY id").unwrap();
            q.query_map([], |r| r.get(0)).unwrap().collect::<Result<_,_>>().unwrap()
        };
        assert_eq!(paths.len(), 2);
        st.conn().unwrap().execute("INSERT INTO builder_receipts(batch_id,volunteer_id,discord_user_id,created) VALUES(?1,?2,'receipt',0)", rusqlite::params![batch,old.id]).unwrap();
        assert!(builder::move_batch(&st, -1, &new.handle, true).is_err());
        assert!(builder::move_batch(&st, batch, "missing", true).is_err());
        assert!(builder::move_batch(&st, batch, &old.handle, true).is_err());
        let folder = st.data_dir.join("uploads").join(safe_handle(&new.handle));
        let destination = folder.join(std::path::Path::new(&paths[0]).file_name().unwrap());
        builder::move_batch(&st, batch, &new.handle, false).unwrap();
        assert!(!folder.exists());
        std::fs::create_dir_all(&folder).unwrap();
        std::fs::write(&destination, b"occupied").unwrap();
        assert!(builder::move_batch(&st, batch, &new.handle, true).is_err());
        assert_eq!(std::fs::read(&destination).unwrap(), b"occupied");
        std::fs::remove_file(&destination).unwrap();
        st.conn().unwrap().execute_batch("CREATE TRIGGER refuse_move BEFORE UPDATE ON builder_batches BEGIN SELECT RAISE(ABORT,'injected failure'); END;").unwrap();
        assert!(builder::move_batch(&st, batch, &new.handle, true).is_err());
        assert_eq!(std::fs::read_dir(&folder).unwrap().count(), 0);
        for path in &paths { assert!(st.data_dir.join(path).is_file()); }
        assert_eq!(st.conn().unwrap().query_row("SELECT COUNT(*) FROM uploads WHERE volunteer_id=?1", [old.id], |r| r.get::<_,i64>(0)).unwrap(), 2);
        assert_eq!(db::volunteer_by_id(&*st.conn().unwrap(), new.id).unwrap().unwrap().apps, "");
        st.conn().unwrap().execute_batch("DROP TRIGGER refuse_move").unwrap();
        builder::move_batch(&st, batch, &new.handle, true).unwrap();
        for path in &paths {
            assert!(!st.data_dir.join(path).exists());
            assert!(folder.join(std::path::Path::new(path).file_name().unwrap()).is_file());
        }
        let c = st.conn().unwrap();
        for table in ["uploads", "builder_batches", "builder_receipts"] {
            let n: i64 = c.query_row(&format!("SELECT COUNT(*) FROM {table} WHERE volunteer_id=?1"), [old.id], |r| r.get(0)).unwrap();
            assert_eq!(n, 0, "{table}");
        }
        assert_eq!(db::volunteer_by_id(&c, old.id).unwrap().unwrap().apps, "");
        assert_eq!(db::volunteer_by_id(&c, new.id).unwrap().unwrap().apps, "fusion");
        assert_eq!(c.query_row("SELECT volunteer_id FROM events WHERE detail LIKE ?1", [format!("batch {batch} (%")], |r| r.get::<_,i64>(0)).unwrap(), new.id);
    }

    #[tokio::test]
    async fn rerecord_batch_stores_the_uploads_a_batch_built_without_a_step() {
        let st = pair_state();
        let v = bot_volunteer(&st, "rerecord-helper", None, "fusion");
        // X01a is built but its file was left out of the zip, so it has no upload.
        let zip = fusion_zip_of(
            &["P01a", "X01a"],
            &[
                ("P01a.f3d", b"fusion p01a".to_vec()),
                ("P01a.step", b"ISO-10303-21; p".to_vec()),
            ],
        );
        let r = portal_builder_post(&st, &v.token, Some(&zip), &[]).await;
        assert_eq!(r.status(), StatusCode::CREATED);
        let batch = pair_json(r).await["batch_id"].as_i64().unwrap();
        let lines = builder::rerecord_batch(&st, batch).await.unwrap();
        assert_eq!(lines, ["x01a: no file for it in the batch's folder"]);
        // The file turns up in the batch's folder; recording it links the results row.
        let dir: String = st
            .conn()
            .unwrap()
            .query_row(
                "SELECT dir FROM builder_batches WHERE id=?1",
                [batch],
                |r| r.get(0),
            )
            .unwrap();
        std::fs::write(st.data_dir.join(&dir).join("X01a.f3d"), b"fusion x01a").unwrap();
        std::fs::write(st.data_dir.join(&dir).join("X01a.step"), b"ISO-10303-21; x").unwrap();
        // A drawing companion in the folder is filtered like record_run does: never read as the part.
        std::fs::write(
            st.data_dir.join(&dir).join("X01a-drawing.slddrw"),
            b"drawing",
        )
        .unwrap();
        let lines = builder::rerecord_batch(&st, batch).await.unwrap();
        assert_eq!(lines.len(), 1, "{lines:?}");
        assert!(lines[0].starts_with("fusion:X01a: "), "{lines:?}");
        let linked: Option<i64> = st
            .conn()
            .unwrap()
            .query_row(
                "SELECT upload_id FROM builder_results WHERE batch_id=?1 AND recipe='X01a'",
                [batch],
                |r| r.get(0),
            )
            .unwrap();
        assert!(linked.is_some());
        assert_eq!(count(&st, "SELECT COUNT(*) FROM uploads"), 2);
        let again = builder::rerecord_batch(&st, batch).await.unwrap();
        assert_eq!(
            again,
            [format!("batch {batch}: every built recipe has its upload")]
        );
        assert_eq!(count(&st, "SELECT COUNT(*) FROM uploads"), 2);
    }

    #[tokio::test]
    async fn portal_builder_upload_queues_a_discord_receipt_for_a_linked_volunteer() {
        let st = pair_state();
        let linked = bot_volunteer(&st, "linked-sender", None, "solidworks-2026");
        let unlinked = bot_volunteer(&st, "unlinked-sender", None, "solidworks-2026");
        st.conn()
            .unwrap()
            .execute(
                "UPDATE volunteers SET discord_user_id='123456789012345678' WHERE id=?1",
                [linked.id],
            )
            .unwrap();
        let results = portal_results();
        let zip = zip_of(&[
            ("results.json", results.as_bytes()),
            ("FixtureBuilder.log", BUILDER_LOG.as_bytes()),
            ("P01a.SLDPRT", b"sw part a"),
            ("P01a.step", b"ISO-10303-21; a"),
        ]);
        // No Discord link: the portal says how to get a receipt and queues nothing.
        let r = portal_builder_post(&st, &unlinked.token, Some(&zip), &[]).await;
        assert_eq!(r.status(), StatusCode::CREATED);
        let j = pair_json(r).await;
        assert_eq!(j["discord_receipt"], "no_discord");
        assert_eq!(
            j["discord_receipt_note"],
            "Link Discord to get a receipt there."
        );
        assert_eq!(count(&st, "SELECT COUNT(*) FROM builder_receipts"), 0);
        // Linked: queued, and the bot reads it in the shape of a builder-output reply.
        let r = portal_builder_post(&st, &linked.token, Some(&zip), &[]).await;
        assert_eq!(r.status(), StatusCode::CREATED);
        let j = pair_json(r).await;
        assert_eq!(j["discord_receipt"], "queued");
        let r = bot_call(&st, "/api/bot/builder-receipts", Some("bot-secret"), None).await;
        assert_eq!(r.status(), StatusCode::OK);
        let q = pair_json(r).await;
        let rows = q["receipts"].as_array().unwrap();
        assert_eq!(rows.len(), 1);
        assert_eq!(rows[0]["discord_user_id"], "123456789012345678");
        assert_eq!(rows[0]["batch"], j["batch_id"]);
        assert_eq!(rows[0]["already"], false);
        assert_eq!(rows[0]["program"], "SolidWorks 2026");
        assert_eq!(rows[0]["built"], 1);
        assert_eq!(rows[0]["failed"], 1);
        assert_eq!(rows[0]["not_scripted"], 1);
        assert_eq!(rows[0]["consent"], "private");
        assert!(rows[0]["previous"].is_null());
        let next = q["next"].as_i64().unwrap();
        // Sending the same zip again queues a second receipt that says it was already recorded.
        let r = portal_builder_post(&st, &linked.token, Some(&zip), &[]).await;
        assert_eq!(r.status(), StatusCode::OK);
        assert_eq!(pair_json(r).await["discord_receipt"], "queued");
        let r = bot_call(
            &st,
            &format!("/api/bot/builder-receipts?after={next}"),
            Some("bot-secret"),
            None,
        )
        .await;
        let q2 = pair_json(r).await;
        assert_eq!(q2["receipts"].as_array().unwrap().len(), 1);
        assert_eq!(q2["receipts"][0]["already"], true);
        assert_eq!(q2["receipts"][0]["batch"], j["batch_id"]);
        assert!(q2["next"].as_i64().unwrap() > next);
        // The cursor is checked and the route is the bot's only.
        for path in [
            "/api/bot/builder-receipts?after=-1",
            "/api/bot/builder-receipts?limit=0",
            "/api/bot/builder-receipts?limit=101",
        ] {
            let r = bot_call(&st, path, Some("bot-secret"), None).await;
            assert_eq!(r.status(), StatusCode::BAD_REQUEST, "{path}");
        }
        for token in [None, Some("wrong")] {
            let r = bot_call(&st, "/api/bot/builder-receipts", token, None).await;
            assert_eq!(r.status(), StatusCode::NOT_FOUND);
        }
    }

    #[tokio::test]
    async fn portal_builder_upload_cc0_is_explicit_and_bot_intake_takes_extra_keys() {
        let st = pair_state();
        let v = bot_volunteer(&st, "cc0-helper", None, "solidworks-2026");
        let zip = zip_of(&[
            (
                "results.json",
                builder_results(&[("P01a", "ok")]).as_bytes(),
            ),
            ("P01a.SLDPRT", b"sw part a"),
            ("P01a.step", b"ISO-10303-21; a"),
        ]);
        let r = portal_builder_post(&st, &v.token, Some(&zip), &[("consent", "maybe")]).await;
        assert_eq!(r.status(), StatusCode::BAD_REQUEST);
        assert_eq!(pair_json(r).await["error"], "bad_consent");
        let r = portal_builder_post(&st, &v.token, Some(&zip), &[("consent", "cc0")]).await;
        assert_eq!(r.status(), StatusCode::CREATED);
        let j = pair_json(r).await;
        assert_eq!(j["consent"], "cc0");
        let u = db::uploads_for(&st.conn().unwrap(), v.id).unwrap();
        assert_eq!(u[0].consent, "cc0");
        // The relay intake accepts probes, skipped_built and unknown keys the same way.
        let results = portal_results();
        let files = [
            ("results", "results.json", results.as_str()),
            ("file", "P01a.SLDPRT", "sw part a2"),
        ];
        let fields = [("discord_user_id", "123456789012345678")];
        let r = builder_post(&st, Some("bot-secret"), &files, &fields).await;
        assert_eq!(r.status(), StatusCode::CREATED);
        let j = pair_json(r).await;
        assert_eq!(j["skipped_built"], 2);
        assert_eq!(j["failed"], 1);
    }

    /// The Solid Edge builder's own rows: the application number ("226.00.01.04" is Solid Edge 2026)
    /// as the version, no builder field, and the builder version only in the run folder's name.
    #[tokio::test]
    async fn portal_builder_upload_takes_a_solid_edge_run() {
        let st = pair_state();
        let v = bot_volunteer(&st, "se-helper", None, "solidedge-2026");
        let row = |id: &str, status: &str, files: Vec<&str>| {
            serde_json::json!({
                "id": id, "app": "SolidEdge", "version": "226.00.01.04", "build": "01.04",
                "output": "build_solidedge-SolidEdge-2026.11.22.4", "status": status,
                "error": "", "files": files, "seconds": 7.1,
            })
        };
        let results = serde_json::Value::Array(vec![
            row("P01a", "ok", vec!["P01a.par", "P01a.step"]),
            row("A09b", "failed", vec![]),
        ])
        .to_string();
        let zip = zip_of(&[
            ("results.json", results.as_bytes()),
            ("P01a.par", b"se part a"),
            ("P01a.step", b"ISO-10303-21; a"),
        ]);
        let r = portal_builder_post(&st, &v.token, Some(&zip), &[]).await;
        assert_eq!(r.status(), StatusCode::CREATED);
        let j = pair_json(r).await;
        assert_eq!(j["flow"], "solidedge-2026");
        assert_eq!(j["builder"], "2026.11.22.4");
        // The year and the application's number, not the number and a build that repeats it.
        assert_eq!(j["app_version"], "2026 (226.00.01.04)");
        assert_eq!(j["counts"]["built"], 1);
        assert_eq!(j["counts"]["failed"], 1);
        assert_eq!(j["uploads"][0]["recipe"], "P01a");
    }

    /// Everything the Solid Edge builder makes has a step in the Solid Edge flow (batch 20 built D04a,
    /// D06a, S08a, S08b, S11a, S14a, S15a and S15b, and they had none), and the list the portal uses
    /// has every recipe of the builder's spec.
    #[test]
    fn solid_edge_flow_has_a_step_for_every_recipe_its_builder_makes() {
        let st = pair_state();
        let app = App::from_key("solidedge-2026").unwrap();
        let ids: Vec<String> = steps::steps_for(&st.content().booklet, &[app])
            .iter()
            .map(|s| s.file_id())
            .collect();
        for id in [
            "D04a", "D06a", "S08a", "S08b", "S11a", "S14a", "S15a", "S15b", "P01a", "A01a",
        ] {
            assert!(ids.iter().any(|i| i == id), "{id} has no Solid Edge step");
        }
        // The files Solid Edge makes: parts .par, sheet metal .psm, assemblies .asm.
        let ext = |id: &str| {
            steps::steps_for(&st.content().booklet, &[app])
                .into_iter()
                .find(|s| s.file_id() == id)
                .map(|s| s.extensions()[0])
        };
        assert_eq!(ext("S08a"), Some("psm"));
        assert_eq!(ext("D04a"), Some("par"));
        // The drawings the booklet marks for Solid Edge are Draft documents; D07 is not marked for it.
        assert_eq!(ext("D01a"), Some("dft"));
        for id in ["D01a", "D02a", "D03a", "D05a", "D08a", "D09a"] {
            assert!(ids.iter().any(|i| i == id), "{id} has no Solid Edge step");
        }
        assert!(!ids.iter().any(|i| i == "D07a"));
        let spec: serde_json::Value = serde_json::from_str(
            &std::fs::read_to_string("../builders/spec/recipes/solidedge.json").unwrap(),
        )
        .unwrap();
        let listed = include_str!("solidedge-recipes.txt");
        for r in spec["recipes"].as_array().unwrap() {
            let id = r["id"].as_str().unwrap();
            assert!(
                listed.split_whitespace().any(|l| l == id),
                "{id} is in the builder's spec but not in portal/src/solidedge-recipes.txt; run python3 builders/gen/solidedge_recipes.py"
            );
        }
    }

    #[tokio::test]
    async fn portal_fusion_cc0_is_released_only_for_files_that_pass_the_privacy_check() {
        use std::os::unix::fs::PermissionsExt;
        let st = pair_state();
        let dir = std::env::temp_dir().join(format!("fusion-cc0-gate-{}", std::process::id()));
        std::fs::create_dir_all(&dir).unwrap();
        let scanner = dir.join("scan.sh");
        // One test owns FH_F3D_SCAN: the cases run in order.
        let cases = [
            ("no scanner", None, "private"),
            ("a finding", Some("exit 1"), "private"),
            ("a pass", Some("exit 0"), "cc0"),
        ];
        for (n, (label, script, want)) in cases.iter().enumerate() {
            match script {
                Some(body) => {
                    std::fs::write(&scanner, format!("#!/bin/sh\n{body}\n")).unwrap();
                    std::fs::set_permissions(&scanner, std::fs::Permissions::from_mode(0o755))
                        .unwrap();
                    std::env::set_var("FH_F3D_SCAN", &scanner);
                }
                None => std::env::remove_var("FH_F3D_SCAN"),
            }
            let v = bot_volunteer(&st, &format!("gate-helper-{n}"), None, "fusion");
            let zip = fusion_zip(true, None);
            let r = portal_builder_post(&st, &v.token, Some(&zip), &[("consent", "cc0")]).await;
            assert_eq!(r.status(), StatusCode::CREATED, "{label}");
            let j = pair_json(r).await;
            let uploads = db::uploads_for(&st.conn().unwrap(), v.id).unwrap();
            assert_eq!(uploads.len(), 5, "{label}");
            for u in &uploads {
                if u.original_name.to_ascii_lowercase().ends_with(".f3d") {
                    assert_eq!(u.consent, *want, "{label} {}", u.original_name);
                }
            }
            assert_eq!(
                j["kept_private"].as_array().unwrap().len(),
                if *want == "private" { 5 } else { 0 },
                "{label}"
            );
        }
        std::env::remove_var("FH_F3D_SCAN");
        let _ = std::fs::remove_dir_all(&dir);
    }

    /// A builder file that holds a folder path inside a compressed stream is stored, but private for good, even
    /// when the run asks for CC0; a clean file in the same run is released.
    #[tokio::test]
    async fn portal_builder_file_with_a_path_in_a_stream_is_stored_private_and_never_cc0() {
        use crate::privacy_scan::fixtures::{document, raw_deflate, wrapped};
        let st = pair_state();
        let row = |id: &str, files: Vec<&str>| {
            serde_json::json!({
                "id": id, "app": "SolidEdge", "version": "226.00.01.04", "build": "01.04",
                "output": "build_solidedge-SolidEdge-2026.11.22.4", "status": "ok",
                "error": "", "files": files, "seconds": 7.1,
            })
        };
        let results = serde_json::Value::Array(vec![row("P01a", vec!["P01a.par"])]).to_string();
        let dirty = wrapped(&raw_deflate(&document("C:\\Users\\alice\\Documents\\a.par")));
        let clean = wrapped(&raw_deflate(&document("a clean part")));
        let mut states = Vec::new();
        for (handle, body) in [("priv-hit", &dirty), ("priv-clean", &clean)] {
            let v = bot_volunteer(&st, handle, None, "solidedge-2026");
            let zip = zip_of(&[("results.json", results.as_bytes()), ("P01a.par", body.as_slice())]);
            let r = portal_builder_post(&st, &v.token, Some(&zip), &[("consent", "cc0")]).await;
            assert_eq!(r.status(), StatusCode::CREATED, "{handle}");
            let j = pair_json(r).await;
            let up = db::uploads_for(&st.conn().unwrap(), v.id).unwrap();
            assert_eq!(up.len(), 1, "{handle}");
            states.push((
                up[0].consent.clone(),
                up[0].privacy_hit,
                up[0].privacy_scan,
                j["kept_private"].as_array().unwrap().len(),
            ));
            // The receipt names the recipe, never what was found.
            assert!(!j.to_string().contains("alice"), "{handle}");
        }
        assert_eq!(states[0], ("private".to_string(), true, Some(1), 1));
        assert_eq!(states[1], ("cc0".to_string(), false, Some(1), 0));
        // The release command refuses a flagged upload, and the database refuses it under any other path.
        let hit_vid = db::volunteer_by_handle(&st.conn().unwrap(), "priv-hit").unwrap().unwrap().id;
        let hit = db::uploads_for(&st.conn().unwrap(), hit_vid).unwrap();
        st.conn()
            .unwrap()
            .execute("UPDATE uploads SET consent='cc0' WHERE id=?1", [hit[0].id])
            .unwrap();
        let after = db::upload(&st.conn().unwrap(), hit[0].id).unwrap().unwrap();
        assert_eq!(after.consent, "private");
        // The uploader's page says so, neutrally.
        assert_eq!(
            privacy_note(hit[0].privacy_scan),
            "This file contains a folder path from your computer, so we keep it private. A newer Fixture Builder avoids this."
        );
    }

    fn pair_privacy(st: &Arc<AppState>, id: i64) -> (String, String, bool, Option<i64>) {
        st.conn()
            .unwrap()
            .query_row(
                "SELECT consent,status,privacy_hit,privacy_scan FROM pairs WHERE id=?1",
                [id],
                |r| Ok((r.get(0)?, r.get(1)?, r.get::<_, i64>(2)? != 0, r.get(3)?)),
            )
            .unwrap()
    }

    /// A STEP, a companion or a note attachment added after the pair was sent is scanned too; one that holds a folder
    /// path makes the whole pair private for good, even a pair sent as CC0 whose first files were clean.
    #[tokio::test]
    async fn late_attachments_are_scanned_and_a_hit_keeps_a_cc0_pair_private() {
        let mut st = pair_state();
        Arc::get_mut(&mut st).unwrap().pair_inspector = Some(|prog, path, ext| {
            if ext == "stp" {
                Ok(("STEP".into(), None))
            } else {
                crate::pairs::fixture_inspect(prog, path, ext)
            }
        });
        let user = [("discord_user_id", "12345678901234567"), ("consent", "cc0")];
        for i in 0..6 {
            let native = format!(r#"{{"format":"creo","version":"{i}","title":"clean"}}"#);
            let r = pair_upload(&st, &[("native", "part.prt", &native)], &user).await;
            assert_eq!(r.status(), StatusCode::CREATED);
            assert_eq!(pair_privacy(&st, i + 1), ("cc0".into(), "new".into(), false, Some(1)));
        }
        let owner = [("discord_user_id", "12345678901234567")];
        let clean_step = "ISO-10303-21; HEADER; FILE_SCHEMA(('AP242')); ENDSEC;";
        let dirty_step = "ISO-10303-21; HEADER; FILE_NAME('C:\\Users\\alice\\Documents\\part.step'); ENDSEC;";
        // A clean late STEP changes nothing.
        let r = pair_attach(&st, 1, &[("step", "part.stp", clean_step)], &owner).await;
        assert_eq!(r.status(), StatusCode::OK);
        assert_eq!(pair_privacy(&st, 1), ("cc0".into(), "new".into(), false, Some(1)));
        // A late STEP with a path: attached, but the pair is private and flagged.
        let r = pair_attach(&st, 2, &[("step", "part.stp", dirty_step)], &owner).await;
        assert_eq!(r.status(), StatusCode::OK);
        assert_eq!(pair_privacy(&st, 2), ("private".into(), "new".into(), true, Some(1)));
        // It cannot be handed to the public runner afterwards either.
        let handed = serde_json::json!({"status":"public","reason":"waiting for the public runner","cadmpeg_rev":"x","metrics":{},"losses":[]}).to_string();
        let r = bot_call(&st, "/api/check/pairs/2/status", Some("check-secret"), Some(&handed)).await;
        assert_eq!(r.status(), StatusCode::NOT_FOUND);
        // A late companion with a path.
        let path = "/api/bot/pairs/3/files";
        let upload = |name: &str, body: &str| pair_body(&[("companion", name, body)], &[]);
        let clean = pair_call(&st, "POST", path, Some("bot-secret"), "multipart/form-data; boundary=pairs-boundary", upload("a.nc", "G0 X0").into()).await;
        assert_eq!(clean.status(), StatusCode::CREATED);
        assert_eq!(pair_privacy(&st, 3), ("cc0".into(), "new".into(), false, Some(1)));
        let dirty = pair_call(&st, "POST", path, Some("bot-secret"), "multipart/form-data; boundary=pairs-boundary", upload("b.nc", "(C:\\Users\\alice\\job.nc)").into()).await;
        assert_eq!(dirty.status(), StatusCode::CREATED);
        assert_eq!(pair_privacy(&st, 3), ("private".into(), "new".into(), true, Some(1)));
        // A pair that was already handed to the public runner goes back to the ordinary check when a late file hits.
        let r = bot_call(&st, "/api/check/pairs/4/status", Some("check-secret"), Some(&handed)).await;
        assert_eq!(r.status(), StatusCode::NO_CONTENT);
        assert_eq!(pair_privacy(&st, 4).1, "public");
        let path4 = "/api/bot/pairs/4/files";
        let dirty = pair_call(&st, "POST", path4, Some("bot-secret"), "multipart/form-data; boundary=pairs-boundary", upload("c.nc", "/home/alice/job/").into()).await;
        assert_eq!(dirty.status(), StatusCode::CREATED);
        assert_eq!(pair_privacy(&st, 4), ("private".into(), "new".into(), true, Some(1)));
        // A note attachment with a path flags its pair (the newest one from that person).
        let r = latest_note(&st, &[("file", "note.txt", "C:\\Users\\alice\\x")], &[("discord_user_id", "12345678901234567")]).await;
        assert!(r.status().is_success(), "{}", r.status());
        let flagged: Vec<i64> = (1..=6).filter(|i| pair_privacy(&st, *i).2).collect();
        assert!(flagged.contains(&6), "the newest pair took the note: {flagged:?}");
        assert_eq!(pair_privacy(&st, 5), ("cc0".into(), "new".into(), false, Some(1)));
    }

    /// The public runner reaches only pairs whose privacy scan finished clean: an unscanned (or flagged, or capped)
    /// pair whose status is 'public' is not listed, not claimable, not downloadable and cannot take a result; a
    /// 'large' pair (the team's own worker, private) needs no scan.
    #[tokio::test]
    async fn the_public_runner_reaches_only_pairs_scanned_clean() {
        let mut st = pair_state();
        Arc::get_mut(&mut st).unwrap().large_check_token = Some("large-secret".into());
        let user = [("discord_user_id", "12345678901234567"), ("consent", "cc0")];
        let r = pair_upload(&st, &[("native", "one.prt", r#"{"format":"creo","title":"clean"}"#)], &user).await;
        assert_eq!(r.status(), StatusCode::CREATED);
        let set = |sql: &str| {
            st.conn().unwrap().execute(sql, []).unwrap();
        };
        let token = Some("large-secret");
        let reach = |st: Arc<AppState>| async move {
            let listed = pair_json(bot_call(&st, "/api/check/pairs?status=public", token, None).await).await;
            let listed = listed["pairs"].as_array().unwrap().len();
            let claim = bot_call(&st, "/api/check/pairs/1/claim", token, Some("")).await.status();
            let native = bot_call(&st, "/api/check/pairs/1/native", token, None).await.status();
            let step = bot_call(&st, "/api/check/pairs/1/step", token, None).await.status();
            format!("{listed} {} {} {}", claim.as_u16(), native.as_u16(), step.as_u16())
        };
        // Scanned clean and public: the runner reaches it.
        set("UPDATE pairs SET status='public'");
        let open = reach(st.clone()).await;
        // (the pair has no STEP, so that download is a 404 for a reason of its own)
        assert!(open.starts_with("1 204 200"), "{open}");
        // Never scanned, flagged, or scanned but capped: shut on every path.
        for sql in [
            "UPDATE pairs SET status='public', privacy_scan=NULL, privacy_hit=0, large_claimed_until=NULL, large_claims=NULL",
            "UPDATE pairs SET status='public', privacy_scan=1, privacy_hit=1, large_claimed_until=NULL, large_claims=NULL",
            "UPDATE pairs SET status='public', privacy_scan=2, privacy_hit=1, large_claimed_until=NULL, large_claims=NULL",
        ] {
            set(sql);
            let shut = reach(st.clone()).await;
            assert_eq!(shut, "0 404 404 404", "{sql}");
            let report = serde_json::json!({"status":"pass","reason":"ok","cadmpeg_rev":"x","metrics":{},"losses":[]}).to_string();
            let r = bot_call(&st, "/api/check/pairs/1/status", token, Some(&report)).await;
            assert_eq!(r.status(), StatusCode::NOT_FOUND, "{sql}: no result is taken for it either");
        }
        // A large pair is not a release: reachable without a scan.
        set("UPDATE pairs SET status='large', privacy_scan=NULL, privacy_hit=0, large_claimed_until=NULL, large_claims=NULL");
        let listed = pair_json(bot_call(&st, "/api/check/pairs?status=large", token, None).await).await;
        assert_eq!(listed["pairs"].as_array().unwrap().len(), 1);
        assert_eq!(bot_call(&st, "/api/check/pairs/1/claim", token, Some("")).await.status(), StatusCode::NO_CONTENT);
        assert_eq!(bot_call(&st, "/api/check/pairs/1/native", token, None).await.status(), StatusCode::OK);
        // The VM checker's own token cannot list a pair for the public runner before its scan either.
        set("UPDATE pairs SET status='public', privacy_scan=NULL, privacy_hit=0, large_claimed_until=NULL, large_claims=NULL");
        let listed = pair_json(bot_call(&st, "/api/check/pairs?status=public", Some("check-secret"), None).await).await;
        assert_eq!(listed["pairs"].as_array().unwrap().len(), 0);
    }

    /// A submission attached as a note of another carries its privacy hold to the target.
    #[tokio::test]
    async fn a_pair_attached_as_a_note_carries_its_privacy_hold() {
        let st = pair_state();
        let user = [("discord_user_id", "12345678901234567"), ("consent", "cc0")];
        for i in 0..2 {
            let native = format!(r#"{{"format":"creo","version":"{i}","title":"clean"}}"#);
            let r = pair_upload(&st, &[("native", "part.prt", &native)], &user).await;
            assert_eq!(r.status(), StatusCode::CREATED);
        }
        {
            let c = st.conn().unwrap();
            db::set_privacy(&c, "pairs", 2, true, 1).unwrap();
        }
        assert_eq!(pair_privacy(&st, 1), ("cc0".into(), "new".into(), false, Some(1)));
        let mut c = st.conn().unwrap();
        crate::pairs::pair_note_of(&mut c, 2, 1).unwrap();
        drop(c);
        assert_eq!(pair_privacy(&st, 1), ("private".into(), "new".into(), true, Some(1)));
    }

    /// A pair that holds a folder path is stored, listed to the checkers as private and flagged, never handed
    /// to the public runner, and a runner that reports it public anyway is refused.
    #[tokio::test]
    async fn a_pair_with_a_path_is_never_listed_or_handed_over_as_cc0() {
        let mut st = pair_state();
        Arc::get_mut(&mut st).unwrap().large_check_token = Some("large-secret".into());
        let r = pair_upload(
            &st,
            &[("native", "one.prt", r#"{"format":"creo","title":"C:\\Users\\alice\\x"}"#)],
            &[("discord_user_id", "12345678901234567"), ("consent", "cc0")],
        )
        .await;
        assert!(r.status().is_success(), "{}", r.status());
        let (consent, hit, scan): (String, bool, Option<i64>) = st
            .conn()
            .unwrap()
            .query_row("SELECT consent,privacy_hit,privacy_scan FROM pairs WHERE id=1", [], |r| {
                Ok((r.get(0)?, r.get(1)?, r.get(2)?))
            })
            .unwrap();
        assert_eq!((consent.as_str(), hit, scan), ("private", true, Some(1)));
        // A clean pair in the same request shape stays CC0.
        let r = pair_upload(
            &st,
            &[("native", "two.prt", r#"{"format":"creo","title":"a clean part"}"#)],
            &[("discord_user_id", "12345678901234567"), ("consent", "cc0")],
        )
        .await;
        assert!(r.status().is_success());
        let clean: String = st
            .conn()
            .unwrap()
            .query_row("SELECT consent FROM pairs WHERE id=2", [], |r| r.get(0))
            .unwrap();
        assert_eq!(clean, "cc0");
        // The checkers' list shows the flag and the effective consent.
        let handed = serde_json::json!({"status":"public","reason":"waiting for the public runner","cadmpeg_rev":"cadmpeg 1","metrics":{},"losses":[]}).to_string();
        let r = bot_call(&st, "/api/check/pairs/1/status", Some("check-secret"), Some(&handed)).await;
        assert_eq!(r.status(), StatusCode::NOT_FOUND, "a flagged pair cannot be handed to the public runner");
        let r = bot_call(&st, "/api/check/pairs/2/status", Some("check-secret"), Some(&handed)).await;
        assert_eq!(r.status(), StatusCode::NO_CONTENT);
        let listed = pair_json(
            bot_call(&st, "/api/check/pairs?status=public", Some("large-secret"), None).await,
        )
        .await;
        let ids: Vec<i64> = listed["pairs"].as_array().unwrap().iter().filter_map(|p| p["id"].as_i64()).collect();
        assert_eq!(ids, vec![2]);
        assert_eq!(listed["pairs"][0]["privacy_hit"], false);
        // The owner-side list (which the bot API serves from) carries the flag.
        let all = pair_json(bot_call(&st, "/api/check/pairs?status=new", Some("check-secret"), None).await).await;
        let flagged = all["pairs"].as_array().unwrap().iter().find(|p| p["id"] == 1).unwrap();
        assert_eq!((flagged["consent"].as_str(), flagged["privacy_hit"].as_bool()), (Some("private"), Some(true)));
    }

    #[tokio::test]
    async fn portal_builder_upload_refuses_bad_token_zips_and_results() {
        let st = pair_state();
        let v = bot_volunteer(&st, "strict-helper", None, "solidworks-2026");
        let good = builder_results(&[("P01a", "ok")]);
        let ok_zip = zip_of(&[("results.json", good.as_bytes()), ("P01a.SLDPRT", b"x")]);
        for token in ["short", &"z".repeat(64)] {
            let r = portal_builder_post(&st, token, Some(&ok_zip), &[]).await;
            assert_eq!(r.status(), StatusCode::NOT_FOUND);
            let j = pair_json(r).await;
            assert_eq!(
                (j["status"].as_u64(), j["error"].as_str()),
                (Some(404), Some("not_found"))
            );
        }
        let cases: Vec<(&str, Option<Vec<u8>>, &str)> = vec![
            ("no zip", None, "bad_zip"),
            ("not a zip", Some(b"hello, not a zip".to_vec()), "bad_zip"),
            (
                "truncated zip",
                Some(ok_zip[..ok_zip.len() / 2].to_vec()),
                "bad_zip",
            ),
            (
                "zip-slip",
                Some(zip_of(&[
                    ("results.json", good.as_bytes()),
                    ("../../evil.SLDPRT", b"x"),
                ])),
                "unsafe_path",
            ),
            (
                "absolute path",
                Some(zip_of(&[("results.json", good.as_bytes()), ("/etc/P01a.x", b"x")])),
                "unsafe_path",
            ),
            (
                "program inside",
                Some(zip_of(&[("results.json", good.as_bytes()), ("setup.exe", b"MZ")])),
                "blocked_file",
            ),
            ("no results.json", Some(zip_of(&[("P01a.SLDPRT", b"x")])), "bad_results"),
            (
                "results not a list",
                Some(zip_of(&[("results.json", b"{\"a\":1}")])),
                "bad_results",
            ),
            (
                "bad status",
                Some(zip_of(&[(
                    "results.json",
                    br#"[{"id":"P01a","status":"maybe","app":"SolidWorks","version":"2026"}]"#,
                )])),
                "bad_results",
            ),
            (
                "bad built_in",
                Some(zip_of(&[(
                    "results.json",
                    br#"[{"id":"P01a","status":"skipped_built","built_in":"../x","app":"SolidWorks","version":"2026"}]"#,
                )])),
                "bad_results",
            ),
            (
                "same name twice",
                Some(zip_of(&[
                    ("results.json", good.as_bytes()),
                    ("a/P01a.SLDPRT", b"x"),
                    ("b/P01a.SLDPRT", b"y"),
                ])),
                "duplicate_name",
            ),
        ];
        for (what, zip, code) in cases {
            let r = portal_builder_post(&st, &v.token, zip.as_deref(), &[]).await;
            assert_eq!(r.status(), StatusCode::BAD_REQUEST, "{what}");
            let j = pair_json(r).await;
            assert_eq!(j["error"], code, "{what}");
            assert!(j["message"].as_str().unwrap().len() > 5, "{what}");
            assert!(j["fix_url"].as_str().unwrap().starts_with('/'), "{what}");
        }
        assert_eq!(count(&st, "SELECT COUNT(*) FROM builder_batches"), 0);
        assert_eq!(count(&st, "SELECT COUNT(*) FROM uploads"), 0);
        // Nothing is left behind in the staging area.
        let left = std::fs::read_dir(st.data_dir.join("builder"))
            .map(|d| d.count())
            .unwrap_or(0);
        assert_eq!(left, 0);
    }

    fn count(st: &AppState, sql: &str) -> i64 {
        st.conn().unwrap().query_row(sql, [], |r| r.get(0)).unwrap()
    }

    #[tokio::test]
    async fn builder_output_needs_the_bot_token_and_records_built_recipes_as_fixture_uploads() {
        let st = pair_state();
        let v = bot_volunteer(&st, "f15-helper", Some("f15_helper"), "inventor-2025");
        let results = builder_results(&[
            ("P01a", "ok"),
            ("P01b", "ok"),
            ("P02a", "failed"),
            ("P03a", "not_scripted"),
        ]);
        let files = [
            ("results", "results.json", results.as_str()),
            ("log", "FixtureBuilder.log", BUILDER_LOG),
            ("file", "P01a.SLDPRT", "sw part a"),
            ("file", "P01a.step", "ISO-10303-21; a"),
            // A zip's folder is dropped: only the base name counts.
            ("file", "SolidWorks-2026-4-0/P01b.SLDPRT", "sw part b"),
            ("file", "P01b.step", "ISO-10303-21; b"),
        ];
        let fields = [
            ("discord_user_id", "123456789012345678"),
            ("discord_username", "f15_helper"),
            ("source", "https://discord.com/channels/1/2/3"),
        ];
        for token in [None, Some("wrong")] {
            let r = builder_post(&st, token, &files, &fields).await;
            assert_eq!(r.status(), StatusCode::NOT_FOUND);
        }
        assert_eq!(count(&st, "SELECT COUNT(*) FROM uploads"), 0);
        let r = builder_post(&st, Some("bot-secret"), &files, &fields).await;
        assert_eq!(r.status(), StatusCode::CREATED);
        let j = pair_json(r).await;
        assert_eq!(j["handle"], "f15-helper");
        assert_eq!(j["flow"], "solidworks-2026");
        assert_eq!(j["program"], "SolidWorks 2026");
        assert_eq!(j["builder"], "2026.11.21.2");
        assert_eq!(j["app_version"], "2026 build 4-0");
        assert_eq!(j["consent"], "private");
        assert_eq!(j["built"], 2);
        assert_eq!(j["failed"], 1);
        assert_eq!(j["not_scripted"], 1);
        assert!(j["previous"].is_null(), "a first run has no previous batch");
        let recorded: Vec<&str> = j["recorded"]
            .as_array()
            .unwrap()
            .iter()
            .map(|r| r["recipe"].as_str().unwrap())
            .collect();
        assert_eq!(recorded, ["P01a", "P01b"]);
        // The flow joins their list; each built recipe is a private upload with its STEP beside
        // it, the builder and app versions kept with it.
        let c = st.conn().unwrap();
        let v = db::volunteer_by_id(&c, v.id).unwrap().unwrap();
        assert_eq!(v.apps, "inventor-2025,solidworks-2026");
        assert_eq!(v.discord_user_id.as_deref(), Some("123456789012345678"));
        let uploads = db::uploads_for(&c, v.id).unwrap();
        assert_eq!(
            uploads.iter().map(|u| u.step.as_str()).collect::<Vec<_>>(),
            ["solidworks-2026:P01a", "solidworks-2026:P01b"]
        );
        for u in &uploads {
            assert_eq!(u.consent, "private");
            assert_eq!(u.app_version.as_deref(), Some("2026 build 4-0"));
            assert_eq!(
                u.note.as_deref(),
                Some("Fixture Builder 2026.11.21.2, SolidWorks 2026 version 2026 build 4-0")
            );
            assert!(st
                .data_dir
                .join(&u.stored_path)
                .with_extension("step")
                .is_file());
        }
        // Every results row is kept, built or not, with the upload a built one became.
        let rows: Vec<(String, String, String, Option<i64>)> = c
            .prepare("SELECT recipe,status,error,upload_id FROM builder_results ORDER BY recipe")
            .unwrap()
            .query_map([], |r| Ok((r.get(0)?, r.get(1)?, r.get(2)?, r.get(3)?)))
            .unwrap()
            .collect::<Result<_, _>>()
            .unwrap();
        assert_eq!(rows.len(), 4);
        assert_eq!(rows[0].3, Some(uploads[0].id));
        assert_eq!(rows[2].1, "failed");
        assert!(rows[2].2.contains("Rectangle creation failed"));
        assert_eq!(rows[3].3, None);
        let (dir, via, origin): (String, String, String) = c
            .query_row("SELECT dir,via,origin FROM builder_batches", [], |r| {
                Ok((r.get(0)?, r.get(1)?, r.get(2)?))
            })
            .unwrap();
        assert_eq!(
            (via.as_str(), origin.as_str()),
            ("bot", "https://discord.com/channels/1/2/3")
        );
        for f in [
            "results.json",
            "FixtureBuilder.log",
            "P01a.SLDPRT",
            "P01b.step",
        ] {
            assert!(st.data_dir.join(&dir).join(f).is_file(), "{f}");
        }
        drop(c);
        // No pair: nothing for the owner queue, the checkers, or the submission counts.
        assert_eq!(count(&st, "SELECT COUNT(*) FROM pairs"), 0);
        // The same run again records nothing new and points at its batch.
        let r = builder_post(&st, Some("bot-secret"), &files, &fields).await;
        assert_eq!(r.status(), StatusCode::OK);
        let again = pair_json(r).await;
        assert_eq!(again["batch"], j["batch"]);
        assert_eq!(again["already"], serde_json::json!(["P01a", "P01b"]));
        assert!(again["previous"].is_null());
        assert_eq!(count(&st, "SELECT COUNT(*) FROM builder_batches"), 1);
        assert_eq!(count(&st, "SELECT COUNT(*) FROM uploads"), 2);
        // A later run on the same flow names the one before it, with its counts and builder.
        let results2 = builder_results(&[("P01a", "ok"), ("P01b", "ok"), ("P02a", "ok")]);
        let files2 = [
            ("results", "results.json", results2.as_str()),
            ("log", "FixtureBuilder.log", BUILDER_LOG),
            ("file", "P02a.SLDPRT", "sw part c"),
            ("file", "P02a.step", "ISO-10303-21; c"),
        ];
        let r = builder_post(&st, Some("bot-secret"), &files2, &fields).await;
        assert_eq!(r.status(), StatusCode::CREATED);
        let second = pair_json(r).await;
        assert_eq!(second["built"], 3);
        let prev = &second["previous"];
        assert_eq!(prev["batch"], j["batch"]);
        assert_eq!(prev["built"], 2);
        assert_eq!(prev["failed"], 1);
        assert_eq!(prev["not_scripted"], 1);
        assert_eq!(prev["builder"], "2026.11.21.2");
        assert!(prev["created"].as_i64().unwrap() > 0);
        assert!(std::fs::read_dir(st.data_dir.join("builder"))
            .unwrap()
            .all(|e| !e
                .unwrap()
                .file_name()
                .to_string_lossy()
                .starts_with("incoming-")));
        std::fs::remove_dir_all(&st.data_dir).unwrap();
    }

    #[tokio::test]
    async fn builder_output_shares_the_import_path_and_keeps_consent() {
        let st = pair_state();
        // A file `import` already recorded is the same upload to the builder intake.
        let v = bot_volunteer(&st, "imported", Some("imported_helper"), "solidworks-2026");
        let folder = st.data_dir.join("folder");
        std::fs::create_dir(&folder).unwrap();
        std::fs::write(folder.join("P01a.SLDPRT"), "sw part a").unwrap();
        let booklet = st.content().booklet.version.clone();
        let lines = import_folder(&st, &v, &folder, &booklet, None, Some("solidworks-2026"))
            .await
            .unwrap();
        assert_eq!(lines.len(), 1);
        assert!(lines[0].starts_with("solidworks-2026:P01a: "), "{lines:?}");
        db::match_discord(&st.conn().unwrap(), "imported_helper", "223456789012345678").unwrap();
        let results = builder_results(&[("P01a", "ok"), ("P01b", "ok")]);
        let files = [
            ("results", "results.json", results.as_str()),
            ("file", "P01a.SLDPRT", "sw part a"),
            ("file", "P01b.SLDPRT", "sw part b"),
            ("file", "notes.txt", "not a recipe file"),
        ];
        let r = builder_post(
            &st,
            Some("bot-secret"),
            &files,
            &[
                ("discord_user_id", "223456789012345678"),
                ("consent", "cc0"),
            ],
        )
        .await;
        assert_eq!(
            r.status(),
            StatusCode::BAD_REQUEST,
            "cc0 needs where and when"
        );
        let r = builder_post(
            &st,
            Some("bot-secret"),
            &files,
            &[
                ("discord_user_id", "223456789012345678"),
                ("consent", "cc0"),
                ("consent_note", "Discord DM 2026-11-21: chose public CC0"),
            ],
        )
        .await;
        assert_eq!(r.status(), StatusCode::CREATED);
        let j = pair_json(r).await;
        assert_eq!(j["handle"], "imported");
        assert_eq!(j["already"], serde_json::json!(["P01a"]));
        assert_eq!(j["recorded"][0]["recipe"], "P01b");
        assert_eq!(j["skipped"][0]["name"], "notes.txt");
        let uploads = db::uploads_for(&st.conn().unwrap(), v.id).unwrap();
        assert_eq!(uploads.len(), 2);
        // The imported file keeps its own terms; the new one takes the run's.
        assert_eq!(uploads[0].consent, "private");
        assert_eq!(uploads[1].consent, "cc0");
        assert_eq!(
            uploads[1].consent_note.as_deref(),
            Some("Discord DM 2026-11-21: chose public CC0")
        );
        // Someone the portal doesn't know yet gets a volunteer of their own.
        let r = builder_post(
            &st,
            Some("bot-secret"),
            &[
                ("results", "results.json", results.as_str()),
                ("file", "P01a.SLDPRT", "x"),
            ],
            &[
                ("discord_user_id", "323456789012345678"),
                ("discord_username", "New.Builder"),
            ],
        )
        .await;
        assert_eq!(r.status(), StatusCode::CREATED);
        let j = pair_json(r).await;
        assert_eq!(j["handle"], "new-builder");
        let c = st.conn().unwrap();
        let nv = db::volunteer_by_handle(&c, "new-builder").unwrap().unwrap();
        assert_eq!(nv.discord_user_id.as_deref(), Some("323456789012345678"));
        assert_eq!(nv.apps, "solidworks-2026");
        drop(c);
        // Results that aren't a builder's, or a run of two apps, are refused before anything is kept.
        for bad_results in [
            r#"[{"id":"hello","status":"ok","app":"SolidWorks","version":"2026"}]"#.to_string(),
            r#"[{"id":"P01a","status":"maybe","app":"SolidWorks","version":"2026"}]"#.to_string(),
            r#"[{"id":"P01a","status":"ok","app":"SolidWorks","version":"2026"},{"id":"P01b","status":"ok","app":"Inventor","version":"2026"}]"#.to_string(),
            "[]".to_string(),
            "not json".to_string(),
        ] {
            let r = builder_post(
                &st,
                Some("bot-secret"),
                &[("results", "results.json", bad_results.as_str()), ("file", "P05a.SLDPRT", "y")],
                &[("discord_user_id", "223456789012345678")],
            )
            .await;
            assert_eq!(r.status(), StatusCode::BAD_REQUEST, "{bad_results}");
        }
        assert_eq!(count(&st, "SELECT COUNT(*) FROM uploads"), 3);
        assert_eq!(count(&st, "SELECT COUNT(*) FROM pairs"), 0);
        std::fs::remove_dir_all(&st.data_dir).unwrap();
    }

    #[test]
    fn builder_results_with_a_utf8_byte_order_mark_are_read() {
        // Windows PowerShell 5.1 (Alibre, Solid Edge builders) writes UTF-8 with a BOM.
        use super::builder::read_run;
        let rows = serde_json::json!([{"id": "P01a", "status": "ok", "app": "Alibre Design", "version": "28.1.1.28227", "builder": "2026.11.23.4"}]).to_string();
        let mut bom = b"\xEF\xBB\xBF".to_vec();
        bom.extend_from_slice(rows.as_bytes());
        let run = read_run(&bom, None, None, None, None).unwrap();
        assert_eq!(run.rows.len(), 1);
        // Alibre's full build number names release 28.
        assert_eq!(run.app.kind, crate::steps::Kind::Alibre);
        assert_eq!(run.app.year, Some(28));
        assert!(read_run(b"\xEF\xBB\xBF", None, None, None, None).is_err());
    }

    #[test]
    fn builder_app_version_ignores_fragments_in_later_log_lines() {
        use super::builder::read_run;
        let sw = builder_results(&[("P01a", "ok")]);
        let setup = "2026-11-22 09:53:53 builder=2026.11.22.6 recipe=setup step=Fixture Builder 2026.11.22.6 Erl=0 Err.Number=0 Err.Description=SolidWorks revision 34.4.0; output folder <path>\n";
        let later = "2026-11-22 09:54:30 builder=2026.11.22.6 recipe=P04e step=P04e: GetPoint Erl=284 Err.Number=5 Err.Description=Variable fillet cannot be built on this SolidWorks revision (the routes were tried)\n";
        // The .6 and .7 style: the setup line ends the version with ';', a later line has a fragment.
        let log = format!("{setup}{later}");
        let run = read_run(sw.as_bytes(), Some(&log), None, None, None).unwrap();
        assert_eq!(run.app_version, "2026 build 4-0");
        // The .5 style: the version is followed by a space, and no later line.
        let run = read_run(
            sw.as_bytes(),
            Some("builder=2026.11.22.5 recipe=setup step=Fixture Builder 2026.11.22.5 Err.Description=SolidWorks revision 34.4.0 output folder x\n"),
            None,
            None,
            None,
        )
        .unwrap();
        assert_eq!(run.app_version, "2026 build 4-0");
        // Rows without a build: the log's setup line gives the revision, in both log styles.
        let bare = serde_json::json!([{"id": "P01a", "status": "ok", "app": "SolidWorks", "version": "2026"}]).to_string();
        let run = read_run(bare.as_bytes(), Some(&log), None, None, None).unwrap();
        assert_eq!(run.app_version, "34.4.0");
        let run = read_run(bare.as_bytes(), Some("builder=2026.11.22.5 recipe=setup Err.Description=SolidWorks revision 34.4.0 output folder x\n"), None, None, None).unwrap();
        assert_eq!(run.app_version, "34.4.0");
        let run = read_run(bare.as_bytes(), Some(later), None, None, None).unwrap();
        assert_eq!(run.app_version, "2026");
        // No usable setup line: the rows' year and build, never "(the".
        let run = read_run(sw.as_bytes(), Some(later), None, None, None).unwrap();
        assert_eq!(run.app_version, "2026 build 4-0");
    }

    #[test]
    fn builder_runs_name_their_flow_builder_and_app_version() {
        use super::builder::read_run;
        let sw = builder_results(&[("P01a", "ok"), ("P02a", "failed")]);
        let run = read_run(sw.as_bytes(), Some(BUILDER_LOG), None, None, None).unwrap();
        assert_eq!(run.app.key(), "solidworks-2026");
        assert_eq!(
            (run.builder.as_str(), run.app_version.as_str()),
            ("2026.11.21.2", "2026 build 4-0")
        );
        assert_eq!((run.count("ok"), run.count("failed")), (1, 1));
        // A first-round log without those lines: the year and build stand in, and the operator's
        // values win.
        let run = read_run(
            sw.as_bytes(),
            Some("recipe=P02a failed\n"),
            None,
            None,
            None,
        )
        .unwrap();
        assert_eq!(
            (run.builder.as_str(), run.app_version.as_str()),
            ("unknown", "2026 build 4-0")
        );
        let run = read_run(
            sw.as_bytes(),
            None,
            Some("solidworks-2025"),
            Some("2026.11.21.1"),
            Some("34.4.0"),
        )
        .unwrap();
        assert_eq!(
            (
                run.app.key().as_str(),
                run.builder.as_str(),
                run.app_version.as_str()
            ),
            ("solidworks-2025", "2026.11.21.1", "34.4.0")
        );
        for (app, version, flow) in [
            ("Solid Edge", "2026", "solidedge-2026"),
            ("Inventor", "2027", "inventor-2027"),
            ("Fusion", "", "fusion"),
        ] {
            let rows = format!(
                r#"[{{"id":"P01a","status":"ok","app":"{app}","version":"{version}","builder":"9.9"}}]"#
            );
            let run = read_run(rows.as_bytes(), None, None, None, None).unwrap();
            assert_eq!(run.app.key(), flow);
            assert_eq!(run.builder, "9.9");
        }
        assert!(read_run(
            br#"[{"id":"P01a","status":"ok","app":"SolidWorks","version":"1999"}]"#,
            None,
            None,
            None,
            None
        )
        .is_err());
        assert!(read_run(sw.as_bytes(), None, None, Some("bad\nline"), None).is_err());
        // Names from Windows zips use backslashes; only the base name is kept.
        assert_eq!(
            super::builder::base_name("SolidWorks-2026-4-0\\P04a.SLDPRT").as_deref(),
            Some("P04a.SLDPRT")
        );
        assert_eq!(
            super::builder::base_name("run/P04a.step").as_deref(),
            Some("P04a.step")
        );
        assert_eq!(super::builder::base_name("run/.hidden"), None);
    }

    async fn zip_upload(st: &Arc<AppState>, zip: Vec<u8>, fields: &[(&str, &str)]) -> Response {
        let mut body = b"--pairs-boundary\r\nContent-Disposition: form-data; name=\"native\"; filename=\"designs.zip\"\r\n\r\n".to_vec();
        body.extend(zip);
        body.extend(b"\r\n");
        for (name, content) in fields {
            body.extend(format!("--pairs-boundary\r\nContent-Disposition: form-data; name=\"{name}\"\r\n\r\n{content}\r\n").into_bytes());
        }
        body.extend(b"--pairs-boundary--\r\n");
        pair_call(
            st,
            "POST",
            "/api/bot/pairs",
            Some("bot-secret"),
            "multipart/form-data; boundary=pairs-boundary",
            axum::body::Body::from(body),
        )
        .await
    }
    fn f3d(n: &str) -> Vec<u8> {
        format!(r#"{{"format":"f3d","version":"2026","n":"{n}"}}"#).into_bytes()
    }
    fn step_of(n: &str) -> Vec<u8> {
        format!(r#"{{"format":"step","n":"{n}"}}"#).into_bytes()
    }
    fn pair_cell<T: rusqlite::types::FromSql>(st: &AppState, sql: &str, id: i64) -> T {
        st.conn()
            .unwrap()
            .query_row(sql, [id], |r| r.get(0))
            .unwrap()
    }
    fn listed(body: &serde_json::Value) -> Vec<i64> {
        let mut ids: Vec<i64> = body["pairs"]
            .as_array()
            .unwrap()
            .iter()
            .map(|p| p["id"].as_i64().unwrap())
            .collect();
        ids.sort_unstable();
        ids
    }
    const DISCORD: [(&str, &str); 3] = [
        ("discord_user_id", "423456789012345678"),
        ("consent", "cc0"),
        ("note", "a folder of my designs"),
    ];

    #[tokio::test]
    async fn zip_of_several_designs_becomes_one_pair_per_design() {
        let st = pair_state();
        let (a, b, c) = (f3d("a"), f3d("b"), f3d("c"));
        let step = step_of("a");
        let zip = bundle_zip(&[
            ("mine/a.f3d", &a),
            ("mine/a.step", &step),
            ("mine/b.f3d", &b),
            ("other/c.f3d", &c),
            ("mine/notes.txt", b"hello"),
        ]);
        let r = zip_upload(&st, zip, &DISCORD).await;
        assert_eq!(r.status(), StatusCode::CREATED);
        let reply = pair_json(r).await;
        let parent = reply["id"].as_i64().unwrap();
        let kids: Vec<i64> = reply["split_into"]
            .as_array()
            .unwrap()
            .iter()
            .map(|v| v.as_i64().unwrap())
            .collect();
        assert_eq!(kids.len(), 3);
        // The zip's own pair is finished, linked to, and out of every list and count.
        assert_eq!(reply["status"], "unknown");
        assert_eq!(
            pair_cell::<i64>(&st, "SELECT expanded FROM pairs WHERE id=?1", parent),
            3
        );
        assert!(
            pair_cell::<String>(&st, "SELECT reason FROM pairs WHERE id=?1", parent)
                .contains("split into 3 design pairs")
        );
        let mut steps = 0;
        for kid in &kids {
            assert_eq!(
                pair_cell::<i64>(&st, "SELECT parent_pair_id FROM pairs WHERE id=?1", *kid),
                parent
            );
            assert_eq!(
                pair_cell::<String>(&st, "SELECT consent FROM pairs WHERE id=?1", *kid),
                "cc0"
            );
            assert_eq!(
                pair_cell::<String>(&st, "SELECT note FROM pairs WHERE id=?1", *kid),
                "a folder of my designs"
            );
            assert_eq!(
                pair_cell::<String>(&st, "SELECT discord_user_id FROM pairs WHERE id=?1", *kid),
                "423456789012345678"
            );
            assert_eq!(
                pair_cell::<String>(&st, "SELECT source FROM pairs WHERE id=?1", *kid),
                "discord"
            );
            assert_eq!(
                pair_cell::<String>(&st, "SELECT program FROM pairs WHERE id=?1", *kid),
                "Fusion"
            );
            let dir = st.data_dir.join("pairs").join(kid.to_string());
            assert!(dir.join("native.f3d").is_file());
            if dir.join("step.step").is_file() {
                steps += 1;
            }
        }
        // Only the design with a STEP of the same name got it.
        assert_eq!(steps, 1);
        let body =
            pair_json(bot_call(&st, "/api/check/pairs", Some("check-secret"), None).await).await;
        let mut expect = kids.clone();
        expect.sort_unstable();
        assert_eq!(listed(&body), expect);
        // Sending the same zip again splits nothing twice.
        let zip = bundle_zip(&[("a.f3d", &a), ("b.f3d", &b)]);
        let r = zip_upload(&st, zip, &DISCORD).await;
        assert_eq!(r.status(), StatusCode::CREATED);
        let again = pair_json(r).await;
        assert_eq!(again["status"], "unknown");
        assert!(again["reason"]
            .as_str()
            .unwrap_or_default()
            .contains("already submitted"));
        std::fs::remove_dir_all(&st.data_dir).unwrap();
    }

    #[tokio::test]
    async fn zip_split_counts_every_design_against_the_daily_cap() {
        let st = pair_state();
        // A new contributor may send 10 pairs a day; 11 designs in one zip is too many.
        let files: Vec<(String, Vec<u8>)> = (0..11)
            .map(|i| (format!("d{i}.f3d"), f3d(&format!("cap{i}"))))
            .collect();
        let refs: Vec<(&str, &[u8])> = files
            .iter()
            .map(|(n, d)| (n.as_str(), d.as_slice()))
            .collect();
        let r = zip_upload(&st, bundle_zip(&refs), &DISCORD).await;
        assert_eq!(r.status(), StatusCode::TOO_MANY_REQUESTS);
        assert_eq!(
            st.conn()
                .unwrap()
                .query_row("SELECT COUNT(*) FROM pairs", [], |r| r.get::<_, i64>(0))
                .unwrap(),
            0
        );
        let r = zip_upload(&st, bundle_zip(&refs[..8]), &DISCORD).await;
        assert_eq!(r.status(), StatusCode::CREATED);
        // 8 used: two more fit, three do not.
        let more: Vec<(String, Vec<u8>)> = (0..3)
            .map(|i| (format!("e{i}.f3d"), f3d(&format!("more{i}"))))
            .collect();
        let refs: Vec<(&str, &[u8])> = more
            .iter()
            .map(|(n, d)| (n.as_str(), d.as_slice()))
            .collect();
        let r = zip_upload(&st, bundle_zip(&refs), &DISCORD).await;
        assert_eq!(r.status(), StatusCode::TOO_MANY_REQUESTS);
        let r = zip_upload(&st, bundle_zip(&refs[..2]), &DISCORD).await;
        assert_eq!(r.status(), StatusCode::CREATED);
        std::fs::remove_dir_all(&st.data_dir).unwrap();
    }

    #[tokio::test]
    async fn zip_with_one_design_is_unchanged_and_one_without_ends_with_a_reason() {
        let st = pair_state();
        let one = f3d("solo");
        let r = zip_upload(
            &st,
            bundle_zip(&[("solo.f3d", &one), ("readme.txt", b"hi")]),
            &DISCORD,
        )
        .await;
        assert_eq!(r.status(), StatusCode::CREATED);
        let reply = pair_json(r).await;
        assert_eq!(reply["status"], "new");
        assert!(reply.get("split_into").is_none());
        let id = reply["id"].as_i64().unwrap();
        assert!(
            pair_cell::<Option<i64>>(&st, "SELECT expanded FROM pairs WHERE id=?1", id).is_none()
        );
        assert_eq!(
            pair_cell::<i64>(
                &st,
                "SELECT COUNT(*) FROM pairs WHERE parent_pair_id=?1",
                id
            ),
            0
        );
        // Nothing but documents and pictures: finished at once, with the reason.
        let r = zip_upload(
            &st,
            bundle_zip(&[("readme.txt", b"hi"), ("pic.png", b"png")]),
            &DISCORD,
        )
        .await;
        assert_eq!(r.status(), StatusCode::CREATED);
        let reply = pair_json(r).await;
        assert_eq!(reply["status"], "unknown");
        let reason = pair_cell::<String>(
            &st,
            "SELECT reason FROM pairs WHERE id=?1",
            reply["id"].as_i64().unwrap(),
        );
        assert!(reason.contains("no CAD design"), "{reason}");
        // A zip that cannot be opened is finished the same way.
        let mut broken = bundle_zip(&[("a.f3d", &f3d("x")), ("b.f3d", &f3d("y"))]);
        broken.truncate(broken.len() - 30);
        let r = zip_upload(&st, broken, &DISCORD).await;
        assert_eq!(r.status(), StatusCode::CREATED);
        let reply = pair_json(r).await;
        assert_eq!(reply["status"], "unknown");
        let reason = pair_cell::<String>(
            &st,
            "SELECT reason FROM pairs WHERE id=?1",
            reply["id"].as_i64().unwrap(),
        );
        assert!(reason.contains("not split"), "{reason}");
        std::fs::remove_dir_all(&st.data_dir).unwrap();
    }

    #[tokio::test]
    async fn checker_list_marks_a_new_pair_it_would_leave_out() {
        let st = pair_state();
        let day = 86400;
        let now = db::now();
        let seed = |id: i64, ext: &str, created: i64| {
            st.conn().unwrap().execute(
                "INSERT INTO pairs(id,discord_user_id,source,program,native_ext,native_sha256,native_size,consent,status,note,created,updated) VALUES(?1,'423456789012345678','discord','unknown format',?2,?3,6,'private','new','',?4,?4)",
                rusqlite::params![id, ext, format!("h{id}"), created],
            ).unwrap();
        };
        seed(1, "txt", now - 8 * day); // a note nobody took in
        seed(2, "txt", now - 60); // a fresh note: may still attach to a design
        seed(3, "zip", now - 2 * 3600); // a zip nothing split
        seed(4, "zip", now - 60); // a fresh zip: the checker may still take it
        seed(5, "ipt", now - day); // an ordinary design
        st.conn().unwrap().execute("INSERT INTO pair_files(pair_id,role,seq,name,ext,sha256,size) VALUES(5,'sheet',0,'s.dxf','dxf','x',1)", []).unwrap();
        let body =
            pair_json(bot_call(&st, "/api/check/pairs", Some("check-secret"), None).await).await;
        assert_eq!(listed(&body), vec![4]);
        let state = |id: i64| {
            st.conn()
                .unwrap()
                .query_row(
                    "SELECT status,COALESCE(reason,'') FROM pairs WHERE id=?1",
                    [id],
                    |r| Ok((r.get::<_, String>(0)?, r.get::<_, String>(1)?)),
                )
                .unwrap()
        };
        assert_eq!(state(1).0, "unknown");
        assert!(state(1).1.contains("note or supplementary file"));
        assert_eq!(state(2).0, "new");
        assert_eq!(state(3).0, "unknown");
        assert!(state(3).1.contains("expand-zip-pair"));
        assert_eq!(state(4).0, "new");
        // A drawing is checked by hand: it stays new, but says why.
        assert_eq!(state(5), ("new".into(), "drawing, checked by hand".into()));
        std::fs::remove_dir_all(&st.data_dir).unwrap();
    }

    #[tokio::test]
    async fn expand_zip_pair_splits_a_stored_zip_pair() {
        let st = pair_state();
        let (a, b) = (f3d("ra"), f3d("rb"));
        let zip = bundle_zip(&[("ra.f3d", &a), ("rb.f3d", &b), ("ra.step", &step_of("ra"))]);
        let seed = |id: i64, zip: &[u8]| {
            let dir = st.data_dir.join("pairs").join(id.to_string());
            std::fs::create_dir_all(&dir).unwrap();
            std::fs::write(dir.join("native.zip"), zip).unwrap();
            st.conn().unwrap().execute(
                "INSERT INTO pairs(id,discord_user_id,source,program,native_ext,native_sha256,native_size,consent,status,note,created,updated) VALUES(?1,'423456789012345678','discord','unknown','zip',?2,?3,'cc0','new','from discord',?1,?1)",
                rusqlite::params![id, format!("zip{id}"), zip.len() as i64],
            ).unwrap();
        };
        seed(316, &zip);
        seed(317, &bundle_zip(&[("only.f3d", &f3d("only"))]));
        seed(318, &bundle_zip(&[("readme.txt", b"nothing")]));
        let c = |id| crate::pairs::expand_existing(&st, id, false);
        // A dry run changes nothing.
        let line = crate::pairs::expand_existing(&st, 316, true).unwrap();
        assert_eq!(line, "pair #316: would be split into 2 design pairs");
        assert_eq!(
            pair_cell::<i64>(&st, "SELECT COUNT(*) FROM pairs WHERE id>=?1", 319),
            0
        );
        let line = c(316).unwrap();
        assert!(
            line.starts_with("pair #316: split into 2 design pairs"),
            "{line}"
        );
        assert_eq!(
            pair_cell::<String>(&st, "SELECT status FROM pairs WHERE id=?1", 316),
            "unknown"
        );
        let kids: Vec<i64> = st
            .conn()
            .unwrap()
            .prepare("SELECT id FROM pairs WHERE parent_pair_id=316 ORDER BY id")
            .unwrap()
            .query_map([], |r| r.get(0))
            .unwrap()
            .collect::<Result<_, _>>()
            .unwrap();
        assert_eq!(kids.len(), 2);
        for kid in &kids {
            assert_eq!(
                pair_cell::<String>(&st, "SELECT consent FROM pairs WHERE id=?1", *kid),
                "cc0"
            );
            assert_eq!(
                pair_cell::<String>(&st, "SELECT note FROM pairs WHERE id=?1", *kid),
                "from discord"
            );
            assert_eq!(
                pair_cell::<String>(&st, "SELECT status FROM pairs WHERE id=?1", *kid),
                "new"
            );
        }
        let body =
            pair_json(bot_call(&st, "/api/check/pairs", Some("check-secret"), None).await).await;
        assert!(listed(&body)
            .iter()
            .all(|id| kids.contains(id) || *id >= 317));
        assert!(!listed(&body).contains(&316));
        assert!(c(316).unwrap_err().contains("already split"));
        assert!(c(317).unwrap().contains("holds one design, left as it is"));
        assert!(c(318).unwrap().contains("ended as unknown"));
        assert_eq!(
            pair_cell::<String>(&st, "SELECT status FROM pairs WHERE id=?1", 318),
            "unknown"
        );
        assert!(c(9999).unwrap_err().contains("does not exist"));
        seed(400, b"not a zip");
        st.conn()
            .unwrap()
            .execute("UPDATE pairs SET native_ext='ipt' WHERE id=400", [])
            .unwrap();
        assert!(c(400).unwrap_err().contains("not a zip"));
        std::fs::remove_dir_all(&st.data_dir).unwrap();
    }

    #[tokio::test]
    async fn refile_moves_builder_pairs_into_fixtures_and_out_of_every_submission_count() {
        let st = pair_state();
        let discord = [
            ("discord_user_id", "423456789012345678"),
            ("discord_username", "f15sim_like"),
        ];
        let mut ids = Vec::new();
        for (name, consent) in [
            ("P01a.SLDPRT", "private"),
            ("P01b.SLDPRT", "cc0"),
            ("Bracket.SLDPRT", "private"),
        ] {
            let stem = name.split('.').next().unwrap();
            let r = pair_upload(
                &st,
                &[
                    (
                        "native",
                        name,
                        &format!(r#"{{"format":"sldprt","version":"2026","n":"{stem}"}}"#),
                    ),
                    (
                        "step",
                        &format!("{stem}.step"),
                        &format!(r#"{{"format":"step","n":"{stem}"}}"#),
                    ),
                ],
                &[discord[0], discord[1], ("consent", consent)],
            )
            .await;
            assert_eq!(r.status(), StatusCode::CREATED);
            ids.push(pair_json(r).await["id"].as_i64().unwrap());
        }
        let c = st.conn().unwrap();
        assert_eq!(db::leaderboard_designs(&c).unwrap().len(), 3);
        assert_eq!(db::progress_pairs(&c).unwrap().len(), 3);
        drop(c);
        let checker = |st: Arc<AppState>| async move {
            pair_json(bot_call(&st, "/api/check/pairs", Some("check-secret"), None).await).await
                ["pairs"]
                .as_array()
                .unwrap()
                .len()
        };
        assert_eq!(checker(st.clone()).await, 3);
        let results_dir = st.data_dir.join("run");
        std::fs::create_dir(&results_dir).unwrap();
        let results = builder_results(&[("P01a", "ok"), ("P01b", "ok"), ("P02a", "failed")]);
        std::fs::write(results_dir.join("results.json"), &results).unwrap();
        std::fs::write(
            results_dir.join("FixtureBuilder.log"),
            "recipe=P02a failed\n",
        )
        .unwrap();
        let results_path = results_dir.join("results.json");
        let log_path = results_dir.join("FixtureBuilder.log");
        let args = RefileArgs {
            flow: Some("solidworks-2026"),
            builder: Some("2026.11.21.1"),
            app_version: Some("34.4.0"),
            results: Some(&results_path),
            log: Some(&log_path),
            booklet: None,
            dry_run: true,
        };
        let dry = refile_pairs(&st, &ids, &args).await.unwrap().join("\n");
        assert!(
            dry.contains(&format!(
                "pair #{} (P01b.SLDPRT, cc0, with STEP): would be refiled",
                ids[1]
            )),
            "{dry}"
        );
        assert!(dry.contains("would stay a submission"), "{dry}");
        assert_eq!(count(&st, "SELECT COUNT(*) FROM builder_batches"), 0);
        assert_eq!(
            count(&st, "SELECT COUNT(*) FROM pairs WHERE refiled IS NOT NULL"),
            0
        );
        let args = RefileArgs {
            dry_run: false,
            ..args
        };
        let lines = refile_pairs(&st, &ids, &args).await.unwrap();
        let text = lines.join("\n");
        assert!(
            text.contains(&format!(
                "pair #{} (P01a.SLDPRT): refiled as solidworks-2026:P01a",
                ids[0]
            )),
            "{text}"
        );
        assert!(
            text.contains(&format!(
                "pair #{} (Bracket.SLDPRT): not a built recipe file",
                ids[2]
            )),
            "{text}"
        );
        let c = st.conn().unwrap();
        let refiled: Vec<Option<String>> = ids
            .iter()
            .map(|id| {
                c.query_row("SELECT refiled FROM pairs WHERE id=?1", [id], |r| r.get(0))
                    .unwrap()
            })
            .collect();
        assert!(refiled[0]
            .as_deref()
            .unwrap()
            .starts_with("fixture batch 1: solidworks-2026:P01a upload "));
        assert!(refiled[1].is_some());
        assert_eq!(refiled[2], None);
        // Only the real submission still counts: leaderboard, progress, checkers, owner queue.
        assert_eq!(db::leaderboard_designs(&c).unwrap().len(), 1);
        assert_eq!(db::progress_pairs(&c).unwrap().len(), 1);
        let v = builder::volunteer_for_discord(&c, "423456789012345678", None).unwrap();
        assert_eq!(v.apps, "solidworks-2026");
        let uploads = db::uploads_for(&c, v.id).unwrap();
        assert_eq!(uploads.len(), 2);
        // Each keeps the consent its pair was sent with, and its STEP.
        assert_eq!(
            (uploads[0].consent.as_str(), uploads[1].consent.as_str()),
            ("private", "cc0")
        );
        assert!(uploads[1]
            .consent_note
            .as_deref()
            .unwrap()
            .contains(&format!("pair #{}", ids[1])));
        assert_eq!(uploads[0].app_version.as_deref(), Some("34.4.0"));
        assert!(st
            .data_dir
            .join(&uploads[0].stored_path)
            .with_extension("step")
            .is_file());
        let (via, builder_version, origin): (String, String, String) = c
            .query_row("SELECT via,builder,origin FROM builder_batches", [], |r| {
                Ok((r.get(0)?, r.get(1)?, r.get(2)?))
            })
            .unwrap();
        assert_eq!(
            (via.as_str(), builder_version.as_str()),
            ("refile", "2026.11.21.1")
        );
        assert_eq!(origin, format!("pairs {},{},{}", ids[0], ids[1], ids[2]));
        let logged: i64 = c
            .query_row(
                "SELECT COUNT(*) FROM events WHERE volunteer_id=?1 AND kind='refiled'",
                [v.id],
                |r| r.get(0),
            )
            .unwrap();
        assert_eq!(logged, 1);
        drop(c);
        assert_eq!(checker(st.clone()).await, 1);
        let listed = pair_json(
            bot_call(
                &st,
                &format!("/api/bot/pairs/{}", ids[0]),
                Some("bot-secret"),
                None,
            )
            .await,
        )
        .await;
        assert!(listed["refiled"]
            .as_str()
            .unwrap()
            .starts_with("fixture batch 1"));
        // Refiling one again is refused, and changes nothing.
        let err = refile_pairs(&st, &ids[..1], &args).await.unwrap_err();
        assert!(err.contains("already refiled"), "{err}");
        assert_eq!(count(&st, "SELECT COUNT(*) FROM builder_batches"), 1);
        std::fs::remove_dir_all(&st.data_dir).unwrap();
    }

    #[test]
    fn solidedge_and_alibre_pages_focus_plans_and_scoreboard() {
        let st = bot_state(None);
        let content = st.content();
        for (main, other, kind, variable, asm_tool, volume_tool) in [
            (
                "solidedge-2026",
                "solidedge-2019",
                Kind::SolidEdge,
                "Variable Table",
                "Assembly relationships",
                "Inspect, Physical Properties",
            ),
            (
                "alibre-28",
                "alibre-23",
                Kind::Alibre,
                "Equation Editor",
                "Assembly constraints",
                "Tools, Physical Properties",
            ),
        ] {
            let v = bot_volunteer(&st, kind.key(), None, &format!("{main},{other}"));
            let c = st.conn().unwrap();
            db::set_setting(&c, &format!("focus_{}", v.id), "P14,A08,A09,S08").unwrap();
            let p = progress(&c, &content, &v).unwrap();
            let app = App::from_key(main).unwrap();
            assert_eq!(p.next_after(app, None).unwrap().file_id(), "P14a");
            assert!(priority_panel(&p, &v).contains("For you"));
            for (id, tool) in [
                ("P12a", variable),
                ("S01a", "Tab"),
                ("A02a", asm_tool),
                ("A08a", "Configurations"),
            ] {
                let step = Step::parse(&format!("{main}:{id}")).unwrap();
                let (_, items) = step_items(&p, &step, "fixtures");
                let text = items.join(" ");
                let tool = if kind == Kind::SolidEdge && id == "A08a" {
                    "Alternate Assemblies"
                } else {
                    tool
                };
                assert!(
                    text.contains(tool) && text.contains(&step.file_name(1)),
                    "{text}"
                );
            }
            let html = apps_page(&v, "");
            assert!(html.contains(&app.label()));
            assert!(html.contains(&format!("placeholder=\"e.g. {}\"", app.label())));
            assert!(
                html.find(&format!("name=\"{main}\"")).unwrap()
                    < html.find(&format!("name=\"{other}\"")).unwrap()
            );
            assert!(expect_line(
                Some(&Expect {
                    volume: Some(6000.0),
                    ..Default::default()
                }),
                kind
            )
            .unwrap()
            .contains(volume_tool));
            let plan = Plan {
                main: main.into(),
                core: vec!["P01a".into(), "S01a".into(), "A01a".into()],
            };
            assert_eq!(Plan::parse(&plan.store()), Some(plan.clone()));
            db::set_setting(&c, &format!("plan_{}", v.id), &plan.store()).unwrap();
            let p = progress(&c, &content, &v).unwrap();
            let other_app = App::from_key(other).unwrap();
            assert!(p.app_wanted(app).len() > 50);
            assert_eq!(p.app_wanted(other_app).len(), 3);
            assert!(plan_panel(&p, &v)
                .unwrap()
                .contains(&format!("First, all of {}", app.label())));
            fake_upload(&c, v.id, &format!("{main}:P01a"));
            for id in ["P01a", "S01a", "A01a"] {
                fake_upload(&c, v.id, &format!("{other}:{id}"));
            }
            let p = progress(&c, &content, &v).unwrap();
            assert!(p.next_after(other_app, None).is_none());
            let data = coverage_data(&c, &content.booklet).unwrap();
            let program = data
                .scoreboard
                .programs
                .iter()
                .find(|p| p.program == kind.label())
                .unwrap();
            assert_eq!(program.versions.len(), 2);
            assert!(program
                .versions
                .iter()
                .any(|v| v.label == app.label() && v.counts.checked == 1));
            assert!(program
                .versions
                .iter()
                .any(|v| v.label == other_app.label() && v.counts.checked == 3));
        }
    }

    #[tokio::test]
    async fn solidedge_and_alibre_imports_keep_kind_and_ignore_extension_case() {
        let mut st = bot_state(None);
        let dir = std::env::temp_dir().join(format!("fx-se-al-{:032x}", rand::random::<u128>()));
        std::fs::create_dir(&dir).unwrap();
        Arc::get_mut(&mut st).unwrap().data_dir = dir.join("data");
        let v = bot_volunteer(
            &st,
            "se-al-import",
            None,
            "creo-13,solidedge-2026,alibre-28",
        );
        for name in [
            "P01a.PAR",
            "S01a.psm",
            "A01a.AsM",
            "P01a.ad_prt",
            "S01a.Ad_SmP",
            "A01a.AD_ASM",
        ] {
            std::fs::write(dir.join(name), name.as_bytes()).unwrap();
        }
        for (key, accept, name) in [
            ("alibre-28:P01a", "", "P01a.AD_PRT"),
            ("alibre-28:S01a", "", "S01a.AD_SMP"),
            ("solidedge-2026:P01a", ".par", "P01a.par"),
            ("solidedge-2026:S01a", ".psm", "S01a.psm"),
        ] {
            let response = vol_step(State(st.clone()), Path((v.token.clone(), key.into())))
                .await
                .unwrap();
            assert_eq!(response.status(), StatusCode::OK);
            let html = axum::body::to_bytes(response.into_body(), usize::MAX)
                .await
                .unwrap();
            let html = String::from_utf8(html.to_vec()).unwrap();
            assert!(
                html.contains(&format!("id=\"cad-file\" accept=\"{accept}\"")),
                "{key}"
            );
            assert!(html.contains(name));
        }
        let version = st.content().booklet.version.clone();
        let err = import_folder(&st, &v, &dir, &version, None, None)
            .await
            .unwrap_err();
        assert!(err.contains(".asm") && err.contains("--flow"));
        assert!(db::uploads_for(&st.conn().unwrap(), v.id)
            .unwrap()
            .is_empty());
        for (flow, label) in [
            ("solidedge-2026", "Solid Edge"),
            ("alibre-28", "Alibre Design"),
        ] {
            import_folder(&st, &v, &dir, &version, None, Some(flow))
                .await
                .unwrap();
            let uploads = db::uploads_for(&st.conn().unwrap(), v.id).unwrap();
            let ours: Vec<_> = uploads
                .iter()
                .filter(|u| u.step.starts_with(flow))
                .collect();
            assert_eq!(ours.len(), 3);
            for u in ours {
                assert_eq!(u.verdict, "unchecked");
                assert!(u
                    .outcome
                    .contains(&format!("We check {label} files by hand")));
                let step = Step::parse(&u.step).unwrap();
                assert!(step
                    .extensions()
                    .contains(&ext_of(&u.original_name).as_str()));
                assert!(same_name(&u.original_name, &step.file_name(1)));
            }
            assert!(uploads.iter().all(|u| !u.step.starts_with("creo")));
        }
        assert!(!st.data_dir.join("work").exists());
        std::fs::remove_dir_all(dir).unwrap();
    }

    #[test]
    fn creo_save_numbers_are_not_extensions() {
        assert_eq!(ext_of("p01a.prt.3"), "prt");
        assert_eq!(ext_of("A02a.ASM.12"), "asm");
        assert_eq!(ext_of("P01a.ipt"), "ipt");
        assert_eq!(ext_of("notes.txt.2"), "2");
        assert!(same_name("p01a-v2.prt.4", "P01a-v2.prt"));
        assert!(!same_name("p01a.prt.4", "P01a-v2.prt"));
        let names: Vec<String> = [
            "p01a.prt.1",
            "p01a.prt.3",
            "p01a.prt.2",
            "p03a.prt.7",
            "p03a-v2.prt.1",
        ]
        .iter()
        .map(|s| s.to_string())
        .collect();
        let m = import_names(names.iter());
        assert_eq!(m["p01a.prt"], "p01a.prt.3", "the newest save");
        assert_eq!(
            m["p03a.prt"], "p03a-v2.prt.1",
            "a redo beats any save of the first file"
        );
    }

    #[test]
    fn the_step_page_says_what_the_check_compares() {
        let e = Expect {
            volume: Some(5607.3),
            bbox: Some([
                [Some(-20.0), Some(-15.0), Some(0.0)],
                [Some(20.0), Some(15.0), None],
            ]),
            flat: Some([116.95, 76.95]),
            ..Default::default()
        };
        let line = expect_line(Some(&e), Kind::Inventor).expect("line");
        assert!(line.contains("volume 5607.3 mm³ (iProperties, Physical tab)"));
        assert!(line.contains("x −20 to 20, y −15 to 15, z from 0"));
        assert!(line.contains(", and the flat pattern measures 116.95 × 76.95"));
        let manual = Expect {
            manual: Some("by hand".into()),
            ..Default::default()
        };
        assert!(expect_line(Some(&manual), Kind::Inventor).is_none());
        assert!(expect_line(None, Kind::Fusion).is_none());
    }

    #[test]
    fn solidworks_rows_name_their_recipes() {
        assert_eq!(
            row_ids("Hole command (P03, P07, P08)"),
            ["P03", "P07", "P08"]
        );
        assert_eq!(
            row_ids("Mate · Flush · Angle (A02–A04)"),
            ["A02", "A03", "A04"]
        );
        assert_eq!(row_ids("Height datum · bend position (S02d/e)"), ["S02"]);
        assert!(row_ids("Extrude · Revolve · Sweep · Loft").is_empty());
    }

    fn fake_upload(c: &Connection, vid: i64, step: &str) {
        let u = db::NewUpload {
            volunteer_id: vid,
            step,
            original_name: "x",
            stored_path: "x",
            sha256: "x",
            size: 1,
            verdict: "match",
            outcome: "{}",
            note: None,
            booklet: "v1.2",
            app_version: None,
            rev: 1,
        };
        assert!(db::insert_upload(c, &u).is_ok());
    }

    #[tokio::test]
    async fn upload_consent_label_and_dataset_follow_the_individual_file() {
        let st = bot_state(None);
        let v = bot_volunteer(&st, "releaser", None, "inventor-2025");
        {
            let c = st.conn().unwrap();
            fake_upload(&c, v.id, "inventor-2025:P01a");
            fake_upload(&c, v.id, "inventor-2025:P01b");
            c.execute("UPDATE uploads SET outcome=?1", [r#"{"verdict":"match","summary":"Matches","notes":[],"measured":null,"internal":""}"#]).unwrap();
            // The release shows once the privacy scan finished clean.
            c.execute("UPDATE uploads SET privacy_scan=1", []).unwrap();
        }
        let label = "CC0: you released this file publicly";
        for consent in ["private", "cc0", "private"] {
            st.conn()
                .unwrap()
                .execute("UPDATE uploads SET consent=?1 WHERE id=1", [consent])
                .unwrap();
            for (step, released) in [("P01a", consent == "cc0"), ("P01b", false)] {
                let response = vol_step(
                    State(st.clone()),
                    Path((v.token.clone(), format!("inventor-2025:{step}"))),
                )
                .await
                .unwrap();
                assert_eq!(response.status(), StatusCode::OK);
                let bytes = axum::body::to_bytes(response.into_body(), usize::MAX)
                    .await
                    .unwrap();
                let html = String::from_utf8(bytes.to_vec()).unwrap();
                assert_eq!(html.contains(label), released, "{step} {consent}");
            }
            let c = st.conn().unwrap();
            let rows = dataset(&c, &st.content(), &st.data_dir, Some(v.id)).unwrap();
            assert_eq!(rows[0]["consent"], consent);
            assert_eq!(rows[1]["consent"], "private");
            let u = db::upload(&c, 1).unwrap().unwrap();
            assert_eq!(upload_consent_label(&u).contains("CC0"), consent == "cc0");
        }
    }

    #[test]
    fn stored_paths_become_relative_so_the_data_folder_can_move() {
        let c = db::open(std::path::Path::new(":memory:")).unwrap();
        db::create_volunteer(&c, "m", &"2".repeat(64)).unwrap();
        let v = db::volunteer_by_handle(&c, "m").unwrap().unwrap();
        for path in [
            "/srv/fx/data/uploads/m/1-a-P01a.ipt",
            "/old/box/data/uploads/m/2-b-P01b.ipt",
            "data/uploads/m/3-c-P02a.ipt",
            "uploads/m/4-d-P02b.ipt",
        ] {
            let u = db::NewUpload {
                volunteer_id: v.id,
                step: "inventor:P01a",
                original_name: "P01a.ipt",
                stored_path: path,
                sha256: "0",
                size: 1,
                verdict: "match",
                outcome: "{}",
                note: None,
                booklet: "1.8",
                app_version: None,
                rev: 1,
            };
            db::insert_upload(&c, &u).unwrap();
        }
        assert_eq!(
            db::relocate_paths(&c, std::path::Path::new("/srv/fx/data")).unwrap(),
            3
        );
        let paths: Vec<String> = db::uploads_for(&c, v.id)
            .unwrap()
            .into_iter()
            .map(|u| u.stored_path)
            .collect();
        assert_eq!(
            paths,
            [
                "uploads/m/1-a-P01a.ipt",
                "uploads/m/2-b-P01b.ipt",
                "uploads/m/3-c-P02a.ipt",
                "uploads/m/4-d-P02b.ipt"
            ]
        );
        assert_eq!(
            db::relocate_paths(&c, std::path::Path::new("/srv/fx/data")).unwrap(),
            0
        );
    }

    #[tokio::test]
    async fn front_page_builders_sections_and_live_scoreboard_counts() {
        let st = bot_state(Some("secret"));
        let v = bot_volunteer(&st, "contributor-private-name", None, "inventor-2027");
        let demo = bot_volunteer(&st, "demo", None, "inventor-2027");
        fake_upload(&st.conn().unwrap(), demo.id, "inventor-2027:P03a");
        for path in ["/", "/builders/"] {
            let response = owner_call(&st, path, None).await;
            assert_eq!(response.status(), StatusCode::OK);
            let body = String::from_utf8(
                axum::body::to_bytes(response.into_body(), 200_000)
                    .await
                    .unwrap()
                    .to_vec(),
            )
            .unwrap();
            assert_eq!(body.matches("class=\"panel builder-card\"").count(), BUILDER_APPS.len());
            for text in [
                "Fusion",
                "Inventor 2016+",
                "SolidWorks 2024+, tested on 2026",
                "Solid Edge 2026",
                "FreeCAD 1.1+ (free)",
                "FreeCADCmd build_freecad.py",
                "Download build_freecad.py",
                "Please use a licensed copy.",
                "No script for your program or version?",
                "href=\"/booklet.pdf\"",
                "\">Builders</h2>",
                "Programs you use by hand",
                "<li>CATIA</li>",
                "<li>NX</li>",
                "<li>Alibre Design</li>",
                "We generate the FreeCAD and Onshape sets ourselves",
            ] {
                assert!(body.contains(text), "{path}: {text}");
            }
            for text in [
                "portal.",
                "ts.net",
                "fonts.googleapis",
                "CC BY",
                "contributor-private-name",
            ] {
                assert!(!body.contains(text), "{path}: {text}");
            }
            for app in [
                "fusion",
                "inventor",
                "solidworks",
                "solidedge",
                "onshape",
                "freecad",
                "alibre",
                "creo",
            ] {
                assert!(body.contains(&format!("href=\"/builders/{app}/\"")));
            }
            if path == "/" {
                for text in [
                    "It builds our standard test parts for you.",
                    "What happens next",
                    "Privacy comes first",
                    "Choose <b>CC0</b>",
                    "Why it matters",
                    "href=\"/scoreboard\"",
                    "https://fixtures.dutchmancad.xyz",
                    "<strong>0</strong> received",
                ] {
                    assert!(body.contains(text), "{text}");
                }
            }
        }
        // Repeat uploads count once, different versions count separately, and test accounts are excluded.
        for step in [
            "inventor-2027:P01a",
            "inventor-2027:P01a",
            "inventor-2027:P02a",
            "inventor-2026:P01a",
        ] {
            fake_upload(&st.conn().unwrap(), v.id, step);
        }
        st.conn()
            .unwrap()
            .execute(
                "UPDATE uploads SET verdict = 'unchecked' WHERE step = 'inventor-2027:P02a'",
                [],
            )
            .unwrap();
        let response = bot_call(&st, "/api/bot/scoreboard", Some("secret"), None).await;
        let bytes = axum::body::to_bytes(response.into_body(), 200_000)
            .await
            .unwrap();
        let score: serde_json::Value = serde_json::from_slice(&bytes).unwrap();
        let inventor = score["programs"]
            .as_array()
            .unwrap()
            .iter()
            .find(|p| p["program"] == "Inventor")
            .unwrap();
        let received: u64 = inventor["versions"]
            .as_array()
            .unwrap()
            .iter()
            .map(|v| v["received"].as_u64().unwrap())
            .sum();
        let checked: u64 = inventor["versions"]
            .as_array()
            .unwrap()
            .iter()
            .map(|v| v["checked"].as_u64().unwrap())
            .sum();
        assert_eq!((received, checked), (3, 2));
        let Html(body) = root(State(st.clone())).await;
        assert!(body.contains(&format!("<h3>Inventor</h3><p><strong>{received}</strong> received <span>· {checked} checked</span>")));
        // A failed data read omits the numbers rather than inventing a fallback.
        let broken = Connection::open_in_memory().unwrap();
        assert!(front_progress(&broken, &st.content().booklet).is_empty());
    }

    #[tokio::test]
    async fn freecad_builder_has_a_card_a_guide_and_downloads() {
        let mut st = pair_state();
        let state = Arc::get_mut(&mut st).unwrap();
        state.booklet_path = state.data_dir.join("recipes.html");
        let dir = st.data_dir.join("builders").join("freecad");
        std::fs::create_dir_all(&dir).unwrap();
        std::fs::write(
            dir.join("README.md"),
            "# Run the Fixture Builder in FreeCAD\n\nFree to run.",
        )
        .unwrap();
        std::fs::write(dir.join("build_freecad.py"), "print('x')").unwrap();
        std::fs::write(dir.join("capability.json"), "{}").unwrap();
        let text = |response: Response| async move {
            String::from_utf8(
                axum::body::to_bytes(response.into_body(), 100_000)
                    .await
                    .unwrap()
                    .to_vec(),
            )
            .unwrap()
        };
        let response = owner_call(&st, "/builders/", None).await;
        assert_eq!(response.status(), StatusCode::OK);
        let index = text(response).await;
        for want in [
            "<h3>FreeCAD</h3>",
            "FreeCAD 1.1+ (free)",
            "FreeCADCmd build_freecad.py",
            "href=\"/builders/freecad/build_freecad.py\" download>Download build_freecad.py",
            "href=\"/builders/freecad/\">Full FreeCAD guide",
        ] {
            assert!(index.contains(want), "{want}");
        }
        let response = owner_call(&st, "/builders/freecad/", None).await;
        assert_eq!(response.status(), StatusCode::OK);
        let guide = text(response).await;
        assert!(guide.contains("Run the Fixture Builder in FreeCAD"));
        assert!(guide.contains("Download build_freecad.py"));
        for file in ["build_freecad.py", "capability.json"] {
            let response = owner_call(&st, &format!("/builders/freecad/{file}"), None).await;
            assert_eq!(response.status(), StatusCode::OK, "{file}");
            assert_eq!(
                response.headers()[header::CONTENT_DISPOSITION],
                format!("attachment; filename=\"{file}\"")
            );
        }
    }

    #[tokio::test]
    async fn every_builder_serves_its_capability_list() {
        // The idle alarm reads /builders/<program>/capability.json for each program, Alibre included.
        let mut st = pair_state();
        let state = Arc::get_mut(&mut st).unwrap();
        state.booklet_path = state.data_dir.join("recipes.html");
        let root = st.data_dir.join("builders");
        let list = r#"{"P01a":{"scripted":true,"why_not":""},"A08a":{"scripted":false,"why_not":"needs 2022","min_version":2022}}"#;
        for app in [
            "inventor",
            "solidworks",
            "fusion",
            "solidedge",
            "onshape",
            "alibre",
            "freecad",
        ] {
            std::fs::create_dir_all(root.join(app)).unwrap();
            std::fs::write(root.join(app).join("capability.json"), list).unwrap();
            let response = owner_call(&st, &format!("/builders/{app}/capability.json"), None).await;
            assert_eq!(response.status(), StatusCode::OK, "{app}");
            assert_eq!(
                response.headers()[header::CONTENT_TYPE],
                "application/json",
                "{app}"
            );
            let bytes = axum::body::to_bytes(response.into_body(), 100_000)
                .await
                .unwrap();
            assert_eq!(bytes.as_ref(), list.as_bytes(), "{app}");
        }
        let response = owner_call(&st, "/builders/other/capability.json", None).await;
        assert_eq!(response.status(), StatusCode::NOT_FOUND);
    }

    #[tokio::test]
    async fn builder_pages_show_coverage_guides_and_permanent_readme_redirects() {
        let mut st = pair_state();
        let state = Arc::get_mut(&mut st).unwrap();
        state.booklet_path = state.data_dir.join("recipes.html");
        let root = st.data_dir.join("builders");
        std::fs::create_dir_all(&root).unwrap();
        let coverage = r#"{"inventor":{"designs":167,"scripted":138,"not_yet":29},"solidworks":{"designs":99,"scripted":52,"not_yet":47},"fusion":{"designs":155,"scripted":83,"not_yet":72},"solidedge":{"designs":97,"scripted":51,"not_yet":46}}"#;
        std::fs::write(root.join("coverage.json"), coverage).unwrap();
        for path in ["/builders", "/builders/"] {
            let response = owner_call(&st, path, None).await;
            assert_eq!(response.status(), StatusCode::OK);
            assert_eq!(response.headers()[header::CACHE_CONTROL], "no-cache");
            assert_eq!(
                response.headers()[header::X_CONTENT_TYPE_OPTIONS],
                "nosniff"
            );
            assert!(!response.headers().contains_key(header::CONTENT_DISPOSITION));
            let body = String::from_utf8(
                axum::body::to_bytes(response.into_body(), 100_000)
                    .await
                    .unwrap()
                    .to_vec(),
            )
            .unwrap();
            assert_eq!(body.matches("class=\"panel builder-card\"").count(), BUILDER_APPS.len());
            for text in [
                "Inventor 2016+",
                "SolidWorks 2024+, tested on 2026",
                "Current Fusion",
                "Onshape (REST API)",
                "Solid Edge 2026",
                "Please use a licensed copy.",
                "Download FixtureBuilder.zip",
                "Download Inventor-builder-latest.zip",
                "Download FixtureBuilder.bas",
                "Download FixtureBuilder-SolidEdge.zip",
            ] {
                assert!(body.contains(text), "{text}");
            }
            for (app, _, _, _, _) in BUILDER_APPS {
                assert!(body.contains(&format!("href=\"/builders/{app}/\"")));
            }
        }
        let response = owner_call(&st, "/builders/coverage.json", None).await;
        assert_eq!(response.status(), StatusCode::OK);
        assert_eq!(response.headers()[header::CONTENT_TYPE], "application/json");
        assert_eq!(
            axum::body::to_bytes(response.into_body(), 4096)
                .await
                .unwrap()
                .as_ref(),
            coverage.as_bytes()
        );
        let licence = "Please use a licensed copy.";
        for (app, name, _, _, files) in BUILDER_APPS {
            std::fs::create_dir_all(root.join(app)).unwrap();
            std::fs::write(root.join(app).join("README.md"), format!("# Run in {name}\n\n{licence}\n\n## Download and run\n\n1. Open **Tools** and *run* `main`.\n2. Send the zip.\n\n- Keep files private.\n- [Send zip](https://example.com/upload)\n\n<script>alert(1)</script>\n\n[bad](javascript:alert(1))")).unwrap();
            let response = owner_call(&st, &format!("/builders/{app}/"), None).await;
            assert_eq!(response.status(), StatusCode::OK);
            assert_eq!(
                response.headers()[header::CONTENT_TYPE],
                "text/html; charset=utf-8"
            );
            assert_eq!(
                response.headers()[header::X_CONTENT_TYPE_OPTIONS],
                "nosniff"
            );
            assert_eq!(response.headers()[header::CACHE_CONTROL], "no-cache");
            assert!(!response.headers().contains_key(header::CONTENT_DISPOSITION));
            let body = String::from_utf8(
                axum::body::to_bytes(response.into_body(), 100_000)
                    .await
                    .unwrap()
                    .to_vec(),
            )
            .unwrap();
            for text in [
                licence,
                "<h2>Download and run</h2>",
                "<ol><li>Open <strong>Tools</strong> and <em>run</em> <code>main</code>.",
                "<ul><li>Keep files private.",
                "&lt;script&gt;alert(1)&lt;/script&gt;",
                "href=\"https://example.com/upload\"",
                "href=\"/builders/\"",
                "prefers-color-scheme:dark",
            ] {
                assert!(body.contains(text), "{app}: {text}");
            }
            assert!(!body.contains("<script>alert(1)</script>"));
            assert!(!body.contains("href=\"javascript:"));
            for file in files {
                assert!(body.contains(&format!(
                    "href=\"/builders/{app}/{file}\" download=\"{file}\">Download {file}"
                )));
                std::fs::write(root.join(app).join(file), "fixture builder script").unwrap();
                let download = owner_call(&st, &format!("/builders/{app}/{file}"), None).await;
                assert_eq!(download.status(), StatusCode::OK, "{app}/{file}");
                assert_eq!(
                    download.headers()[header::CONTENT_DISPOSITION],
                    format!("attachment; filename=\"{file}\"")
                );
            }
            let response = owner_call(&st, &format!("/builders/{app}/README.md"), None).await;
            assert_eq!(response.status(), StatusCode::MOVED_PERMANENTLY);
            assert_eq!(
                response.headers()[header::LOCATION],
                format!("/builders/{app}/")
            );
            assert_eq!(response.headers()[header::CACHE_CONTROL], "no-cache");
            assert_eq!(
                response.headers()[header::X_CONTENT_TYPE_OPTIONS],
                "nosniff"
            );
        }
        for path in [
            "/builders/other",
            "/builders/other/",
            "/builders/other/README.md",
            "/builders/Inventor/",
            "/builders/inventor/guide.html",
        ] {
            assert_eq!(
                owner_call(&st, path, None).await.status(),
                StatusCode::NOT_FOUND,
                "{path}"
            );
        }
        assert!(include_str!("../deploy/stack/Caddyfile").contains("/builders /builders/*"));
        std::fs::remove_dir_all(&st.data_dir).unwrap();
    }

    #[tokio::test]
    async fn solidworks_cam_builder_has_downloads_and_serves_macro_bytes() {
        let mut st = pair_state();
        let state = Arc::get_mut(&mut st).unwrap();
        state.booklet_path = state.data_dir.join("recipes.html");
        let root = state.data_dir.join("builders/solidworks-cam");
        std::fs::create_dir_all(&root).unwrap();
        std::fs::write(&root.join("README.md"), include_bytes!("../../builders/docs/solidworks-cam.md")).unwrap();
        let macro_bytes = include_bytes!("../../builders/drafts/solidworks-cam/FixtureBuilder-CAM.bas");
        std::fs::write(root.join("FixtureBuilder-CAM.bas"), macro_bytes).unwrap();
        for path in ["/builders/solidworks-cam", "/builders/solidworks-cam/"] {
            let response = owner_call(&st, path, None).await;
            assert_eq!(response.status(), StatusCode::OK);
            let body = String::from_utf8(
                axum::body::to_bytes(response.into_body(), 100_000).await.unwrap().to_vec()
            ).unwrap();
            for file in ["FixtureBuilder-CAM.bas", "CamApiProbe.bas", "RUN-ME-FIRST.txt", "controlled-pairs.json"] {
                assert!(body.contains(&format!("href=\"/builders/solidworks-cam/{file}\" download=\"{file}\"")), "{file}");
            }
            // The guide links its spec and API notes by their full portal address, like the other builder guides.
            for file in ["SPEC.md", "API-COVERAGE.md"] {
                assert!(body.contains(&format!("href=\"https://fixtures.dutchmancad.xyz/builders/solidworks-cam/{file}\"")), "{file}");
            }
        }
        let response = owner_call(&st, "/builders/solidworks-cam/FixtureBuilder-CAM.bas", None).await;
        assert_eq!(response.status(), StatusCode::OK);
        assert_eq!(axum::body::to_bytes(response.into_body(), macro_bytes.len()).await.unwrap().as_ref(), macro_bytes);
        assert_eq!(owner_call(&st, "/builders/solidworks-cam/unknown.bas", None).await.status(), StatusCode::NOT_FOUND);
        std::fs::remove_dir_all(&st.data_dir).unwrap();
    }

    #[test]
    fn builder_markdown_escapes_unsupported_markup_and_link_attributes() {
        let html = builder_markdown("### Heading\n\nText & <img src=x onerror=alert(1)>\nnext line\n\n[link](https://example.com/\"onclick=\"bad) [bad](//example.com)\n\n`<b>` __bold__ _italic_\n\n> quoted\n\n```\n<div>raw</div>\n```");
        assert!(html.contains("<h3>Heading</h3>"));
        assert!(html.contains("Text &amp; &lt;img src=x onerror=alert(1)&gt; next line"));
        assert!(html.contains("href=\"https://example.com/&quot;onclick=&quot;bad\""));
        assert!(!html.contains("href=\"//"));
        assert!(html.contains("<code>&lt;b&gt;</code> <strong>bold</strong> <em>italic</em>"));
        assert!(!html.contains("<img"));
        assert!(!html.contains("<div>raw"));
    }

    #[tokio::test]
    async fn builder_scripts_are_downloads_confined_to_three_apps_and_script_types() {
        let mut st = pair_state();
        let state = Arc::get_mut(&mut st).unwrap();
        state.booklet_path = state.data_dir.join("recipes.html");
        std::fs::create_dir_all(state.data_dir.join("builders/inventor")).unwrap();
        std::fs::write(st.data_dir.join("recipes.html"), "booklet").unwrap();
        std::fs::write(
            st.data_dir.join("builders/inventor/FixtureBuilder.vb"),
            "Sub Main()",
        )
        .unwrap();
        let response = owner_call(&st, "/builders/inventor/FixtureBuilder.vb", None).await;
        assert_eq!(response.status(), StatusCode::OK);
        assert_eq!(
            response.headers()[header::CONTENT_TYPE],
            "text/plain; charset=utf-8"
        );
        assert_eq!(
            response.headers()[header::CONTENT_DISPOSITION],
            "attachment; filename=\"FixtureBuilder.vb\""
        );
        for path in [
            "/builders/other/FixtureBuilder.vb",
            "/builders/inventor/missing.vb",
            "/builders/inventor/FixtureBuilder.exe",
            "/builders/inventor/.hidden.py",
            "/builders/inventor/%2e%2e%2f%2e%2e%2frecipes.html",
            "/builders/inventor/..%2frecipes.html",
        ] {
            assert_eq!(
                owner_call(&st, path, None).await.status(),
                StatusCode::NOT_FOUND,
                "{path}"
            );
        }
        std::fs::remove_dir_all(&st.data_dir).unwrap();
    }

    #[tokio::test]
    async fn builder_folders_serve_their_guide_and_script_and_nothing_else() {
        let mut st = pair_state();
        let state = Arc::get_mut(&mut st).unwrap();
        state.booklet_path = state.data_dir.join("recipes.html");
        let folder = state.data_dir.join("builders/solidedge/repro");
        std::fs::create_dir_all(&folder).unwrap();
        std::fs::write(st.data_dir.join("recipes.html"), "booklet").unwrap();
        std::fs::write(
            folder.join("README.md"),
            "# Repro pairs\n\nPlease use a licensed copy.\n\n1. Run `build_repro.ps1 -Issue 1871`.",
        )
        .unwrap();
        std::fs::write(folder.join("build_repro.ps1"), "param([string]$Issue)").unwrap();
        std::fs::write(folder.join("other.ps1"), "not listed").unwrap();
        // The guide page: download button, README text, no-cache, nosniff.
        let response = owner_call(&st, "/builders/solidedge/repro/", None).await;
        assert_eq!(response.status(), StatusCode::OK);
        assert_eq!(
            response.headers()[header::CONTENT_TYPE],
            "text/html; charset=utf-8"
        );
        assert_eq!(response.headers()[header::CACHE_CONTROL], "no-cache");
        assert_eq!(
            response.headers()[header::X_CONTENT_TYPE_OPTIONS],
            "nosniff"
        );
        let body = String::from_utf8(
            axum::body::to_bytes(response.into_body(), 100_000)
                .await
                .unwrap()
                .to_vec(),
        )
        .unwrap();
        for text in [
            "<h1>Repro pairs</h1>",
            "Please use a licensed copy.",
            "<code>build_repro.ps1 -Issue 1871</code>",
            "href=\"/builders/solidedge/repro/build_repro.ps1\" download=\"build_repro.ps1\">Download build_repro.ps1",
        ] {
            assert!(body.contains(text), "{text}");
        }
        // The script is a download.
        let response = owner_call(&st, "/builders/solidedge/repro/build_repro.ps1", None).await;
        assert_eq!(response.status(), StatusCode::OK);
        assert_eq!(
            response.headers()[header::CONTENT_TYPE],
            "text/plain; charset=utf-8"
        );
        assert_eq!(
            response.headers()[header::CONTENT_DISPOSITION],
            "attachment; filename=\"build_repro.ps1\""
        );
        assert_eq!(response.headers()[header::CACHE_CONTROL], "no-cache");
        assert_eq!(
            axum::body::to_bytes(response.into_body(), 4096)
                .await
                .unwrap()
                .as_ref(),
            b"param([string]$Issue)"
        );
        // The README and the bare folder name redirect to the guide.
        for (path, to) in [
            (
                "/builders/solidedge/repro/README.md",
                "/builders/solidedge/repro/",
            ),
            ("/builders/solidedge/repro", "/builders/solidedge/repro/"),
        ] {
            let response = owner_call(&st, path, None).await;
            assert_eq!(response.status(), StatusCode::MOVED_PERMANENTLY, "{path}");
            assert_eq!(response.headers()[header::LOCATION], to);
        }
        // The builder's own downloads keep working beside it.
        std::fs::write(
            st.data_dir.join("builders/solidedge/build_solidedge.ps1"),
            "fixture builder script",
        )
        .unwrap();
        assert_eq!(
            owner_call(&st, "/builders/solidedge/build_solidedge.ps1", None)
                .await
                .status(),
            StatusCode::OK
        );
        // Nothing else in the folder, no other folder and no traversal.
        for path in [
            "/builders/solidedge/repro/other.ps1",
            "/builders/solidedge/repro/missing.ps1",
            "/builders/solidedge/repro/.hidden",
            "/builders/solidedge/repro/%2e%2e%2fREADME.md",
            "/builders/solidedge/repro/..%2f..%2frecipes.html",
            "/builders/solidedge/other/",
            "/builders/solidedge/other/build_repro.ps1",
            "/builders/inventor/repro/",
            "/builders/inventor/repro/build_repro.ps1",
            "/builders/other/repro/build_repro.ps1",
        ] {
            assert_eq!(
                owner_call(&st, path, None).await.status(),
                StatusCode::NOT_FOUND,
                "{path}"
            );
        }
        assert!(include_str!("../deploy/stack/Caddyfile").contains("/builders /builders/*"));
        std::fs::remove_dir_all(&st.data_dir).unwrap();
    }

    #[tokio::test]
    async fn reference_drawings_are_public_and_confined_to_png_and_pdf() {
        let mut st = pair_state();
        let state = Arc::get_mut(&mut st).unwrap();
        state.booklet_path = state.data_dir.join("recipes.html");
        std::fs::create_dir(state.data_dir.join("drawings")).unwrap();
        for (ext, bytes, mime) in [
            ("png", b"png drawing".as_slice(), "image/png"),
            ("pdf", b"pdf drawing".as_slice(), "application/pdf"),
        ] {
            std::fs::write(st.data_dir.join(format!("drawings/S01a.{ext}")), bytes).unwrap();
            let response = owner_call(&st, &format!("/drawings/S01a.{ext}"), None).await;
            assert_eq!(response.status(), StatusCode::OK);
            assert_eq!(response.headers()[header::CONTENT_TYPE], mime);
            assert_eq!(
                response.headers()[header::X_CONTENT_TYPE_OPTIONS],
                "nosniff"
            );
            assert_eq!(
                axum::body::to_bytes(response.into_body(), 4096)
                    .await
                    .unwrap()
                    .as_ref(),
                bytes
            );
        }
        for path in [
            "/drawings/manifest.json",
            "/drawings/S01a.FCStd",
            "/drawings/recipes.html",
            "/drawings/S99a.pdf",
            "/drawings/%2e%2e%2frecipes.html",
            "/drawings/S01a.pdf%2f..%2f..%2fexpect.json",
        ] {
            assert_eq!(
                owner_call(&st, path, None).await.status(),
                StatusCode::NOT_FOUND,
                "{path}"
            );
        }
        assert!(include_str!("../deploy/stack/Caddyfile").contains("/drawings/*"));
        std::fs::remove_dir_all(&st.data_dir).unwrap();
    }

    #[tokio::test]
    async fn volunteer_drawings_are_served_only_when_listed_and_linked_with_credit() {
        let mut st = pair_state();
        let state = Arc::get_mut(&mut st).unwrap();
        state.booklet_path = state.data_dir.join("recipes.html");
        std::fs::create_dir_all(state.data_dir.join("drawings/volunteer")).unwrap();
        for name in ["P01a-cvl.pdf", "unlisted.pdf"] {
            std::fs::write(state.data_dir.join("drawings/volunteer").join(name), b"pdf").unwrap();
        }
        let ok = owner_call(&st, "/drawings/volunteer/P01a-cvl.pdf", None).await;
        assert_eq!(ok.status(), StatusCode::OK);
        assert_eq!(ok.headers()[header::CONTENT_TYPE], "application/pdf");
        for path in [
            "/drawings/volunteer/unlisted.pdf",
            "/drawings/volunteer/P99a-cvl.pdf",
            "/drawings/volunteer/%2e%2e%2fP01a.pdf",
        ] {
            assert_eq!(
                owner_call(&st, path, None).await.status(),
                StatusCode::NOT_FOUND,
                "{path}"
            );
        }
        std::fs::remove_dir_all(&st.data_dir).unwrap();

        let b = crate::booklet::parse(include_str!("../tests/fixtures/reference-drawings.html"))
            .unwrap();
        let link = drawing_link(&b, &Step::parse("inventor:P01b").unwrap());
        assert!(link.contains("Reference drawing") && link.contains("base P01a"));
        assert!(link.contains(r#"href="/drawings/volunteer/P01b-cvl.pdf""#));
        assert!(link.contains("by .cvl"));
        let only = drawing_link(&b, &Step::parse("inventor:P03a").unwrap());
        assert!(only.contains("Volunteer drawing") && !only.contains("Reference drawing"));
        // Every listed drawing is a real file, one per recipe file, with a handle as credit.
        let mut seen = std::collections::HashSet::new();
        for d in volunteer_drawings() {
            assert!(seen.insert(&d.recipe), "{} listed twice", d.recipe);
            assert!(!d.credit.is_empty());
            let path = std::path::Path::new(env!("CARGO_MANIFEST_DIR"))
                .join("../drawings/volunteer")
                .join(&d.file);
            if path.parent().is_some_and(|p| p.exists()) {
                assert!(path.exists(), "{} is listed but missing", d.file);
            }
        }
        assert!(include_str!("../deploy/stack/Caddyfile").contains("/drawings/*"));
    }

    #[test]
    fn recipe_drawings_follow_each_variant_without_changing_instructions() {
        // buildq transfers this Cargo package, not its parent booklet/assets.
        // Keep the parser/view regression self-contained so it cannot read an
        // older recipes.html belonging to another worktree on the worker.
        let b = crate::booklet::parse(include_str!("../tests/fixtures/reference-drawings.html"))
            .unwrap();
        assert_eq!(b.drawings.len(), 3);
        for (key, expected) in [
            ("inventor:S02a", "S02a.pdf"),
            ("inventor:S02b", "S02b.pdf"),
            ("inventor:P01b", "P01a.pdf"),
        ] {
            let link = drawing_link(&b, &Step::parse(key).unwrap());
            assert!(
                link.contains(&format!("href=\"/drawings/{expected}\"")),
                "{link}"
            );
            assert!(link.contains("Reference drawing"));
        }
        assert!(drawing_link(&b, &Step::parse("inventor:P01b").unwrap()).contains("base P01a"));
        assert!(drawing_link(&b, &Step::parse("inventor:P14a").unwrap()).is_empty());
        for r in &b.recipes {
            assert!(!r.make_html.contains("Reference drawing"));
            assert!(!r.how_html.contains("Reference drawing"));
            assert!(r
                .twins
                .iter()
                .all(|t| !t.html.contains("Reference drawing")));
        }
        let p01 = b.recipe("P01").unwrap();
        assert_eq!(p01.rev, 2);
        assert_eq!(
            p01.make_html,
            "Rectangle 20 × 30, extrude 10. <span class=\"fig\">Fig. 1</span>"
        );
        assert_eq!(p01.how_html, "Sketch on XY, dimension, then extrude.");
        assert_eq!(p01.figs, [1]);
        assert_eq!(p01.twins[0].html, "extrude 12");
        let s02 = b.recipe("S02").unwrap();
        assert_eq!(s02.twins[0].html, "height 25");
        assert_eq!(s02.twins[1].html, "angle 60°");
        assert!(drawing_link(&b, &Step::parse("inventor:S02c").unwrap()).contains("base S02a"));
    }

    #[test]
    fn guided_twins_copy_before_changing_in_every_app() {
        let st = bot_state(None);
        let derived_base = regex::Regex::new(r"^(?:Copy of )?([PSAFXEDM]\d\d[a-z])\b").unwrap();
        for kind in Kind::ALL.into_iter().filter(|k| *k != Kind::Onshape) {
            let app = App {
                kind,
                year: kind.years().first().copied(),
            };
            let v = bot_volunteer(&st, kind.key(), None, &app.key());
            let content = st.content();
            let p = progress(&st.conn().unwrap(), &content, &v).unwrap();
            let mut twins = 0;
            let mut derived = 0;
            for step in p.app_steps(app) {
                let r = p.booklet.recipe(&step.recipe).unwrap();
                let (_, items) = step_items(&p, step, "fixtures");
                if step.variant != 'a' && !steps::twin_is_fresh(r, step.variant) {
                    twins += 1;
                    assert!(items[0].starts_with("Open "), "{}", step.key());
                    assert!(items[1].contains(&p.name(step)), "{}", step.key());
                    assert!(items[1].contains("Save"), "{}", step.key());
                    if kind == Kind::Creo {
                        assert!(items[1].contains("Save a Copy"), "{}", step.key());
                    }
                    assert!(items[2].starts_with("Open the copy "), "{}", step.key());
                    assert!(items[3].starts_with("Change only this:"), "{}", step.key());
                    if !step.is_drawing() {
                        assert_eq!(items[4], "Save.", "{}", step.key());
                    }
                } else if step.variant == 'a' {
                    // Identify derived recipes from the goal, independently of the
                    // rendered steps: a missing copy instruction must fail too.
                    if let Some(base) = derived_base.captures(&strip_tags(&r.make_html)) {
                        derived += 1;
                        assert!(items[0].starts_with("Open "), "{}", step.key());
                        assert!(items[0].contains(&base[1]), "{}", step.key());
                        assert!(items[0].contains("then open that copy"), "{}", step.key());
                        assert!(items[0].contains(&p.name(step)), "{}", step.key());
                        assert!(items[0].contains("Save"), "{}", step.key());
                        if kind == Kind::Creo {
                            assert!(items[0].contains("Save a Copy"), "{}", step.key());
                        }
                    }
                }
            }
            if kind == Kind::Onshape {
                // Its nine O recipes are independent documents with no twins or bases; the P and X twins its
                // builder makes (portal/src/onshape-files.txt) get the same copy guidance as everywhere, and
                // some P recipes derive from an earlier file.
                assert!(twins > 0 && derived > 0, "{}: ({twins}, {derived})", app.key());
                assert_eq!(p.app_steps(app).len(), p.app_wanted(app).len());
            } else {
                assert!(twins > 0, "{}", app.key());
                assert!(derived > 0, "{}", app.key());
            }
        }
    }

    #[tokio::test]
    async fn guided_additional_releases_always_require_fresh_files() {
        let st = bot_state(None);
        for kind in Kind::ALL {
            let years = kind.years();
            if years.len() < 2 {
                continue;
            }
            let main = App {
                kind,
                year: Some(years[0]),
            };
            let extra = App {
                kind,
                year: Some(years[1]),
            };
            let v = bot_volunteer(
                &st,
                kind.key(),
                None,
                &format!("{},{}", main.key(), extra.key()),
            );
            // Home renders the guided dashboard only after onboarding.
            db::set_card(&st.conn().unwrap(), v.id, "{}").unwrap();
            for planned in [false, true] {
                if planned {
                    let plan = Plan {
                        main: main.key(),
                        core: vec!["P01a".into(), "P01b".into(), "P03a".into()],
                    };
                    db::set_setting(
                        &st.conn().unwrap(),
                        &format!("plan_{}", v.id),
                        &plan.store(),
                    )
                    .unwrap();
                }
                let flow = vol_flow(State(st.clone()), Path((v.token.clone(), extra.key())))
                    .await
                    .unwrap();
                let home = vol_home(State(st.clone()), Path(v.token.clone()))
                    .await
                    .unwrap();
                let toc = vol_toc(State(st.clone()), Path((v.token.clone(), extra.key())))
                    .await
                    .unwrap();
                let mut screens = vec![
                    ("flow".to_string(), flow),
                    ("home".to_string(), home),
                    ("toc".to_string(), toc),
                ];
                for file in ["P01a", "P01b", "P03a"] {
                    screens.push((
                        format!("step/{file}"),
                        vol_step(
                            State(st.clone()),
                            Path((v.token.clone(), format!("{}:{file}", extra.key()))),
                        )
                        .await
                        .unwrap(),
                    ));
                }
                for (screen_name, screen) in screens {
                    assert_eq!(
                        screen.status(),
                        StatusCode::OK,
                        "{} {screen_name} planned={planned}",
                        extra.key()
                    );
                    let bytes = axum::body::to_bytes(screen.into_body(), 2_000_000)
                        .await
                        .unwrap();
                    let html = std::str::from_utf8(&bytes).unwrap();
                    assert!(
                        html.contains(FRESH_RELEASE_RULE),
                        "{} {screen_name} planned={planned}",
                        extra.key()
                    );
                }
            }
        }
    }

    #[test]
    fn a_file_shows_only_its_own_figures_coordinates_and_twin_note() {
        let content = load_content(
            std::path::Path::new("../recipes.html"),
            std::path::Path::new("../expect.json"),
        )
        .unwrap();
        let b = &content.booklet;
        let st = |k: &str| Step::parse(k).unwrap();
        assert_eq!(step_figs(b.recipe("S02"), &st("inventor:S02d")), [3]);
        assert_eq!(step_figs(b.recipe("S02"), &st("inventor:S02e")), [4]);
        assert_eq!(step_figs(b.recipe("S02"), &st("inventor:S02a")), [3, 4]);
        assert!(coords_for(b, &st("inventor:S02d"))
            .is_some_and(|c| c.starts_with("The sheet") && !c.contains("block")));
        assert!(coords_for(b, &st("inventor:P04c"))
            .is_some_and(|c| c.contains("block") && !c.contains("sheet")));
        assert!(coords_for(b, &st("inventor:A02a")).is_none());
        let note = twin_how(b, &st("fusion:F12c")).unwrap();
        assert!(
            note.starts_with("Right-click the joint") && !note.contains("For each twin"),
            "{note}"
        );
        assert!(
            twin_how(b, &st("fusion:F12a")).is_none()
                && twin_how(b, &st("inventor:P04b")).is_none()
        );
    }

    #[test]
    fn a_year_becomes_part_of_the_flow_and_files_move_with_it() {
        let c = db::open(std::path::Path::new(":memory:")).unwrap();
        db::create_volunteer(&c, "y", &"3".repeat(64)).unwrap();
        let v = db::volunteer_by_handle(&c, "y").unwrap().unwrap();
        db::set_apps(&c, v.id, "inventor,fusion").unwrap();
        db::set_card(&c, v.id, r#"{"years":{"inventor":"2025","fusion":""},"versions":{"inventor":"Inventor 2025 (2025.5)","fusion":"Fusion 2705"}}"#).unwrap();
        fake_upload(&c, v.id, "inventor:P01a");
        fake_upload(&c, v.id, "fusion:F01a");
        assert_eq!(migrate_flow_years(&c).unwrap(), 1);
        assert_eq!(migrate_flow_years(&c).unwrap(), 0, "runs once");
        let v = db::volunteer_by_handle(&c, "y").unwrap().unwrap();
        assert_eq!(v.apps, "inventor-2025,fusion");
        let steps: Vec<String> = db::uploads_for(&c, v.id)
            .unwrap()
            .into_iter()
            .map(|u| u.step)
            .collect();
        assert_eq!(steps, ["inventor-2025:P01a", "fusion:F01a"]);
        assert_eq!(
            card_versions(&v).get("inventor-2025").map(String::as_str),
            Some("Inventor 2025 (2025.5)")
        );
        assert_eq!(
            folder_name(&v, App::from_key("inventor-2025").unwrap()),
            "Fixtures-Inventor-2025"
        );
    }

    #[test]
    fn fusion_asks_for_its_build_once_a_session() {
        let c = db::open(std::path::Path::new(":memory:")).unwrap();
        db::create_volunteer(&c, "fb", &"4".repeat(64)).unwrap();
        let fusion = App {
            kind: Kind::Fusion,
            year: None,
        };
        let inv = App::from_key("inventor-2025").unwrap();
        let mut v = db::volunteer_by_handle(&c, "fb").unwrap().unwrap();
        v.card = Some(r#"{"details":{"fusion":"2705.1.30"}}"#.into());
        assert!(version_stale(&v, fusion), "never confirmed");
        assert!(!version_stale(&v, inv), "Inventor isn't asked");
        v.card = Some(format!(r#"{{"checked":{{"fusion":{}}}}}"#, db::now() - 60));
        assert!(!version_stale(&v, fusion));
        v.card = Some(format!(
            r#"{{"checked":{{"fusion":{}}}}}"#,
            db::now() - VERSION_SESSION_SECS - 1
        ));
        assert!(version_stale(&v, fusion), "a new session asks again");
        let html = version_check_html(&v, fusion, "fusion:F12a", "F12a");
        assert!(
            html.contains("Help → About")
                && html.contains("/me/flow/fusion/check")
                && html.contains("update since your last visit")
                && html.contains("The drop box for F12a opens here next")
        );
        assert!(
            !html.contains(r#"value="2705"#),
            "the build is pasted fresh, not pre-filled"
        );
    }

    #[test]
    fn coverage_counts_people_and_files_per_app_year_without_names() {
        let content = load_content(
            std::path::Path::new("../recipes.html"),
            std::path::Path::new("../expect.json"),
        )
        .unwrap();
        let b = &content.booklet;
        let c = db::open(std::path::Path::new(":memory:")).unwrap();
        for (h, apps) in [
            ("helperq", "inventor-2025,fusion"),
            ("helperz", "inventor-2022,inventor-2025,fusion"),
            ("helperx", ""),
        ] {
            db::create_volunteer(&c, h, &format!("{h:0>64}")).unwrap();
            let v = db::volunteer_by_handle(&c, h).unwrap().unwrap();
            db::set_apps(&c, v.id, apps).unwrap();
        }
        let one = db::volunteer_by_handle(&c, "helperq").unwrap().unwrap();
        fake_upload(&c, one.id, "inventor-2025:P01a");
        fake_upload(&c, one.id, "inventor-2025:P01a");
        fake_upload(&c, one.id, "fusion:F01a");
        fake_upload(&c, one.id, "fusion:F01b");
        db::create_volunteer(&c, "demo", &"d".repeat(64)).unwrap();
        let demo = db::volunteer_by_handle(&c, "demo").unwrap().unwrap();
        db::set_apps(&c, demo.id, "solidworks-2024,fusion").unwrap();
        fake_upload(&c, demo.id, "fusion:F02a");
        db::set_setting(&c, "test_accounts", "demo").unwrap();
        let fusion_total = steps::steps_for(
            b,
            &[App {
                kind: Kind::Fusion,
                year: None,
            }],
        )
        .len();
        let html = coverage_html(&c, b, &[App::from_key("inventor-2022").unwrap()]);
        assert!(
            html.contains("Fusion <span class=\"muted\">2 sets</span>"),
            "{html}"
        );
        assert!(html.contains(&format!("<span class=\"clabel\">Set 1</span><span class=\"cbar\"><i style=\"width:{}%\"></i></span><span class=\"cnum\">2 of {fusion_total}</span>", 200 / fusion_total)), "{html}");
        assert!(
            html.contains(r#"<div class="ctile mine"><b>2022</b><span>1 helper</span>"#),
            "{html}"
        );
        assert!(
            html.contains(r#"<div class="ctile"><b>2025</b><span>2 helpers</span>"#),
            "{html}"
        );
        assert!(
            html.contains(r#"<div class="ctile wanted"><b>2024</b>"#)
                && html.contains("SolidWorks <span class=\"muted\">0 of"),
            "test accounts don't count: {html}"
        );
        assert!(
            !html.contains("helper") || !html.contains("helperq"),
            "no handles"
        );
        assert!(!html.contains("helperq") && !html.contains("helperz"));
    }

    #[test]
    fn a_hand_verdict_survives_a_recheck_and_is_never_redecoded() {
        let content = load_content(
            std::path::Path::new("../recipes.html"),
            std::path::Path::new("../expect.json"),
        )
        .unwrap();
        let c = db::open(std::path::Path::new(":memory:")).unwrap();
        db::create_volunteer(&c, "hand", &"8".repeat(64)).unwrap();
        let v = db::volunteer_by_handle(&c, "hand").unwrap().unwrap();
        db::set_apps(&c, v.id, "inventor-2025").unwrap();
        // The measurements match P04c, so a recheck alone would say match; a person said mismatch.
        let o = serde_json::json!({
            "verdict": "mismatch",
            "summary": "Checked by hand: it doesn't match the recipe yet.",
            "notes": ["a reason only a person could see"],
            "measured": {"volume": 5961.36, "bbox": [[-10.0, -15.0, 0.0], [10.0, 15.0, 10.0]], "bodies": 1, "faces": 10},
            "internal": "",
            "checked_by_hand": 1795000000
        })
        .to_string();
        let u = db::NewUpload {
            volunteer_id: v.id,
            step: "inventor-2025:P04c",
            original_name: "P04c.ipt",
            stored_path: "x",
            sha256: "x",
            size: 1,
            verdict: "mismatch",
            outcome: &o,
            note: None,
            booklet: "1.2",
            app_version: None,
            rev: crate::changes::rev_at(&content.revisions, "P04", "1.2"),
        };
        let id = db::insert_upload(&c, &u).unwrap();
        assert!(recheck(&c, &content, None).unwrap().is_empty());
        let after = db::upload(&c, id).unwrap().unwrap();
        assert_eq!(after.verdict, "mismatch");
        assert_eq!(after.outcome, o, "outcome kept byte for byte");
        let s = Step::parse(&after.step).unwrap();
        assert!(!needs_redecode(&after, &s));
    }

    #[test]
    fn hand_verdict_words_include_sample_and_not_needed_and_reject_the_rest() {
        for w in ["match", "mismatch", "not_needed", "sample"] {
            assert_eq!(hand_verdict_word(Some(w)).unwrap(), w);
        }
        for w in [
            Some("needed"),
            Some("not-needed"),
            Some("Match"),
            Some(""),
            None,
        ] {
            assert!(hand_verdict_word(w).is_err(), "{w:?}");
        }
        assert!(hand_verdict_summary("not_needed").contains("not needed in this program"));
    }

    #[test]
    fn a_sample_upload_is_stored_but_the_recipe_is_still_requested() {
        let content = load_content(
            std::path::Path::new("../recipes.html"),
            std::path::Path::new("../expect.json"),
        )
        .unwrap();
        let c = db::open(std::path::Path::new(":memory:")).unwrap();
        db::create_volunteer(&c, "sampler", &"7".repeat(64)).unwrap();
        let v = db::volunteer_by_handle(&c, "sampler").unwrap().unwrap();
        db::set_apps(&c, v.id, "inventor-2025").unwrap();
        let v = db::volunteer_by_handle(&c, "sampler").unwrap().unwrap();
        fake_upload(&c, v.id, "inventor-2025:P01a");
        let u = db::uploads_for(&c, v.id).unwrap().pop().unwrap();
        let outcome = serde_json::json!({
            "verdict": "sample",
            "summary": hand_verdict_summary("sample"),
            "notes": [], "measured": null, "internal": "",
            "checked_by_hand": 1795000000
        })
        .to_string();
        db::set_outcome(&c, u.id, "sample", &outcome).unwrap();
        let after = db::upload(&c, u.id).unwrap().unwrap();
        let step = Step::parse(&u.step).unwrap();
        let p = progress(&c, &content, &v).unwrap();
        assert!(p.app_wanted(step.app).iter().any(|s| s.key() == step.key()));
        assert_eq!(p.of(&step), Status::Todo);
        assert!(!p.finished(&step));
        assert!(!p.latest.contains_key(&step.key()));
        assert!(redo_suggestions(&c, &content).unwrap().is_empty());
        assert!(!needs_redecode(&after, &step));
        assert!(recheck(&c, &content, None).unwrap().is_empty());
        assert_eq!(db::uploads_for(&c, v.id).unwrap().len(), 1);
        assert_eq!(db::upload(&c, u.id).unwrap().unwrap().outcome, outcome);
        assert!(db::step_helpers(&c, -1).unwrap().is_empty());
        let data = coverage_data(&c, &content.booklet).unwrap();
        assert!(data.totals.get(&step.app).copied().unwrap() > 0);
        assert_eq!(data.sets[&step.app], vec![(v.id, 0)]);
        assert!(data.scoreboard.programs.iter().flat_map(|p| &p.versions)
            .all(|v| v.label != "Inventor 2025"));
        let out: Outcome = serde_json::from_str(&after.outcome).unwrap();
        assert_eq!(out.verdict, Verdict::Sample);
        let html = outcome_html(&after, &out, &v, &step, &content);
        assert!(html.contains("Checked by hand: a version sample, not a recipe file."));
        assert!(!html.contains("Not quite yet"));
    }

    #[test]
    fn a_not_needed_upload_is_neither_a_mismatch_nor_asked_for_again() {
        let content = load_content(
            std::path::Path::new("../recipes.html"),
            std::path::Path::new("../expect.json"),
        )
        .unwrap();
        let c = db::open(std::path::Path::new(":memory:")).unwrap();
        db::create_volunteer(&c, "skipper", &"7".repeat(64)).unwrap();
        let v = db::volunteer_by_handle(&c, "skipper").unwrap().unwrap();
        db::set_apps(&c, v.id, "inventor-2025").unwrap();
        let o = serde_json::json!({
            "verdict": "not_needed",
            "summary": hand_verdict_summary("not_needed"),
            "notes": ["The booklet skips this recipe here"],
            "measured": null,
            "internal": "",
            "checked_by_hand": 1795000000
        })
        .to_string();
        let u = db::NewUpload {
            volunteer_id: v.id,
            step: "inventor-2025:P04c",
            original_name: "P04c.ipt",
            stored_path: "x",
            sha256: "x",
            size: 1,
            verdict: "not_needed",
            outcome: &o,
            note: None,
            booklet: "1.2",
            app_version: None,
            rev: crate::changes::rev_at(&content.revisions, "P04", "1.2"),
        };
        let id = db::insert_upload(&c, &u).unwrap();
        // Requeue and recheck leave it alone.
        assert!(recheck(&c, &content, None).unwrap().is_empty());
        let after = db::upload(&c, id).unwrap().unwrap();
        assert_eq!(after.verdict, "not_needed");
        assert_eq!(after.outcome, o);
        let s = Step::parse(&after.step).unwrap();
        assert!(!needs_redecode(&after, &s));
        // The volunteer's progress: its own state, finished, never an attention item.
        let p = progress(&c, &content, &v).unwrap();
        assert_eq!(p.of(&s), Status::NotNeeded);
        assert!(p.finished(&s));
        assert!(!p.steps.iter().any(|x| p.of(x) == Status::Attention));
        assert!(
            p.label(&s).contains("Not needed in Inventor 2025"),
            "{}",
            p.label(&s)
        );
        assert_eq!(chip_class(Status::NotNeeded), "notneeded");
        // The step page badge reads "Not needed in <program>" and offers no fix or keep form.
        let out: Outcome = serde_json::from_str(&after.outcome).unwrap();
        assert_eq!(out.verdict, Verdict::NotNeeded);
        let html = outcome_html(&after, &out, &v, &s, &content);
        assert!(html.contains("Not needed in Inventor 2025"), "{html}");
        assert!(html.contains("result neutral"), "{html}");
        assert!(
            !html.contains("Keep it") && !html.contains("Not quite yet"),
            "{html}"
        );
        // The coverage counts skip it, like a booklet skip, instead of counting it received.
        fake_upload(&c, v.id, "inventor-2025:P01a");
        let counts = |c: &Connection| {
            let d = coverage_data(c, &content.booklet).unwrap();
            let v = d
                .scoreboard
                .programs
                .into_iter()
                .flat_map(|p| p.versions)
                .find(|v| v.label == "Inventor 2025")
                .unwrap();
            (v.counts.total, v.counts.received, v.counts.checked)
        };
        let (total, received, checked) = counts(&c);
        c.execute(
            "UPDATE uploads SET verdict = 'mismatch' WHERE id = ?1",
            [id],
        )
        .unwrap();
        let (total_m, received_m, checked_m) = counts(&c);
        assert_eq!(
            (total + 1, received + 1, checked),
            (total_m, received_m, checked_m)
        );
    }

    #[test]
    fn an_old_file_is_judged_by_its_revision_and_its_redo_suggested() {
        let content = load_content(
            std::path::Path::new("../recipes.html"),
            std::path::Path::new("../expect.json"),
        )
        .unwrap();
        let c = db::open(std::path::Path::new(":memory:")).unwrap();
        db::create_volunteer(&c, "early", &"9".repeat(64)).unwrap();
        let v = db::volunteer_by_handle(&c, "early").unwrap().unwrap();
        db::set_apps(&c, v.id, "inventor-2025").unwrap();
        // P04c made from P04b, as booklet v1.2 allowed: both edges R3.
        let o = Outcome {
            verdict: Verdict::Mismatch,
            summary: String::new(),
            notes: vec![],
            measured: Some(Measured {
                volume: 5961.36,
                bbox: [[-10.0, -15.0, 0.0], [10.0, 15.0, 10.0]],
                bodies: 1,
                faces: 10,
            }),
            solidworks: None,
            internal: String::new(),
        };
        let json = serde_json::to_string(&o).unwrap();
        let u = db::NewUpload {
            volunteer_id: v.id,
            step: "inventor-2025:P04c",
            original_name: "P04c.ipt",
            stored_path: "x",
            sha256: "x",
            size: 1,
            verdict: "mismatch",
            outcome: &json,
            note: None,
            booklet: "1.2",
            app_version: None,
            rev: crate::changes::rev_at(&content.revisions, "P04", "1.2"),
        };
        db::insert_upload(&c, &u).unwrap();
        let lines = recheck(&c, &content, None).unwrap();
        assert_eq!(lines.len(), 1);
        assert!(lines[0].ends_with("mismatch -> match"), "{}", lines[0]);
        assert!(recheck(&c, &content, None).unwrap().is_empty(), "settled");
        let sg = redo_suggestions(&c, &content).unwrap();
        assert_eq!(
            sg.iter()
                .map(|s| (s.key.as_str(), s.change))
                .collect::<Vec<_>>(),
            [("inventor-2025:P04c", 2)],
            "r2 asks for it from a"
        );
        db::dismiss_change(&c, v.id, "inventor-2025:P04c", "r2").unwrap();
        assert!(redo_suggestions(&c, &content).unwrap().is_empty());
        // Their page lists what changed in P04 since the revision they made it from.
        db::set_apps(&c, v.id, "inventor-2025").unwrap();
        let v = db::volunteer_by_handle(&c, "early").unwrap().unwrap();
        let u = db::uploads_for(&c, v.id).unwrap().remove(0);
        assert_eq!(u.rev, Some(1));
        let o: Outcome = serde_json::from_str(&u.outcome).unwrap();
        let s = Step::parse("inventor-2025:P04c").unwrap();
        let html = outcome_html(&u, &o, &v, &s, &content);
        assert!(
            html.contains("Updated since your file</b> (r1 to r5)"),
            "{html}"
        );
        assert!(html.contains("<li>r2: Every twin starts from a"));
    }

    #[test]
    fn old_link_previews_stop_reading_as_sign_ins() {
        let c = db::open(std::path::Path::new(":memory:")).unwrap();
        db::create_volunteer(&c, "seen", &"7".repeat(64)).unwrap();
        db::create_volunteer(&c, "never", &"8".repeat(64)).unwrap();
        let seen = db::volunteer_by_handle(&c, "seen").unwrap().unwrap();
        let never = db::volunteer_by_handle(&c, "never").unwrap().unwrap();
        c.execute(
            "UPDATE volunteers SET last_seen = 1 WHERE id = ?1",
            [seen.id],
        )
        .unwrap();
        for v in [seen.id, never.id] {
            db::log_event(&c, v, "sign-in", "opened their link").unwrap();
        }
        assert_eq!(db::relabel_preview_signins(&c).unwrap(), 1);
        assert_eq!(db::relabel_preview_signins(&c).unwrap(), 0, "only once");
        assert_eq!(db::events(&c, Some(seen.id), 1).unwrap()[0].kind, "sign-in");
        assert_eq!(
            db::events(&c, Some(never.id), 1).unwrap()[0].kind,
            "preview"
        );
    }

    #[test]
    fn the_activity_log_starts_with_the_history_once() {
        let c = db::open(std::path::Path::new(":memory:")).unwrap();
        db::create_volunteer(&c, "h", &"6".repeat(64)).unwrap();
        let v = db::volunteer_by_handle(&c, "h").unwrap().unwrap();
        fake_upload(&c, v.id, "inventor:P01a");
        c.execute("UPDATE uploads SET created = created - 100", [])
            .unwrap();
        db::log_event(&c, v.id, "sign-in", "opened their link (Chrome on macOS)").unwrap();
        assert_eq!(db::backfill_events(&c).unwrap(), 1, "the older upload");
        assert_eq!(db::backfill_events(&c).unwrap(), 0, "only once");
        let ev = db::events(&c, Some(v.id), 10).unwrap();
        assert_eq!(
            ev.iter().map(|e| e.kind.as_str()).collect::<Vec<_>>(),
            ["sign-in", "upload"]
        );
        assert_eq!(ev[1].detail, "inventor:P01a (x): match, booklet v1.2");
    }

    #[test]
    fn how_steps_keep_figure_references_whole() {
        assert_eq!(
            how_steps("Dimension 30: as in Fig. 1. Finish Sketch."),
            ["Dimension 30: as in Fig. 1.", "Finish Sketch."]
        );
    }

    #[test]
    fn a_covered_base_is_needed_while_its_twin_is_missing() {
        let st = bot_state(None);
        let v = bot_volunteer(&st, "labels", None, "inventor-2024");
        let other = bot_volunteer(&st, "other", None, "inventor-2024");
        let content = st.content();
        let c = st.conn().unwrap();
        let base = Step::parse("inventor-2024:P04a").unwrap();
        let twin = Step::parse("inventor-2024:P04b").unwrap();
        fake_upload(&c, other.id, &base.key());
        let p = progress(&c, &content, &v).unwrap();
        assert!(p.blockers(&twin).iter().any(|b| b.key() == base.key()));
        assert_eq!(
            p.priority(&base),
            Priority::Needed,
            "the twin starts from it"
        );
        // P04a is also the base of the assemblies that place it (A20 and up), so every file of the
        // app is sent here, not only P04's twins.
        let all = progress(&c, &content, &v).unwrap();
        for s in all.app_steps(base.app) {
            fake_upload(&c, other.id, &s.key());
        }
        let p = progress(&c, &content, &v).unwrap();
        assert_eq!(p.priority(&base), Priority::Covered);
    }

    #[test]
    fn labels_use_the_exact_flow_and_refresh_from_uploads() {
        let st = bot_state(None);
        let v = bot_volunteer(&st, "labels", None, "inventor-2025,inventor-2024");
        let other = bot_volunteer(&st, "other", None, "inventor-2024");
        let content = st.content();
        let c = st.conn().unwrap();
        let base = Step::parse("inventor-2025:P01a").unwrap();
        let target = Step::parse("inventor-2025:P02a").unwrap();
        let older = Step::parse("inventor-2024:P02a").unwrap();
        // Every 2024 file, so it isn't needed as the base of a missing twin or assembly.
        let all = progress(&c, &content, &v).unwrap();
        for s in all.app_steps(older.app) {
            fake_upload(&c, other.id, &s.key());
        }
        let p = progress(&c, &content, &v).unwrap();
        assert_eq!(p.priority(&base), Priority::Baseline);
        assert_eq!(p.priority(&target), Priority::Needed);
        assert_eq!(p.priority(&older), Priority::Covered);
        fake_upload(&c, v.id, &target.key());
        assert_eq!(
            progress(&c, &content, &v).unwrap().priority(&target),
            Priority::Needed
        );
        // Every 2025 file, so P02a isn't needed as the base of a missing file either.
        for s in progress(&c, &content, &v).unwrap().app_steps(target.app) {
            fake_upload(&c, other.id, &s.key());
        }
        assert_eq!(
            progress(&c, &content, &v).unwrap().priority(&target),
            Priority::Covered
        );
        fake_upload(&c, other.id, &base.key());
        assert_eq!(
            progress(&c, &content, &v).unwrap().priority(&base),
            Priority::Baseline
        );
    }

    #[test]
    fn next_walks_focus_baseline_redos_needed_covered_then_skipped() {
        let st = bot_state(None);
        let v = bot_volunteer(&st, "order", None, "fusion");
        let mut p = progress(&st.conn().unwrap(), &st.content(), &v).unwrap();
        let app = App::from_key("fusion").unwrap();
        // Isolate the groups from dependency ordering, which the redo tests cover separately.
        p.deps.clear();
        p.bases.clear();
        for s in &p.steps {
            p.status.insert(s.key(), Status::Done);
        }
        p.focus = vec!["F02".into()];
        p.baseline = vec!["fusion:F01a".into()];
        for (id, status, others) in [
            ("F02a", Status::Todo, 3),
            ("F01a", Status::Todo, 3),
            ("F08a", Status::Redo, 3),
            ("F12a", Status::Todo, 0),
            ("F13a", Status::Todo, 0),
            ("F03a", Status::Todo, 0),
            ("F05a", Status::Todo, 0),
            ("F04a", Status::Todo, 2),
            ("F07a", Status::Attention, 1),
            ("F09a", Status::Skipped, 0),
        ] {
            p.status.insert(format!("fusion:{id}"), status);
            p.others.insert(format!("fusion:{id}"), others);
        }
        p.needed_groups = ["F03", "F05", "F12", "F13"]
            .iter()
            .map(|r| format!("fusion:{r}"))
            .collect();
        // Needed and covered files each come in recipe order.
        for id in [
            "F02a", "F01a", "F08a", "F03a", "F05a", "F12a", "F13a", "F04a", "F07a", "F09a",
        ] {
            let next = p.next_after(app, Some("fusion:F14a")).unwrap().key();
            assert_eq!(next, format!("fusion:{id}"));
            p.status.insert(next, Status::Done);
        }
        assert!(p.next_after(app, None).is_none());
    }

    #[tokio::test]
    async fn progress_shows_the_ordered_sections_and_plain_chips() {
        let st = bot_state(None);
        let mut v = bot_volunteer(&st, "planlabels", None, "inventor-2025");
        db::set_card(&st.conn().unwrap(), v.id, "{}").unwrap();
        v.card = Some("{}".into());
        let other = bot_volunteer(&st, "coverage", None, "inventor-2025");
        {
            let c = st.conn().unwrap();
            db::set_setting(&c, "baseline_inventor", "P03b").unwrap();
            // Every P01 file, so P01a isn't needed as the base of a missing twin.
            let p01 = st.content().booklet.recipe("P01").unwrap().clone();
            for t in std::iter::once('a').chain(p01.twins.iter().map(|t| t.letter)) {
                fake_upload(&c, other.id, &format!("inventor-2025:P01{t}"));
            }
        }
        let content = st.content();
        let p = progress(&st.conn().unwrap(), &content, &v).unwrap();
        let app = App::from_key("inventor-2025").unwrap();
        let response = vol_home(State(st.clone()), Path(v.token.clone()))
            .await
            .unwrap();
        let bytes = axum::body::to_bytes(response.into_body(), 2_000_000)
            .await
            .unwrap();
        let h = std::str::from_utf8(&bytes).unwrap();
        for priority in [Priority::Baseline, Priority::Needed, Priority::Covered] {
            assert!(h.contains(priority.heading()));
            assert!(h.contains(&priority.explanation(app)));
        }
        for label in [
            "Baseline: do this",
            "We need this: prioritize",
            r#"<span class="step-label">"#,
        ] {
            assert!(!h.contains(label), "{label}");
        }
        for priority in [Priority::Baseline, Priority::Needed, Priority::Covered] {
            let left = p
                .app_steps(app)
                .iter()
                .filter(|s| p.priority(s) == priority)
                .count();
            let row = h
                .split("<li ")
                .find(|row| row.contains(priority.heading()))
                .unwrap();
            assert!(row.contains(&format!("({left} left)")), "{row}");
        }
        let next = p.next_after(app, None).unwrap();
        assert!(h.contains(&format!(
            r#"href="{}">Start with {}"#,
            vurl(&v, &format!("/step/{}", next.key())),
            p.name(next)
        )));
        let toc = toc_html(&p, &v, app, None);
        for priority in [Priority::Baseline, Priority::Needed, Priority::Covered] {
            let files: Vec<_> = p
                .app_steps(app)
                .into_iter()
                .filter(|s| p.priority(s) == priority)
                .collect();
            let left = files.iter().filter(|s| !p.finished(s)).count();
            let section = toc
                .split("<section ")
                .find(|section| section.contains(priority.heading()))
                .unwrap();
            assert!(section.contains(&format!("({left} left)")));
            assert!(section.contains(&priority.explanation(app)));
            // Every file listed in a section belongs to it; a needed group is shown whole.
            for fid in section.split(r#"class="fid">"#).skip(1) {
                let fid = fid.get(..4).unwrap();
                let s = Step::parse(&format!("inventor-2025:{fid}")).unwrap();
                assert!(
                    p.priority(&s) == priority
                        || (priority == Priority::Needed && p.needed_groups.contains(&s.group())),
                    "{fid}"
                );
            }
        }
        for label in [
            "Baseline: do this",
            "We need this: prioritize",
            r#"<span class="step-label">"#,
        ] {
            assert!(!toc.contains(label), "{label}");
        }
        // In section 2, P03's baseline twin is listed grayed, pointing back to section 1.
        let needed = toc
            .split("<section ")
            .find(|section| section.contains(Priority::Needed.heading()))
            .unwrap();
        let p03b = needed.split(r#"class="fid">P03b"#).nth(1).unwrap();
        assert!(p03b
            .split("</a>")
            .next()
            .unwrap()
            .contains("in Baseline above"));
        let before = needed.split(r#"class="fid">P03b"#).next().unwrap();
        let row = &before[before.rfind("<a ").unwrap()..];
        assert!(row.contains(r#"class="tfile locked"#), "{row}");
        // P03's baseline twin is in section 1, its Needed base file in section 2.
        assert!(
            toc.find(r#"class="fid">P03b"#).unwrap() < toc.find(r#"class="fid">P03a"#).unwrap()
        );
        for (key, label) in [("P03b", "Baseline"), ("P03a", "We need this")] {
            let response = vol_step(
                State(st.clone()),
                Path((v.token.clone(), format!("inventor-2025:{key}"))),
            )
            .await
            .unwrap();
            let bytes = axum::body::to_bytes(response.into_body(), 2_000_000)
                .await
                .unwrap();
            let html = std::str::from_utf8(&bytes).unwrap();
            assert_eq!(html.matches(r#"<span class="step-label">"#).count(), 1);
            assert!(html.contains(&format!(r#"</h1><span class="step-label">{label}</span>"#)));
        }
        fake_upload(&st.conn().unwrap(), v.id, "inventor-2025:P03b");
        let p = progress(&st.conn().unwrap(), &content, &v).unwrap();
        let h = priority_panel(&p, &v);
        assert!(h.contains(r#"class="done"><b>✓ 1. Baseline"#));
        assert!(h.contains(r#"class="current"><b>2. We need these"#));
        assert!(h.contains(r#"class="chip done"#));
        // A finished file says so instead of carrying an instruction.
        let done_chip = h
            .split(r#"class="chip done""#)
            .nth(1)
            .unwrap()
            .split("</a>")
            .next()
            .unwrap();
        assert!(
            done_chip.contains("P03b ✓") && !done_chip.contains("<span"),
            "{done_chip}"
        );
        // A finished baseline file stays in the baseline section.
        let p03b = Step::parse("inventor-2025:P03b").unwrap();
        assert!(p.finished(&p03b) && p.priority(&p03b) == Priority::Baseline);
        // Everything else too, so P02a isn't needed as the base of a missing file.
        for s in p.app_steps(app) {
            fake_upload(&st.conn().unwrap(), other.id, &s.key());
        }
        let p = progress(&st.conn().unwrap(), &content, &v).unwrap();
        let toc = toc_html(&p, &v, app, None);
        let file = toc
            .split(r#"class="fid">P02a"#)
            .nth(1)
            .unwrap()
            .split("</a>")
            .next()
            .unwrap();
        assert!(!file.contains("Already covered") && !file.contains("step-label"));
        let response = vol_step(
            State(st.clone()),
            Path((v.token.clone(), "inventor-2025:P02a".into())),
        )
        .await
        .unwrap();
        let bytes = axum::body::to_bytes(response.into_body(), 2_000_000)
            .await
            .unwrap();
        let html = std::str::from_utf8(&bytes).unwrap();
        assert!(
            html.contains(r#"</h1><span class="step-label">Already covered: do at the end</span>"#)
        );
        assert_eq!(html.matches(r#"<span class="step-label">"#).count(), 1);
        let drop = html
            .split(r#"id="drop">"#)
            .nth(1)
            .unwrap()
            .split("</div>")
            .next()
            .unwrap();
        assert!(!drop.contains("step-label") && !drop.contains("Already covered"));
        // Finish the whole baseline set: it remains in the first section.
        for step in p.app_steps(app).into_iter().filter(|s| s.recipe == "P03") {
            fake_upload(&st.conn().unwrap(), v.id, &step.key());
        }
        let p = progress(&st.conn().unwrap(), &content, &v).unwrap();
        let toc = toc_html(&p, &v, app, None);
        let baseline = toc.split("</section>").next().unwrap();
        assert!(baseline.contains("✓ 1. Baseline"));
        assert!(baseline.contains(r#"class="tid">P03</span>"#));
        for (key, label) in [("P03b", "Done"), ("P02a", "Already covered: do at the end")] {
            let response = vol_step(
                State(st.clone()),
                Path((v.token.clone(), format!("inventor-2025:{key}"))),
            )
            .await
            .unwrap();
            let bytes = axum::body::to_bytes(response.into_body(), 2_000_000)
                .await
                .unwrap();
            let html = std::str::from_utf8(&bytes).unwrap();
            assert_eq!(html.matches(r#"<span class="step-label">"#).count(), 1);
            assert!(html.contains(&format!(r#"</h1><span class="step-label">{label}</span>"#)));
        }
    }

    #[test]
    fn redos_come_after_the_baseline_before_needed_files() {
        let content = load_content(
            std::path::Path::new("../recipes.html"),
            std::path::Path::new("../expect.json"),
        )
        .unwrap();
        let c = db::open(std::path::Path::new(":memory:")).unwrap();
        db::create_volunteer(&c, "f", &"1".repeat(64)).unwrap();
        let mut v = db::volunteer_by_handle(&c, "f").unwrap().unwrap();
        db::set_apps(&c, v.id, "fusion").unwrap();
        v.apps = "fusion".into();
        for k in ["fusion:F01a", "fusion:F07a", "fusion:F08a", "fusion:F08c"] {
            fake_upload(&c, v.id, k);
        }
        ask_redo(&c, &content, &v, "fusion:F08c", "From a", false).unwrap();
        let fusion = App {
            kind: Kind::Fusion,
            year: None,
        };
        let next = |after: Option<&str>| {
            let Ok(p) = progress(&c, &content, &v) else {
                panic!("progress")
            };
            p.next_after(fusion, after).map(|s| s.key())
        };
        // The baseline first, then the redo, then Needed files from high-priority recipes.
        assert_eq!(next(None).as_deref(), Some("fusion:F01b"));
        fake_upload(&c, v.id, "fusion:F01b");
        assert_eq!(next(None).as_deref(), Some("fusion:F03a"));
        fake_upload(&c, v.id, "fusion:F03a");
        assert_eq!(next(None).as_deref(), Some("fusion:F10a"));
        fake_upload(&c, v.id, "fusion:F10a");
        assert_eq!(next(None).as_deref(), Some("fusion:F08c"));
        fake_upload(&c, v.id, "fusion:F08c");
        // Then everything else in recipe order, a, b, c… inside each group.
        let p = progress(&c, &content, &v).unwrap();
        let pos = |k: &str| p.steps.iter().position(|s| s.key() == k).unwrap();
        let mut last = 0;
        for _ in 0..20 {
            let Some(k) = next(None) else { break };
            assert!(pos(&k) > last, "{k} came out of order");
            last = pos(&k);
            fake_upload(&c, v.id, &k);
        }
    }

    #[test]
    fn fusion_flow_runs_f_then_the_common_families_then_d_then_m_and_done_ids_stay() {
        let content = load_content(
            std::path::Path::new("../recipes.html"),
            std::path::Path::new("../expect.json"),
        )
        .unwrap();
        let c = db::open(std::path::Path::new(":memory:")).unwrap();
        db::create_volunteer(&c, "fc", &"3".repeat(64)).unwrap();
        let mut v = db::volunteer_by_handle(&c, "fc").unwrap().unwrap();
        db::set_apps(&c, v.id, "fusion").unwrap();
        v.apps = "fusion".into();
        let fusion = App::from_key("fusion").unwrap();
        // An existing volunteer: some F, D and M files done before the common families were added.
        let done = ["fusion:F01a", "fusion:F01b", "fusion:D01a", "fusion:M01a"];
        for k in done {
            fake_upload(&c, v.id, k);
        }
        let p = progress(&c, &content, &v).unwrap();
        let keys: Vec<String> = p.app_steps(fusion).iter().map(|s| s.key()).collect();
        let first = |g: char| {
            keys.iter()
                .position(|k| k.starts_with(&format!("fusion:{g}")))
                .unwrap()
        };
        let last = |g: char| {
            keys.iter()
                .rposition(|k| k.starts_with(&format!("fusion:{g}")))
                .unwrap()
        };
        for w in ['F', 'P', 'X', 'E', 'S', 'A', 'D', 'M'].windows(2) {
            assert!(last(w[0]) < first(w[1]), "{} before {}", w[0], w[1]);
        }
        // S10 is marked Inventor only; the common ones Fusion applies to are in.
        for k in [
            "fusion:P01a",
            "fusion:X01a",
            "fusion:E01a",
            "fusion:S01a",
            "fusion:A01a",
        ] {
            assert!(keys.iter().any(|x| x == k), "{k}");
        }
        assert!(!keys.iter().any(|k| k == "fusion:S10a"));
        // Nothing done moves or changes id.
        for k in done {
            assert_eq!(p.of(&Step::parse(k).unwrap()), Status::Done, "{k}");
        }
        // Their next file is still the next F file; the common families come after F.
        assert_eq!(
            p.next_after(fusion, None).map(|s| s.key()).as_deref(),
            Some("fusion:F03a")
        );
        // Common recipes carry Fusion's tool table, never Inventor's tool text.
        let r = content.booklet.recipe("P03").unwrap();
        assert!(uses_common_table(Kind::Fusion, r));
    }

    #[test]
    fn a_volunteers_own_batch_comes_first() {
        let content = load_content(
            std::path::Path::new("../recipes.html"),
            std::path::Path::new("../expect.json"),
        )
        .unwrap();
        let c = db::open(std::path::Path::new(":memory:")).unwrap();
        db::create_volunteer(&c, "i", &"2".repeat(64)).unwrap();
        let mut v = db::volunteer_by_handle(&c, "i").unwrap().unwrap();
        db::set_apps(&c, v.id, "inventor-2025").unwrap();
        v.apps = "inventor-2025".into();
        let inv = App::from_key("inventor-2025").unwrap();
        let next = || {
            progress(&c, &content, &v)
                .unwrap()
                .next_after(inv, None)
                .map(|s| s.key())
        };
        assert_eq!(
            next().as_deref(),
            Some("inventor-2025:P01a"),
            "the baseline"
        );
        db::set_setting(&c, &format!("focus_{}", v.id), "S01,S08,X01").unwrap();
        assert_eq!(
            next().as_deref(),
            Some("inventor-2025:S01a"),
            "their batch, in order"
        );
        fake_upload(&c, v.id, "inventor-2025:S01a");
        assert_eq!(next().as_deref(), Some("inventor-2025:S01b"));
        fake_upload(&c, v.id, "inventor-2025:S01b");
        assert_eq!(next().as_deref(), Some("inventor-2025:S08a"));
        let p = progress(&c, &content, &v).unwrap();
        let first: Vec<&str> = p
            .first_sets()
            .iter()
            .take(3)
            .map(|(r, _)| r.id.as_str())
            .collect();
        assert_eq!(first, ["S01", "S08", "X01"]);
        assert!(priority_panel(&p, &v).contains("For you"));
    }

    #[test]
    fn a_plan_asks_for_one_flow_in_full_and_the_core_elsewhere() {
        let content = load_content(
            std::path::Path::new("../recipes.html"),
            std::path::Path::new("../expect.json"),
        )
        .unwrap();
        let c = db::open(std::path::Path::new(":memory:")).unwrap();
        db::create_volunteer(&c, "cr", &"3".repeat(64)).unwrap();
        let mut v = db::volunteer_by_handle(&c, "cr").unwrap().unwrap();
        db::set_apps(&c, v.id, "creo-13,creo-9,creo-7").unwrap();
        v.apps = "creo-13,creo-9,creo-7".into();
        let plan = Plan {
            main: "creo-13".into(),
            core: vec!["P01a".into(), "P03a".into(), "S01a".into()],
        };
        assert_eq!(Plan::parse(&plan.store()), Some(plan.clone()));
        assert_eq!(Plan::parse("creo-99|P01a"), None);
        db::set_setting(&c, &format!("plan_{}", v.id), &plan.store()).unwrap();
        let c9 = App::from_key("creo-9").unwrap();
        let c13 = App::from_key("creo-13").unwrap();
        let p = progress(&c, &content, &v).unwrap();
        assert_eq!(p.app_wanted(c9).len(), 3);
        assert!(p.app_wanted(c13).len() > 50, "every file of the main flow");
        let h = plan_panel(&p, &v).unwrap();
        assert!(h.contains("First, all of Creo 13") && h.contains("Creo 9 and Creo 7"));
        assert!(h.contains("only these 3 files"));
        // The other flows walk only their core files, then are done.
        let next = |p: &Progress| p.next_after(c9, None).map(|s| s.file_id());
        assert_eq!(next(&p).as_deref(), Some("P01a"));
        for f in ["P01a", "P03a", "S01a"] {
            fake_upload(&c, v.id, &format!("creo-9:{f}"));
        }
        let p = progress(&c, &content, &v).unwrap();
        assert_eq!(next(&p), None);
        assert_eq!(p.app_done(c9), 3);
        assert!(plan_panel(&p, &v).unwrap().contains("all in"));
        assert_eq!(oxford(&["a".into(), "b".into(), "c".into()]), "a, b, and c");
    }

    #[test]
    fn a_catia_plan_uses_one_target_release_in_full_and_core_files_elsewhere() {
        let content = load_content(
            std::path::Path::new("../recipes.html"),
            std::path::Path::new("../expect.json"),
        )
        .unwrap();
        let c = db::open(std::path::Path::new(":memory:")).unwrap();
        db::create_volunteer(&c, "cr", &"3".repeat(64)).unwrap();
        let mut v = db::volunteer_by_handle(&c, "cr").unwrap().unwrap();
        db::set_apps(&c, v.id, "catia-r2024,catia-r2020,catia-r2017").unwrap();
        v.apps = "catia-r2024,catia-r2020,catia-r2017".into();
        let plan = Plan {
            main: "catia-r2024".into(),
            core: vec!["P01a".into(), "P03a".into(), "S01a".into()],
        };
        assert_eq!(Plan::parse(&plan.store()), Some(plan.clone()));
        assert_eq!(Plan::parse("catia-r2099|P01a"), None);
        db::set_setting(&c, &format!("plan_{}", v.id), &plan.store()).unwrap();
        let other_release = App::from_key("catia-r2020").unwrap();
        let main_release = App::from_key("catia-r2024").unwrap();
        let p = progress(&c, &content, &v).unwrap();
        assert_eq!(p.app_wanted(other_release).len(), 3);
        assert!(
            p.app_wanted(main_release).len() > 50,
            "every file of the main flow"
        );
        let h = plan_panel(&p, &v).unwrap();
        assert!(
            h.contains("First, all of CATIA V5-6R2024")
                && h.contains("CATIA V5-6R2020 and CATIA V5-6R2017")
        );
        assert!(h.contains("only these 3 files"));
        // The other flows walk only their core files, then are done.
        let next = |p: &Progress| p.next_after(other_release, None).map(|s| s.file_id());
        assert_eq!(next(&p).as_deref(), Some("P01a"));
        for f in ["P01a", "P03a", "S01a"] {
            fake_upload(&c, v.id, &format!("catia-r2020:{f}"));
        }
        let p = progress(&c, &content, &v).unwrap();
        assert_eq!(next(&p), None);
        assert_eq!(p.app_done(other_release), 3);
        assert!(plan_panel(&p, &v).unwrap().contains("all in"));
        assert_eq!(oxford(&["a".into(), "b".into(), "c".into()]), "a, b, and c");
    }

    #[test]
    fn an_nx_plan_uses_one_release_in_full_and_core_files_elsewhere() {
        let content = load_content(
            std::path::Path::new("../recipes.html"),
            std::path::Path::new("../expect.json"),
        )
        .unwrap();
        let c = db::open(std::path::Path::new(":memory:")).unwrap();
        db::create_volunteer(&c, "cr", &"3".repeat(64)).unwrap();
        let mut v = db::volunteer_by_handle(&c, "cr").unwrap().unwrap();
        db::set_apps(&c, v.id, "nx-2412,nx-2007,nx-12").unwrap();
        v.apps = "nx-2412,nx-2007,nx-12".into();
        let plan = Plan {
            main: "nx-2412".into(),
            core: vec!["P01a".into(), "P03a".into(), "S01a".into()],
        };
        assert_eq!(Plan::parse(&plan.store()), Some(plan.clone()));
        assert_eq!(Plan::parse("nx-2099|P01a"), None);
        db::set_setting(&c, &format!("plan_{}", v.id), &plan.store()).unwrap();
        let other_release = App::from_key("nx-2007").unwrap();
        let main_release = App::from_key("nx-2412").unwrap();
        let p = progress(&c, &content, &v).unwrap();
        assert_eq!(p.app_wanted(other_release).len(), 3);
        assert!(
            p.app_wanted(main_release).len() > 50,
            "every file of the main flow"
        );
        let h = plan_panel(&p, &v).unwrap();
        assert!(h.contains("First, all of NX 2412") && h.contains("NX 2007 and NX 12"));
        assert!(h.contains("only these 3 files"));
        // The other flows walk only their core files, then are done.
        let next = |p: &Progress| p.next_after(other_release, None).map(|s| s.file_id());
        assert_eq!(next(&p).as_deref(), Some("P01a"));
        for f in ["P01a", "P03a", "S01a"] {
            fake_upload(&c, v.id, &format!("nx-2007:{f}"));
        }
        let p = progress(&c, &content, &v).unwrap();
        assert_eq!(next(&p), None);
        assert_eq!(p.app_done(other_release), 3);
        assert!(plan_panel(&p, &v).unwrap().contains("all in"));
        assert_eq!(oxford(&["a".into(), "b".into(), "c".into()]), "a, b, and c");
    }

    #[test]
    fn after_the_baseline_groups_with_a_missing_file_come_first() {
        let content = load_content(
            std::path::Path::new("../recipes.html"),
            std::path::Path::new("../expect.json"),
        )
        .unwrap();
        let c = db::open(std::path::Path::new(":memory:")).unwrap();
        let fusion = App {
            kind: Kind::Fusion,
            year: None,
        };
        let make = |h: &str| {
            db::create_volunteer(&c, h, &format!("{h:0>64}")).unwrap();
            let mut v = db::volunteer_by_handle(&c, h).unwrap().unwrap();
            db::set_apps(&c, v.id, "fusion").unwrap();
            v.apps = "fusion".into();
            v
        };
        let (first, second) = (make("firsthelper"), make("secondhelper"));
        // Only two of the high-priority sets, so the rest can be ordered by coverage.
        db::set_setting(&c, "baseline_fusion", "F01a").unwrap();
        for k in ["fusion:F01a", "fusion:F01b", "fusion:F02a", "fusion:F03a"] {
            fake_upload(&c, first.id, k);
        }
        fake_upload(&c, second.id, "fusion:F01a");
        let Ok(p) = progress(&c, &content, &second) else {
            panic!("progress")
        };
        let order: Vec<String> = {
            let mut done = vec![];
            let mut p = p;
            for _ in 0..3 {
                let Some(n) = p.next_after(fusion, None).map(|s| s.key()) else {
                    break;
                };
                done.push(n.clone());
                p.status.insert(n, Status::Done);
            }
            done
        };
        // Groups with a missing file come first, whole and in recipe order: F02a is covered,
        // but F02b isn't, so F02 starts from F02a.
        let p = progress(&c, &content, &second).unwrap();
        let pos = |k: &str| p.steps.iter().position(|s| s.key() == k).unwrap();
        assert_eq!(order.first().map(String::as_str), Some("fusion:F02a"));
        assert!(
            order.windows(2).all(|w| pos(&w[0]) < pos(&w[1])),
            "{order:?}"
        );
        assert!(
            order
                .iter()
                .all(|k| p.needed_groups.contains(&Step::parse(k).unwrap().group())),
            "{order:?}"
        );
        assert_eq!(
            baseline_for(&c, Kind::Inventor),
            ["P01a", "P01b", "P03a", "S01a", "A01a"]
        );
    }

    #[test]
    fn a_redo_reopens_the_base_and_its_twins_wait_for_it() {
        let content = load_content(
            std::path::Path::new("../recipes.html"),
            std::path::Path::new("../expect.json"),
        )
        .unwrap();
        let c = db::open(std::path::Path::new(":memory:")).unwrap();
        db::create_volunteer(&c, "t", &"0".repeat(64)).unwrap();
        let mut v = db::volunteer_by_handle(&c, "t").unwrap().unwrap();
        db::set_apps(&c, v.id, "inventor").unwrap();
        v.apps = "inventor".into();
        for k in ["inventor:P01a", "inventor:P01b", "inventor:P04a"] {
            fake_upload(&c, v.id, k);
        }
        assert!(ask_redo(&c, &content, &v, "inventor:P01a", " ", true).is_err());
        assert!(ask_redo(&c, &content, &v, "inventor:P02a", "x", false).is_err());
        let asked = ask_redo(&c, &content, &v, "inventor:P01a", "Move it", true).unwrap();
        assert_eq!(asked, ["inventor:P01a", "inventor:P01b"]);

        let Ok(p) = progress(&c, &content, &v) else {
            panic!("progress")
        };
        let st = |p: &Progress, k: &str| p.of(&Step::parse(k).unwrap());
        assert_eq!(st(&p, "inventor:P01a"), Status::Redo);
        assert_eq!(st(&p, "inventor:P01b"), Status::Redo);
        assert_eq!(st(&p, "inventor:P04a"), Status::Done);
        assert_eq!(
            p.next_after(
                App {
                    kind: Kind::Inventor,
                    year: None
                },
                None
            )
            .map(|s| s.key())
            .as_deref(),
            Some("inventor:P01a")
        );
        assert_eq!(p.blockers(&Step::parse("inventor:P01b").unwrap()).len(), 1);
        // Redone files get new names, never the first one's.
        assert_eq!(
            p.name(&Step::parse("inventor:P01a").unwrap()),
            "P01a-v2.ipt"
        );
        assert_eq!(p.prev_fid(&Step::parse("inventor:P01a").unwrap()), "P01a");
        assert_eq!(p.name(&Step::parse("inventor:P04a").unwrap()), "P04a.ipt");
        let twin = &p.redos["inventor:P01b"].reason;
        assert!(
            twin.contains("new P01a-v2") && twin.ends_with("Save As P01b-v2.ipt."),
            "{twin}"
        );
        assert!(same_name("p01a v2.IPT", "P01a-v2.ipt") && !same_name("P01a.ipt", "P01a-v2.ipt"));

        // The redone base clears its redo and frees the twin's.
        fake_upload(&c, v.id, "inventor:P01a");
        let Ok(p) = progress(&c, &content, &v) else {
            panic!("progress")
        };
        assert_eq!(st(&p, "inventor:P01a"), Status::Done);
        assert!(p
            .blockers(&Step::parse("inventor:P01b").unwrap())
            .is_empty());
        assert_eq!(
            p.next_after(
                App {
                    kind: Kind::Inventor,
                    year: None
                },
                Some("inventor:P01a")
            )
            .map(|s| s.key())
            .as_deref(),
            Some("inventor:P01b")
        );
        assert_eq!(resolve_step(&content, &v, "P01b").unwrap(), "inventor:P01b");

        // A second redo goes one version up; the name stays after the redo is answered.
        ask_redo(&c, &content, &v, "inventor:P01a", "Again", false).unwrap();
        let Ok(p) = progress(&c, &content, &v) else {
            panic!("progress")
        };
        assert_eq!(
            p.name(&Step::parse("inventor:P01a").unwrap()),
            "P01a-v3.ipt"
        );
        assert_eq!(
            p.prev_fid(&Step::parse("inventor:P01a").unwrap()),
            "P01a-v2"
        );
        fake_upload(&c, v.id, "inventor:P01a");
        // Withdrawing takes back only the open one (P01b); P01a keeps its answered names.
        for r in db::redos_for(&c, v.id).unwrap() {
            db::withdraw_redo(&c, v.id, r.id).unwrap();
        }
        let Ok(p) = progress(&c, &content, &v) else {
            panic!("progress")
        };
        assert_eq!(
            p.name(&Step::parse("inventor:P01a").unwrap()),
            "P01a-v3.ipt"
        );
        assert_eq!(p.name(&Step::parse("inventor:P01b").unwrap()), "P01b.ipt");
        assert_eq!(db::redos_for(&c, v.id).unwrap().len(), 2);
    }
    fn progress_fixture() -> serde_json::Value {
        serde_json::json!({"schema":"dutchman.submission-progress/1","submission":1,"sha256":"a".repeat(64),"measured_at":"2026-11-18T23:30:00Z","trigger":"nightly","dutchman":{"version":"0.2.11","commit":"0475e435","released":false},"solidcraft":"0.44.1","steps":{"opens":{"ok":false},"converts":{"ok":true,"mode":"partial_history"},"step_match":{"status":"partial","has_step":true},"placements":{"placed":1,"total":29,"assumed":0},"history":{"mapped":4,"rebuilt":0,"total":4}},"features":[{"ordinal":1,"name":"Split 1","kind":"split_body","status":"blocked","reason":"Not supported yet","loss_codes":["fusion/history.profile-native"]},{"ordinal":2,"name":"Split 2","kind":"split_body","status":"geometry","reason":"Geometry only","loss_codes":[]},{"ordinal":3,"name":"Remove 1","kind":"remove_body","status":"blocked","reason":"Not supported yet","loss_codes":[]}],"losses":[{"code":"fusion/history.profile-native","count":1}]})
    }

    #[tokio::test]
    async fn bot_progress_identifies_designs_and_submissions() {
        let st = bot_state(Some("bot-secret"));
        let owner = bot_volunteer(&st, "test", None, "");
        {
            let c = st.conn().unwrap();
            c.execute("INSERT INTO bundles(id,volunteer_id,original_name,size,sha256,created,status) VALUES(5,?1,'designs.zip',6,'zip',0,'done')", [owner.id]).unwrap();
            for (id, bundle, name, ext, is_test) in [
                (1, Some(5), "x.f3d", "f3d", 0),
                (2, Some(5), "x.SLDPRT", "SLDPRT", 0),
                (3, None, "K12g.convert.json", "json", 0),
                (4, None, "x.jpg", "jpg", 0),
                (5, None, "test.f3d", "f3d", 1),
            ] {
                c.execute("INSERT INTO pairs(id,bundle_id,discord_user_id,source,program,native_ext,native_sha256,native_size,native_name,created,updated,is_test) VALUES(?1,?2,'12345678901234567','discord','Unknown',?3,?4,3,?5,0,0,?6)", rusqlite::params![id,bundle,ext,id.to_string().repeat(64),name,is_test]).unwrap();
            }
        }
        let response = bot_call(&st, "/api/bot/progress", Some("bot-secret"), None).await;
        assert_eq!(response.status(), StatusCode::OK);
        let body = pair_json(response).await;
        let cards = body["cards"].as_array().unwrap();
        assert_eq!(cards.len(), 2);
        for (card, (id, design, submission, ext, file)) in cards.iter().zip([
            (1, true, "bundle:5", "f3d", "x.f3d"),
            (2, true, "bundle:5", "sldprt", "x.SLDPRT"),
        ]) {
            assert_eq!(card["pair"], id);
            assert_eq!(card["design"], design);
            assert_eq!(card["submission"], submission);
            assert_eq!(card["ext"], ext);
            assert_eq!(card["file"], file);
            assert_eq!(card["has_step"], false);
            assert_eq!(card["discord_user_id"], "12345678901234567");
            assert_eq!(card["steps"], serde_json::json!({"received":true}));
            assert!(card["url"].as_str().unwrap().contains("/s/"));
        }
    }

    #[tokio::test]
    async fn progress_snapshot_agrees_with_step_attached_later() {
        let mut st = bot_state(Some("bot-secret"));
        Arc::get_mut(&mut st).unwrap().large_check_token = Some("worker-secret".into());
        st.conn().unwrap().execute("INSERT INTO pairs(id,discord_user_id,source,program,native_ext,native_sha256,native_size,native_name,created,updated) VALUES(1,'12345678901234567','discord','Fusion','f3d',?1,3,'Design.f3d',0,0)", ["a".repeat(64)]).unwrap();
        let mut v = progress_fixture();
        v["steps"]["step_match"]["has_step"] = serde_json::json!(false);
        v["steps"]["step_match"]["status"] = serde_json::json!("not_checked");
        assert_eq!(
            bot_call(
                &st,
                "/api/check/progress/1",
                Some("worker-secret"),
                Some(&v.to_string())
            )
            .await
            .status(),
            StatusCode::NO_CONTENT
        );
        // Attach a STEP to the existing pair, as the attach path does.
        st.conn().unwrap().execute("UPDATE pairs SET step_sha256=?1, step_size=3, step_name='Design.step', updated=1 WHERE id=1", ["b".repeat(64)]).unwrap();
        let pairs = pair_json(
            bot_call(
                &st,
                "/api/check/progress/pairs",
                Some("worker-secret"),
                None,
            )
            .await,
        )
        .await;
        assert_eq!(pairs["pairs"][0]["has_step"], true);
        assert_eq!(pairs["pairs"][0]["step_sha256"], "b".repeat(64));
        let response = bot_call(
            &st,
            "/api/check/progress/1",
            Some("worker-secret"),
            Some(&v.to_string()),
        )
        .await;
        assert_eq!(response.status(), StatusCode::CONFLICT);
        assert_eq!(
            pair_json(response).await,
            serde_json::json!({"error":format!("step mismatch: pair has a STEP (sha {}) but snapshot has_step=false", "b".repeat(64))})
        );
        v["steps"]["step_match"]["has_step"] = serde_json::json!(true);
        let response = bot_call(
            &st,
            "/api/check/progress/1",
            Some("worker-secret"),
            Some(&v.to_string()),
        )
        .await;
        assert_eq!(response.status(), StatusCode::CONFLICT);
        assert!(pair_json(response).await["error"]
            .as_str()
            .unwrap()
            .contains("not_checked"));
        let cards =
            pair_json(bot_call(&st, "/api/bot/progress", Some("bot-secret"), None).await).await;
        assert_eq!(cards["cards"][0]["has_step"], true);
        assert_eq!(
            db::progress_snapshots(&st.conn().unwrap(), 1)
                .unwrap()
                .len(),
            1
        );
    }

    fn progress_rebuilt_fixture() -> serde_json::Value {
        let mut v = progress_fixture();
        let mut features = Vec::new();
        for (kind, count) in [
            ("base_feature", 3),
            ("chamfer", 1),
            ("extrude", 32),
            ("sketch", 34),
        ] {
            for _ in 0..count {
                features.push(serde_json::json!({"ordinal":features.len() + 1,"name":kind,"kind":kind,"status":"rebuilt","reason":"","loss_codes":[]}));
            }
        }
        v["features"] = serde_json::json!(features);
        v
    }

    #[tokio::test]
    async fn progress_first_snapshot_is_now_until_a_later_snapshot_changes() {
        let st = bot_state(Some("bot-secret"));
        st.conn().unwrap().execute("INSERT INTO pairs(id,discord_user_id,source,program,native_ext,native_sha256,native_size,native_name,created,updated) VALUES(1,'12345678901234567','discord','Fusion','f3d',?1,3,'Design.f3d',0,0)", ["a".repeat(64)]).unwrap();
        let expected =
            "Now: 70 features rebuild: Base feature ×3, Chamfer, Extrude ×32, Sketch ×34";
        let mut v = progress_rebuilt_fixture();
        let first = crate::progress::validate(v.to_string().as_bytes()).unwrap();
        assert_eq!(crate::progress::changes(None, &first), [expected]);
        let cards =
            pair_json(bot_call(&st, "/api/bot/progress", Some("bot-secret"), None).await).await;
        assert!(cards["cards"][0]["now"].is_null());
        assert!(cards["cards"][0]["latest_change"].is_null());
        db::progress_store(&st.conn().unwrap(), 1, &v.to_string()).unwrap();
        let cards =
            pair_json(bot_call(&st, "/api/bot/progress", Some("bot-secret"), None).await).await;
        assert_eq!(cards["cards"][0]["now"], expected);
        assert!(cards["cards"][0]["latest_change"].is_null());
        let token = db::progress_token(&st.conn().unwrap(), 1).unwrap();
        let response = bot_call(&st, &format!("/s/{token}"), None, None).await;
        assert_eq!(response.status(), StatusCode::OK);
        let html = String::from_utf8(
            axum::body::to_bytes(response.into_body(), 100000)
                .await
                .unwrap()
                .to_vec(),
        )
        .unwrap();
        assert!(html.contains(&format!("2026-11-18T23:30:00Z: {expected}")));
        assert!(!html.contains("70 more features rebuild"));
        // A later measurement of identical progress still has no change to announce.
        v["measured_at"] = serde_json::json!("2026-11-19T00:00:00Z");
        db::progress_store(&st.conn().unwrap(), 1, &v.to_string()).unwrap();
        let cards =
            pair_json(bot_call(&st, "/api/bot/progress", Some("bot-secret"), None).await).await;
        assert_eq!(cards["cards"][0]["now"], expected);
        assert!(cards["cards"][0]["latest_change"].is_null());
        let mut feature = v["features"][0].clone();
        feature["ordinal"] = serde_json::json!(71);
        v["features"].as_array_mut().unwrap().push(feature);
        v["measured_at"] = serde_json::json!("2026-11-20T00:00:00Z");
        db::progress_store(&st.conn().unwrap(), 1, &v.to_string()).unwrap();
        let cards =
            pair_json(bot_call(&st, "/api/bot/progress", Some("bot-secret"), None).await).await;
        assert_eq!(
            cards["cards"][0]["latest_change"],
            "1 more feature rebuilds: Base feature"
        );
    }

    #[test]
    fn progress_validation_changes_and_milestones() {
        use crate::progress::{changes, milestones, validate};
        let v = progress_fixture();
        let old = validate(v.to_string().as_bytes()).unwrap();
        let mut offset = v.clone();
        offset["measured_at"] = serde_json::json!("2026-11-18T18:30:00-05:00");
        assert!(validate(offset.to_string().as_bytes()).is_ok());
        offset["measured_at"] = serde_json::json!("2026-11-18T18:30:00+99:00");
        assert!(validate(offset.to_string().as_bytes()).is_err());
        assert!(changes(Some(&old), &old).is_empty());
        assert_eq!(
            crate::progress::dated_changes(None, &old),
            Vec::<String>::new()
        );
        assert!(milestones(&old).is_empty());
        for (key, bad_value) in [
            ("schema", serde_json::json!("bad")),
            ("submission", serde_json::json!("pair-1")),
            ("measured_at", serde_json::json!("2026-02-30T01:01:01Z")),
            ("solidcraft", serde_json::json!("a".repeat(2049))),
            ("sha256", serde_json::json!("x".repeat(64))),
        ] {
            let mut bad = v.clone();
            bad[key] = bad_value;
            let error = validate(bad.to_string().as_bytes()).unwrap_err();
            assert!(error.contains(key), "{key}: {error}");
        }
        for (pointer, value, field) in [
            (
                "/steps/converts/mode",
                serde_json::json!("unknown"),
                "steps.converts.mode",
            ),
            (
                "/steps/history/mapped",
                serde_json::json!(5),
                "steps.history.mapped",
            ),
            (
                "/steps/placements/assumed",
                serde_json::json!(30),
                "steps.placements.assumed",
            ),
            ("/dutchman/commit", serde_json::json!(""), "dutchman.commit"),
            (
                "/features/1/name",
                serde_json::json!(42),
                "features[1].name",
            ),
            (
                "/features/1/reason",
                serde_json::json!("a\nb"),
                "features[1].reason",
            ),
        ] {
            let mut bad = v.clone();
            *bad.pointer_mut(pointer).unwrap() = value;
            let error = validate(bad.to_string().as_bytes()).unwrap_err();
            assert!(error.contains(field), "{field}: {error}");
        }
        let mut too_many = v.clone();
        too_many["features"] = serde_json::json!(vec![v["features"][0].clone(); 5001]);
        assert!(validate(too_many.to_string().as_bytes()).is_err());
        assert!(validate(&vec![b' '; 2 * 1024 * 1024 + 1]).is_err());
        let mut bad = v.clone();
        bad["steps"]["history"]["rebuilt"] = serde_json::json!(5);
        assert!(validate(bad.to_string().as_bytes()).is_err());
        let mut bad = v.clone();
        bad["features"][0]["status"] = serde_json::json!("unknown");
        assert!(validate(bad.to_string().as_bytes()).is_err());
        let mut bad = v.clone();
        bad["features"][1]["ordinal"] = serde_json::json!(1);
        assert!(validate(bad.to_string().as_bytes()).is_err());
        let mut next = old.clone();
        for f in &mut next.features {
            f.status = "rebuilt".into();
            f.reason.clear();
        }
        next.steps.opens.ok = true;
        next.steps.step_match.status = "verified".into();
        next.steps.placements.as_mut().unwrap().placed = 29;
        next.steps.history.rebuilt = 4;
        next.dutchman.released = true;
        assert_eq!(
            changes(Some(&old), &next),
            [
                "3 more features rebuild: Remove body, Split body ×2",
                "Now opens in Dutchman",
                "Shape now matches your STEP",
                "All 29 parts placed",
                "Now in Dutchman 0.2.11"
            ]
        );
        assert_eq!(
            milestones(&next),
            [
                "shape",
                "placed",
                "history25",
                "history50",
                "history75",
                "history100",
                "released"
            ]
        );
        let initial = changes(None, &next);
        assert_eq!(
            initial[0],
            "Now: 3 features rebuild: Remove body, Split body ×2"
        );
        assert_eq!(&initial[1..], &changes(Some(&old), &next)[1..]);
        assert!(crate::progress::dated_changes(Some(&old), &next)
            .iter()
            .all(|line| line.starts_with("2026-11-18T23:30:00Z: ")));
        assert!(changes(Some(&next), &next).is_empty());
        for (rebuilt, expected) in [
            (0, vec![]),
            (1, vec!["history25"]),
            (2, vec!["history25", "history50"]),
            (3, vec!["history25", "history50", "history75"]),
        ] {
            let mut s = old.clone();
            s.steps.history.rebuilt = rebuilt;
            assert_eq!(milestones(&s), expected);
        }
        let mut assumed = old.clone();
        assumed.steps.placements.as_mut().unwrap().placed = 29;
        assumed.steps.placements.as_mut().unwrap().assumed = 21;
        assert!(!milestones(&assumed).contains(&"placed"));
        assert!(!changes(Some(&old), &assumed)
            .iter()
            .any(|s| s.contains("parts placed")));
        let mut confirmed = assumed.clone();
        confirmed.steps.placements.as_mut().unwrap().assumed = 0;
        assert!(milestones(&confirmed).contains(&"placed"));
        assert_eq!(changes(Some(&assumed), &confirmed), ["All 29 parts placed"]);
        assert!(changes(Some(&confirmed), &confirmed).is_empty());
        let mut verified = assumed.clone();
        verified.steps.step_match.status = "verified".into();
        assert!(milestones(&verified).contains(&"placed"));
        assert!(changes(Some(&assumed), &verified).contains(&"All 29 parts placed".into()));
        verified.steps.placements.as_mut().unwrap().placed = 28;
        assert!(!milestones(&verified).contains(&"placed"));
        let mut single = next.clone();
        single.steps.placements = None;
        assert!(!milestones(&single).contains(&"placed"));
        let mut empty = old.clone();
        empty.steps.history.total = 0;
        assert!(milestones(&empty).is_empty());
        let mut release = next.clone();
        release.dutchman.version = "0.2.12".into();
        assert_eq!(changes(Some(&next), &release), ["Now in Dutchman 0.2.12"]);
        let mut regressed = next.clone();
        regressed.features[0].status = "geometry".into();
        assert!(changes(Some(&next), &regressed).is_empty());
        assert_eq!(
            changes(Some(&regressed), &next),
            ["1 more feature rebuilds: Split body"]
        );
    }

    #[tokio::test]
    async fn progress_worker_bot_and_private_card_contract() {
        use tower::ServiceExt;
        let mut st = bot_state(Some("bot-secret"));
        let dir = std::env::temp_dir().join(format!("fx-progress-{:032x}", rand::random::<u128>()));
        std::fs::create_dir_all(dir.join("pairs/1")).unwrap();
        let state = Arc::get_mut(&mut st).unwrap();
        state.large_check_token = Some("worker-secret".into());
        state.check_token = Some("vm-secret".into());
        state.data_dir = dir.clone();
        let volunteer = bot_volunteer(&st, "progress-maker", Some("maker"), "");
        {
            let c = st.conn().unwrap();
            c.execute("INSERT INTO pairs(id,discord_user_id,source,program,native_ext,native_sha256,native_size,step_sha256,step_size,native_name,step_name,created,updated) VALUES(1,'12345678901234567','discord','Fusion','f3z',?1,3,?2,3,'Tripteron.f3z','Tripteron.step',0,0)",rusqlite::params!["a".repeat(64),"b".repeat(64)]).unwrap();
            for (id, test) in [(2, 0), (3, 1)] {
                c.execute("INSERT INTO pairs(id,volunteer_id,source,program,native_ext,native_sha256,native_size,created,updated,is_test) VALUES(?1,?2,'portal','Fusion','f3d',?3,3,0,0,?4)",rusqlite::params![id,volunteer.id,id.to_string().repeat(64),test]).unwrap();
            }
        }
        std::fs::write(dir.join("pairs/1/native.f3z"), b"CAD").unwrap();
        std::fs::write(dir.join("pairs/1/step.step"), b"STEP").unwrap();
        std::fs::write(dir.join("pairs/1/preview.png"), b"PNG").unwrap();
        for token in [None, Some("bot-secret"), Some("vm-secret")] {
            assert_eq!(
                bot_call(&st, "/api/check/progress/pairs", token, None)
                    .await
                    .status(),
                StatusCode::NOT_FOUND
            );
        }
        let pairs = pair_json(
            bot_call(
                &st,
                "/api/check/progress/pairs",
                Some("worker-secret"),
                None,
            )
            .await,
        )
        .await;
        assert_eq!(pairs["pairs"].as_array().unwrap().len(), 2);
        assert_eq!(pairs["pairs"][0]["created"], "1970-01-01T00:00:00Z");
        for (file, expected) in [("native", b"CAD".as_slice()), ("step", b"STEP".as_slice())] {
            let r = bot_call(
                &st,
                &format!("/api/check/progress/pairs/1/{file}"),
                Some("worker-secret"),
                None,
            )
            .await;
            assert_eq!(r.status(), StatusCode::OK);
            assert_eq!(
                axum::body::to_bytes(r.into_body(), 4096)
                    .await
                    .unwrap()
                    .as_ref(),
                expected
            );
        }
        let cards =
            pair_json(bot_call(&st, "/api/bot/progress", Some("bot-secret"), None).await).await;
        assert_eq!(cards["cards"].as_array().unwrap().len(), 1);
        assert_eq!(
            cards["cards"][0]["steps"],
            serde_json::json!({"received":true})
        );
        assert!(cards["cards"][0]["measured_at"].is_null());
        let url = cards["cards"][0]["url"].as_str().unwrap();
        assert!(url.starts_with(&format!("{}/s/", crate::progress_base_url())));
        assert!(!cards.to_string().contains("tailb5574c"));
        let path = format!("/s/{}", url.rsplit('/').next().unwrap());
        assert_eq!(path.len(), 46);
        let again =
            pair_json(bot_call(&st, "/api/bot/progress", Some("bot-secret"), None).await).await;
        assert_eq!(again, cards);
        let mut v = progress_fixture();
        v["steps"]["placements"] = serde_json::json!({"placed":29,"total":29,"assumed":21});
        for _ in 0..2 {
            assert_eq!(
                bot_call(
                    &st,
                    "/api/check/progress/1",
                    Some("worker-secret"),
                    Some(&v.to_string())
                )
                .await
                .status(),
                StatusCode::NO_CONTENT
            );
        }
        assert_eq!(
            db::progress_snapshots(&st.conn().unwrap(), 1)
                .unwrap()
                .len(),
            1
        );
        let cards =
            pair_json(bot_call(&st, "/api/bot/progress", Some("bot-secret"), None).await).await;
        assert_eq!(
            cards["cards"][0]["steps"]["placed"],
            serde_json::json!([8, 29])
        );
        assert_eq!(cards["cards"][0]["steps"]["assumed"], 21);
        assert!(!cards["cards"][0]["milestones"]
            .as_array()
            .unwrap()
            .contains(&serde_json::json!("placed")));
        let mut bad = v.clone();
        bad["schema"] = serde_json::json!("bad");
        let response = bot_call(
            &st,
            "/api/check/progress/1",
            Some("worker-secret"),
            Some(&bad.to_string()),
        )
        .await;
        assert_eq!(response.status(), StatusCode::BAD_REQUEST);
        assert_eq!(response.headers()[header::CONTENT_TYPE], "application/json");
        assert_eq!(
            pair_json(response).await,
            serde_json::json!({"error":"unsupported schema"})
        );
        bad = v.clone();
        bad["features"][1]["name"] = serde_json::json!("");
        let response = bot_call(
            &st,
            "/api/check/progress/1",
            Some("worker-secret"),
            Some(&bad.to_string()),
        )
        .await;
        assert_eq!(response.status(), StatusCode::BAD_REQUEST);
        assert_eq!(response.headers()[header::CONTENT_TYPE], "application/json");
        assert_eq!(
            pair_json(response).await,
            serde_json::json!({"error":"invalid feature: name is empty at index 1"})
        );
        bad = v.clone();
        bad["sha256"] = serde_json::json!("c".repeat(64));
        let response = bot_call(
            &st,
            "/api/check/progress/1",
            Some("worker-secret"),
            Some(&bad.to_string()),
        )
        .await;
        assert_eq!(response.status(), StatusCode::CONFLICT);
        assert_eq!(response.headers()[header::CONTENT_TYPE], "application/json");
        assert_eq!(
            pair_json(response).await,
            serde_json::json!({"error":"sha256 differs from pair"})
        );
        // Auth failures, download failures, extractor rejections, and wrong methods.
        for (method, path, token, expected) in [
            (
                "GET",
                "/api/check/progress/pairs",
                None,
                StatusCode::NOT_FOUND,
            ),
            (
                "GET",
                "/api/check/progress/pairs/999/native",
                Some("worker-secret"),
                StatusCode::NOT_FOUND,
            ),
            (
                "GET",
                "/api/check/progress/pairs/2/native",
                Some("worker-secret"),
                StatusCode::NOT_FOUND,
            ),
            (
                "GET",
                "/api/check/progress/pairs/1/unknown",
                Some("worker-secret"),
                StatusCode::NOT_FOUND,
            ),
            (
                "GET",
                "/api/check/progress/pairs/bad/native",
                Some("worker-secret"),
                StatusCode::BAD_REQUEST,
            ),
            (
                "POST",
                "/api/check/progress/bad",
                Some("worker-secret"),
                StatusCode::BAD_REQUEST,
            ),
            (
                "DELETE",
                "/api/check/progress/pairs",
                Some("worker-secret"),
                StatusCode::METHOD_NOT_ALLOWED,
            ),
        ] {
            let mut request = axum::http::Request::builder().method(method).uri(path);
            if let Some(token) = token {
                request = request.header(header::AUTHORIZATION, format!("Bearer {token}"));
            }
            let response = router(st.clone())
                .oneshot(request.body(axum::body::Body::empty()).unwrap())
                .await
                .unwrap();
            assert_eq!(response.status(), expected, "{method} {path}");
            assert_eq!(response.headers()[header::CONTENT_TYPE], "application/json");
            let body = pair_json(response).await;
            assert_eq!(body.as_object().unwrap().len(), 1);
            assert!(!body["error"].as_str().unwrap().is_empty());
        }
        assert_eq!(
            bot_call(
                &st,
                "/api/check/progress/999",
                Some("worker-secret"),
                Some(&v.to_string())
            )
            .await
            .status(),
            StatusCode::NOT_FOUND
        );
        assert_eq!(
            bot_call(
                &st,
                "/api/check/progress/1",
                Some("worker-secret"),
                Some(&" ".repeat(2 * 1024 * 1024 + 1))
            )
            .await
            .status(),
            StatusCode::BAD_REQUEST
        );
        let request=axum::http::Request::builder().method("PUT").uri("/api/check/progress/loss-links").header(header::AUTHORIZATION,"Bearer worker-secret").body(axum::body::Body::from(r#"{"fusion/history":{"title":"Track support","url":"https://github.com/dutchman-cad/dutchman/issues/1"}}"#)).unwrap();
        assert_eq!(
            router(st.clone()).oneshot(request).await.unwrap().status(),
            StatusCode::NO_CONTENT
        );
        let r = bot_call(&st, &path, None, None).await;
        assert_eq!(r.status(), StatusCode::OK);
        assert_eq!(r.headers()["X-Robots-Tag"], "noindex, nofollow");
        assert_eq!(r.headers()[header::CACHE_CONTROL], "private, no-store");
        assert_eq!(r.headers()["Referrer-Policy"], "no-referrer");
        let html = String::from_utf8(
            axum::body::to_bytes(r.into_body(), 100000)
                .await
                .unwrap()
                .to_vec(),
        )
        .unwrap();
        assert!(html.contains("<li>🔄 8 of 29 parts confirmed in place, 21 assumed</li>"));
        assert!(!html.contains("✅ Every part placed"));
        assert!(html.contains("Track support"));
        assert!(!html.contains("tailb5574c"));
        assert!(html.contains("data:image/png;base64,"));
        assert!(html.contains("❌ not yet"));
        assert!(html.contains("🟡 geometry only"));
        assert!(!html.contains("fonts.googleapis.com"));
        let malformed = bot_call(&st, "/s/%FF", None, None).await;
        assert_eq!(malformed.status(), StatusCode::NOT_FOUND);
        assert!(axum::body::to_bytes(malformed.into_body(), 1000)
            .await
            .unwrap()
            .is_empty());
        let wrong = bot_call(&st, &format!("/s/{}", "z".repeat(43)), None, None).await;
        let unknown = bot_call(&st, "/unknown-progress-route", None, None).await;
        assert_eq!(wrong.status(), unknown.status());
        // Axum materializes Content-Length: 0 for the handler's empty body,
        // but leaves it to HTTP serialization for the router's fallback.
        let mut wrong_headers = wrong.headers().clone();
        let mut unknown_headers = unknown.headers().clone();
        wrong_headers.remove(header::CONTENT_LENGTH);
        unknown_headers.remove(header::CONTENT_LENGTH);
        assert_eq!(wrong_headers, unknown_headers);
        assert_eq!(
            axum::body::to_bytes(wrong.into_body(), 100000)
                .await
                .unwrap(),
            axum::body::to_bytes(unknown.into_body(), 100000)
                .await
                .unwrap()
        );
        // Updated snapshots drive the card, reached milestones, and plain latest change.
        let mut next = v.clone();
        next["measured_at"] = serde_json::json!("2026-11-19T00:00:00Z");
        next["steps"]["placements"] = serde_json::Value::Null;
        next["steps"]["step_match"]["status"] = serde_json::json!("verified");
        next["steps"]["history"]["rebuilt"] = serde_json::json!(4);
        next["dutchman"]["released"] = serde_json::json!(true);
        next["features"][0]["name"] = serde_json::json!("<script>evil()</script>");
        next["features"][0]["status"] = serde_json::json!("rebuilt");
        next["features"][0]["reason"] = serde_json::json!("");
        assert_eq!(
            bot_call(
                &st,
                "/api/check/progress/1",
                Some("worker-secret"),
                Some(&next.to_string())
            )
            .await
            .status(),
            StatusCode::NO_CONTENT
        );
        let cards =
            pair_json(bot_call(&st, "/api/bot/progress", Some("bot-secret"), None).await).await;
        assert_eq!(
            cards["cards"][0]["milestones"],
            serde_json::json!([
                "shape",
                "history25",
                "history50",
                "history75",
                "history100",
                "released"
            ])
        );
        assert_eq!(
            cards["cards"][0]["latest_change"],
            "1 more feature rebuilds: Split body"
        );
        let page = bot_call(&st, &path, None, None).await;
        let html = String::from_utf8(
            axum::body::to_bytes(page.into_body(), 100000)
                .await
                .unwrap()
                .to_vec(),
        )
        .unwrap();
        assert!(html.contains("✅ rebuilt"));
        assert!(html.contains("&lt;script&gt;evil()&lt;/script&gt;"));
        assert!(!html.contains("Every part placed"));
        assert!(html.contains("In a released Dutchman (0.2.11)"));
        assert_eq!(
            db::progress_snapshots(&st.conn().unwrap(), 1)
                .unwrap()
                .len(),
            2
        );
        // A replacement is atomic and removes obsolete loss-link entries.
        for (body, status) in [
            (
                r#"{"bad":{"title":"unsafe","url":"javascript:alert(1)"}}"#,
                StatusCode::BAD_REQUEST,
            ),
            ("{}", StatusCode::NO_CONTENT),
        ] {
            let request = axum::http::Request::builder()
                .method("PUT")
                .uri("/api/check/progress/loss-links")
                .header(header::AUTHORIZATION, "Bearer worker-secret")
                .body(axum::body::Body::from(body))
                .unwrap();
            let response = router(st.clone()).oneshot(request).await.unwrap();
            assert_eq!(response.status(), status);
            if status == StatusCode::BAD_REQUEST {
                assert_eq!(response.headers()[header::CONTENT_TYPE], "application/json");
                let body = pair_json(response).await;
                assert!(body["error"].as_str().unwrap().contains("url"));
                assert!(body["error"].as_str().unwrap().contains("bad"));
            }
        }
        assert!(db::progress_loss_links(&st.conn().unwrap())
            .unwrap()
            .is_empty());
        // Portal pairs become bot cards after their volunteer's Discord identity is known.
        db::match_discord(&st.conn().unwrap(), "maker", "22345678901234567").unwrap();
        let cards =
            pair_json(bot_call(&st, "/api/bot/progress", Some("bot-secret"), None).await).await;
        assert_eq!(cards["cards"].as_array().unwrap().len(), 2);
        assert_eq!(
            cards["cards"][0]["steps"]["history"],
            serde_json::json!([4, 4])
        );
        assert_eq!(cards["cards"][0]["measured_at"], next["measured_at"]);
        assert_eq!(
            bot_call(&st, "/api/bot/progress", None, None)
                .await
                .status(),
            StatusCode::NOT_FOUND
        );
        std::fs::remove_dir_all(dir).unwrap();
    }

    #[tokio::test]
    async fn favicon_files_are_public_and_every_page_links_them() {
        let st = pair_state();
        for (path, kind) in [
            ("/favicon.ico", "image/x-icon"),
            ("/favicon.svg", "image/svg+xml"),
            ("/favicon-32.png", "image/png"),
            ("/apple-touch-icon.png", "image/png"),
        ] {
            let r = owner_call(&st, path, None).await;
            assert_eq!(r.status(), StatusCode::OK, "{path}");
            assert_eq!(r.headers()[header::CONTENT_TYPE], kind, "{path}");
            let body = axum::body::to_bytes(r.into_body(), 2_000_000)
                .await
                .unwrap();
            assert!(body.len() > 100, "{path}");
            if path == "/favicon.ico" {
                assert_eq!(&body[..4], &[0, 0, 1, 0]);
            }
        }
        for path in ["/", "/builders/"] {
            let html = owner_text(owner_call(&st, path, None).await).await;
            assert!(html.contains(crate::html::ICON_TAGS), "{path}");
        }
        assert!(include_str!("../../recipes.html").contains(crate::html::ICON_TAGS));
        std::fs::remove_dir_all(&st.data_dir).unwrap();
    }
    #[tokio::test]
    async fn fonts_are_self_hosted_and_no_page_asks_google() {
        let st = pair_state();
        for file in [
            "plex-sans-v23-latin.woff2",
            "plex-mono-v23-400-latin.woff2",
            "plex-mono-v23-500-latin.woff2",
            "archivo-v25-latin.woff2",
        ] {
            let r = owner_call(&st, &format!("/assets/fonts/{file}"), None).await;
            assert_eq!(r.status(), StatusCode::OK, "{file}");
            assert_eq!(r.headers()[header::CONTENT_TYPE], "font/woff2", "{file}");
            assert_eq!(
                r.headers()[header::CACHE_CONTROL],
                "public, max-age=31536000, immutable",
                "{file}"
            );
            let body = axum::body::to_bytes(r.into_body(), 2_000_000)
                .await
                .unwrap();
            assert_eq!(&body[..4], b"wOF2", "{file}");
        }
        for file in ["OFL-IBM-Plex.txt", "OFL-Archivo.txt"] {
            let r = owner_call(&st, &format!("/assets/fonts/{file}"), None).await;
            assert_eq!(r.status(), StatusCode::OK, "{file}");
            let text = owner_text(r).await;
            assert!(text.contains("SIL OPEN FONT LICENSE Version 1.1"), "{file}");
        }
        for path in ["/assets/fonts/nope.woff2", "/assets/fonts/..%2Fweb.rs"] {
            let r = owner_call(&st, path, None).await;
            assert_eq!(r.status(), StatusCode::NOT_FOUND, "{path}");
        }
        // Every page that uses the families points at the portal's own copy, never at a font CDN.
        let shell = crate::html::page("t", "", "<p>x</p>");
        assert!(shell.contains("/assets/fonts/plex-sans-v23-latin.woff2"));
        for path in ["/", "/builders/", "/builders/fusion/"] {
            let html = owner_text(owner_call(&st, path, None).await).await;
            assert!(
                !html.contains("fonts.googleapis.com") && !html.contains("fonts.gstatic.com"),
                "{path}"
            );
        }
        for html in [
            shell.as_str(),
            crate::html::progress_page("<p>x</p>").as_str(),
            crate::html::fixture_page("t", "", "", "<p>x</p>").as_str(),
            include_str!("../../recipes.html"),
            include_str!("../assets/og-card.html"),
            include_str!("html.rs")
                .split("#[cfg(test)]")
                .next()
                .unwrap(),
        ] {
            assert!(!html.contains("fonts.googleapis.com"));
            assert!(!html.contains("fonts.gstatic.com"));
        }
        std::fs::remove_dir_all(&st.data_dir).unwrap();
    }

    // ---------- the public Recipes section ----------

    /// A portal with the small test booklet, two builders' capability lists, a reference drawing and a published
    /// scoreboard folder. `Score` rows hold results of programs; `private_results` hold numbers only.
    fn recipes_state() -> Arc<AppState> {
        let mut st = pair_state();
        let state = Arc::get_mut(&mut st).unwrap();
        state.booklet_path = state.data_dir.join("recipes.html");
        state.expect_path = state.data_dir.join("expect.json");
        let dir = state.data_dir.clone();
        std::fs::write(
            &state.booklet_path,
            include_str!("../tests/fixtures/recipes-site.html"),
        )
        .unwrap();
        std::fs::write(
            &state.expect_path,
            r#"{"files":{
"P04a":{"volume":6000,"bbox":[[-10,-15,0],[10,15,10]]},
"P04b":{"volume":5987.5,"size":[20,30,10]},
"S02a":{"solidworks_sheet":{"thickness":2,"bend_radius":1,"k_factor":0.44},"manual":"We check the bend transition by hand."},
"W01f":{"volume":791.888,"solidworks_size":[57.023,2,59.512],"solidworks_volume":791.9,"solidworks_why":"SolidWorks' helix is a little shorter."}
}}"#,
        )
        .unwrap();
        std::fs::create_dir_all(dir.join("drawings")).unwrap();
        std::fs::write(dir.join("drawings/P04a.png"), b"png").unwrap();
        let caps = |app: &str, list: &str| {
            std::fs::create_dir_all(dir.join("builders").join(app)).unwrap();
            std::fs::write(dir.join("builders").join(app).join("capability.json"), list).unwrap();
        };
        caps(
            "inventor",
            r#"{"P04a":{"scripted":true,"why_not":""},"P04b":{"scripted":true,"why_not":""},"P04c":{"scripted":true,"why_not":""},"P04d":{"scripted":true,"why_not":"","min_version":2022}}"#,
        );
        caps(
            "solidworks",
            r#"{"P04a":{"scripted":true,"why_not":""},"P04b":{"scripted":false,"why_not":"the fillet type cannot be scripted yet"},"P04c":{"scripted":true,"why_not":"builds only with the window visible","visible_only":true},"S02h":{"scripted":true,"why_not":""}}"#,
        );
        st
    }

    /// Publishes a scoreboard folder the way the publisher lays it out.
    fn publish_scoreboard(st: &AppState, score: &str, files: &str, on_disk: &[&str]) {
        let dir = st.data_dir.join("scoreboard");
        std::fs::create_dir_all(dir.join("files")).unwrap();
        std::fs::write(dir.join("score.json"), score).unwrap();
        std::fs::write(dir.join("public-files.json"), files).unwrap();
        for name in on_disk {
            std::fs::write(dir.join("files").join(name), b"file").unwrap();
        }
    }

    const RECIPES_SCORE: &str = r#"{"generated_at":"2026-11-23T17:45:17Z",
"recipes":[{"id":"P04a","programs":["Inventor","SolidWorks"]}],
"rows":[
{"recipe":"P04a","program":"Inventor","status":"Full history","credit":"Helper","render":"img/result-1.png","app":"inventor-2025"},
{"recipe":"P04a","program":"SolidWorks","status":"Partial history","credit":"Helper","app":"solidworks-2024"}],
"private_results":[
{"recipe":"P04b","program":"SolidWorks","app":"solidworks-2026","status":"Failing","rebuilt":0,"total":0},
{"recipe":"P04b","program":"SolidWorks","app":"solidworks-2025","status":"Geometry only","rebuilt":0,"total":0}]}"#;

    const RECIPES_FILES: &str = r#"{"files":[
{"file":"inventor-2025_P04a.ipt","recipe":"P04a","app":"inventor-2025","consent":"cc0","bytes":2000,"verdict":"match"},
{"file":"inventor-2025_P04a.step","recipe":"P04a","app":"inventor-2025","consent":"cc0","bytes":1500000,"verdict":"built"},
{"file":"held-back.ipt","recipe":"P04c","app":"inventor-2025","consent":"private","bytes":9,"verdict":"match"},
{"file":"../score.json","recipe":"P04d","app":"inventor-2025","consent":"cc0","bytes":9,"verdict":"match"},
{"file":"missing-on-disk.ipt","recipe":"P04e","app":"inventor-2025","consent":"cc0","bytes":9,"verdict":"match"}]}"#;

    #[tokio::test]
    async fn recipes_index_lists_every_recipe_by_family_with_status_chips() {
        let st = recipes_state();
        publish_scoreboard(&st, RECIPES_SCORE, RECIPES_FILES, &[]);
        let r = scoreboard_get(&st, "/recipes").await;
        assert_eq!(r.status(), StatusCode::OK);
        let html = owner_text(r).await;
        for want in [
            "<html lang=\"en\">",
            "<section class=\"fam\" id=\"fam-P\"><h2>P · Parts",
            "<section class=\"fam\" id=\"fam-S\"><h2>S · Sheet metal",
            "href=\"/recipes/P04\"",
            "href=\"/recipes/S02\"",
            "href=\"/recipes/P14\"",
            "Block 20 × 30 × 10 with a fillet on the top edge.",
            // The thumbnail is the reference drawing of the base file.
            "src=\"/drawings/P04a.png\"",
            // Search needs JS, so the box starts hidden and the whole list is already in the page.
            "id=\"rsearch\"",
            "hidden>",
            "data-q=\"p04 block 20",
            "href=\"/booklet.pdf\"",
            "Results as of 2026-11-23",
        ] {
            assert!(html.contains(want), "missing {want}");
        }
        // Inventor has a full result for P04a, one of 5 files: some results; SolidWorks has one of five too.
        assert!(html.contains("Inv 1/5"), "{html}");
        assert!(
            html.contains("SW 2/5"),
            "the private result of P04b counts as a number: {html}"
        );
        // A recipe without a thumbnail has none.
        assert!(html.contains("<span class=\"rl-thumb\"></span>"));
        // The same route works with a trailing slash and the scoreboard folder missing.
        assert_eq!(
            scoreboard_get(&st, "/recipes/").await.status(),
            StatusCode::OK
        );
        std::fs::remove_dir_all(st.data_dir.join("scoreboard")).unwrap();
        let bare = owner_text(scoreboard_get(&st, "/recipes").await).await;
        assert!(bare.contains("href=\"/recipes/P04\"") && !bare.contains("Results as of"));
        std::fs::remove_dir_all(&st.data_dir).unwrap();
    }

    #[tokio::test]
    async fn a_recipe_page_shows_steps_numbers_statuses_with_reasons_and_cc0_files() {
        let st = recipes_state();
        publish_scoreboard(
            &st,
            RECIPES_SCORE,
            RECIPES_FILES,
            &[
                "inventor-2025_P04a.ipt",
                "inventor-2025_P04a.step",
                "held-back.ipt",
            ],
        );
        let html = owner_text(scoreboard_get(&st, "/recipes/P04").await).await;
        for want in [
            // The recipe's steps and its twins, from the booklet.
            "Block 20 × 30 × 10 with a fillet on the top edge.",
            "Sketch on XY, extrude 10, then add the fillet.",
            "chamfer 1 instead of the fillet",
            "variable fillet R3 to R1",
            "id=\"P04e\"",
            "High priority",
            "href=\"/booklet.pdf\"",
            // The figure the recipe points to, with its shared definitions.
            "id=\"figdefs\"",
            // Expected numbers in plain words; the browser formats them for its own locale.
            "Its volume is <span class=\"num\" data-n=\"6000\">6000</span> cubic millimeters",
            "It reaches x from <span class=\"num\" data-n=\"-10\">−10</span> to <span class=\"num\" data-n=\"10\">10</span>",
            "It measures <span class=\"num\" data-n=\"20\">20</span> × <span class=\"num\" data-n=\"30\">30</span> × <span class=\"num\" data-n=\"10\">10</span> mm",
            "toLocaleString",
            "No numbers are fixed for this file",
            // Reference drawing of the base file.
            "alt=\"Reference drawing of P04a\"",
            // The tool tables: only the rows naming P04, for the programs that have a table.
            "SolidWorks: the tools for P04",
            "Fillet (Constant size)",
            "Creo: the tools for P04",
            "Round",
        ] {
            assert!(html.contains(want), "missing {want}");
        }
        assert!(
            !html.contains("Extruded Boss/Base"),
            "general rows are not repeated"
        );
        // Each state, with its reason: built, not scripted, needs a visible window, not in this program.
        let row = |id: &str, program: &str| -> String {
            let start = html.find(&format!("id=\"{id}\"")).unwrap();
            let block = &html[start..];
            let end = block.find("</article>").unwrap();
            let block = &block[..end];
            let from = block.find(&format!(">{program}</a></th>")).unwrap();
            let tail = &block[from..];
            tail[..tail.find("</tr>").unwrap()].to_string()
        };
        let built = row("P04a", "SolidWorks");
        assert!(
            built.contains("built") && built.contains("partial"),
            "{built}"
        );
        assert!(built.contains("href=\"/scoreboard/#P04a\""));
        let not_scripted = row("P04b", "SolidWorks");
        assert!(not_scripted.contains("not scripted"));
        assert!(not_scripted.contains("the fillet type cannot be scripted yet"));
        assert!(not_scripted.contains("(2 results)") && not_scripted.contains("geometry only"));
        let window = row("P04c", "SolidWorks");
        assert!(
            window.contains("needs a visible window")
                && window.contains("builds only with the window visible")
        );
        assert!(row("P04d", "Inventor").contains("Needs Inventor 2022 or newer."));
        // main now lists P04d among the Onshape builder's files (portal/src/onshape-files.txt)
        assert!(!row("P04d", "Onshape").contains("not in this program"));
        assert!(row("P04a", "Creo").contains("There is no Fixture Builder for Creo yet"));
        assert!(row("P04a", "Inventor").contains("full"));
        // CC0 downloads are the public URLs of the listed files, with their program and size.
        let a = {
            let start = html.find("id=\"P04a\"").unwrap();
            html[start..start + html[start..].find("</article>").unwrap()].to_string()
        };
        assert!(a.contains("href=\"/scoreboard/files/inventor-2025_P04a.ipt\""));
        assert!(a.contains("href=\"/scoreboard/files/inventor-2025_P04a.step\""));
        assert!(a.contains("Inventor 2025, 2 kB, check: match") && a.contains("1.5 MB"));
        assert!(a.contains("Released by their authors under CC0 1.0"));
        // What is not released has no link: a private consent entry, an unsafe name, a file that is not there.
        assert!(!html.contains("held-back.ipt"));
        assert!(!html.contains("score.json\""));
        assert!(!html.contains("missing-on-disk.ipt"));
        assert!(html.contains("No public CC0 file for this one yet."));
        // The link works: the scoreboard route serves the released file.
        let file = scoreboard_get(&st, "/scoreboard/files/inventor-2025_P04a.ipt").await;
        assert_eq!(file.status(), StatusCode::OK);
        std::fs::remove_dir_all(&st.data_dir).unwrap();
    }

    #[tokio::test]
    async fn a_skipped_twin_is_not_needed_with_the_booklets_own_sentence() {
        let st = recipes_state();
        publish_scoreboard(&st, RECIPES_SCORE, RECIPES_FILES, &[]);
        let html = owner_text(scoreboard_get(&st, "/recipes/S02").await).await;
        let start = html.find("id=\"S02i\"").unwrap();
        let block = &html[start..start + html[start..].find("</article>").unwrap()];
        let from = block.find(">SolidWorks</a></th>").unwrap();
        let sw = &block[from..from + block[from..].find("</tr>").unwrap()];
        assert!(sw.contains("not needed"), "{sw}");
        assert!(sw.contains(
            "S02i has no SolidWorks equivalent (Edge Flange has no Bend Transition): skip it"
        ));
        // Other programs do not skip it, and the twin before it is not skipped in SolidWorks.
        let from = block.find(">Inventor</a></th>").unwrap();
        let inventor = &block[from..from + block[from..].find("</tr>").unwrap()];
        assert!(!inventor.contains("not needed"), "{inventor}");
        let h = &html[html.find("id=\"S02h\"").unwrap()..];
        let h = &h[h.find(">SolidWorks</a></th>").unwrap()..];
        assert!(h[..h.find("</tr>").unwrap()].contains("built"));
        // The sheet settings and the by-hand check are said in words.
        assert!(
            html.contains("Sheet settings: thickness <span class=\"num\" data-n=\"2\">2</span> mm")
        );
        assert!(html.contains("K-factor <span class=\"num\" data-n=\"0.44\">0.44</span>"));
        assert!(
            html.contains("A person checks this by hand: We check the bend transition by hand.")
        );
        std::fs::remove_dir_all(&st.data_dir).unwrap();
    }

    #[tokio::test]
    async fn private_results_never_produce_a_download_link() {
        let st = recipes_state();
        // Only numbers-only private results, and a builder file sitting where one could be (it is not listed).
        publish_scoreboard(
            &st,
            r#"{"rows":[],"private_results":[
{"recipe":"P04a","program":"SolidWorks","app":"solidworks-2026","status":"Full history","file":"solidworks-2026_P04a.sldprt","url":"https://example.invalid/private.sldprt"},
{"recipe":"P04b","program":"Inventor","app":"inventor-2025","status":"Full history","path":"files/inventor-2025_P04b.ipt"}]}"#,
            r#"{"files":[]}"#,
            &["solidworks-2026_P04a.sldprt", "inventor-2025_P04b.ipt"],
        );
        let html = owner_text(scoreboard_get(&st, "/recipes/P04").await).await;
        // The results count as numbers...
        assert!(html.contains(">full</a>"));
        // ...and nothing links to a file, or even names one.
        for bad in [
            "/scoreboard/files/",
            "solidworks-2026_P04a.sldprt",
            "inventor-2025_P04b.ipt",
            "example.invalid",
            "download=",
        ] {
            assert!(!html.contains(bad), "{bad}");
        }
        assert!(html.contains("No public CC0 file for this one yet."));
        let index = owner_text(scoreboard_get(&st, "/recipes").await).await;
        assert!(!index.contains("/scoreboard/files/") && !index.contains("sldprt"));
        // A score.json that is not valid JSON is the same as none.
        std::fs::write(st.data_dir.join("scoreboard/score.json"), "not json").unwrap();
        assert_eq!(
            scoreboard_get(&st, "/recipes/P04").await.status(),
            StatusCode::OK
        );
        std::fs::remove_dir_all(&st.data_dir).unwrap();
    }

    #[cfg(unix)]
    #[tokio::test]
    async fn recipes_do_not_read_a_scoreboard_folder_that_is_a_link() {
        let st = recipes_state();
        let elsewhere = st.data_dir.join("private");
        std::fs::create_dir_all(elsewhere.join("files")).unwrap();
        std::fs::write(elsewhere.join("score.json"), RECIPES_SCORE).unwrap();
        std::fs::write(elsewhere.join("public-files.json"), RECIPES_FILES).unwrap();
        std::fs::write(elsewhere.join("files/inventor-2025_P04a.ipt"), b"x").unwrap();
        std::os::unix::fs::symlink(&elsewhere, st.data_dir.join("scoreboard")).unwrap();
        let html = owner_text(scoreboard_get(&st, "/recipes/P04").await).await;
        assert!(!html.contains("/scoreboard/files/") && html.contains("none yet"));
        std::fs::remove_dir_all(&st.data_dir).unwrap();
    }

    #[tokio::test]
    async fn solidworks_numbers_are_said_in_words_and_unknown_recipes_are_404() {
        let st = recipes_state();
        let e = &st.content().expect["W01f"];
        let words = recipes::expected_words(Some(e)).concat();
        assert!(
            words.contains("In SolidWorks the part starts turned"),
            "{words}"
        );
        assert!(words.contains(
            "In SolidWorks the volume is <span class=\"num\" data-n=\"791.9\">791.9</span> mm³"
        ));
        assert!(words.contains("SolidWorks&#39; helix is a little shorter."));
        // A twin ID goes to its recipe's page, at the twin.
        let r = scoreboard_get(&st, "/recipes/P04c").await;
        assert_eq!(r.status(), StatusCode::SEE_OTHER);
        assert_eq!(r.headers()[header::LOCATION], "/recipes/P04#P04c");
        for missing in [
            "/recipes/Z99",
            "/recipes/P99",
            "/recipes/P04z",
            "/recipes/P14b",
            "/recipes/p04",
            "/recipes/P044",
            "/recipes/..%2fexpect.json",
            "/recipes/P04%2f..",
        ] {
            let r = scoreboard_get(&st, missing).await;
            assert_eq!(r.status(), StatusCode::NOT_FOUND, "{missing}");
        }
        // The recipes are public: no sign-in, no cookie.
        let r = scoreboard_get(&st, "/recipes/P04").await;
        assert_eq!(r.status(), StatusCode::OK);
        assert!(!r.headers().contains_key(header::SET_COOKIE));
        assert!(include_str!("../deploy/stack/Caddyfile").contains("/recipes /recipes/*"));
        std::fs::remove_dir_all(&st.data_dir).unwrap();
    }

    #[test]
    fn scoreboard_program_names_and_grades_map_to_the_portals_own() {
        assert_eq!(recipes::program_key("Alibre Design"), Some("alibre"));
        assert_eq!(recipes::program_key("Solid Edge"), Some("solidedge"));
        assert_eq!(recipes::program_key("FreeCAD"), Some("freecad"));
        assert_eq!(recipes::program_key("Unknown CAD"), None);
        use recipes::Grade;
        assert!(Grade::Full < Grade::Partial && Grade::Failing < Grade::Awaiting);
        assert_eq!(Grade::from_status("Geometry only").label(), "geometry only");
        assert_eq!(
            Grade::from_status("Awaiting reader").label(),
            "awaiting a reader"
        );
    }

    #[tokio::test]
    async fn the_front_page_and_the_recipe_pages_link_to_each_other_and_the_booklet() {
        let st = recipes_state();
        let Html(front) = root(State(st.clone())).await;
        assert!(front.contains("href=\"/recipes\""));
        let page = owner_text(scoreboard_get(&st, "/recipes/P04").await).await;
        assert!(page.contains("href=\"/booklet.pdf\"") && page.contains("href=\"/recipes\""));
        std::fs::remove_dir_all(&st.data_dir).unwrap();
    }

    #[tokio::test]
    async fn recipe_pages_have_finger_sized_status_marks_and_crumbs() {
        let st = recipes_state();
        let page = owner_text(scoreboard_get(&st, "/recipes/P04").await).await;
        // 40 px hit areas for the status marks, the crumb links, the download buttons and the summaries.
        for rule in [
            ".recipes .mark{display:inline-flex;align-items:center;justify-content:center;min-height:40px;min-width:40px;",
            ".recipes nav.crumbs a{display:inline-flex;align-items:center;min-height:40px}",
            ".recipes summary{padding:8px 0;min-height:40px}",
            ".recipes .dl a{display:inline-flex;align-items:center;min-height:40px;",
        ] {
            assert!(page.contains(rule), "{rule}");
        }
        std::fs::remove_dir_all(&st.data_dir).unwrap();
    }
}
