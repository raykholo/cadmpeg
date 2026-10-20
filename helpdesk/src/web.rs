//! HTTP handlers: the volunteer flow and the admin pages.

use crate::ai::{self, Ai};
use crate::booklet::Booklet;
use crate::check::{self, Expect, ExpectFile, Measured, Outcome, Tools, Verdict};
use crate::db::{self, Question, Upload, Volunteer};
use crate::html::{ago, date, esc, esc_lines, page, strip_tags};
use crate::steps::{self, App, Step};
use axum::extract::{DefaultBodyLimit, Multipart, Path, State};
use axum::http::{header, StatusCode};
use axum::response::{Html, IntoResponse, Redirect, Response};
use axum::routing::{get, post};
use axum::{Form, Json, Router};
use rusqlite::Connection;
use serde::Deserialize;
use sha2::{Digest, Sha256};
use std::collections::HashMap;
use std::path::PathBuf;
use std::sync::{Arc, Mutex, MutexGuard, RwLock};
use std::time::SystemTime;

pub const MAX_CAD_BYTES: usize = 50 * 1024 * 1024;
pub const MAX_SHOT_BYTES: usize = 8 * 1024 * 1024;
const MAX_TEXT: usize = 4000;

pub struct Content {
    pub booklet: Booklet,
    pub expect: HashMap<String, Expect>,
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
    pub admin_token: String,
}

fn mtime(p: &std::path::Path) -> Option<SystemTime> {
    std::fs::metadata(p).and_then(|m| m.modified()).ok()
}

pub fn load_content(booklet: &std::path::Path, expect: &std::path::Path) -> Result<Content, String> {
    let src = std::fs::read_to_string(booklet).map_err(|e| format!("{}: {e}", booklet.display()))?;
    let b = crate::booklet::parse(&src)?;
    let ex: ExpectFile = match std::fs::read_to_string(expect) {
        Ok(t) => serde_json::from_str(&t).map_err(|e| format!("{}: {e}", expect.display()))?,
        Err(_) => ExpectFile::default(),
    };
    Ok(Content {
        booklet: b,
        expect: ex.files.into_iter().collect(),
        stamp: (mtime(booklet), mtime(expect)),
    })
}

pub struct AppError(StatusCode, String);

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

fn not_found() -> AppError {
    AppError(StatusCode::NOT_FOUND, "This link isn't valid. Ask for a new one.".into())
}

fn bad(msg: &str) -> AppError {
    AppError(StatusCode::BAD_REQUEST, msg.into())
}

type St = State<Arc<AppState>>;
type R = Result<Response, AppError>;

impl AppState {
    fn conn(&self) -> Result<MutexGuard<'_, Connection>, AppError> {
        self.db.lock().map_err(|_| AppError(StatusCode::INTERNAL_SERVER_ERROR, "database lock".into()))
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

    fn volunteer(&self, token: &str) -> Result<Volunteer, AppError> {
        if token.len() < 32 {
            return Err(not_found());
        }
        let c = self.conn()?;
        let v = db::volunteer_by_token(&c, token)?.ok_or_else(not_found)?;
        db::touch(&c, v.id)?;
        Ok(v)
    }

    fn admin(&self, token: &str) -> Result<(), AppError> {
        if token.len() >= 32 && token == self.admin_token {
            Ok(())
        } else {
            Err(not_found())
        }
    }
}

pub fn router(state: Arc<AppState>) -> Router {
    Router::new()
        .route("/", get(root))
        .route("/robots.txt", get(|| async { "User-agent: *\nDisallow: /\n" }))
        .route("/v/{token}", get(vol_home))
        .route("/v/{token}/card", post(vol_card))
        .route("/v/{token}/about", get(vol_about))
        .route("/v/{token}/apps", get(vol_apps_page).post(vol_apps))
        .route("/v/{token}/flow/{app}", get(vol_flow).post(vol_flow_version))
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
        .route("/admin/{atoken}/v/{handle}", get(admin_vol))
        .route("/admin/{atoken}/q/{qid}/answer", post(admin_answer))
        .route("/admin/{atoken}/shot/{qid}", get(admin_shot))
        .route("/admin/{atoken}/file/{uid}", get(admin_file))
        .layer(DefaultBodyLimit::max(MAX_CAD_BYTES + 1024 * 1024))
        .with_state(state)
}

async fn root() -> Html<String> {
    Html(page(
        "Helpdesk",
        "",
        "<h1>CAD Fixture Recipes helpdesk</h1><p>This site works with a personal link. If you are helping out and lost yours, ask in Discord for a new one.</p>",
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
}

struct Progress {
    steps: Vec<Step>,
    status: HashMap<String, Status>,
    latest: HashMap<String, Upload>,
}

impl Progress {
    fn of(&self, s: &Step) -> Status {
        self.status.get(&s.key()).copied().unwrap_or(Status::Todo)
    }

    fn app_steps(&self, app: App) -> Vec<&Step> {
        self.steps.iter().filter(|s| s.app == app).collect()
    }

    /// The next file to do in this app's flow, starting after `current`.
    fn next_after(&self, app: App, current: Option<&str>) -> Option<&Step> {
        let steps = self.app_steps(app);
        let start = current
            .and_then(|k| steps.iter().position(|s| s.key() == k))
            .map(|i| i + 1)
            .unwrap_or(0);
        let all: Vec<&Step> = steps[start..].iter().chain(steps[..start].iter()).copied().collect();
        for want in [Status::Todo, Status::Attention, Status::Skipped] {
            if let Some(s) = all.iter().find(|s| self.of(s) == want) {
                return Some(s);
            }
        }
        None
    }

    fn done_count(&self) -> usize {
        self.steps
            .iter()
            .filter(|s| matches!(self.of(s), Status::Done | Status::Unchecked))
            .count()
    }

    fn app_done(&self, app: App) -> usize {
        self.app_steps(app)
            .into_iter()
            .filter(|s| matches!(self.of(s), Status::Done | Status::Unchecked))
            .count()
    }
}

fn progress(c: &Connection, content: &Content, v: &Volunteer) -> Result<Progress, AppError> {
    let apps = steps::parse_apps(&v.apps);
    let steps = steps::steps_for(&content.booklet, &apps);
    let mut latest: HashMap<String, Upload> = HashMap::new();
    for u in db::uploads_for(c, v.id)? {
        latest.insert(u.step.clone(), u);
    }
    let mut status = HashMap::new();
    for s in db::skips_for(c, v.id)? {
        status.insert(s, Status::Skipped);
    }
    for (k, u) in &latest {
        let st = match u.verdict.as_str() {
            "match" => Status::Done,
            "mismatch" if u.kept => Status::Done,
            "mismatch" => Status::Attention,
            _ => Status::Unchecked,
        };
        status.insert(k.clone(), st);
    }
    Ok(Progress { steps, status, latest })
}

fn chip_class(s: Status) -> &'static str {
    match s {
        Status::Todo => "",
        Status::Done => "done",
        Status::Unchecked => "unchecked",
        Status::Attention => "attn",
        Status::Skipped => "skip",
    }
}

// ---------- volunteer pages ----------

fn vurl(v: &Volunteer, rest: &str) -> String {
    format!("/v/{}{}", v.token, rest)
}

fn top_right(v: &Volunteer) -> String {
    format!(r#"<a href="{}">My progress</a>"#, vurl(v, ""))
}

async fn vol_home(State(st): St, Path(token): Path<String>) -> R {
    let v = st.volunteer(&token)?;
    let content = st.content();
    if v.card.is_none() {
        return Ok(Html(card_page(&v, &content.booklet)).into_response());
    }
    if steps::parse_apps(&v.apps).is_empty() {
        return Ok(Html(apps_page(&v)).into_response());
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
    for app in steps::parse_apps(&v.apps) {
        let total = p.app_steps(app).len();
        let done = p.app_done(app);
        let pct = if total == 0 { 0 } else { done * 100 / total };
        let ver = versions
            .get(app.key())
            .map(|x| x.strip_prefix(app.label()).unwrap_or(x).trim().to_string())
            .filter(|x| !x.is_empty())
            .map(|x| format!(" <span class=\"muted\">· {}</span>", esc(&x)))
            .unwrap_or_default();
        body.push_str(&format!(
            r#"<div class="panel"><h2 style="margin-top:0">{label}{ver}</h2><b>{done} of {total} files done</b><div class="meter"><i style="width:{pct}%"></i></div>"#,
            label = app.label()
        ));
        match p.next_after(app, None) {
            Some(n) => body.push_str(&format!(
                r#"<div class="row"><a class="btn" href="{}">{} {}: {}</a></div>"#,
                vurl(&v, &format!("/flow/{}", app.key())),
                if done == 0 { "Start" } else { "Continue" },
                app.label(),
                esc(&n.file_name())
            )),
            None => body.push_str(&format!(
                "<p class=\"ok\"><b>{} flow done. Thank you!</b> Everything you uploaded is already with us.</p>",
                app.label()
            )),
        }
        body.push_str("<details><summary>All files</summary><div class=\"chips\" style=\"margin-top:8px\">");
        for s in p.app_steps(app) {
            body.push_str(&format!(
                r#"<a class="chip {}" href="{}">{}</a>"#,
                chip_class(p.of(s)),
                vurl(&v, &format!("/step/{}", s.key())),
                esc(&s.file_id())
            ));
        }
        body.push_str("</div></details></div>");
    }
    let answered: Vec<&Question> = qs.iter().filter(|q| q.answer.is_some() || q.ai_answer.is_some()).collect();
    if !answered.is_empty() {
        body.push_str("<h2>Answers to your questions</h2>");
        for q in answered.iter().rev().take(5) {
            if let Some(s) = Step::parse(&q.step) {
                body.push_str(&format!(
                    r#"<p><a href="{}#help">{} ({})</a>: {}</p>"#,
                    vurl(&v, &format!("/step/{}", s.key())),
                    esc(&s.file_id()),
                    s.app.label(),
                    esc(&truncate(&q.text, 80))
                ));
            }
        }
    }
    body.push_str(&format!(
        r#"<p class="muted" style="margin-top:20px">Green: done. Grey: received, we check it by hand. Red: needs another look. Yellow: skipped for now.</p>
<p><a href="{}">Add or remove an app</a> · <a href="{}">{}</a></p>"#,
        vurl(&v, "/apps"),
        vurl(&v, "/about"),
        if card_json(&v).get("cc0").and_then(|x| x.as_bool()).unwrap_or(false) {
            "Your files: public test collection (CC0). Change"
        } else {
            "Your files: private, testing only. Change"
        }
    ));
    Ok(Html(page("My progress", &top_right(&v), &body)).into_response())
}

fn truncate(s: &str, n: usize) -> String {
    if s.chars().count() <= n {
        s.to_string()
    } else {
        format!("{}…", s.chars().take(n).collect::<String>())
    }
}

/// Three small pictures of the whole job: build, make the twin, upload and get checked.
/// Our own drawings; no app screenshots or icons.
const WELCOME_ART: &str = r##"<div class="steps3">
<figure class="art"><svg viewBox="10 72 180 150" role="img" aria-label="A small block, 20 by 30 by 10 millimetres">
<polygon points="110,88 165.4,120 82.3,168 26.9,136" fill="#e2efe9" stroke="#1d2321" stroke-width="1.5"/>
<polygon points="26.9,168 82.3,200 82.3,168 26.9,136" fill="#c9dfd5" stroke="#1d2321" stroke-width="1.5"/>
<polygon points="165.4,152 82.3,200 82.3,168 165.4,120" fill="#b3d1c4" stroke="#1d2321" stroke-width="1.5"/>
<text x="96" y="218" text-anchor="middle" class="lbl">20 × 30 × 10 mm</text>
</svg><figcaption><b>1 · Build a tiny part</b>Follow the recipe on screen. Example: <span class="mono">P01a</span> is a 20 × 30 mm rectangle pulled up 10 mm.</figcaption></figure>
<figure class="art"><svg viewBox="10 72 180 150" role="img" aria-label="The same block, now 12 millimetres tall">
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
<div><b>By hand, from the default millimetre template</b><p>Start each new part from your app's standard metric (mm) template, and build it yourself: no scripts, macros, plugins, AI tools, or downloaded or library parts. Templates carry their own materials and settings into the file, so the default keeps everyone's files comparable. Using a different one? That's fine, just tell us when you pick your app.</p></div></div>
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
<div class="rrow"><svg viewBox="0 0 80 64" aria-hidden="true"><rect x="8" y="21" width="64" height="22" rx="11" fill="#fff" stroke="#1d2321" stroke-width="1.5"/><text x="40" y="36" class="g">P04c.ipt</text></svg>
<div><b>Save with the name shown</b><p>Each screen tells you the file name, like <span class="mono">P04c.ipt</span>. Use it, then upload that file on the same screen.</p></div></div>
</div>"##;

fn card_json(v: &Volunteer) -> serde_json::Value {
    v.card.as_deref().and_then(|c| serde_json::from_str(c).ok()).unwrap_or_else(|| serde_json::json!({}))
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
<li>Do as many as you like and stop anytime. This link remembers where you were.</li>
<li>Stuck? Every screen has a box for a question or a screenshot.</li>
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
    page(if first { "Welcome" } else { "About you" }, if first { "" } else { "" }, &body)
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
    card["credit"] = serde_json::Value::String(truncate(f.credit.as_deref().unwrap_or("").trim(), 120));
    db::set_card(&*st.conn()?, v.id, &card.to_string())?;
    Ok(Redirect::to(&vurl(&v, "")).into_response())
}

async fn vol_about(State(st): St, Path(token): Path<String>) -> R {
    let v = st.volunteer(&token)?;
    Ok(Html(card_page(&v, &st.content().booklet)).into_response())
}

/// Years we offer per app, newest first. Fusion has no years: it updates monthly.
fn app_years(app: App) -> Vec<String> {
    match app {
        App::Inventor => (2017..=2027).rev().map(|y| y.to_string()).collect(),
        App::SolidWorks => (2016..=2026).rev().map(|y| y.to_string()).collect(),
        App::Fusion => vec![],
    }
}

fn apps_page(v: &Volunteer) -> String {
    let have = steps::parse_apps(&v.apps);
    let card = card_json(v);
    let mut boxes = String::new();
    for a in App::ALL {
        let k = a.key();
        let year = card.pointer(&format!("/years/{k}")).and_then(|x| x.as_str()).unwrap_or("");
        let detail = card.pointer(&format!("/details/{k}")).and_then(|x| x.as_str()).unwrap_or("");
        let tpl = card.pointer(&format!("/templates/{k}")).and_then(|x| x.as_str()).unwrap_or("");
        let version_field = if a == App::Fusion {
            format!(
                r#"<label for="{k}_detail">Fusion version <span class="muted">(Help → About; Fusion updates monthly, so there's no year)</span></label>
<input type="text" id="{k}_detail" name="{k}_detail" maxlength="200" value="{}" placeholder="e.g. 2705.1.30">"#,
                esc(detail)
            )
        } else {
            let mut opts = String::from(r#"<option value="">Choose the year…</option>"#);
            for y in app_years(a) {
                opts.push_str(&format!(
                    r#"<option{}>{y}</option>"#,
                    if y == year { " selected" } else { "" }
                ));
            }
            format!(
                r#"<label for="{k}_year">Which year?</label><select id="{k}_year" name="{k}_year">{opts}</select>
<label for="{k}_detail">Exact version <span class="muted">(optional, Help → About)</span></label>
<input type="text" id="{k}_detail" name="{k}_detail" maxlength="200" value="{}" placeholder="{}">"#,
                esc(detail),
                if a == App::Inventor { "e.g. 2025.5, build 498" } else { "e.g. 2024 SP3" }
            )
        };
        let mut tpls = String::new();
        for (val, label) in [("default metric", "the default metric (mm) one"), ("another template", "some other one (customised, or from work or school)"), ("not sure", "not sure")] {
            tpls.push_str(&format!(
                r#"<option value="{val}"{}>{label}</option>"#,
                if tpl == val { " selected" } else { "" }
            ));
        }
        boxes.push_str(&format!(
            r#"<div class="appcard"><label class="check big"><input type="checkbox" name="{k}" value="yes"{c}> <span>{l}</span></label>
<div class="appfields">{version_field}
<label for="{k}_tpl">Starting template</label><select id="{k}_tpl" name="{k}_tpl">{tpls}</select></div></div>"#,
            l = a.label(),
            c = if have.contains(&a) { " checked" } else { "" }
        ));
    }
    page(
        "Your apps",
        &top_right(v),
        &format!(
            r#"<h1>Which app, and which year?</h1><p>Pick the app you have, or several. The year matters a lot to us: each year stores files a little differently, and that's exactly what we're testing.</p>
<form method="post" action="{}">{boxes}<div class="row"><button>Continue</button></div></form>"#,
            vurl(v, "/apps")
        ),
    )
}

async fn vol_apps_page(State(st): St, Path(token): Path<String>) -> R {
    let v = st.volunteer(&token)?;
    Ok(Html(apps_page(&v)).into_response())
}

async fn vol_apps(State(st): St, Path(token): Path<String>, Form(f): Form<HashMap<String, String>>) -> R {
    let v = st.volunteer(&token)?;
    let mut card = card_json(&v);
    for obj in ["versions", "years", "details", "templates"] {
        if !card.get(obj).map(|x| x.is_object()).unwrap_or(false) {
            card[obj] = serde_json::json!({});
        }
    }
    let mut keys = Vec::new();
    for a in App::ALL {
        let k = a.key();
        if f.get(k).map(String::as_str) != Some("yes") {
            continue;
        }
        let get = |name: &str| f.get(&format!("{k}_{name}")).map(|x| truncate(x.trim(), 200)).unwrap_or_default();
        let (year, detail, tpl) = (get("year"), get("detail"), get("tpl"));
        if a == App::Fusion {
            if detail.is_empty() {
                return Err(bad("Please give your Fusion version (Help → About)."));
            }
        } else if !app_years(a).contains(&year) {
            return Err(bad(&format!("Please choose which year of {} you use.", a.label())));
        }
        let version = match (year.is_empty(), detail.is_empty()) {
            (false, false) => format!("{} {year} ({detail})", a.label()),
            (false, true) => format!("{} {year}", a.label()),
            _ => format!("{} {detail}", a.label()),
        };
        card["versions"][k] = serde_json::Value::String(version);
        card["years"][k] = serde_json::Value::String(year);
        card["details"][k] = serde_json::Value::String(detail);
        card["templates"][k] = serde_json::Value::String(if tpl.is_empty() { "default metric".into() } else { tpl });
        keys.push(k);
    }
    if keys.is_empty() {
        return Err(bad("Pick at least one app."));
    }
    let c = st.conn()?;
    db::set_card(&c, v.id, &card.to_string())?;
    db::set_apps(&c, v.id, &keys.join(","))?;
    Ok(Redirect::to(&vurl(&v, "")).into_response())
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
    if !card_versions(&v).contains_key(app.key()) {
        let body = format!(
            r#"<h1>{l} flow</h1><form method="post" action="{act}" class="panel">
<p>One question first: which version of {l} are you using? Files from different versions look different inside, so this matters to us.</p>
<label for="ver">{l} version <span class="muted">(Help → About shows it)</span></label><input type="text" id="ver" name="version" required maxlength="300" placeholder="e.g. {ph}">
<label for="tpl">Starting template <span class="muted">(optional)</span></label><select id="tpl" name="template"><option value="">the default metric (mm) one</option><option value="another template">some other one (customised, or from work or school)</option><option>not sure</option></select>
<div class="row"><button>Start</button></div></form>"#,
            l = app.label(),
            act = vurl(&v, &format!("/flow/{}", app.key())),
            ph = match app {
                App::Inventor => "Inventor Professional 2025.5 (build 498)",
                App::Fusion => "Fusion 2705.1.30",
                App::SolidWorks => "SolidWorks 2024 SP3",
            }
        );
        return Ok(Html(page(app.label(), &top_right(&v), &body)).into_response());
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

async fn vol_flow_version(State(st): St, Path((token, app)): Path<(String, String)>, Form(f): Form<VersionForm>) -> R {
    let v = st.volunteer(&token)?;
    let app = app_of(&v, &app)?;
    let ver = truncate(f.version.trim(), 300);
    if ver.is_empty() {
        return Err(bad("Please give the version."));
    }
    let mut card: serde_json::Value = v.card.as_deref().and_then(|c| serde_json::from_str(c).ok()).unwrap_or_default();
    if !card.get("versions").map(|x| x.is_object()).unwrap_or(false) {
        card["versions"] = serde_json::json!({});
    }
    card["versions"][app.key()] = serde_json::Value::String(ver);
    if !card.get("templates").map(|x| x.is_object()).unwrap_or(false) {
        card["templates"] = serde_json::json!({});
    }
    let tpl = truncate(f.template.as_deref().unwrap_or("").trim(), 100);
    card["templates"][app.key()] = serde_json::Value::String(if tpl.is_empty() { "default metric".into() } else { tpl });
    db::set_card(&*st.conn()?, v.id, &card.to_string())?;
    Ok(Redirect::to(&vurl(&v, &format!("/flow/{}", app.key()))).into_response())
}

fn step_of(content: &Content, key: &str) -> Result<Step, AppError> {
    let s = Step::parse(key).ok_or_else(not_found)?;
    if !steps::is_valid(&content.booklet, &s) {
        return Err(not_found());
    }
    Ok(s)
}

/// What to do, as HTML (from the trusted booklet).
fn do_html(b: &Booklet, s: &Step) -> String {
    let Some(r) = b.recipe(&s.recipe) else { return String::new() };
    let name = s.file_name();
    let mut o = String::new();
    if s.variant == 'a' {
        o.push_str(&format!(r#"<p class="do">Make <b>{}</b></p><p>{}</p>"#, esc(&name), r.make_html));
        if !r.how_html.is_empty() {
            o.push_str("<p><b>Steps</b></p><ol class=\"how\">");
            for part in how_steps(&r.how_html) {
                o.push_str(&format!("<li>{part}</li>"));
            }
            o.push_str(&format!("<li>Save as <b class=\"mono\">{}</b>.</li></ol>", esc(&name)));
        }
    } else {
        let twin = r.twins.iter().find(|t| t.letter == s.variant).map(|t| t.html.as_str()).unwrap_or("");
        o.push_str(&format!(
            r#"<p class="do">Open <b>{base}</b>, change only this: <b style="font-family:var(--body)">{twin}</b>. Then <i>Save As</i> <b>{name}</b>.</p>
<p class="muted">Start from {base} itself, not from another twin.</p>
<details><summary>The {rid} recipe, for reference</summary><p>{make}</p><p class="how"><b>How:</b> {how}</p></details>"#,
            base = esc(&format!("{}a", r.id)),
            name = esc(&name),
            rid = esc(&r.id),
            make = r.make_html,
            how = r.how_html,
        ));
    }
    o
}

/// The booklet's "How" line as separate instructions, one per sentence.
fn how_steps(how: &str) -> Vec<String> {
    how.split(". ")
        .map(|p| p.trim().trim_end_matches('.').trim())
        .filter(|p| !p.is_empty())
        .map(|p| format!("{p}."))
        .collect()
}

fn step_text(b: &Booklet, s: &Step) -> String {
    let mut t = format!("App: {}. File: {}.\n", s.app.label(), s.file_name());
    if let Some(r) = b.recipe(&s.recipe) {
        t.push_str(&format!("Recipe {}: {}\nHow: {}\n", r.id, strip_tags(&r.make_html), strip_tags(&r.how_html)));
        if s.variant != 'a' {
            if let Some(tw) = r.twins.iter().find(|t| t.letter == s.variant) {
                t.push_str(&format!(
                    "This is twin {}: open {}a, change only: {}, then Save As {}.\n",
                    s.variant,
                    r.id,
                    strip_tags(&tw.html),
                    s.file_name()
                ));
            }
        }
        let intro = match (s.app, r.group) {
            (_, 'S') => strip_tags(&b.sheet_intro),
            (_, 'A') => strip_tags(&b.asm_intro),
            _ => String::new(),
        };
        if !intro.is_empty() {
            t.push_str(&format!("Section note: {intro}\n"));
        }
        if matches!(r.group, 'P' | 'F' | 'S') {
            t.push_str(&format!("Coordinates: {}\n", strip_tags(&b.coords_html)));
        }
        if s.app == App::SolidWorks {
            t.push_str(&format!("SolidWorks mapping: {}\n{}\n", strip_tags(&b.sw_intro), strip_tags(&b.sw_table)));
        }
    }
    t
}

fn outcome_html(u: &Upload, o: &Outcome, v: &Volunteer, s: &Step) -> String {
    let (cls, head) = match o.verdict {
        Verdict::Match => ("ok", "Matches the recipe"),
        Verdict::Mismatch if u.kept => ("note", "Kept as it is, with your note"),
        Verdict::Mismatch => ("bad", "Not quite yet"),
        Verdict::Unchecked => ("ok", "Received"),
        Verdict::Unreadable => ("note", "Received; our reader couldn't open it"),
    };
    let mut h = format!(
        r#"<div class="{cls}" id="result"><b>{head}.</b> {}<br><span class="muted">{} · uploaded {}</span>"#,
        esc(&o.summary),
        esc(&u.original_name),
        ago(u.created)
    );
    if !o.notes.is_empty() {
        h.push_str("<ul>");
        for n in &o.notes {
            h.push_str(&format!("<li>{}</li>", esc(n)));
        }
        h.push_str("</ul>");
    }
    if o.verdict == Verdict::Mismatch && !u.kept {
        h.push_str(&format!(
            r#"<p>Fix it and upload again below. Or, if you meant it this way, keep it and tell us why (that's useful too):</p>
<form method="post" action="{}"><input type="hidden" name="upload_id" value="{}"><input type="text" name="note" required maxlength="1000" placeholder="e.g. I made it from b, or my app has no such option">
<div class="row"><button class="ghost">Keep it with this note</button></div></form>"#,
            vurl(v, &format!("/step/{}/keep", s.key())),
            u.id
        ));
    }
    h.push_str("</div>");
    h
}

fn thread_html(v: &Volunteer, qs: &[Question], ai_on: bool) -> (String, bool) {
    let mut h = String::new();
    let mut pending = false;
    for q in qs {
        h.push_str(&format!(
            r#"<div class="msg"><div class="who">You · {}</div>{}"#,
            ago(q.created),
            esc_lines(&q.text)
        ));
        if q.screenshot.is_some() {
            h.push_str(&format!(r#"<img src="{}" alt="Your screenshot">"#, vurl(v, &format!("/shot/{}", q.id))));
        }
        h.push_str("</div>");
        if q.status == "ai_pending" {
            pending = true;
            h.push_str(r#"<div class="msg"><div class="who">Helper</div><span class="muted">Thinking… this takes a few seconds.</span></div>"#);
        }
        if let Some(a) = &q.ai_answer {
            h.push_str(&format!(
                r#"<div class="msg"><div class="who">Helper (AI)</div>{}</div>"#,
                esc_lines(a)
            ));
        }
        if let Some(a) = &q.answer {
            h.push_str(&format!(r#"<div class="msg"><div class="who">Team</div>{}</div>"#, esc_lines(a)));
        } else if q.status == "open" {
            pending = true;
            h.push_str(r#"<p class="muted">A person will answer here. You can carry on with other files meanwhile; this page updates by itself.</p>"#);
        } else if q.status == "ai_answered" {
            h.push_str(&format!(
                r#"<form method="post" action="{}"><button class="ghost">Still stuck? Ask a person</button></form>"#,
                vurl(v, &format!("/q/{}/person", q.id))
            ));
        }
    }
    let _ = ai_on;
    (h, pending)
}

async fn vol_step(State(st): St, Path((token, key)): Path<(String, String)>) -> R {
    let v = st.volunteer(&token)?;
    let content = st.content();
    let b = &content.booklet;
    let s = step_of(&content, &key)?;
    let c = st.conn()?;
    let p = progress(&c, &content, &v)?;
    let qs = db::questions_for(&c, v.id, Some(&s.key()))?;
    drop(c);
    let app_steps = p.app_steps(s.app);
    let idx = app_steps.iter().position(|x| x.key() == s.key()).map(|i| i + 1).unwrap_or(0);
    let mut body = format!(
        r#"<p class="muted">{app} flow · file {idx} of {n} · booklet {ver}</p><h1>{fid}</h1>"#,
        app = s.app.label(),
        n = app_steps.len(),
        ver = esc(&b.version),
        fid = esc(&s.file_id())
    );
    // Nav chips for this recipe's files.
    body.push_str("<div class=\"chips\">");
    for x in p.steps.iter().filter(|x| x.app == s.app && x.recipe == s.recipe) {
        body.push_str(&format!(
            r#"<a class="chip {}{}" href="{}">{}</a>"#,
            chip_class(p.of(x)),
            if x.key() == s.key() { " here" } else { "" },
            vurl(&v, &format!("/step/{}", x.key())),
            esc(&x.file_id())
        ));
    }
    body.push_str("</div>");

    if let Some(u) = p.latest.get(&s.key()) {
        if let Ok(o) = serde_json::from_str::<Outcome>(&u.outcome) {
            body.push_str(&outcome_html(u, &o, &v, &s));
            if o.verdict != Verdict::Mismatch || u.kept {
                if let Some(n) = p.next_after(s.app, Some(&s.key())) {
                    body.push_str(&format!(
                        r#"<div class="row"><a class="btn" href="{}">Next: {}</a></div>"#,
                        vurl(&v, &format!("/step/{}", n.key())),
                        esc(&n.file_name())
                    ));
                }
            }
        }
    }

    body.push_str(&format!("<div class=\"panel\">{}</div>", do_html(b, &s)));
    let r = b.recipe(&s.recipe);
    let group = r.map(|r| r.group).unwrap_or('P');
    let intro = match (s.app, group) {
        (_, 'S') => b.sheet_intro.as_str(),
        (_, 'A') => b.asm_intro.as_str(),
        (App::Inventor, _) => b.inventor_intro.as_str(),
        (App::Fusion, _) => b.fusion_intro.as_str(),
        (App::SolidWorks, _) => b.sw_intro.as_str(),
    };
    if !intro.is_empty() {
        body.push_str(&format!("<p class=\"muted\">{intro}</p>"));
    }
    if matches!(group, 'P' | 'F' | 'S') && !b.coords_html.is_empty() {
        body.push_str(&format!("<details><summary>Coordinates used in the recipes</summary><p>{}</p></details>", b.coords_html));
    }
    if s.app == App::SolidWorks {
        body.push_str(&format!(
            "<details><summary>SolidWorks: which tool for each step</summary><p>{}</p>{}</details>",
            b.sw_intro, b.sw_table
        ));
    }
    if let Some(r) = r {
        let figs: Vec<&String> = r.figs.iter().filter_map(|n| b.figures.get(n)).collect();
        if !figs.is_empty() {
            body.push_str(&b.fig_defs);
            body.push_str("<div class=\"figs\">");
            for f in figs {
                body.push_str(f);
            }
            body.push_str("</div>");
        }
    }

    let accept: Vec<String> = s.extensions().iter().map(|e| format!(".{e}")).collect();
    body.push_str(&format!(
        r#"<h2>Upload {name}</h2>
<form method="post" action="{up}" enctype="multipart/form-data" class="panel">
<input type="file" name="file" accept="{acc}" required>
<label for="unote">Note (optional): anything you did differently</label><input type="text" id="unote" name="note" maxlength="1000">
<div class="row"><button>Upload and check</button></div>
<p class="muted">The check takes a few seconds. Files up to 50 MB.</p></form>
<form method="post" action="{skip}"><button class="ghost">Skip this one for now</button></form>"#,
        name = esc(&s.file_name()),
        up = vurl(&v, &format!("/step/{}/upload", s.key())),
        acc = accept.join(","),
        skip = vurl(&v, &format!("/step/{}/skip", s.key())),
    ));

    let (thread, pending) = thread_html(&v, &qs, st.ai.is_some());
    body.push_str(&format!(
        r#"<h2 id="help">Stuck or unsure?</h2>
<div id="thread">{thread}</div>
<form method="post" action="{ask}" enctype="multipart/form-data" class="panel">
<label for="q">Your question</label><textarea id="q" name="text" required maxlength="{MAX_TEXT}" placeholder="What's unclear? What do you see?"></textarea>
<label for="shot">Screenshot (optional)</label><input type="file" id="shot" name="screenshot" accept="image/png,image/jpeg,image/webp,image/gif">
<div class="row"><button>Ask</button></div>
<p class="muted">{who}</p></form>
<script>
(function(){{var pending={pending};var url={turl};
function tick(){{if(!pending)return;fetch(url,{{cache:"no-store"}}).then(function(r){{return r.json()}}).then(function(d){{document.getElementById("thread").innerHTML=d.html;pending=d.pending;if(pending)setTimeout(tick,6000)}}).catch(function(){{setTimeout(tick,15000)}})}}
if(pending)setTimeout(tick,4000);}})();
</script>"#,
        ask = vurl(&v, &format!("/step/{}/ask", s.key())),
        who = if st.ai.is_some() {
            "An AI helper answers right away; a person from the project reads everything too."
        } else {
            "A person from the project answers here, usually within a few hours."
        },
        pending = if pending { "true" } else { "false" },
        turl = serde_json::to_string(&vurl(&v, &format!("/step/{}/thread", s.key()))).unwrap_or_else(|_| "\"\"".into()),
    ));
    Ok(Html(page(&s.file_id(), &top_right(&v), &body)).into_response())
}

async fn vol_thread(State(st): St, Path((token, key)): Path<(String, String)>) -> R {
    let v = st.volunteer(&token)?;
    let content = st.content();
    let s = step_of(&content, &key)?;
    let qs = db::questions_for(&*st.conn()?, v.id, Some(&s.key()))?;
    let (html, pending) = thread_html(&v, &qs, st.ai.is_some());
    Ok(Json(serde_json::json!({"html": html, "pending": pending})).into_response())
}

fn ext_of(name: &str) -> String {
    name.rsplit_once('.').map(|(_, e)| e.to_ascii_lowercase()).unwrap_or_default()
}

fn safe_handle(h: &str) -> String {
    h.chars().map(|c| if c.is_ascii_alphanumeric() || c == '-' || c == '_' { c } else { '_' }).collect()
}

fn hex(bytes: &[u8]) -> String {
    bytes.iter().map(|b| format!("{b:02x}")).collect()
}

struct Parts {
    file: Option<(String, Vec<u8>)>,
    fields: HashMap<String, String>,
}

async fn read_multipart(mut mp: Multipart, file_field: &str, cap: usize) -> Result<Parts, AppError> {
    let mut out = Parts { file: None, fields: HashMap::new() };
    while let Some(field) = mp.next_field().await.map_err(|e| bad(&format!("upload failed: {e}")))? {
        let name = field.name().unwrap_or("").to_string();
        if name == file_field {
            let fname = field.file_name().unwrap_or("").to_string();
            let data = field.bytes().await.map_err(|e| bad(&format!("upload failed: {e}")))?;
            if data.len() > cap {
                return Err(bad("That file is too large."));
            }
            if !data.is_empty() {
                out.file = Some((fname, data.to_vec()));
            }
        } else {
            let text = field.text().await.map_err(|e| bad(&format!("upload failed: {e}")))?;
            out.fields.insert(name, truncate(&text, MAX_TEXT));
        }
    }
    Ok(out)
}

async fn vol_upload(State(st): St, Path((token, key)): Path<(String, String)>, mp: Multipart) -> R {
    let v = st.volunteer(&token)?;
    let content = st.content();
    let s = step_of(&content, &key)?;
    let parts = read_multipart(mp, "file", MAX_CAD_BYTES).await?;
    let (orig, bytes) = parts.file.ok_or_else(|| bad("Pick a file to upload."))?;
    let ext = ext_of(&orig);
    if !s.extensions().contains(&ext.as_str()) {
        return Err(bad(&format!(
            "This step needs a .{} file; that one is .{}.",
            s.extensions().join(" or ."),
            if ext.is_empty() { "?" } else { &ext }
        )));
    }
    let sha = hex(&Sha256::digest(&bytes));
    let dir = st.data_dir.join("uploads").join(safe_handle(&v.handle));
    std::fs::create_dir_all(&dir).map_err(|e| format!("storage: {e}"))?;
    let stored = dir.join(format!("{}-{}-{}.{}", db::now(), &sha[..8], s.file_id(), ext));
    std::fs::write(&stored, &bytes).map_err(|e| format!("storage: {e}"))?;

    // Their own base file, for the "did the change save?" check.
    let expect = content.expect.get(&s.file_id()).cloned();
    let base: Option<(String, Measured)> = match expect.as_ref().and_then(|e| e.differs_from.clone()) {
        Some(letter) => {
            let base_key = format!("{}:{}{}", s.app.key(), s.recipe, letter);
            let c = st.conn()?;
            let p = progress(&c, &content, &v)?;
            p.latest
                .get(&base_key)
                .and_then(|u| serde_json::from_str::<Outcome>(&u.outcome).ok())
                .and_then(|o| o.measured)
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

    let work = st.data_dir.join("work").join(format!("{}-{}", db::now(), &sha[..12]));
    let tools_inv = st.tools.cadmpeg_inventor.clone();
    let tools_f3d = st.tools.cadmpeg_f3d.clone();
    let cli = st.tools.solidcraft_cli.clone();
    let timeout = st.tools.timeout_secs;
    let stored2 = stored.clone();
    let ext2 = ext.clone();
    let work2 = work.clone();
    let decoded = tokio::task::spawn_blocking(move || {
        let t = Tools { cadmpeg_inventor: tools_inv, cadmpeg_f3d: tools_f3d, solidcraft_cli: cli, timeout_secs: timeout };
        let r = check::decode(&t, &stored2, &ext2, &work2);
        let _ = std::fs::remove_dir_all(&work2);
        r
    })
    .await
    .map_err(|e| format!("check task: {e}"))?;

    let fid = s.file_id();
    let outcome = if s.app == App::SolidWorks {
        Outcome {
            verdict: Verdict::Unchecked,
            summary: "Got it. We check SolidWorks files by hand for now.".into(),
            notes: vec![],
            measured: None,
            internal: String::new(),
        }
    } else {
        match decoded {
            Ok((m, log)) => {
                let (verdict, summary, notes) = if s.is_assembly() {
                    (Verdict::Unchecked, "Got it. We check assemblies by hand for now.".to_string(), vec![])
                } else {
                    check::judge(&fid, &m, expect.as_ref(), &siblings, base.as_ref().map(|(id, m)| (id.as_str(), m)))
                };
                Outcome { verdict, summary, notes, measured: Some(m), internal: log }
            }
            Err(log) if s.is_assembly() => Outcome {
                verdict: Verdict::Unchecked,
                summary: "Got it. We check assemblies by hand for now.".into(),
                notes: vec![],
                measured: None,
                internal: log,
            },
            Err(log) => Outcome {
                verdict: Verdict::Unreadable,
                summary: "Our reader couldn't open this one yet. That's on our side, not yours; we'll look at it. Carry on with the next file.".into(),
                notes: vec![],
                measured: None,
                internal: log,
            },
        }
    };
    let verdict = serde_json::to_value(outcome.verdict)
        .ok()
        .and_then(|v| v.as_str().map(str::to_string))
        .unwrap_or_else(|| "unchecked".into());
    let outcome_json = serde_json::to_string(&outcome).map_err(|e| format!("outcome: {e}"))?;
    let note = parts.fields.get("note").map(|n| n.trim()).filter(|n| !n.is_empty());
    db::insert_upload(
        &*st.conn()?,
        &db::NewUpload {
            volunteer_id: v.id,
            step: &s.key(),
            original_name: &truncate(&orig, 200),
            stored_path: &stored.to_string_lossy(),
            sha256: &sha,
            size: bytes.len() as i64,
            verdict: &verdict,
            outcome: &outcome_json,
            note,
        },
    )?;
    Ok(Redirect::to(&vurl(&v, &format!("/step/{}#result", s.key()))).into_response())
}

#[derive(Deserialize)]
struct KeepForm {
    upload_id: i64,
    note: String,
}

async fn vol_keep(State(st): St, Path((token, key)): Path<(String, String)>, Form(f): Form<KeepForm>) -> R {
    let v = st.volunteer(&token)?;
    let content = st.content();
    let s = step_of(&content, &key)?;
    let note = truncate(f.note.trim(), 1000);
    if note.is_empty() {
        return Err(bad("Please add a short note."));
    }
    let c = st.conn()?;
    db::keep_upload(&c, v.id, f.upload_id, &note)?;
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
    }
    let p = progress(&c, &content, &v)?;
    let to = match p.next_after(s.app, Some(&s.key())) {
        Some(n) => vurl(&v, &format!("/step/{}", n.key())),
        None => vurl(&v, ""),
    };
    Ok(Redirect::to(&to).into_response())
}

fn sniff_image(b: &[u8]) -> Option<(&'static str, &'static str)> {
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
    let s = step_of(&content, &key)?;
    let parts = read_multipart(mp, "screenshot", MAX_SHOT_BYTES).await?;
    let text = parts.fields.get("text").map(|t| t.trim().to_string()).unwrap_or_default();
    if text.is_empty() {
        return Err(bad("Please write your question."));
    }
    let mut shot_path: Option<(String, &'static str, Vec<u8>)> = None;
    if let Some((_, bytes)) = parts.file {
        let (mime, ext) = sniff_image(&bytes).ok_or_else(|| bad("Screenshots must be PNG, JPEG, GIF or WebP."))?;
        let dir = st.data_dir.join("shots").join(safe_handle(&v.handle));
        std::fs::create_dir_all(&dir).map_err(|e| format!("storage: {e}"))?;
        let sha = hex(&Sha256::digest(&bytes));
        let p = dir.join(format!("{}-{}.{}", db::now(), &sha[..12], ext));
        std::fs::write(&p, &bytes).map_err(|e| format!("storage: {e}"))?;
        shot_path = Some((p.to_string_lossy().to_string(), mime, bytes));
    }
    let status = if st.ai.is_some() { "ai_pending" } else { "open" };
    let (qid, thread, check_text) = {
        let c = st.conn()?;
        let qid = db::insert_question(&c, v.id, &s.key(), &text, shot_path.as_ref().map(|s| s.0.as_str()), status)?;
        let thread: Vec<(String, String)> = db::questions_for(&c, v.id, Some(&s.key()))?
            .into_iter()
            .filter(|q| q.id != qid)
            .filter_map(|q| q.answer.or(q.ai_answer).map(|a| (q.text, a)))
            .collect();
        let p = progress(&c, &content, &v)?;
        let check_text = p.latest.get(&s.key()).and_then(|u| serde_json::from_str::<Outcome>(&u.outcome).ok()).map(|o| {
            let mut t = format!("{:?}: {}", o.verdict, o.summary);
            for n in o.notes {
                t.push_str(&format!("\n- {n}"));
            }
            t
        });
        (qid, thread, check_text)
    };
    if st.ai.is_some() {
        let st2 = st.clone();
        let mut step_txt = step_text(&content.booklet, &s);
        if let Some(ver) = card_versions(&v).get(s.app.key()) {
            step_txt.push_str(&format!("Their {} version: {ver}\n", s.app.label()));
        }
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
    Ok(Redirect::to(&vurl(&v, &format!("/step/{}#help", s.key()))).into_response())
}

async fn vol_person(State(st): St, Path((token, qid)): Path<(String, i64)>) -> R {
    let v = st.volunteer(&token)?;
    let c = st.conn()?;
    let q = db::question(&c, qid)?.filter(|q| q.volunteer_id == v.id).ok_or_else(not_found)?;
    db::escalate(&c, v.id, qid)?;
    Ok(Redirect::to(&vurl(&v, &format!("/step/{}#help", q.step))).into_response())
}

fn image_response(path: &str) -> R {
    let bytes = std::fs::read(path).map_err(|_| not_found())?;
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
    let q = db::question(&*st.conn()?, qid)?.filter(|q| q.volunteer_id == v.id).ok_or_else(not_found)?;
    image_response(q.screenshot.as_deref().ok_or_else(not_found)?)
}

// ---------- admin ----------

fn aurl(st: &AppState, rest: &str) -> String {
    format!("/admin/{}{}", st.admin_token, rest)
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
        r#"<h1>Helpdesk admin</h1><p class="muted">Booklet {} · AI helper {}</p>
<form method="post" action="{}" class="panel"><label for="h">Invite a volunteer (handle)</label><input type="text" id="h" name="handle" required maxlength="40" pattern="[A-Za-z0-9_\-]+">
<div class="row"><button>Create link</button></div></form>"#,
        esc(&content.booklet.version),
        if st.ai.is_some() { "on" } else { "off (questions go to the queue)" },
        aurl(&st, "/invite")
    );
    body.push_str(r#"<h2>Volunteers</h2><div class="tbl"><table><thead><tr><th>Handle</th><th>Apps</th><th>Public</th><th>Done</th><th>Needs a look</th><th>Unreadable</th><th>Open Qs</th><th>Last seen</th></tr></thead><tbody>"#);
    for v in &vols {
        let p = progress(&c, &content, v)?;
        let attn = p.steps.iter().filter(|s| p.of(s) == Status::Attention).count();
        let unread = p.latest.values().filter(|u| u.verdict == "unreadable").count();
        let oq = open.iter().filter(|q| q.volunteer_id == v.id).count();
        body.push_str(&format!(
            r#"<tr><td><a href="{}">{}</a>{}</td><td>{}</td><td>{}</td><td>{} / {}</td><td>{}</td><td>{}</td><td>{}</td><td>{}</td></tr>"#,
            aurl(&st, &format!("/v/{}", esc(&v.handle))),
            esc(&v.handle),
            if v.card.is_none() { " <span class=\"muted\">(no card yet)</span>" } else { "" },
            esc(&v.apps),
            if card_json(v).get("cc0").and_then(|x| x.as_bool()).unwrap_or(false) { "CC0" } else { "private" },
            p.done_count(),
            p.steps.len(),
            attn,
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
        let h = by_id.get(&q.volunteer_id).map(|v| v.handle.as_str()).unwrap_or("?");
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
        let h = by_id.get(&u.volunteer_id).map(|v| v.handle.as_str()).unwrap_or("?");
        let o: Option<Outcome> = serde_json::from_str(&u.outcome).ok();
        body.push_str(&format!(
            r#"<tr><td>{}</td><td>{}</td><td><a href="{}">{}</a></td><td>{}{}</td><td>{}</td></tr>"#,
            ago(u.created),
            esc(h),
            aurl(&st, &format!("/file/{}", u.id)),
            esc(&u.step),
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
    Ok(Html(page("Admin", "", &body)).into_response())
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
        o.push_str(&format!(r#"<p><a href="{}" target="_blank" rel="noopener">Screenshot</a></p>"#, aurl(st, &format!("/shot/{}", q.id))));
    }
    if let Some(a) = &q.ai_answer {
        o.push_str(&format!(r#"<p class="muted"><b>AI said:</b> {}</p>"#, esc_lines(a)));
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
    !h.is_empty() && h.len() <= 40 && h.chars().all(|c| c.is_ascii_alphanumeric() || c == '_' || c == '-')
}

async fn admin_invite(State(st): St, Path(atoken): Path<String>, Form(f): Form<InviteForm>) -> R {
    st.admin(&atoken)?;
    let handle = f.handle.trim();
    if !valid_handle(handle) {
        return Err(bad("Handles use letters, digits, - and _ only."));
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
    let base = std::env::var("FH_BASE_URL").unwrap_or_else(|_| "http://127.0.0.1:8787".into());
    let mut body = format!(
        r#"<p><a href="{}">← Admin</a></p><h1>{}</h1>
<div class="panel"><b>Their link</b> (send it privately):<br><code>{}/v/{}</code></div>"#,
        aurl(&st, ""),
        esc(&v.handle),
        esc(base.trim_end_matches('/')),
        esc(&v.token)
    );
    match &v.card {
        Some(card) => {
            let j: serde_json::Value = serde_json::from_str(card).unwrap_or_default();
            body.push_str("<h2>Card</h2><div class=\"panel\">");
            for k in ["credit", "date", "booklet"] {
                let val = j.get(k).and_then(|x| x.as_str()).unwrap_or("");
                body.push_str(&format!("<p><b>{k}:</b> {}</p>", esc_lines(val)));
            }
            for (app, ver) in card_versions(&v) {
                let tpl = j.pointer(&format!("/templates/{app}")).and_then(|x| x.as_str()).unwrap_or("?");
                body.push_str(&format!("<p><b>{}:</b> {} · template: {}</p>", esc(&app), esc(&ver), esc(tpl)));
            }
            let cc0 = j.get("cc0").and_then(|x| x.as_bool()).unwrap_or(false);
            body.push_str(&format!(
                "<p><b>Public collection (CC0):</b> {}</p></div>",
                if cc0 { "yes" } else { "no, private testing only" }
            ));
        }
        None => body.push_str("<p class=\"note\">No card yet.</p>"),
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
        body.push_str(&format!(
            "<tr><td class=\"mono\">{}</td><td>{:?}</td><td>{}</td><td>{}</td><td>{}{}</td></tr>",
            esc(&s.key()),
            p.of(s),
            u.map(|u| format!(
                r#"<a href="{}">{}</a>{} · {}"#,
                aurl(&st, &format!("/file/{}", u.id)),
                esc(&u.verdict),
                if n_versions > 1 { format!(" (v{n_versions})") } else { String::new() },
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
            u.and_then(|u| u.note.as_ref())
                .map(|n| format!("<br><i>Their note:</i> {}", esc(n)))
                .unwrap_or_default()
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
            body.push_str(&format!("<p class=\"ok\"><b>Answered:</b> {}</p>", esc_lines(a)));
        }
    }
    Ok(Html(page(&v.handle, "", &body)).into_response())
}

#[derive(Deserialize)]
struct AnswerForm {
    text: String,
}

async fn admin_answer(State(st): St, Path((atoken, qid)): Path<(String, i64)>, Form(f): Form<AnswerForm>) -> R {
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
    image_response(q.screenshot.as_deref().ok_or_else(not_found)?)
}

async fn admin_file(State(st): St, Path((atoken, uid)): Path<(String, i64)>) -> R {
    st.admin(&atoken)?;
    let u = db::upload(&*st.conn()?, uid)?.ok_or_else(not_found)?;
    let bytes = std::fs::read(&u.stored_path).map_err(|_| not_found())?;
    let name = format!("{}.{}", Step::parse(&u.step).map(|s| s.file_id()).unwrap_or_default(), ext_of(&u.stored_path));
    Ok((
        [
            (header::CONTENT_TYPE, "application/octet-stream".to_string()),
            (header::CONTENT_DISPOSITION, format!("attachment; filename=\"{name}\"")),
            (header::X_CONTENT_TYPE_OPTIONS, "nosniff".to_string()),
        ],
        bytes,
    )
        .into_response())
}
