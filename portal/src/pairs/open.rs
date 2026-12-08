//! Discord authorization-code sign-in for the public, private-only intake.
use super::*;
use aes_gcm::{
    aead::{Aead, KeyInit},
    Aes256Gcm, Nonce,
};
use base64::{engine::general_purpose::URL_SAFE_NO_PAD, Engine};
use rand::RngCore;
use serde::Serialize;

pub(crate) const URL: &str = "https://fixtures.dutchmancad.xyz/upload";
const CALLBACK: &str = "https://fixtures.dutchmancad.xyz/upload/callback";
const SESSION: &str = "__Host-fx_upload";
const STATE: &str = "__Host-fx_upload_state";
pub(crate) struct Config {
    pub(crate) client_id: String,
    pub(crate) secret: Option<String>,
    pub(crate) token_url: String,
    pub(crate) user_url: String,
}
impl Config {
    pub(crate) fn read(path: &std::path::Path, client_id: String) -> Self {
        // Read on every request: installing or removing the secret needs no restart.
        let secret = std::fs::read_to_string(path)
            .ok()
            .map(|s| s.trim().to_owned())
            .filter(|s| !s.is_empty());
        Self {
            client_id,
            secret,
            token_url: "https://discord.com/api/oauth2/token".into(),
            user_url: "https://discord.com/api/users/@me".into(),
        }
    }
    pub(crate) fn open(&self) -> bool {
        !self.client_id.is_empty() && self.secret.is_some()
    }
}
fn config() -> Config {
    let path = std::env::var_os("FIXTURE_DISCORD_CLIENT_SECRET_FILE")
        .map(std::path::PathBuf::from)
        .unwrap_or_else(|| {
            // Deployments set FIXTURE_DISCORD_CLIENT_SECRET_FILE; this default is only a neutral fallback.
            std::path::PathBuf::from(std::env::var_os("HOME").unwrap_or_default())
                .join(".config/fixtures-secrets/dutchy-discord-client-secret")
        });
    Config::read(
        &path,
        std::env::var("FIXTURE_DISCORD_CLIENT_ID").unwrap_or_default(),
    )
}
pub(super) fn routes() -> Router<Arc<AppState>> {
    Router::new()
        .route("/upload", get(page).post(upload))
        .route_layer(axum::middleware::from_fn(bundles::pace_upload))
        .route("/upload/login", get(login))
        .route("/upload/callback", get(callback))
        .route("/api/bot/upload-status", get(status))
        .layer(DefaultBodyLimit::max(MAX_PAIR_BYTES))
}
fn private_page(body: &str) -> Response {
    (
        [
            (header::CACHE_CONTROL, "no-store"),
            (header::REFERRER_POLICY, "no-referrer"),
            (header::HeaderName::from_static("x-robots-tag"), "noindex"),
        ],
        Html(crate::html::fixture_page("Send a design", "", "", body)),
    )
        .into_response()
}
fn closed() -> Response {
    private_page("<h1>Uploads here are not open yet</h1><p>Your files stay private and are only used to improve the converter.</p>")
}
async fn status() -> Response {
    (
        [(header::CACHE_CONTROL, "no-store")],
        Json(json!({"open":config().open(),"url":URL})),
    )
        .into_response()
}
#[derive(Serialize, Deserialize)]
pub(crate) struct Identity {
    pub(crate) id: String,
    pub(crate) username: String,
}
fn cipher(st: &AppState, purpose: &str) -> Aes256Gcm {
    let mut h = Sha256::new();
    h.update(b"fixture-upload-cookie-v1");
    h.update(purpose.as_bytes());
    h.update(st.admin_token.as_bytes());
    Aes256Gcm::new(&h.finalize())
}
pub(crate) fn seal(st: &AppState, purpose: &str, value: Value, expires: i64) -> String {
    let mut nonce = [0u8; 12];
    rand::rngs::OsRng.fill_bytes(&mut nonce);
    let plaintext = json!({"value":value,"expires":expires}).to_string();
    let encrypted = cipher(st, purpose)
        .encrypt(Nonce::from_slice(&nonce), plaintext.as_bytes())
        .expect("bounded cookie encryption");
    URL_SAFE_NO_PAD.encode([nonce.as_slice(), encrypted.as_slice()].concat())
}
pub(crate) fn unseal(st: &AppState, purpose: &str, token: &str, now: i64) -> Option<Value> {
    if token.len() > 4096 {
        return None;
    }
    let bytes = URL_SAFE_NO_PAD.decode(token).ok()?;
    if bytes.len() < 12 {
        return None;
    }
    let plaintext = cipher(st, purpose)
        .decrypt(Nonce::from_slice(&bytes[..12]), &bytes[12..])
        .ok()?;
    let value: Value = serde_json::from_slice(&plaintext).ok()?;
    (value["expires"].as_i64()? > now).then(|| value["value"].clone())
}
fn cookie(headers: &HeaderMap, name: &str) -> Option<String> {
    headers
        .get_all(header::COOKIE)
        .iter()
        .filter_map(|v| v.to_str().ok())
        .flat_map(|s| s.split(';'))
        .filter_map(|s| s.trim().split_once('='))
        .find(|(k, _)| *k == name)
        .map(|(_, v)| v.to_owned())
}
pub(crate) fn cookie_header(name: &str, value: &str, age: i64) -> String {
    format!("{name}={value}; Path=/; HttpOnly; Secure; SameSite=Lax; Max-Age={age}")
}
fn identity(st: &AppState, headers: &HeaderMap) -> Option<Identity> {
    serde_json::from_value(unseal(
        st,
        "session",
        &cookie(headers, SESSION)?,
        db::now(),
    )?)
    .ok()
}
async fn page(State(st): St, headers: HeaderMap) -> Response {
    page_with(&st, headers, &config())
}
pub(crate) fn page_with(st: &AppState, headers: HeaderMap, conf: &Config) -> Response {
    if !conf.open() {
        return closed();
    }
    if identity(st, &headers).is_none() {
        return private_page("<h1>Send a design</h1><p>Your files stay private and are only used to improve the converter.</p><p><a href=\"/upload/login\">Sign in with Discord</a> to send a design.</p>");
    }
    private_page(
        r#"<h1>Send a design</h1><p>Your files stay private and are only used to improve the converter. Only the owners can view them.</p><p>Up to 500 MB per file and per request, including form data. Five upload attempts per hour per Discord account.</p><form method="post" enctype="multipart/form-data" action="/upload"><label>Design file <input type="file" name="native" required></label><label>Note (optional) <textarea name="note" maxlength="200"></textarea></label><button>Send file</button></form>"#,
    )
}
async fn login(State(st): St) -> R {
    let conf = config();
    if !conf.open() {
        return Ok(closed());
    }
    let mut random = [0; 32];
    rand::rngs::OsRng.fill_bytes(&mut random);
    let state = URL_SAFE_NO_PAD.encode(random);
    let now = db::now();
    reserve_state(&st, &state, now)?;
    let mut url =
        reqwest::Url::parse("https://discord.com/oauth2/authorize").expect("constant OAuth URL");
    url.query_pairs_mut().extend_pairs([
        ("client_id", conf.client_id.as_str()),
        ("redirect_uri", CALLBACK),
        ("response_type", "code"),
        ("scope", "identify"),
        ("state", &state),
    ]);
    let mut response = Redirect::to(url.as_str()).into_response();
    response.headers_mut().insert(
        header::SET_COOKIE,
        cookie_header(STATE, &seal(&st, "state", json!(state), now + 600), 600)
            .parse()
            .map_err(|_| bad("Please sign in again."))?,
    );
    Ok(response)
}
#[derive(Deserialize)]
pub(crate) struct Callback {
    pub(crate) code: Option<String>,
    pub(crate) state: Option<String>,
}
pub(crate) fn valid_state(st: &AppState, expected: &str, actual: &str, now: i64) -> bool {
    use subtle::ConstantTimeEq;
    unseal(st, "state", expected, now)
        .and_then(|v| v.as_str().map(str::to_owned))
        .is_some_and(|s| {
            s.len() == actual.len() && bool::from(s.as_bytes().ct_eq(actual.as_bytes()))
        })
}
pub(crate) async fn exchange(conf: &Config, code: &str) -> Result<Identity, Error> {
    let client = reqwest::Client::builder()
        .timeout(std::time::Duration::from_secs(15))
        .build()
        .map_err(|_| bad("Please sign in again."))?;
    let result: Value = client
        .post(&conf.token_url)
        .form(&[
            ("client_id", conf.client_id.as_str()),
            ("client_secret", conf.secret.as_deref().unwrap_or("")),
            ("grant_type", "authorization_code"),
            ("code", code),
            ("redirect_uri", CALLBACK),
        ])
        .send()
        .await
        .map_err(|_| bad("Discord sign-in is unavailable. Please try again."))?
        .error_for_status()
        .map_err(|_| bad("Please sign in again."))?
        .json()
        .await
        .map_err(|_| bad("Please sign in again."))?;
    let token = result["access_token"]
        .as_str()
        .ok_or_else(|| bad("Please sign in again."))?;
    let user: Identity = client
        .get(&conf.user_url)
        .bearer_auth(token)
        .send()
        .await
        .map_err(|_| bad("Please sign in again."))?
        .error_for_status()
        .map_err(|_| bad("Please sign in again."))?
        .json()
        .await
        .map_err(|_| bad("Please sign in again."))?;
    discord_id(Some(&user.id))?;
    identity_field(Some(user.username.clone()))?;
    Ok(user)
}
async fn callback(State(st): St, headers: HeaderMap, Query(q): Query<Callback>) -> R {
    callback_with(&st, headers, q, &config()).await
}
pub(crate) async fn callback_with(
    st: &Arc<AppState>,
    headers: HeaderMap,
    q: Callback,
    conf: &Config,
) -> R {
    if !conf.open() {
        return Ok(closed());
    }
    let state = q
        .state
        .filter(|s| s.len() <= 128)
        .ok_or_else(|| bad("Please sign in again."))?;
    let code = q
        .code
        .filter(|s| !s.is_empty() && s.len() <= 4096)
        .ok_or_else(|| bad("Please sign in again."))?;
    if !valid_state(
        st,
        &cookie(&headers, STATE).unwrap_or_default(),
        &state,
        db::now(),
    ) {
        return Err(bad(
            "The sign-in state did not match. Please sign in again.",
        ));
    }
    if st
        .conn()?
        .execute(
            "DELETE FROM upload_oauth_states WHERE state=?1 AND expires>?2",
            params![state, db::now()],
        )
        .map_err(sql)?
        != 1
    {
        return Err(bad("This sign-in has expired. Please sign in again."));
    }
    let user = exchange(conf, &code).await?;
    let mut response = Redirect::to("/upload").into_response();
    response.headers_mut().append(
        header::SET_COOKIE,
        cookie_header(
            SESSION,
            &seal(st, "session", json!(user), db::now() + 7 * 86400),
            7 * 86400,
        )
        .parse()
        .map_err(|_| bad("Please sign in again."))?,
    );
    response.headers_mut().append(
        header::SET_COOKIE,
        cookie_header(STATE, "", 0)
            .parse()
            .map_err(|_| bad("Please sign in again."))?,
    );
    response.headers_mut().insert(
        header::CACHE_CONTROL,
        header::HeaderValue::from_static("no-store"),
    );
    Ok(response)
}
pub(crate) fn reserve_state(st: &AppState, state: &str, now: i64) -> Result<(), Error> {
    let mut c = st.conn()?;
    let tx = c
        .transaction_with_behavior(rusqlite::TransactionBehavior::Immediate)
        .map_err(sql)?;
    tx.execute("DELETE FROM upload_oauth_states WHERE expires<=?1", [now])
        .map_err(sql)?;
    let count: i64 = tx
        .query_row("SELECT COUNT(*) FROM upload_oauth_states", [], |r| r.get(0))
        .map_err(sql)?;
    if count >= 2000 {
        return Err(Error(
            StatusCode::SERVICE_UNAVAILABLE,
            "Discord sign-in is busy. Please try again shortly.".into(),
        ));
    }
    tx.execute(
        "INSERT INTO upload_oauth_states VALUES(?1,?2)",
        params![state, now + 600],
    )
    .map_err(sql)?;
    tx.commit().map_err(sql)?;
    Ok(())
}
pub(crate) fn claim(st: &AppState, account: &str, now: i64) -> Result<(), Error> {
    let mut c = st.conn()?;
    let tx = c
        .transaction_with_behavior(rusqlite::TransactionBehavior::Immediate)
        .map_err(sql)?;
    tx.execute(
        "DELETE FROM open_upload_attempts WHERE created<=?1",
        [now - 3600],
    )
    .map_err(sql)?;
    let count: i64 = tx
        .query_row(
            "SELECT COUNT(*) FROM open_upload_attempts WHERE account=?1",
            [account],
            |r| r.get(0),
        )
        .map_err(sql)?;
    if count >= 5 {
        return Err(Error(
            StatusCode::TOO_MANY_REQUESTS,
            "You can make five upload attempts per hour. Please try again later.".into(),
        ));
    }
    tx.execute(
        "INSERT INTO open_upload_attempts(account,created) VALUES(?1,?2)",
        params![account, now],
    )
    .map_err(sql)?;
    tx.commit().map_err(sql)?;
    Ok(())
}
pub(crate) fn allowed(ext: &str) -> bool {
    native_ext(ext) || drawing_ext(ext) || matches!(ext, "step" | "stp" | "zip")
}
async fn upload(State(st): St, headers: HeaderMap, mp: Upload) -> R {
    upload_with(&st, headers, mp, &config()).await
}
pub(crate) async fn upload_with(
    st: &Arc<AppState>,
    headers: HeaderMap,
    mp: Upload,
    conf: &Config,
) -> R {
    if !conf.open() {
        return Ok(closed());
    }
    let user = identity(st, &headers).ok_or_else(|| {
        Error(
            StatusCode::UNAUTHORIZED,
            "Sign in with Discord to send a design.".into(),
        )
    })?;
    if headers
        .get(header::ORIGIN)
        .is_some_and(|h| h != "https://fixtures.dutchmancad.xyz")
    {
        return Err(Error(
            StatusCode::FORBIDDEN,
            "Open the upload page to send your design.".into(),
        ));
    }
    guard::preflight(st, &headers, &user.id)?;
    claim(st, &user.id, db::now())?;
    let UploadParts {
        temp,
        mut files,
        many,
        mut fields,
        step_dropped,
    } = read_parts(st, mp.map_err(|_| bad(RULE))?, false, false, MAX_PAIR_BYTES).await?;
    if files.len() != 1
        || !files.contains_key("native")
        || !many.is_empty()
        || fields.keys().any(|k| k != "note")
    {
        return Err(bad(
            "Send one CAD design, STEP file, or ZIP, with an optional note.",
        ));
    }
    let native = files.remove("native").ok_or_else(|| bad(RULE))?;
    if !allowed(&native.ext) {
        return Err(bad("Send a CAD design, STEP file, or ZIP."));
    }
    let note = line(&fields.remove("note").unwrap_or_default());
    if note.chars().count() > 200 {
        return Err(bad("The note must be at most 200 characters."));
    }
    let input = Intake {
        force_private: true,
        temp,
        native,
        step: None,
        companions: vec![],
        models: vec![],
        sheets: vec![],
        pdf: None,
        step_dropped,
        consent: "private".into(),
        note,
        source_program: None,
        discord: Some(user.id),
        discord_username: Some(user.username),
        discord_display_name: None,
        operator: false,
        report_id: None,
    };
    save_input(st, input, None, None).await?;
    Ok(private_page("<h1>Thank you</h1><p>Your design was received. Your files stay private and are only used to improve the converter.</p>"))
}
