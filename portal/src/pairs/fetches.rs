//! Durable, disk-backed share-link intake. No remote error text or URL is exposed or logged.
use super::*;
use base64::{engine::general_purpose::URL_SAFE_NO_PAD, Engine};
use reqwest::{Method, Url};
use rusqlite::OptionalExtension;
use std::{
    net::{IpAddr, SocketAddr},
    os::{
        fd::AsRawFd,
        unix::fs::{DirBuilderExt, OpenOptionsExt},
    },
    time::Duration,
};

const UNSUPPORTED: &str =
    "This kind of link can't be fetched automatically; a person will fetch it.";
const NETWORK: &str = "The download could not finish; check the share link, or use /upload.";
const LEASE: i64 = 600;

pub(super) fn routes() -> Router<Arc<AppState>> {
    Router::new()
        .route("/api/bot/fetches", get(list).post(create))
        .route("/api/bot/fetches/{id}", get(get_one))
        .layer(DefaultBodyLimit::max(8192))
}
#[derive(Deserialize)]
#[serde(deny_unknown_fields)]
struct Create {
    url: String,
    report_id: Option<Value>,
    discord_user_id: String,
    discord_username: String,
    #[serde(default = "private")]
    consent: String,
    #[serde(default)]
    note: String,
}
fn private() -> String {
    "private".into()
}

#[derive(Debug)]
struct Target {
    kind: &'static str,
    url: Url,
}
fn host_is(host: &str, domain: &str) -> bool {
    host == domain || host.strip_suffix(domain).is_some_and(|s| s.ends_with('.'))
}
fn classify(raw: &str) -> Result<Target, Error> {
    let mut url = Url::parse(raw).map_err(|_| bad("Use a valid https share link."))?;
    if url.scheme() != "https" {
        return Err(bad("Only https links can be fetched."));
    }
    if !url.username().is_empty() || url.password().is_some() || url.host_str().is_none() {
        return Err(bad("Use a share link without a username or password."));
    }
    url.set_fragment(None);
    let host = url.host_str().unwrap_or_default();
    let kind = if matches!(host, "1drv.ms" | "onedrive.live.com") {
        "onedrive"
    } else if host == "docs.google.com"
        || [
            "wetransfer.com",
            "we.tl",
            "icloud.com",
            "box.com",
            "mega.nz",
            "mega.co.nz",
            "mega.io",
        ]
        .iter()
        .any(|d| host_is(host, d))
    {
        "unsupported"
    } else if host == "drive.google.com" {
        let segments: Vec<_> = url.path_segments().into_iter().flatten().collect();
        let id = if segments.first() == Some(&"file") && segments.get(1) == Some(&"d") {
            segments.get(2).map(|s| s.to_string())
        } else if matches!(url.path(), "/open" | "/uc") {
            url.query_pairs()
                .find(|(k, _)| k == "id")
                .map(|(_, v)| v.into_owned())
        } else {
            None
        };
        let id = id
            .filter(|s| {
                !s.is_empty()
                    && s.bytes()
                        .all(|b| b.is_ascii_alphanumeric() || matches!(b, b'_' | b'-'))
            })
            .ok_or_else(|| bad(UNSUPPORTED))?;
        url = Url::parse("https://drive.usercontent.google.com/download").unwrap();
        url.query_pairs_mut()
            .append_pair("id", &id)
            .append_pair("export", "download")
            .append_pair("confirm", "t");
        "google-drive"
    } else if matches!(host, "dropbox.com" | "www.dropbox.com")
        && (url.path().starts_with("/s/") || url.path().starts_with("/scl/fi/"))
    {
        let params: Vec<_> = url
            .query_pairs()
            .filter(|(k, _)| k != "dl")
            .map(|(k, v)| (k.into_owned(), v.into_owned()))
            .collect();
        url.set_query(None);
        url.query_pairs_mut()
            .extend_pairs(params)
            .append_pair("dl", "1");
        "dropbox"
    } else {
        "direct"
    };
    Ok(Target { kind, url })
}
fn share_url(link: &str) -> Url {
    Url::parse(&format!(
        "https://my.microsoftpersonalcontent.com/_api/v2.0/shares/u!{}/driveitem",
        URL_SAFE_NO_PAD.encode(link)
    ))
    .unwrap()
}
async fn create(State(st): St, req: axum::extract::Request) -> R {
    let bytes = axum::body::to_bytes(req.into_body(), 8192)
        .await
        .map_err(|_| bad("Invalid fetch request."))?;
    let input: Create =
        serde_json::from_slice(&bytes).map_err(|_| bad("Invalid fetch request."))?;
    discord_id(Some(&input.discord_user_id))?;
    let username = identity_field(Some(input.discord_username))?
        .ok_or_else(|| bad("Supply a Discord username."))?;
    if !matches!(input.consent.as_str(), "private" | "cc0") {
        return Err(bad("Choose private or CC0 consent."));
    }
    if input.note.chars().count() > 200 {
        return Err(bad("The note must be at most 200 characters."));
    }
    let report_id = input.report_id.and_then(|id| {
        id.as_str()
            .filter(|id| valid_report_id(id))
            .map(str::to_owned)
    });
    // Invalid schemes become durable failures too, so the bot can report the plain reason.
    let kind = classify(&input.url).map_or("unsupported", |t| t.kind);
    let mut c = st.conn()?;
    let tx = c
        .transaction_with_behavior(rusqlite::TransactionBehavior::Immediate)
        .map_err(sql)?;
    let existing = tx.query_row("SELECT id FROM fetches WHERE url=?1 AND discord_user_id=?2 AND status IN ('queued','fetching')", params![input.url,input.discord_user_id], |r| r.get::<_,i64>(0)).optional().map_err(sql)?;
    let (id, status) = if let Some(id) = existing {
        (id, StatusCode::OK)
    } else {
        // A non-public accounting row shares the personal-upload storage ledger. It has no
        // retained token and is already revoked, so /upload new cannot cancel a running fetch.
        let hash = Sha256::digest(rand::random::<[u8; 32]>());
        tx.execute("INSERT INTO upload_links(token_hash,discord_user_id,username,created,expires,revoked,report_id) VALUES(?1,?2,?3,?4,0,?4,?5)",params![hash.as_slice(),input.discord_user_id,username,db::now(),report_id]).map_err(sql)?;
        let link = tx.last_insert_rowid();
        tx.execute("INSERT INTO fetches(url,discord_user_id,discord_username,consent,note,kind,storage_link_id,created_at) VALUES(?1,?2,?3,?4,?5,?6,?7,?8)",params![input.url,input.discord_user_id,username,input.consent,line(&input.note),kind,link,db::now()]).map_err(sql)?;
        (tx.last_insert_rowid(), StatusCode::ACCEPTED)
    };
    tx.commit().map_err(sql)?;
    Ok((
        status,
        [(header::CACHE_CONTROL, "no-store")],
        Json(json!({"id":id})),
    )
        .into_response())
}
fn view(r: &rusqlite::Row<'_>) -> rusqlite::Result<Value> {
    Ok(
        json!({"id":r.get::<_,i64>(0)?,"status":r.get::<_,String>(1)?,"reason":r.get::<_,Option<String>>(2)?,"kind":r.get::<_,String>(3)?,"name":r.get::<_,Option<String>>(4)?,"size":r.get::<_,Option<i64>>(5)?,"pair_id":r.get::<_,Option<i64>>(6)?,"bundle_id":r.get::<_,Option<i64>>(7)?,"created_at":r.get::<_,String>(8)?,"finished_at":r.get::<_,Option<String>>(9)?}),
    )
}
const COLUMNS: &str = "id,status,reason,kind,name,size,pair_id,bundle_id,strftime('%Y-%m-%dT%H:%M:%SZ',created_at,'unixepoch'),strftime('%Y-%m-%dT%H:%M:%SZ',finished_at,'unixepoch')";
async fn get_one(State(st): St, Path(id): Path<i64>) -> R {
    let value = st
        .conn()?
        .query_row(
            &format!("SELECT {COLUMNS} FROM fetches WHERE id=?1"),
            [id],
            view,
        )
        .optional()
        .map_err(sql)?
        .ok_or_else(missing)?;
    Ok(([(header::CACHE_CONTROL, "no-store")], Json(value)).into_response())
}
#[derive(Deserialize)]
struct Cursor {
    after: Option<i64>,
    limit: Option<usize>,
}
async fn list(State(st): St, Query(q): Query<Cursor>) -> R {
    let after = q.after.unwrap_or(0);
    if after < 0 {
        return Err(bad("Invalid fetch cursor."));
    }
    let c = st.conn()?;
    let mut stmt = c
        .prepare(&format!(
            "SELECT {COLUMNS} FROM fetches WHERE id>?1 ORDER BY id LIMIT ?2"
        ))
        .map_err(sql)?;
    let values = stmt
        .query_map(params![after, q.limit.unwrap_or(50).min(100) as i64], view)
        .map_err(sql)?
        .collect::<Result<Vec<_>, _>>()
        .map_err(sql)?;
    Ok((
        [(header::CACHE_CONTROL, "no-store")],
        Json(json!({"fetches":values})),
    )
        .into_response())
}
pub(super) fn complete(
    c: &Connection,
    id: i64,
    pair: Option<i64>,
    bundle: Option<i64>,
) -> Result<(), Error> {
    c.execute("UPDATE fetches SET status='done',pair_id=?2,bundle_id=?3,reason=NULL,finished_at=?4,claimed_at=NULL WHERE id=?1",params![id,pair,bundle,db::now()]).map_err(sql)?;
    Ok(())
}

// Be conservative about special-purpose networks, including mapped IPv4 and transition ranges.
fn global(ip: IpAddr) -> bool {
    match ip {
        IpAddr::V4(v) => {
            let [a, b, c, _] = v.octets();
            !(a == 0
                || a == 10
                || a == 127
                || a >= 224
                || (a == 100 && (64..=127).contains(&b))
                || (a == 169 && b == 254)
                || (a == 172 && (16..=31).contains(&b))
                || (a == 192 && (b == 168 || b == 0 || (b == 88 && c == 99)))
                || (a == 198 && (b == 18 || b == 19 || (b == 51 && c == 100)))
                || (a == 203 && b == 0 && c == 113))
        }
        IpAddr::V6(v) => {
            if let Some(v4) = v.to_ipv4_mapped() {
                return global(IpAddr::V4(v4));
            }
            let s = v.segments();
            (s[0] & 0xe000) == 0x2000
                && s[0] != 0x2002
                && !(s[0] == 0x2001 && (s[1] < 0x0200 || s[1] == 0x0db8))
        }
    }
}
#[derive(Clone, Copy)]
pub(crate) struct Network {
    guard: fn(IpAddr) -> bool,
    allow_http: bool,
    cap: usize,
    read_timeout: Duration,
    whole_timeout: Duration,
    retry_delay: Duration,
}
impl Default for Network {
    fn default() -> Self {
        Self {
            guard: global,
            allow_http: false,
            cap: usize::MAX,
            read_timeout: Duration::from_secs(60),
            whole_timeout: Duration::from_secs(30 * 60),
            retry_delay: Duration::from_secs(1),
        }
    }
}
#[derive(Debug)]
struct Failure {
    reason: String,
    retry: bool,
}
impl From<AppError> for Failure {
    fn from(e: AppError) -> Self {
        Error::from(e).into()
    }
}
impl From<Error> for Failure {
    fn from(e: Error) -> Self {
        Self {
            reason: e.1,
            retry: false,
        }
    }
}
impl From<std::io::Error> for Failure {
    fn from(_: std::io::Error) -> Self {
        bad("Could not store the downloaded file.").into()
    }
}
fn network_error(_: reqwest::Error) -> Failure {
    Failure {
        reason: NETWORK.into(),
        retry: true,
    }
}
impl Network {
    async fn request(
        &self,
        method: Method,
        mut url: Url,
        body: Option<Value>,
        mut headers: HeaderMap,
    ) -> Result<reqwest::Response, Failure> {
        for hop in 0..=5 {
            if url.scheme() != "https" && !(self.allow_http && url.scheme() == "http") {
                return Err(bad("Only https links can be fetched.").into());
            }
            if !url.username().is_empty() || url.password().is_some() {
                return Err(bad("Use a share link without a username or password.").into());
            }
            let host = url
                .host_str()
                .ok_or_else(|| bad("Invalid download address."))?
                .trim_matches(['[', ']']);
            let port = url
                .port_or_known_default()
                .ok_or_else(|| bad("Invalid download address."))?;
            let addresses: Vec<SocketAddr> = if let Ok(ip) = host.parse::<IpAddr>() {
                vec![SocketAddr::new(ip, port)]
            } else {
                tokio::net::lookup_host((host, port))
                    .await
                    .map_err(|_| Failure {
                        reason: NETWORK.into(),
                        retry: true,
                    })?
                    .collect()
            };
            if addresses.is_empty() || addresses.iter().any(|a| !(self.guard)(a.ip())) {
                return Err(bad(
                    "This link points to a private or reserved network and can't be fetched.",
                )
                .into());
            }
            // Disable environment proxies and automatic redirects. TLS still verifies the
            // original hostname; every connection uses only the checked DNS result.
            let client = reqwest::Client::builder()
                .no_proxy()
                .redirect(reqwest::redirect::Policy::none())
                .connect_timeout(Duration::from_secs(15))
                .read_timeout(self.read_timeout)
                .resolve_to_addrs(host, &addresses)
                .build()
                .map_err(network_error)?;
            let mut request = client
                .request(method.clone(), url.clone())
                .headers(headers.clone());
            if let Some(body) = &body {
                request = request.json(body);
            }
            let response = request.send().await.map_err(network_error)?;
            if response.status().is_redirection() {
                if hop == 5 {
                    return Err(bad("This link redirects too many times; use /upload.").into());
                }
                let next = response
                    .headers()
                    .get(header::LOCATION)
                    .and_then(|h| h.to_str().ok())
                    .and_then(|s| url.join(s).ok())
                    .ok_or_else(|| bad("The download link has an invalid redirect."))?;
                if next.origin() != url.origin() {
                    headers.remove(header::AUTHORIZATION);
                    headers.remove("prefer");
                }
                url = next;
                continue;
            }
            if !response.status().is_success() {
                return Err(Failure {
                    reason: "The file isn't available; check sharing permissions, or use /upload."
                        .into(),
                    retry: response.status().is_server_error(),
                });
            }
            return Ok(response);
        }
        Err(bad(NETWORK).into())
    }
    async fn json(
        &self,
        method: Method,
        url: Url,
        body: Option<Value>,
        headers: HeaderMap,
    ) -> Result<Value, Failure> {
        let mut response = self.request(method, url, body, headers).await?;
        let mut bytes = Vec::new();
        while let Some(chunk) = response.chunk().await.map_err(network_error)? {
            if bytes.len() + chunk.len() > 65536 {
                return Err(
                    bad("The sharing service returned an invalid reply; use /upload.").into(),
                );
            }
            bytes.extend_from_slice(&chunk);
        }
        serde_json::from_slice(&bytes)
            .map_err(|_| bad("The sharing service returned an invalid reply; use /upload.").into())
    }
}
fn unescape(s: &str) -> Option<String> {
    let bytes = s.as_bytes();
    let mut out = Vec::new();
    let mut i = 0;
    while i < bytes.len() {
        if bytes[i] == b'%' {
            let hex = s.get(i + 1..i + 3)?;
            out.push(u8::from_str_radix(hex, 16).ok()?);
            i += 3;
        } else {
            out.push(bytes[i]);
            i += 1;
        }
    }
    String::from_utf8(out).ok()
}
fn disposition(headers: &HeaderMap) -> Option<String> {
    let value = headers.get(header::CONTENT_DISPOSITION)?.to_str().ok()?;
    let parts: Vec<_> = value
        .split(';')
        .skip(1)
        .filter_map(|p| p.trim().split_once('='))
        .collect();
    parts
        .iter()
        .find_map(|(k, v)| {
            if !k.eq_ignore_ascii_case("filename*") {
                return None;
            }
            let mut fields = v.trim_matches('"').splitn(3, '\'');
            if !fields.next()?.eq_ignore_ascii_case("utf-8") {
                return None;
            }
            fields.next()?;
            unescape(fields.next()?)
        })
        .or_else(|| {
            parts
                .iter()
                .find(|(k, _)| k.eq_ignore_ascii_case("filename"))
                .map(|(_, v)| v.trim_matches('"').to_string())
        })
}
fn cap(name: &str, network: Network) -> usize {
    (if extension(name) == "zip" {
        bundles::MAX_BUNDLE_BYTES
    } else {
        MAX_PAIR_BYTES
    })
    .min(network.cap)
}
fn size_check(size: u64, limit: usize) -> Result<(), Error> {
    if size > limit as u64 {
        Err(bad("The file exceeds the download limit (500 MB)."))
    } else {
        Ok(())
    }
}
fn charge(st: &AppState, id: i64, bytes: i64) -> Result<(), Error> {
    let changed = st.conn()?.execute("UPDATE upload_links SET bytes_used=bytes_used+?2 WHERE id=(SELECT storage_link_id FROM fetches WHERE id=?1) AND (SELECT COALESCE(SUM(bytes_used),0) FROM discord_storage WHERE discord_user_id=(SELECT discord_user_id FROM fetches WHERE id=?1))+?2<=?3", params![id,bytes,MAX_BYTES_PER_VOLUNTEER]).map_err(sql)?;
    if changed != 1 {
        return Err(bad("Your stored files would exceed the 5 GB limit."));
    }
    Ok(())
}
fn refund(st: &AppState, id: i64) -> Result<(), Error> {
    st.conn()?.execute("UPDATE upload_links SET bytes_used=0 WHERE id=(SELECT storage_link_id FROM fetches WHERE id=?1 AND status='fetching')",[id]).map_err(sql)?;
    Ok(())
}
async fn download(
    st: &AppState,
    id: i64,
    raw: &str,
    network: Network,
) -> Result<(Temporary, File), Failure> {
    let target = if network.allow_http && raw.starts_with("http://") {
        Target {
            kind: "direct",
            url: Url::parse(raw).map_err(|_| bad("Invalid download address."))?,
        }
    } else {
        classify(raw)?
    };
    if target.kind == "unsupported" {
        return Err(bad(if target.url.host_str() == Some("docs.google.com") {
            "Google Docs files can't be fetched; download the file and use /upload."
        } else {
            UNSUPPORTED
        })
        .into());
    }
    let mut url = target.url;
    let mut suggested = None;
    if target.kind == "onedrive" {
        let token = network
            .json(
                Method::POST,
                Url::parse("https://api-badgerp.svc.ms/v1.0/token").unwrap(),
                Some(json!({"appId":"5cbed6ac-a083-4e14-b191-b4ba07653de2"})),
                HeaderMap::new(),
            )
            .await?;
        let token = token["token"].as_str().ok_or_else(|| bad(NETWORK))?;
        let mut headers = HeaderMap::new();
        headers.insert(
            header::AUTHORIZATION,
            format!("Badger {token}")
                .parse()
                .map_err(|_| bad(NETWORK))?,
        );
        headers.insert("prefer", "autoredeem".parse().unwrap());
        let item = network
            .json(Method::GET, share_url(raw), None, headers)
            .await?;
        if item.get("folder").is_some() {
            return Err(bad(
                "This OneDrive link is a folder; share the file itself, or zip the folder.",
            )
            .into());
        }
        suggested = item["name"].as_str().map(str::to_owned);
        if let Some(size) = item["size"].as_u64() {
            size_check(size, cap(suggested.as_deref().unwrap_or(""), network))?;
        }
        url = Url::parse(
            item["@content.downloadUrl"]
                .as_str()
                .ok_or_else(|| bad(NETWORK))?,
        )
        .map_err(|_| bad(NETWORK))?;
    }
    let fallback = suggested
        .or_else(|| url.path_segments()?.next_back().and_then(unescape))
        .unwrap_or_default();
    let mut response = network
        .request(Method::GET, url, None, HeaderMap::new())
        .await?;
    if response
        .headers()
        .get(header::CONTENT_TYPE)
        .and_then(|h| h.to_str().ok())
        .is_some_and(|s| {
            s.split(';')
                .next()
                .unwrap_or("")
                .trim()
                .eq_ignore_ascii_case("text/html")
        })
    {
        return Err(bad(if target.kind == "google-drive" { "Google Drive asked for a sign-in; set the link to Anyone with the link, or use /upload." } else { UNSUPPORTED }).into());
    }
    let remote_name = disposition(response.headers()).unwrap_or(fallback);
    // Check before truncation too, as multipart intake does: a long basename must
    // not hide its program extension beyond clean_name's 200-character limit.
    if crate::upload_policy::blocked(&remote_name, &[], &[]) {
        return Err(bad(&crate::upload_policy::message(&clean_name(&remote_name))).into());
    }
    let mut name = clean_name(&remote_name);
    let nameless = name.is_empty();
    if nameless {
        name = "shared-file".into();
    }
    if crate::upload_policy::blocked(&name, &[], &[]) {
        return Err(bad(&crate::upload_policy::message(&name)).into());
    }
    let declared = response.content_length();
    // With no name, defer the 500 MB check until the first bytes can identify a ZIP.
    size_check(
        declared.unwrap_or(0),
        if nameless {
            bundles::MAX_BUNDLE_BYTES.min(network.cap)
        } else {
            cap(&name, network)
        },
    )?;
    let temp = Temporary(st.data_dir.join(format!(".fetch-{id}")));
    let _ = std::fs::remove_dir_all(&temp.0);
    std::fs::DirBuilder::new().mode(0o700).create(&temp.0)?;
    let mut path = temp.0.join("bundle.zip");
    let mut out = tokio::fs::OpenOptions::new()
        .create_new(true)
        .write(true)
        .mode(0o600)
        .open(&path)
        .await?;
    let mut head = Vec::new();
    let mut hash = Sha256::new();
    let mut size = 0u64;
    while let Some(chunk) = response.chunk().await.map_err(network_error)? {
        head.extend_from_slice(&chunk[..chunk.len().min(1024 - head.len())]);
        if nameless && head.len() >= 4 && bundles::zip_signature(&head[..4]) {
            name = "shared-file.zip".into();
        }
        let limit = if nameless && head.len() < 4 {
            bundles::MAX_BUNDLE_BYTES.min(network.cap)
        } else {
            cap(&name, network)
        };
        size_check(declared.unwrap_or(0), limit)?;
        size += chunk.len() as u64;
        size_check(size, limit)?;
        if crate::upload_policy::blocked(&name, &head, &[]) {
            return Err(bad(&crate::upload_policy::message(&name)).into());
        }
        let text = String::from_utf8_lossy(&head)
            .trim_start()
            .to_ascii_lowercase();
        if text.starts_with("<!doctype html") || text.starts_with("<html") {
            return Err(bad(UNSUPPORTED).into());
        }
        charge(st, id, chunk.len() as i64)?;
        hash.update(&chunk);
        out.write_all(&chunk).await?;
    }
    out.flush().await?;
    size_check(size, cap(&name, network))?;
    if size == 0 {
        return Err(bad("The shared file is empty.").into());
    }
    let ext = extension(&name);
    if ext == "zip" && !head.get(..4).is_some_and(bundles::zip_signature) {
        return Err(bad("The bundle is not a ZIP file (PK signature missing).").into());
    }
    // Keep the native extension for the shared inspector and its format dispatch.
    if ext != "zip" {
        let native_path = temp.0.join(format!("native.{ext}"));
        tokio::fs::rename(&path, &native_path).await?;
        path = native_path;
    }
    st.conn()?
        .execute(
            "UPDATE fetches SET name=?2,size=?3 WHERE id=?1",
            params![id, name, size as i64],
        )
        .map_err(sql)
        .map_err(Error::from)?;
    Ok((
        temp,
        File {
            name,
            path,
            ext,
            hash: format!("{:x}", hash.finalize()),
            size: size as i64,
            step_schema: None,
            head,
        },
    ))
}

pub(super) fn resume(st: Arc<AppState>) {
    tokio::spawn(async move {
        loop {
            // Deliberately omit database, URL, and transport error details.
            let _ = run_next(st.clone(), Network::default()).await;
            tokio::time::sleep(Duration::from_secs(2)).await;
        }
    });
}
pub(crate) async fn run_next(st: Arc<AppState>, network: Network) -> Result<bool, Error> {
    let ids = {
        let c = st.conn()?;
        let mut q = c.prepare("SELECT id FROM fetches WHERE status='queued' OR (status='fetching' AND (claimed_at IS NULL OR claimed_at<?1)) ORDER BY id").map_err(sql)?;
        let values = q
            .query_map([db::now() - LEASE], |r| r.get::<_, i64>(0))
            .map_err(sql)?
            .collect::<Result<Vec<_>, _>>()
            .map_err(sql)?;
        values
    };
    for id in ids {
        let locks = st.data_dir.join("fetch-locks");
        std::fs::create_dir_all(&locks)?;
        let lock = std::fs::OpenOptions::new()
            .create(true)
            .truncate(false)
            .write(true)
            .mode(0o600)
            .open(locks.join(id.to_string()))?;
        // SAFETY: the descriptor remains owned until this job and its heartbeat finish.
        if unsafe { libc::flock(lock.as_raw_fd(), libc::LOCK_EX | libc::LOCK_NB) } != 0 {
            continue;
        }
        if st.conn()?.execute("UPDATE fetches SET status='fetching',claimed_at=?2 WHERE id=?1 AND (status='queued' OR (status='fetching' AND (claimed_at IS NULL OR claimed_at<?3)))",params![id,db::now(),db::now()-LEASE]).map_err(sql)? == 0 { continue; }
        let (raw,kind,discord,username,consent,note,link): (String,String,String,String,String,String,i64) = st.conn()?.query_row("SELECT url,kind,discord_user_id,discord_username,consent,note,storage_link_id FROM fetches WHERE id=?1",[id],|r| Ok((r.get(0)?,r.get(1)?,r.get(2)?,r.get(3)?,r.get(4)?,r.get(5)?,r.get(6)?))).map_err(sql)?;
        let report_id: Option<String> = st
            .conn()?
            .query_row(
                "SELECT report_id FROM upload_links WHERE id=?1",
                [link],
                |r| r.get(0),
            )
            .map_err(sql)?;
        // Remove a partial file from a dead process before attempting another request.
        let stale = Temporary(st.data_dir.join(format!(".fetch-{id}")));
        match std::fs::remove_dir_all(&stale.0) {
            Ok(()) => {}
            Err(e) if e.kind() == std::io::ErrorKind::NotFound => {}
            Err(e) => return Err(e.into()),
        }
        let work = async {
            let downloaded = async {
                for attempt in 0..=3 {
                    refund(&st, id)?;
                    match download(&st, id, &raw, network).await {
                        Ok(file) => return Ok(file),
                        Err(e) if e.retry && attempt < 3 => {
                            tokio::time::sleep(network.retry_delay * (1 << attempt)).await
                        }
                        Err(e) => return Err(Error(StatusCode::BAD_REQUEST, e.reason)),
                    }
                }
                Err(bad(NETWORK))
            }
            .await?;
            let (temp, file) = downloaded;
            let note = if note.is_empty() {
                "From a shared link".into()
            } else {
                format!("From a shared link: {note}")
            };
            if file.ext == "zip" {
                let link = links::Link {
                    id: link,
                    discord,
                    report_expires: None,
                    report_id,
                };
                let bundle = bundles::save_received(
                    &st,
                    temp,
                    None,
                    &file.name,
                    file.size,
                    &file.hash,
                    &note,
                    &consent,
                    Some(&link),
                    Some(id),
                )?;
                bundles::start(st.clone(), bundle);
            } else {
                let input = Intake {
                    force_private: false,
                    report_id,
                    temp,
                    native: file,
                    step: None,
                    companions: vec![],
                    models: vec![],
                    sheets: vec![],
                    pdf: None,
                    step_dropped: false,
                    consent,
                    note,
                    source_program: None,
                    discord: Some(discord),
                    discord_username: Some(username),
                    discord_display_name: None,
                    operator: false,
                };
                save_fetched_input(&st, input, None, None, Some(id)).await?;
            }
            Ok::<_, Error>(())
        };
        tokio::pin!(work);
        let deadline = tokio::time::sleep(network.whole_timeout);
        tokio::pin!(deadline);
        let mut heartbeat = tokio::time::interval(Duration::from_secs(30));
        let result = loop {
            tokio::select! {
                result = &mut work => break result,
                _ = &mut deadline => break Err(bad("The download took too long; use /upload.")),
                _ = heartbeat.tick() => {
                    st.conn()?.execute("UPDATE fetches SET claimed_at=?2 WHERE id=?1 AND status='fetching'",params![id,db::now()]).map_err(sql)?;
                }
            }
        };
        if let Err(e) = result {
            refund(&st, id)?;
            st.conn()?.execute("UPDATE fetches SET status='failed',reason=?2,finished_at=?3,claimed_at=NULL WHERE id=?1 AND status='fetching'",params![id,e.1,db::now()]).map_err(sql)?;
            eprintln!("fetch {id} {kind} failed");
        } else {
            eprintln!("fetch {id} {kind} done");
        }
        drop(stale);
        drop(lock);
        return Ok(true);
    }
    Ok(false)
}

#[cfg(test)]
pub(crate) fn test_network(limit: usize) -> Network {
    Network {
        guard: |_| true,
        allow_http: true,
        cap: limit,
        retry_delay: Duration::from_millis(1),
        ..Network::default()
    }
}
#[cfg(test)]
pub(crate) fn test_timing(read_ms: u64, whole_ms: u64) -> Network {
    Network {
        read_timeout: Duration::from_millis(read_ms),
        whole_timeout: Duration::from_millis(whole_ms),
        ..test_network(4096)
    }
}
#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn kinds_and_normalization() {
        for raw in [
            "https://1drv.ms/u/s!abc?e=secret",
            "https://onedrive.live.com/?id=abc",
        ] {
            assert_eq!(classify(raw).unwrap().kind, "onedrive");
            assert!(share_url(raw)
                .path()
                .contains(&format!("u!{}", URL_SAFE_NO_PAD.encode(raw))));
        }
        for raw in [
            "https://drive.google.com/file/d/abc_-123/view?usp=sharing",
            "https://drive.google.com/open?id=abc_-123",
            "https://drive.google.com/uc?id=abc_-123",
        ] {
            let t = classify(raw).unwrap();
            assert_eq!(t.kind, "google-drive");
            assert_eq!(t.url.as_str(),"https://drive.usercontent.google.com/download?id=abc_-123&export=download&confirm=t");
        }
        for raw in [
            "https://dropbox.com/s/abc/file.zip?dl=0&rlkey=secret",
            "https://www.dropbox.com/scl/fi/abc/file.zip?rlkey=secret&dl=0",
        ] {
            let t = classify(raw).unwrap();
            assert_eq!(t.kind, "dropbox");
            assert_eq!(t.url.query().unwrap(), "rlkey=secret&dl=1");
        }
        for host in [
            "docs.google.com",
            "wetransfer.com",
            "we.tl",
            "www.icloud.com",
            "box.com",
            "app.box.com",
            "mega.nz",
            "mega.co.nz",
            "mega.io",
        ] {
            assert_eq!(
                classify(&format!("https://{host}/file")).unwrap().kind,
                "unsupported"
            );
        }
        assert_eq!(
            classify("https://files.example.org/file.cad?key=x#fragment")
                .unwrap()
                .kind,
            "direct"
        );
        assert!(classify("http://example.org/file")
            .unwrap_err()
            .1
            .contains("Only https"));
        assert!(classify("https://name:password@example.org/file").is_err());
        assert_eq!(
            classify("https://box.com.example.org/file").unwrap().kind,
            "direct"
        );
    }
    #[test]
    fn private_and_reserved_addresses_are_refused() {
        for addr in [
            "127.0.0.1",
            "10.0.0.1",
            "172.16.0.1",
            "172.31.255.255",
            "192.168.1.1",
            "169.254.1.1",
            "100.64.0.1",
            "100.127.255.255",
            "224.0.0.1",
            "0.0.0.0",
            "::",
            "::1",
            "fc00::1",
            "fd01::1",
            "fe80::1",
            "ff02::1",
            "::ffff:127.0.0.1",
            "::ffff:100.64.0.1",
            "::ffff:192.168.1.1",
        ] {
            assert!(!global(addr.parse().unwrap()), "{addr}");
        }
        for addr in ["8.8.8.8", "1.1.1.1", "2606:4700:4700::1111"] {
            assert!(global(addr.parse().unwrap()));
        }
    }
    #[test]
    fn filenames_and_caps() {
        let mut h = HeaderMap::new();
        h.insert(
            header::CONTENT_DISPOSITION,
            "attachment; filename=wrong.cad; filename*=UTF-8''folder%2Fmy%20part.zip"
                .parse()
                .unwrap(),
        );
        assert_eq!(clean_name(&disposition(&h).unwrap()), "my part.zip");
        // CAD files and ZIPs share the decimal 500 MB ceiling. The former
        // 300 MiB limit must not reject files that fit the current contract.
        assert!(size_check(301 * 1024 * 1024, MAX_PAIR_BYTES).is_ok());
        for name in ["part.prt", "parts.zip"] {
            let limit = cap(name, Network::default());
            assert_eq!(limit, 500_000_000);
            for size in [499_999_999, 500_000_000] {
                assert!(size_check(size, limit).is_ok(), "{name}: {size}");
            }
            assert!(size_check(500_000_001, limit).is_err(), "{name}");
        }
    }
    #[tokio::test]
    async fn literal_and_resolved_private_hosts_and_redirect_guard() {
        let guarded = Network {
            allow_http: true,
            ..Network::default()
        };
        for raw in [
            "http://127.0.0.1/file",
            "http://localhost/file",
            "http://[::ffff:127.0.0.1]/file",
            "http://100.64.0.1/file",
        ] {
            let e = guarded
                .request(
                    Method::GET,
                    Url::parse(raw).unwrap(),
                    None,
                    HeaderMap::new(),
                )
                .await
                .unwrap_err();
            assert!(e.reason.contains("private or reserved"));
            assert!(!e.retry);
        }
        let listener = tokio::net::TcpListener::bind("127.0.0.1:0").await.unwrap();
        let port = listener.local_addr().unwrap().port();
        let app = Router::new().route(
            "/",
            get(|| async { Redirect::temporary("http://10.0.0.1/secret") }),
        );
        let server = tokio::spawn(async move {
            axum::serve(listener, app).await.unwrap();
        });
        // Only the initial local server is permitted. The private redirect is refused.
        let network = Network {
            guard: |ip| ip == "127.0.0.1".parse::<IpAddr>().unwrap(),
            allow_http: true,
            ..Network::default()
        };
        let e = network
            .request(
                Method::GET,
                Url::parse(&format!("http://localhost:{port}/")).unwrap(),
                None,
                HeaderMap::new(),
            )
            .await
            .unwrap_err();
        // localhost may also resolve to ::1; use a literal to exercise the redirect itself.
        assert!(e.reason.contains("private or reserved"));
        let e = network
            .request(
                Method::GET,
                Url::parse(&format!("http://127.0.0.1:{port}/")).unwrap(),
                None,
                HeaderMap::new(),
            )
            .await
            .unwrap_err();
        assert!(e.reason.contains("private or reserved"));
        server.abort();
    }
}
