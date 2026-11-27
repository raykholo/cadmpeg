//! Bearer upload links: no volunteer identity or session, and bounded streaming storage.
use super::*;
use rusqlite::OptionalExtension;

const INACTIVE: &str = "This link no longer works. Type /upload in the Dutchman CAD Discord (or DM Dutchy) to get yours.";
const MAX_UPLOADS: i64 = 50;

pub(super) fn routes() -> Router<Arc<AppState>> {
    Router::new()
        .route("/api/bot/upload-links", post(create))
        .route("/api/bot/report-links", post(create_report))
        .route("/api/bot/upload-receipts", get(receipts))
        .route("/api/bot/volunteer-requests", get(volunteer_requests))
        .layer(DefaultBodyLimit::max(2048))
        .merge(
            Router::new()
                .route("/u/{token}", get(show))
                .route("/u/{token}/files", post(files))
                .route("/u/{token}/bundle", post(bundle))
                .route("/u/{token}/volunteer", post(volunteer))
                .route_layer(axum::middleware::from_fn(private_response))
                .route_layer(axum::middleware::from_fn(bundles::pace_upload))
                .layer(DefaultBodyLimit::max(bundles::MAX_BUNDLE_BYTES)),
        )
}
async fn private_response(req: axum::extract::Request, next: axum::middleware::Next) -> Response {
    let json = send_page::wants_json(req.headers());
    let mut response = next.run(req).await;
    if response.status() == StatusCode::GONE && !json {
        response = (StatusCode::GONE, Html(send_page::inactive(INACTIVE))).into_response();
    }
    let headers = response.headers_mut();
    headers.insert(
        header::CACHE_CONTROL,
        header::HeaderValue::from_static("no-store"),
    );
    headers.insert(
        header::REFERRER_POLICY,
        header::HeaderValue::from_static("no-referrer"),
    );
    headers.insert("x-robots-tag", header::HeaderValue::from_static("noindex"));
    response
}
fn inactive() -> Error {
    Error(StatusCode::GONE, INACTIVE.into())
}

pub(super) struct Link {
    pub(super) id: i64,
    pub(super) discord: String,
    pub(super) report_expires: Option<i64>,
    pub(super) report_id: Option<String>,
}
/// Indexed lookup by SHA-256, followed by a fixed-size constant-time comparison, also
/// performed on misses. Retained tokens are used only to return the URL to the bot.
fn lookup(c: &Connection, token: &str) -> Result<Link, Error> {
    use subtle::ConstantTimeEq;
    let hash = Sha256::digest(token.as_bytes());
    let found = c
        .query_row(
            "SELECT id,discord_user_id,token_hash,revoked,report_expires,uploads_used,report_id FROM upload_links WHERE token_hash=?1",
            params![hash.as_slice()],
            |r| {
                Ok((
                    r.get::<_, i64>(0)?,
                    r.get::<_, String>(1)?,
                    r.get::<_, Vec<u8>>(2)?,
                    r.get::<_, Option<i64>>(3)?,
                    r.get::<_, Option<i64>>(4)?,
                    r.get::<_, i64>(5)?,
                    r.get::<_, Option<String>>(6)?,
                ))
            },
        )
        .optional()
        .map_err(sql)?;
    let stored: [u8; 32] = found
        .as_ref()
        .and_then(|r| r.2.as_slice().try_into().ok())
        .unwrap_or([0; 32]);
    let equal: bool = hash.as_slice().ct_eq(&stored).into();
    match found {
        Some((id, discord, _, None, report_expires, used, report_id))
            if equal && report_expires.is_none_or(|expires| expires > db::now() && used == 0) =>
        {
            // Old rows have only a digest. Retain their token once its owner uses it.
            c.execute("UPDATE upload_links SET token=?1 WHERE id=?2 AND token IS NULL AND report_id IS NULL AND revoked IS NULL AND NOT EXISTS (SELECT 1 FROM upload_links WHERE discord_user_id=?3 AND revoked IS NULL AND token IS NOT NULL)", params![token,id,discord]).map_err(sql)?;
            Ok(Link {
                id,
                discord,
                report_expires,
                report_id,
            })
        }
        _ => Err(inactive()),
    }
}
fn quota() -> Error {
    Error(
        StatusCode::TOO_MANY_REQUESTS,
        "Your upload allowance is 5 GB total and 50 uploads per rolling 24 hours.".into(),
    )
}

/// Reserve each chunk atomically across server copies, before writing it. Cancellation
/// and validation failures refund the reservation; accepted bytes stay charged, including
/// duplicate submissions. Reserving a slot before reading also bounds concurrent uploads.
pub(super) struct Budget<'a> {
    st: &'a AppState,
    pub(super) link: Link,
    bytes: i64,
    upload_id: i64,
    accepted: bool,
}
impl<'a> Budget<'a> {
    fn begin(st: &'a AppState, token: &str) -> Result<Self, Error> {
        let mut c = st.conn()?;
        let tx = c
            .transaction_with_behavior(rusqlite::TransactionBehavior::Immediate)
            .map_err(sql)?;
        // The immediate transaction serializes lookup and slot claim across connections.
        let link = lookup(&tx, token)?;
        let now = db::now();
        let changed = tx.execute("INSERT INTO upload_link_uploads(link_id,discord_user_id,created) SELECT ?1,?2,?3 WHERE (SELECT COALESCE(SUM(bytes_used),0) FROM discord_storage WHERE discord_user_id=?2)<?4 AND (SELECT COUNT(*) FROM upload_link_uploads WHERE discord_user_id=?2 AND created>?5)<?6",params![link.id,link.discord,now,MAX_BYTES_PER_VOLUNTEER,now-86400,MAX_UPLOADS]).map_err(sql)?;
        if changed != 1 {
            return Err(quota());
        }
        let upload_id = tx.last_insert_rowid();
        tx.execute(
            "UPDATE upload_links SET uploads_used=uploads_used+1 WHERE id=?1",
            [link.id],
        )
        .map_err(sql)?;
        tx.commit().map_err(sql)?;
        Ok(Self {
            st,
            link,
            bytes: 0,
            upload_id,
            accepted: false,
        })
    }
    pub(super) fn charge(&mut self, bytes: i64) -> Result<(), Error> {
        let c = self.st.conn()?;
        let changed = c.execute("UPDATE upload_links SET bytes_used=bytes_used+?1 WHERE id=?2 AND revoked IS NULL AND (SELECT COALESCE(SUM(bytes_used),0) FROM discord_storage WHERE discord_user_id=?3)+?1<=?4",params![bytes,self.link.id,self.link.discord,MAX_BYTES_PER_VOLUNTEER]).map_err(sql)?;
        if changed != 1 {
            let revoked = c
                .query_row(
                    "SELECT revoked IS NOT NULL FROM upload_links WHERE id=?1",
                    [self.link.id],
                    |r| r.get::<_, bool>(0),
                )
                .optional()
                .map_err(sql)?
                .unwrap_or(true);
            return Err(if revoked { inactive() } else { quota() });
        }
        self.bytes += bytes;
        Ok(())
    }
}
impl Drop for Budget<'_> {
    fn drop(&mut self) {
        if !self.accepted {
            if let Ok(mut c) = self.st.conn() {
                let Ok(tx) = c.transaction_with_behavior(rusqlite::TransactionBehavior::Immediate)
                else {
                    return;
                };
                if tx.execute("UPDATE upload_links SET bytes_used=bytes_used-?1,uploads_used=uploads_used-1 WHERE id=?2",params![self.bytes,self.link.id]).is_ok()
                    && tx.execute("DELETE FROM upload_link_uploads WHERE id=?1", [self.upload_id]).is_ok()
                {
                    let _ = tx.commit();
                }
            }
        }
    }
}
pub(super) fn receipt(
    c: &Connection,
    link: &Link,
    name: &str,
    size: i64,
    kind: &str,
    consent: &str,
) -> Result<(), Error> {
    if c.execute("INSERT INTO upload_receipts(link_id,discord_user_id,file_name,size,kind,consent,created,report_id) SELECT ?1,?2,?3,?4,?5,?6,?7,report_id FROM upload_links WHERE id=?1 AND revoked IS NULL",params![link.id,link.discord,name,size,kind,if link.report_expires.is_some() { "private" } else { consent },db::now()]).map_err(sql)? != 1 {
        return Err(inactive());
    }
    Ok(())
}
#[derive(Deserialize)]
#[serde(deny_unknown_fields)]
struct Create {
    discord_user_id: String,
    username: String,
    #[serde(default)]
    new: bool,
}
async fn create(State(st): St, req: axum::extract::Request) -> R {
    use base64::{engine::general_purpose::URL_SAFE_NO_PAD, Engine};
    use rand::RngCore;
    let bytes = axum::body::to_bytes(req.into_body(), 2048)
        .await
        .map_err(|_| bad("Invalid link request."))?;
    let input: Create = serde_json::from_slice(&bytes).map_err(|_| bad("Invalid link request."))?;
    discord_id(Some(&input.discord_user_id))?;
    let username = input.username.trim();
    if username.is_empty()
        || username.chars().count() > 100
        || username.chars().any(char::is_control)
    {
        return Err(bad("Invalid Discord username."));
    }
    let mut random = [0; 32];
    rand::rngs::OsRng.fill_bytes(&mut random);
    let token = URL_SAFE_NO_PAD.encode(random);
    let hash = Sha256::digest(token.as_bytes());
    let now = db::now();
    let mut c = st.conn()?;
    let tx = c
        .transaction_with_behavior(rusqlite::TransactionBehavior::Immediate)
        .map_err(sql)?;
    if !input.new {
        let current: Option<String> = tx
            .query_row(
                "SELECT token FROM upload_links WHERE discord_user_id=?1 AND revoked IS NULL AND token IS NOT NULL ORDER BY id DESC LIMIT 1",
                [&input.discord_user_id],
                |r| r.get(0),
            )
            .optional()
            .map_err(sql)?;
        if let Some(token) = current {
            tx.commit().map_err(sql)?;
            return Ok((
                StatusCode::OK,
                [(header::CACHE_CONTROL, "no-store")],
                Json(json!({"url":format!("{}/u/{token}",crate::base_url()),"created":false})),
            )
                .into_response());
        }
    } else {
        let count: i64 = tx
            .query_row(
                "SELECT COUNT(*) FROM upload_link_replacements WHERE discord_user_id=?1 AND created>?2",
                params![input.discord_user_id, now - 86400],
                |r| r.get(0),
            )
            .map_err(sql)?;
        if count >= 3 {
            return Err(Error(
                StatusCode::TOO_MANY_REQUESTS,
                "You can replace your upload link at most 3 times in 24 hours.".into(),
            ));
        }
        tx.execute(
            "INSERT INTO upload_link_replacements(discord_user_id,created) VALUES(?1,?2)",
            params![input.discord_user_id, now],
        )
        .map_err(sql)?;
        tx.execute(
            "UPDATE upload_links SET revoked=?1 WHERE discord_user_id=?2 AND report_id IS NULL AND revoked IS NULL",
            params![now, input.discord_user_id],
        )
        .map_err(sql)?;
    }
    // expires remains only for compatibility with the old NOT NULL schema; never read it.
    tx.execute("INSERT INTO upload_links(token_hash,token,discord_user_id,username,created,expires) VALUES(?1,?2,?3,?4,?5,0)",params![hash.as_slice(),token,input.discord_user_id,username,now]).map_err(sql)?;
    tx.commit().map_err(sql)?;
    Ok((
        StatusCode::CREATED,
        [(header::CACHE_CONTROL, "no-store")],
        Json(json!({"url":format!("{}/u/{token}",crate::base_url()),"created":true})),
    )
        .into_response())
}

#[derive(Deserialize)]
#[serde(deny_unknown_fields)]
struct CreateReport {
    discord_user_id: String,
    username: String,
    report_id: String,
}
async fn create_report(State(st): St, req: axum::extract::Request) -> R {
    use base64::{engine::general_purpose::URL_SAFE_NO_PAD, Engine};
    use rand::RngCore;
    let bytes = axum::body::to_bytes(req.into_body(), 2048)
        .await
        .map_err(|_| bad("Invalid link request."))?;
    let input: CreateReport =
        serde_json::from_slice(&bytes).map_err(|_| bad("Invalid link request."))?;
    discord_id(Some(&input.discord_user_id))?;
    let username = input.username.trim();
    if username.is_empty()
        || username.chars().count() > 100
        || username.chars().any(char::is_control)
    {
        return Err(bad("Invalid Discord username."));
    }
    if input.report_id.is_empty()
        || input.report_id.len() > 64
        || !input
            .report_id
            .bytes()
            .all(|b| b.is_ascii_alphanumeric() || b"._-".contains(&b))
    {
        return Err(bad("Invalid report ID."));
    }
    let mut random = [0; 32];
    rand::rngs::OsRng.fill_bytes(&mut random);
    let token = URL_SAFE_NO_PAD.encode(random);
    let hash = Sha256::digest(token.as_bytes());
    let now = db::now();
    let expires = now + 72 * 3600;
    let mut c = st.conn()?;
    let tx = c
        .transaction_with_behavior(rusqlite::TransactionBehavior::Immediate)
        .map_err(sql)?;
    let count: i64 = tx.query_row("SELECT COUNT(*) FROM upload_links WHERE discord_user_id=?1 AND report_expires IS NOT NULL AND created>?2", params![input.discord_user_id, now-86400], |r| r.get(0)).map_err(sql)?;
    if count >= 3 {
        return Err(Error(
            StatusCode::TOO_MANY_REQUESTS,
            "You can request at most 3 report links in 24 hours.".into(),
        ));
    }
    tx.execute(
        "UPDATE upload_links SET revoked=?1 WHERE report_id=?2 AND discord_user_id=?3 AND revoked IS NULL",
        params![now, input.report_id, input.discord_user_id],
    )
    .map_err(sql)?;
    tx.execute("INSERT INTO upload_links(token_hash,discord_user_id,username,created,expires,report_id,report_expires) VALUES(?1,?2,?3,?4,0,?5,?6)", params![hash.as_slice(),input.discord_user_id,username,now,input.report_id,expires]).map_err(sql)?;
    tx.commit().map_err(sql)?;
    Ok((
        StatusCode::CREATED,
        [(header::CACHE_CONTROL, "no-store")],
        Json(json!({"url":format!("{}/u/{token}",crate::base_url()),"expires":expires})),
    )
        .into_response())
}

async fn receipts(
    State(st): St,
    query: Result<Query<ListQuery>, axum::extract::rejection::QueryRejection>,
) -> R {
    let Query(q) = query.map_err(|_| bad("Invalid receipt cursor or limit."))?;
    let after = q.after.unwrap_or(0);
    let limit = q.limit.unwrap_or(50);
    if after < 0 || !(1..=100).contains(&limit) {
        return Err(bad("Use after >= 0 and limit 1 to 100."));
    }
    let c = st.conn()?;
    let mut stmt = c.prepare("SELECT id,discord_user_id,file_name,size,kind,consent,created,report_id FROM upload_receipts WHERE id>?1 ORDER BY id LIMIT ?2").map_err(sql)?;
    let receipts = stmt.query_map(params![after,limit as i64],|r|Ok(json!({"id":r.get::<_,i64>(0)?,"discord_user_id":r.get::<_,String>(1)?,"file_name":r.get::<_,String>(2)?,"size":r.get::<_,i64>(3)?,"kind":r.get::<_,String>(4)?,"consent":r.get::<_,String>(5)?,"created":r.get::<_,i64>(6)?,"report_id":r.get::<_,Option<String>>(7)?}))).map_err(sql)?.collect::<Result<Vec<_>,_>>().map_err(sql)?;
    let next = receipts
        .last()
        .and_then(|r| r["id"].as_i64())
        .unwrap_or(after);
    Ok((
        [(header::CACHE_CONTROL, "no-store")],
        Json(json!({"receipts":receipts,"next":next})),
    )
        .into_response())
}
fn render(st: &AppState, token: &str, link: &Link) -> R {
    let action = format!("/u/{token}");
    let c = st.conn()?;
    if let Some(expires) = link.report_expires {
        return Ok(Html(send_page::render_report(
            &format!("{action}/files"),
            &format!("{action}/bundle"),
            expires,
        ))
        .into_response());
    }
    let received = send_page::received(&c, None, Some(link.id))?;
    let offer = send_page::offer_html(&format!("{action}/volunteer"), offer_state(&c, link)?);
    Ok(Html(send_page::render(
        &format!("{action}/files"),
        &format!("{action}/bundle"),
        false,
        &received,
        None,
        &offer,
    ))
    .into_response())
}

async fn show(State(st): St, Path(token): Path<String>) -> R {
    let link = lookup(&*st.conn()?, &token)?;
    render(&st, &token, &link)
}
async fn files(State(st): St, Path(token): Path<String>, headers: HeaderMap, mp: Upload) -> R {
    let link = lookup(&*st.conn()?, &token)?;
    guard::preflight(&st, &headers, &link.discord)?;
    let mut budget = Budget::begin(&st, &token)?;
    let mut input = read_budget(
        &st,
        mp.map_err(|_| bad(RULE))?,
        false,
        MAX_PAIR_BYTES,
        Some(&mut budget),
    )
    .await?;
    input.discord = Some(budget.link.discord.clone());
    let (name, size) = send_page::summary(&input);
    let (p, _) = save_input(&st, input, None, Some(&budget.link)).await?;
    budget.accepted = true;
    if send_page::wants_json(&headers) {
        return Ok(send_page::success(&name, size, p["step_note"].as_str()));
    }
    if budget.link.report_expires.is_some() {
        return Ok(Html(send_page::inactive(
            "Thank you. Your file has been received. This link has now closed.",
        ))
        .into_response());
    }
    render(&st, &token, &budget.link)
}
async fn bundle(State(st): St, Path(token): Path<String>, headers: HeaderMap, mp: Upload) -> R {
    let link = lookup(&*st.conn()?, &token)?;
    guard::preflight(&st, &headers, &link.discord)?;
    let mut budget = Budget::begin(&st, &token)?;
    let id = bundles::receive_link(
        &st,
        mp.map_err(|_| bad("Send one .zip, up to 500 MB."))?,
        &mut budget,
    )
    .await?;
    budget.accepted = true;
    let response = send_page::bundle_success(&*st.conn()?, id)?;
    bundles::start(st.clone(), id);
    if send_page::wants_json(&headers) {
        return Ok(response);
    }
    if budget.link.report_expires.is_some() {
        return Ok(Html(send_page::inactive(
            "Thank you. Your file has been received. This link has now closed.",
        ))
        .into_response());
    }
    render(&st, &token, &budget.link)
}

fn offer_state(c: &Connection, link: &Link) -> Result<send_page::OfferState, Error> {
    let member: bool = c
        .query_row(
            "SELECT EXISTS(SELECT 1 FROM volunteers WHERE discord_user_id=?1)",
            [&link.discord],
            |r| r.get(0),
        )
        .map_err(sql)?;
    if member {
        return Ok(send_page::OfferState::Member);
    }
    let requested: bool = c
        .query_row(
            "SELECT EXISTS(SELECT 1 FROM volunteer_requests WHERE discord_user_id=?1)",
            [&link.discord],
            |r| r.get(0),
        )
        .map_err(sql)?;
    Ok(if requested {
        send_page::OfferState::Requested
    } else {
        send_page::OfferState::Invite
    })
}
async fn volunteer(State(st): St, Path(token): Path<String>, headers: HeaderMap) -> R {
    let c = st.conn()?;
    let link = lookup(&c, &token)?;
    if link.report_expires.is_some() {
        return Err(inactive());
    }
    let mut state = offer_state(&c, &link)?;
    if !matches!(state, send_page::OfferState::Member) {
        c.execute(
            "INSERT INTO volunteer_requests(discord_user_id,username,link_id,created) SELECT discord_user_id,username,id,?1 FROM upload_links WHERE id=?2 AND revoked IS NULL ON CONFLICT(discord_user_id) DO NOTHING",
            params![db::now(), link.id],
        ).map_err(sql)?;
        // Revalidate if a replacement raced with the insert.
        lookup(&c, &token)?;
        state = send_page::OfferState::Requested;
    }
    if send_page::wants_json(&headers) {
        return Ok(Json(json!({"ok":true,"message":state.message(),"already_volunteer":matches!(state, send_page::OfferState::Member)})).into_response());
    }
    drop(c);
    render(&st, &token, &link)
}
async fn volunteer_requests(
    State(st): St,
    query: Result<Query<ListQuery>, axum::extract::rejection::QueryRejection>,
) -> R {
    let Query(q) = query.map_err(|_| bad("Invalid request cursor or limit."))?;
    let after = q.after.unwrap_or(0);
    let limit = q.limit.unwrap_or(50);
    if after < 0 || !(1..=100).contains(&limit) {
        return Err(bad("Use after >= 0 and limit 1 to 100."));
    }
    let c = st.conn()?;
    let mut stmt = c.prepare("SELECT id,discord_user_id,username,created FROM volunteer_requests WHERE id>?1 ORDER BY id LIMIT ?2").map_err(sql)?;
    let requests = stmt.query_map(params![after,limit as i64], |r| Ok(json!({"id":r.get::<_,i64>(0)?,"discord_user_id":r.get::<_,String>(1)?,"username":r.get::<_,String>(2)?,"created":r.get::<_,i64>(3)?}))).map_err(sql)?.collect::<Result<Vec<_>,_>>().map_err(sql)?;
    let next = requests
        .last()
        .and_then(|r| r["id"].as_i64())
        .unwrap_or(after);
    Ok((
        [(header::CACHE_CONTROL, "no-store")],
        Json(json!({"requests":requests,"next":next})),
    )
        .into_response())
}

pub(super) fn chunk_link(st: &AppState, token: &str) -> Result<i64, Error> {
    let c = st.conn()?;
    lookup(&c, token).map(|link| link.id)
}

pub(super) fn preflight(st: &AppState, token: &str, headers: &HeaderMap) -> Result<(), Error> {
    let link = lookup(&*st.conn()?, token)?;
    guard::preflight(st, headers, &link.discord)
}
