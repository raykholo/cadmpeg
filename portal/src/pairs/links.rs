//! Bearer upload links: no volunteer identity or session, and bounded streaming storage.
use super::*;
use rusqlite::OptionalExtension;

const EXPIRED: &str = "This link has expired. Type /upload in the Dutchman CAD Discord (or DM Dutchy) to get a new one.";
const MAX_UPLOADS: i64 = 50;

pub(super) fn routes() -> Router<Arc<AppState>> {
    Router::new()
        .route("/api/bot/upload-links", post(create))
        .route("/api/bot/upload-receipts", get(receipts))
        .layer(DefaultBodyLimit::max(2048))
        .merge(
            Router::new()
                .route("/u/{token}", get(show))
                .route("/u/{token}/files", post(files))
                .route("/u/{token}/bundle", post(bundle))
                .route_layer(axum::middleware::from_fn(private_response))
                .route_layer(axum::middleware::from_fn(bundles::pace_upload))
                .layer(DefaultBodyLimit::max(bundles::MAX_BUNDLE_BYTES + 16384)),
        )
}
async fn private_response(req: axum::extract::Request, next: axum::middleware::Next) -> Response {
    let mut response = next.run(req).await;
    if response.status() == StatusCode::GONE {
        response = (
            StatusCode::GONE,
            Html(page("Upload files", "", &format!("<p>{EXPIRED}</p>"))),
        )
            .into_response();
    }
    let headers = response.headers_mut();
    headers.insert(header::CACHE_CONTROL, "no-store".parse().unwrap());
    headers.insert(header::REFERRER_POLICY, "no-referrer".parse().unwrap());
    headers.insert("x-robots-tag", "noindex".parse().unwrap());
    response
}
fn expired() -> Error {
    Error(StatusCode::GONE, EXPIRED.into())
}

pub(super) struct Link {
    pub(super) id: i64,
    pub(super) discord: String,
}
/// Indexed lookup by SHA-256, followed by a fixed-size constant-time comparison, also
/// performed on misses. Raw tokens are never persisted or compared with SQLite strings.
fn lookup(c: &Connection, token: &str) -> Result<Link, Error> {
    use subtle::ConstantTimeEq;
    let hash = Sha256::digest(token.as_bytes());
    let found = c.query_row("SELECT id,discord_user_id,token_hash,expires,bytes_used,uploads_used FROM upload_links WHERE token_hash=?1", params![hash.as_slice()], |r| Ok((r.get::<_,i64>(0)?,r.get::<_,String>(1)?,r.get::<_,Vec<u8>>(2)?,r.get::<_,i64>(3)?,r.get::<_,i64>(4)?,r.get::<_,i64>(5)?))).optional().map_err(sql)?;
    let stored: [u8; 32] = found
        .as_ref()
        .and_then(|r| r.2.as_slice().try_into().ok())
        .unwrap_or([0; 32]);
    let equal: bool = hash.as_slice().ct_eq(&stored).into();
    match found {
        Some((id, discord, _, expires, bytes, uploads))
            if equal
                && expires > db::now()
                && bytes < MAX_BYTES_PER_VOLUNTEER
                && uploads < MAX_UPLOADS =>
        {
            Ok(Link { id, discord })
        }
        _ => Err(expired()),
    }
}

/// Reserve each chunk atomically across server copies, before writing it. Cancellation
/// and validation failures refund the reservation; accepted bytes stay charged, including
/// duplicate submissions. Reserving a slot before reading also bounds concurrent uploads.
pub(super) struct Budget<'a> {
    st: &'a AppState,
    pub(super) link: Link,
    bytes: i64,
    accepted: bool,
}
impl<'a> Budget<'a> {
    fn begin(st: &'a AppState, token: &str) -> Result<Self, Error> {
        let c = st.conn()?;
        let link = lookup(&c, token)?;
        let changed = c.execute("UPDATE upload_links SET uploads_used=uploads_used+1 WHERE id=?1 AND expires>?2 AND bytes_used<?3 AND uploads_used<?4",params![link.id,db::now(),MAX_BYTES_PER_VOLUNTEER,MAX_UPLOADS]).map_err(sql)?;
        if changed != 1 {
            return Err(expired());
        }
        Ok(Self {
            st,
            link,
            bytes: 0,
            accepted: false,
        })
    }
    pub(super) fn charge(&mut self, bytes: i64) -> Result<(), Error> {
        let changed = self.st.conn()?.execute("UPDATE upload_links SET bytes_used=bytes_used+?1 WHERE id=?2 AND expires>?3 AND bytes_used+?1<=?4",params![bytes,self.link.id,db::now(),MAX_BYTES_PER_VOLUNTEER]).map_err(sql)?;
        if changed != 1 {
            return Err(expired());
        }
        self.bytes += bytes;
        Ok(())
    }
}
impl Drop for Budget<'_> {
    fn drop(&mut self) {
        if !self.accepted {
            if let Ok(c) = self.st.conn() {
                let _ = c.execute("UPDATE upload_links SET bytes_used=bytes_used-?1,uploads_used=uploads_used-1 WHERE id=?2",params![self.bytes,self.link.id]);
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
    if c.execute("INSERT INTO upload_receipts(link_id,discord_user_id,file_name,size,kind,consent,created) SELECT ?1,?2,?3,?4,?5,?6,?7 FROM upload_links WHERE id=?1 AND expires>?7",params![link.id,link.discord,name,size,kind,consent,db::now()]).map_err(sql)? != 1 {
        return Err(expired());
    }
    Ok(())
}
#[derive(Deserialize)]
#[serde(deny_unknown_fields)]
struct Create {
    discord_user_id: String,
    username: String,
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
    let expires = now + 7 * 86400;
    let mut c = st.conn()?;
    let tx = c
        .transaction_with_behavior(rusqlite::TransactionBehavior::Immediate)
        .map_err(sql)?;
    let count: i64 = tx
        .query_row(
            "SELECT COUNT(*) FROM upload_links WHERE discord_user_id=?1 AND created>?2",
            params![input.discord_user_id, now - 86400],
            |r| r.get(0),
        )
        .map_err(sql)?;
    if count >= 3 {
        return Err(Error(
            StatusCode::TOO_MANY_REQUESTS,
            "You can create at most 3 upload links in 24 hours.".into(),
        ));
    }
    tx.execute("INSERT INTO upload_links(token_hash,discord_user_id,username,created,expires) VALUES(?1,?2,?3,?4,?5)",params![hash.as_slice(),input.discord_user_id,username,now,expires]).map_err(sql)?;
    tx.commit().map_err(sql)?;
    Ok((
        StatusCode::CREATED,
        [(header::CACHE_CONTROL, "no-store")],
        Json(json!({"url":format!("{}/u/{token}",crate::base_url()),"expires_at":expires})),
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
    let mut stmt = c.prepare("SELECT id,discord_user_id,file_name,size,kind,consent,created FROM upload_receipts WHERE id>?1 ORDER BY id LIMIT ?2").map_err(sql)?;
    let receipts = stmt.query_map(params![after,limit as i64],|r|Ok(json!({"id":r.get::<_,i64>(0)?,"discord_user_id":r.get::<_,String>(1)?,"file_name":r.get::<_,String>(2)?,"size":r.get::<_,i64>(3)?,"kind":r.get::<_,String>(4)?,"consent":r.get::<_,String>(5)?,"created":r.get::<_,i64>(6)?}))).map_err(sql)?.collect::<Result<Vec<_>,_>>().map_err(sql)?;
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
    let action = format!("/u/{}", esc(token));
    let consent = r#"<label><input type="radio" name="consent" value="private" checked> Send privately (only the Dutchman CAD team sees it)</label><label><input type="radio" name="consent" value="cc0"> Public (CC0)</label><label>Note <input name="note" maxlength="200"></label>"#;
    let mut body = format!(
        r#"<h1>Your own files</h1><p>{RULE} Each file may be up to 300 MB. You can send several designs: up to 50 uploads and 5 GB per link, including unpacked bundle files. The link lasts 7 days.</p><form method="post" enctype="multipart/form-data" action="{action}/files"><label>CAD file <input type="file" name="native" required></label><label>STEP export (optional) <input type="file" name="step" accept=".step,.stp"></label>{consent}<button>Send files</button></form><h2>A bundle</h2><p>One .zip, up to 1.5 GB. Put each design in its own folder. Bundles are unpacked and checked in the background.</p><form method="post" enctype="multipart/form-data" action="{action}/bundle"><label>Bundle <input type="file" name="bundle" accept=".zip" required></label>{consent}<button>Send bundle</button></form><h2>Received</h2><table><tr><th>Name</th><th>Size (bytes)</th><th>Consent</th></tr>"#
    );
    let c = st.conn()?;
    let mut q = c
        .prepare(
            "SELECT file_name,size,consent FROM upload_receipts WHERE link_id=?1 ORDER BY id DESC",
        )
        .map_err(sql)?;
    let rows = q
        .query_map([link.id], |r| {
            Ok((
                r.get::<_, String>(0)?,
                r.get::<_, i64>(1)?,
                r.get::<_, String>(2)?,
            ))
        })
        .map_err(sql)?;
    for row in rows {
        let (name, size, consent) = row.map_err(sql)?;
        body.push_str(&format!(
            "<tr><td>{}</td><td>{size}</td><td>{}</td></tr>",
            esc(&name),
            esc(&consent)
        ));
    }
    body.push_str("</table>");
    Ok(Html(page("Your own files", "", &body)).into_response())
}
async fn show(State(st): St, Path(token): Path<String>) -> R {
    let link = lookup(&*st.conn()?, &token)?;
    render(&st, &token, &link)
}
async fn files(State(st): St, Path(token): Path<String>, mp: Upload) -> R {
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
    save_input(&st, input, None, Some(&budget.link)).await?;
    budget.accepted = true;
    render(&st, &token, &budget.link)
}
async fn bundle(State(st): St, Path(token): Path<String>, mp: Upload) -> R {
    let mut budget = Budget::begin(&st, &token)?;
    let id = bundles::receive_link(
        &st,
        mp.map_err(|_| bad("Send one .zip, up to 1.5 GB."))?,
        &mut budget,
    )
    .await?;
    budget.accepted = true;
    bundles::start(st.clone(), id);
    render(&st, &token, &budget.link)
}
