//! Disk-backed, private bundle intake. Extracted bytes are accounted once; pair files use hard links.
use super::*;
use std::{
    collections::BTreeMap,
    io::{Read, Write},
    path::Path as FsPath,
};

pub(crate) const MAX_BUNDLE_BYTES: usize = super::MAX_PAIR_BYTES;
pub(super) const MAX_UNPACKED: u64 = 4 * 1024 * 1024 * 1024;
const MAX_ENTRIES: usize = 5000;
const LEASE_SECONDS: i64 = 10 * 60;
#[cfg(not(test))]
const HEARTBEAT_INTERVAL: std::time::Duration = std::time::Duration::from_secs(30);
#[cfg(test)]
const HEARTBEAT_INTERVAL: std::time::Duration = std::time::Duration::from_millis(20);
const LIMIT: &str = "Your stored files would exceed the 5 GB limit (zip plus unpacked files).";

pub(super) fn routes() -> Router<Arc<AppState>> {
    Router::new()
        .route("/v/{token}/files/bundle", post(portal_post))
        .route("/api/bot/pairs/bundle", post(bot_post))
        .route_layer(axum::middleware::from_fn(pace_upload))
        .layer(DefaultBodyLimit::max(MAX_BUNDLE_BYTES))
        .route("/v/{token}/bundles/{id}/{file}", get(portal_file))
        .route("/admin/{token}/bundles/{id}/{file}", get(admin_file))
}
// Multer drains every immediately-ready body frame into its internal buffer. Yield between
// frames so even a fast sender cannot make it accumulate the whole ZIP before Field::chunk.
pub(crate) async fn pace_upload(
    mut req: axum::extract::Request,
    next: axum::middleware::Next,
) -> Response {
    use futures_util::StreamExt;
    let body = std::mem::replace(req.body_mut(), axum::body::Body::empty());
    let stream = body.into_data_stream().then(|chunk| async move {
        // Multer polls the stream twice in one poll_next_field when the initial
        // boundary is not buffered yet. One yield lets that second poll consume
        // a complete body and EOF, which it incorrectly reports as incomplete.
        // Keep both polls pending; the next poll sees the buffered boundary.
        tokio::task::yield_now().await;
        tokio::task::yield_now().await;
        chunk
    });
    *req.body_mut() = axum::body::Body::from_stream(stream);
    next.run(req).await
}
fn root(st: &AppState, id: i64) -> PathBuf {
    st.data_dir.join("bundles").join(id.to_string())
}

// This reader deliberately never uses Field::bytes/text or web::read_multipart.
pub(crate) async fn receive(
    st: &AppState,
    mp: Multipart,
    volunteer: Option<i64>,
    cap: usize,
) -> Result<i64, Error> {
    receive_budget(st, mp, volunteer, cap, None).await
}
pub(super) async fn receive_link(
    st: &AppState,
    mp: Multipart,
    budget: &mut links::Budget<'_>,
) -> Result<i64, Error> {
    receive_budget(st, mp, None, MAX_BUNDLE_BYTES, Some(budget)).await
}
async fn receive_budget(
    st: &AppState,
    mut mp: Multipart,
    volunteer: Option<i64>,
    cap: usize,
    mut budget: Option<&mut links::Budget<'_>>,
) -> Result<i64, Error> {
    if let Some(vid) = volunteer {
        if db::bytes_for(&*st.conn()?, vid)? >= MAX_BYTES_PER_VOLUNTEER {
            return Err(bad(LIMIT));
        }
    }
    let base = st.data_dir.join("bundles");
    tokio::fs::create_dir_all(&base).await?;
    let temp = Temporary(base.join(format!(".incoming-{:032x}", rand::random::<u128>())));
    tokio::fs::create_dir(&temp.0).await?;
    let mut owner = volunteer;
    let mut upload = None;
    let mut fields = BTreeMap::new();
    while let Some(mut field) = mp
        .next_field()
        .await
        .map_err(|e| Error(e.status(), "Could not read the bundle.".into()))?
    {
        let key = field.name().unwrap_or("").to_string();
        if let Some(name) = field.file_name() {
            if crate::upload_policy::blocked(name, &[], &[]) {
                return Err(bad(&crate::upload_policy::message(&clean_name(name))));
            }
            if key != "bundle" || upload.is_some() || extension(name) != "zip" {
                return Err(bad("Send one .zip in the bundle field."));
            }
            let name = clean_name(name);
            let mut out = tokio::fs::OpenOptions::new()
                .create_new(true)
                .write(true)
                .mode(0o600)
                .open(temp.0.join("bundle.zip"))
                .await?;
            let mut size = 0usize;
            let mut hash = Sha256::new();
            let mut head = Vec::new();
            while let Some(chunk) = field
                .chunk()
                .await
                .map_err(|e| Error(e.status(), "Could not read the bundle.".into()))?
            {
                size = size.saturating_add(chunk.len());
                if size > cap {
                    return Err(Error(
                        StatusCode::PAYLOAD_TOO_LARGE,
                        "Use one .zip, up to 500 MB.".into(),
                    ));
                }
                if let Some(vid) = owner {
                    if db::bytes_for(&*st.conn()?, vid)? + size as i64 > MAX_BYTES_PER_VOLUNTEER {
                        return Err(bad(LIMIT));
                    }
                }
                if let Some(budget) = budget.as_deref_mut() {
                    budget.charge(chunk.len() as i64)?;
                }
                head.extend_from_slice(&chunk[..chunk.len().min(4 - head.len())]);
                if crate::upload_policy::blocked(&name, &head, &[]) {
                    return Err(bad(&crate::upload_policy::message(&name)));
                }
                if head.len() == 4 && !zip_signature(&head) {
                    return Err(bad("The bundle is not a ZIP file (PK signature missing)."));
                }
                hash.update(&chunk);
                out.write_all(&chunk).await?;
            }
            out.flush().await?;
            if !zip_signature(&head) {
                return Err(bad("The bundle is not a ZIP file (PK signature missing)."));
            }
            upload = Some((name, size as i64, format!("{:x}", hash.finalize())));
        } else {
            if !(key == "note"
                || (key == "consent" && (budget.is_some() || volunteer.is_some()))
                || (key == "discord_user_id" && budget.is_none()))
                || fields.contains_key(&key)
                || (volunteer.is_some() && key == "discord_user_id")
            {
                return Err(bad("Unexpected bundle field."));
            }
            let mut bytes = Vec::new();
            while let Some(chunk) = field
                .chunk()
                .await
                .map_err(|_| bad("Could not read the note."))?
            {
                if bytes.len() + chunk.len() > 2048 {
                    return Err(bad("The text field is too long."));
                }
                bytes.extend_from_slice(&chunk);
            }
            let text = String::from_utf8(bytes).map_err(|_| bad("Use plain text."))?;
            if key == "discord_user_id" {
                discord_id(Some(&text))?;
                let vid = st
                    .conn()?
                    .query_row(
                        "SELECT id FROM volunteers WHERE discord_user_id=?1",
                        [&text],
                        |r| r.get(0),
                    )
                    .map_err(|_| bad("Match this Discord user to a portal volunteer first."))?;
                if db::bytes_for(&*st.conn()?, vid)? >= MAX_BYTES_PER_VOLUNTEER {
                    return Err(bad(LIMIT));
                }
                owner = Some(vid);
            }
            fields.insert(key, text);
        }
    }
    let vid = if budget.is_some() {
        None
    } else {
        Some(match owner {
            Some(id) => id,
            None => {
                let discord = fields.get("discord_user_id").map(String::as_str);
                discord_id(discord)?;
                st.conn()?
                    .query_row(
                        "SELECT id FROM volunteers WHERE discord_user_id=?1",
                        [discord],
                        |r| r.get(0),
                    )
                    .map_err(|_| bad("Match this Discord user to a portal volunteer first."))?
            }
        })
    };
    let note = line(fields.get("note").map(String::as_str).unwrap_or(""));
    if note.chars().count() > 200 {
        return Err(bad("The note must be at most 200 characters."));
    }
    let (name, size, hash) = upload.ok_or_else(|| bad("Send one .zip in the bundle field."))?;
    let consent = fields
        .get("consent")
        .map(String::as_str)
        .unwrap_or("private");
    let consent = if budget
        .as_ref()
        .is_some_and(|b| b.link.report_expires.is_some())
    {
        "private"
    } else {
        consent
    };
    if !matches!(consent, "private" | "cc0") {
        return Err(bad("Choose private or CC0 consent."));
    }
    let link = budget.as_ref().map(|b| &b.link);
    save_received(
        st, temp, vid, &name, size, &hash, &note, consent, link, None,
    )
}
#[allow(clippy::too_many_arguments)]
pub(super) fn save_received(
    st: &AppState,
    temp: Temporary,
    vid: Option<i64>,
    name: &str,
    size: i64,
    hash: &str,
    note: &str,
    consent: &str,
    link: Option<&links::Link>,
    fetch_id: Option<i64>,
) -> Result<i64, Error> {
    let mut c = st.conn()?;
    let tx = c
        .transaction_with_behavior(rusqlite::TransactionBehavior::Immediate)
        .map_err(sql)?;
    if let Some(vid) = vid {
        if db::bytes_for(&tx, vid)? + size > MAX_BYTES_PER_VOLUNTEER {
            return Err(bad(LIMIT));
        }
    }
    tx.execute("INSERT INTO bundles(volunteer_id,original_name,size,sha256,created,status,note,link_id,discord_user_id,consent) VALUES(?1,?2,?3,?4,?5,'unpacking',?6,?7,?8,?9)", params![vid,name,size,hash,db::now(),note,link.map(|l|l.id),link.map(|l|&l.discord),consent]).map_err(sql)?;
    let id = tx.last_insert_rowid();
    if fetch_id.is_none() {
        if let Some(link) = link {
            links::receipt(&tx, link, name, size, "bundle", consent)?;
        }
    }
    let mut dest = Temporary(root(st, id));
    if let Some(parent) = dest.0.parent() {
        std::fs::create_dir_all(parent)?;
    }
    std::fs::create_dir(&dest.0)?;
    std::fs::rename(temp.0.join("bundle.zip"), dest.0.join("bundle.zip"))?;
    if let Some(fetch_id) = fetch_id {
        super::fetches::complete(&tx, fetch_id, None, Some(id))?;
    }
    tx.commit().map_err(sql)?;
    dest.0.clear();
    Ok(id)
}
pub(crate) fn zip_signature(head: &[u8]) -> bool {
    matches!(head, b"PK\x03\x04" | b"PK\x05\x06" | b"PK\x07\x08")
}
async fn portal_post(
    State(st): St,
    Path(token): Path<String>,
    headers: HeaderMap,
    mp: Upload,
) -> R {
    let v = st.volunteer(&token)?;
    let id = receive(
        &st,
        mp.map_err(|_| bad("Send one .zip, up to 500 MB."))?,
        Some(v.id),
        MAX_BUNDLE_BYTES,
    )
    .await?;
    let response = send_page::bundle_success(&*st.conn()?, id)?;
    start(st, id);
    if send_page::wants_json(&headers) {
        return Ok(response);
    }
    Ok(Redirect::to("/me/files").into_response())
}
async fn bot_post(State(st): St, mp: Upload) -> R {
    let id = receive(
        &st,
        mp.map_err(|_| bad("Send one .zip, up to 500 MB."))?,
        None,
        MAX_BUNDLE_BYTES,
    )
    .await?;
    start(st, id);
    Ok((
        StatusCode::ACCEPTED,
        [(header::CACHE_CONTROL, "no-store")],
        Json(json!({"bundle_id":id,"status":"unpacking"})),
    )
        .into_response())
}
pub(super) fn start(st: Arc<AppState>, id: i64) {
    tokio::spawn(async move {
        let Ok(_permit) = st.checks.acquire().await else {
            return;
        };
        let work = st.clone();
        match tokio::task::spawn_blocking(move || process(&work, id)).await {
            Ok(Ok(())) => {}
            Ok(Err(e)) => eprintln!("bundle {id}: {}", e.1),
            Err(e) => eprintln!("bundle {id} worker stopped: {e}"),
        }
    });
}

/// Both copies scan on startup and every five minutes. Claiming happens only after the
/// semaphore is acquired, so queued jobs cannot hold leases while waiting for a worker.
pub(super) fn resume(st: Arc<AppState>) {
    tokio::spawn(async move {
        let mut tick = tokio::time::interval(std::time::Duration::from_secs(5 * 60));
        tick.set_missed_tick_behavior(tokio::time::MissedTickBehavior::Skip);
        loop {
            tick.tick().await;
            if let Err(e) = recover(st.clone()) {
                eprintln!("bundle recovery: {}", e.1);
            }
        }
    });
}
pub(super) fn recover(st: Arc<AppState>) -> Result<(), Error> {
    let ids = {
        let c = st.conn()?;
        let mut q = c.prepare("SELECT id FROM bundles WHERE status='unpacking' AND (claimed_at IS NULL OR claimed_at < ?1) ORDER BY id").map_err(sql)?;
        let rows = q
            .query_map([db::now() - LEASE_SECONDS], |r| r.get::<_, i64>(0))
            .map_err(sql)?;
        rows.collect::<Result<Vec<_>, _>>().map_err(sql)?
    };
    for id in ids {
        start(st.clone(), id);
    }
    Ok(())
}

pub(crate) struct Entry {
    pub(crate) original: String,
    pub(crate) blocked: bool,
    pub(crate) reason: Option<String>,
    pub(crate) file: File,
}
fn zip_error(_: zip::result::ZipError) -> Error {
    bad("The ZIP is damaged, encrypted, or uses unsupported compression. The original zip is kept.")
}

/// Copy with an actual-byte limit, even if the archive lies about an entry's size.
pub(super) fn copy_entry(
    input: &mut impl Read,
    out: &mut impl Write,
    declared: u64,
    remaining: u64,
) -> Result<(u64, String, Vec<u8>), Error> {
    let mut size = 0u64;
    let mut hash = Sha256::new();
    let mut head = Vec::new();
    let mut buf = [0u8; 65536];
    loop {
        let n = input.read(&mut buf).map_err(|_| {
            bad("A ZIP entry is damaged or could not be decompressed; the original zip is kept.")
        })?;
        if n == 0 {
            break;
        }
        size += n as u64;
        if size > declared || size > remaining || size > MAX_UNPACKED {
            return Err(bad("Unpacked ZIP size limit exceeded (4 GB total and per file, within your 5 GB storage)."));
        }
        head.extend_from_slice(&buf[..n.min(65536 - head.len())]);
        hash.update(&buf[..n]);
        out.write_all(&buf[..n])?;
    }
    if size != declared {
        return Err(bad("ZIP entry size does not match its declaration."));
    }
    Ok((size, format!("{:x}", hash.finalize()), head))
}
// Bound central-directory allocation before handing the archive to zip, including ZIP64.
fn check_directory(path: &FsPath) -> Result<(), Error> {
    use std::io::{Seek, SeekFrom};
    let mut f = std::fs::File::open(path)?;
    let len = f.metadata()?.len();
    let tail_len = len.min(65557) as usize;
    f.seek(SeekFrom::End(-(tail_len as i64)))?;
    let mut tail = vec![0; tail_len];
    f.read_exact(&mut tail)?;
    let offset = (0..tail.len().saturating_sub(21))
        .rev()
        .find(|i| {
            tail.get(*i..*i + 4) == Some(b"PK\x05\x06")
                && *i + 22 + u16::from_le_bytes([tail[*i + 20], tail[*i + 21]]) as usize
                    == tail.len()
        })
        .ok_or_else(|| bad("ZIP end directory is missing."))?;
    let end = tail
        .get(offset..offset + 22)
        .ok_or_else(|| bad("ZIP end directory is truncated."))?;
    let mut count = u16::from_le_bytes([end[10], end[11]]) as u64;
    let mut metadata = u32::from_le_bytes(end[12..16].try_into().unwrap()) as u64;
    if count == 65535 || metadata == u32::MAX as u64 {
        let locator_pos = (len - tail_len as u64 + offset as u64)
            .checked_sub(20)
            .ok_or_else(|| bad("Invalid ZIP64 directory."))?;
        f.seek(SeekFrom::Start(locator_pos))?;
        let mut locator = [0; 20];
        f.read_exact(&mut locator)?;
        if &locator[..4] != b"PK\x06\x07" {
            return Err(bad("Invalid ZIP64 locator."));
        }
        let pos = u64::from_le_bytes(locator[8..16].try_into().unwrap());
        f.seek(SeekFrom::Start(pos))?;
        let mut end64 = [0; 56];
        f.read_exact(&mut end64)?;
        if &end64[..4] != b"PK\x06\x06" {
            return Err(bad("Invalid ZIP64 directory."));
        }
        count = u64::from_le_bytes(end64[32..40].try_into().unwrap());
        metadata = u64::from_le_bytes(end64[40..48].try_into().unwrap());
    }
    if count > MAX_ENTRIES as u64 {
        return Err(bad("A bundle may contain at most 5000 entries."));
    }
    if metadata > 32 * 1024 * 1024 {
        return Err(bad("ZIP directory metadata exceeds 32 MB."));
    }
    Ok(())
}
struct MetadataReader {
    file: std::fs::File,
    remaining: Arc<std::sync::atomic::AtomicU64>,
}
impl Read for MetadataReader {
    fn read(&mut self, buf: &mut [u8]) -> std::io::Result<usize> {
        use std::sync::atomic::Ordering;
        let remaining = self.remaining.load(Ordering::Relaxed);
        if remaining == 0 {
            return Err(std::io::Error::other(
                "ZIP directory metadata exceeds limit",
            ));
        }
        let cap = buf.len().min(remaining.min(usize::MAX as u64) as usize);
        let n = self.file.read(&mut buf[..cap])?;
        // zip may fall back to an earlier end record after a malformed directory.
        // Guard those records too, before zip allocates its entry vector or ZIP64 extension.
        if remaining != u64::MAX
            && ((n >= 22
                && &buf[..4] == b"PK\x05\x06"
                && u16::from_le_bytes([buf[10], buf[11]]) as usize > MAX_ENTRIES
                && u16::from_le_bytes([buf[10], buf[11]]) != u16::MAX)
                || (n >= 56
                    && &buf[..4] == b"PK\x06\x06"
                    && (u64::from_le_bytes(buf[32..40].try_into().unwrap()) > MAX_ENTRIES as u64
                        || u64::from_le_bytes(buf[4..12].try_into().unwrap()) > 32 * 1024 * 1024)))
        {
            return Err(std::io::Error::other("ZIP directory limits exceeded"));
        }
        if remaining != u64::MAX {
            self.remaining.fetch_sub(n as u64, Ordering::Relaxed);
        }
        Ok(n)
    }
}
impl std::io::Seek for MetadataReader {
    fn seek(&mut self, pos: std::io::SeekFrom) -> std::io::Result<u64> {
        self.file.seek(pos)
    }
}
pub(super) fn unpack(path: &FsPath, dest: &FsPath, budget: u64) -> Result<Vec<Entry>, Error> {
    unpack_mode(path, dest, budget, false)
}
pub(crate) fn unpack_receipts(
    path: &FsPath,
    dest: &FsPath,
    budget: u64,
) -> Result<Vec<Entry>, Error> {
    unpack_mode(path, dest, budget, true)
}
fn unpack_mode(
    path: &FsPath,
    dest: &FsPath,
    budget: u64,
    receipts: bool,
) -> Result<Vec<Entry>, Error> {
    check_directory(path)?;
    let remaining = Arc::new(std::sync::atomic::AtomicU64::new(32 * 1024 * 1024));
    let reader = MetadataReader {
        file: std::fs::File::open(path)?,
        remaining: remaining.clone(),
    };
    let mut archive = zip::ZipArchive::new(reader).map_err(zip_error)?;
    remaining.store(u64::MAX, std::sync::atomic::Ordering::Relaxed);
    if archive.len() > MAX_ENTRIES {
        return Err(bad("A bundle may contain at most 5000 entries."));
    }
    // Validate glTF companions first, regardless of ZIP order. A renamed program must not
    // authorize extraction of a .bin buffer (or consume the budget for allowed members).
    let mut companions = Vec::new();
    for i in 0..archive.len() {
        let mut item = archive.by_index(i).map_err(zip_error)?;
        if extension(item.name()) != "gltf" || item.is_dir() {
            continue;
        }
        let Some(enclosed) = item.enclosed_name() else {
            continue;
        };
        if enclosed.components().any(|c| c.as_os_str() == "__MACOSX") {
            continue;
        }
        let name = enclosed.to_string_lossy().to_string();
        let mut head = Vec::new();
        Read::by_ref(&mut item)
            .take(1024)
            .read_to_end(&mut head)
            .map_err(|_| bad("Could not read the ZIP entry header."))?;
        if !crate::upload_policy::blocked(&name, &head, &[]) {
            companions.push(name);
        }
    }
    let companion_names: Vec<&str> = companions.iter().map(String::as_str).collect();
    std::fs::create_dir(dest)?;
    let mut entries = Vec::new();
    let mut total = 0;
    for i in 0..archive.len() {
        let mut item = archive.by_index(i).map_err(zip_error)?;
        let unsafe_path = item.enclosed_name().is_none()
            || item.name().contains(['\\', ':'])
            || item.unix_mode().is_some_and(|m| m & 0o170000 == 0o120000);
        if unsafe_path {
            if !receipts {
                return Err(bad(
                    "Unsafe ZIP path or symlink rejected; the original zip is kept.",
                ));
            }
            entries.push(Entry {
                original: item.name().to_string(),
                blocked: true,
                reason: Some("Unsafe ZIP path or symlink rejected.".into()),
                file: File {
                    name: String::new(),
                    path: PathBuf::new(),
                    ext: String::new(),
                    hash: String::new(),
                    size: 0,
                    step_schema: None,
                    head: vec![],
                },
            });
            continue;
        }
        let Some(enclosed) = item.enclosed_name() else {
            continue;
        };
        let metadata = enclosed.components().any(|c| c.as_os_str() == "__MACOSX")
            || enclosed
                .file_name()
                .is_some_and(|n| n == ".DS_Store" || n == "Thumbs.db");
        if item.is_dir() || (!receipts && metadata) {
            continue;
        }
        let original = enclosed.to_string_lossy().to_string();
        let name = enclosed
            .file_name()
            .unwrap_or_default()
            .to_string_lossy()
            .to_string();
        let ext = extension(&name);
        let path = dest.join(entries.len().to_string());
        let mut prefix = Vec::new();
        Read::by_ref(&mut item)
            .take(1024)
            .read_to_end(&mut prefix)
            .map_err(|_| bad("Could not read the ZIP entry header."))?;
        let blocked = crate::upload_policy::blocked(&original, &prefix, &companion_names);
        let (size, hash, head) = if blocked {
            (0, String::new(), prefix)
        } else {
            if item.size() > MAX_UNPACKED || item.size() > budget - total {
                return Err(bad(
                    "Unpacked ZIP exceeds 4 GB or your remaining 5 GB storage limit.",
                ));
            }
            use std::os::unix::fs::OpenOptionsExt;
            let mut out = std::fs::OpenOptions::new()
                .create_new(true)
                .write(true)
                .mode(0o600)
                .open(&path)?;
            let declared = item.size();
            let mut input = std::io::Cursor::new(prefix).chain(&mut item);
            let copied = copy_entry(&mut input, &mut out, declared, budget - total)?;
            total += copied.0;
            copied
        };
        entries.push(Entry {
            original,
            blocked,
            reason: None,
            file: File {
                name,
                path,
                ext,
                hash,
                size: size as i64,
                step_schema: step_schema(&head),
                head: head[..head.len().min(1024)].to_vec(),
            },
        });
    }
    let allowed_names: Vec<String> = entries
        .iter()
        .filter(|e| !e.blocked)
        .map(|e| e.original.clone())
        .collect();
    let allowed_names: Vec<&str> = allowed_names.iter().map(String::as_str).collect();
    for entry in &mut entries {
        if !entry.blocked
            && crate::upload_policy::blocked(&entry.original, &entry.file.head, &allowed_names)
        {
            std::fs::remove_file(&entry.file.path)?;
            entry.blocked = true;
            entry.file.size = 0;
        }
    }
    Ok(entries)
}
// A lease alone cannot exclude a live but stalled worker after expiry. Keep an OS lock
// until all filesystem work and status updates finish; process exit releases it automatically.
pub(super) fn process(st: &AppState, id: i64) -> Result<(), Error> {
    use std::os::fd::AsRawFd;
    let lock = std::fs::OpenOptions::new()
        .create(true)
        .truncate(false)
        .write(true)
        .open(root(st, id).join(".unpack.lock"))?;
    // SAFETY: lock owns a valid descriptor throughout the operation and until this worker exits.
    if unsafe { libc::flock(lock.as_raw_fd(), libc::LOCK_EX | libc::LOCK_NB) } != 0 {
        let error = std::io::Error::last_os_error();
        return if error.kind() == std::io::ErrorKind::WouldBlock {
            Ok(())
        } else {
            Err(error.into())
        };
    }
    if st.conn()?.execute("UPDATE bundles SET claimed_at=?1 WHERE id=?2 AND status='unpacking' AND (claimed_at IS NULL OR claimed_at < ?3)", params![db::now(),id,db::now()-LEASE_SECONDS]).map_err(sql)? == 0 {
        return Ok(());
    }
    // A scoped heartbeat also runs during a single large entry, slow filesystem operation,
    // or CAD inspection. Disconnecting the channel stops and joins it before releasing lock.
    let result = std::thread::scope(|scope| {
        let (stop, stopped) = std::sync::mpsc::channel::<()>();
        scope.spawn(move || {
            while let Err(std::sync::mpsc::RecvTimeoutError::Timeout) =
                stopped.recv_timeout(HEARTBEAT_INTERVAL)
            {
                if let Err(e) = renew(st, id) {
                    eprintln!("bundle {id} heartbeat: {}", e.1);
                }
            }
        });
        let result =
            std::panic::catch_unwind(std::panic::AssertUnwindSafe(|| process_claimed(st, id)))
                .unwrap_or_else(|_| {
                    Err(bad(
                        "Bundle processing stopped unexpectedly; the original zip is kept.",
                    ))
                });
        if let Err(e) = &result {
            // Do this while holding the file lock: a late task failure must never overwrite
            // a successor's status or release its storage reservation.
            let mut c = st.conn()?;
            let tx = c
                .transaction_with_behavior(rusqlite::TransactionBehavior::Immediate)
                .map_err(sql)?;
            tx.execute("UPDATE upload_links SET bytes_used=bytes_used-(SELECT extracted_size FROM bundles WHERE id=?1) WHERE id=(SELECT link_id FROM bundles WHERE id=?1 AND COALESCE(json_type(summary,'$.files'),'')!='array')",[id]).map_err(sql)?;
            tx.execute("UPDATE bundles SET status='failed',claimed_at=NULL,extracted_size=CASE WHEN json_type(summary,'$.files')='array' THEN extracted_size ELSE 0 END,summary=json_set(summary,'$.error',?1) WHERE id=?2",params![e.1,id]).map_err(sql)?;
            tx.commit().map_err(sql)?;
        }
        drop(stop);
        result
    });
    drop(lock);
    result
}
fn renew(st: &AppState, id: i64) -> Result<(), Error> {
    st.conn()?
        .execute(
            "UPDATE bundles SET claimed_at=?1 WHERE id=?2 AND status='unpacking'",
            params![db::now(), id],
        )
        .map_err(sql)?;
    Ok(())
}
fn remove_directory(path: &FsPath) -> std::io::Result<()> {
    // A preview job may be adding its staging folder while we delete; try again briefly.
    let mut tries = 0;
    loop {
        match std::fs::remove_dir_all(path) {
            Err(e) if e.kind() == std::io::ErrorKind::NotFound => return Ok(()),
            Err(e) if e.kind() == std::io::ErrorKind::DirectoryNotEmpty && tries < 5 => {
                tries += 1;
                std::thread::sleep(std::time::Duration::from_millis(20));
            }
            result => return result,
        }
    }
}
fn process_claimed(st: &AppState, id: i64) -> Result<(), Error> {
    // Reserve the available extraction budget so concurrent uploads cannot consume it.
    let mut c = st.conn()?;
    let tx = c
        .transaction_with_behavior(rusqlite::TransactionBehavior::Immediate)
        .map_err(sql)?;
    let (vid, link, previous): (Option<i64>, Option<i64>, i64) = tx
        .query_row(
            "SELECT volunteer_id,link_id,extracted_size FROM bundles WHERE id=?1",
            [id],
            |r| Ok((r.get(0)?, r.get(1)?, r.get(2)?)),
        )
        .map_err(sql)?;
    // Remove files before deleting their rows, so another crash leaves enough information
    // to repeat cleanup. Markers also cover a crash before a pair transaction committed.
    let mut ids = {
        let mut q = tx
            .prepare("SELECT id FROM pairs WHERE bundle_id=?1")
            .map_err(sql)?;
        let rows = q.query_map([id], |r| r.get::<_, i64>(0)).map_err(sql)?;
        rows.collect::<Result<Vec<_>, _>>().map_err(sql)?
    };
    let markers = root(st, id).join("pair-ids");
    if markers.exists() {
        for marker in std::fs::read_dir(&markers)? {
            if let Ok(pair) = marker?.file_name().to_string_lossy().parse::<i64>() {
                let other: bool = tx.query_row("SELECT EXISTS(SELECT 1 FROM pairs WHERE id=?1 AND (bundle_id IS NULL OR bundle_id!=?2))",params![pair,id],|r|r.get(0)).map_err(sql)?;
                if !other {
                    ids.push(pair);
                }
            }
        }
    }
    for pair in ids {
        remove_directory(&st.data_dir.join("pairs").join(pair.to_string()))?;
    }
    // Recovery recreates bundle pairs. Remove their source-backed note links first;
    // supplements outside this bundle retain their files and become pending again.
    tx.execute(
        "UPDATE pairs SET updated=MAX(updated+1,?2) WHERE id IN
         (SELECT pair_id FROM pair_notes WHERE source_pair_id IN
          (SELECT id FROM pairs WHERE bundle_id=?1))",
        params![id, db::now()],
    )
    .map_err(sql)?;
    tx.execute(
        "DELETE FROM pair_notes WHERE source_pair_id IN (SELECT id FROM pairs WHERE bundle_id=?1)
         OR (source_pair_id IS NOT NULL AND pair_id IN (SELECT id FROM pairs WHERE bundle_id=?1))",
        [id],
    )
    .map_err(sql)?;
    tx.execute(
        "UPDATE pairs SET note_of=NULL,updated=MAX(updated+1,?2)
         WHERE note_of IN (SELECT id FROM pairs WHERE bundle_id=?1)",
        params![id, db::now()],
    )
    .map_err(sql)?;
    tx.execute(
        "DELETE FROM pair_files WHERE pair_id IN (SELECT id FROM pairs WHERE bundle_id=?1)",
        [id],
    )
    .map_err(sql)?;
    // The uploader's answer belongs to the pair; a reused id must not inherit it.
    tx.execute(
        "DELETE FROM pair_uploader_results WHERE pair_id IN (SELECT id FROM pairs WHERE bundle_id=?1)",
        [id],
    )
    .map_err(sql)?;
    tx.execute("DELETE FROM pairs WHERE bundle_id=?1", [id])
        .map_err(sql)?;
    remove_directory(&markers)?;
    remove_directory(&root(st, id).join("files"))?;
    tx.execute(
        "UPDATE bundles SET extracted_size=0,summary='{}' WHERE id=?1",
        [id],
    )
    .map_err(sql)?;
    let used = if let Some(link) = link {
        tx.execute(
            "UPDATE upload_links SET bytes_used=bytes_used-?1 WHERE id=?2",
            params![previous, link],
        )
        .map_err(sql)?;
        tx.query_row(
            "SELECT COALESCE(SUM(bytes_used),0) FROM discord_storage WHERE discord_user_id=(SELECT discord_user_id FROM upload_links WHERE id=?1)",
            [link],
            |r| r.get(0),
        )
        .map_err(sql)?
    } else {
        db::bytes_for(&tx, vid.ok_or_else(missing)?)?
    };
    let budget = (MAX_BYTES_PER_VOLUNTEER - used).clamp(0, MAX_UNPACKED as i64);
    if let Some(link) = link {
        tx.execute(
            "UPDATE upload_links SET bytes_used=bytes_used+?1 WHERE id=?2",
            params![budget, link],
        )
        .map_err(sql)?;
    }
    tx.execute(
        "UPDATE bundles SET extracted_size=?1 WHERE id=?2",
        params![budget, id],
    )
    .map_err(sql)?;
    tx.commit().map_err(sql)?;
    drop(c);
    let dir = root(st, id);
    let mut staging = Temporary(dir.join("files"));
    let entries = match unpack(&dir.join("bundle.zip"), &staging.0, budget as u64) {
        Ok(e) => e,
        Err(e) => {
            let mut c = st.conn()?;
            let tx = c
                .transaction_with_behavior(rusqlite::TransactionBehavior::Immediate)
                .map_err(sql)?;
            if let Some(link) = link {
                tx.execute(
                    "UPDATE upload_links SET bytes_used=bytes_used-?1 WHERE id=?2",
                    params![budget, link],
                )
                .map_err(sql)?;
            }
            tx.execute("UPDATE bundles SET extracted_size=0 WHERE id=?1", [id])
                .map_err(sql)?;
            tx.commit().map_err(sql)?;
            return Err(e);
        }
    };
    let size: i64 = entries.iter().map(|e| e.file.size).sum();
    // Inventory is durable before pairing; any subsequent failure still leaves downloads.
    let mut summary = json!({"paired":[],"files":entries.iter().enumerate().map(|(i,e)|json!({"id":i,"name":e.original,"reason":if e.blocked { "blocked: program or script" } else { "kept, not paired: processing pending" }})).collect::<Vec<_>>()});
    let mut c = st.conn()?;
    let tx = c
        .transaction_with_behavior(rusqlite::TransactionBehavior::Immediate)
        .map_err(sql)?;
    if let Some(link) = link {
        tx.execute(
            "UPDATE upload_links SET bytes_used=bytes_used-?1 WHERE id=?2",
            params![budget - size, link],
        )
        .map_err(sql)?;
    }
    tx.execute(
        "UPDATE bundles SET extracted_size=?1,summary=?2 WHERE id=?3",
        params![size, summary.to_string(), id],
    )
    .map_err(sql)?;
    tx.commit().map_err(sql)?;
    drop(c);
    staging.0.clear();
    pair_entries(st, id, vid, &entries, &mut summary)?;
    st.conn()?
        .execute(
            "UPDATE bundles SET status='done',claimed_at=NULL,summary=?1 WHERE id=?2",
            params![summary.to_string(), id],
        )
        .map_err(sql)?;
    Ok(())
}

pub(super) fn stem(entry: &Entry) -> String {
    let name = entry.file.name.to_lowercase();
    let mut base = name
        .rsplit_once('.')
        .map(|(s, _)| s)
        .unwrap_or(&name)
        .to_string();
    while let Some((plain, ext)) = base.rsplit_once('.') {
        if native_ext(ext)
            || drawing_ext(ext)
            || matches!(ext, "step" | "stp" | "dxf" | "pdf" | "zip")
        {
            base = plain.to_string();
        } else {
            break;
        }
    }
    if matches!(entry.file.ext.as_str(), "dxf" | "pdf") {
        static SHEET: std::sync::OnceLock<regex::Regex> = std::sync::OnceLock::new();
        let re = SHEET.get_or_init(|| {
            regex::Regex::new(r"(?i)(?:[-_ ]sheet\s*\d+|[-_]\d+)$").expect("sheet regex")
        });
        base = re.replace(&base, "").to_string();
    }
    base
}
pub(super) fn groups(entries: &[Entry]) -> Vec<Vec<usize>> {
    let mut local = BTreeMap::<(String, String), Vec<usize>>::new();
    for (i, e) in entries.iter().enumerate() {
        if e.blocked {
            continue;
        }
        local
            .entry((
                FsPath::new(&e.original)
                    .parent()
                    .unwrap_or(FsPath::new(""))
                    .to_string_lossy()
                    .to_lowercase(),
                stem(e),
            ))
            .or_default()
            .push(i);
    }
    let mut ready = Vec::new();
    let mut remaining = BTreeMap::<String, Vec<Vec<usize>>>::new();
    for ((_, name), group) in local {
        if classify(entries, &group).is_ok() {
            ready.push(group);
        } else {
            remaining.entry(name).or_default().push(group);
        }
    }
    for (_, locals) in remaining {
        let merged: Vec<usize> = locals.iter().flatten().copied().collect();
        // The same file name in several folders, each alone, is several designs, not one
        // ambiguous set. A name that does pair up as one set (a design and its STEP) stays whole.
        let lone_designs = locals.len() > 1
            && locals.iter().all(|g| {
                matches!(g.as_slice(), [i] if !matches!(
                    entries[*i].file.ext.as_str(),
                    "step" | "stp" | "dxf" | "pdf" | "zip"
                ))
            });
        if lone_designs && classify_final(entries, &merged).is_err() {
            ready.extend(locals);
        } else {
            ready.push(merged);
        }
    }
    ready
}
pub(super) struct Set {
    pub(super) native: usize,
    pub(super) step: Option<usize>,
    pub(super) models: Vec<usize>,
    pub(super) sheets: Vec<usize>,
    pub(super) pdf: Option<usize>,
}
pub(super) fn classify(entries: &[Entry], ids: &[usize]) -> Result<Set, &'static str> {
    let by = |pred: fn(&str) -> bool| {
        ids.iter()
            .copied()
            .filter(|i| pred(&entries[*i].file.ext))
            .collect::<Vec<_>>()
    };
    if ids.len() == 2 {
        let gltf = by(|e| e == "gltf");
        let buffers = by(|e| e == "bin");
        if gltf.len() == 1 && buffers.len() == 1 {
            return Ok(Set {
                native: gltf[0],
                step: None,
                models: buffers,
                sheets: vec![],
                pdf: None,
            });
        }
    }
    let mut drawings = by(drawing_ext);
    let sheets = by(|e| matches!(e, "dxf" | "zip"));
    let pdfs = by(|e| e == "pdf");
    let mut natives =
        by(|e| !drawing_ext(e) && !matches!(e, "step" | "stp" | "dxf" | "pdf" | "zip"));
    if drawings.is_empty() && (!sheets.is_empty() || !pdfs.is_empty()) {
        let fusion: Vec<_> = natives
            .iter()
            .copied()
            .filter(|i| entries[*i].file.ext == "f3z")
            .collect();
        if fusion.len() == 1 {
            drawings = fusion;
            natives.retain(|i| *i != drawings[0]);
        } else if !fusion.is_empty() {
            return Err("ambiguous Fusion drawing archives");
        }
    }
    let steps = by(|e| matches!(e, "step" | "stp"));
    if drawings.len() == 1
        && steps.is_empty()
        && !sheets.is_empty()
        && pdfs.len() <= 1
        && natives.len() <= MAX_MODELS
        && sheets.len() <= MAX_SHEETS
        && (entries[drawings[0]].file.ext == "f3z" || !natives.is_empty())
        && natives.iter().all(|i| model_ext(&entries[*i].file.ext))
        && ids.len() == 1 + natives.len() + sheets.len() + pdfs.len()
    {
        if sheets.iter().any(|i| entries[*i].file.ext == "zip") && sheets.len() > 1 {
            return Err("ambiguous DXF files and sheet zip");
        }
        return Ok(Set {
            native: drawings[0],
            step: None,
            models: natives,
            sheets,
            pdf: pdfs.first().copied(),
        });
    }
    if drawings.is_empty() && natives.len() == 1 && steps.len() == 1 && ids.len() == 2 {
        return Ok(Set {
            native: natives[0],
            step: Some(steps[0]),
            models: vec![],
            sheets: vec![],
            pdf: None,
        });
    }
    Err(if ids.len() == 1 {
        "single file or unknown type"
    } else {
        "ambiguous or incomplete set; name drawing, models and exports alike"
    })
}
// After folder and cross-folder matching, any lone allowed file becomes a design.
// Never used while grouping, so a design and its STEP in different folders can match first.
pub(super) fn classify_final(entries: &[Entry], ids: &[usize]) -> Result<Set, &'static str> {
    classify(entries, ids).or_else(|e| match ids {
        [only] => Ok(Set {
            native: *only,
            step: None,
            models: vec![],
            sheets: vec![],
            pdf: None,
        }),
        _ => Err(e),
    })
}
pub(super) fn verified(st: &AppState, f: &File) -> Result<(String, Option<String>), Error> {
    if !native_ext(&f.ext) && !drawing_ext(&f.ext) {
        return Ok(("unknown format".into(), None));
    }
    if !crate::formats::has_reader(&f.ext) && !drawing_ext(&f.ext) {
        return Ok((
            crate::formats::format(&f.ext)
                .map_or("unknown format", |f| f.program)
                .into(),
            None,
        ));
    }
    if drawing_ext(&f.ext) {
        return drawing_identity(&f.path, &f.ext);
    }
    #[cfg(test)]
    let inspector = st.pair_inspector.unwrap_or(inspect);
    #[cfg(not(test))]
    let inspector = inspect;
    inspector(
        st.tools.cadmpeg_inventor.clone(),
        f.path.clone(),
        f.ext.clone(),
    )
}
fn save_set(
    st: &AppState,
    bundle: i64,
    vid: Option<i64>,
    entries: &[Entry],
    set: &Set,
) -> Result<i64, Error> {
    if std::iter::once(set.native)
        .chain(set.step)
        .chain(set.models.iter().copied())
        .chain(set.sheets.iter().copied())
        .chain(set.pdf)
        .any(|i| entries[i].file.size == 0)
    {
        return Err(bad(
            "An empty file cannot form a pair; all bundle files are kept.",
        ));
    }
    let native = &entries[set.native].file;
    let (program, version) = if drawing_ext(&native.ext) && set.sheets.is_empty() {
        ("unknown format".into(), None)
    } else if !set.sheets.is_empty() {
        verified(st, native)?
    } else {
        verified(st, native).unwrap_or_else(|_| {
            (
                crate::formats::program_for(&native.ext).unwrap_or_else(|| "unknown format".into()),
                None,
            )
        })
    };
    let step = set.step.map(|i| &entries[i].file);
    if let Some(f) = step {
        verified(st, f)?;
    }
    if set.sheets.iter().any(|i| {
        let f = &entries[*i].file;
        if f.ext == "zip" {
            !zip_signature(f.head.get(..4).unwrap_or_default())
        } else {
            !looks_like_dxf(&f.head)
        }
    }) {
        return Err(bad("A sheet is not a DXF export or ZIP."));
    }
    if set
        .pdf
        .is_some_and(|i| !entries[i].file.head.starts_with(b"%PDF-"))
    {
        return Err(bad("The PDF is not a PDF file."));
    }
    let mut names = std::collections::HashSet::new();
    if !set
        .models
        .iter()
        .chain(&set.sheets)
        .all(|i| names.insert(entries[*i].file.name.to_lowercase()))
    {
        return Err(bad("Duplicate model or sheet names."));
    }
    // The privacy scan: every file of this design (its STEP, sheets, models and PDF too), inflate-aware and bounded.
    // A hit is kept, but private and never released; the other designs of the bundle are scanned on their own.
    let scan = crate::privacy_scan::scan_files(
        std::iter::once(set.native)
            .chain(set.step)
            .chain(set.models.iter().copied())
            .chain(set.sheets.iter().copied())
            .chain(set.pdf)
            .map(|i| entries[i].file.path.as_path()),
        crate::privacy_scan::Limits::INTAKE,
    );
    let mut c = st.conn()?;
    let tx = c
        .transaction_with_behavior(rusqlite::TransactionBehavior::Immediate)
        .map_err(sql)?;
    let (link, discord, consent, note, report_id): (Option<i64>, Option<String>, String, String, Option<String>) = tx
        .query_row(
            "SELECT link_id,discord_user_id,consent,note,(SELECT report_id FROM upload_links WHERE id=bundles.link_id) FROM bundles WHERE id=?1",
            [bundle],
            |r| Ok((r.get(0)?, r.get(1)?, r.get(2)?, r.get(3)?, r.get(4)?)),
        )
        .map_err(sql)?;
    if tx
        .query_row(
            "SELECT EXISTS(SELECT 1 FROM pairs WHERE ((?1 IS NOT NULL AND volunteer_id=?1) OR (?3 IS NOT NULL AND discord_user_id=?3)) AND native_sha256=?2)",
            params![vid, native.hash,discord],
            |r| r.get::<_, bool>(0),
        )
        .map_err(sql)?
    {
        return Err(bad(
            "This native file was already submitted; bundle copy kept.",
        ));
    }
    tx.execute("INSERT INTO pairs(volunteer_id,source,program,version,native_ext,native_sha256,native_size,step_sha256,step_size,step_schema,native_name,step_name,created,updated,bundle_id,reason,discord_user_id,link_id,consent,note,report_id) VALUES(?1,CASE WHEN ?15 IS NULL THEN 'portal' ELSE 'discord' END,?2,?3,?4,?5,?6,?7,?8,?9,?10,?11,?12,?12,?13,?14,?15,?16,?17,?18,?19)",params![vid,program,version,native.ext,native.hash,native.size,step.map(|f|&f.hash),step.map(|f|f.size),step.and_then(|f|f.step_schema.as_deref()),native.name,step.map(|f|&f.name),db::now(),bundle,(!set.sheets.is_empty()).then_some("drawing, checked by hand"),discord,link,if scan.hold() { "private" } else { consent.as_str() },note,report_id]).map_err(sql)?;
    let id = tx.last_insert_rowid();
    db::set_privacy(&tx, "pairs", id, scan.hold(), scan.state()).map_err(|e| bad(&e))?;
    tx.execute(
        "UPDATE pairs SET is_test=(SELECT is_test FROM bundles WHERE id=?1) WHERE id=?2",
        params![bundle, id],
    )
    .map_err(sql)?;
    let markers = root(st, bundle).join("pair-ids");
    std::fs::create_dir_all(&markers)?;
    std::fs::write(markers.join(id.to_string()), b"")?;
    let mut dest = Temporary(st.data_dir.join("pairs").join(id.to_string()));
    // This ID was just allocated under the write transaction. Any pre-existing directory
    // is an orphan from a rolled-back insert (including workers predating pair markers).
    remove_directory(&dest.0)?;
    std::fs::create_dir_all(&dest.0)?;
    std::fs::hard_link(&native.path, dest.0.join(format!("native.{}", native.ext)))?;
    if let Some(f) = step {
        std::fs::hard_link(&f.path, dest.0.join("step.step"))?;
    }
    for (role, dir, ids) in [
        ("model", "models", &set.models),
        ("sheet", "sheets", &set.sheets),
    ] {
        for (seq, i) in ids.iter().enumerate() {
            let f = &entries[*i].file;
            let name = stored_name(&f.name, format!("{role}-{seq}.{}", f.ext));
            std::fs::create_dir_all(dest.0.join(dir))?;
            std::fs::hard_link(&f.path, dest.0.join(dir).join(&name))?;
            add_file(&tx, id, role, seq, &name, f)?;
        }
    }
    if let Some(i) = set.pdf {
        let f = &entries[i].file;
        std::fs::hard_link(&f.path, dest.0.join("sheet.pdf"))?;
        add_file(&tx, id, "pdf", 0, &f.name, f)?;
    }
    attach_supplementary(&tx, id)?;
    tx.commit().map_err(sql)?;
    dest.0.clear();
    drop(c);
    thumbnails::schedule(st.data_dir.clone(), id, native.ext.clone());
    Ok(id)
}
fn pair_entries(
    st: &AppState,
    bundle: i64,
    vid: Option<i64>,
    entries: &[Entry],
    summary: &mut Value,
) -> Result<(), Error> {
    for ids in groups(entries) {
        let result = classify_final(entries, &ids)
            .map_err(str::to_string)
            .and_then(|set| save_set(st, bundle, vid, entries, &set).map_err(|e| e.1));
        match result {
            Ok(id) => {
                summary["paired"].as_array_mut().unwrap().push(json!({"pair_id":id,"files":ids.iter().map(|i|&entries[*i].original).collect::<Vec<_>>()}));
                for i in ids {
                    summary["files"][i]["pair_id"] = json!(id);
                    summary["files"][i]["reason"] = json!("paired");
                }
            }
            Err(reason) => {
                for i in ids {
                    summary["files"][i]["reason"] = json!(format!("kept, not paired: {reason}"));
                }
            }
        }
        st.conn()?
            .execute(
                "UPDATE bundles SET summary=?1 WHERE id=?2",
                params![summary.to_string(), bundle],
            )
            .map_err(sql)?;
    }
    Ok(())
}

pub(super) fn html(
    st: &AppState,
    c: &Connection,
    volunteer: Option<&db::Volunteer>,
) -> Result<String, Error> {
    let mut q=c.prepare("SELECT b.id,b.volunteer_id,b.original_name,b.status,b.note,b.summary,COALESCE(v.handle,'link: ' || b.discord_user_id),b.created,b.discord_user_id FROM bundles b LEFT JOIN volunteers v ON v.id=b.volunteer_id ORDER BY b.id DESC").map_err(sql)?;
    let mut rows = q.query([]).map_err(sql)?;
    let mut html = "<h2>Bundles</h2>".to_string();
    while let Some(r) = rows.next().map_err(sql)? {
        let vid: Option<i64> = r.get(1).map_err(sql)?;
        let discord: Option<String> = r.get(8).map_err(sql)?;
        if volunteer.is_some_and(|v| !volunteer_owns(v, vid, discord.as_deref())) {
            continue;
        }
        let id: i64 = r.get(0).map_err(sql)?;
        let name: String = r.get(2).map_err(sql)?;
        let status: String = r.get(3).map_err(sql)?;
        let note: String = r.get(4).map_err(sql)?;
        let summary: String = r.get(5).map_err(sql)?;
        let handle: String = r.get(6).map_err(sql)?;
        let base = if volunteer.is_some() {
            format!("/me/bundles/{id}")
        } else {
            crate::web::aurl(st, &format!("/bundles/{id}"))
        };
        html.push_str(&format!("<article><h3>Bundle {id}: {}</h3><p>{} · {} · {}</p><p>{}</p><a href=\"{base}/zip\">Original zip</a>",esc(&name),esc(&handle),esc(&status),date(r.get(7).map_err(sql)?),esc(&note)));
        let v: Value = serde_json::from_str(&summary).unwrap_or(json!({}));
        if let Some(error) = v["error"].as_str() {
            html.push_str(&format!("<p>{}</p>", esc(error)));
        }
        if let Some(paired) = v["paired"].as_array() {
            html.push_str(&format!("<p>Paired sets: {}</p>", paired.len()));
            for p in paired {
                html.push_str(&format!(
                    "<p>Pair {}: {}</p>",
                    p["pair_id"],
                    esc(&p["files"].to_string())
                ));
            }
        }
        if let Some(files) = v["files"].as_array() {
            html.push_str("<ul>");
            for (i, f) in files.iter().enumerate() {
                html.push_str(&format!(
                    "<li><a href=\"{base}/{i}\">{}</a>: {}</li>",
                    text(f, "name"),
                    text(f, "reason")
                ));
            }
            html.push_str("</ul>");
        }
        html.push_str("</article>");
    }
    Ok(html)
}
async fn portal_file(State(st): St, Path((token, id, file)): Path<(String, i64, String)>) -> R {
    let v = st.volunteer(&token)?;
    download(&st, id, &file, Some(&v)).await
}
async fn admin_file(State(st): St, Path((token, id, file)): Path<(String, i64, String)>) -> R {
    st.admin(&token)?;
    download(&st, id, &file, None).await
}
pub(super) async fn download(
    st: &AppState,
    id: i64,
    file: &str,
    volunteer: Option<&db::Volunteer>,
) -> R {
    let (vid, summary, original, discord): (Option<i64>, String, String, Option<String>) = st
        .conn()?
        .query_row(
            "SELECT volunteer_id,summary,original_name,discord_user_id FROM bundles WHERE id=?1",
            [id],
            |r| Ok((r.get(0)?, r.get(1)?, r.get(2)?, r.get(3)?)),
        )
        .map_err(|_| missing())?;
    if volunteer.is_some_and(|v| !volunteer_owns(v, vid, discord.as_deref())) {
        return Err(missing());
    }
    let (path, name) = if file == "zip" {
        (root(st, id).join("bundle.zip"), original)
    } else {
        let n: usize = file.parse().map_err(|_| missing())?;
        let summary: Value = serde_json::from_str(&summary).map_err(|_| missing())?;
        if summary["files"].get(n).is_none()
            || summary["files"][n]["reason"] == "blocked: program or script"
        {
            return Err(missing());
        }
        (
            root(st, id).join("files").join(n.to_string()),
            clean_name(summary["files"][n]["name"].as_str().unwrap_or("file")),
        )
    };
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
    Ok((
        [
            (header::CONTENT_TYPE, "application/octet-stream".to_string()),
            (
                header::CONTENT_DISPOSITION,
                format!("attachment; filename=\"bundle-{id}-{name}\""),
            ),
            (header::CACHE_CONTROL, "no-store".into()),
            (header::X_CONTENT_TYPE_OPTIONS, "nosniff".into()),
        ],
        axum::body::Body::from_stream(stream),
    )
        .into_response())
}
