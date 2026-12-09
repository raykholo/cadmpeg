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
    if link.is_some() {
        let named = |name: &str| entries.iter().find(|e| !e.blocked && e.file.name.eq_ignore_ascii_case(name));
        if let Some(results) = named("results.json") {
            let ids: Vec<i64> = summary["paired"].as_array().map(|a| a.iter()
                .filter_map(|p| p["pair_id"].as_i64()).collect()).unwrap_or_default();
            // Filing the run as a builder batch is an extra: the upload itself already succeeded, so a refusal here is
            // logged (the run can still be refiled by hand) and never fails the person's upload.
            if let Err(e) = tokio::runtime::Handle::current().block_on(crate::web::refile_link_pairs(
                st, &ids, &results.file.path,
                named("FixtureBuilder.log").map(|e| e.file.path.as_path()),
            )) {
                eprintln!("bundle {id}: builder results not filed as a batch: {e}");
            }
        }
    }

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

#[cfg(test)]
mod tests {
    use super::*;
    use axum::extract::FromRequest;

    fn temp() -> Temporary {
        let t = Temporary(
            std::env::temp_dir().join(format!("bundles-test-{:032x}", rand::random::<u128>())),
        );
        std::fs::create_dir(&t.0).unwrap();
        t
    }
    fn zip_bytes(files: &[(&str, &[u8])]) -> Vec<u8> {
        let mut zip = zip::ZipWriter::new(std::io::Cursor::new(Vec::new()));
        for (name, data) in files {
            zip.start_file(*name, zip::write::SimpleFileOptions::default())
                .unwrap();
            zip.write_all(data).unwrap();
        }
        zip.finish().unwrap().into_inner()
    }
    fn put(dir: &FsPath, bytes: &[u8]) -> PathBuf {
        let path = dir.join("in.zip");
        std::fs::write(&path, bytes).unwrap();
        path
    }
    /// A bare end-of-directory record, with an optional comment.
    fn eocd(count: u16, size: u32, offset: u32, comment: &[u8]) -> Vec<u8> {
        let mut v = b"PK\x05\x06\0\0\0\0".to_vec();
        v.extend(count.to_le_bytes());
        v.extend(count.to_le_bytes());
        v.extend(size.to_le_bytes());
        v.extend(offset.to_le_bytes());
        v.extend((comment.len() as u16).to_le_bytes());
        v.extend(comment);
        v
    }
    /// ZIP64 end record, locator and a classic record that defers to them.
    fn zip64(count: u64, metadata: u64) -> Vec<u8> {
        let mut v = b"PK\x06\x06".to_vec();
        v.extend(44u64.to_le_bytes());
        v.extend([0u8; 12]); // versions and disk numbers
        v.extend(count.to_le_bytes()); // this disk
        v.extend(count.to_le_bytes()); // total (offset 32)
        v.extend(metadata.to_le_bytes()); // size (offset 40)
        v.extend(0u64.to_le_bytes());
        assert_eq!(v.len(), 56);
        v.extend(b"PK\x06\x07\0\0\0\0");
        v.extend(0u64.to_le_bytes());
        v.extend(1u32.to_le_bytes());
        v.extend(eocd(u16::MAX, 0, 0, b""));
        v
    }
    fn message<T>(r: Result<T, Error>) -> String {
        r.err().expect("expected an error").1
    }
    fn entry(original: &str, blocked: bool) -> Entry {
        let name = original.rsplit('/').next().unwrap().to_string();
        Entry {
            original: original.into(),
            blocked,
            reason: None,
            file: File {
                ext: extension(&name),
                name,
                path: PathBuf::new(),
                hash: String::new(),
                size: 1,
                step_schema: None,
                head: vec![],
            },
        }
    }
    fn entries(names: &[&str]) -> Vec<Entry> {
        names.iter().map(|n| entry(n, false)).collect()
    }

    #[test]
    fn zip_signature_accepts_only_the_three_markers() {
        for ok in [b"PK\x03\x04", b"PK\x05\x06", b"PK\x07\x08"] {
            assert!(zip_signature(ok));
        }
        assert!(!zip_signature(b""));
        assert!(!zip_signature(b"PK"));
        assert!(!zip_signature(b"PK\x03"));
        assert!(!zip_signature(b"PK\x03\x04\x00"));
        assert!(!zip_signature(b"PK\x01\x02"));
        assert!(!zip_signature(b"MZ\x90\x00"));
        assert!(!zip_signature(b"pk\x03\x04"));
    }

    #[test]
    fn copy_entry_counts_real_bytes_and_hashes_them() {
        let mut out = Vec::new();
        let (size, hash, head) = copy_entry(&mut &b"abc"[..], &mut out, 3, 3).unwrap();
        assert_eq!(
            (size, out.as_slice(), head.as_slice()),
            (3, &b"abc"[..], &b"abc"[..])
        );
        assert_eq!(
            hash,
            "ba7816bf8f01cfea414140de5dae2223b00361a396177a9cb410ff61f20015ad"
        );
        // Empty entry with budget 0 is fine.
        assert_eq!(
            copy_entry(&mut &b""[..], &mut Vec::new(), 0, 0).unwrap().0,
            0
        );
        // The head is capped at 64 KiB while every byte is still copied.
        let big = vec![7u8; 70_000];
        let mut out = Vec::new();
        let (size, _, head) = copy_entry(&mut &big[..], &mut out, 70_000, 70_000).unwrap();
        assert_eq!((size, out.len(), head.len()), (70_000, 70_000, 65_536));
    }

    #[test]
    fn copy_entry_refuses_lies_and_failing_streams() {
        let mismatch = |declared, actual: &[u8]| {
            message(copy_entry(&mut &actual[..], &mut Vec::new(), declared, 100))
        };
        // Declares more than it delivers, and less than it delivers.
        assert!(mismatch(9, b"abc").contains("does not match"));
        assert!(mismatch(2, b"abc").contains("size limit"));
        // The remaining budget and the 4 GB cap both stop it, even with a matching declaration.
        assert!(message(copy_entry(&mut &b"abc"[..], &mut Vec::new(), 3, 2)).contains("size limit"));
        struct Broken;
        impl Read for Broken {
            fn read(&mut self, _: &mut [u8]) -> std::io::Result<usize> {
                Err(std::io::Error::other("boom"))
            }
        }
        assert!(message(copy_entry(&mut Broken, &mut Vec::new(), 1, 1)).contains("damaged"));
        struct Full;
        impl Write for Full {
            fn write(&mut self, _: &[u8]) -> std::io::Result<usize> {
                Err(std::io::Error::other("disk full"))
            }
            fn flush(&mut self) -> std::io::Result<()> {
                Ok(())
            }
        }
        assert!(copy_entry(&mut &b"abc"[..], &mut Full, 3, 3).is_err());
    }

    #[test]
    fn unpack_refuses_files_that_are_not_zips() {
        let dir = temp();
        let bad_inputs: Vec<(&str, Vec<u8>)> = vec![
            ("empty", vec![]),
            ("short", b"PK\x05".to_vec()),
            ("text", b"not a zip at all".repeat(10)),
            ("trailing junk", {
                let mut z = zip_bytes(&[("a.prt", b"x")]);
                z.extend(b"junk");
                z
            }),
            ("comment length lies", {
                let mut z = eocd(0, 0, 0, b"");
                z[20] = 5;
                z
            }),
        ];
        for (label, bytes) in bad_inputs {
            let path = put(&dir.0, &bytes);
            let msg = message(unpack(&path, &dir.0.join(label), 1000));
            assert!(msg.contains("end directory"), "{label}: {msg}");
            assert!(!dir.0.join(label).exists(), "{label} left a folder");
        }
        // A missing input is an error, not a panic.
        assert!(unpack(&dir.0.join("nope.zip"), &dir.0.join("o"), 10).is_err());
    }

    #[test]
    fn unpack_bounds_the_directory_before_reading_it() {
        let dir = temp();
        let check = |label: &str, bytes: Vec<u8>, want: &str| {
            let path = put(&dir.0, &bytes);
            let msg = message(unpack(&path, &dir.0.join(label), 1000));
            assert!(msg.contains(want), "{label}: {msg}");
        };
        check("count", eocd(5001, 0, 0, b""), "5000");
        check("metadata", eocd(1, 40_000_000, 0, b""), "32 MB");
        // The directory points nowhere: damaged, not a crash or an allocation.
        check("offset", eocd(1, 46, 0, b""), "damaged");
        // ZIP64 markers without a locator, with a wrong locator, and with oversized values.
        check("zip64 alone", eocd(u16::MAX, 0, 0, b""), "ZIP64");
        let mut wrong = vec![0u8; 20];
        wrong.extend(eocd(u16::MAX, 0, 0, b""));
        check("zip64 locator", wrong, "ZIP64 locator");
        check("zip64 count", zip64(6000, 0), "5000");
        check("zip64 metadata", zip64(1, 1 << 40), "32 MB");
        let mut no_end = zip64(1, 0);
        no_end[..4].copy_from_slice(b"XXXX");
        check("zip64 end", no_end, "ZIP64 directory");
        // A well-formed empty archive is fine and yields nothing.
        let path = put(&dir.0, &eocd(0, 0, 0, b""));
        assert!(unpack(&path, &dir.0.join("empty"), 10).unwrap().is_empty());
    }

    #[test]
    fn unpack_refuses_unsafe_names_but_receipts_record_them() {
        let dir = temp();
        for name in [
            "../evil.prt",
            "a/../../evil.prt",
            "/abs.prt",
            "a\\b.prt",
            "C:evil.prt",
        ] {
            let path = put(&dir.0, &zip_bytes(&[("ok.prt", b"fine"), (name, b"evil")]));
            let out = dir.0.join(format!("o{:x}", rand::random::<u32>()));
            assert!(
                message(unpack(&path, &out, 1000)).contains("Unsafe"),
                "{name}"
            );
            // Receipts mode keeps the safe member and names the refused one.
            let out = dir.0.join(format!("r{:x}", rand::random::<u32>()));
            let got = unpack_receipts(&path, &out, 1000).unwrap();
            assert_eq!(got.len(), 2, "{name}");
            assert!(!got[0].blocked);
            assert!(got[1].blocked && got[1].reason.as_deref().unwrap().contains("Unsafe"));
            assert_eq!(got[1].original, name);
            assert_eq!(got[1].file.size, 0);
            assert!(!got[1].file.path.exists());
        }
        assert!(!dir.0.parent().unwrap().join("evil.prt").exists());
    }

    #[test]
    fn unpack_drops_metadata_and_directories_but_receipts_keep_metadata() {
        let dir = temp();
        let path = put(
            &dir.0,
            &zip_bytes(&[
                ("sub/", b""),
                ("sub/Part.prt", b"data"),
                ("__MACOSX/sub/._Part.prt", b"junk"),
                ("sub/.DS_Store", b"junk"),
                ("sub/Thumbs.db", b"junk"),
            ]),
        );
        let plain = unpack(&path, &dir.0.join("a"), 1000).unwrap();
        assert_eq!(plain.len(), 1);
        assert_eq!(plain[0].original, "sub/Part.prt");
        assert_eq!(plain[0].file.name, "Part.prt");
        assert_eq!(std::fs::read(&plain[0].file.path).unwrap(), b"data");
        let receipts = unpack_receipts(&path, &dir.0.join("b"), 1000).unwrap();
        assert_eq!(receipts.len(), 4);
    }

    #[test]
    fn unpack_blocks_programs_by_name_or_content_and_never_writes_them() {
        let dir = temp();
        let path = put(
            &dir.0,
            &zip_bytes(&[
                ("tool.exe", b"MZ\x90"),
                ("innocent.txt", b"#!/bin/sh\nrm"),
                ("elf.prt", b"\x7fELF...."),
                ("run.PY", b"print(1)"),
                ("Part.prt", b"design"),
            ]),
        );
        let got = unpack(&path, &dir.0.join("o"), 1000).unwrap();
        assert_eq!(got.len(), 5);
        for e in &got[..4] {
            assert!(e.blocked, "{}", e.original);
            assert_eq!((e.file.size, e.file.hash.as_str()), (0, ""));
            assert!(!e.file.path.exists());
        }
        assert!(!got[4].blocked && got[4].file.path.exists());
        // Blocked content is not counted against the budget.
        assert!(unpack(&path, &dir.0.join("tight"), 6).is_ok());
        assert!(unpack(&path, &dir.0.join("tighter"), 5).is_err());
    }

    #[test]
    fn unpack_only_lets_a_bin_through_beside_a_clean_gltf() {
        let dir = temp();
        let run = |name: &str, files: &[(&str, &[u8])]| {
            let path = put(&dir.0, &zip_bytes(files));
            unpack(&path, &dir.0.join(name), 1000).unwrap()
        };
        let ok = run("ok", &[("m.gltf", b"{}"), ("m.bin", b"\0\0")]);
        assert!(ok.iter().all(|e| !e.blocked));
        let lone = run("lone", &[("m.bin", b"\0\0")]);
        assert!(lone[0].blocked);
        let other = run("other", &[("m.gltf", b"{}"), ("n.bin", b"\0\0")]);
        assert!(!other[0].blocked && other[1].blocked);
        // A renamed program does not authorize the buffer.
        let fake = run("fake", &[("m.gltf", b"MZ\x90\0"), ("m.bin", b"\0\0")]);
        assert!(fake.iter().all(|e| e.blocked));
        let nested = run("nested", &[("a/m.gltf", b"{}"), ("b/m.bin", b"\0")]);
        assert!(nested[1].blocked);
    }

    #[test]
    fn unpack_enforces_the_extraction_budget_exactly() {
        let dir = temp();
        let path = put(
            &dir.0,
            &zip_bytes(&[("a.prt", b"12345"), ("b.prt", b"67890")]),
        );
        assert!(message(unpack(&path, &dir.0.join("nine"), 9)).contains("exceeds"));
        let got = unpack(&path, &dir.0.join("ten"), 10).unwrap();
        assert_eq!(got.iter().map(|e| e.file.size).sum::<i64>(), 10);
        // A zero budget still allows empty members.
        let path = put(&dir.0, &zip_bytes(&[("a.prt", b"")]));
        assert_eq!(unpack(&path, &dir.0.join("zero"), 0).unwrap().len(), 1);
        let path = put(&dir.0, &zip_bytes(&[("a.prt", b"1")]));
        assert!(unpack(&path, &dir.0.join("zero1"), 0).is_err());
    }

    #[test]
    fn unpack_keeps_same_named_members_apart() {
        let dir = temp();
        let path = put(
            &dir.0,
            &zip_bytes(&[
                ("a/Part.prt", b"one"),
                ("b/Part.prt", b"two"),
                ("a/part.PRT", b"three"),
            ]),
        );
        let got = unpack(&path, &dir.0.join("o"), 100).unwrap();
        let bodies: Vec<_> = got
            .iter()
            .map(|e| std::fs::read(&e.file.path).unwrap())
            .collect();
        assert_eq!(
            bodies,
            [b"one".to_vec(), b"two".to_vec(), b"three".to_vec()]
        );
        let paths: std::collections::BTreeSet<_> =
            got.iter().map(|e| e.file.path.clone()).collect();
        assert_eq!(paths.len(), 3);
        assert_eq!(got[2].file.ext, "prt");
        // Two designs of one name in one folder are never silently paired.
        let groups = groups(&got);
        assert!(groups
            .iter()
            .any(|g| g.len() >= 2 && classify(&got, g).is_err()));
    }

    #[test]
    fn unpack_refuses_to_reuse_an_existing_destination_and_damaged_data() {
        let dir = temp();
        let path = put(&dir.0, &zip_bytes(&[("a.prt", b"x")]));
        let out = dir.0.join("exists");
        std::fs::create_dir(&out).unwrap();
        assert!(unpack(&path, &out, 10).is_err());
        // Flip a stored byte: the checksum no longer matches.
        let mut zip = zip::ZipWriter::new(std::io::Cursor::new(Vec::new()));
        zip.start_file(
            "a.prt",
            zip::write::SimpleFileOptions::default()
                .compression_method(zip::CompressionMethod::Stored),
        )
        .unwrap();
        zip.write_all(b"AAAAAAAAAA").unwrap();
        let mut bytes = zip.finish().unwrap().into_inner();
        let at = bytes.windows(10).position(|w| w == b"AAAAAAAAAA").unwrap();
        bytes[at + 3] = b'B';
        let path = put(&dir.0, &bytes);
        assert!(message(unpack(&path, &dir.0.join("crc"), 100)).contains("ZIP entry"));
    }

    #[test]
    fn stem_strips_export_suffixes_and_sheet_numbers() {
        let stem_of = |name: &str| stem(&entry(name, false));
        assert_eq!(stem_of("Bracket.f3d"), "bracket");
        assert_eq!(stem_of("Bracket.ipt.step"), "bracket");
        assert_eq!(stem_of("Bracket.step.zip"), "bracket");
        assert_eq!(stem_of("Pin.prt.3"), "pin");
        assert_eq!(stem_of("noext"), "noext");
        assert_eq!(stem_of(".prt"), "");
        assert_eq!(stem_of("My.Part.v2.prt"), "my.part.v2");
        assert_eq!(stem_of("Base-Sheet1.dxf"), "base");
        assert_eq!(stem_of("Base_Sheet 12.pdf"), "base");
        assert_eq!(stem_of("Base-3.dxf"), "base");
        // Sheet numbers are only removed from sheets.
        assert_eq!(stem_of("Base-3.prt"), "base-3");
        assert_eq!(stem_of("Éé.PRT"), "éé");
    }

    #[test]
    fn classify_pairs_a_design_with_its_step_and_a_gltf_with_its_buffer() {
        let e = entries(&["a.prt", "a.step"]);
        let set = classify(&e, &[0, 1]).unwrap();
        assert_eq!((set.native, set.step), (0, Some(1)));
        let e = entries(&["a.gltf", "a.bin"]);
        let set = classify(&e, &[0, 1]).unwrap();
        assert_eq!((set.native, set.models.clone()), (0, vec![1]));
        assert!(set.step.is_none() && set.sheets.is_empty() && set.pdf.is_none());
        // Order does not matter.
        let set = classify(&e, &[1, 0]).unwrap();
        assert_eq!(set.native, 0);
        // Two buffers, two glTFs, or a lone one are not a set.
        let e = entries(&["a.gltf", "a.bin", "b.bin"]);
        assert!(classify(&e, &[0, 1, 2]).is_err());
        assert!(classify(&e, &[1, 2]).is_err());
    }

    #[test]
    fn classify_rejects_empty_single_and_ambiguous_sets() {
        let e = entries(&["a.prt", "b.prt", "a.step", "b.step", "c.xyz"]);
        assert!(classify(&e, &[]).is_err());
        assert_eq!(
            classify(&e, &[0]).err(),
            Some("single file or unknown type")
        );
        assert!(classify(&e, &[0, 1]).is_err());
        assert!(classify(&e, &[0, 2, 3]).is_err());
        assert!(classify(&e, &[2, 3]).is_err());
        assert!(classify(&e, &[0, 1, 2, 3]).is_err());
    }

    #[test]
    fn classify_drawing_sets_enforce_their_limits() {
        let e = entries(&["d.idw", "d.ipt", "d-sheet1.dxf", "d.pdf"]);
        let set = classify(&e, &[0, 1, 2, 3]).unwrap();
        assert_eq!(
            (set.native, set.models, set.sheets, set.pdf),
            (0, vec![1], vec![2], Some(3))
        );
        // Missing sheets, missing model, or a STEP in the mix are not a drawing set.
        assert!(classify(&e, &[0, 1]).is_err());
        assert!(classify(&e, &[0, 2]).is_err());
        let with_step = entries(&["d.idw", "d.ipt", "d.dxf", "d.step"]);
        assert!(classify(&with_step, &[0, 1, 2, 3]).is_err());
        // Two PDFs.
        let pdfs = entries(&["d.idw", "d.ipt", "d.dxf", "a.pdf", "b.pdf"]);
        assert!(classify(&pdfs, &[0, 1, 2, 3, 4]).is_err());
        // A model that cannot be shown by a drawing.
        let odd = entries(&["d.idw", "d.xyz", "d.dxf"]);
        assert!(classify(&odd, &[0, 1, 2]).is_err());
        // Too many models, too many sheets.
        let mut names = vec!["d.idw".to_string(), "s.dxf".to_string()];
        names.extend((0..=MAX_MODELS).map(|i| format!("m{i}.ipt")));
        let many: Vec<Entry> = names.iter().map(|n| entry(n, false)).collect();
        let ids: Vec<usize> = (0..many.len()).collect();
        assert!(classify(&many, &ids).is_err());
        assert!(classify(&many, &ids[..ids.len() - 1]).is_ok());
        let mut names = vec!["d.idw".to_string(), "m.ipt".to_string()];
        names.extend((0..=MAX_SHEETS).map(|i| format!("s{i}.dxf")));
        let sheets: Vec<Entry> = names.iter().map(|n| entry(n, false)).collect();
        let ids: Vec<usize> = (0..sheets.len()).collect();
        assert!(classify(&sheets, &ids).is_err());
        assert!(classify(&sheets, &ids[..ids.len() - 1]).is_ok());
    }

    #[test]
    fn classify_fusion_archives_and_sheet_zips() {
        // One .f3z with sheets is the drawing; two are ambiguous.
        let e = entries(&["p.f3z", "p.dxf"]);
        assert_eq!(classify(&e, &[0, 1]).unwrap().native, 0);
        let two = entries(&["a.f3z", "b.f3z", "p.dxf"]);
        assert_eq!(
            classify(&two, &[0, 1, 2]).err(),
            Some("ambiguous Fusion drawing archives")
        );
        // A sheet zip is accepted once, but not beside loose DXF sheets.
        let z = entries(&["p.f3z", "p.zip"]);
        assert_eq!(classify(&z, &[0, 1]).unwrap().sheets, vec![1]);
        let both = entries(&["p.f3z", "p.zip", "p.dxf"]);
        assert_eq!(
            classify(&both, &[0, 1, 2]).err(),
            Some("ambiguous DXF files and sheet zip")
        );
    }

    #[test]
    fn classify_final_takes_a_lone_file_and_nothing_else_new() {
        let e = entries(&["a.prt", "b.prt", "c.xyz"]);
        assert_eq!(classify_final(&e, &[2]).unwrap().native, 2);
        assert!(classify_final(&e, &[]).is_err());
        assert!(classify_final(&e, &[0, 1]).is_err());
        // A real set still wins.
        let s = entries(&["a.prt", "a.step"]);
        assert_eq!(classify_final(&s, &[0, 1]).unwrap().step, Some(1));
    }

    #[test]
    fn groups_skip_blocked_files_and_pair_across_folders() {
        let mut e = entries(&["x/a.prt", "y/a.step", "z/run.exe", "z/lone.xyz"]);
        e[2].blocked = true;
        let g = groups(&e);
        assert!(g.iter().flatten().all(|i| *i != 2));
        // Cross-folder design and STEP share a stem, so they end up together.
        assert!(g.iter().any(|ids| {
            let mut ids = ids.clone();
            ids.sort();
            ids == [0, 1] && classify(&e, &ids).is_ok()
        }));
        assert!(g.iter().any(|ids| ids == &[3]));
        assert!(groups(&[]).is_empty());
        // Everything blocked: nothing to group.
        let all = vec![entry("a.exe", true)];
        assert!(groups(&all).is_empty());
    }

    // ---- database-backed paths ----

    fn state() -> Arc<AppState> {
        let dir = std::env::temp_dir().join(format!("bundles-st-{:032x}", rand::random::<u128>()));
        std::fs::create_dir(&dir).unwrap();
        let st = crate::app_state(
            db::open(FsPath::new(":memory:")).unwrap(),
            dir,
            "a".repeat(64),
        )
        .unwrap();
        Arc::new(st)
    }
    fn volunteer(st: &AppState, handle: &str) -> db::Volunteer {
        let c = st.conn().unwrap();
        db::create_volunteer(&c, handle, &format!("{handle:0>64}")).unwrap();
        db::volunteer_by_handle(&c, handle).unwrap().unwrap()
    }
    type Part<'a> = (&'a str, Option<&'a str>, Vec<u8>);
    async fn multipart(parts: &[Part<'_>]) -> Multipart {
        let mut body = Vec::new();
        for (name, file, data) in parts {
            body.extend(format!("--b\r\nContent-Disposition: form-data; name=\"{name}\"").bytes());
            if let Some(file) = file {
                body.extend(format!("; filename=\"{file}\"").bytes());
            }
            body.extend(b"\r\n\r\n");
            body.extend(data);
            body.extend(b"\r\n");
        }
        body.extend(b"--b--\r\n");
        let req = axum::http::Request::post("/")
            .header(header::CONTENT_TYPE, "multipart/form-data; boundary=b")
            .body(axum::body::Body::from(body))
            .unwrap();
        Multipart::from_request(req, &()).await.unwrap()
    }
    fn zip_part(name: &str) -> Part<'_> {
        ("bundle", Some(name), zip_bytes(&[("a.prt", b"design")]))
    }
    fn count(st: &AppState) -> i64 {
        st.conn()
            .unwrap()
            .query_row("SELECT COUNT(*) FROM bundles", [], |r| r.get(0))
            .unwrap()
    }
    fn leftovers(st: &AppState) -> Vec<String> {
        let Ok(dir) = std::fs::read_dir(st.data_dir.join("bundles")) else {
            return vec![];
        };
        dir.map(|e| e.unwrap().file_name().to_string_lossy().to_string())
            .filter(|n| n.starts_with(".incoming"))
            .collect()
    }
    async fn refused(st: &AppState, parts: &[Part<'_>], vid: Option<i64>, cap: usize) -> Error {
        let err = receive(st, multipart(parts).await, vid, cap)
            .await
            .err()
            .unwrap();
        assert_eq!(count(st), 0, "{}", err.1);
        assert!(leftovers(st).is_empty());
        err
    }
    fn cleanup(st: &AppState) {
        let _ = std::fs::remove_dir_all(&st.data_dir);
    }

    #[tokio::test]
    async fn receive_stores_one_bundle_and_cleans_its_staging_folder() {
        let st = state();
        let v = volunteer(&st, "tester");
        let zip = zip_bytes(&[("a.prt", b"design")]);
        let parts: Vec<Part> = vec![
            ("bundle", Some("../../dir/training.zip"), zip.clone()),
            ("note", None, b"hello\x07 there".to_vec()),
            ("consent", None, b"cc0".to_vec()),
        ];
        let id = receive(&st, multipart(&parts).await, Some(v.id), MAX_BUNDLE_BYTES)
            .await
            .unwrap();
        let (name, size, sha, status, note, consent): (
            String,
            i64,
            String,
            String,
            String,
            String,
        ) = st
            .conn()
            .unwrap()
            .query_row(
                "SELECT original_name,size,sha256,status,note,consent FROM bundles WHERE id=?1",
                [id],
                |r| {
                    Ok((
                        r.get(0)?,
                        r.get(1)?,
                        r.get(2)?,
                        r.get(3)?,
                        r.get(4)?,
                        r.get(5)?,
                    ))
                },
            )
            .unwrap();
        assert_eq!(name, "training.zip");
        assert_eq!(size, zip.len() as i64);
        assert_eq!(sha, format!("{:x}", Sha256::digest(&zip)));
        assert_eq!(
            (status.as_str(), note.as_str(), consent.as_str()),
            ("unpacking", "hello there", "cc0")
        );
        assert_eq!(
            std::fs::read(root(&st, id).join("bundle.zip")).unwrap(),
            zip
        );
        assert!(leftovers(&st).is_empty());
        // Consent defaults to private.
        let id = receive(
            &st,
            multipart(&[zip_part("b.zip")]).await,
            Some(v.id),
            MAX_BUNDLE_BYTES,
        )
        .await
        .unwrap();
        let consent: String = st
            .conn()
            .unwrap()
            .query_row("SELECT consent FROM bundles WHERE id=?1", [id], |r| {
                r.get(0)
            })
            .unwrap();
        assert_eq!(consent, "private");
        cleanup(&st);
    }

    #[tokio::test]
    async fn receive_refuses_bad_files_and_leaves_nothing_behind() {
        let st = state();
        let v = Some(volunteer(&st, "tester").id);
        let zip = zip_bytes(&[("a.prt", b"design")]);
        let cases: Vec<(&str, Vec<Part>, &str)> = vec![
            (
                "wrong field",
                vec![("file", Some("a.zip"), zip.clone())],
                "one .zip",
            ),
            (
                "not a zip name",
                vec![("bundle", Some("a.prt"), zip.clone())],
                "one .zip",
            ),
            (
                "no extension",
                vec![("bundle", Some("zip"), zip.clone())],
                "one .zip",
            ),
            (
                "two bundles",
                vec![zip_part("a.zip"), zip_part("b.zip")],
                "one .zip",
            ),
            (
                "program name",
                vec![("bundle", Some("setup.exe"), zip.clone())],
                "Programs",
            ),
            (
                "program inside a zip name",
                vec![("bundle", Some("run.sh.zip"), b"MZ\x90\0".to_vec())],
                "Programs",
            ),
            (
                "fake zip",
                vec![("bundle", Some("a.zip"), b"hello world".to_vec())],
                "PK signature",
            ),
            (
                "tiny",
                vec![("bundle", Some("a.zip"), b"PK".to_vec())],
                "PK signature",
            ),
            (
                "empty",
                vec![("bundle", Some("a.zip"), vec![])],
                "PK signature",
            ),
            ("no bundle", vec![("note", None, b"x".to_vec())], "one .zip"),
            (
                "unknown field",
                vec![zip_part("a.zip"), ("evil", None, b"x".to_vec())],
                "Unexpected",
            ),
            (
                "repeated note",
                vec![
                    ("note", None, b"a".to_vec()),
                    ("note", None, b"b".to_vec()),
                    zip_part("a.zip"),
                ],
                "Unexpected",
            ),
            (
                "portal discord id",
                vec![
                    zip_part("a.zip"),
                    ("discord_user_id", None, b"12345678901234567".to_vec()),
                ],
                "Unexpected",
            ),
            (
                "long note",
                vec![zip_part("a.zip"), ("note", None, vec![b'n'; 201])],
                "at most 200",
            ),
            (
                "huge note",
                vec![zip_part("a.zip"), ("note", None, vec![b'n'; 3000])],
                "too long",
            ),
            (
                "binary note",
                vec![zip_part("a.zip"), ("note", None, vec![0xff, 0xfe])],
                "plain text",
            ),
            (
                "bad consent",
                vec![zip_part("a.zip"), ("consent", None, b"public".to_vec())],
                "private or CC0",
            ),
        ];
        for (label, parts, want) in cases {
            let err = refused(&st, &parts, v, MAX_BUNDLE_BYTES).await;
            assert_eq!(err.0, StatusCode::BAD_REQUEST, "{label}");
            assert!(err.1.contains(want), "{label}: {}", err.1);
        }
        cleanup(&st);
    }

    #[tokio::test]
    async fn receive_enforces_the_size_cap_while_streaming() {
        let st = state();
        let v = Some(volunteer(&st, "tester").id);
        let zip = zip_bytes(&[("a.prt", &[b'x'; 5000])]);
        let err = refused(
            &st,
            &[("bundle", Some("a.zip"), zip.clone())],
            v,
            zip.len() - 1,
        )
        .await;
        assert_eq!(err.0, StatusCode::PAYLOAD_TOO_LARGE);
        // Exactly the cap is fine.
        receive(
            &st,
            multipart(&[("bundle", Some("a.zip"), zip.clone())]).await,
            v,
            zip.len(),
        )
        .await
        .unwrap();
        cleanup(&st);
    }

    #[tokio::test]
    async fn receive_for_the_bot_needs_a_known_discord_owner() {
        let st = state();
        let v = volunteer(&st, "tester");
        st.conn()
            .unwrap()
            .execute(
                "UPDATE volunteers SET discord_user_id='12345678901234567' WHERE id=?1",
                [v.id],
            )
            .unwrap();
        let id = |s: &str| ("discord_user_id", None, s.as_bytes().to_vec());
        for (label, extra, want) in [
            ("missing", vec![], "Invalid Discord user id"),
            ("short", vec![id("123")], "Invalid Discord user id"),
            (
                "letters",
                vec![id("1234567890123456a")],
                "Invalid Discord user id",
            ),
            (
                "repeat",
                vec![id("12345678901234567"), id("12345678901234567")],
                "Unexpected",
            ),
            (
                "unknown",
                vec![id("99999999999999999")],
                "Match this Discord user",
            ),
        ] {
            let mut parts = vec![zip_part("a.zip")];
            parts.extend(extra);
            let err = refused(&st, &parts, None, MAX_BUNDLE_BYTES).await;
            assert!(err.1.contains(want), "{label}: {}", err.1);
        }
        let mut parts = vec![zip_part("a.zip"), id("12345678901234567")];
        let stored = receive(&st, multipart(&parts).await, None, MAX_BUNDLE_BYTES)
            .await
            .unwrap();
        let owner: i64 = st
            .conn()
            .unwrap()
            .query_row(
                "SELECT volunteer_id FROM bundles WHERE id=?1",
                [stored],
                |r| r.get(0),
            )
            .unwrap();
        assert_eq!(owner, v.id);
        // The id may come before the file, too.
        parts.reverse();
        receive(&st, multipart(&parts).await, None, MAX_BUNDLE_BYTES)
            .await
            .unwrap();
        cleanup(&st);
    }

    #[tokio::test]
    async fn pace_upload_delivers_the_whole_body() {
        use tower::ServiceExt;
        let app = Router::new()
            .route(
                "/",
                post(|b: axum::body::Bytes| async move { b.len().to_string() }),
            )
            .layer(axum::middleware::from_fn(pace_upload));
        let chunks: Vec<Result<Vec<u8>, std::io::Error>> =
            (0..40).map(|_| Ok(vec![1u8; 1000])).collect();
        let req = axum::http::Request::post("/")
            .body(axum::body::Body::from_stream(futures_util::stream::iter(
                chunks,
            )))
            .unwrap();
        let res = app.oneshot(req).await.unwrap();
        let body = axum::body::to_bytes(res.into_body(), usize::MAX)
            .await
            .unwrap();
        assert_eq!(&body[..], b"40000");
    }

    #[tokio::test]
    async fn bundle_routes_refuse_bad_tokens_and_hostile_bodies() {
        use tower::ServiceExt;
        let st = state();
        let v = volunteer(&st, "tester");
        let send = |path: String, ctype: &str, body: Vec<u8>| {
            let req = axum::http::Request::post(path)
                .header(header::CONTENT_TYPE, ctype.to_string())
                .body(axum::body::Body::from(body))
                .unwrap();
            crate::web::router(st.clone()).oneshot(req)
        };
        let mut body =
            b"--b\r\nContent-Disposition: form-data; name=\"bundle\"; filename=\"a.zip\"\r\n\r\n"
                .to_vec();
        body.extend(zip_bytes(&[("a.prt", b"x")]));
        body.extend(b"\r\n--b--\r\n");
        let multi = "multipart/form-data; boundary=b";
        let path = format!("/v/{}/files/bundle", v.token);
        let unknown = send("/v/nobody/files/bundle".into(), multi, body.clone())
            .await
            .unwrap();
        assert!(!unknown.status().is_success() && !unknown.status().is_redirection());
        let plain = send(path.clone(), "text/plain", body.clone())
            .await
            .unwrap();
        assert_eq!(plain.status(), StatusCode::BAD_REQUEST);
        let junk = send(path.clone(), multi, b"not multipart".to_vec())
            .await
            .unwrap();
        assert_eq!(junk.status(), StatusCode::BAD_REQUEST);
        let exe = send(
            path,
            multi,
            String::from_utf8_lossy(&body)
                .replace("a.zip", "a.exe")
                .into_bytes(),
        )
        .await
        .unwrap();
        assert_eq!(exe.status(), StatusCode::BAD_REQUEST);
        // The bot route is closed without its token.
        let bot = send("/api/bot/pairs/bundle".into(), multi, body)
            .await
            .unwrap();
        assert!(!bot.status().is_success());
        assert_eq!(count(&st), 0);
        cleanup(&st);
    }

    fn insert_bundle(st: &AppState, vid: i64, id: i64, name: &str, summary: &str, status: &str) {
        st.conn().unwrap().execute(
            "INSERT INTO bundles(id,volunteer_id,original_name,size,sha256,created,status,summary,note) VALUES(?1,?2,?3,1,'x',?4,?5,?6,'<script>n</script>')",
            rusqlite::params![id, vid, name, db::now(), status, summary],
        ).unwrap();
        std::fs::create_dir_all(root(st, id).join("files")).unwrap();
    }
    async fn fetch(
        st: &AppState,
        id: i64,
        file: &str,
        v: Option<&db::Volunteer>,
    ) -> Result<(StatusCode, HeaderMap, Vec<u8>), StatusCode> {
        match download(st, id, file, v).await {
            Ok(res) => {
                let (parts, body) = res.into_parts();
                Ok((
                    parts.status,
                    parts.headers,
                    axum::body::to_bytes(body, usize::MAX)
                        .await
                        .unwrap()
                        .to_vec(),
                ))
            }
            Err(e) => Err(e.0),
        }
    }

    #[tokio::test]
    async fn download_serves_only_what_the_caller_owns_and_the_summary_lists() {
        let st = state();
        let (a, b) = (volunteer(&st, "owner"), volunteer(&st, "other"));
        let summary = r#"{"files":[{"name":"dir\\evil name<1>.prt","reason":"kept"},{"name":"run.exe","reason":"blocked: program or script"},{"name":"gone.prt","reason":"kept"}]}"#;
        insert_bundle(&st, a.id, 1, "my \"zip\"\r\n.zip", summary, "done");
        std::fs::write(root(&st, 1).join("bundle.zip"), b"ZIPBYTES").unwrap();
        std::fs::write(root(&st, 1).join("files/0"), b"member").unwrap();
        std::fs::write(root(&st, 1).join("files/1"), b"MZ").unwrap();
        let (status, headers, body) = fetch(&st, 1, "zip", Some(&a)).await.unwrap();
        assert_eq!(
            (status, body.as_slice()),
            (StatusCode::OK, &b"ZIPBYTES"[..])
        );
        let disposition = headers[header::CONTENT_DISPOSITION].to_str().unwrap();
        assert_eq!(
            disposition,
            "attachment; filename=\"bundle-1-my__zip___.zip\""
        );
        assert_eq!(headers[header::X_CONTENT_TYPE_OPTIONS], "nosniff");
        let (_, headers, body) = fetch(&st, 1, "0", None).await.unwrap();
        assert_eq!(body, b"member");
        assert_eq!(
            headers[header::CONTENT_DISPOSITION].to_str().unwrap(),
            "attachment; filename=\"bundle-1-evil_name_1_.prt\""
        );
        // Someone else's bundle, unknown ids, bad indexes, blocked and missing members: all 404.
        for (id, file, who) in [
            (1, "zip", Some(&b)),
            (1, "0", Some(&b)),
            (2, "zip", None),
            (-1, "zip", None),
            (1, "abc", None),
            (1, "-1", None),
            (1, "", None),
            (1, "../zip", None),
            (1, "0/../1", None),
            (1, "99999999999999999999999", None),
            (1, "3", None),
            (1, "1", None),
            (1, "2", None),
            (1, "ZIP", None),
        ] {
            assert_eq!(
                fetch(&st, id, file, who).await.err(),
                Some(StatusCode::NOT_FOUND),
                "{id} {file}"
            );
        }
        // A damaged summary hides members but not the original zip.
        insert_bundle(&st, a.id, 3, "x.zip", "not json", "failed");
        std::fs::write(root(&st, 3).join("bundle.zip"), b"Z").unwrap();
        assert_eq!(
            fetch(&st, 3, "0", None).await.err(),
            Some(StatusCode::NOT_FOUND)
        );
        assert!(fetch(&st, 3, "zip", None).await.is_ok());
        cleanup(&st);
    }

    #[test]
    fn html_escapes_names_and_lists_only_the_viewers_bundles() {
        let st = state();
        let (a, b) = (volunteer(&st, "owner"), volunteer(&st, "other"));
        let summary = r#"{"error":"<b>bad</b>","paired":[{"pair_id":5,"files":["<i>x</i>"]}],"files":[{"name":"<img src=x onerror=1>.prt","reason":"<u>r</u>"}]}"#;
        insert_bundle(
            &st,
            a.id,
            1,
            "<script>alert(1)</script>.zip",
            summary,
            "failed",
        );
        let c = st.conn().unwrap();
        let all = html(&st, &c, None).unwrap();
        for raw in ["<script>", "<img", "<b>", "<i>", "<u>"] {
            assert!(!all.contains(raw), "{raw} in {all}");
        }
        assert!(all.contains("&lt;script&gt;"));
        assert!(all.contains("Paired sets: 1"));
        assert!(html(&st, &c, Some(&a)).unwrap().contains("Bundle 1"));
        assert!(!html(&st, &c, Some(&b)).unwrap().contains("Bundle 1"));
        c.execute("UPDATE bundles SET summary='garbage'", [])
            .unwrap();
        assert!(html(&st, &c, None).unwrap().contains("Bundle 1"));
        drop(c);
        cleanup(&st);
    }

    #[test]
    fn process_fails_a_damaged_zip_cleanly_and_keeps_the_original() {
        let st = state();
        let v = volunteer(&st, "owner");
        insert_bundle(&st, v.id, 1, "bad.zip", "{}", "unpacking");
        std::fs::write(root(&st, 1).join("bundle.zip"), b"PK\x03\x04 garbage").unwrap();
        assert!(process(&st, 1).is_err());
        let (status, extracted, summary, claimed): (String, i64, String, Option<i64>) = st
            .conn()
            .unwrap()
            .query_row(
                "SELECT status,extracted_size,summary,claimed_at FROM bundles WHERE id=1",
                [],
                |r| Ok((r.get(0)?, r.get(1)?, r.get(2)?, r.get(3)?)),
            )
            .unwrap();
        assert_eq!((status.as_str(), extracted, claimed), ("failed", 0, None));
        let summary: Value = serde_json::from_str(&summary).unwrap();
        assert!(summary["error"].as_str().unwrap().contains("end directory"));
        assert_eq!(
            std::fs::read(root(&st, 1).join("bundle.zip")).unwrap(),
            b"PK\x03\x04 garbage"
        );
        // A finished bundle is not touched again.
        assert!(process(&st, 1).is_ok());
        assert_eq!(count(&st), 1);
        // A bundle whose folder is gone is an error, not a panic.
        assert!(process(&st, 77).is_err());
        cleanup(&st);
    }

    #[test]
    fn process_refuses_an_unsafe_zip_and_releases_the_reservation() {
        let st = state();
        let v = volunteer(&st, "owner");
        insert_bundle(&st, v.id, 1, "evil.zip", "{}", "unpacking");
        std::fs::write(
            root(&st, 1).join("bundle.zip"),
            zip_bytes(&[("../evil.prt", b"x")]),
        )
        .unwrap();
        let err = process(&st, 1).err().unwrap();
        assert!(err.1.contains("Unsafe"), "{}", err.1);
        let (status, extracted): (String, i64) = st
            .conn()
            .unwrap()
            .query_row(
                "SELECT status,extracted_size FROM bundles WHERE id=1",
                [],
                |r| Ok((r.get(0)?, r.get(1)?)),
            )
            .unwrap();
        assert_eq!((status.as_str(), extracted), ("failed", 0));
        assert!(!root(&st, 1).join("files").exists());
        cleanup(&st);
    }

    #[tokio::test]
    async fn recover_restarts_stale_unpacking_bundles_only() {
        let st = state();
        let v = volunteer(&st, "owner");
        insert_bundle(&st, v.id, 1, "stale.zip", "{}", "unpacking");
        insert_bundle(&st, v.id, 2, "done.zip", "{}", "done");
        for id in [1, 2] {
            std::fs::write(root(&st, id).join("bundle.zip"), b"PK\x03\x04 junk").unwrap();
        }
        st.conn()
            .unwrap()
            .execute(
                "UPDATE bundles SET claimed_at=?1 WHERE id=1",
                [db::now() - LEASE_SECONDS - 5],
            )
            .unwrap();
        recover(st.clone()).unwrap();
        for _ in 0..6000 {
            let s: String = st
                .conn()
                .unwrap()
                .query_row("SELECT status FROM bundles WHERE id=1", [], |r| r.get(0))
                .unwrap();
            if s != "unpacking" {
                break;
            }
            tokio::time::sleep(std::time::Duration::from_millis(20)).await;
        }
        let status = |id: i64| -> String {
            st.conn()
                .unwrap()
                .query_row("SELECT status FROM bundles WHERE id=?1", [id], |r| r.get(0))
                .unwrap()
        };
        assert_eq!(status(1), "failed");
        assert_eq!(status(2), "done");
        cleanup(&st);
    }
}
