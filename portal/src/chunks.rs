//! Transport-only chunking: replay the verified multipart stream through the ordinary route.
//! State lives on shared disk so either portal instance can receive the next part.
use crate::web::AppState;
use axum::{
    body::{to_bytes, Body},
    extract::{Request, State},
    http::{header, HeaderValue, Method, StatusCode},
    middleware::Next,
    response::{IntoResponse, Response},
    Json,
};
use serde::{Deserialize, Serialize};
use sha2::{Digest, Sha256};
use std::sync::Arc;
use std::{io, os::fd::AsRawFd, path::PathBuf};
use tokio::io::{AsyncReadExt, AsyncSeekExt, AsyncWriteExt};

pub const PART_BYTES: usize = 64 * 1024 * 1024;
const OVERHEAD: usize = 16384;

#[derive(Serialize, Deserialize)]
struct Assembly {
    id: String,
    path: String,
    content_type: String,
    total: usize,
    size: usize,
    next: usize,
    bytes: usize,
}

// The file descriptor holds a cross-process lock, including while we await a body.
struct Lock(std::fs::File);
impl Lock {
    fn acquire(path: PathBuf) -> Result<Self, ChunkError> {
        let f = std::fs::OpenOptions::new()
            .create(true)
            .truncate(false)
            .write(true)
            .open(path)
            .map_err(internal)?;
        if unsafe { libc::flock(f.as_raw_fd(), libc::LOCK_EX | libc::LOCK_NB) } != 0 {
            return Err("Another part is being received. Retry this upload.".into());
        }
        Ok(Self(f))
    }
}
impl Drop for Lock {
    fn drop(&mut self) {
        unsafe {
            libc::flock(self.0.as_raw_fd(), libc::LOCK_UN);
        }
    }
}
struct Replay {
    file: tokio::fs::File,
    path: PathBuf,
    _lock: Lock,
}
impl Drop for Replay {
    fn drop(&mut self) {
        let _ = std::fs::remove_file(&self.path);
    }
}
struct ChunkError(StatusCode, String);
impl From<String> for ChunkError {
    fn from(message: String) -> Self {
        Self(StatusCode::BAD_REQUEST, message)
    }
}
impl From<&str> for ChunkError {
    fn from(message: &str) -> Self {
        message.to_string().into()
    }
}
impl IntoResponse for ChunkError {
    fn into_response(self) -> Response {
        (self.0, Json(serde_json::json!({"error": self.1}))).into_response()
    }
}
fn internal(error: impl ToString) -> ChunkError {
    ChunkError(StatusCode::INTERNAL_SERVER_ERROR, error.to_string())
}
fn text<'a>(req: &'a Request, name: &str) -> Result<&'a str, ChunkError> {
    req.headers()
        .get(name)
        .and_then(|s| s.to_str().ok())
        .ok_or_else(|| format!("Missing {name}").into())
}
fn number(req: &Request, name: &str) -> Result<usize, ChunkError> {
    text(req, name)?
        .parse()
        .map_err(|_| format!("Invalid {name}").into())
}

pub async fn receive(State(st): State<Arc<AppState>>, req: Request, next: Next) -> Response {
    if req.method() != Method::POST {
        return next.run(req).await;
    }
    let Some(path) = req.uri().path().strip_suffix("/part") else {
        return next.run(req).await;
    };
    let response = match authorize(&st, path) {
        Ok((owner, cap)) => match assemble(&st, req, owner, cap).await {
            Ok(Some(req)) => next.run(req).await,
            Ok(None) => Json(serde_json::json!({"ok": true, "partial": true})).into_response(),
            Err(e) => e.into_response(),
        },
        Err(response) => response,
    };
    let mut response = response;
    response
        .headers_mut()
        .insert(header::CACHE_CONTROL, HeaderValue::from_static("no-store"));
    response.headers_mut().insert(
        header::REFERRER_POLICY,
        HeaderValue::from_static("no-referrer"),
    );
    response
        .headers_mut()
        .insert("x-robots-tag", HeaderValue::from_static("noindex"));
    response
}

fn authorize(st: &AppState, path: &str) -> Result<(String, usize), Response> {
    let segments: Vec<_> = path.trim_start_matches('/').split('/').collect();
    let result = match segments.as_slice() {
        ["u", token, kind @ ("files" | "bundle")] => {
            let id = crate::pairs::chunk_link(st, token).map_err(IntoResponse::into_response)?;
            (
                format!("u{id}"),
                if *kind == "bundle" {
                    1536 * 1024 * 1024 + OVERHEAD
                } else {
                    640 * 1024 * 1024
                },
            )
        }
        ["v", token, "files"] | ["v", token, "files", "bundle"] => {
            let v = st.volunteer(token).map_err(IntoResponse::into_response)?;
            (
                format!("v{}", v.id),
                if segments.len() == 4 {
                    1536 * 1024 * 1024 + OVERHEAD
                } else {
                    640 * 1024 * 1024
                },
            )
        }
        ["v", token, "step", _, "upload"] => {
            let v = st.volunteer(token).map_err(IntoResponse::into_response)?;
            (
                format!("v{}", v.id),
                crate::web::MAX_CAD_BYTES + 1024 * 1024,
            )
        }
        _ => return Err(StatusCode::NOT_FOUND.into_response()),
    };
    Ok(result)
}

async fn assemble(
    st: &AppState,
    req: Request,
    owner: String,
    cap: usize,
) -> Result<Option<Request>, ChunkError> {
    let path = req
        .uri()
        .path()
        .strip_suffix("/part")
        .ok_or_else(|| ChunkError(StatusCode::NOT_FOUND, "Unknown upload path".into()))?
        .to_string();
    let id = text(&req, "x-upload-id")?.to_string();
    let index = number(&req, "x-upload-index")?;
    let total = number(&req, "x-upload-total")?;
    let size = number(&req, "x-upload-size")?;
    let sha = text(&req, "x-upload-sha256")?.to_string();
    let content_type = text(&req, "content-type")?.to_string();
    if id.len() != 36
        || !id.bytes().all(|c| c.is_ascii_hexdigit() || c == b'-')
        || total == 0
        || total > 128
        || index >= total
        || size == 0
        || size > cap
        || sha.len() != 64
        || !sha.bytes().all(|c| c.is_ascii_hexdigit())
        || !content_type.starts_with("multipart/form-data; boundary=")
        || content_type.len() > 256
    {
        return Err("Invalid chunk metadata or upload too large".into());
    }
    let dir = st.data_dir.join("chunks");
    tokio::fs::create_dir_all(&dir).await.map_err(internal)?;
    let lock = Lock::acquire(dir.join(format!("{owner}.lock")))?;
    // One bounded assembly per identity. Check expiry again under the identity's lock
    // so cleanup cannot race a part received by the other server instance.
    for entry in std::fs::read_dir(&dir).map_err(internal)?.flatten() {
        let p = entry.path();
        if p.extension().is_some_and(|e| e == "body") {
            if let Some(stem) = p.file_stem().and_then(|s| s.to_str()) {
                let other_lock = if stem == owner {
                    None
                } else {
                    match Lock::acquire(dir.join(format!("{stem}.lock"))) {
                        Ok(lock) => Some(lock),
                        Err(_) => continue,
                    }
                };
                if p.metadata()
                    .ok()
                    .and_then(|m| m.modified().ok())
                    .and_then(|t| t.elapsed().ok())
                    .is_some_and(|age| age.as_secs() > 3600)
                {
                    let _ = std::fs::remove_file(&p);
                    let _ = std::fs::remove_file(p.with_extension("json"));
                }
                drop(other_lock);
            }
        }
    }
    let metadata = dir.join(format!("{owner}.json"));
    let body_path = dir.join(format!("{owner}.body"));
    let mut state = if index == 0 {
        if let Ok(bytes) = tokio::fs::read(&metadata).await {
            if serde_json::from_slice::<Assembly>(&bytes).is_ok_and(|s| s.id == id) {
                return Err("Parts must arrive in order. Start a new upload to retry.".into());
            }
        }
        Assembly {
            id,
            path: path.clone(),
            content_type: content_type.clone(),
            total,
            size,
            next: 0,
            bytes: 0,
        }
    } else {
        let bytes = tokio::fs::read(&metadata)
            .await
            .map_err(|_| "Send the first part again.")?;
        let state: Assembly =
            serde_json::from_slice(&bytes).map_err(|_| "Invalid assembly state")?;
        if state.id != id
            || state.path != path
            || state.content_type != content_type
            || state.total != total
            || state.size != size
            || state.next != index
        {
            return Err("Parts must arrive in order with the same upload metadata.".into());
        }
        state
    };
    let (mut parts, body) = req.into_parts();
    let bytes = to_bytes(body, PART_BYTES)
        .await
        .map_err(|_| "Part exceeds 64 MiB or could not be read.")?;
    if bytes.is_empty() || state.bytes + bytes.len() > size || state.bytes + bytes.len() > cap {
        return Err("Part exceeds the declared upload size.".into());
    }
    if crate::web::hex(&Sha256::digest(&bytes)) != sha.to_ascii_lowercase() {
        return Err("Part SHA-256 mismatch. Retry the upload.".into());
    }
    if index + 1 == total && state.bytes + bytes.len() != size {
        return Err("Assembled size does not match the declared size.".into());
    }
    let mut file = tokio::fs::OpenOptions::new()
        .create(true)
        .truncate(false)
        .read(true)
        .write(true)
        .open(&body_path)
        .await
        .map_err(internal)?;
    // Roll back a write interrupted before its metadata was committed.
    file.set_len(state.bytes as u64).await.map_err(internal)?;
    file.seek(io::SeekFrom::Start(state.bytes as u64))
        .await
        .map_err(internal)?;
    file.write_all(&bytes).await.map_err(internal)?;
    file.flush().await.map_err(internal)?;
    state.bytes += bytes.len();
    state.next += 1;
    if state.next < total {
        let temp = metadata.with_extension("new");
        let encoded = serde_json::to_vec(&state).map_err(internal)?;
        tokio::fs::write(&temp, encoded).await.map_err(internal)?;
        tokio::fs::rename(temp, metadata).await.map_err(internal)?;
        return Ok(None);
    }
    let _ = tokio::fs::remove_file(metadata).await;
    file.seek(io::SeekFrom::Start(0)).await.map_err(internal)?;
    let replay = Replay {
        file,
        path: body_path,
        _lock: lock,
    };
    let stream = futures_util::stream::try_unfold(replay, |mut replay| async move {
        let mut buf = vec![0; 64 * 1024];
        let n = replay.file.read(&mut buf).await?;
        if n == 0 {
            return Ok::<_, io::Error>(None);
        }
        buf.truncate(n);
        Ok(Some((buf, replay)))
    });
    parts.uri = path.parse().map_err(|_| "Invalid upload path")?;
    parts.headers.insert(
        header::CONTENT_LENGTH,
        HeaderValue::from_str(&size.to_string()).map_err(internal)?,
    );
    Ok(Some(Request::from_parts(parts, Body::from_stream(stream))))
}
