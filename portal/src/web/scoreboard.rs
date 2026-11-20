//! Public, externally published assets; never expose any other part of FH_DATA.

use super::{header, IntoResponse, Path, Response, St, State, StatusCode};

pub(super) async fn index(State(st): St) -> Result<Response, StatusCode> {
    serve(&st.data_dir, "index.html").await
}

pub(super) async fn file(State(st): St, Path(path): Path<String>) -> Result<Response, StatusCode> {
    serve(&st.data_dir, &path).await
}

async fn serve(data: &std::path::Path, path: &str) -> Result<Response, StatusCode> {
    // Validate the decoded URL path before joining it. Reject dot segments explicitly:
    // Path::components normalizes away interior `.` segments.
    if path
        .split('/')
        .any(|p| p.is_empty() || p == "." || p == "..")
        || path.contains('\\')
        || path.contains('\0')
    {
        return Err(StatusCode::NOT_FOUND);
    }
    let content_type = match std::path::Path::new(path)
        .extension()
        .and_then(|e| e.to_str())
    {
        Some("html") => "text/html; charset=utf-8",
        Some("png") => "image/png",
        Some("json") => "application/json",
        Some("css") => "text/css; charset=utf-8",
        _ => return Err(StatusCode::NOT_FOUND),
    };
    let root = data.join("scoreboard");
    // The publication directory itself must be a directory, not a symlink to private data.
    let meta = tokio::fs::symlink_metadata(&root)
        .await
        .map_err(|_| StatusCode::NOT_FOUND)?;
    if !meta.is_dir() {
        return Err(StatusCode::NOT_FOUND);
    }
    let root = tokio::fs::canonicalize(root)
        .await
        .map_err(|_| StatusCode::NOT_FOUND)?;
    let file = tokio::fs::canonicalize(root.join(path))
        .await
        .map_err(|_| StatusCode::NOT_FOUND)?;
    if !file.starts_with(&root)
        || !tokio::fs::metadata(&file)
            .await
            .map_err(|_| StatusCode::NOT_FOUND)?
            .is_file()
    {
        return Err(StatusCode::NOT_FOUND);
    }
    let bytes = tokio::fs::read(file)
        .await
        .map_err(|_| StatusCode::NOT_FOUND)?;
    Ok((
        [
            (header::CONTENT_TYPE, content_type),
            (header::CACHE_CONTROL, "public, max-age=300"),
        ],
        bytes,
    )
        .into_response())
}
