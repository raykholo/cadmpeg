//! Public, externally published assets; never expose any other part of FH_DATA.

use super::{header, IntoResponse, Path, Response, St, State, StatusCode};

pub(super) async fn index(State(st): St) -> Result<Response, StatusCode> {
    serve(&st.data_dir, "index.html").await
}

pub(super) async fn file(State(st): St, Path(path): Path<String>) -> Result<Response, StatusCode> {
    // `<dir>/` serves `<dir>/index.html`. The joined path goes through the same checks as any file
    // (dot and empty segments, extension allowlist, canonical path inside the root, regular file),
    // so a symlinked or escaping folder still gives 404.
    if let Some(dir) = path.strip_suffix('/') {
        return serve(&st.data_dir, &format!("{dir}/index.html")).await;
    }
    match serve(&st.data_dir, &path).await {
        Err(StatusCode::NOT_FOUND) => {
            // `<dir>` without the slash redirects to `<dir>/` (so relative links resolve), but only
            // when that folder's index page would actually be served.
            if serve(&st.data_dir, &format!("{path}/index.html"))
                .await
                .is_ok()
            {
                let location = format!("/scoreboard/{path}/");
                if let Ok(value) = location.parse::<header::HeaderValue>() {
                    return Ok(
                        (StatusCode::PERMANENT_REDIRECT, [(header::LOCATION, value)])
                            .into_response(),
                    );
                }
            }
            Err(StatusCode::NOT_FOUND)
        }
        other => other,
    }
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
        // Released CC0 recipe files (listed in public-files.json): any extension, one level under files/, as a download.
        _ if is_released_file(path) => "application/octet-stream",
        _ => return Err(StatusCode::NOT_FOUND),
    };
    let download = is_released_file(path);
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
    let mut response = (
        [
            (header::CONTENT_TYPE, content_type),
            (header::CACHE_CONTROL, "public, max-age=300"),
        ],
        bytes,
    )
        .into_response();
    if download {
        // The name was checked by is_released_file: ASCII letters, digits and ._-() only, so it is safe in a header.
        let name = path.trim_start_matches("files/");
        if let Ok(value) = format!("attachment; filename=\"{name}\"").parse() {
            response
                .headers_mut()
                .insert(header::CONTENT_DISPOSITION, value);
        }
        response.headers_mut().insert(
            header::X_CONTENT_TYPE_OPTIONS,
            header::HeaderValue::from_static("nosniff"),
        );
    }
    Ok(response)
}

/// `files/<name>` with a plain file name: no further directories, no hidden files, and only ASCII letters, digits,
/// spaces and `._-()&` (the published names). Anything else is not a released file.
pub(super) fn is_released_file(path: &str) -> bool {
    let Some(name) = path.strip_prefix("files/") else {
        return false;
    };
    !name.is_empty()
        && !name.starts_with('.')
        && name.len() <= 200
        && name
            .chars()
            .all(|c| c.is_ascii_alphanumeric() || " ._-()&".contains(c))
}

#[cfg(test)]
mod tests {
    use super::is_released_file;

    #[test]
    fn only_plain_names_under_files_are_downloads() {
        assert!(is_released_file("files/solidworks-2023_A01a.sldasm"));
        assert!(is_released_file("files/a (v2).f3d"));
        for bad in [
            "files/",
            "files/.secret",
            "files/a/b.f3d",
            "files/a\"b.f3d",
            "files/a\nb",
            "other/a.f3d",
            "a.f3d",
        ] {
            assert!(!is_released_file(bad), "{bad:?}");
        }
    }
}
