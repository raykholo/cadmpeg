//! Admission checks run before polling an upload body.
use super::*;

pub(super) fn available(path: &std::path::Path) -> std::io::Result<u64> {
    use std::os::unix::ffi::OsStrExt;
    let path = std::ffi::CString::new(path.as_os_str().as_bytes())
        .map_err(|_| std::io::Error::other("Invalid upload volume path"))?;
    let mut stat = std::mem::MaybeUninit::<libc::statvfs>::uninit();
    // SAFETY: path is NUL-terminated; stat points to writable storage.
    if unsafe { libc::statvfs(path.as_ptr(), stat.as_mut_ptr()) } != 0 {
        return Err(std::io::Error::last_os_error());
    }
    // SAFETY: successful statvfs initialized stat.
    let stat = unsafe { stat.assume_init() };
    Ok(stat.f_bavail.saturating_mul(stat.f_frsize))
}
pub(crate) fn check(free: u64, length: u64, used: u64) -> Result<(), Error> {
    if free < 5_000_000_000u64.max(length.saturating_mul(2)) {
        return Err(Error(StatusCode::INSUFFICIENT_STORAGE, "Uploads are paused because the upload disk is low on free space. Please try again later.".into()));
    }
    if length > MAX_PAIR_BYTES as u64 {
        return Err(Error(
            StatusCode::PAYLOAD_TOO_LARGE,
            "The upload exceeds the 500 MB request limit.".into(),
        ));
    }
    if length > (MAX_BYTES_PER_VOLUNTEER as u64).saturating_sub(used) {
        return Err(Error(
            StatusCode::PAYLOAD_TOO_LARGE,
            "This upload would exceed your remaining 5 GB storage allowance.".into(),
        ));
    }
    Ok(())
}
pub(super) fn preflight(st: &AppState, headers: &HeaderMap, discord: &str) -> Result<(), Error> {
    let length = headers
        .get(header::CONTENT_LENGTH)
        .map(|v| {
            v.to_str()
                .ok()
                .and_then(|s| s.parse::<u64>().ok())
                .ok_or_else(|| bad("Invalid Content-Length."))
        })
        .transpose()?
        .unwrap_or(0);
    let used: i64 = st
        .conn()?
        .query_row(
            "SELECT COALESCE((SELECT bytes_used FROM discord_storage WHERE discord_user_id=?1),0)",
            [discord],
            |r| r.get(0),
        )
        .map_err(sql)?;
    let free = (|| -> std::io::Result<u64> {
        let mut free = available(&st.data_dir)?;
        for name in ["pairs", "bundles", "chunks"] {
            let path = st.data_dir.join(name);
            if path.try_exists()? {
                free = free.min(available(&path)?);
            }
        }
        Ok(free)
    })().map_err(|_| Error(StatusCode::SERVICE_UNAVAILABLE, "Uploads are paused because the upload disk could not be checked. Please try again later.".into()))?;
    check(free, length, used.max(0) as u64)
}
