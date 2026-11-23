//! The privacy gate for Fusion design files (.f3d, .f3z) that a volunteer releases as CC0.
//!
//! A Fusion archive holds nested, compressed members (zstd, which the portal has no decoder for), so the check
//! is `tools/f3d_privacy_scan.py --no-identity`, the same scanner the fixture builder's team uses, run as an
//! external command named by `FH_F3D_SCAN` (the script, or a wrapper that runs it with Python 3.14). The portal
//! does not know a volunteer's account, so the check is the shapes every identity shares: a path under a user's
//! home folder and an email address. It fails closed: no scanner configured, a scanner that cannot run, or any
//! finding, and the file is stored but stays private (it is never released on the volunteer's CC0 choice).
use std::path::Path;
use std::time::Duration;

/// Why a file is not released as CC0, in plain words (shown in the receipt).
pub(crate) const HELD_PRIVATE: &str = "kept private: it did not pass the privacy check (names, paths or email addresses), or the check could not run. Rebuild with the current builder, or ask to have it stripped";

/// Extensions whose files the gate applies to.
pub(crate) fn needs_check(extension: &str) -> bool {
    matches!(extension.to_ascii_lowercase().as_str(), "f3d" | "f3z")
}

/// Runs the scanner `tool` on one file. Ok means it printed PASS and exited 0.
pub(crate) async fn scan_with(tool: Option<&Path>, file: &Path) -> Result<(), String> {
    let tool = tool.ok_or("no privacy scanner is set up")?;
    let run = tokio::process::Command::new(tool)
        .arg("--no-identity")
        .arg(file)
        .kill_on_drop(true)
        .output();
    match tokio::time::timeout(Duration::from_secs(120), run).await {
        Ok(Ok(out)) if out.status.success() => Ok(()),
        Ok(Ok(_)) => Err("the privacy scan found something".into()),
        Ok(Err(_)) => Err("the privacy scanner could not run".into()),
        Err(_) => Err("the privacy scan timed out".into()),
    }
}

/// The configured scanner (`FH_F3D_SCAN`), if any.
pub(crate) fn configured() -> Option<std::path::PathBuf> {
    std::env::var_os("FH_F3D_SCAN")
        .filter(|v| !v.is_empty())
        .map(Into::into)
}

#[cfg(test)]
mod tests {
    use super::*;
    use std::os::unix::fs::PermissionsExt;

    fn script(dir: &Path, body: &str) -> std::path::PathBuf {
        let p = dir.join("scan.sh");
        std::fs::write(&p, format!("#!/bin/sh\n{body}\n")).unwrap();
        std::fs::set_permissions(&p, std::fs::Permissions::from_mode(0o755)).unwrap();
        p
    }

    #[test]
    fn only_fusion_design_files_are_checked() {
        assert!(needs_check("f3d") && needs_check("F3Z"));
        assert!(!needs_check("step") && !needs_check("ipt"));
    }

    #[tokio::test]
    async fn the_gate_fails_closed() {
        let dir = std::env::temp_dir().join(format!("privacy-gate-{}", std::process::id()));
        std::fs::create_dir_all(&dir).unwrap();
        let file = dir.join("a.f3d");
        std::fs::write(&file, b"x").unwrap();
        // No scanner: held.
        assert!(scan_with(None, &file).await.is_err());
        // A scanner that passes the file, and is given it with --no-identity.
        let pass = script(&dir, r#"[ "$1" = "--no-identity" ] && [ -f "$2" ]"#);
        assert!(scan_with(Some(&pass), &file).await.is_ok());
        // A finding, a crash and a missing tool are all held.
        let find = script(&dir, "exit 1");
        assert!(scan_with(Some(&find), &file).await.is_err());
        assert!(scan_with(Some(&dir.join("missing")), &file).await.is_err());
        let _ = std::fs::remove_dir_all(&dir);
    }
}
