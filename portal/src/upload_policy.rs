//! Upload policy shared by every intake path. The browser mirrors extension and header checks.
pub const BLOCKED_EXTENSIONS: &[&str] = &[
    "exe", "dll", "msi", "com", "scr", "bat", "cmd", "ps1", "vbs", "js", "jse", "wsf", "hta",
    "lnk", "app", "dmg", "pkg", "command", "sh", "run", "appimage", "deb", "rpm", "apk", "jar",
    "py", "pyw", "reg", "msp", "msix", "appx", "cpl", "pif", "scpt", "so", "dylib",
];

pub fn gltf_buffer(name: &str, companions: &[&str]) -> bool {
    let lower = name.to_lowercase();
    let Some(stem) = lower.strip_suffix(".bin") else {
        return false;
    };
    let gltf = format!("{stem}.gltf");
    companions.iter().any(|n| n.to_lowercase() == gltf)
}

pub fn blocked(name: &str, head: &[u8], companions: &[&str]) -> bool {
    let lower = name.to_lowercase();
    let ext = lower.rsplit_once('.').map_or("", |(_, ext)| ext);
    BLOCKED_EXTENSIONS.contains(&ext)
        || (ext == "bin" && !gltf_buffer(name, companions))
        || head.starts_with(b"MZ")
        || head.starts_with(b"\x7fELF")
        || head.starts_with(b"#!")
        || [
            b"\xfe\xed\xfa\xce",
            b"\xfe\xed\xfa\xcf",
            b"\xce\xfa\xed\xfe",
            b"\xcf\xfa\xed\xfe",
            b"\xca\xfe\xba\xbe",
            b"\xbe\xba\xfe\xca",
            b"\xca\xfe\xba\xbf",
            b"\xbf\xba\xfe\xca",
        ]
        .iter()
        .any(|magic| head.starts_with(*magic))
    // CA FE BA BE is refused for both fat Mach-O (count < 30) and Java classes.
}

pub fn message(name: &str) -> String {
    format!("Programs and scripts can't be sent ({name}). Send the CAD file itself.")
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn extensions_signatures_and_buffer_exception() {
        let js = include_str!("pairs/send_page.js");
        let mirror = js
            .split("const blockedExtensions = new Set('")
            .nth(1)
            .unwrap()
            .split('\'')
            .next()
            .unwrap()
            .split_whitespace()
            .collect::<Vec<_>>();
        assert_eq!(mirror, BLOCKED_EXTENSIONS);
        for ext in BLOCKED_EXTENSIONS {
            assert!(blocked(
                &format!("test.{}", ext.to_uppercase()),
                b"data",
                &[]
            ));
        }
        assert!(blocked("mesh.bin", b"data", &[]));
        assert!(!blocked("mesh.bin", b"data", &["MESH.gltf"]));
        assert!(blocked("a/mesh.bin", b"data", &["b/mesh.gltf"]));
        assert!(!blocked("a/mesh.bin", b"data", &["a/mesh.gltf"]));
        assert!(blocked("mesh.bin", b"MZ", &["mesh.gltf"]));
        assert!(!blocked("future.design", b"design", &[]));
    }
}
