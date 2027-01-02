// SPDX-License-Identifier: Apache-2.0
//! Bounded binary and ASCII STL mesh parser and jailed path validator for MJCF.
#![cfg_attr(
    not(test),
    deny(
        clippy::arithmetic_side_effects,
        clippy::disallowed_methods,
        clippy::indexing_slicing
    )
)]

use std::collections::HashMap;

use cadmpeg_core::decode::{View, WorkBudget};
use cadmpeg_core::text::percent_decoded;

// resource-cap: MAX_EXTERNAL_STL_TRIANGLES = 2
const MAX_EXTERNAL_STL_TRIANGLES: usize = 500_000;
// resource-cap: MAX_EXTERNAL_STL_VERTICES = 2
const MAX_EXTERNAL_STL_VERTICES: usize = 1_000_000;
// resource-cap: MAX_STL_PARSE_WORK = 4
const MAX_STL_PARSE_WORK: usize = 4_000_000;

const BINARY_HEADER_BYTES: usize = 80;
const BINARY_PREAMBLE_BYTES: usize = 84;
const BINARY_RECORD_BYTES: usize = 50;

/// Parsed triangle mesh in source units (metres for MJCF).
#[derive(Debug, Clone, PartialEq)]
pub(crate) struct StlMesh {
    pub(crate) vertices: Vec<[f64; 3]>,
    pub(crate) faces: Vec<[u32; 3]>,
}

/// Validated MJCF `<mesh file="..."/>` path.
#[derive(Debug, Clone, PartialEq, Eq)]
pub(crate) enum MjcfMeshPath {
    /// A jailed `.stl` path ready for `DecodeContext::open_companion(None, &request)`.
    Stl {
        /// Path string passed to `open_companion`.
        request: String,
        /// Normalized relative key for deduplicating companion loads.
        cache_key: String,
    },
    /// A jailed path whose extension is not `.stl` (for example `.obj` or `.msh`).
    UnsupportedFormat { extension: String },
}

/// Derives the default `MuJoCo` mesh asset name from `file`: the file name
/// without directory prefix or final extension.
pub(crate) fn mesh_name_from_file(raw_file: &str) -> Option<String> {
    let trimmed = raw_file.trim();
    let basename = trimmed.rsplit(['/', '\\']).next().unwrap_or(trimmed);
    if basename.is_empty() {
        return None;
    }
    let stem = match basename.rsplit_once('.') {
        Some((stem, _)) if !stem.is_empty() => stem,
        _ => basename,
    };
    (!stem.is_empty()).then(|| stem.to_owned())
}

/// Validates a relative path from `base_dir` (itself relative to the model root)
/// and returns its normalized path segments inside the model root.
pub(crate) fn validate_jailed_relative(
    base_dir: &[String],
    raw: &str,
    jail_label: &str,
) -> Result<Vec<String>, String> {
    let normalized = validate_single_relative(base_dir, raw, jail_label, false)?;
    if let Some(decoded) = percent_decoded(raw).filter(|d| d != raw) {
        validate_single_relative(base_dir, &decoded, jail_label, false)?;
    }
    Ok(normalized)
}

/// Validates a `<compiler>` directory attribute (`meshdir`, `assetdir`, `texturedir`)
/// relative to the model root, allowing empty or `.` to mean the model root itself.
pub(crate) fn validate_jailed_dir(raw: &str, jail_label: &str) -> Result<Vec<String>, String> {
    let trimmed = raw.trim();
    if trimmed.is_empty() {
        return Ok(Vec::new());
    }
    let normalized = validate_single_relative(&[], trimmed, jail_label, true)?;
    if let Some(decoded) = percent_decoded(trimmed).filter(|d| d != trimmed) {
        validate_single_relative(&[], &decoded, jail_label, true)?;
    }
    Ok(normalized)
}

/// Resolves an MJCF `<mesh file="..."/>` against `<compiler meshdir>` / `assetdir`
/// and `strippath`, refusing any path that escapes the model root.
pub(crate) fn resolve_mesh_path(
    meshdir: Option<&str>,
    assetdir: Option<&str>,
    strippath: bool,
    raw_file: &str,
) -> Result<MjcfMeshPath, String> {
    let trimmed = raw_file.trim();
    if trimmed.is_empty() {
        return Err("mesh file attribute is empty".to_owned());
    }
    if trimmed.contains('\0') {
        return Err("path contains a NUL byte".to_owned());
    }

    let effective_dir = meshdir
        .map(str::trim)
        .filter(|s| !s.is_empty())
        .or_else(|| assetdir.map(str::trim).filter(|s| !s.is_empty()));
    let dir_segments = match effective_dir {
        Some(dir) => validate_jailed_dir(dir, "model folder")?,
        None => Vec::new(),
    };

    let (segments, request) = if strippath {
        let basename = trimmed.rsplit(['/', '\\']).next().unwrap_or(trimmed);
        if basename.is_empty()
            || basename == "."
            || basename == ".."
            || has_drive_prefix(basename)
            || has_uri_scheme(basename)
        {
            return Err("invalid stripped mesh filename".to_owned());
        }
        let segments = validate_jailed_relative(&dir_segments, basename, "model folder")?;
        let request = if dir_segments.is_empty() {
            basename.to_owned()
        } else {
            format!("{}/{basename}", dir_segments.join("/"))
        };
        (segments, request)
    } else {
        let segments = validate_jailed_relative(&dir_segments, trimmed, "model folder")?;
        let request = if dir_segments.is_empty() {
            trimmed.to_owned()
        } else {
            format!("{}/{trimmed}", dir_segments.join("/"))
        };
        (segments, request)
    };

    let cache_key = segments.join("/");
    let file_name = segments.last().map_or("", String::as_str);
    match file_name.rsplit_once('.') {
        Some((_, ext)) if ext.eq_ignore_ascii_case("stl") => {
            Ok(MjcfMeshPath::Stl { request, cache_key })
        }
        Some((_, ext)) if !ext.is_empty() => Ok(MjcfMeshPath::UnsupportedFormat {
            extension: ext.to_ascii_lowercase(),
        }),
        _ => Ok(MjcfMeshPath::UnsupportedFormat {
            extension: "<none>".to_owned(),
        }),
    }
}

fn has_drive_prefix(segment: &str) -> bool {
    let bytes = segment.as_bytes();
    bytes.first().is_some_and(u8::is_ascii_alphabetic) && bytes.get(1) == Some(&b':')
}

fn has_uri_scheme(path: &str) -> bool {
    path.split_once("://")
        .is_some_and(|(scheme, _)| !scheme.is_empty() && !scheme.contains(['/', '\\']))
}

fn validate_single_relative(
    base_dir: &[String],
    raw: &str,
    jail_label: &str,
    allow_empty_result: bool,
) -> Result<Vec<String>, String> {
    if raw.is_empty() && !allow_empty_result {
        return Err("empty relative path".to_owned());
    }
    if raw.contains('\0') {
        return Err("path contains a NUL byte".to_owned());
    }
    if has_uri_scheme(raw) {
        return Err(format!("URI escapes the {jail_label}"));
    }
    if raw.starts_with('/') || raw.starts_with('\\') || has_drive_prefix(raw) {
        return Err(format!("absolute path escapes the {jail_label}"));
    }
    let mut stack: Vec<String> = base_dir.to_vec();
    for seg in raw.split(['/', '\\']) {
        match seg {
            "" | "." => {}
            ".." => {
                if stack.pop().is_none() {
                    return Err(format!("path escapes the {jail_label}"));
                }
            }
            part => {
                if has_drive_prefix(part) {
                    return Err(format!("path escapes the {jail_label}"));
                }
                stack.push(part.to_owned());
            }
        }
    }
    if stack.is_empty() && !allow_empty_result {
        return Err("empty relative path".to_owned());
    }
    Ok(stack)
}

/// Parses a binary or ASCII STL payload into deduplicated vertices and triangles.
pub(crate) fn parse_stl(view: View<'_>) -> Result<StlMesh, String> {
    let bytes = view.window();
    if bytes.is_empty() {
        return Err("STL file is empty".to_owned());
    }

    if bytes.len() >= BINARY_PREAMBLE_BYTES {
        let mut probe = view;
        if probe.skip(BINARY_HEADER_BYTES).is_some() {
            if let Some(tri_count) = probe.u32_le() {
                let expected = usize::try_from(tri_count)
                    .ok()
                    .and_then(|n| n.checked_mul(BINARY_RECORD_BYTES))
                    .and_then(|body| body.checked_add(BINARY_PREAMBLE_BYTES));
                if expected == Some(bytes.len()) && !looks_like_complete_ascii_stl(bytes) {
                    return parse_binary_stl(probe, tri_count);
                }
            }
        }
    }

    if looks_like_ascii_stl_start(bytes) {
        return parse_ascii_stl(bytes);
    }

    if bytes.len() >= BINARY_PREAMBLE_BYTES {
        Err("binary STL byte length does not match triangle count".to_owned())
    } else {
        Err("STL file is truncated or not valid binary/ASCII STL".to_owned())
    }
}

fn looks_like_ascii_stl_start(bytes: &[u8]) -> bool {
    if bytes.contains(&0) {
        return false;
    }
    let Ok(text) = std::str::from_utf8(bytes) else {
        return false;
    };
    let trimmed = text.strip_prefix('\u{feff}').unwrap_or(text).trim_start();
    let Some(first) = trimmed.split_ascii_whitespace().next() else {
        return false;
    };
    first.eq_ignore_ascii_case("solid")
}

fn looks_like_complete_ascii_stl(bytes: &[u8]) -> bool {
    if !looks_like_ascii_stl_start(bytes) {
        return false;
    }
    let Ok(text) = std::str::from_utf8(bytes) else {
        return false;
    };
    text.lines().any(|line| {
        line.split_ascii_whitespace()
            .next()
            .is_some_and(|tok| tok.eq_ignore_ascii_case("endsolid"))
    })
}

fn canonical_coord(value: f64) -> f64 {
    if value == 0.0 {
        0.0
    } else {
        value
    }
}

fn intern_vertex(
    vertices: &mut Vec<[f64; 3]>,
    dedup: &mut HashMap<[u64; 3], u32>,
    raw: [f64; 3],
) -> Result<u32, String> {
    if !raw.iter().all(|c| c.is_finite()) {
        return Err("STL vertex contains non-finite coordinate".to_owned());
    }
    let p = [
        canonical_coord(raw[0]),
        canonical_coord(raw[1]),
        canonical_coord(raw[2]),
    ];
    let key = [p[0].to_bits(), p[1].to_bits(), p[2].to_bits()];
    if let Some(&idx) = dedup.get(&key) {
        return Ok(idx);
    }
    if vertices.len() >= MAX_EXTERNAL_STL_VERTICES {
        return Err(format!(
            "STL mesh exceeds maximum vertex count of {MAX_EXTERNAL_STL_VERTICES}"
        ));
    }
    let idx = u32::try_from(vertices.len())
        .map_err(|_| "STL vertex count exceeds u32 index range".to_owned())?;
    vertices.push(p);
    dedup.insert(key, idx);
    Ok(idx)
}

fn read_finite_f32(body: &mut View<'_>) -> Result<f64, String> {
    body.f32_le()
        .map(f64::from)
        .filter(|val| val.is_finite())
        .ok_or_else(|| "binary STL vertex contains non-finite coordinate".to_owned())
}

fn parse_binary_stl(mut body: View<'_>, tri_count_u32: u32) -> Result<StlMesh, String> {
    let tri_count = usize::try_from(tri_count_u32)
        .map_err(|_| "binary STL triangle count overflows usize".to_owned())?;
    if tri_count == 0 {
        return Err("STL mesh contains no triangles".to_owned());
    }
    if tri_count > MAX_EXTERNAL_STL_TRIANGLES {
        return Err(format!(
            "STL mesh has {tri_count} triangles, exceeding cap of {MAX_EXTERNAL_STL_TRIANGLES}"
        ));
    }

    let budget = WorkBudget::new(MAX_STL_PARSE_WORK);
    let mut vertices = Vec::new();
    let mut dedup = HashMap::new();
    let mut faces = Vec::new();

    for _ in 0..tri_count {
        if !budget.charge() {
            return Err(format!(
                "STL parse exceeded work budget of {MAX_STL_PARSE_WORK} steps"
            ));
        }
        if body.skip(12).is_none() {
            return Err("binary STL payload is truncated".to_owned());
        }
        let mut tri = [0_u32; 3];
        for slot in &mut tri {
            let x = read_finite_f32(&mut body)?;
            let y = read_finite_f32(&mut body)?;
            let z = read_finite_f32(&mut body)?;
            *slot = intern_vertex(&mut vertices, &mut dedup, [x, y, z])?;
        }
        if body.skip(2).is_none() {
            return Err("binary STL payload is truncated".to_owned());
        }
        faces.push(tri);
    }

    if faces.len() != tri_count {
        return Err("binary STL triangle count mismatch".to_owned());
    }
    Ok(StlMesh { vertices, faces })
}

#[derive(Debug, Clone, Copy, PartialEq, Eq)]
enum AsciiState {
    ExpectSolid,
    InSolid,
    InFacet,
    InLoop { count: usize, tri: [u32; 3] },
    AfterLoop,
    Done,
}

fn parse_ascii_stl(bytes: &[u8]) -> Result<StlMesh, String> {
    let text = std::str::from_utf8(bytes).map_err(|_| "ASCII STL is not valid UTF-8".to_owned())?;
    let text = text.strip_prefix('\u{feff}').unwrap_or(text);
    let budget = WorkBudget::new(MAX_STL_PARSE_WORK);
    let mut vertices = Vec::new();
    let mut dedup = HashMap::new();
    let mut faces = Vec::new();
    let mut state = AsciiState::ExpectSolid;

    for raw_line in text.lines() {
        if !budget.charge() {
            return Err(format!(
                "ASCII STL parse exceeded work budget of {MAX_STL_PARSE_WORK} steps"
            ));
        }
        let line = raw_line.trim();
        if line.is_empty() {
            continue;
        }
        let mut tokens = line.split_ascii_whitespace();
        let Some(first) = tokens.next() else {
            continue;
        };

        state = match state {
            AsciiState::ExpectSolid | AsciiState::Done => {
                if first.eq_ignore_ascii_case("solid") {
                    AsciiState::InSolid
                } else {
                    return Err(format!(
                        "unexpected token \"{first}\" outside solid block in ASCII STL"
                    ));
                }
            }
            AsciiState::InSolid => {
                if first.eq_ignore_ascii_case("facet") {
                    if let Some(second) = tokens.next() {
                        if !second.eq_ignore_ascii_case("normal") {
                            return Err(format!(
                                "expected \"normal\" after \"facet\" in ASCII STL, got \"{second}\""
                            ));
                        }
                        for _ in 0..3 {
                            let Some(num) = tokens.next() else {
                                return Err("ASCII STL facet normal missing coordinate".to_owned());
                            };
                            let parsed = num.parse::<f64>().ok().filter(|v| v.is_finite());
                            if parsed.is_none() {
                                return Err("ASCII STL facet normal is not finite".to_owned());
                            }
                        }
                    }
                    AsciiState::InFacet
                } else if first.eq_ignore_ascii_case("endsolid") {
                    AsciiState::Done
                } else {
                    return Err(format!(
                        "unexpected token \"{first}\" inside solid block in ASCII STL"
                    ));
                }
            }
            AsciiState::InFacet => {
                let second = tokens.next().unwrap_or("");
                if first.eq_ignore_ascii_case("outer") && second.eq_ignore_ascii_case("loop") {
                    AsciiState::InLoop {
                        count: 0,
                        tri: [0; 3],
                    }
                } else {
                    return Err(format!(
                        "expected \"outer loop\" inside facet in ASCII STL, got \"{line}\""
                    ));
                }
            }
            AsciiState::InLoop { count, mut tri } => {
                if first.eq_ignore_ascii_case("vertex") {
                    if count >= 3 {
                        return Err("ASCII STL loop has more than 3 vertices".to_owned());
                    }
                    let parse_coord = |tok: Option<&str>| -> Result<f64, String> {
                        let raw =
                            tok.ok_or_else(|| "ASCII STL vertex missing coordinate".to_owned())?;
                        let val = raw
                            .parse::<f64>()
                            .map_err(|_| format!("invalid ASCII STL coordinate \"{raw}\""))?;
                        if !val.is_finite() {
                            return Err(
                                "ASCII STL vertex contains non-finite coordinate".to_owned()
                            );
                        }
                        Ok(val)
                    };
                    let x = parse_coord(tokens.next())?;
                    let y = parse_coord(tokens.next())?;
                    let z = parse_coord(tokens.next())?;
                    if tokens.next().is_some() {
                        return Err("ASCII STL vertex has extra trailing tokens".to_owned());
                    }
                    let idx = intern_vertex(&mut vertices, &mut dedup, [x, y, z])?;
                    if let Some(slot) = tri.get_mut(count) {
                        *slot = idx;
                    }
                    let next_count = count
                        .checked_add(1)
                        .ok_or_else(|| "ASCII STL vertex counter overflow".to_owned())?;
                    AsciiState::InLoop {
                        count: next_count,
                        tri,
                    }
                } else if first.eq_ignore_ascii_case("endloop") {
                    if count != 3 {
                        return Err(format!("ASCII STL loop had {count} vertices instead of 3"));
                    }
                    if faces.len() >= MAX_EXTERNAL_STL_TRIANGLES {
                        return Err(format!(
                            "ASCII STL exceeds maximum triangle count of {MAX_EXTERNAL_STL_TRIANGLES}"
                        ));
                    }
                    faces.push(tri);
                    AsciiState::AfterLoop
                } else {
                    return Err(format!(
                        "unexpected token \"{first}\" inside outer loop in ASCII STL"
                    ));
                }
            }
            AsciiState::AfterLoop => {
                if first.eq_ignore_ascii_case("endfacet") {
                    AsciiState::InSolid
                } else {
                    return Err(format!(
                        "expected \"endfacet\" in ASCII STL, got \"{first}\""
                    ));
                }
            }
        };
    }

    if state != AsciiState::Done {
        return Err("ASCII STL is truncated (missing endsolid)".to_owned());
    }
    if faces.is_empty() {
        return Err("STL mesh contains no triangles".to_owned());
    }
    Ok(StlMesh { vertices, faces })
}
