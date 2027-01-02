// SPDX-License-Identifier: Apache-2.0
//! Bounded binary and ASCII STL mesh parser and jailed path validator for URDF.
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

/// Parsed triangle mesh in source units (metres for URDF).
#[derive(Debug, Clone, PartialEq)]
pub(crate) struct StlMesh {
    pub(crate) vertices: Vec<[f64; 3]>,
    pub(crate) faces: Vec<[u32; 3]>,
}

/// Validated URDF `<mesh filename="..."/>` path.
#[derive(Debug, Clone, PartialEq, Eq)]
pub(crate) enum MeshPath {
    /// A jailed `.stl` file path ready for `DecodeContext::open_companion`.
    Stl {
        /// Path string passed to `open_companion`.
        request: String,
        /// Normalized relative/package key for caching and visual/collision pairing.
        cache_key: String,
        /// File stem used as a fallback geometry label.
        stem: String,
    },
    /// A jailed path whose extension is not `.stl` (for example `.dae` or `.obj`).
    UnsupportedFormat { extension: String },
}

/// Validates a URDF `<mesh filename="..."/>` against root/package jail rules
/// and classifies its format.
pub(crate) fn classify_mesh_path(raw: &str) -> Result<MeshPath, String> {
    let trimmed = raw.trim();
    if trimmed.is_empty() {
        return Err("mesh filename is empty".to_owned());
    }
    if trimmed.contains('\0') {
        return Err("path contains a NUL byte".to_owned());
    }

    if let Some(rest) = trimmed.strip_prefix("package://") {
        let Some((pkg_name, rel)) = rest.split_once('/') else {
            return Err("invalid package:// URI".to_owned());
        };
        if pkg_name.is_empty()
            || pkg_name == "."
            || pkg_name == ".."
            || pkg_name.contains(['\\', '\0'])
            || pkg_name.chars().any(char::is_whitespace)
        {
            return Err("invalid package:// URI".to_owned());
        }
        let norm_rel = validate_jailed_relative(rel, "package folder")?;
        let request = format!("package://{pkg_name}/{rel}");
        let cache_key = format!("package://{pkg_name}/{norm_rel}");
        return Ok(classify_extension(&norm_rel, request, cache_key));
    }

    if let Some(rest) = trimmed.strip_prefix("file://") {
        if rest.starts_with('/')
            || rest.starts_with('\\')
            || rest.starts_with("localhost/")
            || rest.starts_with("localhost\\")
            || has_drive_prefix(rest)
        {
            return Err("absolute file:// path escapes the model folder".to_owned());
        }
        let norm_rel = validate_jailed_relative(rest, "model folder")?;
        return Ok(classify_extension(
            &norm_rel,
            rest.to_owned(),
            norm_rel.clone(),
        ));
    }

    if has_uri_scheme(trimmed) {
        return Err("unsupported URI scheme".to_owned());
    }

    let norm_rel = validate_jailed_relative(trimmed, "model folder")?;
    Ok(classify_extension(
        &norm_rel,
        trimmed.to_owned(),
        norm_rel.clone(),
    ))
}

fn classify_extension(norm_rel: &str, request: String, cache_key: String) -> MeshPath {
    let file_name = norm_rel.rsplit('/').next().unwrap_or(norm_rel);
    match file_name.rsplit_once('.') {
        Some((stem, ext)) if ext.eq_ignore_ascii_case("stl") => MeshPath::Stl {
            request,
            cache_key,
            stem: stem.to_owned(),
        },
        Some((_, ext)) if !ext.is_empty() => MeshPath::UnsupportedFormat {
            extension: ext.to_ascii_lowercase(),
        },
        _ => MeshPath::UnsupportedFormat {
            extension: "<none>".to_owned(),
        },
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

fn validate_jailed_relative(raw: &str, jail_label: &str) -> Result<String, String> {
    let normalized = validate_single_relative(raw, jail_label)?;
    if let Some(decoded) = percent_decoded(raw).filter(|d| d != raw) {
        validate_single_relative(&decoded, jail_label)?;
    }
    Ok(normalized)
}

fn validate_single_relative(raw: &str, jail_label: &str) -> Result<String, String> {
    if raw.is_empty() {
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
    let mut stack: Vec<&str> = Vec::new();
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
                stack.push(part);
            }
        }
    }
    if stack.is_empty() {
        return Err("empty relative path".to_owned());
    }
    Ok(stack.join("/"))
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
