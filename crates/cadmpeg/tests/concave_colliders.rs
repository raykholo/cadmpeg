// SPDX-License-Identifier: Apache-2.0
#![cfg(test)]
//! End-to-end tests for Issue #6445: concave part detection, reporting, USD
//! `convexDecomposition`, and MJCF/URDF multi-piece convex collision geometry.
#![cfg(all(
    feature = "f3d",
    feature = "alibre",
    feature = "usd",
    feature = "mjcf",
    feature = "urdf"
))]

use std::collections::BTreeMap;
use std::path::PathBuf;
use std::process::Command;

use tempfile::tempdir;

const MM: f64 = 1e-3;

fn cadmpeg() -> Command {
    let mut command = Command::new(env!("CARGO_BIN_EXE_cadmpeg"));
    command.env("CADMPEG_THREADS", "1");
    command
}

fn corpus(relative: &str) -> PathBuf {
    PathBuf::from(env!("CARGO_MANIFEST_DIR"))
        .join("../../corpus")
        .join(relative)
}

struct ParsedMesh {
    vertices: Vec<[f64; 3]>,
    triangles: Vec<[usize; 3]>,
}

/// Extracts `<mesh name="..." vertex="..." face="..."/>` elements from MJCF XML.
fn parse_mjcf_meshes(xml: &str) -> BTreeMap<String, ParsedMesh> {
    let mut meshes = BTreeMap::new();
    for segment in xml.split("<mesh ").skip(1) {
        let Some(tag) = segment.split("/>").next() else {
            continue;
        };
        let Some(name) = attr(tag, "name") else {
            continue;
        };
        let Some(vertex_str) = attr(tag, "vertex") else {
            continue;
        };
        let Some(face_str) = attr(tag, "face") else {
            continue;
        };
        let coords: Vec<f64> = vertex_str
            .split_ascii_whitespace()
            .map(|tok| tok.parse::<f64>().expect("vertex float"))
            .collect();
        assert!(coords.len().is_multiple_of(3));
        let vertices: Vec<[f64; 3]> = coords
            .chunks_exact(3)
            .map(|chunk| [chunk[0], chunk[1], chunk[2]])
            .collect();

        let indices: Vec<usize> = face_str
            .split_ascii_whitespace()
            .map(|tok| tok.parse::<usize>().expect("face index"))
            .collect();
        assert!(indices.len().is_multiple_of(3));
        let triangles: Vec<[usize; 3]> = indices
            .chunks_exact(3)
            .map(|chunk| [chunk[0], chunk[1], chunk[2]])
            .collect();

        meshes.insert(
            name.to_owned(),
            ParsedMesh {
                vertices,
                triangles,
            },
        );
    }
    meshes
}

/// Returns `(mesh_name, is_visual, is_collision)` for every `<geom .../>` tag.
fn parse_mjcf_geoms(xml: &str) -> Vec<(String, bool, bool)> {
    let mut geoms = Vec::new();
    for segment in xml.split("<geom ").skip(1) {
        let Some(tag) = segment.split("/>").next() else {
            continue;
        };
        let Some(mesh) = attr(tag, "mesh") else {
            continue;
        };
        let visual = attr(tag, "group") != Some("3");
        let collision = attr(tag, "contype") != Some("0");
        geoms.push((mesh.to_owned(), visual, collision));
    }
    geoms
}

fn attr<'a>(tag: &'a str, key: &str) -> Option<&'a str> {
    let needle = format!("{key}=\"");
    let rest = tag.split(&needle).nth(1)?;
    rest.split('"').next()
}

fn sub(a: [f64; 3], b: [f64; 3]) -> [f64; 3] {
    [a[0] - b[0], a[1] - b[1], a[2] - b[2]]
}

fn add(a: [f64; 3], b: [f64; 3]) -> [f64; 3] {
    [a[0] + b[0], a[1] + b[1], a[2] + b[2]]
}

fn scale(a: [f64; 3], s: f64) -> [f64; 3] {
    [a[0] * s, a[1] * s, a[2] * s]
}

fn dot(a: [f64; 3], b: [f64; 3]) -> f64 {
    a[0] * b[0] + a[1] * b[1] + a[2] * b[2]
}

fn cross(a: [f64; 3], b: [f64; 3]) -> [f64; 3] {
    [
        a[1] * b[2] - a[2] * b[1],
        a[2] * b[0] - a[0] * b[2],
        a[0] * b[1] - a[1] * b[0],
    ]
}

fn norm(a: [f64; 3]) -> f64 {
    dot(a, a).sqrt()
}

/// Exact distance from `point` to triangle `(v0, v1, v2)`.
fn point_triangle_distance(point: [f64; 3], v0: [f64; 3], v1: [f64; 3], v2: [f64; 3]) -> f64 {
    let ab = sub(v1, v0);
    let ac = sub(v2, v0);
    let ap = sub(point, v0);
    let d1 = dot(ab, ap);
    let d2 = dot(ac, ap);
    if d1 <= 0.0 && d2 <= 0.0 {
        return norm(ap);
    }
    let bp = sub(point, v1);
    let d3 = dot(ab, bp);
    let d4 = dot(ac, bp);
    if d3 >= 0.0 && d4 <= d3 {
        return norm(bp);
    }
    let vc = d1 * d4 - d3 * d2;
    if vc <= 0.0 && d1 >= 0.0 && d3 <= 0.0 {
        let bary_v = d1 / (d1 - d3);
        return norm(sub(point, add(v0, scale(ab, bary_v))));
    }
    let cp = sub(point, v2);
    let d5 = dot(ab, cp);
    let d6 = dot(ac, cp);
    if d6 >= 0.0 && d5 <= d6 {
        return norm(cp);
    }
    let vb = d5 * d2 - d1 * d6;
    if vb <= 0.0 && d2 >= 0.0 && d6 <= 0.0 {
        let bary_w = d2 / (d2 - d6);
        return norm(sub(point, add(v0, scale(ac, bary_w))));
    }
    let va = d3 * d6 - d5 * d4;
    if va <= 0.0 && (d4 - d3) >= 0.0 && (d5 - d6) >= 0.0 {
        let bary_w = (d4 - d3) / ((d4 - d3) + (d5 - d6));
        return norm(sub(point, add(v1, scale(sub(v2, v1), bary_w))));
    }
    let denom = 1.0 / (va + vb + vc);
    let bary_v = vb * denom;
    let bary_w = vc * denom;
    norm(sub(
        point,
        add(v0, add(scale(ab, bary_v), scale(ac, bary_w))),
    ))
}

/// Exact signed distance from `point` to an outward-oriented convex polyhedron.
fn signed_distance_convex(point: [f64; 3], mesh: &ParsedMesh) -> f64 {
    let mut inside = true;
    let mut min_dist = f64::INFINITY;
    for &[ia, ib, ic] in &mesh.triangles {
        let v0 = mesh.vertices[ia];
        let v1 = mesh.vertices[ib];
        let v2 = mesh.vertices[ic];
        let normal = cross(sub(v1, v0), sub(v2, v0));
        let len = norm(normal);
        if len > 0.0 && dot(normal, sub(point, v0)) / len > 0.0 {
            inside = false;
        }
        let dist = point_triangle_distance(point, v0, v1, v2);
        if dist < min_dist {
            min_dist = dist;
        }
    }
    if inside {
        -min_dist
    } else {
        min_dist
    }
}

fn signed_volume(mesh: &ParsedMesh) -> f64 {
    let mut six_vol = 0.0;
    for &[ia, ib, ic] in &mesh.triangles {
        let a = mesh.vertices[ia];
        let b = mesh.vertices[ib];
        let c = mesh.vertices[ic];
        six_vol += dot(a, cross(b, c));
    }
    six_vol / 6.0
}

#[test]
fn shell_one_face_uses_convex_decomposition_in_usd_mjcf_and_urdf() {
    let dir = tempdir().expect("tempdir");
    let source = corpus("f3d/shell_one_face.f3d");

    // 1. USD + report: assigns convexDecomposition and names the concave part.
    let usda_path = dir.path().join("box.usda");
    let report_path = dir.path().join("report.json");
    let usd_out = cadmpeg()
        .arg("convert")
        .arg(&source)
        .args(["--simulation", "--verbose", "--report"])
        .arg(&report_path)
        .arg("-o")
        .arg(&usda_path)
        .output()
        .expect("cadmpeg usd runs");
    let usd_stderr = String::from_utf8_lossy(&usd_out.stderr);
    assert!(usd_out.status.success(), "{usd_stderr}");
    assert!(
        usd_stderr.contains("mechanism/collider.concave") && usd_stderr.contains("Box"),
        "expected concave report naming Box:\n{usd_stderr}"
    );
    let usda = std::fs::read_to_string(&usda_path).expect("usda");
    assert!(
        usda.contains("physics:approximation = \"convexDecomposition\""),
        "USD must use convexDecomposition for concave part"
    );
    assert!(
        !usda.contains("physics:approximation = \"convexHull\""),
        "USD must not fall back to convexHull for shell_one_face"
    );
    let report_text = std::fs::read_to_string(&report_path).expect("report.json");
    let report: serde_json::Value = serde_json::from_str(&report_text).expect("valid JSON");
    let sim_losses = report["simulation"].as_array().expect("simulation losses");
    assert!(
        sim_losses.iter().any(|entry| {
            entry["code"]["value"]["code"] == "collider.concave"
                && entry["message"]
                    .as_str()
                    .is_some_and(|msg| msg.contains("Box"))
        }),
        "report.json must name Box: {sim_losses:#?}"
    );

    // 2. MJCF: visual mesh + convex piece collision geoms; ball drops to floor at z = 7 mm.
    let xml_path = dir.path().join("box.xml");
    let mjcf_out = cadmpeg()
        .arg("convert")
        .arg(&source)
        .args(["--simulation", "--verbose", "-o"])
        .arg(&xml_path)
        .output()
        .expect("cadmpeg mjcf runs");
    let mjcf_stderr = String::from_utf8_lossy(&mjcf_out.stderr);
    assert!(mjcf_out.status.success(), "{mjcf_stderr}");
    assert!(
        mjcf_stderr.contains("mechanism/collider.concave") && mjcf_stderr.contains("Box"),
        "{mjcf_stderr}"
    );
    let xml = std::fs::read_to_string(&xml_path).expect("box.xml");
    let meshes = parse_mjcf_meshes(&xml);
    let geoms = parse_mjcf_geoms(&xml);

    let visual_geoms: Vec<&str> = geoms
        .iter()
        .filter(|(_, vis, col)| *vis && !*col)
        .map(|(name, _, _)| name.as_str())
        .collect();
    let collision_geoms: Vec<&str> = geoms
        .iter()
        .filter(|(_, vis, col)| !*vis && *col)
        .map(|(name, _, _)| name.as_str())
        .collect();
    assert_eq!(visual_geoms, ["Box"]);
    assert_eq!(
        collision_geoms.len(),
        5,
        "expected floor + 4 walls: {collision_geoms:?}"
    );

    let pieces: Vec<&ParsedMesh> = collision_geoms
        .iter()
        .map(|name| meshes.get(*name).expect("collision piece mesh"))
        .collect();
    let mut total_vol = 0.0;
    for piece in &pieces {
        let vol = signed_volume(piece);
        assert!(vol > 0.0, "outward-oriented piece: {vol}");
        total_vol += vol;
    }
    let expected_vol = 7_152.0 * MM * MM * MM;
    assert!(
        (total_vol - expected_vol).abs() < 1e-8,
        "volume mismatch: {total_vol} vs {expected_vol}"
    );

    // Drop a 5 mm radius ball at (20 mm, 15 mm, z) from z = 40 mm into the box.
    let radius = 5.0 * MM;
    let union_dist = |pt: [f64; 3]| -> f64 {
        pieces
            .iter()
            .map(|piece| signed_distance_convex(pt, piece))
            .fold(f64::INFINITY, f64::min)
    };
    for z_mm in [40.0, 24.6, 20.0, 15.0, 10.0, 7.2] {
        let d = union_dist([20.0 * MM, 15.0 * MM, z_mm * MM]);
        assert!(
            d > radius,
            "cavity must be open at z={z_mm} mm (dist={d}, r={radius})"
        );
    }
    // Binary search exact floor contact height between z = 0 mm and z = 20 mm.
    let mut lo = 0.0;
    let mut hi = 20.0 * MM;
    for _ in 0..40 {
        let mid = 0.5 * (lo + hi);
        if union_dist([20.0 * MM, 15.0 * MM, mid]) > radius {
            hi = mid;
        } else {
            lo = mid;
        }
    }
    let stop_z_mm = 0.5 * (lo + hi) / MM;
    assert!(
        (stop_z_mm - 7.0).abs() < 0.05,
        "ball must stop on floor at z = 7.0 mm, stopped at {stop_z_mm} mm"
    );

    // Verify all 4 walls block lateral motion at 2 mm + 5 mm = 7 mm from outer edges.
    assert!(union_dist([7.2 * MM, 15.0 * MM, 10.0 * MM]) > radius);
    assert!(union_dist([6.8 * MM, 15.0 * MM, 10.0 * MM]) < radius);
    assert!(union_dist([32.8 * MM, 15.0 * MM, 10.0 * MM]) > radius);
    assert!(union_dist([33.2 * MM, 15.0 * MM, 10.0 * MM]) < radius);
    assert!(union_dist([20.0 * MM, 7.2 * MM, 10.0 * MM]) > radius);
    assert!(union_dist([20.0 * MM, 6.8 * MM, 10.0 * MM]) < radius);
    assert!(union_dist([20.0 * MM, 22.8 * MM, 10.0 * MM]) > radius);
    assert!(union_dist([20.0 * MM, 23.2 * MM, 10.0 * MM]) < radius);

    // 3. URDF: keeps visual STL and emits separate convex collision STLs.
    let urdf_path = dir.path().join("box.urdf");
    let urdf_out = cadmpeg()
        .arg("convert")
        .arg(&source)
        .args(["--simulation", "-o"])
        .arg(&urdf_path)
        .output()
        .expect("cadmpeg urdf runs");
    assert!(
        urdf_out.status.success(),
        "{}",
        String::from_utf8_lossy(&urdf_out.stderr)
    );
    let urdf = std::fs::read_to_string(&urdf_path).expect("box.urdf");
    assert_eq!(urdf.matches("<visual>").count(), 1);
    assert_eq!(urdf.matches("<collision>").count(), 5);
    let stl_paths: Vec<&str> = urdf
        .split("<mesh filename=\"")
        .skip(1)
        .filter_map(|rest| rest.split('"').next())
        .collect();
    assert_eq!(stl_paths.len(), 6);
    for rel in stl_paths {
        let bytes = std::fs::read(dir.path().join(rel)).expect("companion STL");
        assert!(
            bytes.len() > 84 && (bytes.len() - 84).is_multiple_of(50),
            "{rel}"
        );
    }
}

#[test]
fn convex_parts_produce_unchanged_single_hull_output_without_concavity_report() {
    let dir = tempdir().expect("tempdir");
    for (source, stem) in [
        ("f3d/joint_revolute_angle_offset_limits.f3d", "arm"),
        ("alibre/asm_two.AD_ASM", "two"),
    ] {
        let usda_path = dir.path().join(format!("{stem}.usda"));
        let report_path = dir.path().join(format!("{stem}_report.json"));
        let usd_out = cadmpeg()
            .arg("convert")
            .arg(corpus(source))
            .args(["--simulation", "--density", "7850", "--report"])
            .arg(&report_path)
            .arg("-o")
            .arg(&usda_path)
            .output()
            .expect("cadmpeg usd runs");
        let stderr = String::from_utf8_lossy(&usd_out.stderr);
        assert!(usd_out.status.success(), "{source}: {stderr}");
        let usda = std::fs::read_to_string(&usda_path).expect("usda");
        assert!(usda.contains("physics:approximation = \"convexHull\""));
        assert!(!usda.contains("convexDecomposition"));
        assert!(!stderr.contains("collider.concave"));
        assert!(!stderr.contains("collider.hull"));

        let xml_path = dir.path().join(format!("{stem}.xml"));
        let mjcf_out = cadmpeg()
            .arg("convert")
            .arg(corpus(source))
            .args(["--simulation", "-o"])
            .arg(&xml_path)
            .output()
            .expect("cadmpeg mjcf runs");
        assert!(mjcf_out.status.success());
        let xml = std::fs::read_to_string(&xml_path).expect("xml");
        let geoms = parse_mjcf_geoms(&xml);
        assert!(!geoms.is_empty());
        assert!(
            geoms.iter().all(|(_, vis, col)| *vis && *col),
            "{source}: convex parts must keep single combined visual+collision geoms: {geoms:?}"
        );
        assert!(!xml.contains("_part_"));
    }
}
