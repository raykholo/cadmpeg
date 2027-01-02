// SPDX-License-Identifier: Apache-2.0
//! `convert --simulation`.

use tempfile::tempdir;

use crate::binary_support::cadmpeg;
use crate::support::corpus;

/// An assembly of a grounded base and an arm on a hinge, both of steel.
const ASSEMBLY: &str = "f3d/joint_revolute_angle_offset_limits.f3d";

/// Two parts of no stated material.
const UNSTATED: &str = "alibre/asm_two.AD_ASM";

fn convert(flags: &[&str], expected: i32) -> String {
    write(ASSEMBLY, "out.usda", flags, expected)
}

fn write(source: &str, name: &str, flags: &[&str], expected: i32) -> String {
    let dir = tempdir().expect("temporary directory");
    let written = dir.path().join(name);
    let output = cadmpeg()
        .arg("convert")
        .arg(corpus(source))
        .args(flags)
        .arg("-o")
        .arg(&written)
        .output()
        .expect("cadmpeg runs");
    let stderr = String::from_utf8_lossy(&output.stderr);
    assert_eq!(output.status.code(), Some(expected), "{stderr}");
    std::fs::read_to_string(&written).unwrap_or_default()
}

#[test]
fn the_physical_records_are_written_with_the_flag_alone() {
    let schemas = [
        "PhysicsArticulationRootAPI",
        "float physics:mass = ",
        "PhysicsMeshCollisionAPI",
        "def PhysicsFixedJoint",
        "def PhysicsScene",
    ];
    let plain = convert(&[], 0);
    let simulated = convert(&["--simulation"], 0);
    for schema in schemas {
        assert!(!plain.contains(schema), "{schema} without the flag");
        assert!(simulated.contains(schema), "no {schema}");
    }
}

#[test]
fn a_density_needs_a_simulation() {
    assert_eq!(convert(&["--density", "7850"], 2), "");
}

#[test]
fn a_target_without_rigid_bodies_is_refused() {
    assert_eq!(write(ASSEMBLY, "out.f3d", &["--simulation"], 1), "");
}

#[test]
fn a_loss_of_the_records_refuses_a_strict_write() {
    let strict = ["--simulation", "--reject-lossy=export"];
    assert_eq!(write(UNSTATED, "strict.cadir.json", &strict, 1), "");
    let dense = ["--simulation", "--density", "7850", "--reject-lossy=export"];
    assert_ne!(write(UNSTATED, "strict.cadir.json", &dense, 0), "");
}

#[test]
fn the_report_of_a_refused_write_has_the_losses_of_the_records() {
    let dir = tempdir().expect("temporary directory");
    let report = dir.path().join("report.json");
    let output = cadmpeg()
        .arg("convert")
        .arg(corpus(UNSTATED))
        .args(["--simulation", "--reject-lossy=export", "--report"])
        .arg(&report)
        .arg("-o")
        .arg(dir.path().join("strict.cadir.json"))
        .output()
        .expect("cadmpeg runs");
    assert_eq!(output.status.code(), Some(1));
    let report = std::fs::read_to_string(&report).expect("a report");
    let report: serde_json::Value = serde_json::from_str(&report).expect("JSON");
    let losses = report["simulation"].as_array().expect("losses");
    assert!(!losses.is_empty());
}

#[test]
fn a_urdf_model_has_its_meshes_in_a_folder_beside_it() {
    let dir = tempdir().expect("temporary directory");
    let convert = |name: &str, flags: &[&str]| {
        let mut command = cadmpeg();
        command.arg("convert").arg(corpus(ASSEMBLY)).args(flags);
        if name == "-" {
            command.args(["--to", "urdf", "-o", "-"]);
        } else {
            command.arg("-o").arg(dir.path().join(name));
        }
        command.output().expect("cadmpeg runs")
    };
    assert!(convert("arm.urdf", &[]).status.success());
    let model = std::fs::read_to_string(dir.path().join("arm.urdf")).expect("the model");
    let meshes: Vec<_> = model
        .split("<mesh filename=\"")
        .skip(1)
        .filter_map(|rest| rest.split('"').next())
        .collect();
    assert!(!meshes.is_empty());
    for mesh in meshes {
        let bytes = std::fs::read(dir.path().join(mesh)).expect("the mesh");
        assert_eq!((bytes.len() - 84) % 50, 0, "{mesh}");
    }
    assert!(dir.path().join("arm_meshes").exists());
    // A second model leaves the meshes of the first one.
    assert!(convert("other.urdf", &[]).status.success());
    assert!(dir.path().join("other_meshes").exists());
    std::fs::remove_file(dir.path().join("arm.urdf")).expect("the model goes");
    let again = convert("arm.urdf", &[]);
    assert_eq!(again.status.code(), Some(2));
    assert!(!dir.path().join("arm.urdf").exists());
    assert!(convert("arm.urdf", &["--force"]).status.success());
    // A model with an accent or a space in its name keeps it.
    assert!(convert("bras é & 1.urdf", &[]).status.success());
    assert!(dir.path().join("bras é & 1_meshes").is_dir());
    let model = std::fs::read_to_string(dir.path().join("bras é & 1.urdf")).expect("the model");
    assert!(model.contains("<mesh filename=\"bras é &amp; 1_meshes/"));
    for flags in [&[][..], &["--dry-run"]] {
        let stream = convert("-", flags);
        assert_eq!(stream.status.code(), Some(2));
        let error = String::from_utf8_lossy(&stream.stderr);
        assert!(error.contains("name an output file"), "{error}");
        assert!(stream.stdout.is_empty());
    }
    // A file in the place of the folder stops the write before the model.
    std::fs::write(dir.path().join("third_meshes"), b"kept").expect("a file");
    assert_eq!(convert("third.urdf", &["--force"]).status.code(), Some(2));
    assert!(!dir.path().join("third.urdf").exists());
}

fn loss_code_name(entry: &serde_json::Value) -> Option<String> {
    let code = entry.get("code")?;
    if let Some(text) = code.as_str() {
        return Some(text.to_owned());
    }
    let value = code.get("value")?;
    let namespace = value.get("namespace")?.as_str()?;
    let name = value.get("code")?.as_str()?;
    Some(format!("{namespace}/{name}"))
}

fn convert_with_report(
    input: &std::path::Path,
    output: &std::path::Path,
    report: &std::path::Path,
) -> (String, Vec<String>) {
    let result = cadmpeg()
        .arg("convert")
        .arg(input)
        .args(["--simulation", "--force", "--report"])
        .arg(report)
        .arg("-o")
        .arg(output)
        .output()
        .expect("cadmpeg runs");
    let stderr = String::from_utf8_lossy(&result.stderr);
    assert!(result.status.success(), "{stderr}");
    let body = std::fs::read_to_string(output).expect("output text");
    let report_text = std::fs::read_to_string(report).expect("report text");
    let report_json: serde_json::Value = serde_json::from_str(&report_text).expect("report JSON");
    let mut codes = Vec::new();
    for list in [
        report_json["simulation"].as_array(),
        report_json["export"]["losses"].as_array(),
    ] {
        for entry in list.into_iter().flatten() {
            if let Some(code) = loss_code_name(entry) {
                assert_ne!(
                    code, "export/record.invalid",
                    "invalid CADIR record in report: {entry}"
                );
                codes.push(code);
            }
        }
    }
    (body, codes)
}

fn extract_attr<'a>(line: &'a str, name: &str) -> Option<&'a str> {
    let needle = format!("{name}=\"");
    let rest = line.split(&needle).nth(1)?;
    rest.split('"').next()
}

fn parse_range_span(range: &str) -> f64 {
    let mut parts = range.split_whitespace();
    let lo: f64 = parts.next().expect("lo").parse().expect("f64");
    let hi: f64 = parts.next().expect("hi").parse().expect("f64");
    hi - lo
}

fn extract_usd_float(text: &str, key: &str) -> f64 {
    let line = text
        .lines()
        .find(|line| line.contains(key))
        .unwrap_or_else(|| panic!("missing USD key {key}:\n{text}"));
    line.split('=')
        .nth(1)
        .expect("value")
        .trim()
        .parse()
        .expect("f64")
}

#[test]
fn limited_distance_and_angle_mates_produce_limited_joints_in_mjcf_urdf_and_usd() {
    let dir = tempdir().expect("temporary directory");
    let base_cadir = dir.path().join("hinge.cadir.json");
    let status = cadmpeg()
        .arg("convert")
        .arg(corpus("alibre/M02b.AD_ASM"))
        .arg("-o")
        .arg(&base_cadir)
        .output()
        .expect("cadmpeg convert");
    assert!(
        status.status.success(),
        "{}",
        String::from_utf8_lossy(&status.stderr)
    );
    let base_doc: serde_json::Value =
        serde_json::from_str(&std::fs::read_to_string(&base_cadir).expect("cadir"))
            .expect("cadir JSON");

    // 1. Distance mate [0, 5] mm on M02b.AD_ASM -> 5 mm slide in MJCF, URDF, and USD, no mate.open.
    let mut dist_doc = base_doc.clone();
    let dist_limits = cadmpeg_core::json!({
        "min": {"kind": "literal", "value": 0.0},
        "max": {"kind": "literal", "value": 5.0}
    });
    for feature in dist_doc["design"]["features"].as_array_mut().unwrap() {
        if feature.get("name").and_then(|v| v.as_str()) == Some("InsertMate") {
            let mate = &mut feature["definition"]["operation"]["value"];
            mate["kind"] = cadmpeg_core::json!({
                "kind": "distance",
                "value": {"limits": dist_limits}
            });
        }
    }
    let dist_cadir = dir.path().join("limited_distance.cadir.json");
    std::fs::write(&dist_cadir, serde_json::to_string(&dist_doc).unwrap()).unwrap();

    let (mjcf, losses) = convert_with_report(
        &dist_cadir,
        &dir.path().join("dist.xml"),
        &dir.path().join("dist_mjcf_report.json"),
    );
    assert!(
        !losses.iter().any(|code| code == "mechanism/mate.open"),
        "unexpected mate.open: {losses:?}"
    );
    let slide_line = mjcf
        .lines()
        .find(|line| line.contains("<joint") && line.contains("type=\"slide\""))
        .unwrap_or_else(|| panic!("no slide joint in MJCF:\n{mjcf}"));
    let range = extract_attr(slide_line, "range")
        .unwrap_or_else(|| panic!("slide joint has no range: {slide_line}"));
    assert!(
        (parse_range_span(range) - 0.005).abs() < 1e-9,
        "expected 5 mm (0.005 m) slide range in MJCF, got {range}"
    );

    let (urdf, losses) = convert_with_report(
        &dist_cadir,
        &dir.path().join("dist.urdf"),
        &dir.path().join("dist_urdf_report.json"),
    );
    assert!(
        !losses.iter().any(|code| code == "mechanism/mate.open"),
        "unexpected mate.open: {losses:?}"
    );
    assert!(
        urdf.contains("type=\"prismatic\""),
        "no prismatic joint:\n{urdf}"
    );
    let limit_line = urdf
        .lines()
        .find(|line| line.contains("<limit"))
        .unwrap_or_else(|| panic!("no <limit> in URDF:\n{urdf}"));
    let lo: f64 = extract_attr(limit_line, "lower").unwrap().parse().unwrap();
    let hi: f64 = extract_attr(limit_line, "upper").unwrap().parse().unwrap();
    assert!(
        (hi - lo - 0.005).abs() < 1e-9,
        "expected 5 mm (0.005 m) prismatic range in URDF, got [{lo}, {hi}]"
    );

    let (usd, losses) = convert_with_report(
        &dist_cadir,
        &dir.path().join("dist.usda"),
        &dir.path().join("dist_usd_report.json"),
    );
    assert!(
        !losses.iter().any(|code| code == "mechanism/mate.open"),
        "unexpected mate.open: {losses:?}"
    );
    assert!(
        usd.contains("def PhysicsPrismaticJoint"),
        "no PhysicsPrismaticJoint in USD:\n{usd}"
    );
    let usd_lo = extract_usd_float(&usd, "physics:lowerLimit");
    let usd_hi = extract_usd_float(&usd, "physics:upperLimit");
    let meters_per_unit = extract_usd_float(&usd, "metersPerUnit");
    let expected_usd_span = 0.005 / meters_per_unit;
    assert!(
        (usd_hi - usd_lo - expected_usd_span).abs() < 1e-6,
        "expected {expected_usd_span} prismatic range in USD, got [{usd_lo}, {usd_hi}]"
    );

    // 2. Angle mate [0, 90 deg] added to M02b.AD_ASM hinge -> 90 deg hinge in MJCF, URDF, USD.
    let mut ang_doc = base_doc.clone();
    let insert_mate = ang_doc["design"]["features"]
        .as_array()
        .unwrap()
        .iter()
        .find(|f| f.get("name").and_then(|v| v.as_str()) == Some("InsertMate"))
        .cloned()
        .expect("InsertMate");
    let mut ang_feature = insert_mate.clone();
    ang_feature["id"] = cadmpeg_core::json!("alibre:design:feature#999");
    ang_feature["name"] = cadmpeg_core::json!("HingeAngleLimit");
    {
        let joint = ang_feature["definition"]["operation"]["value"]
            .as_object_mut()
            .unwrap();
        joint.remove("alignment");
        for conn in joint["connectors"].as_array_mut().unwrap() {
            conn["resolved"]["normal"] = cadmpeg_core::json!({"x": 1.0, "y": 0.0, "z": 0.0});
            conn["resolved"]["x_axis"] = cadmpeg_core::json!({"x": 0.0, "y": 1.0, "z": 0.0});
        }
        joint.insert(
            "kind".to_owned(),
            cadmpeg_core::json!({
                "kind": "angle",
                "value": {
                    "limits": {
                        "min": {"kind": "literal", "value": 0.0},
                        "max": {"kind": "literal", "value": std::f64::consts::FRAC_PI_2}
                    }
                }
            }),
        );
    }
    ang_doc["design"]["features"]
        .as_array_mut()
        .unwrap()
        .push(ang_feature);
    for container in ang_doc["design"]["containers"].as_array_mut().unwrap() {
        if let Some(members) = container["value"]["members"].as_array_mut() {
            if members.iter().any(|m| {
                m.get("value").and_then(|v| v.as_str()) == Some("alibre:design:feature#116")
            }) {
                members.push(cadmpeg_core::json!({
                    "kind": "feature",
                    "value": "alibre:design:feature#999"
                }));
                break;
            }
        }
    }
    let ang_cadir = dir.path().join("limited_angle.cadir.json");
    std::fs::write(&ang_cadir, serde_json::to_string(&ang_doc).unwrap()).unwrap();

    let (mjcf, losses) = convert_with_report(
        &ang_cadir,
        &dir.path().join("ang.xml"),
        &dir.path().join("ang_mjcf_report.json"),
    );
    assert!(
        !losses.iter().any(|code| code == "mechanism/mate.open"),
        "unexpected mate.open: {losses:?}"
    );
    let hinge_line = mjcf
        .lines()
        .find(|line| line.contains("<joint") && line.contains("type=\"hinge\""))
        .unwrap_or_else(|| panic!("no hinge joint in MJCF:\n{mjcf}"));
    let range = extract_attr(hinge_line, "range")
        .unwrap_or_else(|| panic!("hinge joint has no range: {hinge_line}"));
    assert!(
        (parse_range_span(range) - std::f64::consts::FRAC_PI_2).abs() < 1e-6,
        "expected pi/2 hinge range in MJCF, got {range}"
    );

    let (urdf, losses) = convert_with_report(
        &ang_cadir,
        &dir.path().join("ang.urdf"),
        &dir.path().join("ang_urdf_report.json"),
    );
    assert!(
        !losses.iter().any(|code| code == "mechanism/mate.open"),
        "unexpected mate.open: {losses:?}"
    );
    assert!(
        urdf.contains("type=\"revolute\""),
        "no revolute joint:\n{urdf}"
    );
    let limit_line = urdf
        .lines()
        .find(|line| line.contains("<limit"))
        .unwrap_or_else(|| panic!("no <limit> in URDF:\n{urdf}"));
    let lo: f64 = extract_attr(limit_line, "lower").unwrap().parse().unwrap();
    let hi: f64 = extract_attr(limit_line, "upper").unwrap().parse().unwrap();
    assert!(
        (hi - lo - std::f64::consts::FRAC_PI_2).abs() < 1e-6,
        "expected pi/2 revolute range in URDF, got [{lo}, {hi}]"
    );

    let (usd, losses) = convert_with_report(
        &ang_cadir,
        &dir.path().join("ang.usda"),
        &dir.path().join("ang_usd_report.json"),
    );
    assert!(
        !losses.iter().any(|code| code == "mechanism/mate.open"),
        "unexpected mate.open: {losses:?}"
    );
    assert!(
        usd.contains("def PhysicsRevoluteJoint"),
        "no PhysicsRevoluteJoint in USD:\n{usd}"
    );
    let usd_lo = extract_usd_float(&usd, "physics:lowerLimit");
    let usd_hi = extract_usd_float(&usd, "physics:upperLimit");
    assert!(
        (usd_hi - usd_lo - 90.0).abs() < 1e-4,
        "expected 90 deg revolute range in USD, got [{usd_lo}, {usd_hi}]"
    );

    // 3. Inventor-style limited Angle using Direction connectors (exact shape emitted by
    // cadmpeg-codec-inventor) -> 90 deg hinge in MJCF, URDF, and USD with no mate.open.
    let mut inv_ang_doc = base_doc.clone();
    let mut inv_ang_feature = insert_mate.clone();
    inv_ang_feature["id"] = cadmpeg_core::json!("inventor:design:feature#t-42");
    inv_ang_feature["name"] = cadmpeg_core::json!("InventorAngleLimit");
    {
        let joint = inv_ang_feature["definition"]["operation"]["value"]
            .as_object_mut()
            .unwrap();
        joint.remove("alignment");
        let dirs = [
            cadmpeg_core::json!({"x": 1.0, "y": 0.0, "z": 0.0}),
            cadmpeg_core::json!({"x": 0.75_f64.sqrt(), "y": 0.5, "z": 0.0}),
        ];
        for (conn, dir) in joint["connectors"]
            .as_array_mut()
            .unwrap()
            .iter_mut()
            .zip(dirs)
        {
            let obj = conn.as_object_mut().unwrap();
            obj.insert("kind".to_owned(), cadmpeg_core::json!("direction"));
            obj.insert("resolved".to_owned(), dir);
        }
        joint.insert(
            "kind".to_owned(),
            cadmpeg_core::json!({
                "kind": "angle",
                "value": {
                    "angle": {"kind": "literal", "value": 0.0},
                    "limits": {
                        "min": {"kind": "literal", "value": 0.0},
                        "max": {"kind": "literal", "value": std::f64::consts::FRAC_PI_2}
                    }
                }
            }),
        );
    }
    inv_ang_doc["design"]["features"]
        .as_array_mut()
        .unwrap()
        .push(inv_ang_feature);
    for container in inv_ang_doc["design"]["containers"].as_array_mut().unwrap() {
        if let Some(members) = container["value"]["members"].as_array_mut() {
            if members.iter().any(|m| {
                m.get("value").and_then(|v| v.as_str()) == Some("alibre:design:feature#116")
            }) {
                members.push(cadmpeg_core::json!({
                    "kind": "feature",
                    "value": "inventor:design:feature#t-42"
                }));
                break;
            }
        }
    }
    let inv_ang_cadir = dir.path().join("inventor_limited_angle.cadir.json");
    std::fs::write(&inv_ang_cadir, serde_json::to_string(&inv_ang_doc).unwrap()).unwrap();
    let (mjcf, losses) = convert_with_report(
        &inv_ang_cadir,
        &dir.path().join("inv_ang.xml"),
        &dir.path().join("inv_ang_mjcf_report.json"),
    );
    assert!(
        !losses.iter().any(|code| code == "mechanism/mate.open"),
        "unexpected mate.open: {losses:?}"
    );
    let hinge_line = mjcf
        .lines()
        .find(|line| line.contains("<joint") && line.contains("type=\"hinge\""))
        .unwrap_or_else(|| panic!("no hinge joint in MJCF:\n{mjcf}"));
    let range = extract_attr(hinge_line, "range")
        .unwrap_or_else(|| panic!("hinge joint has no range: {hinge_line}"));
    assert!(
        (parse_range_span(range) - std::f64::consts::FRAC_PI_2).abs() < 1e-6,
        "expected pi/2 hinge range in MJCF, got {range}"
    );
    let (urdf, losses) = convert_with_report(
        &inv_ang_cadir,
        &dir.path().join("inv_ang.urdf"),
        &dir.path().join("inv_ang_urdf_report.json"),
    );
    assert!(
        !losses.iter().any(|code| code == "mechanism/mate.open"),
        "unexpected mate.open: {losses:?}"
    );
    assert!(
        urdf.contains("type=\"revolute\""),
        "no revolute joint:\n{urdf}"
    );
    let (usd, losses) = convert_with_report(
        &inv_ang_cadir,
        &dir.path().join("inv_ang.usda"),
        &dir.path().join("inv_ang_usd_report.json"),
    );
    assert!(
        !losses.iter().any(|code| code == "mechanism/mate.open"),
        "unexpected mate.open: {losses:?}"
    );
    let usd_lo = extract_usd_float(&usd, "physics:lowerLimit");
    let usd_hi = extract_usd_float(&usd, "physics:upperLimit");
    assert!(
        (usd_hi - usd_lo - 90.0).abs() < 1e-4,
        "expected 90 deg revolute range in USD, got [{usd_lo}, {usd_hi}]"
    );

    // 4. Unmeasurable mate (tilted angle directions on hinge) stays in mechanism/mate.open.
    let mut bad_doc = ang_doc;
    for feature in bad_doc["design"]["features"].as_array_mut().unwrap() {
        if feature.get("id").and_then(|v| v.as_str()) == Some("alibre:design:feature#999") {
            let joint = &mut feature["definition"]["operation"]["value"];
            for conn in joint["connectors"].as_array_mut().unwrap() {
                conn["resolved"]["normal"] = cadmpeg_core::json!({
                    "x": std::f64::consts::FRAC_1_SQRT_2,
                    "y": 0.0,
                    "z": std::f64::consts::FRAC_1_SQRT_2
                });
            }
        }
    }
    let bad_cadir = dir.path().join("unmeasurable.cadir.json");
    std::fs::write(&bad_cadir, serde_json::to_string(&bad_doc).unwrap()).unwrap();
    let (_, losses) = convert_with_report(
        &bad_cadir,
        &dir.path().join("bad.xml"),
        &dir.path().join("bad_report.json"),
    );
    assert!(
        losses.iter().any(|code| code == "mechanism/mate.open"),
        "expected mechanism/mate.open for unmeasurable tilted angle mate, got {losses:?}"
    );
}

fn convert_usd_text(
    dir: &std::path::Path,
    source_name: &str,
    usda: &str,
    out_name: &str,
    report_name: &str,
) -> (String, serde_json::Value) {
    let input = dir.join(source_name);
    let output_path = dir.join(out_name);
    let report_path = dir.join(report_name);
    std::fs::write(&input, usda).expect("write usda");
    let output = cadmpeg()
        .arg("convert")
        .arg(&input)
        .args(["--force", "--report"])
        .arg(&report_path)
        .arg("-o")
        .arg(&output_path)
        .output()
        .expect("cadmpeg runs");
    let stderr = String::from_utf8_lossy(&output.stderr);
    assert_eq!(output.status.code(), Some(0), "{stderr}");
    let text = std::fs::read_to_string(&output_path).expect("output text");
    let report: serde_json::Value =
        serde_json::from_str(&std::fs::read_to_string(&report_path).expect("report"))
            .expect("report JSON");
    (text, report)
}

fn has_velocity_omitted(report: &serde_json::Value) -> bool {
    ["export", "simulation"].into_iter().any(|section| {
        report
            .get(section)
            .and_then(|value| {
                value
                    .get("losses")
                    .and_then(serde_json::Value::as_array)
                    .or_else(|| value.as_array())
            })
            .is_some_and(|losses| {
                losses.iter().any(|loss| {
                    loss["code"]["value"]["namespace"] == "mechanism"
                        && loss["code"]["value"]["code"] == "body.velocity-omitted"
                })
            })
    })
}

fn initial_qvel(mjcf: &str) -> Option<Vec<f64>> {
    let key = mjcf.split("<key name=\"initial\"").nth(1)?;
    let tag = key.split("/>").next()?;
    let raw = tag.split("qvel=\"").nth(1)?.split('"').next()?;
    Some(
        raw.split_ascii_whitespace()
            .map(|value| value.parse::<f64>().expect("qvel float"))
            .collect(),
    )
}

#[test]
fn starting_speeds_from_usd_write_mjcf_qvel_and_keep_urdf_report() {
    use std::f64::consts::FRAC_PI_2;

    let dir = tempdir().expect("temporary directory");

    // Issue #6449 reproducer: unrotated spinning cube.
    let spin_usda = r#"#usda 1.0
(
    metersPerUnit = 1
    upAxis = "Z"
)
def Cube "A" (prepend apiSchemas = ["PhysicsRigidBodyAPI", "PhysicsCollisionAPI"])
{
    double size = 0.1
    vector3f physics:angularVelocity = (0, 0, 90)
}
"#;
    let (spin_xml, spin_report) =
        convert_usd_text(dir.path(), "spin.usda", spin_usda, "spin.xml", "spin.json");
    assert!(!has_velocity_omitted(&spin_report), "{spin_report}");
    let qvel = initial_qvel(&spin_xml).expect("initial qvel in spin.xml");
    assert_eq!(qvel.len(), 6, "{qvel:?}");
    for (found, expected) in qvel.iter().zip([0.0, 0.0, 0.0, 0.0, 0.0, FRAC_PI_2]) {
        assert!((found - expected).abs() < 1e-6, "{qvel:?}");
    }

    // Same file to URDF keeps `mechanism/body.velocity-omitted` and matches no-speed XML.
    let (spin_urdf, urdf_report) = convert_usd_text(
        dir.path(),
        "spin.usda",
        spin_usda,
        "spin.urdf",
        "spin_urdf.json",
    );
    assert!(has_velocity_omitted(&urdf_report), "{urdf_report}");

    let still_usda = r#"#usda 1.0
(
    metersPerUnit = 1
    upAxis = "Z"
)
def Cube "A" (prepend apiSchemas = ["PhysicsRigidBodyAPI", "PhysicsCollisionAPI"])
{
    double size = 0.1
}
"#;
    let (still_xml, _) = convert_usd_text(
        dir.path(),
        "still.usda",
        still_usda,
        "still.xml",
        "still.json",
    );
    assert!(!still_xml.contains("<keyframe>"), "{still_xml}");
    let (still_urdf, _) = convert_usd_text(
        dir.path(),
        "still.usda",
        still_usda,
        "still.urdf",
        "still_urdf.json",
    );
    assert_eq!(
        spin_urdf.replace("spin_meshes/", "M/"),
        still_urdf.replace("still_meshes/", "M/")
    );

    // Rotated cube (+90 deg about X): world angular velocity (0, 0, 90) deg/s
    // becomes (0, pi/2, 0) rad/s in body-local frame, while linear velocity
    // (1, 0, 0) stays in world frame.
    let rotated_usda = r#"#usda 1.0
(
    metersPerUnit = 1
    upAxis = "Z"
)
def Cube "A" (prepend apiSchemas = ["PhysicsRigidBodyAPI", "PhysicsCollisionAPI"])
{
    double size = 0.1
    float xformOp:rotateX = 90
    uniform token[] xformOpOrder = ["xformOp:rotateX"]
    vector3f physics:velocity = (1, 0, 0)
    vector3f physics:angularVelocity = (0, 0, 90)
}
"#;
    let (rot_xml, rot_report) = convert_usd_text(
        dir.path(),
        "rotated.usda",
        rotated_usda,
        "rotated.xml",
        "rotated.json",
    );
    assert!(!has_velocity_omitted(&rot_report), "{rot_report}");
    let qvel = initial_qvel(&rot_xml).expect("initial qvel in rotated.xml");
    assert_eq!(qvel.len(), 6, "{qvel:?}");
    for (found, expected) in qvel.iter().zip([1.0, 0.0, 0.0, 0.0, FRAC_PI_2, 0.0]) {
        assert!((found - expected).abs() < 1e-6, "{qvel:?}");
    }

    // Wheel on a Z hinge: angular velocity projects into the 1-DOF hinge coordinate.
    let wheel_usda = r#"#usda 1.0
(
    metersPerUnit = 1
    upAxis = "Z"
)
def Xform "World"
{
    def Cube "Base" (prepend apiSchemas = ["PhysicsRigidBodyAPI", "PhysicsCollisionAPI"])
    {
        double size = 0.1
        bool physics:kinematicEnabled = 1
    }
    def Cylinder "Wheel" (prepend apiSchemas = ["PhysicsRigidBodyAPI", "PhysicsCollisionAPI"])
    {
        double radius = 0.1
        double height = 0.05
        vector3f physics:angularVelocity = (0, 0, 90)
    }
    def PhysicsRevoluteJoint "Axle"
    {
        rel physics:body0 = </World/Base>
        rel physics:body1 = </World/Wheel>
        uniform token physics:axis = "Z"
    }
}
"#;
    let (wheel_xml, wheel_report) = convert_usd_text(
        dir.path(),
        "wheel.usda",
        wheel_usda,
        "wheel.xml",
        "wheel.json",
    );
    assert!(!has_velocity_omitted(&wheel_report), "{wheel_report}");
    let qvel = initial_qvel(&wheel_xml).expect("initial qvel in wheel.xml");
    assert_eq!(qvel.len(), 1, "{qvel:?}");
    assert!((qvel[0] - FRAC_PI_2).abs() < 1e-6, "{qvel:?}");

    // Off-axis angular velocity on Z hinge is impossible: no qvel, keeps report.
    let bad_wheel_usda = wheel_usda.replace("(0, 0, 90)", "(90, 0, 0)");
    let (bad_xml, bad_report) = convert_usd_text(
        dir.path(),
        "bad_wheel.usda",
        &bad_wheel_usda,
        "bad_wheel.xml",
        "bad_wheel.json",
    );
    assert!(has_velocity_omitted(&bad_report), "{bad_report}");
    assert!(initial_qvel(&bad_xml).is_none(), "{bad_xml}");
}
