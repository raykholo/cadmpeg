// SPDX-License-Identifier: Apache-2.0
//! End-to-end `SolidCraft` screw-on-cylindrical-joint conversion to MJCF and URDF.

use std::f64::consts::TAU;

use cadmpeg_core::json;
use tempfile::tempdir;

use crate::binary_support::{cadmpeg, read_json};

fn solidcraft_lead_screw(pitch: &str, reverse: bool) -> serde_json::Value {
    let identity = json!([
        [1.0, 0.0, 0.0, 0.0],
        [0.0, 1.0, 0.0, 0.0],
        [0.0, 0.0, 1.0, 0.0],
        [0.0, 0.0, 0.0, 1.0]
    ]);
    let snap = json!({
        "type": "frame",
        "origin": [0.0, 0.0, 0.0],
        "x": [1.0, 0.0, 0.0],
        "z": [0.0, 0.0, 1.0]
    });
    json!({
        "format": "solidcraft/87",
        "name": "LeadScrew",
        "units": "mm",
        "params": [],
        "features": [],
        "components": [
            {"id": 1, "name": "Shaft", "parent": 0},
            {"id": 2, "name": "Nut", "parent": 0}
        ],
        "occurrences": [
            {"id": 1, "component": 1, "parent": 0, "name": "Shaft:1",
             "transform": identity, "grounded": true},
            {"id": 2, "component": 2, "parent": 0, "name": "Nut:1",
             "transform": identity, "grounded": false}
        ],
        "assembly": {
            "joints": [
                {
                    "id": 1,
                    "name": "Lead",
                    "kind": "cylindrical",
                    "values": [0.0, 0.0],
                    "limits": [null, null],
                    "a": {"occurrence": 1, "snap": snap},
                    "b": {"occurrence": 2, "snap": snap},
                    "flip": false,
                    "offset": 0.0,
                    "offset_xy": [0.0, 0.0],
                    "angle": 0.0,
                    "suppressed": false
                }
            ],
            "links": [
                {
                    "a": 1,
                    "ia": 0,
                    "b": 1,
                    "ib": 1,
                    "ratio": if reverse { -5.0 / TAU } else { 5.0 / TAU },
                    "coupling": {
                        "type": "screw",
                        "pitch": pitch,
                        "reverse": reverse
                    }
                }
            ]
        }
    })
}

fn attr<'a>(line: &'a str, name: &str) -> Option<&'a str> {
    let key = format!("{name}=\"");
    let rest = line.split_once(&key)?.1;
    rest.split('"').next()
}

fn loss_codes(report: &serde_json::Value) -> Vec<String> {
    let sim = report["simulation"].as_array().into_iter().flatten();
    let exp = report["export"]["losses"].as_array().into_iter().flatten();
    sim.chain(exp)
        .filter_map(|loss| {
            let value = &loss["code"]["value"];
            Some(format!(
                "{}/{}",
                value["namespace"].as_str()?,
                value["code"].as_str()?
            ))
        })
        .collect()
}

#[test]
fn solidcraft_screw_on_cylindrical_joint_couples_in_mjcf_and_urdf() {
    let expected_rate = 0.005 / TAU;
    for (pitch, reverse, expected) in [
        ("5 mm", false, Some(expected_rate)),
        ("5 mm", true, Some(-expected_rate)),
        ("0 mm", false, None),
    ] {
        let dir = tempdir().expect("tempdir");
        let input = dir.path().join("lead.sc");
        std::fs::write(
            &input,
            serde_json::to_vec(&solidcraft_lead_screw(pitch, reverse)).unwrap(),
        )
        .unwrap();

        let mjcf_path = dir.path().join("lead.xml");
        let mjcf_report_path = dir.path().join("mjcf_report.json");
        let output = cadmpeg()
            .arg("convert")
            .arg(&input)
            .args(["--simulation", "--report"])
            .arg(&mjcf_report_path)
            .arg("-o")
            .arg(&mjcf_path)
            .output()
            .expect("cadmpeg mjcf");
        assert!(
            output.status.success(),
            "{}",
            String::from_utf8_lossy(&output.stderr)
        );
        let mjcf = std::fs::read_to_string(&mjcf_path).unwrap();
        let mjcf_codes = loss_codes(&read_json(&mjcf_report_path));

        let urdf_path = dir.path().join("lead.urdf");
        let urdf_report_path = dir.path().join("urdf_report.json");
        let output = cadmpeg()
            .arg("convert")
            .arg(&input)
            .args(["--simulation", "--report"])
            .arg(&urdf_report_path)
            .arg("-o")
            .arg(&urdf_path)
            .output()
            .expect("cadmpeg urdf");
        assert!(
            output.status.success(),
            "{}",
            String::from_utf8_lossy(&output.stderr)
        );
        let urdf = std::fs::read_to_string(&urdf_path).unwrap();
        let urdf_codes = loss_codes(&read_json(&urdf_report_path));

        match expected {
            Some(rate) => {
                assert!(
                    !mjcf_codes
                        .iter()
                        .any(|code| code == "mechanism/coupling.not-in-model"),
                    "unexpected coupling loss in MJCF: {mjcf_codes:?}"
                );
                assert!(
                    !urdf_codes
                        .iter()
                        .any(|code| code == "mechanism/coupling.not-in-model"),
                    "unexpected coupling loss in URDF: {urdf_codes:?}"
                );

                let eq_line = mjcf
                    .lines()
                    .find(|line| line.contains("polycoef="))
                    .unwrap_or_else(|| panic!("no equality joint in {mjcf}"));
                assert_eq!(attr(eq_line, "joint1"), Some("Lead_turn"));
                assert_eq!(attr(eq_line, "joint2"), Some("Lead_slide"));
                let coefs: Vec<f64> = attr(eq_line, "polycoef")
                    .unwrap()
                    .split_ascii_whitespace()
                    .map(|value| value.parse().unwrap())
                    .collect();
                assert!(coefs[0].abs() < 1e-12, "{coefs:?}");
                assert!((coefs[1] - 1.0 / rate).abs() < 1e-6, "{coefs:?}");

                let mimic_line = urdf
                    .lines()
                    .find(|line| line.contains("<mimic "))
                    .unwrap_or_else(|| panic!("no mimic in {urdf}"));
                assert_eq!(attr(mimic_line, "joint"), Some("Lead_turn"));
                let mult: f64 = attr(mimic_line, "multiplier").unwrap().parse().unwrap();
                let offset: f64 = attr(mimic_line, "offset").unwrap().parse().unwrap();
                assert!((mult - rate).abs() < 1e-12, "{mult} != {rate}");
                assert!(offset.abs() < 1e-12, "{offset}");
            }
            None => {
                assert!(
                    mjcf_codes
                        .iter()
                        .any(|code| code == "mechanism/coupling.not-in-model"),
                    "expected coupling loss in MJCF: {mjcf_codes:?}"
                );
                assert!(
                    urdf_codes
                        .iter()
                        .any(|code| code == "mechanism/coupling.not-in-model"),
                    "expected coupling loss in URDF: {urdf_codes:?}"
                );
                assert!(!mjcf.contains("<equality>"), "{mjcf}");
                assert!(!urdf.contains("<mimic "), "{urdf}");
            }
        }
    }
}
