// SPDX-License-Identifier: Apache-2.0
//! Assembly mate work and mate diagnostic bounds (onshape.md §5).
use crate::test_support::{assembly::*, read_bytes, Report};
use cadmpeg_core::json;
use std::path::Path;

const WORK_LIMITED: &str = "onshape/assembly.mate-work-limited";
const AGGREGATED: &str = "onshape/assembly.mate-diagnostics-aggregated";
const FEATURE_UNSUPPORTED: &str = "onshape/assembly.feature-unsupported";

fn read(definition: serde_json::Value) -> (crate::reader::Model, Report) {
    let mut report = Report::default();
    let model = read_bytes(
        Path::new("synthetic.onshape-bundle"),
        &bundle(definition),
        &mut report,
    )
    .unwrap();
    (model, report)
}

fn count(report: &Report, code: &str) -> usize {
    report
        .losses()
        .iter()
        .filter(|loss| loss.code.as_deref() == Some(code))
        .count()
}

/// A mate whose parameter rows exhaust the 10,000 mate and parameter visits
/// stops the mate projection once, and the next feature is not read.
#[test]
fn mate_work_over_the_visit_bound_is_reported_once() {
    let mut heavy = mate("heavy", "FASTENED");
    let rows = vec![json!({"parameterId":"name","value":"heavy"}); crate::reader::ROWS];
    heavy["featureData"]["parameters"] = serde_json::Value::Array(rows);
    let mut definition = definition();
    definition["rootAssembly"]["features"] = json!([heavy, mate("later", "REVOLUTE")]);
    let (model, report) = read(definition);
    assert_eq!(count(&report, WORK_LIMITED), 1);
    assert_eq!(count(&report, AGGREGATED), 0);
    assert_eq!(joint_features(&model.ir).len(), 1);
}

/// Mate work at the visit bound is not limited.
#[test]
fn mate_work_within_the_visit_bound_is_not_limited() {
    let mut definition = definition();
    definition["rootAssembly"]["features"] =
        json!([mate("first", "FASTENED"), mate("second", "REVOLUTE")]);
    let (model, report) = read(definition);
    assert_eq!(count(&report, WORK_LIMITED), 0);
    assert_eq!(joint_features(&model.ir).len(), 2);
}

fn unsupported_features(count: usize) -> serde_json::Value {
    (0..count)
        .map(|index| json!({"id":format!("connector{index}"),"featureType":"mateConnector"}))
        .collect()
}

/// One assembly level keeps 16 mate diagnostics; the rest become one
/// aggregate note.
#[test]
fn mate_diagnostics_past_the_level_bound_are_aggregated_once() {
    let mut definition = definition();
    definition["rootAssembly"]["features"] = unsupported_features(20);
    let (_, report) = read(definition);
    assert_eq!(count(&report, FEATURE_UNSUPPORTED), 16);
    let aggregated: Vec<_> = report
        .losses()
        .iter()
        .filter(|loss| loss.code.as_deref() == Some(AGGREGATED))
        .collect();
    assert_eq!(aggregated.len(), 1);
    assert!(
        aggregated[0].detail.starts_with("4 additional mate diagnostics"),
        "{}",
        aggregated[0].detail
    );
    assert_eq!(count(&report, WORK_LIMITED), 0);
}

#[test]
fn mate_diagnostics_at_the_level_bound_are_not_aggregated() {
    let mut definition = definition();
    definition["rootAssembly"]["features"] = unsupported_features(16);
    let (_, report) = read(definition);
    assert_eq!(count(&report, FEATURE_UNSUPPORTED), 16);
    assert_eq!(count(&report, AGGREGATED), 0);
}
