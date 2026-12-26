// SPDX-License-Identifier: Apache-2.0

use cadmpeg_ir::design::names::NativeNameValue;
use cadmpeg_ir::design::selection::{PickTarget, PrincipalEntity};

use crate::test_support::test_archive::assert_valid_document;
use crate::test_support::two_point_line::{
    assert_supported, coincident_picks, constructions, document, LINE_SHAPE,
};

const EPS_DIRECTION: f64 = 1.0e-12;

#[test]
fn two_point_line_on_an_origin_axis_needs_no_shape() {
    let decoded = document(r#"<Link obj="Y_Axis" sub=""/>"#, LINE_SHAPE);
    let ir = decoded.ir();
    assert_valid_document(ir);
    let (axis, frame) = constructions(ir);
    for inputs in [&axis.inputs, &frame.inputs] {
        let picks = coincident_picks(inputs);
        assert_eq!(picks.len(), 1);
        assert_eq!(
            picks[0].target,
            PickTarget::Principal {
                entity: PrincipalEntity::YAxis,
                container: None,
            }
        );
    }
    let axis = axis.resolved.as_ref().unwrap();
    let frame = frame.resolved.as_ref().unwrap();
    assert!(axis.origin.as_raw().x.abs() < EPS_DIRECTION);
    assert!(axis.origin.as_raw().z.abs() < EPS_DIRECTION);
    assert!((axis.direction.as_raw().y - 1.0).abs() < EPS_DIRECTION);
    assert!(frame.origin.as_raw().x.abs() < EPS_DIRECTION);
    assert!(frame.origin.as_raw().z.abs() < EPS_DIRECTION);
    assert!((frame.z_axis.as_raw().y - 1.0).abs() < EPS_DIRECTION);
    assert_supported(&decoded);
}

#[test]
fn two_point_line_on_a_straight_edge_is_coincident_with_the_edge() {
    let decoded = document(r#"<Link obj="Base" sub="Edge1"/>"#, LINE_SHAPE);
    let ir = decoded.ir();
    assert_valid_document(ir);
    let (axis, frame) = constructions(ir);
    for inputs in [&axis.inputs, &frame.inputs] {
        let picks = coincident_picks(inputs);
        assert_eq!(picks.len(), 1);
        assert!(matches!(
            &picks[0].target,
            PickTarget::Native { within: Some(_) }
        ));
        assert_eq!(
            picks[0].native.as_ref().unwrap().value,
            NativeNameValue::Text(cadmpeg_core::nonblank_literal!("Edge1"))
        );
    }
    assert!(axis.after.is_empty());
    assert!(frame.after.is_empty());
    let axis = axis.resolved.as_ref().unwrap();
    let frame = frame.resolved.as_ref().unwrap();
    assert!(axis.origin.as_raw().x.abs() < EPS_DIRECTION);
    assert!(axis.origin.as_raw().z.abs() < EPS_DIRECTION);
    assert!((axis.direction.as_raw().y - 1.0).abs() < EPS_DIRECTION);
    assert!(frame.origin.as_raw().x.abs() < EPS_DIRECTION);
    assert!(frame.origin.as_raw().z.abs() < EPS_DIRECTION);
    assert!((frame.z_axis.as_raw().y - 1.0).abs() < EPS_DIRECTION);
    assert_supported(&decoded);
}

#[test]
fn two_point_line_through_two_vertices_has_one_input_per_point() {
    let decoded = document(
        r#"<Link obj="Base" sub="Vertex1"/><Link obj="Base" sub="Vertex2"/>"#,
        LINE_SHAPE,
    );
    let ir = decoded.ir();
    assert_valid_document(ir);
    let (axis, frame) = constructions(ir);
    for inputs in [&axis.inputs, &frame.inputs] {
        let picks = coincident_picks(inputs);
        assert_eq!(picks.len(), 2);
        for (pick, name) in picks.iter().zip(["Vertex1", "Vertex2"]) {
            let NativeNameValue::Text(actual) = &pick.native.as_ref().unwrap().value else {
                panic!("vertex name");
            };
            assert_eq!(actual.as_str(), name);
        }
    }
    let axis = axis.resolved.as_ref().unwrap();
    let frame = frame.resolved.as_ref().unwrap();
    assert!(axis.origin.as_raw().x.abs() < EPS_DIRECTION);
    assert!(axis.origin.as_raw().z.abs() < EPS_DIRECTION);
    assert!((axis.direction.as_raw().y - 1.0).abs() < EPS_DIRECTION);
    assert!(frame.origin.as_raw().x.abs() < EPS_DIRECTION);
    assert!(frame.origin.as_raw().z.abs() < EPS_DIRECTION);
    assert!((frame.z_axis.as_raw().y - 1.0).abs() < EPS_DIRECTION);
    assert_supported(&decoded);
}

#[test]
fn two_point_line_keeps_unread_roles_for_unsupported_references() {
    let arc = LINE_SHAPE
        .replace("1 0 0 0 0 1 0\n", "2 0 0 0 0 0 1 1 0 0 0 1 0 1\n")
        .replace("Ve 0.001 0 0 0", "Ve 0.001 1 0 0")
        .replace("0 0 1 0 1001000 +3", "0 0 1.5707963267948966 0 1001000 +3");
    for (links, shape) in [
        (r#"<Link obj="Base" sub="Edge1"/>"#, arc.as_str()),
        (
            r#"<Link obj="Base" sub="Vertex1"/><Link obj="Base" sub="Vertex2"/><Link obj="Base" sub="Edge1"/>"#,
            LINE_SHAPE,
        ),
        (r#"<Link obj="Base" sub="Edge99"/>"#, LINE_SHAPE),
        (r#"<Link obj="Base" sub=""/>"#, LINE_SHAPE),
        (r#"<Link obj="Base" sub="Vertex1"/>"#, LINE_SHAPE),
        (
            r#"<Link obj="Base" sub="Vertex1"/><Link obj="Base" sub="Edge1"/>"#,
            LINE_SHAPE,
        ),
        (
            r#"<Link obj="Base" sub="Vertex1"/><Link obj="Base" sub="Vertex99"/>"#,
            LINE_SHAPE,
        ),
        (r#"<Link obj="Missing" sub="Edge1"/>"#, LINE_SHAPE),
    ] {
        let decoded = document(links, shape);
        assert_valid_document(decoded.ir());
        let (axis, frame) = constructions(decoded.ir());
        for inputs in [&axis.inputs, &frame.inputs] {
            assert_eq!(inputs.len(), 1, "{links}");
            assert!(inputs[0].role.is_none(), "{links}");
        }
        for code in [
            "feature.operand-not-transferred",
            "design.sketch-support-unread",
        ] {
            let loss = decoded
                .report()
                .losses
                .iter()
                .find(|loss| loss.code.local_code() == code)
                .unwrap_or_else(|| panic!("{links}: {code}"));
            let expected = if links.contains("Missing") {
                "is attached to an object that no design pick restates"
            } else {
                "is attached in mode TwoPointLine, which no input role of its references states"
            };
            assert!(loss.message.contains(expected), "{loss:?}");
        }
    }
}
