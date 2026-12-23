// SPDX-License-Identifier: Apache-2.0

use cadmpeg_ir::codec::DecodeResult;
use cadmpeg_ir::design::container::{Container, Rollback};
use cadmpeg_ir::design::evaluation::StateBase;
use cadmpeg_ir::design::feature::FeatureOperation;
use cadmpeg_ir::design::ops::sheet_metal::SheetMetalKind;
use cadmpeg_ir::design::refs::{Evaluated, Member, Position};

use super::decode;
use crate::flat_pattern::{container_id, feature_id};
use crate::test_support::{
    cube_partition, feature_document_streams, role_partition, swept_ring_partition,
    wire_members_partition, Feature,
};

const FOLDED: &str = "PARASOLID/STREAM0.P_B";
const FLAT: &str = "PARASOLID/STREAM0FLAT1.P_B";
const OTHER_UNREAD: &str = "partition.other-unread";
const FLAT_ASSUMED: &str = "partition.flat-assumed";
const ROLE_ASSUMED: &str = "body.role-assumed";

fn folded() -> (&'static str, Vec<u8>) {
    let partition = role_partition("MONIKER/BODY_ID_ATTRIB", "SE 7.0.0.1 Type86");
    (FOLDED, partition)
}

fn part(features: &[Feature<'_>], streams: &[(&str, Vec<u8>)]) -> DecodeResult {
    decode(feature_document_streams(features, None, &[], streams))
}

fn messages(result: &DecodeResult, code: &str) -> Vec<String> {
    result
        .report()
        .losses
        .iter()
        .filter(|loss| loss.code.local_code() == code)
        .map(|loss| loss.message.clone())
        .collect()
}

const TAB: &[Feature<'_>] = &[Feature::Part("JMProtrusionFunction")];

#[test]
fn a_flat_pattern_is_the_state_of_a_second_timeline() {
    let result = part(TAB, &[folded(), (FLAT, cube_partition())]);
    let ir = result.ir();
    let scope = &ir.design.scopes[0];
    assert_eq!(scope.roots.len(), 2);
    assert_eq!(scope.roots[1], container_id());
    let member = Member::Feature(feature_id());
    let flat = ir
        .design
        .containers
        .iter()
        .find(|container| *container.id() == container_id())
        .expect("the flat-pattern timeline");
    assert!(matches!(
        flat,
        Container::Ordered { members, rollback: Some(Rollback::End), .. }
            if *members == [member.clone()]
    ));
    let feature = ir
        .design
        .features
        .iter()
        .find(|feature| feature.id == feature_id())
        .expect("the flat-pattern feature");
    assert!(matches!(
        &feature.definition.operation,
        FeatureOperation::SheetMetal(sheet)
            if sheet.kind == SheetMetalKind::FlatPattern { fixed: None }
    ));
    let [evaluation] = ir.design.evaluations.as_slice() else {
        panic!("one stored state");
    };
    assert_eq!(evaluation.of, Evaluated::State(Position::After(member)));
    let content = evaluation.content.as_ref().expect("the flat body");
    assert_eq!(content.base, StateBase::Empty);
    assert_eq!(content.delta.records.bodies.len(), 1);
    assert_eq!(content.delta.records.faces.len(), 6);
    assert_eq!(messages(&result, FLAT_ASSUMED).len(), 1);
    assert!(messages(&result, OTHER_UNREAD).is_empty());
    let report = cadmpeg_ir::validate::validate_neutral(ir).unwrap();
    assert!(report.is_ok(), "{:?}", report.findings);
}

#[test]
fn a_flat_pattern_adds_no_body_to_the_design() {
    let alone = part(TAB, &[folded()]);
    // The order of the streams does not select the design body.
    for streams in [
        [folded(), (FLAT, cube_partition())],
        [(FLAT, cube_partition()), folded()],
    ] {
        let result = part(TAB, &streams);
        let (ir, expected) = (result.ir(), alone.ir());
        assert_eq!(ir.geometry.bodies.len(), 1);
        assert_eq!(ir.geometry.faces.len(), expected.geometry.faces.len());
        assert_eq!(ir.tolerances, expected.tolerances);
        let body = &ir.geometry.bodies[0].id;
        let root = ir
            .model
            .product_definitions
            .iter()
            .find(|definition| definition.is_root())
            .expect("the root definition");
        assert_eq!(root.bodies.as_slice(), std::slice::from_ref(body));
        let scope = &ir.design.scopes[0];
        assert_eq!(scope.current.len(), 1);
        assert_eq!(
            scope.current[0].bodies.as_slice(),
            std::slice::from_ref(body)
        );
        let flat = ir.design.evaluations[0].content.as_ref().expect("content");
        assert_ne!(flat.delta.records.bodies[0].id, *body);
    }
}

#[test]
fn the_role_of_a_flat_body_is_no_assumption() {
    for (number, expected) in [
        (87, &[][..]),
        (86, &["body role 86 is read as a flat pattern"][..]),
    ] {
        let role = format!("SE 7.0.0.1 Type{number}");
        let flat = role_partition("MONIKER/BODY_ID_ATTRIB", &role);
        let result = part(TAB, &[folded(), (FLAT, flat)]);
        assert_eq!(messages(&result, FLAT_ASSUMED).len(), 1);
        assert_eq!(messages(&result, ROLE_ASSUMED), expected);
    }
}

#[test]
fn a_flat_body_keeps_its_procedural_surfaces() {
    const NULL_REAL: f64 = -3.14158e13;
    let result = part(TAB, &[folded(), (FLAT, swept_ring_partition(NULL_REAL))]);
    let ir = result.ir();
    let [evaluation] = ir.design.evaluations.as_slice() else {
        panic!("{:?}", messages(&result, OTHER_UNREAD));
    };
    let content = evaluation.content.as_ref().expect("the flat body");
    assert_eq!(content.delta.records.procedural_surfaces.len(), 1);
    assert!(ir.geometry.procedural_surfaces.is_empty());
    let report = cadmpeg_ir::validate::validate_neutral(ir).unwrap();
    assert!(report.is_ok(), "{:?}", report.findings);
}

#[test]
fn a_flat_partition_that_is_not_one_whole_solid_stays_unread() {
    let mut stopped = cube_partition();
    stopped.truncate(stopped.len() - 4);
    for (partition, reason) in [
        (wire_members_partition(false), "not a solid"),
        (stopped, "stops before the terminator"),
        (b"PS".to_vec(), FLAT),
    ] {
        let result = part(TAB, &[folded(), (FLAT, partition)]);
        let found = messages(&result, OTHER_UNREAD);
        assert_eq!(found.len(), 1);
        assert!(
            found[0].contains(FLAT) && found[0].contains(reason),
            "{found:?}"
        );
        assert!(messages(&result, FLAT_ASSUMED).is_empty());
        assert!(result.ir().design.evaluations.is_empty());
        assert_eq!(result.ir().design.scopes[0].roots.len(), 1);
        assert_eq!(result.ir().geometry.bodies.len(), 1);
    }
}

#[test]
fn several_flat_patterns_or_no_timeline_keep_the_loss() {
    let second = ("PARASOLID/STREAM0FLAT2.P_B", cube_partition());
    let several = part(TAB, &[folded(), (FLAT, cube_partition()), second]);
    let no_timeline = part(&[], &[folded(), (FLAT, cube_partition())]);
    for (result, count) in [(several, 2), (no_timeline, 1)] {
        let found = messages(&result, OTHER_UNREAD);
        assert_eq!(found.len(), 1);
        assert_eq!(found[0].matches("PARASOLID/STREAM0FLAT").count(), count);
        assert!(result.ir().design.evaluations.is_empty());
        assert_eq!(result.ir().geometry.bodies.len(), 1);
    }
}

#[test]
fn a_sketch_partition_stays_unread_beside_a_flat_pattern() {
    let sketch = ("PARASOLID/SKETCH.P_B", cube_partition());
    let result = part(TAB, &[folded(), sketch, (FLAT, cube_partition())]);
    let found = messages(&result, OTHER_UNREAD);
    assert_eq!(found.len(), 1);
    assert!(found[0].contains("SKETCH.P_B") && !found[0].contains("FLAT"));
    assert_eq!(result.ir().design.evaluations.len(), 1);
    assert_eq!(result.ir().geometry.bodies.len(), 1);
}
