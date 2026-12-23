// SPDX-License-Identifier: Apache-2.0
#![allow(clippy::unwrap_used)]

use cadmpeg_ir::codec::DecodeResult;
use cadmpeg_ir::design::construction::{AxisValue, PlaneValue};
use cadmpeg_ir::design::dimension::Dimension;
use cadmpeg_ir::design::ops::shared::{Alignment, Joint, JointConnector, JointKind};
use cadmpeg_ir::design::options::NativeOption;
use cadmpeg_ir::math::{Point3, Vector3};

use super::super::tests::{
    axial, count, decode_with, joints, messages, records, short, typed_joint, FIRST, PICKS, SECOND,
};
use super::{membassy, ref_plane, PickGeometry};
use crate::test_support::{
    axis_pick_bytes, old_pick_bytes, plane_pick_bytes, point_pick_bytes, ref_plane_bytes,
    OccurrenceSpec, RelationSpec, PICK_FORM, PROXY_FORM, REF_PLANE_FORM,
};

const EPS: f64 = 1e-9;
const X: [f64; 3] = [1.0, 0.0, 0.0];
const Y: [f64; 3] = [0.0, 1.0, 0.0];
const Z: [f64; 3] = [0.0, 0.0, 1.0];
const MINUS_X: [f64; 3] = [-1.0, 0.0, 0.0];

/// The first occurrence at identity. The second is turned a quarter turn about
/// z and moved 10 mm along x: its local y axis is the assembly -x axis.
fn occurrences() -> [OccurrenceSpec; 2] {
    let mut first = OccurrenceSpec::at_identity(FIRST, 10);
    first.state = 4;
    let mut second = OccurrenceSpec::at_identity(SECOND, 11);
    second.state = 4;
    second.rotation = [0.0, 1.0, 0.0, -1.0, 0.0, 0.0, 0.0, 0.0, 1.0];
    second.translation = [0.01, 0.0, 0.0];
    [first, second]
}

/// The object of a pick from its bytes, the frame included.
fn object(index: usize, form: u16, bytes: &[u8]) -> RelationSpec {
    RelationSpec::Raw {
        id: PICKS[index],
        form,
        bytes: bytes[8..].to_vec(),
    }
}

fn decode(relation: RelationSpec, first: &[u8], second: &[u8]) -> DecodeResult {
    decode_with(
        &occurrences(),
        &[
            object(0, PICK_FORM, first),
            object(1, PICK_FORM, second),
            relation,
        ],
        &[],
    )
}

fn planar(operands: [u32; 2], flags: u32, offset: f64) -> RelationSpec {
    RelationSpec::Planar {
        id: 31,
        operands,
        picks: PICKS,
        offset,
        flags,
        dimension: 50,
    }
}

fn point_relation(flags: u32) -> RelationSpec {
    RelationSpec::Point {
        id: 35,
        operands: [SECOND, FIRST],
        picks: PICKS,
        selectors: [0, 0],
        flags,
    }
}

/// The one joint of a document whose relation is typed.
fn only_joint(result: &DecodeResult) -> &Joint {
    assert_eq!(count(result, "assembly.relation-not-typed"), 0);
    assert_eq!(count(result, "assembly.relation-unread"), 0);
    let joints = joints(result);
    assert_eq!(joints.len(), 1);
    typed_joint(joints[0])
}

/// Require that the relation stays a native record for `reason`.
fn native_only(result: &DecodeResult, reason: &str) {
    assert!(joints(result).is_empty());
    assert_eq!(records(result).len(), 1);
    let notes = messages(result, "assembly.relation-not-typed");
    assert_eq!(notes.len(), 1);
    assert!(notes[0].contains(reason), "{}", notes[0]);
}

fn plane(connector: &JointConnector) -> &PlaneValue {
    let JointConnector::Plane(plane) = connector else {
        panic!("a plane")
    };
    assert_eq!(plane.inputs.len(), 1);
    plane.resolved.as_ref().unwrap()
}

fn axis(connector: &JointConnector) -> &AxisValue {
    let JointConnector::Axis(axis) = connector else {
        panic!("an axis")
    };
    axis.resolved.as_ref().unwrap()
}

fn near(actual: Point3, expected: [f64; 3]) {
    let [x, y, z] = expected;
    assert!(actual.distance(Point3::new(x, y, z)) <= EPS);
}

fn along(actual: impl Into<Vector3>, expected: [f64; 3]) {
    let actual = actual.into();
    let [x, y, z] = expected;
    assert!((actual.dot(Vector3::new(x, y, z)) - 1.0).abs() <= EPS);
}

fn coincident_offset(joint: &Joint) -> f64 {
    let JointKind::Coincident {
        offset: Some(Dimension::Literal(offset)),
    } = &joint.kind
    else {
        panic!("a coincident joint with an offset")
    };
    offset.get()
}

#[test]
fn a_planar_relation_states_a_coincident_joint_with_its_offset() {
    // The first plane is at x = 8 mm with the normal -x, the second at 3 mm.
    let first = plane_pick_bytes([0.0, 0.002, 0.0], Y);
    for (normal, flags, alignment) in [
        (X, 0x3002, Alignment::Opposed),
        (MINUS_X, 0x3000, Alignment::Aligned),
    ] {
        let second = plane_pick_bytes([0.003, 0.007, 0.0], normal);
        let result = decode(planar([SECOND, FIRST], flags, 0.005), &first, &second);
        let joint = only_joint(&result);
        assert!((coincident_offset(joint) - 5.0).abs() <= EPS);
        assert_eq!(joint.alignment, Some(alignment));
        let [one, other] = &joint.connectors;
        near(plane(one).origin.get(), [0.0, 2.0, 0.0]);
        along(plane(one).normal, Y);
        near(plane(other).origin.get(), [3.0, 7.0, 0.0]);
        along(plane(other).normal, normal);
    }
}

#[test]
fn a_planar_offset_against_the_first_normal_is_negative() {
    let first = plane_pick_bytes([0.0, 0.002, 0.0], Y);
    let second = plane_pick_bytes([0.012, 0.0, 0.0], X);
    let result = decode(planar([SECOND, FIRST], 0x3002, -0.004), &first, &second);
    assert!((coincident_offset(only_joint(&result)) + 4.0).abs() <= EPS);
}

#[test]
fn a_planar_relation_that_the_placements_do_not_satisfy_stays_native() {
    let first = plane_pick_bytes([0.0, 0.002, 0.0], Y);
    let second = plane_pick_bytes([0.003, 0.0, 0.0], X);
    for (flags, offset) in [(0x3002, 0.004), (0x3000, 0.005), (0x3004, 0.005)] {
        let result = decode(planar([SECOND, FIRST], flags, offset), &first, &second);
        native_only(&result, "do not satisfy");
    }
}

#[test]
fn a_suppressed_relation_states_a_suppressed_joint_without_the_placement_check() {
    let first = plane_pick_bytes([0.0, 0.002, 0.0], Y);
    let second = plane_pick_bytes([0.003, 0.0, 0.0], X);
    let result = decode(
        RelationSpec::Patched {
            spec: Box::new(planar([SECOND, FIRST], 0x3002, 0.004)),
            at: 40,
            bytes: 0x8000_0200_u32.to_le_bytes().to_vec(),
        },
        &first,
        &second,
    );
    assert!((coincident_offset(only_joint(&result)) - 4.0).abs() <= EPS);
    assert_eq!(
        joints(&result)[0].suppressed,
        Some(Dimension::Literal(true))
    );
}

#[test]
fn a_free_planar_offset_states_a_parallel_joint() {
    let first = plane_pick_bytes([0.0, 0.002, 0.0], Y);
    let second = plane_pick_bytes([0.003, 0.0, 0.0], X);
    let result = decode(planar([SECOND, FIRST], 0x3006, 0.021), &first, &second);
    let joint = only_joint(&result);
    assert_eq!(joint.kind, JointKind::Parallel);
    assert_eq!(joint.alignment, Some(Alignment::Opposed));
}

#[test]
fn an_axial_relation_states_a_concentric_joint_in_the_placed_sense() {
    // The first axis is the line y = 4 mm along x; its local direction is ∓y.
    let first = axis_pick_bytes(23, [0.004, 0.0, 0.0], Y);
    for tag in [3, 23, 30] {
        for (direction, alignment) in [(X, Alignment::Opposed), (MINUS_X, Alignment::Aligned)] {
            let second = axis_pick_bytes(tag, [0.05, 0.004, 0.0], direction);
            let result = decode(axial(0x8000_3008, 0.0), &first, &second);
            let joint = only_joint(&result);
            assert_eq!(joint.kind, JointKind::Concentric);
            assert_eq!(joint.alignment, Some(alignment));
            assert_eq!(
                joint.native_options[&cadmpeg_ir::codec_name!("solidedge:lock-rotation")],
                NativeOption::Bool(Dimension::Literal(true))
            );
            near(axis(&joint.connectors[0]).origin.get(), [4.0, 0.0, 0.0]);
            along(axis(&joint.connectors[1]).direction, direction);
        }
    }
}

#[test]
fn axes_that_are_not_one_line_state_no_joint() {
    let first = axis_pick_bytes(23, [0.004, 0.0, 0.0], Y);
    let apart = axis_pick_bytes(23, [0.0, 0.005, 0.0], X);
    native_only(
        &decode(axial(0x3000, 0.0), &first, &apart),
        "do not satisfy",
    );
    let across = axis_pick_bytes(23, [0.0, 0.004, 0.0], Z);
    native_only(
        &decode(axial(0x3000, 0.0), &first, &across),
        "do not satisfy",
    );
    native_only(
        &decode(axial(0x3000, 0.001), &first, &apart),
        "parallel axes",
    );
}

#[test]
fn an_axial_relation_with_a_plane_pick_stays_native() {
    let first = axis_pick_bytes(23, [0.004, 0.0, 0.0], Y);
    let second = plane_pick_bytes([0.0, 0.004, 0.0], X);
    native_only(&decode(axial(0x3000, 0.0), &first, &second), "of kinds");
}

#[test]
fn short_relations_with_older_picks_state_joints() {
    let first = old_pick_bytes([0.0, 0.002, 0.0], Y);
    let second = old_pick_bytes([0.003, 0.0, 0.0], X);
    let mut fields = 0.005_f64.to_le_bytes().to_vec();
    fields.extend([1_u32, 0x3002].map(u32::to_le_bytes).concat());
    let result = decode(
        short(planar([SECOND, FIRST], 0, 0.0), 40, &fields),
        &first,
        &second,
    );
    let joint = only_joint(&result);
    assert!((coincident_offset(joint) - 5.0).abs() <= EPS);
    along(plane(&joint.connectors[1]).normal, X);

    let first = old_pick_bytes([0.004, 0.0, 0.0], Y);
    let second = old_pick_bytes([0.0, 0.004, 0.0], X);
    let fields = [1_u32, 0x3000].map(u32::to_le_bytes).concat();
    let result = decode(short(axial(0, 0.0), 32, &fields), &first, &second);
    let joint = only_joint(&result);
    assert_eq!(joint.kind, JointKind::Concentric);
    near(axis(&joint.connectors[1]).origin.get(), [0.0, 4.0, 0.0]);
}

#[test]
fn a_reference_plane_pick_states_a_plane_of_the_assembly() {
    let first = plane_pick_bytes([0.0, 0.002, 0.0], Y);
    for name in ["A", "Right (yz)"] {
        let result = decode_with(
            &occurrences(),
            &[
                object(0, PICK_FORM, &first),
                object(
                    1,
                    REF_PLANE_FORM,
                    &ref_plane_bytes(name, [[0.003, 0.0, 0.0], X, Z]),
                ),
                planar([SECOND, 0], 0x3002, 0.005),
            ],
            &[],
        );
        assert_eq!(count(&result, "assembly.ref-plane-pick-assumed"), 0);
        let joint = only_joint(&result);
        let JointConnector::Plane(second) = &joint.connectors[1] else {
            panic!("a plane")
        };
        near(plane(&joint.connectors[1]).origin.get(), [3.0, 0.0, 0.0]);
        along(plane(&joint.connectors[1]).x_axis, Z);
        let cadmpeg_ir::design::construction::InputReference::Picks(selection) =
            second.inputs[0].reference.as_ref().unwrap()
        else {
            panic!("a pick")
        };
        let cadmpeg_ir::design::selection::Picks::Named(members) = &selection.picks else {
            panic!("a named pick")
        };
        assert!(members.as_slice().iter().all(|pick| pick.context.is_none()));
    }
}

#[test]
fn a_reference_plane_needs_a_perpendicular_frame_inside_the_object() {
    let bytes = ref_plane_bytes("Top", [[0.0; 3], Z, X]);
    assert!(matches!(
        ref_plane(&bytes),
        Some(PickGeometry::Plane { .. })
    ));
    assert_eq!(ref_plane(&bytes[..24 + 2 * 3 + 71]), None);
    assert_eq!(ref_plane(&ref_plane_bytes("Top", [[0.0; 3], Z, Z])), None);
    let mut long = bytes;
    long[12..16].copy_from_slice(&u32::MAX.to_le_bytes());
    assert_eq!(ref_plane(&long), None);
}

#[test]
fn point_relations_state_the_point_on_its_target() {
    // The point is at (8, 0, 0) mm in the assembly.
    let at = point_pick_bytes([0.0, 0.002, 0.0]);
    let on_plane = decode(
        point_relation(0x3040),
        &at,
        &plane_pick_bytes([0.008, 0.03, 0.0], X),
    );
    let joint = only_joint(&on_plane);
    assert_eq!(joint.kind, JointKind::Coincident { offset: None });
    assert!(matches!(
        joint.connectors,
        [JointConnector::Plane(_), JointConnector::Point(_)]
    ));

    let on_axis = decode(
        point_relation(0x3040),
        &at,
        &axis_pick_bytes(3, [0.008, 0.0, 0.05], Z),
    );
    let joint = only_joint(&on_axis);
    assert_eq!(joint.kind, JointKind::PointOnAxis { distance: None });
    assert!(matches!(
        joint.connectors,
        [JointConnector::Point(_), JointConnector::Axis(_)]
    ));

    let on_point = decode(
        point_relation(0x3040),
        &at,
        &point_pick_bytes([0.008, 0.0, 0.0]),
    );
    assert_eq!(
        only_joint(&on_point).kind,
        JointKind::Coincident { offset: None }
    );

    native_only(
        &decode(
            point_relation(0x3040),
            &at,
            &point_pick_bytes([0.008, 0.001, 0.0]),
        ),
        "do not satisfy",
    );
    native_only(
        &decode(
            point_relation(0x0100_3040),
            &at,
            &point_pick_bytes([0.008, 0.0, 0.0]),
        ),
        "range limit",
    );
}

#[test]
fn a_topology_proxy_pick_keeps_the_relation_as_a_native_record() {
    let result = decode_with(
        &occurrences(),
        &[
            object(0, PICK_FORM, &plane_pick_bytes([0.0; 3], X)),
            object(1, PROXY_FORM, &[0; 40]),
            planar([SECOND, 0], 0x3000, 0.0),
        ],
        &[],
    );
    native_only(&result, "does not read");
    assert_eq!(count(&result, "assembly.relation-unread"), 0);
}

#[test]
fn an_occurrence_without_a_placement_states_no_joint() {
    let [first, mut second] = occurrences();
    second.unit = 2.0;
    let result = decode_with(
        &[first, second],
        &[
            object(0, PICK_FORM, &plane_pick_bytes([0.0; 3], X)),
            object(1, PICK_FORM, &plane_pick_bytes([0.0; 3], X)),
            planar([SECOND, FIRST], 0x3000, 0.0),
        ],
        &[],
    );
    native_only(&result, "placement does not read");
}

#[test]
fn a_pick_with_another_marker_or_a_direction_that_is_not_unit_does_not_read() {
    let bytes = plane_pick_bytes([0.0; 3], X);
    assert!(membassy(&bytes, false).is_some());
    let mut other = bytes.clone();
    other[8] = 0;
    assert_eq!(membassy(&other, false), None);
    assert_eq!(
        membassy(&plane_pick_bytes([0.0; 3], [1.0, 1.0, 0.0]), false),
        None
    );
    let mut unknown = bytes;
    unknown[22] = 99;
    assert_eq!(membassy(&unknown, false), None);
}
