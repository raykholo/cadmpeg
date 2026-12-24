// SPDX-License-Identifier: Apache-2.0
use super::super::super::body::tests::{face_at, face_operand, place_last_parameter, state, STREAM};
use super::*;
use crate::records::feature::work_geometry::joint_origin::DesignJointOriginCarrierEvidence;
use cadmpeg_ir::design::construction::FrameValue;
use cadmpeg_ir::design::parameter::ParameterValue;
use cadmpeg_ir::scalar::FiniteReal;

const CONSTRUCTION: u32 = 42;
/// The carrier lengths with one input of the version-16 form, of the form that
/// stores the identity marker, and of the version-6 form.
const COUNTED: u64 = 388;
const IDENTITY: u64 = 260;
const SHORT: u64 = 369;
/// The roles of the four owners with their kinds and evaluated values.
const ROLES: [(&str, Quantity, f64); 4] = [
    ("OffsetX", Quantity::LENGTH, 1.0),
    ("OffsetY", Quantity::LENGTH, 2.0),
    ("OffsetZ", Quantity::LENGTH, -3.0),
    ("AngleZ", Quantity::ANGLE, 0.5),
];
const ASSUMED: &str = "feature.joint-origin-offset-axes-assumed";
const NATIVE: &str = "feature.coordinate-system-construction-native";

/// A joint origin whose carrier of `length` bytes stores `flip`.
fn origin(length: u64, flip: u8) -> DesignParameterScope {
    let mut scope = with_members(origin_scope(ROWS, Some(CONSTRUCTION)), vec![11, 12]);
    // The prefix starts at carrier offset 11 and the flip byte is at 67.
    let mut prefix = vec![0; 58];
    prefix[67 - 11] = flip;
    let DesignScopePayloadMut::JointOrigin(Some(stored)) = scope.payload_mut() else {
        panic!("joint origin scope")
    };
    stored.carrier = Some(DesignJointOriginCarrierEvidence {
        frame_length: length,
        prefix: prefix.into(),
        scope_backlink: [0; 11].into(),
    });
    scope
}

/// The design of `scope` with one evaluated parameter for each row of `rows`,
/// each held by an owner record that the scope lists.
fn with_rows(scope: DesignParameterScope, rows: &[(&str, Quantity, f64)]) -> Document {
    let mut document = Document::new([scope]);
    for (record, (role, quantity, value)) in (20..).zip(rows) {
        document = place_last_parameter(
            document.parameter(
                role,
                ValueKind::Quantity(*quantity),
                ParameterValue::Number(FiniteReal::new(*value).unwrap()),
            ),
            record,
            *value,
        );
    }
    document
}

/// The frame that `document` states, and its loss codes.
fn framed(document: &Document) -> (Construction<FrameValue>, Vec<String>) {
    let stated = document.stated();
    let codes = codes(&stated.losses)
        .into_iter()
        .map(str::to_owned)
        .collect::<Vec<_>>();
    let FeatureOperation::Datum(datum) = stated.operation else {
        panic!("expected a datum")
    };
    let DatumElement::Frame(frame) = datum.element else {
        panic!("expected a frame")
    };
    assert!(frame.resolved.is_some());
    (frame, codes)
}

/// The steps by the parameters of `document`, which holds them in the order of
/// `ROLES`.
fn expected(document: &Document, flipped: bool) -> Vec<PostStep> {
    let id = |row: usize| document.parameters[row].id.clone();
    let mut steps = vec![PostStep::Rotate {
        axis: FrameAxis::Z,
        angle: Dimension::Parameter(id(3)),
    }];
    if flipped {
        steps.push(PostStep::Rotate {
            axis: FrameAxis::X,
            angle: Dimension::Literal(Angle::new(std::f64::consts::PI).unwrap()),
        });
    }
    for (row, axis) in [FrameAxis::X, FrameAxis::Y, FrameAxis::Z]
        .into_iter()
        .enumerate()
    {
        steps.push(PostStep::Translate {
            axis,
            distance: Dimension::Parameter(id(row)),
        });
    }
    steps
}

#[test]
fn a_joint_origin_turns_by_its_angle_then_flips_then_moves_by_its_offsets() {
    for length in [COUNTED, IDENTITY] {
        for flipped in [false, true] {
            let document = with_rows(origin(length, u8::from(flipped)), &ROLES);
            let (frame, codes) = framed(&document);
            assert_eq!(frame.after, expected(&document, flipped), "{length}");
            assert_eq!(codes, [NATIVE, ASSUMED], "{length}");
        }
    }
}

#[test]
fn a_joint_origin_on_a_planar_face_assumes_no_offset_axes() {
    let mut scope = origin(COUNTED, 0);
    scope
        .try_edit(|draft| {
            draft.previous_history_state_id = Some(4);
            draft.layout_fixture_frame();
        })
        .unwrap();
    scope.input_states = vec![state(4, vec![face_at(7, 0.0)])];
    let mut document = with_rows(scope, &ROLES);
    document
        .records
        .design_face_operands
        .push(face_operand(CONSTRUCTION, 7));
    let (frame, codes) = framed(&document);
    assert_eq!(frame.after, expected(&document, false));
    assert!(codes.iter().any(|code| code == NATIVE));
    assert!(!codes.iter().any(|code| code == ASSUMED));
}

#[test]
fn a_joint_origin_without_a_flip_byte_states_no_steps() {
    for scope in [
        origin(SHORT, 0),
        origin(COUNTED, 2),
        with_members(origin_scope(ROWS, Some(CONSTRUCTION)), vec![11, 12]),
    ] {
        let (frame, codes) = framed(&with_rows(scope, &ROLES));
        assert!(frame.after.is_empty());
        assert_eq!(codes, [NATIVE]);
    }
}

#[test]
fn a_joint_origin_without_one_evaluated_parameter_of_each_role_states_no_steps() {
    let refused = |document: &Document| {
        let (frame, codes) = framed(document);
        assert!(frame.after.is_empty());
        assert_eq!(codes, [NATIVE]);
    };
    for absent in 0..ROLES.len() {
        let mut rows = ROLES.to_vec();
        rows.remove(absent);
        refused(&with_rows(origin(COUNTED, 0), &rows));
    }
    let mut twice = ROLES.to_vec();
    twice.push(ROLES[2]);
    refused(&with_rows(origin(COUNTED, 0), &twice));
    let mut angle_as_length = ROLES;
    angle_as_length[3].1 = Quantity::LENGTH;
    refused(&with_rows(origin(COUNTED, 0), &angle_as_length));
    let mut unevaluated = with_rows(origin(COUNTED, 0), &ROLES);
    unevaluated.parameters[1].value = None;
    refused(&unevaluated);
}

#[test]
fn a_parameter_that_another_scope_lists_moves_no_joint_origin() {
    let mut document = with_rows(origin(COUNTED, 0), &ROLES);
    let native = format!("{STREAM}:design-parameter#0");
    document.places.get_mut(&native).unwrap().list.1 += 1;
    let (frame, codes) = framed(&document);
    assert!(frame.after.is_empty());
    assert_eq!(codes, [NATIVE]);
}
