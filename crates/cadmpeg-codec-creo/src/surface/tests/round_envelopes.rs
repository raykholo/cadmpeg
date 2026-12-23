// SPDX-License-Identifier: Apache-2.0

use super::parameter_records;
use crate::axis::Axis;
use crate::scalar;
use crate::surface::cylinder_frame_readers::decode_complete_directrix_interval_cylinder_frame;
use crate::surface::{
    type24_envelope_radius, PositionalCylinderFrame, SurfaceBodyBoundary, SurfaceParameterRecord,
    Type24RoundEdgeEnvelope, Type24RoundEnvelope,
};

#[test]
fn decodes_structurally_delimited_type24_round_edge_envelope() {
    let mut body = vec![0x34, 0xe0, 0x00];
    body.extend_from_slice(&[0x56, 0, 0, 0, 0, 0, 0]);
    body.extend_from_slice(&[0x00, 0x12, 0x68]);
    body.extend_from_slice(&[0x6b, 0, 0, 0, 0, 0, 0]);
    body.extend_from_slice(&[0x0f, 0xe4, 0x2f, 0x00, 0x00]);
    body.extend_from_slice(&[0x0d, 0x2f, 0x00, 0x00, 0x0f]);
    body.extend_from_slice(&[0xf7, 0x17]);

    let record = SurfaceParameterRecord {
        surface_id: 7,
        body,
        scalar_tokens: Vec::new(),
        opaque_spans: Vec::new(),
        scalar_frames: Vec::new(),
        carrier: crate::surface::SurfaceParameterCarrier::Unresolved(
            crate::surface::SurfaceKind::Cylinder,
        ),
        boundary: SurfaceBodyBoundary::CompoundClose,
        offset: 0,
        type26_minor_radius: crate::surface::InlineType26MinorRadius::Absent,
        body_offset: 0,
    };

    assert_eq!(
        record.type24_round_edge_envelope(),
        Some(Type24RoundEdgeEnvelope {
            parameter_interval: [
                f64::from_be_bytes([0x3f, 0xc9, 0, 0, 0, 0, 0, 0]),
                f64::from_be_bytes([0x3f, 0xe0, 0, 0, 0, 0, 0, 0]),
            ],
            vertices: [[0.0, 1.0, 2.0], [-1.0, 2.0, 0.0]],
            generated_entity_reference: Some(0x17),
        })
    );
    assert!(crate::surface::SurfaceParameterRecord {
        carrier: crate::surface::SurfaceParameterCarrier::Unresolved(
            crate::surface::SurfaceKind::Cone
        ),
        ..record.clone()
    }
    .type24_round_edge_envelope()
    .is_none());
}

#[test]
fn round_edge_envelope_accepts_model_reference_shell() {
    let mut body = vec![0x32, 0xe4, 0, 0, 0, 0, 0, 0];
    body.extend_from_slice(&[0x0f, 0x12, 0xe4]);
    body.extend_from_slice(&[0x2d, 0x00, 0, 0, 0, 0, 0, 0]);
    body.extend_from_slice(&[0x46, 0x08, 0, 0, 0, 0, 0, 0]);
    body.push(0x0f);
    body.extend_from_slice(&[0x2d, 0x10, 0, 0, 0, 0, 0, 0]);
    body.extend_from_slice(&[0x46, 0x14, 0, 0, 0, 0, 0, 0]);
    body.push(0xe4);

    let parameter = SurfaceParameterRecord {
        surface_id: 7,
        body,
        scalar_tokens: Vec::new(),
        opaque_spans: Vec::new(),
        scalar_frames: Vec::new(),
        carrier: crate::surface::SurfaceParameterCarrier::Unresolved(
            crate::surface::SurfaceKind::Cylinder,
        ),
        boundary: SurfaceBodyBoundary::CompoundClose,
        offset: 0,
        type26_minor_radius: crate::surface::InlineType26MinorRadius::Absent,
        body_offset: 0,
    };
    let envelope = parameter
        .type24_round_edge_envelope()
        .expect("complete model-reference-shell round envelope");

    assert_eq!(envelope.parameter_interval, [0.0, 1.0]);
    assert_eq!(envelope.vertices, [[2.0, -3.0, 0.0], [4.0, -5.0, 1.0]]);

    let mut truncated = parameter;
    truncated.body.remove(7);
    assert!(truncated.type24_round_edge_envelope().is_none());
}

#[test]
fn round_edge_vertices_use_the_first_directrix_coordinate_lane() {
    let mut body = vec![0x18, 0x0f, 0x12, 0xe4];
    body.extend_from_slice(&[0x2d, 0x00, 0, 0, 0, 0, 0, 0]);
    body.extend_from_slice(&[0x46, 0x08, 0, 0, 0, 0, 0, 0]);
    body.push(0x0f);
    body.extend_from_slice(&[0x2d, 0x10, 0, 0, 0, 0, 0, 0]);
    body.extend_from_slice(&[0x46, 0x14, 0, 0, 0, 0, 0, 0]);
    body.push(0xe4);

    let parameter = SurfaceParameterRecord {
        surface_id: 7,
        body,
        scalar_tokens: Vec::new(),
        opaque_spans: Vec::new(),
        scalar_frames: Vec::new(),
        carrier: crate::surface::SurfaceParameterCarrier::Unresolved(
            crate::surface::SurfaceKind::Cylinder,
        ),
        boundary: SurfaceBodyBoundary::CompoundClose,
        offset: 0,
        type26_minor_radius: crate::surface::InlineType26MinorRadius::Absent,
        body_offset: 0,
    };
    let envelope = parameter
        .type24_round_edge_envelope()
        .expect("complete directrix-lane endpoint envelope");

    assert_eq!(envelope.parameter_interval, [0.0, 1.0]);
    assert_eq!(envelope.vertices, [[2.0, -3.0, 0.0], [4.0, -5.0, 1.0]]);
}

#[test]
fn complete_directrix_interval_cylinders_accept_selector_opener_variants() {
    let build = |opener: &[u8], values: [f64; 7]| {
        let mut body = opener.to_vec();
        for value in values {
            let raw = value.to_be_bytes();
            assert_eq!(raw[0], 0x40, "test value uses the positive directrix form");
            body.push(0x2d);
            body.extend_from_slice(&raw[1..]);
        }
        body.extend_from_slice(&[0xf7, 0x17, 0xe3, 0x99]);
        body
    };
    let values = [2.0, 2.0, 3.0, 4.0, 6.0, 5.0, 6.0];
    let expected = PositionalCylinderFrame::new(
        [4.0, 5.0, 2.0],
        [0.0, 0.0, 1.0],
        [1.0, 0.0, 0.0],
        2.0,
        Some(4.0),
    )
    .expect("valid positional cylinder frame");
    for opener in [
        &[0x18, 0xe4, 0x11][..],
        &[0x18, 0xe4, 0x00, 0x11, 0x07],
        &[0x00, 0x11, 0x07, 0x18, 0x13],
    ] {
        assert_eq!(
            decode_complete_directrix_interval_cylinder_frame(
                &build(opener, values),
                &scalar::ScalarCache::default(),
            ),
            Some(expected)
        );
    }
    let inconsistent_interval = build(&[0x18, 0xe4, 0x11], [2.0, 2.0, 3.0, 4.0, 6.0, 5.0, 7.0]);
    assert!(decode_complete_directrix_interval_cylinder_frame(
        &inconsistent_interval,
        &scalar::ScalarCache::default(),
    )
    .is_none());
}

#[test]
fn decodes_terminal_type24_round_radius() {
    let record = |body: &[u8]| {
        let mut payload = vec![7, 0x24, 4, 0x01, 0, 0];
        payload.extend_from_slice(body);
        payload.push(0xe3);
        parameter_records(&payload).remove(0)
    };
    let terminal = [0x18, 0x5e, 0x33, 0x33, 0x33, 0x33, 0x33, 0x80];
    assert!(
        (record(&terminal)
            .type24_round_radius(None)
            .expect("required invariant")
            - 0.3)
            .abs()
            < 1.0e-12
    );

    let mut replay_terminated = terminal.to_vec();
    replay_terminated.extend_from_slice(&[0xf7, 0x17]);
    assert!(
        (record(&replay_terminated)
            .type24_round_radius(None)
            .expect("required invariant")
            - 0.3)
            .abs()
            < 1.0e-12
    );

    let mut trailing_payload = terminal.to_vec();
    trailing_payload.push(0x18);
    assert!(record(&trailing_payload)
        .type24_round_radius(None)
        .is_none());
    let coordinate_terminal = [
        0x18, 0x2d, 0x45, 0x30, 0x89, 0xa0, 0x27, 0x52, 0x54, 0x12, 0x46, 0x16, 0xd9, 0xc0, 0xeb,
        0x43, 0x76, 0xac,
    ];
    assert!(record(&coordinate_terminal)
        .type24_round_radius(None)
        .is_none());
    assert!(crate::surface::SurfaceParameterRecord {
        carrier: crate::surface::SurfaceParameterCarrier::Unresolved(
            crate::surface::SurfaceKind::Plane
        ),
        ..record(&terminal)
    }
    .type24_round_radius(None)
    .is_none());
}

/// A cylinder of radius 3 and axial length 4 along z, as `u0 v0 u1 v1` and the
/// box corners. `2f` images: `08 00` is 3, `10 00` is 4, `18 00` is 6.
fn round_record(body: &[u8]) -> crate::surface::SurfaceParameterRecord {
    let mut payload = vec![7, 0x24, 4, 0x01, 0, 0];
    payload.extend_from_slice(body);
    payload.push(0xe3);
    parameter_records(&payload).remove(0)
}

const QUARTER_ROUND: [u8; 18] = [
    0x18, 0xe4, 0x12, 0x2f, 0x10, 0x00, 0x0f, 0x0f, 0x0f, 0x2f, 0x08, 0x00, 0x2f, 0x08, 0x00, 0x2f,
    0x10, 0x00,
];

const HALF_ROUND: [u8; 18] = [
    0x18, 0x0f, 0x11, 0x2f, 0x10, 0x00, 0x0f, 0x0f, 0x0f, 0x2f, 0x18, 0x00, 0x2f, 0x08, 0x00, 0x2f,
    0x10, 0x00,
];

#[test]
fn bounded_round_envelope_states_the_radius_and_no_cylinder() {
    for (body, quarter_turns) in [(QUARTER_ROUND, [0, 1]), (HALF_ROUND, [0, 2])] {
        let record = round_record(&body);
        let envelope = record.type24_round_envelope().expect("whole envelope");
        assert_eq!(envelope.quarter_turns, quarter_turns);
        assert_eq!(envelope.axial_bounds, [0.0, 4.0]);
        assert_eq!(record.type24_round_radius(Some(Axis::Z)), Some(3.0));
        assert_eq!(record.type24_round_radius(Some(Axis::X)), None);
        assert_eq!(record.type24_round_radius(None), None);
        assert!(record.positional_cylinder_frame().is_none());

        let mut referenced = body.to_vec();
        referenced.extend_from_slice(&[0xf7, 0x17]);
        assert_eq!(
            round_record(&referenced).type24_round_radius(Some(Axis::Z)),
            Some(3.0)
        );
    }
}

#[test]
fn tilted_cylinders_fit_the_box_rule_with_another_radius() {
    // A quarter turn, r = 1 and length 1, about an axis turned 45 degrees in
    // XY: the box spans the diagonal twice and 1 along z.
    let diagonal = std::f64::consts::SQRT_2;
    let quarter = Type24RoundEnvelope {
        quarter_turns: [0, 1],
        axial_bounds: [0.0, 1.0],
        extent_endpoints: [[0.0; 3], [diagonal, diagonal, 1.0]],
    };
    assert_eq!(type24_envelope_radius(quarter, Axis::Z), Some(diagonal));
    let half = std::f64::consts::FRAC_1_SQRT_2;
    assert_eq!(Axis::of_direction([half, half, 0.0]), None);
    // A half turn, r = 1 and length 2.122, tilted 3.6 degrees from z: the box
    // also reads as radius 1.122 about x.
    let tilted = Type24RoundEnvelope {
        quarter_turns: [0, 2],
        axial_bounds: [0.0, 2.122],
        extent_endpoints: [[0.0; 3], [2.122, 1.122, 2.244]],
    };
    let radius = type24_envelope_radius(tilted, Axis::X).expect("box pattern");
    assert!((radius - 1.122).abs() < 1.0e-12);
    let tilt = 3.6_f64.to_radians();
    assert_eq!(Axis::of_direction([tilt.sin(), 0.0, tilt.cos()]), None);
}

#[test]
fn bounded_round_envelope_refuses_other_sweeps() {
    for sweep in [0x14, 0x13, 0x18] {
        let mut body = HALF_ROUND;
        body[2] = sweep;
        assert_eq!(round_record(&body).type24_round_radius(Some(Axis::Z)), None);
    }
}

#[test]
fn bounded_round_envelope_refuses_spans_that_fit_no_arc() {
    // A quarter turn across box spans 6 and 3.
    let mut unequal = HALF_ROUND;
    unequal[2] = 0x12;
    assert_eq!(
        round_record(&unequal).type24_round_radius(Some(Axis::Z)),
        None
    );
    // A half turn across equal box spans.
    let mut equal = QUARTER_ROUND;
    equal[2] = 0x11;
    assert_eq!(
        round_record(&equal).type24_round_radius(Some(Axis::Z)),
        None
    );
    // No box span equals the axial length 5.
    let mut unowned_length = QUARTER_ROUND;
    unowned_length[3..6].copy_from_slice(&[0x2f, 0x14, 0x00]);
    assert_eq!(
        round_record(&unowned_length).type24_round_radius(Some(Axis::Z)),
        None
    );
}

#[test]
fn bounded_round_envelope_requires_the_whole_body() {
    let mut trailing = QUARTER_ROUND.to_vec();
    trailing.push(0x0f);
    assert!(round_record(&trailing).type24_round_envelope().is_none());
    assert!(round_record(&QUARTER_ROUND[..15])
        .type24_round_envelope()
        .is_none());
}

#[test]
fn withheld_cylinder_frame_leaves_the_row_unresolved() {
    let mut record = round_record(&QUARTER_ROUND);
    record.carrier = crate::surface::SurfaceParameterCarrier::Resolved(
        crate::surface::InlineSurfaceCarrier::Cylinder {
            frame: PositionalCylinderFrame::new(
                [0.0; 3],
                [0.0, 0.0, 1.0],
                [1.0, 0.0, 0.0],
                3.0,
                Some(4.0),
            )
            .expect("valid positional cylinder frame"),
            split_bounds: None,
        },
    );
    record.withhold_cylinder_frame();
    assert!(record.positional_cylinder_frame().is_none());
}
