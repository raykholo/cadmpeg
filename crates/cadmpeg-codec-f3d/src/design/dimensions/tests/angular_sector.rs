// SPDX-License-Identifier: Apache-2.0
//! The sector of the angle that an angular annotation frame measures.

use std::collections::HashMap;

use super::frame_fixtures::{annotation_frame, STREAM};
use super::sketch_entity;
use crate::design::dimensions::{angular_frame_sweep, annotation_angle_definition, ANGLE_KIND};
use crate::design::sketches::{AngleSweep, SketchConstraintDefinition, SketchGeometry};
use cadmpeg_ir::math::Point2;

const TOLERANCE: f64 = 1.0e-5;
const SIXTY_DEGREES: f64 = std::f64::consts::FRAC_PI_3;
const SUPPLEMENT: f64 = 2.0 * std::f64::consts::FRAC_PI_3;

/// A line of 10 mm from the origin in the direction `angle`.
fn line(angle: f64) -> SketchGeometry {
    SketchGeometry::line(
        Point2::new(0.0, 0.0),
        Point2::new(10.0 * angle.cos(), 10.0 * angle.sin()),
    )
    .unwrap()
}

/// The measurement of an angular frame whose lines store the positions
/// `[P0, P1, P2, P3]` in centimetres.
fn measurement(value: f64, quadrant: u32, positions: [[f64; 2]; 4]) -> Vec<u8> {
    let mut bytes = Vec::new();
    bytes.extend_from_slice(&value.to_le_bytes());
    bytes.extend_from_slice(&quadrant.to_le_bytes());
    bytes.extend_from_slice(&[0; 2]);
    bytes.extend_from_slice(&quadrant.to_le_bytes());
    for [u, v] in positions {
        for coordinate in [u, v, 0.0] {
            bytes.extend_from_slice(&coordinate.to_le_bytes());
        }
    }
    bytes.extend_from_slice(&[0; 32]);
    bytes
}

/// The end and the start of [`line`] in centimetres.
fn end_first(angle: f64) -> [[f64; 2]; 2] {
    [[angle.cos(), angle.sin()], [0.0, 0.0]]
}

fn positions(first: [[f64; 2]; 2], second: [[f64; 2]; 2]) -> [[f64; 2]; 4] {
    [first[0], first[1], second[0], second[1]]
}

fn reversed([a, b]: [[f64; 2]; 2]) -> [[f64; 2]; 2] {
    [b, a]
}

fn sweep(value: f64, quadrant: u32, stored: [[f64; 2]; 4]) -> Option<AngleSweep> {
    angular_frame_sweep(
        &measurement(value, quadrant, stored),
        [&line(0.0), &line(SIXTY_DEGREES)],
        value,
        TOLERANCE,
    )
}

#[test]
fn each_quadrant_names_one_sector_of_two_crossing_lines() {
    let stored = positions(end_first(0.0), end_first(SIXTY_DEGREES));
    let same = Some(AngleSweep {
        second_reversed: false,
        clockwise: false,
    });
    let opposed = Some(AngleSweep {
        second_reversed: true,
        clockwise: true,
    });
    assert_eq!(sweep(SIXTY_DEGREES, 0, stored), same);
    assert_eq!(sweep(SUPPLEMENT, 1, stored), opposed);
    assert_eq!(sweep(SIXTY_DEGREES, 2, stored), same);
    assert_eq!(sweep(SUPPLEMENT, 3, stored), opposed);
}

#[test]
fn a_line_that_stores_its_start_first_reverses_its_ray() {
    let (first, second) = (end_first(0.0), end_first(SIXTY_DEGREES));
    let both = positions(reversed(first), reversed(second));
    let one = positions(first, reversed(second));
    assert_eq!(
        sweep(SIXTY_DEGREES, 0, both),
        Some(AngleSweep {
            second_reversed: false,
            clockwise: false,
        })
    );
    assert_eq!(
        sweep(SUPPLEMENT, 0, one),
        Some(AngleSweep {
            second_reversed: true,
            clockwise: true,
        })
    );
    assert_eq!(sweep(SIXTY_DEGREES, 0, one), None);
}

#[test]
fn a_frame_that_disagrees_with_its_lines_names_no_sector() {
    let stored = positions(end_first(0.0), end_first(SIXTY_DEGREES));
    assert_eq!(sweep(SUPPLEMENT, 0, stored), None);
    assert_eq!(sweep(SIXTY_DEGREES, 4, stored), None);
    let exchanged = positions(end_first(SIXTY_DEGREES), end_first(0.0));
    assert_eq!(sweep(SIXTY_DEGREES, 0, exchanged), None);
    let coincident = positions([[1.0, 0.0]; 2], end_first(SIXTY_DEGREES));
    assert_eq!(sweep(SIXTY_DEGREES, 0, coincident), None);
    assert_eq!(
        angular_frame_sweep(
            &measurement(0.0, 0, positions(end_first(0.0), end_first(0.0))),
            [&line(0.0), &line(0.0)],
            0.0,
            TOLERANCE,
        ),
        None
    );
    let short = measurement(SIXTY_DEGREES, 0, stored);
    assert_eq!(
        angular_frame_sweep(
            &short[..90],
            [&line(0.0), &line(SIXTY_DEGREES)],
            SIXTY_DEGREES,
            TOLERANCE,
        ),
        None
    );
}

#[test]
fn an_angular_frame_states_its_lines_in_semantic_order() {
    let horizontal = sketch_entity("generated:test:line#horizontal", line(0.0));
    let sloped = sketch_entity("generated:test:line#sloped", line(SIXTY_DEGREES));
    let projected = HashMap::from([((STREAM, 40), &horizontal), ((STREAM, 41), &sloped)]);
    let parameter = |source_kind: &str| {
        crate::design::decode::parameters::parse_design_parameter_record(
            &crate::design::test_support::parameter_record(
                Some(21),
                "60 deg",
                source_kind,
                Some("deg"),
                "d1",
                SIXTY_DEGREES,
            ),
        )
        .expect("angular parameter")
    };
    let parameter_id = cadmpeg_ir::design::ids::ParameterId::mint("generated:test:parameter#0")
        .expect("identity grammar");
    let state = |source_kind: &str, mask: u64| {
        let mut bytes = measurement(
            SIXTY_DEGREES,
            0,
            positions(end_first(SIXTY_DEGREES), end_first(0.0)),
        );
        bytes.extend_from_slice(&mask.to_le_bytes());
        annotation_angle_definition(
            &annotation_frame(bytes, [40, 41], [41, 40]),
            STREAM,
            &projected,
            (&parameter(source_kind), &parameter_id),
            SIXTY_DEGREES,
            TOLERANCE,
        )
    };
    assert_eq!(
        state("Angular Dimension-2", ANGLE_KIND),
        Some(SketchConstraintDefinition::Angle {
            first: sloped.id().clone(),
            second: horizontal.id().clone(),
            sweep: Some(AngleSweep {
                second_reversed: false,
                clockwise: true,
            }),
            parameter: parameter_id.clone(),
        })
    );
    assert_eq!(state("Angular Dimension-2", 0x4000), None);
    assert_eq!(state("Linear Dimension-2", ANGLE_KIND), None);
}
