// SPDX-License-Identifier: Apache-2.0

use super::*;

fn close(a: [f64; 3], b: [f64; 3]) -> bool {
    a.iter().zip(b).all(|(a, b)| (a - b).abs() < 1e-9)
}

#[test]
fn the_zero_angle_direction_is_perpendicular_to_the_axis() {
    for axis in [
        [1.0, 0.0, 0.0],
        [-1.0, 0.0, 0.0],
        [0.0, 1.0, 0.0],
        [0.0, 0.0, -1.0],
        [0.6, 0.0, 0.8],
    ] {
        let x = reference(axis).unwrap();
        assert!(x.iter().zip(axis).map(|(a, b)| a * b).sum::<f64>().abs() < 1e-12);
        assert!((x.iter().map(|v| v * v).sum::<f64>() - 1.0).abs() < 1e-12);
    }
}

#[test]
fn a_whole_turn_ends_above_the_start_with_the_tangent_of_the_rise_over_the_circumference() {
    let mut helix = Helix {
        frame: SketchFrame {
            origin: [0.0; 3],
            normal: [0.0, 0.0, 1.0],
            u_axis: [1.0, 0.0, 0.0],
        },
        start: [2.0, 0.0, 0.0],
        radius: 2.0,
        law: Law::PitchHeight {
            pitch: 10.0,
            height: 10.0,
        },
        hand: Hand::Right,
        on_face: false,
    };
    let (end, tangent) = helix.end().unwrap();
    assert!(close(end, [2.0, 0.0, 10.0]));
    let circumference = std::f64::consts::TAU * 2.0;
    let length = circumference.hypot(10.0);
    assert!(close(tangent, [0.0, circumference / length, 10.0 / length]));
    helix.hand = Hand::Left;
    let (_, left) = helix.end().unwrap();
    assert!(close(left, [0.0, -circumference / length, 10.0 / length]));
}

#[test]
fn a_half_turn_ends_opposite_the_start() {
    let helix = Helix {
        frame: SketchFrame {
            origin: [1.0, 1.0, 0.0],
            normal: [0.0, 0.0, 1.0],
            u_axis: [1.0, 0.0, 0.0],
        },
        start: [2.0, 1.0, 0.0],
        radius: 1.0,
        law: Law::HeightTurns {
            height: 1.0,
            turns: 0.5,
        },
        hand: Hand::Right,
        on_face: false,
    };
    let (end, _) = helix.end().unwrap();
    assert!(close(end, [0.0, 1.0, 1.0]));
}

#[test]
fn a_start_angle_turns_the_start_about_the_advance_direction() {
    for (z, expected) in [(1.0, [0.0, 1.0, 0.0]), (-1.0, [0.0, -1.0, 0.0])] {
        let x = turned([0.0, 0.0, z], [1.0, 0.0, 0.0], std::f64::consts::FRAC_PI_2);
        assert!(x.iter().zip(expected).all(|(a, b)| (a - b).abs() < 1e-12));
    }
}
