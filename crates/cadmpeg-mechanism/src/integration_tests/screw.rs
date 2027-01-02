// SPDX-License-Identifier: Apache-2.0
//! Lead screw couplings on a single cylindrical joint in a robot model.

use std::f64::consts::TAU;

use cadmpeg_ir::design::construction::FrameAxis;
use cadmpeg_ir::design::dimension::Dimension;
use cadmpeg_ir::design::feature::FeatureOperation;
use cadmpeg_ir::design::ops::shared::{
    Alignment, Coupling, DriveAxis, DriveMode, Joint, JointConnector, JointDrive, JointKind,
    JointMotion, JointOffset,
};
use cadmpeg_ir::design::selection::{Anchor, OrderedSelection, PickTarget, Picked};
use cadmpeg_ir::math::portable::Portable;
use cadmpeg_ir::math::Vector3;
use cadmpeg_ir::scalar::{FiniteReal, Length};
use cadmpeg_ir::transform::Transform;
use cadmpeg_ir::CadIr;
use cadmpeg_test_support::assembly::translation;
use cadmpeg_test_support::design::feature_id;

use super::{assembly, codes, ground, occurrence, pair, relate};
use crate::robot::{Freedom, Held, Hold, Link, Motion, Pose, Robot};

const MM: f64 = 1e-3;

fn robot(ir: &CadIr) -> (Robot, Vec<String>) {
    let ctx = cadmpeg_core::decode::test_support::service_decode_context();
    let (robot, losses) = Robot::of(&ctx, ir).expect("robot");
    let mut codes = codes(&losses);
    codes.retain(|code| code != "mechanism/density.assumed");
    (robot, codes)
}

fn frame(pose: &Pose) -> Transform {
    let [w, x, y, z] = pose.rotation;
    Transform::affine([
        [
            1.0 - 2.0 * (y * y + z * z),
            2.0 * (x * y - w * z),
            2.0 * (x * z + w * y),
            pose.position[0],
        ],
        [
            2.0 * (x * y + w * z),
            1.0 - 2.0 * (x * x + z * z),
            2.0 * (y * z - w * x),
            pose.position[1],
        ],
        [
            2.0 * (x * z - w * y),
            2.0 * (y * z + w * x),
            1.0 - 2.0 * (x * x + y * y),
            pose.position[2],
        ],
    ])
    .unwrap()
}

fn about(axis: [f64; 3], angle: f64) -> Transform {
    let (sin, cos) = (angle / 2.0).portable_sin_cos();
    frame(&Pose {
        position: [0.0; 3],
        rotation: [cos, sin * axis[0], sin * axis[1], sin * axis[2]],
    })
}

fn flip_z() -> Transform {
    Transform::affine([
        [1.0, 0.0, 0.0, 0.0],
        [0.0, -1.0, 0.0, 0.0],
        [0.0, 0.0, -1.0, 0.0],
    ])
    .unwrap()
}

fn align_x() -> Transform {
    Transform::affine([
        [0.0, 0.0, 1.0, 0.0],
        [0.0, 1.0, 0.0, 0.0],
        [-1.0, 0.0, 0.0, 0.0],
    ])
    .unwrap()
}

fn hold(link: &Link) -> &Hold {
    match &link.held {
        Held::By(hold) => hold,
        Held::Free(_) => panic!("{} is free", link.name),
    }
}

fn connector(on: &str, at: Transform) -> JointConnector {
    let path = (!on.is_empty()).then(|| [occurrence(on)].into_iter().collect());
    JointConnector::on_component(path, Anchor::Current, at)
}

fn add_joint(
    ir: &mut CadIr,
    key: &str,
    sides: [(&str, Transform); 2],
    motion: JointMotion,
    alignment: Option<Alignment>,
    drives: Vec<JointDrive>,
) {
    let joint = Joint {
        alignment,
        ..Joint::new(
            sides.map(|(on, at)| connector(on, at)),
            JointKind::Motion {
                motion,
                axes: None,
                offset: JointOffset::new(),
                limits: Vec::new(),
                drives,
            },
        )
    };
    relate(ir, "", key, FeatureOperation::Joint(Box::new(joint)));
}

fn add_screw(ir: &mut CadIr, key: &str, sides: [(&str, Transform); 2], pitch: Option<f64>) {
    let coupling = Coupling::Screw {
        pitch: pitch.and_then(|value| Length::new(value).map(Dimension::Literal)),
    };
    let joint = Joint::new(
        sides.map(|(on, at)| connector(on, at)),
        JointKind::Coupling {
            coupling,
            joints: None,
        },
    );
    relate(ir, "", key, FeatureOperation::Joint(Box::new(joint)));
}

/// Evaluates the pose of the held link in its parent when each freedom is at
/// `delta` from its document coordinate.
fn moved_pose(hold: &Hold, deltas: &[f64]) -> Transform {
    let [first, second] = &hold.joint.frames;
    let mut pose = frame(first);
    for (freedom, delta) in hold.joint.freedoms.iter().zip(deltas) {
        let value = freedom.at + *delta;
        let step = match freedom.motion {
            Motion::Slide => translation(
                freedom.axis[0] * value,
                freedom.axis[1] * value,
                freedom.axis[2] * value,
            ),
            Motion::Turn | Motion::Ball => about(freedom.axis, value),
        };
        pose = pose.compose(step).unwrap();
    }
    pose.compose(frame(second).try_inverse_affine().unwrap())
        .unwrap()
}

fn world_axis(hold: &Hold, freedom: &Freedom) -> Vector3 {
    let placed = frame(&hold.place);
    placed
        .apply_vector(Vector3::new(
            freedom.along[0],
            freedom.along[1],
            freedom.along[2],
        ))
        .unwrap()
        .get()
}

#[test]
fn right_handed_screw_on_cylindrical_joint_advances_pitch_per_turn() {
    let pitch_mm = 5.0;
    let expected_rate = pitch_mm * MM / TAU;
    for (joint_sides, joint_frame, alignment, screw_sides, screw_frames, axis) in [
        (
            ["a", "b"],
            Transform::identity(),
            None,
            ["a", "b"],
            [Transform::identity(), Transform::identity()],
            FrameAxis::Z,
        ),
        // Reversed connector order on the cylindrical joint (child_side == 0).
        (
            ["b", "a"],
            Transform::identity(),
            None,
            ["a", "b"],
            [Transform::identity(), Transform::identity()],
            FrameAxis::Z,
        ),
        // Reversed connector order on the screw coupling.
        (
            ["a", "b"],
            Transform::identity(),
            None,
            ["b", "a"],
            [Transform::identity(), Transform::identity()],
            FrameAxis::Z,
        ),
        // Opposed joint alignment and flipped coupling frame.
        (
            ["a", "b"],
            Transform::identity(),
            Some(Alignment::Opposed),
            ["a", "b"],
            [Transform::identity(), flip_z()],
            FrameAxis::Z,
        ),
        // Joint axis pointing along -Z with reversed joint connectors.
        (
            ["b", "a"],
            flip_z(),
            Some(Alignment::Aligned),
            ["b", "a"],
            [flip_z(), Transform::identity()],
            FrameAxis::Z,
        ),
        // Cylindrical joint along X with coupling connectors along X.
        (
            ["a", "b"],
            Transform::identity(),
            None,
            ["a", "b"],
            [align_x(), align_x()],
            FrameAxis::X,
        ),
    ] {
        let mut ir = pair();
        // Place both parts coaxially at origin.
        for placed in &mut ir.model.occurrences {
            placed.transform = Some(
                if alignment == Some(Alignment::Opposed) && placed.id == occurrence("b") {
                    flip_z()
                } else {
                    Transform::identity()
                },
            );
        }
        ground(&mut ir, "", "a");
        add_joint(
            &mut ir,
            "lead",
            [(joint_sides[0], joint_frame), (joint_sides[1], joint_frame)],
            JointMotion::Cylindrical { axis },
            alignment,
            Vec::new(),
        );
        add_screw(
            &mut ir,
            "screw",
            [
                (screw_sides[0], screw_frames[0]),
                (screw_sides[1], screw_frames[1]),
            ],
            Some(pitch_mm),
        );

        let (robot, codes) = robot(&ir);
        assert!(codes.is_empty(), "unexpected losses: {codes:?}");
        let [follower] = robot.followers.as_slice() else {
            panic!("expected 1 follower, got {:?}", robot.followers);
        };
        assert!(
            (follower.rate - expected_rate).abs() < 1e-12,
            "rate {} != {expected_rate}",
            follower.rate
        );
        let slide = robot.freedom(follower.follower).unwrap();
        let turn = robot.freedom(follower.leader).unwrap();
        assert_eq!(slide.motion, Motion::Slide);
        assert_eq!(turn.motion, Motion::Turn);

        // Turn the nut by +TAU about its world turn axis and verify the nut
        // translates by +5 mm along that same right-handed thumb direction.
        let held = hold(&robot.links[1]);
        let start = moved_pose(held, &[0.0, 0.0]).translation().get();
        let deltas: Vec<f64> = held
            .joint
            .freedoms
            .iter()
            .map(|freedom| match freedom.motion {
                Motion::Turn => TAU,
                Motion::Slide => follower.rate * TAU,
                Motion::Ball => 0.0,
            })
            .collect();
        let end = moved_pose(held, &deltas).translation().get();
        let displacement = Vector3::new(end.x - start.x, end.y - start.y, end.z - start.z);
        let thumb = world_axis(held, turn);
        let advance = displacement.dot(thumb);
        assert!(
            (advance - pitch_mm * MM).abs() < 1e-9,
            "expected right-handed advance {}, got {advance} (disp={displacement:?}, thumb={thumb:?})",
            pitch_mm * MM
        );
    }
}

#[test]
fn non_zero_initial_pose_keeps_document_coordinate() {
    let pitch_mm = 5.0;
    let expected_rate = pitch_mm * MM / TAU;
    for joint_sides in [["a", "b"], ["b", "a"]] {
        let mut ir = pair();
        let nut_pose = translation(0.0, 0.0, 3.0)
            .compose(about([0.0, 0.0, 1.0], 0.4))
            .unwrap();
        for placed in &mut ir.model.occurrences {
            placed.transform = Some(if placed.id == occurrence("b") {
                nut_pose
            } else {
                Transform::identity()
            });
        }
        ground(&mut ir, "", "a");
        add_joint(
            &mut ir,
            "lead",
            [
                (joint_sides[0], Transform::identity()),
                (joint_sides[1], Transform::identity()),
            ],
            JointMotion::Cylindrical { axis: FrameAxis::Z },
            None,
            Vec::new(),
        );
        add_screw(
            &mut ir,
            "screw",
            [("a", Transform::identity()), ("b", Transform::identity())],
            Some(pitch_mm),
        );

        let (robot, codes) = robot(&ir);
        assert!(codes.is_empty(), "{codes:?}");
        let [follower] = robot.followers.as_slice() else {
            panic!("{:?}", robot.followers);
        };
        let slide = robot.freedom(follower.follower).unwrap();
        let turn = robot.freedom(follower.leader).unwrap();
        assert!((follower.rate - expected_rate).abs() < 1e-12);
        // Follower holds the initial document coordinates exactly.
        let predicted = follower.rate * turn.at + follower.offset;
        assert!(
            (predicted - slide.at).abs() < 1e-12,
            "predicted {predicted} != slide.at {}",
            slide.at
        );
    }
}

#[test]
fn chained_coupling_drives_both_cylindrical_freedoms() {
    let mut ir = assembly(&[
        ("", "base", "cube", Transform::identity()),
        ("", "motor", "spare", translation(30.0, 0.0, 0.0)),
        ("", "nut", "spare", Transform::identity()),
    ]);
    ground(&mut ir, "", "base");
    let motor_drive = JointDrive::new(DriveAxis::Rotation { axis: FrameAxis::Z }, DriveMode::Force);
    add_joint(
        &mut ir,
        "motor_hinge",
        [
            ("base", translation(30.0, 0.0, 0.0)),
            ("motor", Transform::identity()),
        ],
        JointMotion::Revolute { axis: FrameAxis::Z },
        None,
        vec![motor_drive],
    );
    add_joint(
        &mut ir,
        "lead",
        [
            ("base", Transform::identity()),
            ("nut", Transform::identity()),
        ],
        JointMotion::Cylindrical { axis: FrameAxis::Z },
        None,
        Vec::new(),
    );
    add_screw(
        &mut ir,
        "screw",
        [
            ("base", Transform::identity()),
            ("nut", Transform::identity()),
        ],
        Some(5.0),
    );
    let gear = Joint::new(
        [
            connector("", Transform::identity()),
            connector("", Transform::identity()),
        ],
        JointKind::Coupling {
            coupling: Coupling::Gear {
                ratio: FiniteReal::new(2.0).map(Dimension::Literal),
                radii: [None, None],
            },
            joints: OrderedSelection::named(
                Anchor::Current,
                ["motor_hinge", "lead"]
                    .map(|name| Picked::new(PickTarget::Feature(feature_id(name))))
                    .to_vec(),
            )
            .ok(),
        },
    );
    relate(&mut ir, "", "gear", FeatureOperation::Joint(Box::new(gear)));

    let (robot, codes) = robot(&ir);
    assert!(codes.is_empty(), "{codes:?}");
    assert_eq!(robot.followers.len(), 2, "{:?}", robot.followers);
    let turn = robot
        .followers
        .iter()
        .find(|row| robot.freedom(row.follower).unwrap().motion == Motion::Turn)
        .unwrap();
    let slide = robot
        .followers
        .iter()
        .find(|row| robot.freedom(row.follower).unwrap().motion == Motion::Slide)
        .unwrap();
    assert_eq!(turn.leader, slide.leader);
    assert!((turn.rate - 2.0).abs() < 1e-12);
    assert!((slide.rate - 2.0 * 5.0 * MM / TAU).abs() < 1e-12);
}

#[test]
fn negative_pitch_reverses_hand_and_zero_pitch_is_rejected() {
    let build = |pitch: Option<f64>| {
        let mut ir = pair();
        for placed in &mut ir.model.occurrences {
            placed.transform = Some(Transform::identity());
        }
        ground(&mut ir, "", "a");
        add_joint(
            &mut ir,
            "lead",
            [("a", Transform::identity()), ("b", Transform::identity())],
            JointMotion::Cylindrical { axis: FrameAxis::Z },
            None,
            Vec::new(),
        );
        add_screw(
            &mut ir,
            "screw",
            [("a", Transform::identity()), ("b", Transform::identity())],
            pitch,
        );
        robot(&ir)
    };

    let (left_handed, codes) = build(Some(-5.0));
    assert!(codes.is_empty(), "{codes:?}");
    let [follower] = left_handed.followers.as_slice() else {
        panic!("{:?}", left_handed.followers);
    };
    assert!((follower.rate + 5.0 * MM / TAU).abs() < 1e-12);

    for invalid in [Some(0.0), None] {
        let (uncoupled, codes) = build(invalid);
        assert!(uncoupled.followers.is_empty(), "{invalid:?}");
        assert_eq!(codes, ["mechanism/coupling.not-in-model"], "{invalid:?}");
    }
}
