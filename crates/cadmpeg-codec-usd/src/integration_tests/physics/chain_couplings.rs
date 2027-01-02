// SPDX-License-Identifier: Apache-2.0
//! Couplings targeting one-freedom joints inside decomposed multi-DOF chains
//! (`Cylindrical`, `Planar`, `PinSlot`), including leader/follower roles,
//! self-coupling, zero-shifting, outside-articulation exclusion, and
//! USD -> CADIR -> USD round-trips.

use std::f64::consts::FRAC_PI_2;

use cadmpeg_core::text::NonBlankString;
use cadmpeg_ir::design::construction::FrameAxis;
use cadmpeg_ir::design::feature::{Feature, FeatureDefinition, FeatureOperation};
use cadmpeg_ir::design::names::NativeName;
use cadmpeg_ir::design::ops::shared::{
    AxisLimits, Bounds, Coupling, DriveAxis, DriveMode, Joint, JointConnector, JointDrive,
    JointKind, JointMotion,
};
use cadmpeg_ir::design::selection::{Anchor, OrderedSelection, PickTarget, Picked};
use cadmpeg_ir::queries::followers::followers;
use cadmpeg_ir::scalar::{Angle, FiniteReal, Length};
use cadmpeg_ir::transform::Transform;
use cadmpeg_ir::CadIr;

use super::{close, joint_feature};
use crate::loss::UsdLossCode;
use crate::test_support::{decode, encode};

const COUPLED: &str = include_str!("../../../tests/simulation/coupled.usda");

const ROT_Z: DriveAxis = DriveAxis::Rotation { axis: FrameAxis::Z };
const TRANS_X: DriveAxis = DriveAxis::Translation { axis: FrameAxis::X };
const TRANS_Y: DriveAxis = DriveAxis::Translation { axis: FrameAxis::Y };
const TRANS_Z: DriveAxis = DriveAxis::Translation { axis: FrameAxis::Z };

fn prim<'a>(text: &'a str, kind: &str, name: &str) -> &'a str {
    let start = text
        .find(&format!("def {kind} \"{name}\""))
        .unwrap_or_else(|| panic!("no {kind} {name} in:\n{text}"));
    let rest = &text[start..];
    &rest[..rest.find("}\n").map_or(rest.len(), |end| end + 1)]
}

fn number(prim: &str, name: &str) -> f64 {
    let stated = prim
        .split_once(&format!("{name} = "))
        .unwrap_or_else(|| panic!("no {name} in:\n{prim}"))
        .1;
    stated.lines().next().unwrap().parse().unwrap()
}

fn assert_number(prim: &str, name: &str, expected: f64) {
    let found = number(prim, name);
    assert!(
        (found - expected).abs() <= 1e-5 * expected.abs().max(1.0),
        "{name} is {found}, not {expected}, in:\n{prim}"
    );
}

fn linear(axes: [DriveAxis; 2], ratio: f64, offset: f64) -> Coupling {
    Coupling::Linear {
        axes,
        ratio: FiniteReal::new(ratio).unwrap(),
        offset: FiniteReal::new(offset).unwrap(),
    }
}

fn coupling_count(ir: &CadIr) -> usize {
    ir.design
        .features
        .iter()
        .filter(|feature| {
            matches!(
                &feature.definition.operation,
                FeatureOperation::Joint(joint)
                    if matches!(joint.kind, JointKind::Coupling { .. })
            )
        })
        .count()
}

fn has_link_occurrence(ir: &CadIr) -> bool {
    ir.model
        .occurrences
        .iter()
        .any(|occ| occ.id.as_str().contains("_Link"))
}

fn assert_valid(ir: &CadIr) {
    let report = cadmpeg_check::validate::validate_neutral(ir).expect("validate");
    assert_eq!(report.error_count(), 0, "{:#?}", report.findings);
    assert_eq!(report.warning_count(), 0, "{:#?}", report.findings);
}

fn assert_no_joint_export_losses(report: &cadmpeg_ir::report::export::ExportReport) {
    let bad: Vec<_> = report
        .losses
        .iter()
        .filter(|loss| loss.code == UsdLossCode::ExportJointNotWritten.kind())
        .collect();
    assert!(bad.is_empty(), "unexpected joint export losses: {bad:#?}");
}

fn assert_clean_decode(decoded: &cadmpeg_ir::codec::DecodeResult) {
    assert_valid(decoded.ir());
    assert!(
        !has_link_occurrence(decoded.ir()),
        "chain link leaked into occurrences: {:#?}",
        decoded.ir().model.occurrences
    );
    let bad: Vec<_> = decoded
        .report()
        .losses
        .iter()
        .filter(|loss| {
            loss.code == UsdLossCode::CouplingConflict.kind()
                || loss.code == UsdLossCode::PrimTypeNotTransferred.kind()
                || loss.code == UsdLossCode::PhysicsPropertyNotTransferred.kind()
                || loss.code == UsdLossCode::SolverPropertyNotTransferred.kind()
                || loss.code == UsdLossCode::JointPropertyNotTransferred.kind()
        })
        .collect();
    assert!(bad.is_empty(), "unexpected decode losses: {bad:#?}");
}

fn set_motion(ir: &mut CadIr, path: &str, new_motion: JointMotion) {
    let joint = joint_feature(ir, path);
    joint.native_options.clear();
    let JointKind::Motion { motion, .. } = &mut joint.kind else {
        panic!("{path} is not a motion joint");
    };
    *motion = new_motion;
}

fn set_coupling(ir: &mut CadIr, path: &str, new_coupling: Coupling) {
    let JointKind::Coupling { coupling, .. } = &mut joint_feature(ir, path).kind else {
        panic!("{path} is not a coupling");
    };
    *coupling = new_coupling;
}

fn assert_round_trip(ir: &CadIr, expected_couplings: usize, expected_followers: usize) -> String {
    let (usd1, report1) = encode(ir);
    assert_no_joint_export_losses(&report1);
    assert!(usd1.contains("CadmpegJointLinkAPI"), "{usd1}");

    let dec1 = decode(&usd1);
    assert_clean_decode(&dec1);
    assert_eq!(coupling_count(dec1.ir()), expected_couplings, "{usd1}");
    let f1 = followers(dec1.ir(), |_| true);
    assert_eq!(f1.len(), expected_followers, "{f1:#?}\n{usd1}");

    let (usd2, report2) = encode(dec1.ir());
    assert_no_joint_export_losses(&report2);
    assert!(usd2.contains("CadmpegJointLinkAPI"), "{usd2}");

    let dec2 = decode(&usd2);
    assert_clean_decode(&dec2);
    assert_eq!(coupling_count(dec2.ir()), expected_couplings, "{usd2}");
    let f2 = followers(dec2.ir(), |_| true);
    assert_eq!(f2.len(), expected_followers, "{f2:#?}\n{usd2}");

    for (a, b) in f1.iter().zip(&f2) {
        assert_eq!(a.follower.freedom, b.follower.freedom);
        assert_eq!(a.leader.freedom, b.leader.freedom);
        assert!(close(a.rate, b.rate), "{} != {}", a.rate, b.rate);
        assert!(close(a.offset, b.offset), "{} != {}", a.offset, b.offset);
    }
    usd1
}

#[test]
fn cylindrical_slide_and_turn_couple_as_follower_and_round_trip() {
    let mut ir = decode(COUPLED).ir().clone();
    set_motion(
        &mut ir,
        "/World/HingeF",
        JointMotion::Cylindrical { axis: FrameAxis::Z },
    );
    set_motion(
        &mut ir,
        "/World/Track",
        JointMotion::Cylindrical { axis: FrameAxis::Z },
    );

    let usd = assert_round_trip(&ir, 2, 2);
    // Gear targets HingeF's revolute step (HingeF_1) and body1 = Follower.
    let gear = prim(&usd, "PhysxPhysicsGearJoint", "Turns");
    assert!(
        gear.contains("rel physics:hinge1 = </World/Physics/HingeF_1>"),
        "{gear}"
    );
    assert!(
        gear.contains("rel physics:body1 = </World/Follower>"),
        "{gear}"
    );
    let hinge_turn = prim(&usd, "PhysicsRevoluteJoint", "HingeF_1");
    assert!(hinge_turn.contains("\"NewtonMimicAPI\""), "{hinge_turn}");
    assert!(
        hinge_turn.contains("rel newton:mimicJoint = [</World/Physics/HingeL>]"),
        "{hinge_turn}"
    );
    assert!(!prim(&usd, "PhysicsPrismaticJoint", "HingeF").contains("NewtonMimicAPI"));

    // Rack targets Track's prismatic step (Track) and body1 = Track_Link.
    let rack = prim(&usd, "PhysxPhysicsRackAndPinionJoint", "Slides");
    assert!(
        rack.contains("rel physics:prismatic = </World/Physics/Track>"),
        "{rack}"
    );
    assert!(
        rack.contains("rel physics:body1 = </World/Physics/Track_Link>"),
        "{rack}"
    );
    let tendon = prim(&usd, "MjcTendon", "Slides_1");
    assert!(
        tendon.contains("rel mjc:path = [</World/Physics/Track>, </World/Physics/HingeL>]"),
        "{tendon}"
    );

    // Decoded couplings attach to the original Cylindrical joints, not links.
    let dec = decode(&usd);
    let motions: Vec<_> = dec
        .ir()
        .design
        .features
        .iter()
        .filter_map(|f| match &f.definition.operation {
            FeatureOperation::Joint(j) => match &j.kind {
                JointKind::Motion { motion, .. } => Some(motion),
                _ => None,
            },
            _ => None,
        })
        .filter(|m| matches!(m, JointMotion::Cylindrical { .. }))
        .collect();
    assert_eq!(motions.len(), 2);
}

#[test]
fn cylindrical_joint_leads_by_turn_and_by_slide_and_round_trips() {
    // Leader by turn.
    let mut turn_leader = decode(COUPLED).ir().clone();
    set_motion(
        &mut turn_leader,
        "/World/HingeL",
        JointMotion::Cylindrical { axis: FrameAxis::Z },
    );
    let usd = assert_round_trip(&turn_leader, 2, 2);
    let gear = prim(&usd, "PhysxPhysicsGearJoint", "Turns");
    assert!(
        gear.contains("rel physics:hinge0 = </World/Physics/HingeL_1>"),
        "{gear}"
    );
    assert!(
        gear.contains("rel physics:body0 = </World/Leader>"),
        "{gear}"
    );
    let hinge_f = prim(&usd, "PhysicsRevoluteJoint", "HingeF");
    assert!(
        hinge_f.contains("rel newton:mimicJoint = [</World/Physics/HingeL_1>]"),
        "{hinge_f}"
    );
    let rack = prim(&usd, "PhysxPhysicsRackAndPinionJoint", "Slides");
    assert!(
        rack.contains("rel physics:hinge = </World/Physics/HingeL_1>"),
        "{rack}"
    );
    assert!(
        rack.contains("rel physics:prismatic = </World/Physics/Track>"),
        "{rack}"
    );

    // Leader by slide: Track (Cylindrical Z) leads HingeL (Revolute Z) and HingeF (Slider Z).
    let mut slide_leader = decode(COUPLED).ir().clone();
    set_motion(
        &mut slide_leader,
        "/World/Track",
        JointMotion::Cylindrical { axis: FrameAxis::Z },
    );
    if let JointKind::Motion { drives, .. } =
        &mut joint_feature(&mut slide_leader, "/World/HingeL").kind
    {
        drives.clear();
    }
    if let JointKind::Motion { drives, .. } =
        &mut joint_feature(&mut slide_leader, "/World/Track").kind
    {
        let mut drive = JointDrive::new(TRANS_Z, DriveMode::Force);
        drive.target_velocity = FiniteReal::new(10.0);
        drives.push(drive);
    }
    // Couple Track (slide, leader) -> HingeL (turn) via RackPinion, and Track (slide, leader) -> HingeF (slide) via Linear.
    set_motion(
        &mut slide_leader,
        "/World/HingeF",
        JointMotion::Slider { axis: FrameAxis::Z },
    );
    if let JointKind::Motion { limits, .. } =
        &mut joint_feature(&mut slide_leader, "/World/HingeF").kind
    {
        *limits = vec![AxisLimits::Translation {
            axis: FrameAxis::Z,
            limits: Some(
                Bounds::literal(Length::new(-1000.0), Length::new(1000.0))
                    .unwrap()
                    .unwrap(),
            ),
            rest: None,
        }];
    }
    let track_id = crate::ids::joint_feature("/World/Track");
    let hinge_f_id = crate::ids::joint_feature("/World/HingeF");
    if let JointKind::Coupling { coupling, joints } =
        &mut joint_feature(&mut slide_leader, "/World/Turns").kind
    {
        *coupling = linear([TRANS_Z, TRANS_Z], 2.0, 0.0);
        *joints = Some(
            OrderedSelection::named(
                Anchor::Current,
                vec![
                    Picked::new(PickTarget::Feature(track_id)),
                    Picked::new(PickTarget::Feature(hinge_f_id)),
                ],
            )
            .unwrap(),
        );
    }
    let usd = assert_round_trip(&slide_leader, 2, 2);
    let hinge_f = prim(&usd, "PhysicsPrismaticJoint", "HingeF");
    assert!(
        hinge_f.contains("rel newton:mimicJoint = [</World/Physics/Track>]"),
        "{hinge_f}"
    );
    let rack = prim(&usd, "PhysxPhysicsRackAndPinionJoint", "Slides");
    assert!(
        rack.contains("rel physics:prismatic = </World/Physics/Track>"),
        "{rack}"
    );
    assert!(
        rack.contains("rel physics:body1 = </World/Physics/Track_Link>"),
        "{rack}"
    );
}

#[test]
fn planar_slide_x_slide_y_and_turn_z_couple_as_follower_and_leader() {
    // Planar follower on transX (step 0), transY (step 1), and transZ (step 1).
    for (planar_axis, coupled_slide, offset, expected_step, expected_link) in [
        (FrameAxis::Y, TRANS_X, 0.0, "Track", "Track_Link"),
        (FrameAxis::X, TRANS_Y, 0.0, "Track", "Track_Link"),
        (FrameAxis::X, TRANS_Z, 50.0, "Track_1", "Track_1_Link"),
    ] {
        let mut ir = decode(COUPLED).ir().clone();
        set_motion(
            &mut ir,
            "/World/HingeF",
            JointMotion::Planar { axis: FrameAxis::Z },
        );
        set_motion(
            &mut ir,
            "/World/Track",
            JointMotion::Planar { axis: planar_axis },
        );
        if let JointKind::Motion { limits, .. } = &mut joint_feature(&mut ir, "/World/Track").kind {
            limits.clear();
        }
        set_coupling(
            &mut ir,
            "/World/Slides",
            linear(
                [ROT_Z, coupled_slide],
                1000.0 / 900_f64.to_radians(),
                offset,
            ),
        );

        let usd = assert_round_trip(&ir, 2, 2);
        let gear = prim(&usd, "PhysxPhysicsGearJoint", "Turns");
        assert!(
            gear.contains("rel physics:hinge1 = </World/Physics/HingeF_2>"),
            "{gear}"
        );
        assert!(
            gear.contains("rel physics:body1 = </World/Follower>"),
            "{gear}"
        );
        let rack = prim(&usd, "PhysxPhysicsRackAndPinionJoint", "Slides");
        assert!(
            rack.contains(&format!(
                "rel physics:prismatic = </World/Physics/{expected_step}>"
            )),
            "{rack}"
        );
        assert!(
            rack.contains(&format!(
                "rel physics:body1 = </World/Physics/{expected_link}>"
            )),
            "{rack}"
        );
    }

    // Planar leader on rotZ (step 2).
    let mut leader_rot = decode(COUPLED).ir().clone();
    set_motion(
        &mut leader_rot,
        "/World/HingeL",
        JointMotion::Planar { axis: FrameAxis::Z },
    );
    let usd = assert_round_trip(&leader_rot, 2, 2);
    let gear = prim(&usd, "PhysxPhysicsGearJoint", "Turns");
    assert!(
        gear.contains("rel physics:hinge0 = </World/Physics/HingeL_2>"),
        "{gear}"
    );
    let hinge_f = prim(&usd, "PhysicsRevoluteJoint", "HingeF");
    assert!(
        hinge_f.contains("rel newton:mimicJoint = [</World/Physics/HingeL_2>]"),
        "{hinge_f}"
    );

    // Planar leader on transY (step 1) driving HingeL (rotZ) via RackPinion + Tendon.
    let mut leader_slide = decode(COUPLED).ir().clone();
    set_motion(
        &mut leader_slide,
        "/World/Track",
        JointMotion::Planar { axis: FrameAxis::Z },
    );
    if let JointKind::Motion { limits, drives, .. } =
        &mut joint_feature(&mut leader_slide, "/World/Track").kind
    {
        limits.clear();
        let mut drive = JointDrive::new(TRANS_Y, DriveMode::Force);
        drive.target_velocity = FiniteReal::new(10.0);
        drives.push(drive);
    }
    if let JointKind::Motion { drives, .. } =
        &mut joint_feature(&mut leader_slide, "/World/HingeL").kind
    {
        drives.clear();
    }
    // Remove Turns so only Slides couples Track(transY) -> HingeL(rotZ).
    let turns_id = crate::ids::joint_feature("/World/Turns");
    leader_slide.design.features.retain(|f| f.id != turns_id);
    set_coupling(
        &mut leader_slide,
        "/World/Slides",
        linear([ROT_Z, TRANS_Y], 100.0, 0.0),
    );
    let usd = assert_round_trip(&leader_slide, 1, 1);
    let rack = prim(&usd, "PhysxPhysicsRackAndPinionJoint", "Slides");
    assert!(
        rack.contains("rel physics:prismatic = </World/Physics/Track_1>"),
        "{rack}"
    );
    assert!(
        rack.contains("rel physics:body1 = </World/Physics/Track_1_Link>"),
        "{rack}"
    );
}

#[test]
fn pin_slot_slide_and_turn_couple_as_follower_and_leader() {
    // Follower: HingeF as PinSlot (rotZ, slideX) and Track as PinSlot (rotX, slideZ).
    let mut follower = decode(COUPLED).ir().clone();
    set_motion(
        &mut follower,
        "/World/HingeF",
        JointMotion::PinSlot {
            axis: FrameAxis::Z,
            slide: FrameAxis::X,
        },
    );
    set_motion(
        &mut follower,
        "/World/Track",
        JointMotion::PinSlot {
            axis: FrameAxis::X,
            slide: FrameAxis::Z,
        },
    );
    let usd = assert_round_trip(&follower, 2, 2);
    let gear = prim(&usd, "PhysxPhysicsGearJoint", "Turns");
    assert!(
        gear.contains("rel physics:hinge1 = </World/Physics/HingeF_1>"),
        "{gear}"
    );
    let rack = prim(&usd, "PhysxPhysicsRackAndPinionJoint", "Slides");
    assert!(
        rack.contains("rel physics:prismatic = </World/Physics/Track>"),
        "{rack}"
    );
    assert!(
        rack.contains("rel physics:body1 = </World/Physics/Track_Link>"),
        "{rack}"
    );

    // Leader: HingeL as PinSlot (rotZ, slideX).
    let mut leader = decode(COUPLED).ir().clone();
    set_motion(
        &mut leader,
        "/World/HingeL",
        JointMotion::PinSlot {
            axis: FrameAxis::Z,
            slide: FrameAxis::X,
        },
    );
    let usd = assert_round_trip(&leader, 2, 2);
    let gear = prim(&usd, "PhysxPhysicsGearJoint", "Turns");
    assert!(
        gear.contains("rel physics:hinge0 = </World/Physics/HingeL_1>"),
        "{gear}"
    );
    let hinge_f = prim(&usd, "PhysicsRevoluteJoint", "HingeF");
    assert!(
        hinge_f.contains("rel newton:mimicJoint = [</World/Physics/HingeL_1>]"),
        "{hinge_f}"
    );
}

#[test]
fn cylindrical_lead_screw_couples_two_freedoms_of_the_same_chain() {
    let source = r#"#usda 1.0
(
    defaultPrim = "World"
    metersPerUnit = 1
    kilogramsPerUnit = 1
    upAxis = "Z"
)
def Xform "World" (
    prepend apiSchemas = ["PhysicsArticulationRootAPI"]
)
{
    def Xform "Base" (prepend apiSchemas = ["PhysicsRigidBodyAPI"]) {}
    def Xform "Nut" (prepend apiSchemas = ["PhysicsRigidBodyAPI"])
    {
        double3 xformOp:translate = (0, 0, 0.05)
        double xformOp:rotateZ = 30
        uniform token[] xformOpOrder = ["xformOp:translate", "xformOp:rotateZ"]
    }
    def PhysicsFixedJoint "Anchor"
    {
        rel physics:body1 = </World/Base>
    }
    def PhysicsRevoluteJoint "Screw"
    {
        rel physics:body0 = </World/Base>
        rel physics:body1 = </World/Nut>
        uniform token physics:axis = "Z"
    }
}
"#;
    let mut ir = decode(source).ir().clone();
    set_motion(
        &mut ir,
        "/World/Screw",
        JointMotion::Cylindrical { axis: FrameAxis::Z },
    );
    let screw_id = crate::ids::joint_feature("/World/Screw");
    let mut pick_rot = Picked::new(PickTarget::Feature(screw_id.clone()));
    pick_rot.native = Some(NativeName::text(
        cadmpeg_ir::codec_id!("usd"),
        NonBlankString::new("rotZ".to_owned()).unwrap(),
    ));
    let mut pick_trans = Picked::new(PickTarget::Feature(screw_id.clone()));
    pick_trans.native = Some(NativeName::text(
        cadmpeg_ir::codec_id!("usd"),
        NonBlankString::new("transZ".to_owned()).unwrap(),
    ));
    let selection = OrderedSelection::named(Anchor::Current, vec![pick_rot, pick_trans]).unwrap();
    let nut_path = [crate::ids::occurrence("/World/Nut")].into_iter().collect();
    let base_path = [crate::ids::occurrence("/World/Base")]
        .into_iter()
        .collect();
    let rate = 20.0 / std::f64::consts::TAU;
    let offset = 50.0 - rate * 30_f64.to_radians();
    let coupling_joint = Joint::new(
        [
            JointConnector::on_component(Some(base_path), Anchor::Current, Transform::identity()),
            JointConnector::on_component(Some(nut_path), Anchor::Current, Transform::identity()),
        ],
        JointKind::Coupling {
            coupling: linear([ROT_Z, TRANS_Z], rate, offset),
            joints: Some(selection),
        },
    );
    let mut feature = Feature::new(
        crate::ids::joint_feature("/World/Lead"),
        FeatureDefinition::new(FeatureOperation::Joint(Box::new(coupling_joint))),
    );
    feature.name = Some("Lead".to_owned());
    feature.component = Some(crate::ids::stage());
    ir.design.features.push(feature);

    let usd = assert_round_trip(&ir, 1, 1);
    let rack = prim(&usd, "PhysxPhysicsRackAndPinionJoint", "Lead");
    assert!(
        rack.contains("rel physics:hinge = </World/Physics/Screw_1>"),
        "{rack}"
    );
    assert!(
        rack.contains("rel physics:prismatic = </World/Physics/Screw>"),
        "{rack}"
    );
    assert!(rack.contains("rel physics:body0 = </World/Nut>"), "{rack}");
    assert!(
        rack.contains("rel physics:body1 = </World/Physics/Screw_Link>"),
        "{rack}"
    );
    let tendon = prim(&usd, "MjcTendon", "Lead_1");
    assert!(
        tendon.contains("rel mjc:path = [</World/Physics/Screw>, </World/Physics/Screw_1>]"),
        "{tendon}"
    );
}

#[test]
fn follower_zero_shifts_only_the_coupled_freedom_of_a_chain() {
    // Give Track both a non-zero translation (0.05 m) and rotation (30 deg),
    // with limits and drives on BOTH freedoms. Only transZ is coupled.
    let source = COUPLED.replace(
        "double3 xformOp:translate = (0, 1, 0.05)\n        uniform token[] xformOpOrder = [\"xformOp:translate\"]",
        "double3 xformOp:translate = (0, 1, 0.05)\n        double xformOp:rotateZ = 30\n        uniform token[] xformOpOrder = [\"xformOp:translate\", \"xformOp:rotateZ\"]",
    );
    let mut ir = decode(&source).ir().clone();
    set_motion(
        &mut ir,
        "/World/Track",
        JointMotion::Cylindrical { axis: FrameAxis::Z },
    );
    if let JointKind::Motion { limits, drives, .. } =
        &mut joint_feature(&mut ir, "/World/Track").kind
    {
        limits.push(AxisLimits::Rotation {
            axis: FrameAxis::Z,
            limits: Some(
                Bounds::literal(
                    Angle::new(-90_f64.to_radians()),
                    Angle::new(90_f64.to_radians()),
                )
                .unwrap()
                .unwrap(),
            ),
            rest: None,
        });
        let mut slide_drive = JointDrive::new(TRANS_Z, DriveMode::Force);
        slide_drive.target_position = FiniteReal::new(150.0);
        slide_drive.stiffness = cadmpeg_ir::scalar::NonNegativeReal::new(10.0);
        drives.push(slide_drive);
        let mut turn_drive = JointDrive::new(ROT_Z, DriveMode::Force);
        turn_drive.target_position = FiniteReal::new(FRAC_PI_2);
        turn_drive.stiffness = cadmpeg_ir::scalar::NonNegativeReal::new(5.0);
        drives.push(turn_drive);
    }

    let usd = assert_round_trip(&ir, 2, 2);
    // Coupled prismatic step shifted by 0.05 m: limits [-1.05, 0.95], drive target 0.10, no state position.
    let slide = prim(&usd, "PhysicsPrismaticJoint", "Track");
    assert_number(slide, "physics:lowerLimit", -1.05);
    assert_number(slide, "physics:upperLimit", 0.95);
    assert_number(slide, "drive:linear:physics:targetPosition", 0.10);
    assert!(!slide.contains("PhysicsJointStateAPI"), "{slide}");
    // Uncoupled revolute step kept its own zero: limits [-90, 90], drive target 90, state position 30.
    let turn = prim(&usd, "PhysicsRevoluteJoint", "Track_1");
    assert_number(turn, "physics:lowerLimit", -90.0);
    assert_number(turn, "physics:upperLimit", 90.0);
    assert_number(turn, "drive:angular:physics:targetPosition", 90.0);
    assert_number(turn, "state:angular:physics:position", 30.0);

    // Now test the opposite: HingeF is Cylindrical with non-zero z = 0.05 m and rotZ = 30 deg,
    // and ONLY rotZ is coupled.
    let source2 = COUPLED.replace(
        "double3 xformOp:translate = (1, 0, 0)",
        "double3 xformOp:translate = (1, 0, 0.05)",
    );
    let mut ir2 = decode(&source2).ir().clone();
    set_motion(
        &mut ir2,
        "/World/HingeF",
        JointMotion::Cylindrical { axis: FrameAxis::Z },
    );
    if let JointKind::Motion { limits, drives, .. } =
        &mut joint_feature(&mut ir2, "/World/HingeF").kind
    {
        limits.push(AxisLimits::Translation {
            axis: FrameAxis::Z,
            limits: Some(
                Bounds::literal(Length::new(-200.0), Length::new(200.0))
                    .unwrap()
                    .unwrap(),
            ),
            rest: None,
        });
        let mut turn_drive = JointDrive::new(ROT_Z, DriveMode::Force);
        turn_drive.target_position = FiniteReal::new(FRAC_PI_2);
        drives.push(turn_drive);
    }
    let usd2 = assert_round_trip(&ir2, 2, 2);
    // Uncoupled prismatic step kept its own zero: limits [-0.2, 0.2], state position 0.05.
    let hf_slide = prim(&usd2, "PhysicsPrismaticJoint", "HingeF");
    assert_number(hf_slide, "physics:lowerLimit", -0.2);
    assert_number(hf_slide, "physics:upperLimit", 0.2);
    assert_number(hf_slide, "state:linear:physics:position", 0.05);
    // Coupled revolute step shifted by 30 deg: limits [-750, 690], drive target 60, no state position.
    let hf_turn = prim(&usd2, "PhysicsRevoluteJoint", "HingeF_1");
    assert_number(hf_turn, "physics:lowerLimit", -750.0);
    assert_number(hf_turn, "physics:upperLimit", 690.0);
    assert_number(hf_turn, "drive:angular:physics:targetPosition", 60.0);
    assert!(!hf_turn.contains("PhysicsJointStateAPI"), "{hf_turn}");
}

#[test]
fn multi_dof_joint_outside_articulation_keeps_coupling_unwritten_and_reported() {
    let outside = COUPLED.replace("prepend apiSchemas = [\"PhysicsArticulationRootAPI\"]", "");
    let mut ir = decode(&outside).ir().clone();
    set_motion(
        &mut ir,
        "/World/Track",
        JointMotion::Cylindrical { axis: FrameAxis::Z },
    );
    let (usd, report) = encode(&ir);
    assert!(!usd.contains("CadmpegJointLinkAPI"), "{usd}");
    assert!(!usd.contains("PhysxPhysicsRackAndPinionJoint"), "{usd}");
    assert!(!usd.contains("def MjcTendon"), "{usd}");
    let losses: Vec<_> = report
        .losses
        .iter()
        .filter(|loss| loss.code == UsdLossCode::ExportJointNotWritten.kind())
        .collect();
    assert_eq!(losses.len(), 1, "{:#?}", report.losses);
    assert!(
        losses[0].message.starts_with("1 joints have"),
        "{losses:#?}"
    );
}

#[test]
fn cylindrical_non_z_axis_and_perpendicular_rack_aside_round_trip() {
    // Cylindrical joint along X with slide intersecting the Z pinion axis (triggers aside shift).
    let (before, track) = COUPLED.split_once("\"Track\"").unwrap();
    let track = track.replacen("axis = \"Z\"", "axis = \"X\"", 1).replacen(
        "localPos0 = (0, 1, 0)",
        "localPos0 = (0, 0, 0)",
        1,
    );
    let source = format!("{before}\"Track\"{track}")
        .replace("translate = (0, 1, 0.05)", "translate = (0.05, 0, 0)");
    let mut ir = decode(&source).ir().clone();
    set_motion(
        &mut ir,
        "/World/Track",
        JointMotion::Cylindrical { axis: FrameAxis::X },
    );
    // Keep only ROT_X/TRANS_X valid on Track.
    if let JointKind::Motion { limits, .. } = &mut joint_feature(&mut ir, "/World/Track").kind {
        *limits = vec![AxisLimits::Translation {
            axis: FrameAxis::X,
            limits: Some(
                Bounds::literal(Length::new(-1000.0), Length::new(1000.0))
                    .unwrap()
                    .unwrap(),
            ),
            rest: None,
        }];
    }
    let usd = assert_round_trip(&ir, 2, 2);
    assert!(
        usd.contains("def PhysxPhysicsRackAndPinionJoint \"Slides\""),
        "{usd}"
    );
    assert!(usd.contains("def MjcTendon \"Slides_1\""), "{usd}");
    let track_turn = prim(&usd, "PhysicsRevoluteJoint", "Track_1");
    assert!(
        track_turn.contains("point3f physics:localPos0 = (0, 0, 0)"),
        "{track_turn}"
    );
}
