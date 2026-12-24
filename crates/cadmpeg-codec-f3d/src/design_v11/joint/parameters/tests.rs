// SPDX-License-Identifier: Apache-2.0
//! The parameters that the dimensions of a joint bind.

use cadmpeg_ir::design::construction::{Construction, FrameAxis};
use cadmpeg_ir::design::dimension::Dimension;
use cadmpeg_ir::design::feature::{Feature, FeatureOperation};
use cadmpeg_ir::design::ids::{FeatureId, ParameterId};
use cadmpeg_ir::design::ops::shared::{
    AxisLimits, Bounds, Joint, JointConnector, JointKind, JointMotion, JointOffset,
};
use cadmpeg_ir::design::options::{NativeOption, NativeOptions};
use cadmpeg_ir::design::parameter::{DesignParameter, ParameterDefinition, ParameterOwner};
use cadmpeg_ir::design::units::{Quantity, ValueKind};
use cadmpeg_ir::ids::ProductDefinitionId;
use cadmpeg_ir::native::native_record_id;
use cadmpeg_ir::report::loss::LossNote;
use cadmpeg_ir::scalar::{Angle, FiniteReal, Length};
use cadmpeg_test_support::design::{bare_feature, length_parameter};

use super::{bind, OwnerPlace};
use crate::records::feature::assembly::{
    DesignAssemblyAlignment, DesignAssemblyAlignmentForm, DesignAssemblyLimitKind,
    DesignAssemblyLimits, DesignAssemblyLimitsWire, DesignAssemblyOwnerRun,
};
use crate::records::feature::scope::{DesignFeatureKind, DesignParameterScope, DesignScopePayload};
use crate::records::identity::{Located, ReferenceRun};

const STREAM: &str = "f3d:FusionAssetName[Active]/Design1/BulkStream.dat";
const SCOPE: u32 = 10;
const Z: FrameAxis = FrameAxis::Z;

/// A parameter of the joint, in canonical units: its owner record, its role,
/// its quantity, and its value.
type Row = (u32, &'static str, Quantity, f64);

/// The alignment lanes of an adjacent-joint scope, in its owner order.
const ALIGNED: [Row; 4] = [
    (50, "alignAngle", Quantity::ANGLE, 0.5),
    (51, "alignOffsetX", Quantity::LENGTH, 1.0),
    (52, "alignOffsetY", Quantity::LENGTH, 2.0),
    (53, "alignOffsetZ", Quantity::LENGTH, 3.0),
];

fn feature_id(key: &str) -> FeatureId {
    FeatureId::mint(format!("f3d:model:feature#{key}")).unwrap()
}

fn parameter_id(owner: u32) -> ParameterId {
    ParameterId::mint(format!("f3d:model:parameter#{owner}")).unwrap()
}

fn length(value: f64) -> Dimension<Length> {
    Dimension::Literal(Length::new(value).unwrap())
}

fn angle(value: f64) -> Dimension<Angle> {
    Dimension::Literal(Angle::new(value).unwrap())
}

fn bound<T>(owner: u32) -> Dimension<T> {
    Dimension::Parameter(parameter_id(owner))
}

fn alignment(owners: &[u32], form: Option<DesignAssemblyAlignmentForm>) -> DesignAssemblyAlignment {
    let owners = owners
        .iter()
        .map(|&value| Located { value, offset: 0 })
        .collect();
    DesignAssemblyAlignment::try_new(0.0, [0.0; 3], owners, form).unwrap()
}

fn assemble(owners: &[u32]) -> DesignParameterScope {
    DesignParameterScope::empty(
        &format!("{STREAM}:design-parameter-scope#{SCOPE}"),
        DesignScopePayload::Assemble(Some(alignment(owners, None))),
        SCOPE,
    )
}

/// The joint feature of the scope [`SCOPE`], with the offsets (1, 2, 3) mm and
/// the angle 0.5 rad.
fn joint(motion: JointMotion, limits: Vec<AxisLimits>) -> Feature {
    let connector = || JointConnector::Frame(Construction::default());
    let operation = FeatureOperation::Joint(Box::new(Joint {
        connectors: [connector(), connector()],
        kind: JointKind::Motion {
            motion,
            axes: None,
            offset: JointOffset {
                x: Some(length(1.0)),
                y: Some(length(2.0)),
                z: Some(length(3.0)),
                angle: Some(angle(0.5)),
            },
            limits,
            drives: Vec::new(),
        },
        alignment: None,
        native_options: NativeOptions::new(),
        source_settings: NativeOptions::new(),
    }));
    Feature {
        native_ref: native_record_id(format!("{STREAM}:design-parameter-scope#{SCOPE}")),
        ..bare_feature(feature_id("joint"), operation)
    }
}

/// The parameter of `row`, which `feature` owns.
fn parameter((owner, role, quantity, value): Row, feature: &str) -> DesignParameter {
    let mut parameter = length_parameter(
        parameter_id(owner),
        ProductDefinitionId::mint("f3d:model:product-definition#root").unwrap(),
        "d",
        ParameterDefinition::Driven,
        Some(value),
    );
    parameter.kind = Some(ValueKind::Quantity(quantity));
    parameter.owner = Some(ParameterOwner::Feature(feature_id(feature)));
    parameter.native_ref = native_record_id(format!("{STREAM}:design-parameter#{owner}"));
    parameter.source_settings.insert(
        cadmpeg_ir::codec_name!("f3d:role"),
        NativeOption::Text(Dimension::Literal(
            cadmpeg_core::text::NonBlankString::new(role).unwrap(),
        )),
    );
    parameter
}

/// The kind of `feature` after its dimensions bind to the parameters of
/// `rows`, each of which the scope record `list` lists.
fn bound_in(
    mut feature: Feature,
    scope: &DesignParameterScope,
    rows: &[Row],
    list: u32,
) -> JointKind {
    let losses = bind_rows(&mut feature, scope, rows, list);
    assert!(losses.is_empty(), "{losses:?}");
    let FeatureOperation::Joint(joint) = feature.definition.operation else {
        panic!("a joint")
    };
    joint.kind
}

/// Bind the dimensions of `feature` to the parameters of `rows`, each of which
/// the scope record `list` lists.
fn bind_rows(
    feature: &mut Feature,
    scope: &DesignParameterScope,
    rows: &[Row],
    list: u32,
) -> Vec<LossNote> {
    let parameters = rows
        .iter()
        .map(|row| parameter(*row, "joint"))
        .collect::<Vec<_>>();
    let places = rows
        .iter()
        .zip(&parameters)
        .map(|((owner, ..), parameter)| {
            (
                parameter.native_ref.as_ref().unwrap().as_str().to_owned(),
                OwnerPlace {
                    list: (STREAM.to_owned(), list),
                    ordinal: *owner,
                    owner_index: *owner,
                    evaluated: FiniteReal::ZERO,
                },
            )
        })
        .collect();
    let mut losses = Vec::new();
    bind(
        std::slice::from_mut(feature),
        &parameters.iter().collect::<Vec<_>>(),
        std::slice::from_ref(scope),
        &places,
        &mut losses,
    );
    losses
}

fn offset_of(scope: &DesignParameterScope, rows: &[Row], list: u32) -> JointOffset {
    let feature = joint(JointMotion::Rigid, Vec::new());
    let JointKind::Motion { offset, .. } = bound_in(feature, scope, rows, list) else {
        panic!("a motion")
    };
    offset
}

fn limits_of(motion: JointMotion, limits: Vec<AxisLimits>, rows: &[Row]) -> Vec<AxisLimits> {
    let scope = assemble(&[50, 51, 52, 53]);
    let rows = [&ALIGNED[..], rows].concat();
    let JointKind::Motion { limits, .. } = bound_in(joint(motion, limits), &scope, &rows, SCOPE)
    else {
        panic!("a motion")
    };
    limits
}

fn rotation(axis: FrameAxis, values: [Dimension<Angle>; 3]) -> AxisLimits {
    let [min, max, rest] = values.map(Some);
    AxisLimits::Rotation {
        axis,
        limits: Some(Bounds { min, max }),
        rest,
    }
}

fn translation(axis: FrameAxis, values: [Dimension<Length>; 3]) -> AxisLimits {
    let [min, max, rest] = values.map(Some);
    AxisLimits::Translation {
        axis,
        limits: Some(Bounds { min, max }),
        rest,
    }
}

const ROTATE: [Row; 3] = [
    (54, "RotateMinimum", Quantity::ANGLE, -0.25),
    (55, "RotateMaximum", Quantity::ANGLE, 0.75),
    (56, "RotateRest", Quantity::ANGLE, 0.125),
];

const SLIDE: [Row; 3] = [
    (57, "SlideMinimum", Quantity::LENGTH, -5.0),
    (58, "SlideMaximum", Quantity::LENGTH, 20.0),
    (59, "SlideRest", Quantity::LENGTH, 8.0),
];

fn stated_rotation(axis: FrameAxis) -> AxisLimits {
    rotation(axis, [angle(-0.25), angle(0.75), angle(0.125)])
}

fn stated_translation(axis: FrameAxis) -> AxisLimits {
    translation(axis, [length(-5.0), length(20.0), length(8.0)])
}

/// The four owners of an `Assemble` scope are the angle, X, Y, and Z lanes.
#[test]
fn the_offsets_and_the_angle_bind_the_alignment_owners() {
    let scope = assemble(&[50, 51, 52, 53]);
    assert_eq!(
        offset_of(&scope, &ALIGNED, SCOPE),
        JointOffset {
            x: Some(bound(51)),
            y: Some(bound(52)),
            z: Some(bound(53)),
            angle: Some(bound(50)),
        }
    );
}

/// The four owners of the placement-ordered `As-built` form are the X, Y, Z,
/// and angle lanes.
#[test]
fn the_placement_order_of_an_as_built_scope_selects_the_lanes() {
    let mut scope = DesignParameterScope::empty(
        &format!("{STREAM}:design-parameter-scope#{SCOPE}"),
        DesignFeatureKind::AsBuilt,
        SCOPE,
    );
    scope
        .try_edit(|draft| {
            draft.frame_length = 422;
            draft.paired_byte_offset = draft.byte_offset + 422;
            draft.reference_members =
                ReferenceRun::unlocated(vec![80, 50, 51, 52, 53, 81, 82, 83, 84, 54, 55]);
            draft.reference_count_offset = draft.byte_offset + 185;
            draft.layout_fixture_references();
            draft.layout_fixture_tail();
            draft.payload = DesignScopePayload::AsBuilt(Some(alignment(&[50, 51, 52, 53], None)));
        })
        .unwrap();
    assert!(crate::design::assembly::placement_ordered_as_built_scope(
        &scope
    ));
    let rows = [
        (50, "OffsetX", Quantity::LENGTH, 1.0),
        (51, "OffsetY", Quantity::LENGTH, 2.0),
        (52, "OffsetZ", Quantity::LENGTH, 3.0),
        (53, "AngleZ", Quantity::ANGLE, 0.5),
    ];
    assert_eq!(
        offset_of(&scope, &rows, SCOPE),
        JointOffset {
            x: Some(bound(50)),
            y: Some(bound(51)),
            z: Some(bound(52)),
            angle: Some(bound(53)),
        }
    );
}

/// The two owners of an axial form are the angle and the Z offset.
#[test]
fn an_axial_alignment_binds_the_angle_and_the_z_offset() {
    let rows = [
        (50, "alignAngle", Quantity::ANGLE, 0.5),
        (51, "alignOffset", Quantity::LENGTH, 3.0),
    ];
    assert_eq!(
        offset_of(&assemble(&[50, 51]), &rows, SCOPE),
        JointOffset {
            x: Some(length(1.0)),
            y: Some(length(2.0)),
            z: Some(bound(51)),
            angle: Some(bound(50)),
        }
    );
}

/// A lane keeps its literal where its parameter holds another value or the
/// opposite value, has another quantity, names another lane, or is one of two
/// parameters of the owner, and where another scope lists the parameter.
#[test]
fn a_lane_without_one_agreeing_parameter_keeps_its_literal() {
    let scope = assemble(&[50, 51, 52, 53]);
    let x = |rows: &[Row], list| offset_of(&scope, rows, list).x;
    let agreeing = (51, "alignOffsetX", Quantity::LENGTH, 1.0);
    assert_eq!(x(&[agreeing], SCOPE), Some(bound(51)));
    for rows in [
        &[(51, "alignOffsetX", Quantity::LENGTH, 1.5)][..],
        &[(51, "alignOffsetX", Quantity::LENGTH, -1.0)],
        &[(51, "alignOffsetX", Quantity::ANGLE, 1.0)],
        &[(51, "alignOffsetY", Quantity::LENGTH, 1.0)],
        &[agreeing, agreeing],
        &[],
    ] {
        assert_eq!(x(rows, SCOPE), Some(length(1.0)), "{rows:?}");
    }
    assert_eq!(x(&[agreeing], SCOPE + 1), Some(length(1.0)));
}

/// A parameter that another feature owns binds no lane.
#[test]
fn a_parameter_of_another_feature_binds_no_lane() {
    let mut feature = joint(JointMotion::Rigid, Vec::new());
    let before = feature.clone();
    let parameter = parameter(ALIGNED[1], "origin");
    let places = std::collections::HashMap::from([(
        parameter.native_ref.as_ref().unwrap().as_str().to_owned(),
        OwnerPlace {
            list: (STREAM.to_owned(), SCOPE),
            ordinal: 1,
            owner_index: 51,
            evaluated: FiniteReal::ZERO,
        },
    )]);
    bind(
        std::slice::from_mut(&mut feature),
        &[&parameter],
        &[assemble(&[50, 51, 52, 53])],
        &places,
        &mut Vec::new(),
    );
    assert_eq!(feature, before);
}

#[test]
fn the_limits_and_the_rest_of_each_freedom_bind_their_roles() {
    let turned = rotation(Z, [bound(54), bound(55), bound(56)]);
    let slid = |axis| translation(axis, [bound(57), bound(58), bound(59)]);
    assert_eq!(
        limits_of(
            JointMotion::Revolute { axis: Z },
            vec![stated_rotation(Z)],
            &ROTATE
        ),
        std::slice::from_ref(&turned)
    );
    assert_eq!(
        limits_of(
            JointMotion::Slider { axis: Z },
            vec![stated_translation(Z)],
            &SLIDE
        ),
        [slid(Z)]
    );
    let both = [ROTATE, SLIDE].concat();
    assert_eq!(
        limits_of(
            JointMotion::Cylindrical { axis: Z },
            vec![stated_rotation(Z), stated_translation(Z)],
            &both
        ),
        [turned.clone(), slid(Z)]
    );
    assert_eq!(
        limits_of(
            JointMotion::PinSlot {
                axis: Z,
                slide: FrameAxis::X
            },
            vec![stated_rotation(Z), stated_translation(FrameAxis::X)],
            &both
        ),
        [turned, slid(FrameAxis::X)]
    );
}

/// The role of a translation limit names no axis: the two translations of a
/// planar joint keep their literals, and its one rotation binds.
#[test]
fn the_two_translations_of_a_planar_joint_keep_their_literals() {
    assert_eq!(
        limits_of(
            JointMotion::Planar { axis: Z },
            vec![stated_rotation(Z), stated_translation(FrameAxis::X)],
            &[ROTATE, SLIDE].concat()
        ),
        [
            rotation(Z, [bound(54), bound(55), bound(56)]),
            stated_translation(FrameAxis::X)
        ]
    );
}

/// A limit keeps its literal where its parameter holds another value, and
/// where two parameters have its role.
#[test]
fn a_limit_without_one_agreeing_parameter_keeps_its_literal() {
    let rows = [
        (54, "RotateMinimum", Quantity::ANGLE, 0.25),
        (55, "RotateMaximum", Quantity::ANGLE, 0.75),
        (60, "RotateMaximum", Quantity::ANGLE, 0.75),
        (56, "RotateRest", Quantity::ANGLE, 0.125),
    ];
    assert_eq!(
        limits_of(
            JointMotion::Revolute { axis: Z },
            vec![stated_rotation(Z)],
            &rows
        ),
        [rotation(Z, [angle(-0.25), angle(0.75), bound(56)])]
    );
}

/// The limits that a joint does not enable stay absent.
#[test]
fn a_joint_without_limits_takes_none_from_its_parameters() {
    assert!(limits_of(JointMotion::Revolute { axis: Z }, Vec::new(), &ROTATE).is_empty());
}

/// A legacy `As-built` scope names the owners of its lower and upper limits;
/// the roles of their parameters are not read. Limits of the other quantity
/// name no owner of the freedom.
#[test]
fn the_limit_owners_of_a_legacy_scope_bind_its_limits() {
    let scope = |kind| {
        let limits = DesignAssemblyLimits::try_from(DesignAssemblyLimitsWire {
            kind,
            minimum: -0.25,
            maximum: 0.75,
            owner_record_indices: [54, 55],
            value_offsets: [0, 0],
        })
        .unwrap();
        DesignParameterScope::empty(
            &format!("{STREAM}:design-parameter-scope#{SCOPE}"),
            DesignScopePayload::AsBuilt(Some(alignment(
                &[50, 51, 52, 53],
                Some(DesignAssemblyAlignmentForm::LimitsOnly { limits }),
            ))),
            SCOPE,
        )
    };
    let rows = [
        (54, "lower", Quantity::ANGLE, -0.25),
        (55, "upper", Quantity::ANGLE, 0.75),
    ];
    let limits = |kind| {
        let feature = joint(JointMotion::Revolute { axis: Z }, vec![stated_rotation(Z)]);
        let JointKind::Motion { limits, .. } = bound_in(feature, &scope(kind), &rows, SCOPE) else {
            panic!("a motion")
        };
        limits
    };
    assert_eq!(
        limits(DesignAssemblyLimitKind::Angular),
        [rotation(Z, [bound(54), bound(55), angle(0.125)])]
    );
    assert_eq!(
        limits(DesignAssemblyLimitKind::Linear),
        [stated_rotation(Z)]
    );
}

/// A joint whose additional owners all bind its limits and rest is not
/// charged; one with an additional owner that binds none of them is.
#[test]
fn an_additional_owner_that_binds_no_limit_is_charged() {
    let mut scope = assemble(&[50, 51, 52, 53]);
    scope
        .assembly_alignment_mut()
        .unwrap()
        .additional_owner_run = Some(DesignAssemblyOwnerRun {
        count: Located {
            value: 3,
            offset: 0,
        },
        references: [54, 55, 56]
            .map(|value| Located { value, offset: 0 })
            .to_vec(),
    });
    let rows = [&ALIGNED[..], &ROTATE].concat();
    let charged = |limits| {
        let mut feature = joint(JointMotion::Revolute { axis: Z }, limits);
        crate::test_support::loss_codes(&bind_rows(&mut feature, &scope, &rows, SCOPE))
    };
    assert!(charged(vec![stated_rotation(Z)]).is_empty());
    let mut restless = stated_rotation(Z);
    let AxisLimits::Rotation { rest, .. } = &mut restless else {
        unreachable!("a rotation")
    };
    *rest = None;
    for limits in [vec![restless], Vec::new()] {
        assert_eq!(
            charged(limits),
            [crate::loss::F3dLossCode::AssemblyAdditionalOwnerMotionAssumed.kind()]
        );
    }
}
