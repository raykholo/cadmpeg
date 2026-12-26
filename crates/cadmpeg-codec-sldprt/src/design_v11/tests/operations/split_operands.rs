// SPDX-License-Identifier: Apache-2.0
use cadmpeg_ir::design::construction::Relation;
use cadmpeg_ir::design::names::NativeNameValue;
use cadmpeg_ir::design::ops::body::Split;
use cadmpeg_ir::design::selection::SetSelection;

use super::*;
use crate::records::FeatureInputLane;
use crate::test_support::splits::SplitLane;

/// Check the feature of the class `class` in a part that holds the reference planes 30 and, after the
/// split, 50, from the lane `lane`.
fn split_of(class: &str, lane: FeatureInputLane, check: impl FnOnce(&Split)) {
    let ir = part_with_history(
        br#"<Keywords Name="Part">
            <Feature Name="Plane1" Type="RefPlane" id="30"/>
            <Feature Name="Split1" id="40"/>
            <Feature Name="Plane2" Type="RefPlane" id="50"/>
        </Keywords>"#,
        &[
            ("moRefPlane_c", "Plane1", 30),
            (class, "Split1", 40),
            ("moRefPlane_c", "Plane2", 50),
        ],
    );
    let mut native = crate::test_support::native::load_under(
        ir.native.namespace_any("sldprt").unwrap(),
        cadmpeg_core::decode::ResourceLimits::default(),
        ir.tolerances.linear,
    )
    .unwrap();
    native.feature_input_lanes = vec![lane];
    let (timeline, _, typed) = typed_timeline(&ir, &native);
    let feature = timeline_feature(&timeline, "Split1");
    let Operation::Split(split) = &feature.definition.operation else {
        panic!("expected a split")
    };
    assert!(noted(&typed.operations, SldprtLossCode::DesignOperandUnread).is_some());
    check(split);
}

fn split_lane(planes: &[u32]) -> FeatureInputLane {
    let mut lane = SplitLane::new();
    lane.object("Split1", 40).count(1).body(105);
    lane.count(u16::try_from(planes.len()).unwrap());
    for plane in planes {
        lane.declare("moPlaneRef_w").plane(*plane);
    }
    lane.lane()
}

fn mode(split: &Split) -> (&SetSelection, &SplitTool) {
    let SplitMode::ByTools {
        targets: Some(targets),
        tools,
        ..
    } = &split.mode
    else {
        panic!("expected a split by tools")
    };
    (targets, tools)
}

fn body_labels(targets: &SetSelection) -> Vec<NativeNameValue> {
    let Picks::Named(bodies) = &targets.picks else {
        panic!("expected named bodies")
    };
    let bodies = bodies.as_slice().iter();
    bodies
        .map(|body| {
            assert!(matches!(body.target, PickTarget::Native { within: None }));
            body.native.clone().unwrap().value
        })
        .collect()
}

#[test]
fn a_split_keeps_the_identifier_of_its_body_and_cuts_with_its_plane() {
    split_of("moSplit_c", split_lane(&[30]), |split| {
        let (targets, tools) = mode(split);
        assert_eq!(body_labels(targets), [NativeNameValue::Integers(vec![105])]);
        let SplitTool::Plane(plane) = tools else {
            panic!("expected a plane")
        };
        let [input] = plane.inputs.as_slice() else {
            panic!("expected one input")
        };
        assert_eq!(
            input.role.as_ref().map(|role| &role.relation),
            Some(&Relation::Coincident)
        );
        let Some(InputReference::Picks(picks)) = &input.reference else {
            panic!("expected a pick")
        };
        let Picks::Named(picks) = &picks.picks else {
            panic!("expected a named pick")
        };
        assert!(matches!(
            picks.as_slice(),
            [picked] if matches!(picked.target, PickTarget::Datum { .. })
        ));
    });
}

#[test]
fn a_plane_after_the_split_leaves_the_tool_unread() {
    for planes in [&[50][..], &[30, 50], &[60]] {
        split_of("moSplit_c", split_lane(planes), |split| {
            let (targets, tools) = mode(split);
            assert_eq!(body_labels(targets), [NativeNameValue::Integers(vec![105])]);
            assert!(matches!(tools, SplitTool::Geometry { tools, .. } if is_unread(tools)));
        });
    }
}

#[test]
fn a_surface_cut_without_a_pointed_tool_leaves_the_tool_unread() {
    let mut lane = SplitLane::new();
    lane.object("Split1", 40).count(1).body(110);
    split_of("moSurfCut_c", lane.lane(), |split| {
        let (targets, tools) = mode(split);
        assert_eq!(body_labels(targets), [NativeNameValue::Integers(vec![110])]);
        assert!(matches!(tools, SplitTool::Geometry { tools, .. } if is_unread(tools)));
    });
}

#[test]
fn a_partial_split_projects_several_source_bodies_and_tools() {
    let mut lane = SplitLane::new();
    lane.object("Split1", 40).count(2).body(105).body(99);
    lane.count(2).declare("moPlaneRef_w").plane(30);
    lane.declare("moSingleFaceRef_w").face(99, 21, 33);
    split_of("moSplit_c", lane.lane(), |split| {
        let (targets, tools) = mode(split);
        assert_eq!(
            body_labels(targets),
            [
                NativeNameValue::Integers(vec![105]),
                NativeNameValue::Integers(vec![99]),
            ]
        );
        let SplitTool::Geometry {
            tools,
            extend: None,
        } = tools
        else {
            panic!("expected several tools")
        };
        let Picks::Named(tools) = &tools.picks else {
            panic!("expected named tools")
        };
        assert_eq!(tools.as_slice().len(), 2);
        assert!(matches!(
            tools.as_slice()[0].target,
            PickTarget::Datum { .. }
        ));
        assert!(matches!(split.mode, SplitMode::ByTools { kept: None, .. }));
    });
}

#[test]
fn a_partial_split_does_not_infer_kept_or_consumed_pieces() {
    for closing in [0_u32, 1] {
        let mut lane = SplitLane::new();
        lane.object("Split1", 40).count(1).body(105);
        lane.count(1).declare("moPlaneRef_w").plane(30);
        lane.piece(105).piece(105).bytes(&closing.to_le_bytes());
        split_of("moSplit_c", lane.lane(), |split| {
            assert!(matches!(split.mode, SplitMode::ByTools { kept: None, .. }));
            assert_eq!(
                body_labels(mode(split).0),
                [NativeNameValue::Integers(vec![105])]
            );
        });
    }
}

#[test]
fn complete_split_lists_keep_all_pieces_with_the_existing_assumption() {
    use crate::carchive::reader::WalkedEntity;
    use crate::carchive::references::ReferenceList;
    use crate::resolved_features::profiles::ExactProfiles;
    use cadmpeg_ir::design::ops::body::{Kept, PieceForm};

    let ir = part_with_history(
        br#"<Keywords Name="Part"><Feature Name="Plane1" id="5"/><Feature Name="Plane2" id="6"/><Feature Name="Boss1" id="7"/><Feature Name="Boss2" id="8"/><Feature Name="Split1" id="9"/></Keywords>"#,
        &[
            ("moRefPlane_c", "Plane1", 5), ("moRefPlane_c", "Plane2", 6),
            ("moExtrusion_c", "Boss1", 7), ("moExtrusion_c", "Boss2", 8),
            ("moSplit_c", "Split1", 9),
        ],
    );
    let mut native = crate::test_support::native::sldprt_native(&ir);
    let mut raw = SplitLane::new();
    raw.object("Split1", 9).count(1).body(105);
    raw.count(1).declare("moPlaneRef_w").plane(5);
    native.feature_input_lanes = vec![raw.lane()];
    let lane = &native.feature_input_lanes[0];
    let at = lane
        .names
        .iter()
        .find(|name| name.value == "Split1")
        .unwrap()
        .offset;
    let at = usize::try_from(at).unwrap();
    let body = |source| Some(WalkedEntity::Body(Some(vec![0, source, 1, 1])));
    let lists = [
        vec![Some(WalkedEntity::Datum(5)), Some(WalkedEntity::Datum(6))],
        vec![body(7), body(8)],
        vec![body(7), body(8)],
    ]
    .into_iter()
    .enumerate()
    .map(|(index, items)| ReferenceList {
        at: at + index,
        items: Some(items),
    });
    let mut exact = ExactProfiles::default();
    exact.insert_reference_lists(&lane.id, lists.collect());
    let mut objects = objects(&native.feature_histories, &native.feature_input_lanes);
    objects.witnessed.exact_profiles = &exact;
    let (timeline, _, typed) = typed_timeline_with(&ir, &native, None, objects);
    let feature = timeline_feature(&timeline, "Split1");
    let Operation::Split(split) = &feature.definition.operation else {
        panic!("expected split")
    };
    let (targets, tools) = mode(split);
    let Picks::Named(targets) = &targets.picks else {
        panic!("expected targets")
    };
    assert_eq!(targets.as_slice().len(), 2);
    let SplitTool::Geometry { tools, .. } = tools else {
        panic!("expected tools")
    };
    let Picks::Named(tools) = &tools.picks else {
        panic!("expected tool picks")
    };
    assert_eq!(tools.as_slice().len(), 2);
    assert!(matches!(
        split.mode,
        SplitMode::ByTools {
            kept: Some(Kept::All {
                form: Some(PieceForm::Bodies)
            }),
            ..
        }
    ));
    assert!(noted(&typed.operations, SldprtLossCode::DesignSplitPiecesAssumed).is_some());
}
