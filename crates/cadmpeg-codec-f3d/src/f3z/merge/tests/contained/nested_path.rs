// SPDX-License-Identifier: Apache-2.0
//! Component paths that name an occurrence two or more placements inside an
//! external occurrence.

use std::collections::{BTreeMap, BTreeSet};

use super::super::super::{
    place_contained_poses_in_members_cached, ContainedPass, InstanceScopes, MemberPoseIndex,
    PoseScope,
};
use super::{
    inline_cross_document, inline_local, nested_retained, occurrence, placed_reference_edit,
    reference, translation, NESTED_ROLE, PLACEMENT, ROLE, ROOT_COMPONENT,
};
use crate::loss::F3dLossCode;
use crate::records::feature::scope::{DesignFeatureKind, DesignParameterScope};
use crate::records::xref::{
    XrefContainedPose, XrefCurrentPose, XrefNestedContainedPose, XrefReference,
};
use crate::test_support::local_reference;
use crate::xref::operation_pose::LastOperation;
use crate::xref::{nested_contained_component_path_pose, XrefTable};

const CHAIN_ROLE: &str = "eeeeffff-0000-1111-2222-333344445555";

/// The path elements: the local placement of the external occurrence, its
/// contained placement, the placement below that one, and the root component.
fn elements(path: [u64; 2]) -> [Vec<u8>; 4] {
    [
        inline_local(8506, PLACEMENT),
        inline_cross_document(path[0], PLACEMENT, ROLE),
        inline_cross_document(path[1], PLACEMENT, NESTED_ROLE),
        inline_cross_document(152, ROOT_COMPONENT, NESTED_ROLE),
    ]
}

/// A carrier that stores the `elements` in the given order and closes with the
/// chain of the three placements, outermost first. The chain names the inner
/// placement by a link name of its own.
fn carrier(entity_id: u64, path: [u64; 2], order: [usize; 4], transform: [[f64; 4]; 4]) -> Vec<u8> {
    let elements = elements(path);
    let mut bytes = Vec::new();
    bytes.extend_from_slice(&3_u32.to_le_bytes());
    bytes.extend_from_slice(b"284");
    bytes.extend_from_slice(&entity_id.to_le_bytes());
    bytes.extend_from_slice(&0_u32.to_le_bytes());
    bytes.push(1);
    bytes.extend_from_slice(&4_u32.to_le_bytes());
    for element in order {
        bytes.extend(&elements[element]);
        bytes.extend_from_slice(&0_u32.to_le_bytes());
    }
    bytes.push(0);
    bytes.push(0);
    for value in transform.into_iter().flatten() {
        bytes.extend_from_slice(&value.to_le_bytes());
    }
    bytes.extend_from_slice(&3_u32.to_le_bytes());
    for placement in &elements[..2] {
        bytes.extend(placement);
    }
    bytes.extend(inline_cross_document(path[1], PLACEMENT, CHAIN_ROLE));
    bytes.extend(inline_cross_document(152, ROOT_COMPONENT, NESTED_ROLE));
    bytes.extend(local_reference(3));
    bytes
}

fn with_nested_path(path: [u64; 2], world: [[f64; 4]; 4]) -> XrefReference {
    let bytes = carrier(12, path, [0, 1, 2, 3], world);
    let pose = nested_contained_component_path_pose(&bytes, None).unwrap();
    let mut reference = reference(Vec::new());
    reference.nested_contained_poses = vec![XrefNestedContainedPose {
        carrier_record_index: pose.carrier_record_index,
        frame_bytes: bytes.into(),
        path_record_indices: pose.path_record_indices,
        owner_record_indices: pose.owner_record_indices,
        transform: pose.transform.map(|rows| rows.try_into().unwrap()),
        superseded: false,
    }];
    reference
}

fn x_of(ir: &cadmpeg_ir::CadIr, position: usize) -> f64 {
    ir.model.occurrences[position]
        .transform
        .unwrap_or_default()
        .rows()[0][3]
}

#[test]
fn a_path_of_several_placements_names_them_in_chain_order() {
    let world = translation(1.0, 2.0, 3.0);
    for order in [[0, 1, 2, 3], [0, 1, 3, 2], [3, 2, 1, 0], [2, 3, 0, 1]] {
        let bytes = carrier(12, [496, 497], order, world);
        let pose = nested_contained_component_path_pose(&bytes, None).unwrap();
        assert_eq!(pose.carrier_record_index, 12, "{order:?}");
        assert_eq!(pose.role, ROLE, "{order:?}");
        assert_eq!(pose.placement_record_index, 8506, "{order:?}");
        assert_eq!(pose.path_record_indices, [496, 497], "{order:?}");
        assert!(pose.owner_record_indices.is_empty(), "{order:?}");
        assert_eq!(pose.transform, Some(world), "{order:?}");
        assert!(crate::xref::contained_component_path_pose(&bytes, None).is_none());
    }
}

#[test]
fn a_path_of_several_placements_must_fill_its_record() {
    let mut bytes = carrier(12, [496, 497], [0, 1, 2, 3], translation(1.0, 2.0, 3.0));
    for end in 0..bytes.len() {
        assert!(
            nested_contained_component_path_pose(&bytes[..end], None).is_none(),
            "{end}"
        );
    }
    bytes.push(0);
    assert!(nested_contained_component_path_pose(&bytes, None).is_none());
}

#[test]
fn a_path_of_several_placements_requires_a_chain_of_its_own_elements() {
    let world = translation(1.0, 2.0, 3.0);
    let inner = inline_cross_document(497, PLACEMENT, CHAIN_ROLE);
    let outer = inline_cross_document(496, PLACEMENT, ROLE);
    let mut other_document = inner.clone();
    let document = inner
        .windows(4)
        .position(|window| window == *b"1\x001\0")
        .unwrap();
    other_document[document] = b'9';
    for (element, other) in [
        (&inner, inline_cross_document(498, PLACEMENT, CHAIN_ROLE)),
        (&inner, other_document),
        (&outer, inline_cross_document(496, PLACEMENT, CHAIN_ROLE)),
    ] {
        let mut bytes = carrier(12, [496, 497], [0, 1, 2, 3], world);
        let in_chain = bytes
            .windows(element.len())
            .rposition(|window| window == element.as_slice())
            .unwrap();
        bytes[in_chain..in_chain + element.len()].copy_from_slice(&other);
        assert!(nested_contained_component_path_pose(&bytes, None).is_none());
    }
}

#[test]
fn a_retained_nested_path_matches_only_its_own_record() {
    let reference = with_nested_path([496, 497], translation(1.0, 2.0, 3.0));
    assert!(crate::xref::contained_poses_match(&reference));

    let mut moved = reference.clone();
    moved.nested_contained_poses[0].transform =
        Some(translation(1.0, 2.0, 4.0).try_into().unwrap());
    assert!(!crate::xref::contained_poses_match(&moved));

    let mut renamed = reference;
    renamed.nested_contained_poses[0].path_record_indices = vec![496, 498];
    assert!(!crate::xref::contained_poses_match(&renamed));
}

/// The insertion stands at x = 15 mm and the contained occurrence 30 mm further.
/// The path puts the occurrence below it at x = 90 mm; the placements above it
/// stay. The occurrence belongs to the referenced design or to a design that
/// the referenced design inserts.
#[test]
fn a_path_of_several_placements_places_only_its_last_occurrence() {
    for scope in ["f3d:role/occurrence-0", "f3d:role/occurrence-0/xref/inner"] {
        let (ir, losses, _) = placed_reference_edit(
            with_nested_path([496, 497], translation(9.0, 0.0, 0.0)),
            10.0,
            |ir, parents| {
                let id = format!("{scope}@model:occurrence#part-497");
                ir.model.occurrences[6].id =
                    cadmpeg_ir::ids::OccurrenceId::mint(id.as_str()).unwrap();
                parents[6] = (id, Some(parents[5].0.clone()));
            },
        );
        assert!((x_of(&ir, 3) - 10.0).abs() < 1e-9, "{scope}");
        assert!((x_of(&ir, 5) - 30.0).abs() < 1e-9, "{scope}");
        assert!((x_of(&ir, 6) - 45.0).abs() < 1e-9, "{scope}");
        assert_eq!(losses, [F3dLossCode::XrefContainedPose.kind()], "{scope}");
    }
}

#[test]
fn a_path_of_several_placements_that_reaches_no_occurrence_stays_native() {
    // Occurrence 497 stands beside 496, not below it.
    let (ir, losses, _) = placed_reference_edit(
        with_nested_path([496, 497], translation(9.0, 0.0, 0.0)),
        10.0,
        |_, _| {},
    );
    assert!((x_of(&ir, 6) + 30.0).abs() < 1e-9);
    assert_eq!(losses, [F3dLossCode::XrefContainedPoseNative.kind()]);
}

/// The insertion is stored at x = 15 mm with the contained occurrence 30 mm
/// further, and a nested-design carrier puts that occurrence at x = 90 mm. An
/// own present pose keeps the insertion, so the occurrence moves inside it; an
/// outdated one leaves the insertion to the carrier.
#[test]
fn an_own_present_pose_keeps_the_insertion_of_a_nested_design_carrier() {
    for (superseded, insertion, part) in [(false, 10.0, 75.0), (true, 55.0, 30.0)] {
        let mut reference = reference(vec![nested_retained(12, 496, translation(9.0, 0.0, 0.0))]);
        reference.current_pose = Some(XrefCurrentPose {
            carrier_record_index: 11,
            frame_bytes: Vec::new().into(),
            transform: Some(translation(1.5, 0.0, 0.0).try_into().unwrap()),
            last_operation_record_index: None,
            last_operation_transform: None,
            superseded,
        });
        let (ir, losses, _) = placed_reference_edit(reference, 10.0, |_, _| {});
        assert!((x_of(&ir, 3) - insertion).abs() < 1e-9, "{superseded}");
        assert!((x_of(&ir, 5) - part).abs() < 1e-9, "{superseded}");
        assert_eq!(losses, [F3dLossCode::XrefContainedPose.kind()]);
    }
}

/// The path moves occurrence 497 from x = 15 mm to 90 mm. Below it stand 498
/// at x = 22 mm and, below that, 499 at x = 23 mm. An occurrence that a design
/// outside 497 poses keeps its place. One that no design poses, or that 497's
/// own design poses, moves along.
#[test]
fn a_path_of_several_placements_keeps_the_occurrences_that_an_outer_design_poses() {
    const INSERTION: usize = 3;
    const MOVED: usize = 6;
    const CHILD: usize = 7;
    const GRANDCHILD: usize = 8;
    let table = XrefTable {
        references: vec![with_nested_path([496, 497], translation(9.0, 0.0, 0.0))],
        ..Default::default()
    };
    for (stated, child, grandchild) in [
        (None, 7.0, 1.0),
        (Some((CHILD, None)), -68.0, 1.0),
        (Some((CHILD, Some(INSERTION))), -68.0, 1.0),
        (Some((CHILD, Some(MOVED))), 7.0, 1.0),
        (Some((GRANDCHILD, None)), 7.0, -74.0),
        (Some((GRANDCHILD, Some(CHILD))), 7.0, 1.0),
    ] {
        let (mut ir, _, _) = placed_reference_edit(reference(Vec::new()), 10.0, |ir, parents| {
            parents[MOVED].1 = Some(parents[5].0.clone());
            for (record, x) in [(498, 7.0), (499, 1.0)] {
                let id = format!("f3d:role/occurrence-0@model:occurrence#part-{record}");
                ir.model.occurrences.push(occurrence(&id, None, x));
                let parent = parents[parents.len() - 1].0.clone();
                parents.push((id, Some(parent)));
            }
        });
        let ctx = cadmpeg_core::decode::test_support::service_decode_context();
        let scopes = InstanceScopes::new();
        let mut index =
            MemberPoseIndex::build(&ctx, &ir, ir.native.namespace("f3d").unwrap(), &scopes)
                .unwrap();
        index.stated.extend(stated);
        let mut cached = Some(index);
        place_contained_poses_in_members_cached(
            &ctx,
            &mut ir,
            &table,
            &mut Vec::new(),
            &mut BTreeSet::new(),
            PoseScope {
                pass: ContainedPass::Nested,
                boundary: None,
                instance_scopes: &scopes,
            },
            &mut cached,
        )
        .unwrap();
        for (position, expected) in [(MOVED, 45.0), (CHILD, child), (GRANDCHILD, grandchild)] {
            let found = x_of(&ir, position);
            assert!(
                (found - expected).abs() < 1e-9,
                "{stated:?}, {position}: {found}, {expected}"
            );
        }
        assert_eq!(cached.unwrap().stated.get(&MOVED), Some(&None));
    }
}

/// The insertion moved last in operation 20. The path (carrier 21) goes through
/// 496, which only carrier 22 states after that operation.
#[test]
fn a_path_written_with_the_last_move_yields_when_its_first_placement_has_no_carrier() {
    let base = || {
        let mut reference = with_nested_path([496, 497], translation(9.0, 0.0, 0.0));
        reference.nested_contained_poses[0].carrier_record_index = 21;
        reference.current_pose = Some(XrefCurrentPose {
            carrier_record_index: 11,
            frame_bytes: Vec::new().into(),
            transform: None,
            last_operation_record_index: Some(20),
            last_operation_transform: None,
            superseded: false,
        });
        reference
    };
    let first = |contained_record_index: u64, carrier_record_index: u64| XrefContainedPose {
        carrier_record_index,
        frame_bytes: Vec::new().into(),
        contained_record_index,
        owner_record_indices: Vec::new(),
        transform: None,
    };
    let superseded =
        |reference: &XrefReference| reference.supersedes(&reference.nested_contained_poses[0]);
    assert!(superseded(&base()));
    for (contained, carrier, expected) in [(496, 22, false), (496, 19, true), (497, 22, true)] {
        let mut reference = base();
        reference.contained_poses = vec![first(contained, carrier)];
        assert_eq!(superseded(&reference), expected, "{contained}, {carrier}");
    }
    let mut older = base();
    older.nested_contained_poses[0].carrier_record_index = 19;
    assert!(!superseded(&older));
    let mut unmoved = base();
    unmoved.current_pose = None;
    assert!(!superseded(&unmoved));
}

/// The last operation of an insertion marks the paths that it supersedes. A
/// timeline step of the same design between the operation and the carrier shows
/// that the occurrence at the end of the path moved later, on its own.
#[test]
fn a_stated_last_operation_marks_the_paths_it_supersedes() {
    const STREAM: &str = "Fusion[Active]/Design1/BulkStream.dat";
    for (item, step, expected) in [
        (20, None, true),
        (30, None, false),
        (20, Some((STREAM, 25)), false),
        (20, Some((STREAM, 20)), true),
        (20, Some((STREAM, 31)), true),
        (
            20,
            Some(("Fusion[Active]/Design2/BulkStream.dat", 25)),
            true,
        ),
    ] {
        let mut reference = with_nested_path([496, 497], translation(9.0, 0.0, 0.0));
        reference.nested_contained_poses[0].carrier_record_index = 30;
        reference.placement_source.as_mut().unwrap().stream = crate::ids::native_scope(STREAM);
        reference.current_pose = Some(XrefCurrentPose {
            carrier_record_index: 11,
            frame_bytes: Vec::new().into(),
            transform: None,
            last_operation_record_index: None,
            last_operation_transform: None,
            superseded: false,
        });
        let id = reference.id.clone();
        let (mut ir, _, _) = placed_reference_edit(reference, 10.0, |_, _| {});
        crate::test_support::native_fixture::update_f3d_native(&mut ir, |native| {
            native.design_parameter_scopes = step
                .map(|(stream, index)| {
                    DesignParameterScope::empty(
                        &format!(
                            "{}:design-parameter-scope#{index}",
                            crate::ids::native_scope(stream)
                        ),
                        DesignFeatureKind::Extrude,
                        index,
                    )
                })
                .into_iter()
                .collect();
        });
        let last = LastOperation {
            item,
            pose: translation(0.0, 0.0, 0.0).try_into().unwrap(),
        };
        crate::xref_compose::operation_pose::state_last_operations(
            &cadmpeg_core::decode::test_support::service_decode_context(),
            &mut ir,
            &BTreeMap::from([(id, last)]),
        )
        .unwrap();
        let references: Vec<XrefReference> = ir
            .native
            .namespace("f3d")
            .unwrap()
            .arena_as("xref_references")
            .unwrap();
        let [reference] = references.as_slice() else {
            panic!("{references:?}");
        };
        assert_eq!(
            reference.nested_contained_poses[0].superseded, expected,
            "{item}, {step:?}"
        );
    }
}

/// The path states occurrence 497 at x = 90 mm; it stands at 15 mm.
#[test]
fn a_superseded_path_stays_native() {
    for (superseded, x) in [(false, 90.0), (true, 15.0)] {
        let mut reference = with_nested_path([496, 497], translation(9.0, 0.0, 0.0));
        reference.nested_contained_poses[0].superseded = superseded;
        let (ir, losses, _) = placed_reference_edit(reference, 10.0, |_, parents| {
            parents[6].1 = Some(parents[5].0.clone());
        });
        let world: f64 = [2, 3, 5, 6]
            .iter()
            .map(|&position| x_of(&ir, position))
            .sum();
        assert!((world - x).abs() < 1e-9, "{superseded}: {world}");
        let code = if superseded {
            F3dLossCode::XrefContainedPoseNative
        } else {
            F3dLossCode::XrefContainedPose
        };
        assert_eq!(losses, [code.kind()], "{superseded}");
    }
}

/// A nested-design carrier moves occurrence 496 inside the insertion, from
/// x = 45 mm to 90 mm. Occurrence 498 stands 7 mm further, below 496. It keeps
/// its place when a design outside 496 poses it and moves along otherwise.
#[test]
fn a_nested_design_carrier_keeps_the_occurrences_that_an_outer_design_poses() {
    const INSERTION: usize = 3;
    const MOVED: usize = 5;
    const CHILD: usize = 7;
    let mut carrier = reference(vec![nested_retained(12, 496, translation(9.0, 0.0, 0.0))]);
    carrier.current_pose = Some(XrefCurrentPose {
        carrier_record_index: 11,
        frame_bytes: Vec::new().into(),
        transform: Some(translation(1.5, 0.0, 0.0).try_into().unwrap()),
        last_operation_record_index: None,
        last_operation_transform: None,
        superseded: false,
    });
    let table = XrefTable {
        references: vec![carrier],
        ..Default::default()
    };
    for (frame, child) in [
        (None, 7.0),
        (Some(None), -38.0),
        (Some(Some(INSERTION)), -38.0),
        (Some(Some(MOVED)), 7.0),
    ] {
        let (mut ir, _, _) = placed_reference_edit(reference(Vec::new()), 10.0, |ir, parents| {
            let id = "f3d:role/occurrence-0@model:occurrence#part-498".to_owned();
            ir.model.occurrences.push(occurrence(&id, None, 7.0));
            parents.push((id, Some(parents[MOVED].0.clone())));
        });
        let ctx = cadmpeg_core::decode::test_support::service_decode_context();
        let scopes = InstanceScopes::new();
        let mut index =
            MemberPoseIndex::build(&ctx, &ir, ir.native.namespace("f3d").unwrap(), &scopes)
                .unwrap();
        index.stated.extend(frame.map(|frame| (CHILD, frame)));
        place_contained_poses_in_members_cached(
            &ctx,
            &mut ir,
            &table,
            &mut Vec::new(),
            &mut BTreeSet::new(),
            PoseScope {
                pass: ContainedPass::Nested,
                boundary: None,
                instance_scopes: &scopes,
            },
            &mut Some(index),
        )
        .unwrap();
        for (position, expected) in [(MOVED, 75.0), (CHILD, child)] {
            let found = x_of(&ir, position);
            assert!(
                (found - expected).abs() < 1e-9,
                "{frame:?}, {position}: {found}, {expected}"
            );
        }
    }
}
