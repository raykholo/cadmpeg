// SPDX-License-Identifier: Apache-2.0
//! The six holes of NIST CTC-01. The start, the direction and the depth of
//! each hole are those of the cylinders and cones in the STEP file of the same
//! test case.

use cadmpeg_ir::design::construction::{InputReference, Relation, ScalarDimension};
use cadmpeg_ir::design::dimension::Dimension;
use cadmpeg_ir::design::feature::FeatureOperation;
use cadmpeg_ir::design::names::{CodecName, NativeName, NativeNameValue};
use cadmpeg_ir::design::ops::dressup::{Hole, HolePositions};
use cadmpeg_ir::design::ops::shared::Limit;
use cadmpeg_ir::design::options::NativeOption;
use cadmpeg_ir::design::selection::Picks;
use cadmpeg_ir::scalar::Length;
use cadmpeg_test_support::EditableDecodeResult;

use crate::loss::CreoLossCode;
use crate::test_support::test_design as design;

const EPS_MM: f64 = 1.0e-9;

fn close(found: [f64; 3], expected: [f64; 3]) -> bool {
    found
        .iter()
        .zip(expected)
        .all(|(found, expected)| (found - expected).abs() <= EPS_MM)
}

fn geometry_id(name: Option<&NativeName>) -> i64 {
    match name.map(|name| &name.value) {
        Some(NativeNameValue::Integers(ids)) if ids.len() == 1 => ids[0],
        other => panic!("one geometry id: {other:?}"),
    }
}

/// The hole of a feature with the position, direction and start face it
/// states.
fn assert_starts(hole: &Hole, position: [f64; 3], direction: [f64; 3], start: i64) {
    let HolePositions::Placed(points) = &hole.positions else {
        panic!("placed: {hole:?}");
    };
    let [point] = points.as_slice() else {
        panic!("one position: {points:?}");
    };
    let found = point.resolved.expect("position").get();
    assert!(close(found.into(), position), "{found:?}");
    let found = hole
        .direction
        .as_ref()
        .and_then(|direction| direction.resolved)
        .expect("direction");
    assert!(close((*found.as_raw()).into(), direction), "{found:?}");
    let Some(Picks::Named(picks)) = hole.start.as_ref().map(|start| &start.picks) else {
        panic!("named start: {:?}", hole.start);
    };
    assert_eq!(geometry_id(picks.as_slice()[0].native.as_ref()), start);
}

pub(super) fn nist_ctc_01_holes_state_their_depth_and_drilling_side(
    result: &EditableDecodeResult,
) {
    let hole = |id| match &design::feature(result.ir(), id).operation {
        FeatureOperation::Hole(hole) => hole.as_ref(),
        other => panic!("hole {id}: {other:?}"),
    };
    for (id, x, y) in [
        (333, -160.0, 45.0),
        (406, -160.0, -45.0),
        (407, 160.0, -45.0),
        (408, 160.0, 45.0),
    ] {
        assert_starts(hole(id), [x, y, 0.0], [0.0, 0.0, -1.0], 335);
        assert_eq!(hole(id).extent, Some(Limit::ThroughAll));
    }
    for (id, x) in [(2078, -30.0), (2108, 30.0)] {
        assert_starts(hole(id), [x, -125.0, -25.0], [0.0, 1.0, 0.0], 240);
        let Some(Limit::Amount(Dimension::Literal(depth))) = &hole(id).extent else {
            panic!("depth of {id}: {:?}", hole(id).extent);
        };
        assert!((depth.get() - 45.0).abs() <= EPS_MM);
    }
    for code in [
        CreoLossCode::FeatureHoleDirectionAssumed,
        CreoLossCode::FeatureHoleDepthComputed,
    ] {
        let kind = code.kind();
        assert!(result.report().losses.iter().all(|loss| loss.code != kind));
    }

    // The references of the leader are the inputs of its position. Those of
    // its pattern member are not.
    let inputs = |id| {
        let HolePositions::Placed(points) = &hole(id).positions else {
            panic!("placed: {id}");
        };
        &points[0].inputs
    };
    let offsets = inputs(2078)
        .iter()
        .map(|input| {
            assert_eq!(
                input.role.as_ref().map(|role| &role.relation),
                Some(&Relation::Offset)
            );
            let Some(InputReference::Picks(selection)) = &input.reference else {
                panic!("picks: {input:?}");
            };
            let Picks::Named(picks) = &selection.picks else {
                panic!("named plane: {selection:?}");
            };
            let Some(ScalarDimension::Length(Dimension::Literal(distance))) = &input.value else {
                panic!("distance: {input:?}");
            };
            let plane = geometry_id(picks.as_slice()[0].native.as_ref());
            (plane, distance.get())
        })
        .collect::<Vec<_>>();
    assert_eq!(offsets, [(2082, 25.0), (2, -30.0)]);
    assert!(inputs(2108).iter().all(|input| input.role.is_none()));

    // Each member names its pattern header, its leader and its displacement.
    let key = CodecName::new(&cadmpeg_ir::codec_id!("creo"), "pattern").expect("key");
    let integer = |id| NativeOption::Integer(Dimension::Literal(id));
    let length = |value| {
        let value = Length::new(value).expect("length");
        NativeOption::Length(Dimension::Literal(value))
    };
    for (id, header, leader, displacement) in [
        (406, 403, 333, [0.0, -90.0, 0.0]),
        (407, 403, 333, [320.0, -90.0, 0.0]),
        (408, 403, 333, [320.0, 0.0, 0.0]),
        (2108, 2107, 2078, [60.0, 0.0, 0.0]),
    ] {
        assert_eq!(
            hole(id).native_options.get(&key),
            Some(&NativeOption::List(vec![
                integer(header),
                integer(leader),
                NativeOption::List(displacement.map(length).into()),
            ]))
        );
    }
    for id in [333, 2078] {
        assert_eq!(hole(id).native_options.get(&key), None);
    }
}
