// SPDX-License-Identifier: Apache-2.0

use super::*;
use crate::design::sketches::{Sketch, SketchEntity, SketchEntityUse, SketchGeometry};
use cadmpeg_ir::design::ids::{SketchEntityId, SketchId};
use cadmpeg_ir::math::Point2;
use cadmpeg_ir::scalar::Length;

const TOLERANCE: f64 = 1.0e-6;

/// One circle loop per `(centre u, radius)` on the line `v = 0`, in order.
fn circles(loops: &[(f64, f64)]) -> (Sketch, Vec<SketchEntity>) {
    let sketch_id = SketchId::mint("synthetic:test:id#sketch").unwrap();
    let mut entities = Vec::new();
    let mut profiles = Vec::new();
    for (ordinal, (u, radius)) in loops.iter().enumerate() {
        let id = SketchEntityId::mint(format!("synthetic:test:id#circle-{ordinal}")).unwrap();
        profiles.push(vec![SketchEntityUse {
            entity: id.clone(),
            reversed: false,
        }]);
        entities.push(SketchEntity::new(
            id,
            sketch_id.clone(),
            SketchGeometry::circle(Point2::new(*u, 0.0), Length::new(*radius).unwrap()).unwrap(),
        ));
    }
    let sketch = Sketch {
        id: sketch_id,
        name: None,
        visible: None,
        frame: crate::design::test_support::sketch_frame(),
        origin: None,
        profiles,
        native_ref: None,
    };
    (sketch, entities)
}

fn loops(outer: u32, holes: &[u32]) -> SketchProfileRegion {
    SketchProfileRegion::loops(outer, holes.to_vec()).unwrap()
}

fn divide(
    sketch: &Sketch,
    entities: &[SketchEntity],
    regions: &[SketchProfileRegion],
) -> Option<Vec<SketchProfileRegion>> {
    crate::test_support::with_decode_context(|ctx| {
        atomic_loop_regions(
            sketch,
            entities,
            regions,
            TOLERANCE,
            &ProfileGeometryWork::new(),
            ctx,
        )
    })
    .unwrap()
}

#[test]
fn region_whose_hole_skips_a_nested_loop_divides_at_that_loop() {
    // Loop 0 holds loop 2, loop 2 holds loop 1.
    let (sketch, entities) = circles(&[(0.0, 9.0), (0.0, 1.0), (0.0, 4.0)]);
    assert_eq!(
        divide(&sketch, &entities, &[loops(0, &[1])]),
        Some(vec![loops(0, &[2]), loops(2, &[1])])
    );
}

#[test]
fn region_that_lists_no_hole_for_an_inner_loop_covers_that_loop() {
    // Loop 0 holds loop 1, and loop 2 lies apart.
    let (sketch, entities) = circles(&[(0.0, 4.0), (0.0, 1.0), (20.0, 1.0)]);
    assert_eq!(
        divide(&sketch, &entities, &[loops(0, &[]), loops(2, &[])]),
        Some(vec![loops(0, &[1]), loops(1, &[]), loops(2, &[])])
    );
}

#[test]
fn atomic_regions_stay_as_stored() {
    let (sketch, entities) = circles(&[(0.0, 9.0), (0.0, 1.0), (0.0, 4.0)]);
    assert_eq!(
        divide(
            &sketch,
            &entities,
            &[loops(0, &[2]), loops(2, &[1]), loops(1, &[])]
        ),
        None
    );
}

#[test]
fn hole_outside_its_exterior_leaves_the_regions_undivided() {
    let (sketch, entities) = circles(&[(0.0, 4.0), (20.0, 1.0), (0.0, 1.0)]);
    assert_eq!(divide(&sketch, &entities, &[loops(0, &[1])]), None);
}

#[test]
fn loop_that_crosses_the_exterior_leaves_the_regions_undivided() {
    // Loop 2 crosses loop 0, and loop 0 holds loop 1.
    let (sketch, entities) = circles(&[(0.0, 4.0), (0.0, 1.0), (4.0, 2.0)]);
    assert_eq!(divide(&sketch, &entities, &[loops(0, &[])]), None);
}

fn named(circle_loops: &[(f64, f64)], loops: &[u32]) -> Option<SketchProfileRegion> {
    let (sketch, entities) = circles(circle_loops);
    crate::test_support::with_decode_context(|ctx| {
        named_loop_region(
            &sketch,
            &entities,
            loops,
            TOLERANCE,
            &ProfileGeometryWork::new(),
            ctx,
        )
    })
    .unwrap()
}

#[test]
fn the_named_loops_inside_one_named_loop_are_its_holes() {
    let ring = [(0.0, 5.0), (0.0, 8.0), (30.0, 1.0)];
    assert_eq!(named(&ring, &[0, 1]), Some(loops(1, &[0])));
    assert_eq!(named(&ring, &[1, 0]), Some(loops(1, &[0])));
    let plate = [(0.0, 9.0), (-4.0, 1.0), (4.0, 1.0)];
    assert_eq!(named(&plate, &[1, 0, 2]), Some(loops(0, &[1, 2])));
}

#[test]
fn named_loops_that_no_single_exterior_loop_holds_state_no_region() {
    // Loop 1 holds loop 0, and loop 2 lies apart.
    let apart = [(0.0, 1.0), (0.0, 4.0), (20.0, 1.0)];
    assert_eq!(named(&apart, &[2, 0, 1]), None);
    let row = (0..20)
        .map(|place| (f64::from(place) * 10.0, 1.0))
        .collect::<Vec<_>>();
    assert_eq!(named(&row, &(0..20).collect::<Vec<_>>()), None);
}

#[test]
fn a_named_loop_inside_a_named_hole_states_no_region() {
    let sketch = [(0.0, 9.0), (0.0, 4.0), (0.0, 1.0)];
    assert_eq!(named(&sketch, &[0, 1, 2]), None);
}

#[test]
fn an_inner_loop_that_is_not_named_leaves_the_region_open() {
    // Loop 0 holds loops 1 and 2, which lie apart.
    let sketch = [(0.0, 9.0), (-4.0, 1.0), (4.0, 1.0)];
    assert_eq!(named(&sketch, &[0, 1]), None);
    // Loop 2 lies inside the hole, so the region does not hold it.
    let sketch = [(0.0, 9.0), (0.0, 4.0), (0.0, 1.0)];
    assert_eq!(named(&sketch, &[0, 1]), Some(loops(0, &[1])));
    assert_eq!(named(&sketch, &[0, 2]), None);
}

#[test]
fn named_loops_that_cross_state_no_region() {
    assert_eq!(named(&[(0.0, 4.0), (3.0, 4.0)], &[0, 1]), None);
    assert_eq!(named(&[(0.0, 4.0), (3.0, 1.0)], &[0, 1]), None);
    assert_eq!(named(&[(0.0, 4.0), (0.0, 1.0)], &[0]), None);
}
