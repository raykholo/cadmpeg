// SPDX-License-Identifier: Apache-2.0

use super::*;
use crate::design::sketches::{Sketch, SketchEntity, SketchEntityUse, SketchGeometry};
use cadmpeg_ir::design::ids::{SketchEntityId, SketchId};
use cadmpeg_ir::design::ops::sketch::PlanarCurve;
use cadmpeg_ir::math::Point2;
use cadmpeg_ir::scalar::{Length, PositiveLength};
use cadmpeg_ir::units::UnitVector2;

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

/// Replaces the circle of loop `index` with a full ellipse of the same centre.
fn make_ellipse(entities: &mut [SketchEntity], index: usize, major: [f64; 2], radii: [f64; 2]) {
    let SketchGeometry::Curve(PlanarCurve::Circle { center, .. }) = entities[index].geometry else {
        panic!("circle loop");
    };
    entities[index].geometry = SketchGeometry::Curve(PlanarCurve::Ellipse {
        center,
        major: UnitVector2::new(major).unwrap(),
        radii: radii.map(|radius| PositiveLength::new(radius).unwrap()),
        range: None,
    });
}

#[test]
fn full_ellipse_loop_holds_the_ellipse_inside_it() {
    let (sketch, mut entities) = circles(&[(0.0, 6.0), (0.0, 1.0)]);
    make_ellipse(&mut entities, 0, [0.0, -1.0], [6.25, 4.4]);
    make_ellipse(&mut entities, 1, [0.0, -1.0], [1.2, 1.0]);
    assert_eq!(
        divide(&sketch, &entities, &[loops(0, &[])]),
        Some(vec![loops(0, &[1]), loops(1, &[])])
    );
}

#[test]
fn full_ellipse_that_leaves_its_circle_divides_nothing() {
    // The circle of radius 5 passes the ends of the minor axis, not of the major axis.
    let (sketch, mut entities) = circles(&[(0.0, 5.0), (0.0, 1.0)]);
    make_ellipse(&mut entities, 1, [1.0, 0.0], [6.0, 2.0]);
    assert_eq!(divide(&sketch, &entities, &[loops(0, &[])]), None);
}
