// SPDX-License-Identifier: Apache-2.0

use super::*;
use cadmpeg_ir::design::ids::{SketchEntityId, SketchId};
use cadmpeg_ir::math::{Point2, Point3, Vector3};

#[test]
fn partial_interval_selection_is_unique_and_checks_the_piece_ordinal() {
    let id = SketchId::mint("synthetic:test:sketch#partial").unwrap();
    let entities = [
        ((-1.0, 0.0), (3.0, 0.0)),
        ((2.0, 0.0), (2.0, 2.0)),
        ((2.0, 2.0), (0.0, 2.0)),
        ((0.0, 2.0), (0.0, 0.0)),
    ]
    .into_iter()
    .enumerate()
    .map(|(i, (a, b))| {
        SketchEntity::new(
            SketchEntityId::mint(format!("synthetic:test:curve#{i}")).unwrap(),
            id.clone(),
            SketchGeometry::line(Point2::new(a.0, a.1), Point2::new(b.0, b.1)).unwrap(),
        )
    })
    .collect::<Vec<_>>();
    let closed = crate::test_support::with_decode_context(|ctx| {
        crate::design::geometry::closed_sketch_profiles(ctx, &id, &entities, 1.0e-7)
    })
    .unwrap();
    assert_eq!(closed.regions.len(), 1);
    let mut sketch = Sketch {
        id,
        name: None,
        visible: None,
        frame: crate::design::sketches::SketchFrame::new(
            Point3::new(0.0, 0.0, 0.0),
            Vector3::new(0.0, 0.0, 1.0),
            Vector3::new(1.0, 0.0, 0.0),
        )
        .unwrap(),
        profiles: closed.profiles,
        regions: closed.regions,
        profile_tolerance: Some(1.0e-7),
        native_ref: None,
    };
    let mut members = vec![(
        false,
        entities
            .iter()
            .enumerate()
            .map(|(i, e)| {
                (
                    SketchEntityUse {
                        entity: e.id().clone(),
                        reversed: false,
                    },
                    if i == 0 { [2, 3] } else { [1, 1] },
                )
            })
            .collect::<Vec<_>>(),
    )];
    let selected = matching_region(&sketch, &members, &entities).expect("selected partial face");
    let SketchProfileRegion::Trimmed { outer_boundary, .. } = selected else {
        panic!("trimmed region")
    };
    let bottom = outer_boundary
        .iter()
        .find(|usage| usage.entity == *entities[0].id())
        .unwrap();
    assert_eq!(bottom.parameter_range.endpoints(), [0.25, 0.75]);
    members[0].1[0].1 = [1, 3];
    assert!(matching_region(&sketch, &members, &entities).is_none());
    members[0].1[0].1 = [2, 3];
    members[0].1[0].0.reversed = true;
    assert!(matching_region(&sketch, &members, &entities).is_none());
    members[0].1[0].0.reversed = false;
    sketch.regions.push(sketch.regions[0].clone());
    assert!(matching_region(&sketch, &members, &entities).is_none());
}
