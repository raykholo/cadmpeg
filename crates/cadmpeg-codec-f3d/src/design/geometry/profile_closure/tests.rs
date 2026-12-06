// SPDX-License-Identifier: Apache-2.0

use super::*;
use cadmpeg_ir::design::ids::SketchEntityId;
use cadmpeg_ir::math::Point2;

const TOLERANCE: f64 = 1.0e-7;

fn lines(spans: &[((f64, f64), (f64, f64))]) -> (SketchId, Vec<SketchEntity>) {
    let sketch = SketchId::mint("synthetic:test:sketch#arrangement").unwrap();
    let entities = spans
        .iter()
        .enumerate()
        .map(|(index, (a, b))| {
            SketchEntity::new(
                SketchEntityId::mint(format!("synthetic:test:curve#{index}")).unwrap(),
                sketch.clone(),
                SketchGeometry::line(Point2::new(a.0, a.1), Point2::new(b.0, b.1)).unwrap(),
            )
        })
        .collect();
    (sketch, entities)
}

fn square() -> Vec<((f64, f64), (f64, f64))> {
    vec![
        ((0.0, 0.0), (2.0, 0.0)),
        ((2.0, 0.0), (2.0, 2.0)),
        ((2.0, 2.0), (0.0, 2.0)),
        ((0.0, 2.0), (0.0, 0.0)),
    ]
}

fn close_lines(spans: &[((f64, f64), (f64, f64))]) -> ClosedSketchProfiles {
    let (sketch, entities) = lines(spans);
    crate::test_support::with_decode_context(|ctx| close(ctx, &sketch, &entities, TOLERANCE))
        .unwrap()
}

#[test]
fn shared_wall_t_junctions_bound_two_rectangles() {
    let mut spans = square();
    spans.push(((1.0, 0.0), (1.0, 2.0)));
    let result = close_lines(&spans);
    assert_eq!(result.regions.len(), 2);
    assert!(result.unprofiled.is_empty());
    for region in result.regions {
        let SketchProfileRegion::Trimmed {
            outer_boundary,
            hole_boundaries,
        } = region
        else {
            panic!("trimmed face")
        };
        assert_eq!(outer_boundary.len(), 4);
        assert!(hole_boundaries.is_empty());
    }
}

#[test]
fn crossing_diagonals_bound_four_triangles() {
    let mut spans = square();
    spans.extend([((0.0, 0.0), (2.0, 2.0)), ((0.0, 2.0), (2.0, 0.0))]);
    let result = close_lines(&spans);
    assert_eq!(result.regions.len(), 4);
    assert!(result.unprofiled.is_empty());
    for region in result.regions {
        let SketchProfileRegion::Trimmed { outer_boundary, .. } = region else {
            panic!("trimmed face")
        };
        assert_eq!(outer_boundary.len(), 3);
    }
}

#[test]
fn overlapping_spans_keep_both_owners() {
    let mut spans = square();
    spans.push(((0.5, 0.0), (1.5, 0.0)));
    let result = close_lines(&spans);
    assert_eq!(result.regions.len(), 1);
    assert!(result.unprofiled.is_empty());
    let SketchProfileRegion::Trimmed { outer_boundary, .. } = &result.regions[0] else {
        panic!("trimmed face")
    };
    assert_eq!(outer_boundary.len(), 6);
}

#[test]
fn dangling_span_remains_unprofiled() {
    let mut spans = square();
    spans.push(((1.0, 0.0), (1.0, 1.0)));
    let result = close_lines(&spans);
    assert_eq!(result.regions.len(), 1);
    assert_eq!(result.unprofiled.len(), 1);
    assert_eq!(result.unprofiled[0].0.as_str(), "synthetic:test:curve#4");
}

#[test]
fn simple_loop_keeps_its_uses_and_indices() {
    let (sketch, entities) = lines(&square());
    crate::test_support::with_decode_context(|ctx| {
        let previous = endpoint_sketch_profiles(ctx, &sketch, &entities, TOLERANCE)?;
        let current = close(ctx, &sketch, &entities, TOLERANCE)?;
        assert_eq!(current.profiles, previous.profiles);
        assert_eq!(current.regions.len(), 1);
        assert!(current.unprofiled.is_empty());
        assert!(current.losses.is_empty());
        Ok::<_, CodecError>(())
    })
    .unwrap();
}

#[test]
fn nested_square_is_a_hole_of_the_smallest_container() {
    let mut spans = square();
    spans.extend([
        ((0.5, 0.5), (1.5, 0.5)),
        ((1.5, 0.5), (1.5, 1.5)),
        ((1.5, 1.5), (0.5, 1.5)),
        ((0.5, 1.5), (0.5, 0.5)),
    ]);
    let result = close_lines(&spans);
    assert_eq!(result.regions.len(), 2);
    let holes: usize = result
        .regions
        .iter()
        .map(|region| match region {
            SketchProfileRegion::Trimmed {
                hole_boundaries, ..
            } => hole_boundaries.len(),
            _ => panic!("trimmed face"),
        })
        .sum();
    assert_eq!(holes, 1);
}

#[test]
fn overlapping_arcs_keep_both_owners_and_two_bounded_faces() {
    let (sketch, mut entities) = lines(&[((-1.0, 0.0), (1.0, 0.0))]);
    for (index, (start, end)) in [
        (0.0, std::f64::consts::PI),
        (std::f64::consts::PI, std::f64::consts::TAU),
        (0.0, std::f64::consts::FRAC_PI_2),
    ]
    .into_iter()
    .enumerate()
    {
        entities.push(SketchEntity::new(
            SketchEntityId::mint(format!("synthetic:test:arc#{index}")).unwrap(),
            sketch.clone(),
            SketchGeometry::arc(
                Point2::new(0.0, 0.0),
                cadmpeg_ir::scalar::Length::new(1.0).unwrap(),
                cadmpeg_ir::scalar::Angle::new(start).unwrap(),
                cadmpeg_ir::scalar::Angle::new(end).unwrap(),
            )
            .unwrap(),
        ));
    }
    let result =
        crate::test_support::with_decode_context(|ctx| close(ctx, &sketch, &entities, TOLERANCE))
            .unwrap();
    assert_eq!(result.regions.len(), 2);
    assert!(result.unprofiled.is_empty());
}

#[test]
fn tolerance_incidence_charges_an_assumption() {
    let mut spans = square();
    spans[1].0 .0 += TOLERANCE * 0.5;
    let result = close_lines(&spans);
    assert_eq!(result.regions.len(), 1);
    assert!(result
        .losses
        .iter()
        .any(|note| note.code == F3dLossCode::SketchProfileToleranceAssumed.kind()));
}

#[test]
fn mixed_construction_carriers_keep_the_non_construction_boundary() {
    let (sketch, mut entities) = lines(&square());
    let mut construction = entities[0].clone();
    construction = SketchEntity::new(
        SketchEntityId::mint("synthetic:test:curve#construction").unwrap(),
        sketch.clone(),
        construction.geometry,
    );
    construction.construction = true;
    entities.push(construction);
    let result =
        crate::test_support::with_decode_context(|ctx| close(ctx, &sketch, &entities, TOLERANCE))
            .unwrap();
    assert_eq!(result.regions.len(), 1);
    assert!(result.unprofiled.is_empty());
    assert!(result
        .losses
        .iter()
        .any(|note| note.code == F3dLossCode::SketchProfileConstructionAssumed.kind()));
}
