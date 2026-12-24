// SPDX-License-Identifier: Apache-2.0

use super::super::super::own_rings::{group_rings, resolve_group};
use super::super::super::ring_areas::{resolve, RingAreas};
use super::super::super::ScopedExtrudeProfileResolution;
use super::own_rings::{read_group_with, Ring, Shape, OLDER, SIDES, WHOLE_SIDES};
use super::*;
use crate::design::profiles::PlanarProfileRef;
use cadmpeg_core::CodecError;

/// A region by its outer pieces, the curves of these pieces, and its holes.
type Outline = (usize, usize, usize);

fn areas(
    group: &DesignConstructionOperandGroup,
    path: &EntitySelectionPathResolution<'_>,
    resolution: ScopedExtrudeProfileResolution<'_>,
) -> Result<Option<RingAreas>, CodecError> {
    let Some(stored) = group_rings(group, path) else {
        return Ok(None);
    };
    resolve(stored, resolution)
}

/// Read one region of `rings` in a Sketch of `outline`, with identities 1 to
/// 4, and `extra`, with identities from 5.
fn found(outline: [Shape; 4], extra: &[Shape], rings: &[Ring]) -> Option<RingAreas> {
    let extra = extra
        .iter()
        .map(|shape| (*shape, OLDER))
        .collect::<Vec<_>>();
    read_group_with(outline, None, &extra, rings, &[], areas)
}

/// The regions that [`found`] gives and whether a ring has a spur.
fn read(outline: [Shape; 4], extra: &[Shape], rings: &[Ring]) -> Option<(Vec<Outline>, bool)> {
    let found = found(outline, extra, rings)?;
    let PlanarProfileRef::SketchRegions { regions, .. } = found.profile else {
        panic!("sketch regions");
    };
    let outlines = regions
        .iter()
        .map(|region| match region {
            SketchProfileRegion::Trimmed {
                outer_boundary,
                hole_boundaries,
            } => (
                outer_boundary.len(),
                outer_boundary
                    .iter()
                    .map(|use_| &use_.entity)
                    .collect::<std::collections::HashSet<_>>()
                    .len(),
                hole_boundaries.len(),
            ),
            SketchProfileRegion::Loops { .. } => panic!("trimmed region"),
        })
        .collect();
    Some((outlines, found.spur))
}

fn stays_open(outline: [Shape; 4], extra: &[Shape], rings: &[Ring]) -> bool {
    let extra = extra
        .iter()
        .map(|shape| (*shape, OLDER))
        .collect::<Vec<_>>();
    read_group_with(outline, None, &extra, rings, &[], resolve_group).is_none()
}

#[test]
fn a_hole_ring_across_the_exterior_ring_cuts_a_notch() {
    let shapes = [
        Shape::Circle((10.0, 1.0), 2.0),
        Shape::Circle((15.0, 6.0), 1.0),
    ];
    let rings = [
        WHOLE_SIDES.to_vec(),
        vec![(5, [1, 1, 1])],
        vec![(6, [1, 1, 1])],
    ];
    assert!(stays_open(SIDES, &shapes, &rings));
    assert_eq!(
        read(SIDES, &shapes, &rings),
        Some((vec![(6, 5, 1)], false))
    );
}

#[test]
fn a_hole_ring_across_two_sides_leaves_two_regions() {
    assert_eq!(
        read(
            SIDES,
            &[Shape::Circle((10.0, 5.0), 6.0)],
            &[WHOLE_SIDES.to_vec(), vec![(5, [1, 1, 1])]],
        ),
        Some((vec![(4, 4, 0), (4, 4, 0)], false))
    );
}

#[test]
fn a_hole_ring_that_takes_nothing_keeps_the_profile_native() {
    let hole = |fields| [WHOLE_SIDES.to_vec(), vec![(5, fields)]];
    assert_eq!(
        read(
            SIDES,
            &[Shape::Circle((10.0, -5.0), 2.0)],
            &hole([1, 1, 1])
        ),
        None
    );
}

#[test]
fn a_crossing_ring_with_another_piece_count_keeps_the_profile_native() {
    let shapes = [Shape::Circle((10.0, 1.0), 2.0)];
    assert_eq!(
        read(
            SIDES,
            &shapes,
            &[WHOLE_SIDES.to_vec(), vec![(5, [1, 1, 2])]]
        ),
        None
    );
    let mut sides = WHOLE_SIDES;
    sides[0].1 = [0, 1, 3];
    assert_eq!(
        read(SIDES, &shapes, &[sides.to_vec(), vec![(5, [1, 1, 1])]]),
        None
    );
}

/// A ring whose second side `side` has the traversal flag `flag` and makes a
/// spur with the line `back`, which follows the side or precedes it.
fn spurred(side: Shape, flag: u32, back: Shape, follows: bool) -> ([Shape; 4], [Shape; 1], Ring) {
    let mut outline = SIDES;
    outline[1] = side;
    let mut ring = WHOLE_SIDES.to_vec();
    ring[1].1[0] = flag;
    ring.insert(if follows { 2 } else { 1 }, (5, [0, 1, 1]));
    (outline, [back], ring)
}

#[test]
fn a_line_along_a_longer_line_from_its_tip_leaves_the_rest_of_the_longer_line() {
    let last = Shape::Line((20.0, 14.0), (20.0, 10.0));
    let first = Shape::Line((20.0, 0.0), (20.0, -4.0));
    for (number, (outline, back, ring)) in [
        spurred(Shape::Line((20.0, 0.0), (20.0, 14.0)), 0, last, true),
        spurred(Shape::Line((20.0, 14.0), (20.0, 0.0)), 1, last, true),
        spurred(Shape::Line((20.0, -4.0), (20.0, 10.0)), 0, first, false),
        spurred(Shape::Line((20.0, 10.0), (20.0, -4.0)), 1, first, false),
    ]
    .into_iter()
    .enumerate()
    {
        let rings = [ring];
        assert!(stays_open(outline, &back, &rings), "ring {number}");
        assert_eq!(
            read(outline, &back, &rings),
            Some((vec![(4, 4, 0)], true)),
            "ring {number}"
        );
    }
}

#[test]
fn a_line_that_does_not_go_back_from_the_tip_keeps_the_profile_native() {
    let side = Shape::Line((20.0, 0.0), (20.0, 14.0));
    for back in [
        Shape::Line((20.0, 15.0), (20.0, 10.0)),
        Shape::Line((20.0, 14.0), (20.0, 11.0)),
        Shape::Line((20.0, 14.0), (21.0, 10.0)),
    ] {
        let (outline, back, ring) = spurred(side, 0, back, true);
        assert_eq!(read(outline, &back, &[ring]), None);
    }
}

#[test]
fn a_spur_on_a_line_with_several_pieces_keeps_the_profile_native() {
    let (outline, back, mut ring) = spurred(
        Shape::Line((20.0, 0.0), (20.0, 14.0)),
        0,
        Shape::Line((20.0, 14.0), (20.0, 10.0)),
        true,
    );
    ring[1].1 = [0, 1, 2];
    assert_eq!(read(outline, &back, &[ring]), None);
}

/// The whole sides and a line on the first side, with the fields `fields`.
fn with_line_on_first_side(fields: [u32; 3]) -> [Ring; 1] {
    let mut ring = WHOLE_SIDES.to_vec();
    ring.push((5, fields));
    [ring]
}

#[test]
fn a_shortened_line_on_a_side_of_the_ring_leaves_the_area_of_the_other_curves() {
    for line in [
        Shape::Line((0.0, 0.0), (13.0, 0.0)),
        Shape::Line((15.0, 0.0), (4.0, 0.0)),
    ] {
        let rings = with_line_on_first_side([0, 1, 2]);
        assert!(stays_open(SIDES, &[line], &rings));
        assert_eq!(read(SIDES, &[line], &rings), Some((vec![(4, 4, 0)], false)));
        assert!(found(SIDES, &[line], &rings).is_some_and(|areas| areas.overlap));
    }
}

#[test]
fn a_line_on_a_side_with_its_stored_piece_count_keeps_the_profile_native() {
    let line = Shape::Line((0.0, 0.0), (13.0, 0.0));
    let rings = with_line_on_first_side([0, 1, 1]);
    assert_eq!(read(SIDES, &[line], &rings), None);
}

#[test]
fn a_line_with_another_piece_count_beside_the_ring_keeps_the_profile_native() {
    for line in [
        Shape::Line((0.0, 0.0), (25.0, 0.0)),
        Shape::Line((0.0, 1.0), (13.0, 1.0)),
    ] {
        let rings = with_line_on_first_side([0, 1, 2]);
        assert_eq!(read(SIDES, &[line], &rings), None);
    }
}
