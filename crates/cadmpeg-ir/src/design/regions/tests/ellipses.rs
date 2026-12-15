// SPDX-License-Identifier: Apache-2.0
use super::*;

#[test]
fn whole_and_rotated_ellipses_keep_whole_boundary_uses() {
    for angle in [0.0, 0.7] {
        let entities = [ellipse("outer", (1.0, 2.0), (9.0, 6.0), angle)];
        let result = region_of(&entities, &[stored("outer", [0.0, TAU], false)], NO_HOLES).unwrap();
        assert_eq!(shape(&result.outer), expected(&[("outer", None)]));
    }
}

#[test]
fn concentric_elliptical_hole_keeps_both_whole_uses() {
    let entities = [
        ellipse("outer", (1.0, 2.0), (9.0, 6.0), 0.7),
        ellipse("hole", (1.0, 2.0), (3.0, 2.0), 0.7),
    ];
    let result = region_of(
        &entities,
        &[stored("outer", [0.0, TAU], false)],
        &[vec![stored("hole", [0.0, TAU], true)]],
    )
    .unwrap();
    assert_eq!(shape(&result.outer), expected(&[("outer", None)]));
    assert_eq!(shape(&result.holes[0]), expected(&[("hole", None)]));
}

#[test]
fn elliptical_arc_and_chord_keep_the_stored_interval_in_both_directions_and_across_seam() {
    for range in [[0.0, 4.0], [5.0, 7.0]] {
        for reversed in [false, true] {
            let mut arc = ellipse("arc", (0.0, 0.0), (6.0, 2.0), 0.0);
            let EntityDefinition::Free(PlanarCurve::Ellipse {
                range: stored_range,
                ..
            }) = &mut arc.definition
            else {
                panic!("ellipse")
            };
            *stored_range = Some(range.map(|value| Angle::new(value).unwrap()));
            let ends = range.map(|t| (6.0 * t.cos(), 2.0 * t.sin()));
            let entities = [arc, line("chord", ends[1], ends[0])];
            let mut ring = vec![
                stored("arc", range, reversed),
                stored("chord", [0.0, 1.0], reversed),
            ];
            if reversed {
                ring.reverse();
            }
            let result = region_of(&entities, &ring, NO_HOLES).unwrap();
            assert_eq!(
                shape(&result.outer),
                expected(&[("arc", None), ("chord", None)])
            );
            assert!(result
                .outer
                .iter()
                .all(|usage| usage.reversed == Some(false)));
            let EntityDefinition::Free(PlanarCurve::Ellipse {
                range: Some(actual),
                ..
            }) = &entities[0].definition
            else {
                panic!("interval")
            };
            assert_eq!(actual.map(Angle::get), range);
        }
    }
}

#[test]
fn crossing_line_and_touching_ellipses_stay_refused() {
    let outer = ellipse("outer", (0.0, 0.0), (9.0, 6.0), 0.0);
    for other in [
        line("cross", (-10.0, 0.0), (10.0, 0.0)),
        ellipse("touch", (0.0, 0.0), (9.0, 2.0), 0.0),
        ellipse("touch", (12.0, 0.0), (3.0, 2.0), 0.0),
        arc("arc", (0.0, 0.0), 9.0, 0.0, PI),
    ] {
        assert_eq!(
            region_of(
                &[outer.clone(), other],
                &[stored("outer", [0.0, TAU], false)],
                NO_HOLES
            ),
            Err(UNREAD_CURVE)
        );
    }
}

#[test]
fn unrelated_ellipse_does_not_block_a_line_region() {
    let mut entities = square_and_cut();
    entities.push(ellipse("elsewhere", (100.0, 100.0), (9.0, 6.0), 0.7));
    assert!(region_of(
        &entities,
        &[
            stored("bottom", [0.0, 0.5], false),
            stored("cut", [0.25, 0.75], false),
            stored("top", [0.5, 1.0], false),
            stored("left", [0.0, 1.0], false),
        ],
        NO_HOLES
    )
    .is_ok());
}

#[test]
fn elliptical_chord_cannot_cross_another_ellipse_or_use_a_partial_interval() {
    let mut arc = ellipse("arc", (0.0, 0.0), (6.0, 2.0), 0.0);
    let EntityDefinition::Free(PlanarCurve::Ellipse { range, .. }) = &mut arc.definition else {
        panic!("ellipse")
    };
    *range = Some([Angle::new(0.0).unwrap(), Angle::new(PI).unwrap()]);
    let chord = line("chord", (-6.0, 0.0), (6.0, 0.0));
    let ring = [
        stored("arc", [0.0, PI], false),
        stored("chord", [0.0, 1.0], false),
    ];
    assert_eq!(
        region_of(
            &[
                arc.clone(),
                chord.clone(),
                ellipse("crossed", (0.0, 0.0), (1.0, 0.5), 0.0)
            ],
            &ring,
            NO_HOLES
        ),
        Err(UNREAD_CURVE)
    );
    assert_eq!(
        region_of(
            &[arc, chord],
            &[
                stored("arc", [0.0, PI / 2.0], false),
                stored("chord", [0.0, 1.0], false)
            ],
            NO_HOLES
        ),
        Err(UNREAD_CURVE)
    );
}
