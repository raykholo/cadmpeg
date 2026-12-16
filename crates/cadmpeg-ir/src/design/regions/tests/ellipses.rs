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
fn touching_ellipses_and_circular_arc_stay_refused() {
    let outer = ellipse("outer", (0.0, 0.0), (9.0, 6.0), 0.0);
    for other in [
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
                ellipse("crossed", (6.0, 0.0), (1.0, 0.5), 0.0)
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
        Err("a trimmed boundary use does not start and end at cut points")
    );
}

fn assert_ellipse_ends(uses: &[BoundaryUse], ranges: &[[f64; 2]], angle: f64) {
    let uses: Vec<_> = uses
        .iter()
        .filter(|u| u.entity == entity_id("oval"))
        .collect();
    assert_eq!(uses.len(), ranges.len());
    for (usage, range) in uses.into_iter().zip(ranges) {
        let ends = usage.fragment.as_ref().unwrap().ends.unwrap();
        for (end, t) in ends.into_iter().zip(range) {
            let x = 10.0 * t.cos();
            let y = 5.0 * t.sin();
            assert!(
                distance(
                    end.get(),
                    Point2::new(
                        angle.cos() * x - angle.sin() * y,
                        angle.sin() * x + angle.cos() * y
                    )
                ) < 1e-8
            );
        }
    }
}

#[test]
fn line_across_full_and_rotated_ellipse() {
    for angle in [0.0_f64, 0.7] {
        let p = |x: f64| (x * angle.cos(), x * angle.sin());
        let entities = [
            ellipse("oval", (0.0, 0.0), (10.0, 5.0), angle),
            line("cut", p(-12.0), p(12.0)),
        ];
        let result = region_of(
            &entities,
            &[
                stored("oval", [0.0, PI], false),
                stored("cut", [1.0 / 12.0, 11.0 / 12.0], false),
            ],
            NO_HOLES,
        )
        .unwrap();
        assert_ellipse_ends(&result.outer, &[[0.0, PI]], angle);
    }
}

#[test]
fn parallel_lines_keep_two_ellipse_uses_including_seam() {
    let t = 0.6_f64.asin();
    let entities = [
        ellipse("oval", (0.0, 0.0), (10.0, 5.0), 0.0),
        line("top", (-8.0, 3.0), (8.0, 3.0)),
        line("bottom", (-8.0, -3.0), (8.0, -3.0)),
    ];
    let result = region_of(
        &entities,
        &[
            stored("oval", [PI - t, PI + t], false),
            stored("bottom", [0.0, 1.0], false),
            stored("oval", [TAU - t, TAU + t], false),
            stored("top", [0.0, 1.0], true),
        ],
        NO_HOLES,
    )
    .unwrap();
    assert_ellipse_ends(&result.outer, &[[PI - t, PI + t], [TAU - t, TAU + t]], 0.0);
    let fragments: Vec<_> = result
        .outer
        .iter()
        .filter_map(|u| u.fragment.as_ref())
        .collect();
    assert_eq!(fragments.len(), 2);
    assert_ne!(fragments[0].index, fragments[1].index);
    assert!(fragments.iter().all(|f| f.count == 4));
}

#[test]
fn tangent_and_line_endpoint_do_not_make_false_pieces() {
    for cut in [
        line("cut", (-12.0, 5.0), (12.0, 5.0)),
        line("cut", (10.0, 0.0), (12.0, 0.0)),
    ] {
        let entities = [ellipse("oval", (0.0, 0.0), (10.0, 5.0), 0.0), cut];
        let result = region_of(&entities, &[stored("oval", [0.0, TAU], false)], NO_HOLES).unwrap();
        assert!(result.outer[0].fragment.is_none());
        assert!(region_of(&entities, &[stored("oval", [0.0, PI], false)], NO_HOLES).is_err());
    }
}

#[test]
fn line_cuts_stored_elliptical_arc() {
    let mut oval = ellipse("oval", (0.0, 0.0), (10.0, 5.0), 0.0);
    let EntityDefinition::Free(PlanarCurve::Ellipse { range, .. }) = &mut oval.definition else {
        panic!("ellipse")
    };
    *range = Some([Angle::new(0.0).unwrap(), Angle::new(PI).unwrap()]);
    let t = 0.6_f64.asin();
    let entities = [oval, line("cut", (-12.0, 3.0), (12.0, 3.0))];
    let result = region_of(
        &entities,
        &[
            stored("oval", [t, PI - t], false),
            stored("cut", [1.0 / 6.0, 5.0 / 6.0], false),
        ],
        NO_HOLES,
    )
    .unwrap();
    assert_ellipse_ends(&result.outer, &[[t, PI - t]], 0.0);
}

#[test]
fn ellipse_against_circle_stays_refused() {
    let entities = [
        ellipse("oval", (0.0, 0.0), (10.0, 5.0), 0.0),
        circle("circle", (8.0, 0.0), 4.0),
    ];
    assert_eq!(
        region_of(&entities, &[stored("oval", [0.0, TAU], false)], NO_HOLES),
        Err(UNREAD_CURVE)
    );
}

#[test]
fn ellipse_cuts_within_end_tolerance_refuse_a_narrow_strip() {
    let y = 3.0 + EPS_CUT_MM / 10.0;
    let t = 0.6_f64.asin();
    let u = (y / 5.0).asin();
    let entities = [
        ellipse("oval", (0.0, 0.0), (10.0, 5.0), 0.0),
        line("lower", (-12.0, 3.0), (12.0, 3.0)),
        line("upper", (-12.0, y), (12.0, y)),
    ];
    let left = (12.0 - 10.0 * u.cos()) / 24.0;
    let right = 1.0 - left;
    assert!(region_of(
        &entities,
        &[
            stored("oval", [t, u], false),
            stored("upper", [left, right], true),
            stored("oval", [PI - u, PI - t], false),
            stored("lower", [1.0 / 6.0, 5.0 / 6.0], false),
        ],
        NO_HOLES
    )
    .is_err());
}

#[test]
fn line_ends_on_ellipse_keep_the_crossing_pieces() {
    let entities = [
        ellipse("oval", (0.0, 0.0), (10.0, 5.0), 0.0),
        line("cut", (-10.0, 0.0), (10.0, 0.0)),
    ];
    let result = region_of(
        &entities,
        &[
            stored("oval", [0.0, PI], false),
            stored("cut", [0.0, 1.0], false),
        ],
        NO_HOLES,
    )
    .unwrap();
    assert_ellipse_ends(&result.outer, &[[0.0, PI]], 0.0);
    assert!(result
        .outer
        .iter()
        .find(|u| u.entity == entity_id("cut"))
        .unwrap()
        .fragment
        .is_none());
}

#[test]
fn line_cuts_stored_arc_across_the_seam() {
    let mut oval = ellipse("oval", (0.0, 0.0), (10.0, 5.0), 0.0);
    let EntityDefinition::Free(PlanarCurve::Ellipse { range, .. }) = &mut oval.definition else {
        panic!("ellipse")
    };
    *range = Some([Angle::new(5.0).unwrap(), Angle::new(7.0).unwrap()]);
    let t = 0.9_f64.acos();
    let entities = [oval, line("cut", (9.0, -5.0), (9.0, 5.0))];
    let lower = (1.0 - t.sin()) / 2.0;
    let upper = (1.0 + t.sin()) / 2.0;
    let result = region_of(
        &entities,
        &[
            stored("oval", [TAU - t, TAU + t], false),
            stored("cut", [lower, upper], true),
        ],
        NO_HOLES,
    )
    .unwrap();
    assert_ellipse_ends(&result.outer, &[[TAU - t, TAU + t]], 0.0);
}

#[test]
fn an_ellipse_with_a_descending_interval_blocks_only_the_curves_it_meets() {
    let square = |u: f64| {
        [
            line("bottom", (u, 0.0), (u + 4.0, 0.0)),
            line("right", (u + 4.0, 0.0), (u + 4.0, 4.0)),
            line("top", (u + 4.0, 4.0), (u, 4.0)),
            line("left", (u, 4.0), (u, 0.0)),
        ]
    };
    let ring = ["bottom", "right", "top", "left"].map(|side| stored(side, [0.0, 1.0], false));
    for (u, resolves) in [(100.0, true), (0.0, false)] {
        let mut arc = ellipse("arc", (0.0, 0.0), (9.0, 6.0), 0.0);
        let EntityDefinition::Free(PlanarCurve::Ellipse { range, .. }) = &mut arc.definition else {
            panic!("ellipse")
        };
        *range = Some([Angle::new(5.0).unwrap(), Angle::new(1.0).unwrap()]);
        let mut entities = square(u).to_vec();
        entities.push(arc);
        let result = region_of(&entities, &ring, NO_HOLES);
        assert_eq!(result.is_ok(), resolves);
        if !resolves {
            assert_eq!(result, Err(UNREAD_CURVE));
        }
    }
}

#[test]
fn an_unrelated_ellipse_keeps_the_reason_of_a_refused_line_ring() {
    let refused = |with_ellipse: bool| {
        let mut entities = square_and_cut();
        if with_ellipse {
            entities.push(ellipse("elsewhere", (100.0, 100.0), (9.0, 6.0), 0.7));
        }
        region_of(&entities, &[stored("bottom", [0.0, 0.3], false)], NO_HOLES).unwrap_err()
    };
    assert_ne!(refused(false), UNREAD_CURVE);
    assert_eq!(refused(true), refused(false));
}
