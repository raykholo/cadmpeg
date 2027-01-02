// SPDX-License-Identifier: Apache-2.0
#![allow(clippy::indexing_slicing)]
use super::*;
use cadmpeg_core::json;
use std::f64::consts::{FRAC_PI_2, PI, TAU};

fn edge(name: &str, geometry: &Value) -> Edge {
    let id = SketchEntityId::mint(name)
        .or_else(|_| SketchEntityId::mint(format!("synthetic:model:sketch-entity#{name}")));
    Edge::from_geometry(id.unwrap(), &geometry_from_json(geometry), None).unwrap()
}

fn half_ring(ellipse: bool, from: f64, to: f64, reverse: bool) -> Ring {
    let geometry = if ellipse {
        json!({"kind":"ellipse","center":{"u":0.0,"v":0.0},"major_radius":2.0,
            "minor_radius":1.0,"major_angle":0.0,"bounds":[from,to]})
    } else {
        json!({"kind":"arc","center":{"u":0.0,"v":0.0},"radius":1.0,"start_angle":from,"end_angle":to})
    };
    let arc = edge("arc", &geometry);
    let diameter = edge(
        "diameter",
        &json!({"kind":"line", "start":{"u":arc.b[0],"v":arc.b[1]},
        "end":{"u":arc.a[0],"v":arc.a[1]}}),
    );
    let mut edges = vec![(arc, reverse), (diameter, reverse)];
    if reverse {
        edges.reverse();
    }
    Ring { edges }
}

#[test]
fn curved_endpoint_height_crossings_agree_with_lines_and_reversed_uses() {
    for ellipse in [false, true] {
        for reverse in [false, true] {
            let upper = half_ring(ellipse, 0.0, PI, reverse);
            assert!(!upper.contains([-3.0, 0.0]));
            assert!(!upper.contains([3.0, 0.0]));
            assert!(upper.contains([0.0, 0.5]));
            assert!(!upper.contains([0.0, -0.5]));
            let lower = half_ring(ellipse, PI, TAU, reverse);
            assert!(!lower.contains([-3.0, 0.0]));
            assert!(lower.contains([0.0, -0.5]));
            let left = half_ring(ellipse, FRAC_PI_2, 3.0 * FRAC_PI_2, reverse);
            for y in [-1.0, 1.0] {
                assert!(!left.contains([-3.0, y]));
            }
            assert!(left.contains([-0.5, 0.0]));
        }
    }
}

#[test]
fn full_carrier_seams_and_interior_tangencies_do_not_double_count() {
    for ellipse in [false, true] {
        let g = if ellipse {
            json!({"kind":"ellipse","center":{"u":0.0,"v":0.0},"major_radius":2.0,"minor_radius":1.0,"major_angle":0.0})
        } else {
            json!({"kind":"circle","center":{"u":0.0,"v":0.0},"radius":1.0})
        };
        let ring = Ring {
            edges: vec![(edge("closed", &g), false)],
        };
        assert!(ring.contains([0.0, 0.0]));
        assert!(!ring.contains([-3.0, 0.0]));
        for y in [-1.0, 1.0] {
            assert!(!ring.contains([-3.0, y]));
        }
    }
}

#[test]
fn rotated_ellipse_endpoints_near_extrema_keep_crossing_parity() {
    let angle = 0.3_f64;
    let phase = angle.cos().atan2(2.0 * angle.sin());
    for reverse in [false, true] {
        let arc = edge(
            "rotated",
            &json!({"kind":"ellipse","center":{"u":0.0,"v":0.0},
            "major_radius":2.0,"minor_radius":1.0,"major_angle":angle,
            "bounds":[phase - 0.0001, phase + 3.0]}),
        );
        let heights = [arc.a[1], arc.b[1]];
        let chord = edge(
            "chord",
            &json!({"kind":"line","start":{"u":arc.b[0],"v":arc.b[1]},
            "end":{"u":arc.a[0],"v":arc.a[1]}}),
        );
        let ring = Ring {
            edges: vec![(arc, reverse), (chord, reverse)],
        };
        for y in heights {
            assert!(!ring.contains([-6.0, y]));
        }
    }
}

#[test]
fn a_point_level_with_a_tangent_arc_end_stays_inside() {
    // A column of half width 2 with a rounded arm on its right between the heights -r and r.
    let radius = 3.4875_f64;
    let nudged =
        |value: f64, steps: i64| f64::from_bits(value.to_bits().wrapping_add_signed(steps));
    let line = |name: &str, [a, b]: [f64; 2], [c, d]: [f64; 2]| {
        edge(
            name,
            &json!({"kind":"line","start":{"u":a,"v":b},"end":{"u":c,"v":d}}),
        )
    };
    for turn in -4..=4 {
        for lift in -4..=4 {
            let arc = edge(
                "arc",
                &json!({"kind":"arc","center":{"u":7.75,"v":0.0},"radius":radius,
                    "start_angle":nudged(-FRAC_PI_2, turn),"end_angle":nudged(FRAC_PI_2, turn)}),
            );
            let ring = Ring {
                edges: vec![
                    (line("low", [2.0, -9.0], [2.0, -radius]), false),
                    (line("under", [2.0, -radius], arc.a), false),
                    (line("over", arc.b, [2.0, radius]), false),
                    (line("high", [2.0, radius], [2.0, 9.0]), false),
                    (line("top", [2.0, 9.0], [-2.0, 9.0]), false),
                    (line("left", [-2.0, 9.0], [-2.0, -9.0]), false),
                    (line("bottom", [-2.0, -9.0], [2.0, -9.0]), false),
                    (arc, false),
                ],
            };
            for level in [-radius, radius] {
                let v = nudged(level, lift);
                assert!(ring.contains([0.0, v]), "turn {turn}, height {v:e}");
                assert!(!ring.contains([-3.0, v]), "turn {turn}, height {v:e}");
                assert!(!ring.contains([12.0, v]), "turn {turn}, height {v:e}");
            }
        }
    }
}

#[test]
fn isolation_projections_keep_roundoff_near_translated_contacts_unproven() {
    let origin = 1_000_000_000.0;
    let arc = edge(
        "translated",
        &json!({"kind":"arc","center":{"u":origin,"v":origin},"radius":2.0,"start_angle":PI/4.0,"end_angle":3.0*PI/4.0}),
    );
    for (gap, proven) in [(0.0, false), (0.000_001, false), (0.001, true)] {
        let line = edge(
            "line",
            &json!({"kind":"line","start":{"u":origin-1.0,"v":origin+2.0+gap},"end":{"u":origin+1.0,"v":origin+2.0+gap}}),
        );
        assert_eq!(separated(&arc, &line).unwrap(), proven);
    }
}

fn point2(value: &Value) -> cadmpeg_ir::math::Point2 {
    cadmpeg_ir::math::Point2 {
        u: value["u"].as_f64().unwrap(),
        v: value["v"].as_f64().unwrap(),
    }
}

fn geometry_from_json(g: &Value) -> super::super::sketch::SolvedGeometry {
    match g["kind"].as_str() {
        Some("line") => super::super::sketch::SolvedGeometry::Line {
            start: point2(&g["start"]),
            end: point2(&g["end"]),
        },
        Some("circle") => super::super::sketch::SolvedGeometry::Circle {
            center: point2(&g["center"]),
            radius: g["radius"].as_f64().unwrap(),
        },
        Some("arc") => super::super::sketch::SolvedGeometry::Arc {
            center: point2(&g["center"]),
            radius: g["radius"].as_f64().unwrap(),
            start_angle: g["start_angle"].as_f64().unwrap(),
            end_angle: g["end_angle"].as_f64().unwrap(),
        },
        Some("ellipse") => super::super::sketch::SolvedGeometry::Ellipse {
            center: point2(&g["center"]),
            major_angle: g["major_angle"].as_f64().unwrap(),
            major_radius: g["major_radius"].as_f64().unwrap(),
            minor_radius: g["minor_radius"].as_f64().unwrap(),
            bounds: g.get("bounds").and_then(|bounds| {
                let values = bounds.as_array()?;
                Some([values[0].as_f64()?, values[1].as_f64()?])
            }),
        },
        _ => panic!("{g}"),
    }
}

fn frame_sketches() -> Vec<super::super::sketch::SolvedSketch> {
    stored_frame_sketches(false)
}

fn stored_frame_sketches(clockwise: bool) -> Vec<super::super::sketch::SolvedSketch> {
    use super::super::sketch::{SketchFrame, SolvedEntity, SolvedSketch};
    use cadmpeg_ir::design::ids::{SketchEntityId, SketchId};
    let corners = if clockwise {
        [[-4.0, -1.0], [-4.0, 1.0], [-2.0, 1.0], [-2.0, -1.0]]
    } else {
        [[-4.0, -1.0], [-2.0, -1.0], [-2.0, 1.0], [-4.0, 1.0]]
    };
    let mut geometries: Vec<Value> = (0..4)
        .map(|i| {
            let [su, sv] = corners[i];
            let [eu, ev] = corners[(i + 1) % 4];
            json!({"kind":"line","start":{"u":su,"v":sv},"end":{"u":eu,"v":ev}})
        })
        .collect();
    geometries.push(json!({"kind":"circle","center":{"u":-3.25,"v":0.0},"radius":0.25}));
    let half = half_ring(false, 0.0, PI, false);
    geometries.extend(half.edges.into_iter().map(|(e, _)| e.geometry_json()));
    let entities: Vec<_> = geometries
        .into_iter()
        .enumerate()
        .map(|(i, g)| SolvedEntity {
            id: SketchEntityId::mint(format!("synthetic:model:sketch-entity#{i}")).unwrap(),
            construction: false,
            endpoint_refs: Vec::new(),
            conic: None,
            geometry: geometry_from_json(&g),
        })
        .collect();
    vec![SolvedSketch {
        id: SketchId::mint("synthetic:model:sketch#frame").unwrap(),
        owner: "synthetic:model:feature#frame".into(),
        name: None,
        frame: SketchFrame {
            origin: [0.0; 3],
            normal: [0.0, 0.0, 1.0],
            u_axis: [1.0, 0.0, 0.0],
        },
        entities,
        carriers: Vec::new(),
        relations: Vec::new(),
        unread: false,
        face: Ok(Vec::new()),
    }]
}

/// Ten horizontal lines across ten vertical lines, and a line that starts 0.0005 mm from the
/// end of the first one.
fn grid() -> super::super::sketch::SolvedSketch {
    let line = |a: [f64; 2], b: [f64; 2]| json!({"kind":"line","start":{"u":a[0],"v":a[1]},"end":{"u":b[0],"v":b[1]}});
    let mut lines = vec![line([-1.0, -0.0005], [-5.0, -3.0])];
    for at in (0..10).map(f64::from) {
        lines.push(line([-1.0, at], [10.0, at]));
        lines.push(line([at, -1.0], [at, 10.0]));
    }
    let mut sketch = frame_sketches().remove(0);
    sketch.entities = lines
        .iter()
        .enumerate()
        .map(|(i, geometry)| super::super::sketch::SolvedEntity {
            id: SketchEntityId::mint(format!("synthetic:model:sketch-entity#{i}")).unwrap(),
            construction: false,
            endpoint_refs: Vec::new(),
            conic: None,
            geometry: geometry_from_json(geometry),
        })
        .collect();
    sketch
}

// The grid has 21 curves and 142 vertices. The curve pairs and the vertex pairs cost 20 605
// steps, and the searches for the vertex of each point cost 10 011 more.
#[test]
fn each_vertex_search_of_an_arrangement_costs_budget() {
    let sketch = grid();
    let listed = edge(
        "synthetic:model:sketch-entity#1",
        &json!({"kind":"line","start":{"u":-1.0,"v":0.0},"end":{"u":10.0,"v":0.0}}),
    );
    let reason = |work: usize| {
        let mut recovery = Recovery::default();
        recovery.budget.work = cadmpeg_core::decode::WorkBudget::new(work);
        closing::region(&sketch, &listed, &mut recovery)
            .err()
            .unwrap()
    };
    assert!(reason(40_000).contains("too close to separate"));
    assert_eq!(reason(25_000), BUDGET_LOSS);
}

#[test]
fn a_line_that_ends_on_the_outer_loop_from_outside_does_not_divide_the_face() {
    for (from, divides) in [([-3.0, 3.0], false), ([-3.0, 0.5], true)] {
        let mut sketches = frame_sketches();
        let mut added = sketches[0].entities[0].clone();
        added.id =
            cadmpeg_ir::design::ids::SketchEntityId::mint("synthetic:model:sketch-entity#added")
                .unwrap();
        added.geometry = geometry_from_json(&line(from, [-3.0, 1.0]));
        sketches[0].entities.push(added);
        let witness = edge(
            "synthetic:model:sketch-entity#4",
            &json!({"kind":"circle","center":{"u":-3.25,"v":0.0},"radius":0.25}),
        );
        let region = exterior_region(
            "synthetic:model:sketch#frame",
            &[witness],
            &sketches,
            &mut Recovery::default(),
        );
        assert_eq!(region.is_err(), divides);
    }
}

#[test]
fn a_loop_that_only_touches_the_outer_loop_from_outside_does_not_change_the_face() {
    let circle = |u: f64, v: f64, radius: f64| {
        vec![json!({"kind":"circle","center":{"u":u,"v":v},"radius":radius})]
    };
    let polygon = |corners: &[[f64; 2]]| {
        (0..corners.len())
            .map(|i| line(corners[i], corners[(i + 1) % corners.len()]))
            .collect::<Vec<_>>()
    };
    for (name, added, refused) in [
        ("touches at its seam", circle(-5.0, 0.0, 1.0), false),
        ("touches away from its seam", circle(-3.0, 1.5, 0.5), false),
        ("crosses", circle(-2.0, 0.0, 0.5), true),
        ("touches from inside", circle(-3.75, -0.5, 0.25), true),
        (
            "touches with a corner",
            polygon(&[[-3.0, 1.0], [-2.5, 2.0], [-3.5, 2.0]]),
            false,
        ),
        (
            "runs along a side",
            polygon(&[[-3.5, 1.0], [-2.5, 1.0], [-2.5, 2.0], [-3.5, 2.0]]),
            false,
        ),
        (
            "crosses with a corner",
            polygon(&[[-3.0, 0.5], [-2.5, 2.0], [-3.5, 2.0]]),
            true,
        ),
    ] {
        let mut sketches = frame_sketches();
        for (index, geometry) in added.iter().enumerate() {
            let mut entity = sketches[0].entities[0].clone();
            entity.id =
                SketchEntityId::mint(format!("synthetic:model:sketch-entity#added-{index}"))
                    .unwrap();
            entity.geometry = geometry_from_json(geometry);
            sketches[0].entities.push(entity);
        }
        let witness = edge(
            "synthetic:model:sketch-entity#4",
            &json!({"kind":"circle","center":{"u":-3.25,"v":0.0},"radius":0.25}),
        );
        let region = exterior_region(
            "synthetic:model:sketch#frame",
            &[witness],
            &sketches,
            &mut Recovery::default(),
        );
        assert_eq!(region.is_err(), refused, "{name}");
        if let Ok(region) = region {
            assert_eq!((region.outer.len(), region.holes.len()), (4, 1), "{name}");
        }
    }
}

#[test]
fn long_escaped_ids_exhaust_bytes_before_boundary_expansion() {
    let mut sketches = frame_sketches();
    sketches[0].entities[0].id = cadmpeg_ir::design::ids::SketchEntityId::mint(format!(
        "synthetic:model:sketch-entity#{}",
        "quoted\"".repeat(512)
    ))
    .unwrap();
    let witness = edge(
        "synthetic:model:sketch-entity#4",
        &json!({"kind":"circle","center":{"u":-3.25,"v":0.0},"radius":0.25}),
    );
    let mut recovery = Recovery::default();
    recovery.budget.bytes = cadmpeg_core::decode::WorkBudget::new(1024);
    assert_eq!(
        exterior_region(
            "synthetic:model:sketch#frame",
            &[witness],
            &sketches,
            &mut recovery
        )
        .unwrap_err(),
        BUDGET_LOSS
    );
    assert_eq!(recovery.budget.bytes.remaining(), 0);
    assert!(recovery.budget.output.remaining() > 0);
    assert_eq!(recovery.check().unwrap_err(), BUDGET_LOSS);
    let work = recovery.budget.work.remaining();
    assert_eq!(recovery.budget.work(1).unwrap_err(), BUDGET_LOSS);
    assert_eq!(recovery.budget.work.remaining(), work);
}

#[test]
fn cached_topology_still_charges_cumulative_output_and_work() {
    for output_limited in [false, true] {
        let sketches = frame_sketches();
        let witness = edge(
            "synthetic:model:sketch-entity#4",
            &json!({"kind":"circle","center":{"u":-3.25,"v":0.0},"radius":0.25}),
        );
        let mut recovery = Recovery::default();
        if output_limited {
            recovery.budget.output = cadmpeg_core::decode::WorkBudget::new(10);
        } else {
            recovery.budget.work = cadmpeg_core::decode::WorkBudget::new(200);
        }
        exterior_region(
            "synthetic:model:sketch#frame",
            std::slice::from_ref(&witness),
            &sketches,
            &mut recovery,
        )
        .unwrap();
        let after_first = recovery.budget.work.remaining();
        exterior_region(
            "synthetic:model:sketch#frame",
            std::slice::from_ref(&witness),
            &sketches,
            &mut recovery,
        )
        .unwrap();
        assert_eq!(recovery.loops.len(), 1);
        if !output_limited {
            eprintln!(
                "Cached recovery: first {} work units, next {} work units",
                200 - after_first,
                after_first - recovery.budget.work.remaining()
            );
        }
        if !output_limited {
            assert!(after_first - recovery.budget.work.remaining() < 200 - after_first);
        }
        let mut refused = false;
        for _ in 0..20 {
            if let Err(reason) = exterior_region(
                "synthetic:model:sketch#frame",
                std::slice::from_ref(&witness),
                &sketches,
                &mut recovery,
            ) {
                assert_eq!(reason, BUDGET_LOSS);
                refused = true;
                break;
            }
        }
        assert!(refused);
    }
}

fn signed_area(sketches: &[super::super::sketch::SolvedSketch], uses: &[RingUse]) -> f64 {
    let find = |id: &SketchEntityId| {
        sketches
            .iter()
            .flat_map(|sketch| sketch.entities.iter())
            .find(|entity| entity.id == *id)
            .map(|entity| entity.geometry.json())
            .unwrap()
    };
    if let [one] = uses {
        let radius = find(&one.entity)["radius"].as_f64().unwrap();
        let sign = if one.reversed { -1.0 } else { 1.0 };
        return sign * 2.0 * PI * radius * radius;
    }
    uses.iter()
        .map(|u| {
            let g = find(&u.entity);
            let point = |key: &str| [g[key]["u"].as_f64().unwrap(), g[key]["v"].as_f64().unwrap()];
            let (a, b) = if u.reversed {
                (point("end"), point("start"))
            } else {
                (point("start"), point("end"))
            };
            a[0] * b[1] - a[1] * b[0]
        })
        .sum()
}

#[test]
fn exterior_region_orients_the_outer_ring_counterclockwise_and_the_hole_clockwise() {
    for clockwise in [false, true] {
        let sketches = stored_frame_sketches(clockwise);
        let witness = edge(
            "synthetic:model:sketch-entity#4",
            &json!({"kind":"circle","center":{"u":-3.25,"v":0.0},"radius":0.25}),
        );
        let region = exterior_region(
            "synthetic:model:sketch#frame",
            &[witness],
            &sketches,
            &mut Recovery::default(),
        )
        .unwrap();
        let outer = signed_area(&sketches, &region.outer);
        assert!((outer - 8.0).abs() < 1e-9, "outer {outer}");
        let hole = signed_area(&sketches, &region.holes[0]);
        assert!(hole < 0.0, "hole {hole}");
        assert!(region.holes[0][0].reversed);
    }
}

fn line(a: [f64; 2], b: [f64; 2]) -> Value {
    json!({"kind":"line","start":{"u":a[0],"v":a[1]},"end":{"u":b[0],"v":b[1]}})
}

fn circle(name: &str, center: [f64; 2], radius: f64) -> Edge {
    edge(
        name,
        &json!({"kind":"circle","center":{"u":center[0],"v":center[1]},"radius":radius}),
    )
}

fn ellipse(name: &str, major: f64, minor: f64, angle: f64) -> Edge {
    edge(
        name,
        &json!({"kind":"ellipse","center":{"u":0.0,"v":0.0},"major_radius":major,
        "minor_radius":minor,"major_angle":angle}),
    )
}

#[test]
fn line_contact_a_roundoff_past_an_endpoint_is_not_separate() {
    let first = edge("first", &line([-3.7, -2.45], [2.61, 1.5]));
    let second = edge("second", &line([-4.1, 3.93], [2.61, 1.5]));
    assert!(!separated(&first, &second).unwrap());
    assert!(!separated(&second, &first).unwrap());
    assert_eq!(intersections(&first, &second).unwrap().len(), 1);
}

#[test]
fn coincident_conic_carriers_refuse_instead_of_choosing_roots() {
    let first = ellipse("first", 2.0, 1.0, 0.0);
    for second in [
        ellipse("same", 2.0, 1.0, 0.0),
        ellipse("turned", 2.0, 1.0, PI),
        ellipse("swapped", 1.0, 2.0, FRAC_PI_2),
    ] {
        let reason = carrier_intersections(&first, &second).unwrap_err();
        assert!(reason.contains("coincide"), "{}: {reason}", second.id);
        assert!(
            !separated(&first, &second).unwrap_or(false),
            "{}",
            second.id
        );
    }
    let shifted = edge(
        "shifted",
        &json!({"kind":"ellipse","center":{"u":f64::EPSILON,"v":0.0},"major_radius":2.0,
        "minor_radius":1.0,"major_angle":0.0}),
    );
    assert!(carrier_intersections(&first, &shifted).is_err());
}

#[test]
fn contacts_on_the_chart_seam_are_found_once_whatever_the_roundoff() {
    for step in -6..=6 {
        let x = -1.0 + f64::from(step) * f64::EPSILON;
        let first = circle("first", [0.0, 0.0], 1.0);
        let second = circle("second", [x, 1.0], 1.0);
        let mut points = carrier_intersections(&first, &second).unwrap();
        points.sort_by(|a, b| a[0].total_cmp(&b[0]));
        assert_eq!(points.len(), 2, "step {step}: {points:?}");
        assert!(distance(points[0], [-1.0, 0.0]) < 1e-9, "{points:?}");
        assert!(distance(points[1], [0.0, 1.0]) < 1e-9, "{points:?}");
    }
}

#[test]
fn tangent_circles_are_judged_against_their_own_scale() {
    let tiny = 1e-6;
    let first = circle("first", [0.0, 0.0], tiny);
    let mut second = circle("second", [2.0 * tiny + 1e-15, 0.0], tiny);
    assert!(tangent_contact(&first, &second).is_err());
    second = circle("second", [2.0 * tiny, 0.0], tiny);
    let point = tangent_contact(&first, &second).unwrap().unwrap();
    assert!(distance(point, [tiny, 0.0]) <= 1e-12 * tiny);
    let wider = circle("wider", [2.0 + 1e-15, 0.0], 1.0 + f64::EPSILON);
    let unit = circle("unit", [0.0, 0.0], 1.0);
    let point = tangent_contact(&unit, &wider).unwrap().unwrap();
    assert!(distance(point, [1.0, 0.0]) < 1e-9);
}

#[test]
fn a_shifted_biquadratic_keeps_its_four_roots() {
    let shift = 0.3;
    let stored = [4.0, 0.0, -5.0, 0.0, 1.0];
    let mut coefficients = vec![0.0; 5];
    let mut power = vec![1.0];
    for c in stored {
        for (slot, p) in coefficients.iter_mut().zip(&power) {
            *slot += c * p;
        }
        let mut next = vec![0.0; power.len() + 1];
        for (i, p) in power.iter().enumerate() {
            next[i] += shift * p;
            next[i + 1] += p;
        }
        power = next;
    }
    let mut roots = super::super::intersection::roots(&coefficients).unwrap();
    roots.sort_by(f64::total_cmp);
    for (root, expected) in roots.iter().zip([-2.0, -1.0, 1.0, 2.0]) {
        assert!((root - (expected - shift)).abs() < 1e-9, "{roots:?}");
    }
    assert_eq!(roots.len(), 4);
}

/// A line that misses or enters a unit circle by the rounding of its coordinates touches it once.
/// A gap above the roundoff keeps its own reading.
#[test]
fn a_line_that_touches_a_circle_within_roundoff_has_one_contact() {
    let round = circle("round", [0.0; 2], 1.0);
    for (height, contacts) in [
        (1.0 + 4.0 * f64::EPSILON, 1),
        (1.0 - 4.0 * f64::EPSILON, 1),
        (1.0 + 1e-9, 0),
        (1.0 - 1e-9, 2),
    ] {
        let line = edge(
            "line",
            &json!({"kind":"line","start":{"u":-1.5,"v":height},"end":{"u":2.0,"v":height}}),
        );
        let points = intersections(&line, &round).unwrap();
        assert_eq!(points.len(), contacts, "{height}: {points:?}");
        if let [point] = points.as_slice() {
            assert!(
                distance(*point, [0.0, 1.0]) < EPS_CONIC_RESIDUAL,
                "{point:?}"
            );
        }
    }
}

const EPS_CONIC_RESIDUAL: f64 = 1e-12;

#[test]
fn rotated_ellipse_carriers_have_all_four_closed_form_intersections() {
    for scale in [1.0, 10.0, 1000.0] {
        let ellipse = |angle: f64| {
            edge(
                "ellipse",
                &json!({"kind":"ellipse","center":{"u":0.0,"v":0.0},
                "major_radius":3.0 * scale,"minor_radius":scale,"major_angle":angle}),
            )
        };
        let a = ellipse(0.0);
        let b = ellipse(0.4);
        let points = intersections(&a, &b).unwrap();
        assert_eq!(points.len(), 4, "{points:?}");
        for point in points {
            for conic in [a.conic().unwrap(), b.conic().unwrap()] {
                let normalized = conic.normalize(point);
                assert!((dot(normalized, normalized) - 1.0).abs() < EPS_CONIC_RESIDUAL);
            }
        }
    }
}

#[test]
fn a_stored_tangent_claim_cannot_hide_a_normal_gap_behind_line_length() {
    let circle = edge(
        "circle",
        &json!({"kind":"circle","center":{"u":0.0,"v":0.0},"radius":1.0}),
    );
    let mut line = edge(
        "line",
        &json!({"kind":"line","start":{"u":-1e12,"v":10.0},"end":{"u":1e12,"v":10.0}}),
    );
    line.tangent_peers.insert(circle.id.clone());
    assert!(intersections(&line, &circle)
        .unwrap_err()
        .contains("contradicts"));
}

const NATIVE: &str = "Nsketch";

fn trim_sketch(curves: &[(&str, Value)]) -> super::super::sketch::SolvedSketch {
    use super::super::sketch::{SketchFrame, SolvedEntity, SolvedSketch};
    SolvedSketch {
        id: SketchId::mint("synthetic:model:sketch#trim").unwrap(),
        owner: "synthetic:model:feature#trim".into(),
        name: None,
        frame: SketchFrame {
            origin: [0.0; 3],
            normal: [0.0, 0.0, 1.0],
            u_axis: [1.0, 0.0, 0.0],
        },
        entities: curves
            .iter()
            .map(|(name, geometry)| SolvedEntity {
                id: SketchEntityId::mint(id("entity", &format!("{NATIVE}/{name}"))).unwrap(),
                construction: false,
                endpoint_refs: Vec::new(),
                conic: None,
                geometry: geometry_from_json(geometry),
            })
            .collect(),
        carriers: Vec::new(),
        relations: Vec::new(),
        unread: false,
        face: Ok(Vec::new()),
    }
}

fn source_edge(name: &str) -> Value {
    json!({"entityType":"EDGE","historyType":"CREATION","queryType":"SKETCH_ENTITY",
        "operationId":[format!("{NATIVE}.wireOp")],"sketchEntityId":name})
}

fn intersect_vertex(curves: &[&str], order: Option<u64>) -> Value {
    let mut vertex = json!({"entityType":"VERTEX","historyType":"CREATION",
        "queryType":"INTERSECT","operationId":[format!("{NATIVE}.imprint")],
        "derivedFrom":curves.iter().map(|name| source_edge(name)).collect::<Vec<_>>()});
    if let Some(order) = order {
        vertex["disambiguationData"] = json!([{"disambiguationType":"ORDER","order":order}]);
    }
    vertex
}

fn trimmed_edge(first: &Value, second: &Value) -> Value {
    json!({"disambiguationData":[{"disambiguationType":"TOPOLOGY",
        "entities":[[first,1],[second,-1]]}]})
}

fn trim_line(curves: &[(&str, Value)], first: &Value, second: &Value) -> Mapping<[f64; 2]> {
    let sketch = trim_sketch(curves);
    let source = edge("source", &curves[0].1);
    line_interval(
        &trimmed_edge(first, second),
        NATIVE,
        "s",
        &source,
        &sketch,
        &BTreeMap::new(),
        &mut false,
    )
    .map(|trim| trim.range)
}

fn assert_interval(interval: [f64; 2], expected: [f64; 2]) {
    for (got, want) in interval.into_iter().zip(expected) {
        assert!((got - want).abs() < 1e-9, "{interval:?} != {expected:?}");
    }
}

#[test]
fn a_line_is_trimmed_at_a_vertex_where_three_curves_meet() {
    let curves = [
        ("s", line([0.0, 0.0], [10.0, 0.0])),
        ("p", line([4.0, -2.0], [4.0, 2.0])),
        ("q", line([2.0, -2.0], [6.0, 2.0])),
        ("r", line([8.0, -1.0], [8.0, 1.0])),
    ];
    let interval = trim_line(
        &curves,
        &intersect_vertex(&["s", "p", "q"], None),
        &intersect_vertex(&["s", "r"], None),
    )
    .unwrap();
    assert_interval(interval, [0.4, 0.8]);
}

#[test]
fn a_vertex_of_curves_that_do_not_share_a_point_refuses() {
    let curves = [
        ("s", line([0.0, 0.0], [10.0, 0.0])),
        ("p", line([4.0, -2.0], [4.0, 2.0])),
        ("q", line([2.0, -2.0], [3.0, 2.0])),
        ("r", line([8.0, -1.0], [8.0, 1.0])),
    ];
    let reason = trim_line(
        &curves,
        &intersect_vertex(&["s", "p", "q"], None),
        &intersect_vertex(&["s", "r"], None),
    )
    .unwrap_err();
    assert!(reason.contains("do not meet at one point"), "{reason}");
}

#[test]
fn a_collinear_curve_at_the_vertex_joins_it_only_where_it_touches() {
    let near = [
        ("s", line([0.0, 0.0], [10.0, 0.0])),
        ("p", line([10.0, 0.0], [20.0, 0.0])),
        ("q", line([10.0, -1.0], [10.0, 1.0])),
        ("r", line([4.0, -1.0], [4.0, 1.0])),
    ];
    let interval = trim_line(
        &near,
        &intersect_vertex(&["s", "p", "q"], None),
        &intersect_vertex(&["s", "r"], None),
    )
    .unwrap();
    assert_interval(interval, [0.4, 1.0]);
    let far = [
        ("s", line([0.0, 0.0], [10.0, 0.0])),
        ("p", line([12.0, 0.0], [20.0, 0.0])),
        ("q", line([10.0, -1.0], [10.0, 1.0])),
        ("r", line([4.0, -1.0], [4.0, 1.0])),
    ];
    let reason = trim_line(
        &far,
        &intersect_vertex(&["s", "p", "q"], None),
        &intersect_vertex(&["s", "r"], None),
    )
    .unwrap_err();
    assert!(reason.contains("do not meet at one point"), "{reason}");
}

fn walked(name: &str, from: [f64; 2], to: [f64; 2]) -> Edge {
    let mut edge = edge(name, &line(from, to));
    edge.side = 1;
    edge
}

fn join(param: f64, curves: &[&str]) -> Join {
    Join {
        param,
        curves: curves.iter().map(|name| (*name).to_owned()).collect(),
    }
}

fn gap_case(sketch: &[(&str, Value)], end: &[&str], start: &[&str]) -> (Mapping<bool>, Vec<Edge>) {
    let mut edges = vec![
        walked("A", [0.0, 0.0], [4.0, 0.0]),
        walked("B", [4.0, 0.0], [4.0, 2.0]),
        walked("E", [0.0, 2.0], [0.0, 0.0]),
    ];
    let joins = vec![
        Some([join(0.0, &[]), join(1.0, &[])]),
        Some([join(0.0, &[]), join(1.0, end)]),
        Some([join(0.0, start), join(1.0, &[])]),
    ];
    let solved = trim_sketch(sketch);
    let result = close_boundary(
        &mut edges,
        &joins,
        NATIVE,
        &solved,
        &BTreeMap::new(),
        &mut Recovery::default().budget,
    );
    (result, edges)
}

fn gap_sketch() -> Vec<(&'static str, Value)> {
    vec![
        ("A", line([0.0, 0.0], [4.0, 0.0])),
        ("B", line([4.0, 0.0], [4.0, 2.0])),
        ("E", line([0.0, 2.0], [0.0, 0.0])),
        ("C", line([4.0, 2.0], [1.0, 5.0])),
        ("D", line([0.0, 2.0], [3.0, 5.0])),
    ]
}

#[test]
fn a_boundary_gap_closes_along_two_lines_that_meet_between_its_vertices() {
    let (result, edges) = gap_case(&gap_sketch(), &["C"], &["D"]);
    assert!(result.unwrap());
    assert_eq!(edges.len(), 5);
    let [c, d] = [&edges[3], &edges[4]];
    assert_eq!((c.side, d.side), (1, -1));
    assert!(distance(c.a, [4.0, 2.0]) < 1e-9 && distance(c.b, [2.0, 4.0]) < 1e-9);
    assert!(distance(d.a, [0.0, 2.0]) < 1e-9 && distance(d.b, [2.0, 4.0]) < 1e-9);
    let region = region(edges).unwrap();
    assert!(region.holes.is_empty());
}

#[test]
fn a_curve_crossing_the_closing_segment_refuses_the_gap() {
    let mut sketch = gap_sketch();
    sketch.push(("F", line([2.0, 2.0], [4.0, 4.0])));
    let (result, _) = gap_case(&sketch, &["C"], &["D"]);
    let reason = result.unwrap_err();
    assert!(reason.contains("crosses the closing curves"), "{reason}");
}

#[test]
fn a_boundary_gap_between_parallel_lines_closes_along_the_one_line_that_crosses_both() {
    let sketch = vec![
        ("A", line([0.0, 0.0], [4.0, 0.0])),
        ("B", line([4.0, 0.0], [4.0, 2.0])),
        ("E", line([0.0, 2.0], [0.0, 0.0])),
        ("C", line([4.0, 2.0], [4.0, 5.0])),
        ("D", line([0.0, 2.0], [0.0, 5.0])),
        ("W", line([0.0, 5.0], [4.0, 5.0])),
    ];
    let (result, edges) = gap_case(&sketch, &["C"], &["D"]);
    assert!(result.unwrap());
    assert_eq!(edges.len(), 6);
    assert!(distance(edges[4].a, [0.0, 5.0]) < 1e-9 && distance(edges[4].b, [4.0, 5.0]) < 1e-9);
    assert_eq!(edges[4].side, -1);
}

fn walk_case(sketch: &[(&str, Value)]) -> (Mapping<bool>, Vec<Edge>) {
    let solved = trim_sketch(sketch);
    let source = solved
        .entities
        .iter()
        .find(|entity| entity.id.as_str() == id("entity", &format!("{NATIVE}/T")))
        .unwrap();
    let mut edges = vec![Edge::from_solved(source, None).unwrap()];
    let result = walk_boundary(&mut edges, &solved, &BTreeMap::new());
    (result, edges)
}

fn walk_sketch() -> Vec<(&'static str, Value)> {
    vec![
        ("T", line([4.0, 2.0], [0.0, 2.0])),
        ("L", line([0.0, 2.0], [0.0, 0.0])),
        ("F", line([0.0, 0.0], [4.0, 0.0])),
        ("R", line([4.0, 0.0], [4.0, 2.0])),
    ]
}

#[test]
fn an_interior_tree_attached_once_does_not_partition_the_walked_face() {
    let mut sketch = walk_sketch();
    sketch.push(("stem", line([2.0, 2.0], [2.0, 1.0])));
    let (result, edges) = walk_case(&sketch);
    assert!(result.unwrap());
    assert!(region(edges).unwrap().holes.is_empty());
}

#[test]
fn a_circle_through_split_vertices_partitions_the_walked_face() {
    let mut sketch = walk_sketch();
    sketch.extend([
        (
            "circle",
            json!({"kind":"circle","center":{"u":2.0,"v":2.5},"radius":2.5}),
        ),
        ("west", line([-1.0, 1.0], [0.0, 1.0])),
        ("east", line([5.0, 1.0], [4.0, 1.0])),
        ("south", line([2.0, -1.0], [2.0, 0.0])),
    ]);
    let (result, edges) = walk_case(&sketch);
    assert!(!result.unwrap());
    assert_eq!(edges.len(), 1);
}

#[test]
fn an_arc_between_two_points_of_the_listed_edge_decides_by_its_side() {
    use std::f64::consts::{PI, TAU};
    for (from, to, closes) in [(PI, TAU, false), (0.0, PI, true)] {
        let mut sketch = walk_sketch();
        sketch.push((
            "arc",
            json!({"kind":"arc","center":{"u":2.0,"v":2.0},"radius":1.0,
                "start_angle":from,"end_angle":to}),
        ));
        let (result, edges) = walk_case(&sketch);
        assert_eq!(result.unwrap(), closes);
        assert_eq!(edges.len(), if closes { 4 } else { 1 });
    }
}

/// A counterclockwise square of side 10 and the curves `more`.
fn square_and(more: Vec<(&'static str, Value)>) -> super::super::sketch::SolvedSketch {
    let mut curves = vec![
        ("bottom", line([0.0, 0.0], [10.0, 0.0])),
        ("right", line([10.0, 0.0], [10.0, 10.0])),
        ("top", line([10.0, 10.0], [0.0, 10.0])),
        ("left", line([0.0, 10.0], [0.0, 0.0])),
    ];
    curves.extend(more);
    trim_sketch(&curves)
}

fn round(radius: f64) -> Value {
    json!({"kind":"circle","center":{"u":5.0,"v":5.0},"radius":radius})
}

/// The region that a pick of the one curve `name`, on its left or right, names.
fn picked(
    sketch: &super::super::sketch::SolvedSketch,
    name: &str,
    left: bool,
) -> Mapping<TrimmedRegion> {
    picked_with(sketch, name, left, &mut Recovery::default())
}

fn picked_with(
    sketch: &super::super::sketch::SolvedSketch,
    name: &str,
    left: bool,
    recovery: &mut Recovery,
) -> Mapping<TrimmedRegion> {
    let curve = SketchEntityId::mint(id("entity", &format!("{NATIVE}/{name}"))).unwrap();
    let named = construction::Named {
        source: name.to_owned(),
        curve,
        left,
    };
    construction::select(sketch, &[named], recovery)
}

#[test]
fn the_picks_of_one_sketch_share_its_arrangement() {
    let sketch = square_and(vec![("round", round(2.0))]);
    let mut recovery = Recovery::default();
    let mut spent = Vec::new();
    for (name, left) in [("bottom", true), ("round", true), ("round", false)] {
        let before = recovery.budget.work.remaining();
        let region = picked_with(&sketch, name, left, &mut recovery).unwrap();
        spent.push(before - recovery.budget.work.remaining());
        let alone = picked(&sketch, name, left).unwrap();
        assert_eq!(region, alone, "{name} {left}");
    }
    // Five curves cost 25 pairs once. A later pick compares them and reads its region.
    assert!(spent[0] >= 25, "{spent:?}");
    assert!(spent[1] < 25 && spent[2] < 25, "{spent:?}");
}

#[test]
fn a_sketch_with_other_curves_has_its_own_arrangement() {
    let mut recovery = Recovery::default();
    for radius in [2.0, 3.0, 2.0] {
        let sketch = square_and(vec![("round", round(radius))]);
        let disk = picked_with(&sketch, "round", true, &mut recovery).unwrap();
        let alone = picked(&sketch, "round", true).unwrap();
        assert_eq!(disk, alone, "{radius}");
    }
    let kept: usize = recovery.nets.values().map(Vec::len).sum();
    assert_eq!(kept, 2);
}

#[test]
fn a_line_whose_ends_are_one_point_bounds_no_region() {
    for at in [[10.0, 0.0], [5.0, 5.0], [5.0, 0.0]] {
        let sketch = square_and(vec![("dot", line(at, at))]);
        let region = picked(&sketch, "bottom", true).unwrap();
        assert_eq!(
            names(&region.outer),
            ["bottom", "left", "right", "top"],
            "{at:?}"
        );
        assert!(region.holes.is_empty(), "{at:?}");
        // The point itself has no side, so a pick of it names no region.
        let refusal = picked(&sketch, "dot", true).unwrap_err();
        assert!(refusal.contains("no present region borders"), "{refusal}");
    }
    // A line with a length too short to place reliably still refuses.
    let sketch = square_and(vec![("short", line([5.0, 5.0], [5.0, 5.0005]))]);
    let refusal = picked(&sketch, "bottom", true).unwrap_err();
    assert!(refusal.contains("degenerate curve"), "{refusal}");
}

fn names(ring: &[RingUse]) -> Vec<&str> {
    let mut names: Vec<_> = ring
        .iter()
        .map(|usage| usage.entity.as_str().rsplit('/').next().unwrap())
        .collect();
    names.sort_unstable();
    names
}

#[test]
fn the_side_of_a_present_curve_selects_the_region() {
    let sketch = square_and(vec![("round", round(2.0))]);
    let disk = picked(&sketch, "round", true).unwrap();
    assert_eq!(names(&disk.outer), ["round"]);
    assert!(disk.holes.is_empty());
    let around = picked(&sketch, "round", false).unwrap();
    assert_eq!(names(&around.outer), ["bottom", "left", "right", "top"]);
    let [hole] = around.holes.as_slice() else {
        panic!("{around:?}")
    };
    assert_eq!(names(hole), ["round"]);
}

#[test]
fn a_piece_with_a_free_end_does_not_split_the_boundary() {
    let sketch = square_and(vec![("stub", line([0.0, 5.0], [2.0, 5.0]))]);
    let region = picked(&sketch, "bottom", true).unwrap();
    assert_eq!(names(&region.outer), ["bottom", "left", "right", "top"]);
    for usage in &region.outer {
        let [from, to] = usage.interval;
        assert!(
            from.abs() <= 1e-12 && (to - 1.0).abs() <= 1e-12,
            "{usage:?}"
        );
    }
}

#[test]
fn a_line_that_joins_an_inner_loop_to_the_outer_loop_bounds_nothing() {
    let whole = square_and(vec![("round", round(2.0))]);
    for links in [
        vec![("link", line([7.0, 5.0], [10.0, 5.0]))],
        // The line starts inside the circle, as its free end.
        vec![("link", line([5.0, 5.0], [10.0, 5.0]))],
        vec![
            ("link", line([7.0, 5.0], [8.0, 6.0])),
            ("next", line([8.0, 6.0], [10.0, 6.0])),
        ],
    ] {
        let mut curves = vec![("round", round(2.0))];
        curves.extend(links);
        let sketch = square_and(curves);
        for (name, left) in [("bottom", true), ("round", false), ("round", true)] {
            let region = picked(&sketch, name, left).unwrap();
            let plain = picked(&whole, name, left).unwrap();
            assert_eq!(names(&region.outer), names(&plain.outer), "{name} {left}");
            assert_eq!(region.holes.len(), plain.holes.len(), "{name} {left}");
        }
        // Both sides of the line are one region, so a pick of the line names none.
        assert!(picked(&sketch, "link", true).is_err());
    }
    // A second line cuts the ring in two.
    let sketch = square_and(vec![
        ("round", round(2.0)),
        ("link", line([7.0, 5.0], [10.0, 5.0])),
        ("other", line([0.0, 5.0], [3.0, 5.0])),
    ]);
    let lower = picked(&sketch, "bottom", true).unwrap();
    assert!(lower.holes.is_empty());
    assert_eq!(
        names(&lower.outer),
        ["bottom", "left", "link", "other", "right", "round"]
    );
}

/// The line `again` runs against `across`, from the other end; `part` runs along its lower half.
#[test]
fn a_curve_drawn_twice_bounds_once_under_each_of_its_names() {
    let sketch = square_and(vec![
        ("across", line([5.0, 0.0], [5.0, 10.0])),
        ("again", line([5.0, 10.0], [5.0, 0.0])),
        ("part", line([5.0, 0.0], [5.0, 4.0])),
        (
            "one",
            json!({"kind":"circle","center":{"u":2.5,"v":5.0},"radius":1.0}),
        ),
        (
            "two",
            json!({"kind":"circle","center":{"u":2.5,"v":5.0},"radius":1.0}),
        ),
    ]);
    for (name, left, side, holes) in [
        ("across", true, "left", 1),
        ("across", false, "right", 0),
        ("again", true, "right", 0),
        ("again", false, "left", 1),
        ("part", true, "left", 1),
        ("part", false, "right", 0),
        ("one", false, "left", 1),
        ("two", false, "left", 1),
    ] {
        let region = picked(&sketch, name, left).unwrap();
        assert_eq!(
            names(&region.outer),
            ["across", "bottom", side, "top"],
            "{name} {left}"
        );
        assert_eq!(region.holes.len(), holes, "{name} {left}");
    }
    for name in ["one", "two"] {
        let disk = picked(&sketch, name, true).unwrap();
        assert_eq!(names(&disk.outer), ["one"], "{name}");
        assert!(disk.holes.is_empty(), "{name}");
    }
}

#[test]
fn an_arrangement_that_cannot_be_read_refuses_the_pick() {
    for (more, reason) in [
        (
            vec![("stub", line([0.0005, 5.0], [2.0, 5.0]))],
            "ends too close to another curve",
        ),
        (
            vec![("one", round(2.0)), ("two", round(2.0005))],
            "lie on one another",
        ),
        (
            vec![(
                "oval",
                json!({"kind":"ellipse","center":{"u":5.0,"v":5.0},
                "major_radius":2.0,"minor_radius":1.0,"major_angle":0.0}),
            )],
            "ellipse curve",
        ),
        (
            vec![("across", line([5.0, 0.0], [5.0, 10.0]))],
            "several present regions border the curves bottom",
        ),
    ] {
        let refusal = picked(&square_and(more), "bottom", true).unwrap_err();
        assert!(refusal.starts_with(construction::REFUSAL), "{refusal}");
        assert!(refusal.contains(reason), "{refusal}");
    }
    let outside = picked(&square_and(Vec::new()), "bottom", false).unwrap_err();
    assert!(outside.contains("no present region borders"), "{outside}");
}

#[test]
fn same_ring_matches_intervals_within_roundoff_and_modulo_tau() {
    let line0 = SketchEntityId::mint(id("entity", "s/line0")).unwrap();
    let line1 = SketchEntityId::mint(id("entity", "s/line1")).unwrap();
    let arc0 = SketchEntityId::mint(id("entity", "s/arc0")).unwrap();
    let no_conics = BTreeSet::new();
    let a = vec![
        RingUse {
            entity: line0.clone(),
            interval: [0.0, 1.0],
            reversed: false,
        },
        RingUse {
            entity: line1.clone(),
            interval: [0.0, 1.0],
            reversed: false,
        },
    ];
    let b = vec![
        RingUse {
            entity: line1.clone(),
            interval: [0.0, 1.0],
            reversed: false,
        },
        RingUse {
            entity: line0.clone(),
            interval: [0.0, f64::from_bits(1.0_f64.to_bits() + 1)],
            reversed: false,
        },
    ];
    assert!(same_ring(&a, &b, &no_conics));

    let shifted_line = vec![
        RingUse {
            entity: line1,
            interval: [0.0, 1.0],
            reversed: false,
        },
        RingUse {
            entity: line0,
            interval: [TAU, TAU + 1.0],
            reversed: false,
        },
    ];
    assert!(
        !same_ring(&a, &shifted_line, &no_conics),
        "line intervals must not wrap modulo TAU"
    );

    let conics = BTreeSet::from([arc0.clone()]);
    let arc_ring = vec![RingUse {
        entity: arc0.clone(),
        interval: [0.0, 1.0],
        reversed: false,
    }];
    let shifted_arc = vec![RingUse {
        entity: arc0.clone(),
        interval: [TAU, TAU + 1.0],
        reversed: false,
    }];
    let different_span_arc = vec![RingUse {
        entity: arc0,
        interval: [TAU, TAU + 1.5],
        reversed: false,
    }];
    assert!(
        same_ring(&arc_ring, &shifted_arc, &conics),
        "conic intervals separated by TAU should match"
    );
    assert!(
        !same_ring(&arc_ring, &different_span_arc, &conics),
        "conic intervals with different spans must not match"
    );
}

#[test]
fn crossing_circles_meet_at_two_points() {
    let first = circle("first", [-24.0, 26.0], 36.0);
    let second = circle("second", [34.0, 10.0], 37.0);
    let points = carrier_intersections(&first, &second).unwrap();
    assert_eq!(points.len(), 2, "{points:?}");
    for point in points {
        assert!((distance(point, [-24.0, 26.0]) - 36.0).abs() < 1e-9);
        assert!((distance(point, [34.0, 10.0]) - 37.0).abs() < 1e-9);
    }
}

#[test]
fn a_stored_tangent_ellipse_and_conic_meet_at_one_point() {
    let (major, minor) = (2.0, 1.0);
    let oval = ellipse("oval", major, minor, 0.0);
    for at in [0.4_f64, 1.1, 2.6, 4.0] {
        let touch = [major * at.cos(), minor * at.sin()];
        let normal = [minor * at.cos(), major * at.sin()];
        let length = normal[0].hypot(normal[1]);
        for (radius, side) in [(0.7, 1.0), (0.2, -1.0), (9.0, -1.0)] {
            let center: [f64; 2] =
                std::array::from_fn(|i| touch[i] + side * radius * normal[i] / length);
            let round = circle("round", center, radius);
            for (first, second) in [(&oval, &round), (&round, &oval)] {
                let point = tangent_contact(first, second).unwrap().unwrap();
                assert!(
                    distance(point, touch) < 1e-6,
                    "{at} {radius}: {point:?} {touch:?}"
                );
            }
            let moved = circle("moved", center.map(|v| v + 0.05), radius);
            assert_eq!(tangent_contact(&oval, &moved).unwrap(), None);
        }
    }
}

#[test]
fn a_stored_ellipse_tangency_without_one_proved_contact_meets_where_its_carriers_do() {
    let mut oval = ellipse("oval", 2.0, 1.0, 0.0);
    oval.tangent_peers.insert(circle("round", [0.0; 2], 1.0).id);
    let at = 1.1_f64;
    let touch = [2.0 * at.cos(), at.sin()];
    let normal = [at.cos(), 2.0 * at.sin()];
    let length = normal[0].hypot(normal[1]);
    for (gap, count) in [(1e-10, 0), (-1e-10, 2)] {
        let center = std::array::from_fn(|i| touch[i] + (0.7 + gap) * normal[i] / length);
        let points = intersections(&oval, &circle("round", center, 0.7)).unwrap();
        assert_eq!(points.len(), count, "{gap}: {points:?}");
        assert!(points.iter().all(|point| distance(*point, touch) < 1e-3));
    }
    for (radius, touches) in [
        (1.0, [[0.0, 1.0], [0.0, -1.0]]),
        (2.0, [[2.0, 0.0], [-2.0, 0.0]]),
    ] {
        let points = intersections(&oval, &circle("round", [0.0; 2], radius)).unwrap();
        for touch in touches {
            assert!(
                points.iter().any(|point| distance(*point, touch) < 1e-6),
                "{radius}: {points:?}"
            );
        }
        assert!(points
            .iter()
            .all(|point| touches.iter().any(|touch| distance(*point, *touch) < 1e-6)));
    }
}

#[test]
fn many_interior_segments_stay_inside_the_work_limit() {
    let count = 480_usize;
    let curves: Vec<_> = (0..count)
        .map(|index| {
            let x = f64::from(u32::try_from(index).unwrap());
            (format!("s{index}"), line([x, 0.0], [x + 0.5, 0.5]))
        })
        .collect();
    let solved = trim_sketch(
        &curves
            .iter()
            .map(|(name, value)| (name.as_str(), value.clone()))
            .collect::<Vec<_>>(),
    );
    let entities: Vec<_> = solved
        .entities
        .iter()
        .map(|e| e.planar(&solved.id).unwrap())
        .collect();
    let arrangement = Arrangement::with_cuts(&entities, &solved.id, 1e-9, &[]).unwrap();
    assert!(arrangement.faces().is_ok());
}

/// A listed boundary: the curve `name` with the stored vertices of its part, and its side.
fn bounded(name: &str, vertices: &[(&[&str], Option<u64>, i64)], side: i64) -> Value {
    let mut edge = json!({"entityType":"EDGE","historyType":"CREATION","queryType":"IMPRINT",
        "operationId":[format!("{NATIVE}.imprint")],"derivedFrom":source_edge(name)});
    if !vertices.is_empty() {
        let entities: Vec<_> = vertices
            .iter()
            .map(|&(curves, order, end)| json!([intersect_vertex(curves, order), end]))
            .collect();
        edge["disambiguationData"] = json!([{"disambiguationType":"TOPOLOGY","entities":entities}]);
    }
    json!([edge, side])
}

fn face_beside(
    mut sketch: super::super::sketch::SolvedSketch,
    boundaries: &[Value],
) -> Mapping<FaceRegion> {
    sketch.id = SketchId::mint(id("sketch", NATIVE)).unwrap();
    let query = json!({"entityType":"FACE","historyType":"CREATION","queryType":"IMPRINT",
        "operationId":[format!("{NATIVE}.imprint")],
        "disambiguationData":[{"disambiguationType":"TOPOLOGY","entities":boundaries}]});
    face_region(&query, &[sketch], &mut Recovery::default())
}

fn two_dividers() -> super::super::sketch::SolvedSketch {
    square_and(vec![
        ("v4", line([4.0, 0.0], [4.0, 10.0])),
        ("v7", line([7.0, 0.0], [7.0, 10.0])),
    ])
}

// The bottom runs to the right, so its left side is inside the square. The top runs to the left.
#[test]
fn one_vertex_and_its_end_name_one_piece_of_a_line() {
    let left = ["bottom", "left", "top", "v4"];
    let middle = ["bottom", "top", "v4", "v7"];
    let right = ["bottom", "right", "top", "v7"];
    for (curve, partner, end, expected) in [
        ("bottom", "v4", -1, middle),
        ("bottom", "v4", 1, left),
        ("bottom", "v7", -1, right),
        ("bottom", "v7", 1, middle),
        ("top", "v7", -1, middle),
        ("top", "v7", 1, right),
    ] {
        let boundary = bounded(curve, &[(&[curve, partner], None, end)], 1);
        let face = face_beside(two_dividers(), &[boundary]).unwrap_or_else(|reason| {
            panic!("{curve} {partner} {end}: {reason}");
        });
        assert_eq!(
            names(&face.region.outer),
            expected,
            "{curve} {partner} {end}"
        );
        assert!(face.region.holes.is_empty());
        assert!(face.arrangement_assumed && !face.crossing_order_assumed);
    }
}

#[test]
fn listed_edges_that_border_no_common_region_refuse() {
    let reason = |boundaries: &[Value]| face_beside(two_dividers(), boundaries).err().unwrap();
    let start = bounded("bottom", &[(&["bottom", "v4"], None, -1)], 1);
    // The left side of the square does not border the middle region.
    let refusal = reason(&[start.clone(), bounded("left", &[], 1)]);
    assert!(refusal.contains("no region of the sketch"), "{refusal}");
    // Nothing lies below the bottom.
    let below = bounded("bottom", &[(&["bottom", "v4"], None, -1)], -1);
    let refusal = reason(&[below]);
    assert!(refusal.contains("no region of the sketch"), "{refusal}");
    // The dividers do not meet.
    let apart = bounded("v4", &[(&["v4", "v7"], None, -1)], 1);
    let refusal = reason(&[apart]);
    assert!(refusal.contains("do not meet at one point"), "{refusal}");
}

// The line crosses the circle at the angles 0 and pi. A counterclockwise circle whose angles
// count from 0 meets the point at 0 first. A piece that ends at the vertex counts along the
// circle, and one that starts there counts against it.
#[test]
fn an_ordered_vertex_names_one_arc_of_a_circle_that_a_line_crosses_twice() {
    use super::super::sketch::ConicFrame;
    let sketch = |clockwise: bool| {
        let mut sketch = trim_sketch(&[
            ("round", round(3.0)),
            ("cut", line([0.0, 5.0], [10.0, 5.0])),
        ]);
        sketch.entities[0].conic = Some(ConicFrame {
            angle: 0.0,
            clockwise,
            swapped: false,
            open_side: false,
        });
        sketch
    };
    let upper = [0.0, PI];
    let lower = [PI, TAU];
    for (clockwise, order, end, expected) in [
        (false, 0, -1, lower),
        (false, 0, 1, lower),
        (false, 1, -1, upper),
        (false, 1, 1, upper),
        (true, 0, -1, upper),
        (true, 1, -1, lower),
    ] {
        // The inside is to the left of a counterclockwise circle and to the right of a
        // clockwise one, and the arc is a part of the border of its half in both cases.
        let side = if clockwise { -1 } else { 1 };
        let boundary = bounded("round", &[(&["round", "cut"], Some(order), end)], side);
        let label = format!("{clockwise} {order} {end}");
        let face = face_beside(sketch(clockwise), &[boundary])
            .unwrap_or_else(|reason| panic!("{label}: {reason}"));
        assert_eq!(names(&face.region.outer), ["cut", "round"], "{label}");
        let arc = face
            .region
            .outer
            .iter()
            .find(|usage| usage.entity.as_str().ends_with("round"))
            .unwrap();
        let middle = f64::midpoint(arc.interval[0], arc.interval[1]).rem_euclid(TAU);
        assert!(
            (middle - f64::midpoint(expected[0], expected[1])).abs() < 1e-9,
            "{label}: {:?}",
            arc.interval
        );
        assert!(face.crossing_order_assumed, "{label}");
        assert_eq!(face.arc_sense == ArcSense::Assumed, clockwise, "{label}");
    }
    // The line meets the circle at x = 2 and then at x = 8. Only the part between them borders a
    // region, and the order counts along the line for both ends.
    for (order, end, inside) in [(0, -1, true), (0, 1, false), (1, -1, false), (1, 1, true)] {
        let part = bounded("cut", &[(&["cut", "round"], Some(order), end)], 1);
        let face = face_beside(sketch(false), &[part]);
        if inside {
            let face = face.unwrap_or_else(|reason| panic!("{order} {end}: {reason}"));
            assert_eq!(names(&face.region.outer), ["cut", "round"]);
            assert!(face.crossing_order_assumed);
        } else {
            let refusal = face.err().unwrap();
            assert!(refusal.contains("no region of the sketch"), "{refusal}");
        }
    }
    let unordered = bounded("round", &[(&["round", "cut"], None, -1)], 1);
    let line_part = bounded("cut", &[(&["cut", "round"], None, -1)], 1);
    let refusal = face_beside(sketch(false), &[line_part, unordered])
        .err()
        .unwrap();
    assert!(refusal.contains("order is ambiguous"), "{refusal}");
}

// A duct joins the right side of a square between 3 and 7. The pick of the square lists the
// right side below and above the duct only. The lines of the duct close that gap too, around
// the square and the duct.
#[test]
fn a_gap_in_a_listed_boundary_closes_without_a_further_region() {
    let sketch = trim_sketch(&[
        ("bottom", line([0.0, 0.0], [10.0, 0.0])),
        ("lower", line([10.0, 0.0], [10.0, 5.0])),
        ("upper", line([10.0, 5.0], [10.0, 10.0])),
        ("top", line([10.0, 10.0], [0.0, 10.0])),
        ("left", line([0.0, 10.0], [0.0, 0.0])),
        ("low", line([10.0, 3.0], [20.0, 3.0])),
        ("end", line([20.0, 3.0], [20.0, 7.0])),
        ("high", line([20.0, 7.0], [10.0, 7.0])),
    ]);
    let boundaries = [
        bounded("bottom", &[], 1),
        bounded(
            "lower",
            &[
                (&["lower", "bottom"], None, 1),
                (&["lower", "low"], None, -1),
            ],
            1,
        ),
        bounded(
            "upper",
            &[(&["upper", "high"], None, 1), (&["upper", "top"], None, -1)],
            1,
        ),
        bounded("top", &[], 1),
        bounded("left", &[], 1),
    ];
    let face = face_beside(sketch, &boundaries).unwrap();
    assert!(face.boundary_inferred);
    let mut outer = names(&face.region.outer);
    outer.dedup();
    assert_eq!(outer, ["bottom", "left", "lower", "top", "upper"]);
}

// The circle around (5, 5) starts at (8, 5).
#[test]
fn the_start_of_a_circle_names_the_piece_that_starts_or_ends_there() {
    use super::super::sketch::ConicFrame;
    let sketch = |cut: Value, clockwise: bool| {
        let mut sketch = trim_sketch(&[("round", round(3.0)), ("cut", cut)]);
        sketch.entities[0].conic = Some(ConicFrame {
            angle: 0.0,
            clockwise,
            swapped: false,
            open_side: false,
        });
        sketch
    };
    let start = |end: i64, order: Option<u64>, side: i64| {
        let mut boundary = bounded("round", &[(&["round", "cut"], order, end)], side);
        let vertex = &mut boundary[0]["disambiguationData"][0]["entities"][0][0];
        vertex["queryType"] = json!("IMPRINT");
        vertex["derivedFrom"] = source_edge("round");
        boundary
    };
    let across = || line([0.0, 5.0], [8.0, 5.0]);
    for (clockwise, end, order, upper) in [
        (false, -1, None, true),
        (false, 1, None, false),
        (false, -1, Some(0), true),
        (true, -1, None, false),
        (true, 1, Some(0), true),
    ] {
        let side = if clockwise { -1 } else { 1 };
        let label = format!("{clockwise} {end} {order:?}");
        let face = face_beside(sketch(across(), clockwise), &[start(end, order, side)])
            .unwrap_or_else(|reason| panic!("{label}: {reason}"));
        let arc = face
            .region
            .outer
            .iter()
            .find(|usage| usage.entity.as_str().ends_with("round"))
            .unwrap();
        let middle = f64::midpoint(arc.interval[0], arc.interval[1]).rem_euclid(TAU);
        assert_eq!(middle < PI, upper, "{label}: {:?}", arc.interval);
        assert!(!face.crossing_order_assumed, "{label}");
    }
    let touching = line([8.0, 5.0], [12.0, 5.0]);
    for end in [-1, 1] {
        let face = face_beside(sketch(touching.clone(), false), &[start(end, None, 1)]).unwrap();
        assert_eq!(names(&face.region.outer), ["round"]);
    }
    // A line that meets the circle elsewhere leaves one piece on both sides of the start.
    let elsewhere = line([5.0, 0.0], [5.0, 10.0]);
    for end in [-1, 1] {
        let face =
            face_beside(sketch(elsewhere.clone(), false), &[start(end, Some(0), 1)]).unwrap();
        assert_eq!(names(&face.region.outer), ["cut", "round"]);
        let arc = face
            .region
            .outer
            .iter()
            .find(|usage| usage.entity.as_str().ends_with("round"))
            .unwrap();
        let middle = f64::midpoint(arc.interval[0], arc.interval[1]);
        assert!(middle.cos() > 1.0 - 1e-9, "{:?}", arc.interval);
    }
    let second = face_beside(sketch(across(), false), &[start(-1, Some(1), 1)]);
    assert!(second.is_err_and(|refusal| refusal.contains("trimming is not supported")));
}

/// A square from 0 to 4 with a spline from corner to corner, and `more` lines.
fn square_with_spline(
    bow: f64,
    more: &[([f64; 2], [f64; 2])],
) -> Vec<super::super::sketch::SolvedSketch> {
    let mut sketches = frame_sketches();
    let sketch = &mut sketches[0];
    let template = sketch.entities[0].clone();
    sketch.entities.clear();
    let corners = [[0.0, 0.0], [4.0, 0.0], [4.0, 4.0], [0.0, 4.0]];
    let mut geometries: Vec<_> = (0..4)
        .map(|at| geometry_from_json(&line(corners[at], corners[(at + 1) % 4])))
        .collect();
    geometries.extend(more.iter().map(|(a, b)| geometry_from_json(&line(*a, *b))));
    geometries.push(super::super::sketch::SolvedGeometry::Nurbs {
        degree: json!(3),
        knots: [0.0, 0.0, 0.0, 0.0, 1.0, 1.0, 1.0, 1.0]
            .map(|knot| json!(knot))
            .to_vec(),
        points: [[0.0, 0.0], [1.0, 1.0 + bow], [3.0, 3.0 + bow], [4.0, 4.0]]
            .map(|[u, v]| cadmpeg_ir::math::Point2::new(u, v))
            .to_vec(),
    });
    for (at, geometry) in geometries.into_iter().enumerate() {
        let mut entity = template.clone();
        entity.id = SketchEntityId::mint(format!("synthetic:model:sketch-entity#{at}")).unwrap();
        entity.geometry = geometry;
        sketch.entities.push(entity);
    }
    sketches
}

#[test]
fn a_spline_between_two_corners_divides_a_whole_sketch_into_two_regions() {
    for bow in [0.6, -0.6] {
        let sketches = square_with_spline(bow, &[]);
        let mut recovery = Recovery::default();
        let (_, regions) = whole_regions(
            sketches[0].id.as_str(),
            true,
            Some(2),
            &sketches,
            &mut recovery,
        )
        .unwrap();
        let mut reversed = Vec::new();
        for region in &regions {
            assert!(region.holes.is_empty());
            // Two sides of the square and one use of the whole spline.
            assert_eq!(region.outer.len(), 3, "{region:?}");
            let spline = region
                .outer
                .iter()
                .find(|usage| usage.entity.as_str().ends_with("#4"))
                .unwrap();
            assert_eq!(spline.interval, [0.0, 1.0]);
            reversed.push(spline.reversed);
        }
        reversed.sort_unstable();
        assert_eq!(reversed, [false, true]);
        // At `x = 3 u + 3 u² - 2 u³` the spline lies `3 u (1 - u) bow` above the diagonal. The
        // integral of that over `x` is `2.1 bow`.
        let net = construction::Net::of(&sketches[0], &[], &mut recovery).unwrap();
        let mut areas = [0, 1].map(|face| net.face_area(face).unwrap());
        areas.sort_by(f64::total_cmp);
        let under = 2.1 * 0.6;
        assert!((areas[0] - (8.0 - under)).abs() < 1e-3, "{areas:?}");
        assert!((areas[1] - (8.0 + under)).abs() < 1e-3, "{areas:?}");
    }
}

#[test]
fn a_curve_that_meets_a_spline_between_its_ends_refuses_the_sketch() {
    // The spline leaves its first corner in the direction (1, 1.6) and turns clockwise.
    let (sin, cos) = (1.6f64.atan2(1.0) + 0.006).sin_cos();
    let knee = [2.0 * cos, 2.0 * sin];
    for (more, reason) in [
        (vec![([0.0, 4.0], [4.0, 0.0])], "between its ends"),
        (
            vec![([0.0, 0.0], knee), (knee, [0.0, 4.0])],
            "along the spline",
        ),
    ] {
        let sketches = square_with_spline(0.6, &more);
        let error = whole_regions(
            sketches[0].id.as_str(),
            true,
            None,
            &sketches,
            &mut Recovery::default(),
        )
        .unwrap_err();
        assert!(error.contains(reason), "{error}");
    }
}

#[test]
fn a_text_divides_no_picked_region_and_refuses_the_whole_sketch() {
    let mut sketches = square_with_spline(0.6, &[]);
    let mut text = sketches[0].entities[0].clone();
    text.id = SketchEntityId::mint("synthetic:model:sketch-entity#text").unwrap();
    text.geometry = super::super::sketch::SolvedGeometry::Text {
        anchor: cadmpeg_ir::math::Point2::new(0.5, 2.0),
        content: cadmpeg_ir::design::ops::sketch::TextContent::new(
            cadmpeg_core::text::NonBlankString::new("A").unwrap(),
        ),
    };
    sketches[0].entities.push(text);
    let mut recovery = Recovery::default();
    let sketch = &sketches[0];
    let picked = construction::select(
        sketch,
        &[construction::Named {
            source: "0".into(),
            curve: sketch.entities[0].id.clone(),
            left: true,
        }],
        &mut recovery,
    )
    .unwrap();
    assert_eq!(picked.outer.len(), 3);
    let error =
        whole_regions(sketch.id.as_str(), true, None, &sketches, &mut recovery).unwrap_err();
    assert!(error.contains("text curve"), "{error}");
}
