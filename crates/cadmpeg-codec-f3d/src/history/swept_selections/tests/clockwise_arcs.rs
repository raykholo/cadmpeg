// SPDX-License-Identifier: Apache-2.0
//! Trimmed regions on an arc whose source runs it clockwise.

use std::f64::consts::{PI, TAU};

use cadmpeg_ir::design::selection::BoundaryUse;
use cadmpeg_ir::geometry::procedural_curves::DirectedParameterRange;
use cadmpeg_ir::scalar::{Angle, Length};

use super::*;
use crate::design::profiles::SketchProfileBoundaryUse;

const RADIUS: f64 = 2.0;
/// How far the arc runs past the chord, in radians.
const PAST: f64 = 0.3;

/// The half disk above the chord `v = 0`. The arc runs from the angle
/// `-PAST` to `PI`, so the chord cuts it into two pieces.
fn half_disk(start: f64, end: f64, interval: [f64; 2], reversed: bool) -> Vec<Vec<BoundaryUse>> {
    let mut held = sketch(1);
    held.profiles.clear();
    let angle = |value| Angle::new(value).unwrap();
    let radius = Length::new(RADIUS).unwrap();
    let arc = SketchGeometry::arc(Point2::new(0.0, 0.0), radius, angle(start), angle(end));
    let chord = SketchGeometry::line(Point2::new(-3.0, 0.0), Point2::new(3.0, 0.0));
    let entities = [
        SketchEntity::new(curve(0), held.id.clone(), arc.unwrap()),
        SketchEntity::new(curve(1), held.id.clone(), chord.unwrap()),
    ];
    let usage = |entity, interval, reversed| SketchProfileBoundaryUse {
        entity,
        parameter_range: DirectedParameterRange::new(interval).unwrap(),
        reversed,
    };
    let outer = vec![
        usage(curve(1), [1.0 / 6.0, 5.0 / 6.0], false),
        usage(curve(0), interval, reversed),
    ];
    let direct =
        crate::design::geometry::trimmed_sketch_region(&held, &entities, &outer, &[], 1.0e-6)
            .expect("the ring closes");
    let profile = PlanarProfileRef::SketchRegions {
        sketch: held.id.clone(),
        regions: vec![SketchProfileRegion::trimmed(outer, Vec::new()).unwrap()]
            .try_into()
            .unwrap(),
    };
    let Some(DesignSelectedProfile::Regions(arranged)) =
        bound(profile, None, held, &entities).profile
    else {
        panic!("the ring is a region")
    };
    vec![direct.outer, arranged.regions[0].outer.clone()]
}

#[test]
fn a_ring_uses_a_clockwise_arc_as_the_design_states_it() {
    for (start, end, interval, reversed) in [
        // Clockwise: the ring runs against the source.
        (PI, -PAST, [0.0, PI], true),
        // Counterclockwise through the angle zero, which stays as it is.
        (TAU - PAST, TAU + PI, [TAU, TAU + PI], false),
    ] {
        for ring in half_disk(start, end, interval, reversed) {
            let usage = ring.iter().find(|usage| usage.entity == curve(0)).unwrap();
            let fragment = usage.fragment.expect("a piece of the arc");
            assert_eq!((fragment.index, fragment.count), (1, 2), "{start}");
            assert_eq!(usage.reversed, Some(false), "{start}");
            let ends = fragment.ends.expect("the ends of the piece");
            for (end, u) in ends.iter().zip([RADIUS, -RADIUS]) {
                let end = end.get();
                assert!(
                    (end.u - u).abs() < 1.0e-9 && end.v.abs() < 1.0e-9,
                    "{end:?}"
                );
            }
        }
    }
}
