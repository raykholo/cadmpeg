// SPDX-License-Identifier: Apache-2.0
use super::*;

fn arc(clockwise: bool, sweep: f64) -> Value {
    let sign = if clockwise { -1.0 } else { 1.0 };
    json!({"curve":{"origin":[0.0,0.0,0.0],"normal":[0.0,0.0,1.0],"radius":0.001},
    "geometry":{"startPoint":[0.001,0.0,0.0],
    "midPoint":[0.001*(sweep/2.0).cos(),sign*0.001*(sweep/2.0).sin(),0.0],
    "endPoint":[0.001*sweep.cos(),sign*0.001*sweep.sin(),0.0],
    "arcSweep":sweep,"arcIsClockwise":clockwise}})
}

#[test]
fn counterclockwise_clockwise_and_major_arcs_grow_from_start() {
    for clockwise in [false, true] {
        for sweep in [std::f64::consts::FRAC_PI_2, 1.5 * std::f64::consts::PI] {
            let (curve, range_end) = carrier(&arc(clockwise, sweep)).unwrap();
            assert_eq!(range_end, sweep);
            assert_eq!(curve["value"]["ref_direction"], xyz([1.0, 0.0, 0.0]));
            assert_eq!(
                curve["value"]["axis"],
                xyz([0.0, 0.0, if clockwise { -1.0 } else { 1.0 }])
            );
        }
    }
}

#[test]
fn contradictory_end_or_middle_has_no_range() {
    for field in ["endPoint", "midPoint"] {
        let mut edge = arc(false, std::f64::consts::FRAC_PI_2);
        edge["geometry"][field] = json!([0.001, 0.0, 0.0]);
        assert!(carrier(&edge).is_err());
    }
}
