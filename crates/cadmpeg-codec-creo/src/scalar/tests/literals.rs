// SPDX-License-Identifier: Apache-2.0

use super::ScalarCache;

#[test]
fn stateful_and_angular_lanes_read_the_quarter_literal() {
    let cache = ScalarCache::default();
    for kind in [
        crate::scalar::StatefulScalarKind::Plane,
        crate::scalar::StatefulScalarKind::CylinderRotation,
        crate::scalar::StatefulScalarKind::Pcurve,
        crate::scalar::StatefulScalarKind::LegacyTwoChart,
    ] {
        let (value, repeat, end) =
            crate::scalar::decode_stateful_scalar_run(&[0x0d], 0, None, &cache, kind)
                .expect("stateful quarter literal");
        assert_eq!((value, repeat, end), (0.25, 1, 1));
    }
    let (value, repeat, end) =
        crate::scalar::sweep::run(&[0x0d], 0, None, &cache).expect("angular quarter literal");
    assert_eq!((value, repeat, end), (0.25, 1, 1));
}

#[test]
fn pcurve_two_chart_and_rotation_lanes_read_a_quarter_with_a_replaced_low_byte() {
    let cache = ScalarCache::default();
    for kind in [
        crate::scalar::StatefulScalarKind::CylinderRotation,
        crate::scalar::StatefulScalarKind::Pcurve,
        crate::scalar::StatefulScalarKind::LegacyTwoChart,
    ] {
        let (value, repeat, end) =
            crate::scalar::decode_stateful_scalar_run(&[0x00, 0x0d, 0x10], 0, None, &cache, kind)
                .expect("quarter literal with a low byte");
        assert_eq!(value.to_bits(), 0x3fd0_0000_0000_0010);
        assert_eq!((repeat, end), (1, 3));
    }
}

#[test]
fn angular_lane_reads_a_quarter_with_a_replaced_low_byte() {
    let cache = ScalarCache::default();
    let (value, repeat, end) = crate::scalar::sweep::run(&[0x00, 0x0d, 0x10], 0, None, &cache)
        .expect("angular quarter literal with a low byte");
    assert_eq!(value.to_bits(), 0x3fd0_0000_0000_0010);
    assert_eq!((repeat, end), (1, 3));
}
