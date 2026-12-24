// SPDX-License-Identifier: Apache-2.0

use crate::curve::parameter_records_with_face_ids;
use crate::curve::topology_rows_with_face_ids;
use std::collections::BTreeSet;

#[test]
fn angular_endpoint_frame_reads_its_full_width_subunit_literals_as_negative() {
    let first = (-0.232_f64).to_be_bytes();
    let second = (-0.866_f64).to_be_bytes();
    assert_eq!((first[0], second[0]), (0xbf, 0xbf));
    let full_width = |bytes: [u8; 8]| [&[0x41], &bytes[1..]].concat();
    let body = [
        vec![0x18, 0x00, 0x04, 0xc0],
        full_width(first),
        vec![0x0f, 0x2f, 0x08, 0x00, 0x18],
        full_width(second),
        vec![0x0f],
    ]
    .concat();
    let mut payload = b"topol_ref_data\0".to_vec();
    payload.extend_from_slice(&[7, 6, 4, 1, 0xf6]);
    payload.extend_from_slice(&body);
    payload.extend_from_slice(&[10, 11, 7, 7, 0, 0, 0xe3, 0xe1, 0xe3]);
    let faces = BTreeSet::from([10, 11]);
    let parameters = crate::decode::with_service_context(|ctx| {
        parameter_records_with_face_ids(ctx, &payload, Some(&faces))
    })
    .expect("complete parameter frame");
    let topology = topology_rows_with_face_ids(&payload, Some(&faces));
    let mut losses = Vec::new();
    let endpoints = crate::curve::pcurve_endpoints(&parameters, &topology, &mut losses);
    assert!(losses.is_empty());
    assert_eq!(endpoints.len(), 1);
    assert_eq!(
        endpoints[0].face_0_endpoints,
        [[0.0, f64::from_bits(0x3fef_ffff_ffff_ffc0)], [3.0, 0.0]]
    );
    assert_eq!(
        endpoints[0].face_1_endpoints,
        [[-0.232, 1.0], [-0.866, 1.0]]
    );
}
