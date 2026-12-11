// SPDX-License-Identifier: Apache-2.0

use super::*;

#[test]
fn surface_provenance_names_the_native_carrier_class() {
    let ctx = cadmpeg_core::decode::test_support::service_decode_context();
    let out = decode_body(
        &ctx,
        &crate::test_support::parasolid::triangle_body(),
        &cadmpeg_ir::stream_name!("carrier-class"),
        false,
    )
    .unwrap();
    assert_eq!(out.surfaces.len(), 1);
    let surface = &out.surfaces[0];
    let (_, source) = out
        .annotations
        .provenance
        .iter()
        .find(|(key, _)| key.owner() == surface.id.as_str())
        .unwrap();
    assert_eq!(source.tag.as_deref(), Some("00_32"));
}
