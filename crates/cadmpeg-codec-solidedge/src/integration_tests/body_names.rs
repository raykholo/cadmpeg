// SPDX-License-Identifier: Apache-2.0
#![allow(clippy::unwrap_used)]
use super::*;
use cadmpeg_ir::design::refs::EntityRef;

#[test]
fn design_body_native_names_survive_partition_admission() {
    let partition = test_support::role_partition_with_identifier(
        "MONIKER/BODY_ID_ATTRIB",
        "SE 2026 Type86",
        Some(23.0),
    );
    let result = decode_partition(partition);
    let body = &result.ir().geometry.bodies[0];
    let names = result.ir().design.names.entries();
    assert_eq!(
        names.get(&EntityRef::Body(body.id.clone())).unwrap().native,
        Some(crate::body_names::native_name(23))
    );
}

#[test]
fn construction_body_identifiers_do_not_become_design_body_names() {
    let partition = test_support::role_partition_with_identifier(
        "MONIKER/BODY_ID_ATTRIB",
        "SE 2026 Type96",
        Some(23.0),
    );
    let result = decode_partition(partition);
    assert!(result.ir().design.names.entries().is_empty());
}
