// SPDX-License-Identifier: Apache-2.0
#![allow(clippy::unwrap_used)]
use super::proxy_identifier;
use crate::layout::proxy_design_body_name as layout;

fn bytes(identifier: u32) -> Vec<u8> {
    let mut bytes = vec![0; layout::LEN];
    bytes[layout::IDENTIFIER..layout::IDENTIFIER + 4].copy_from_slice(&identifier.to_le_bytes());
    bytes
}

#[test]
fn a_design_body_name_retains_its_full_identifier() {
    for id in [0, 1, 17, 40000, u32::MAX] {
        assert_eq!(proxy_identifier(&bytes(id)), Some(id));
    }
}

#[test]
fn incomplete_names_and_geometry_proxies_are_not_body_names() {
    let mut full = bytes(17);
    assert!(proxy_identifier(&full[..full.len() - 1]).is_none());
    full.extend_from_slice(&[0xce, 0x11, 0x9a, 0x5e, 8, 0, 0x36, 0x9b, 0x41, 2]);
    assert!(proxy_identifier(&full).is_none());
}
