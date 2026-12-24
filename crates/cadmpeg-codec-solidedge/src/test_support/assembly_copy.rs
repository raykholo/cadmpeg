// SPDX-License-Identifier: Apache-2.0
//! Synthetic assembly copy definitions (`docs/formats/solidedge.md` §9.16).

/// The name and links of an assembly copy definition (§9.16).
pub(crate) fn assembly_copy_body(name: &str, reference: u32, plane: u32) -> Vec<u8> {
    let units: Vec<_> = name.encode_utf16().collect();
    let mut body = vec![0; 4];
    body.extend_from_slice(&u32::try_from(units.len()).unwrap().to_le_bytes());
    for unit in units {
        body.extend_from_slice(&unit.to_le_bytes());
    }
    body.extend_from_slice(&2_u32.to_le_bytes());
    body.extend_from_slice(&reference.to_le_bytes());
    body.extend_from_slice(&plane.to_le_bytes());
    body
}
