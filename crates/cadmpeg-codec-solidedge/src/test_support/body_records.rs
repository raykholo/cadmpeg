// SPDX-License-Identifier: Apache-2.0
//! Body records with a text creator.

fn counted_ids(ids: &[u32]) -> Vec<u8> {
    let mut bytes = u32::try_from(ids.len()).unwrap().to_le_bytes().to_vec();
    bytes.extend(ids.iter().flat_map(|id| id.to_le_bytes()));
    bytes
}

/// A body record that names its creator by text (§12.3).
pub(crate) fn named_creator_body_record(kind: u8, feature: u32) -> Vec<u8> {
    let mut bytes = vec![0, 0, kind, 0x9c];
    bytes.extend(0x14_u32.to_le_bytes());
    bytes.extend(11_u32.to_le_bytes());
    bytes.extend(0_u32.to_le_bytes());
    bytes.push(2);
    bytes.extend(5_u32.to_le_bytes());
    bytes.extend(b"100+1");
    bytes.extend(counted_ids(&[feature]));
    bytes.extend(6_u32.to_le_bytes());
    bytes.extend(b"Source");
    bytes.extend(1_u32.to_le_bytes());
    bytes
}

/// The record of the body `body` that a part copy made: its creator is the text
/// `creator` (§12.3).
pub(crate) fn part_copy_body_record(body: u32, creator: &str, features: &[u32]) -> Vec<u8> {
    let mut bytes = vec![1, 0, 1, 0x9c];
    bytes.extend(0x0c_u32.to_le_bytes());
    bytes.extend(body.to_le_bytes());
    bytes.extend(0_u32.to_le_bytes());
    bytes.push(2);
    bytes.extend(u32::try_from(creator.len()).unwrap().to_le_bytes());
    bytes.extend(creator.as_bytes());
    bytes.extend(counted_ids(features));
    bytes.extend(6_u32.to_le_bytes());
    bytes.extend(b"Source");
    bytes.extend(1_u32.to_le_bytes());
    bytes
}
