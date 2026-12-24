// SPDX-License-Identifier: Apache-2.0
//! Synthetic part owners and their body records (`docs/formats/solidedge.md` §12.3).

/// One body record of a `CLSID_JMPartOwner` object (§12.3).
pub(crate) fn body_record(
    kind: u8,
    form: u32,
    creator: u32,
    features: &[u32],
    name: &str,
) -> Vec<u8> {
    let mut bytes = vec![1, 0, kind, 0x84];
    bytes.extend(form.to_le_bytes());
    if form & 0x8000_0000 != 0 {
        bytes.extend([0; 8]);
    }
    bytes.extend(1_u32.to_le_bytes());
    bytes.extend(0_u32.to_le_bytes());
    bytes.push(1);
    bytes.extend(creator.to_le_bytes());
    bytes.extend(u32::try_from(features.len()).unwrap().to_le_bytes());
    for feature in features {
        bytes.extend(feature.to_le_bytes());
    }
    if form & 1 == 0 {
        bytes.extend(1_u32.to_le_bytes());
    } else {
        bytes.extend(
            u32::try_from(name.encode_utf16().count())
                .unwrap()
                .to_le_bytes(),
        );
        for unit in name.encode_utf16() {
            bytes.extend(unit.to_le_bytes());
        }
        bytes.extend(1_u32.to_le_bytes());
    }
    bytes
}

/// A `CLSID_JMPartOwner` object, frame included, with `entries` table entries,
/// at least one (§12.3).
pub(crate) fn part_owner_bodies(entries: u32, records: &[Vec<u8>]) -> Vec<u8> {
    let count = usize::try_from(entries).unwrap();
    let mut bytes = vec![0; 59 + count.div_ceil(8) + 16 * count + 399];
    bytes[33..37].copy_from_slice(&entries.to_le_bytes());
    bytes.extend(u32::try_from(records.len()).unwrap().to_le_bytes());
    for record in records {
        bytes.extend(record);
    }
    bytes.extend(15_u32.to_le_bytes());
    bytes
}

/// A body record of an older part owner (§12.3).
pub(crate) fn older_body_record(kind: u8, creator: u32, features: &[u32]) -> Vec<u8> {
    let mut bytes = vec![1, 0, kind, if kind == 1 { 0x06 } else { 0x05 }];
    bytes.extend(creator.to_le_bytes());
    bytes.extend(0_u32.to_le_bytes());
    bytes.push(1);
    bytes.extend(creator.to_le_bytes());
    if kind == 1 {
        bytes.extend([1_u32, 1].iter().flat_map(|word| word.to_le_bytes()));
    }
    bytes.extend(u32::try_from(features.len()).unwrap().to_le_bytes());
    bytes.extend(features.iter().flat_map(|id| id.to_le_bytes()));
    bytes
}

/// An older part owner, frame included, with `entries` table entries, at least
/// one, and data after its body records (§12.3).
pub(crate) fn older_part_owner_bodies(entries: u32, records: &[Vec<u8>]) -> Vec<u8> {
    let count = usize::try_from(entries).unwrap();
    let mut bytes = vec![0; 59 + count.div_ceil(8) + 16 * count + 399];
    bytes[33..37].copy_from_slice(&entries.to_le_bytes());
    bytes.extend([1, 0, 1, 0, 0, 0, 0, 0, 0, 0, 0]);
    for record in records {
        bytes.extend(record);
    }
    bytes.extend(15_u32.to_le_bytes());
    bytes.extend([0; 7]);
    bytes
}

/// An older part owner, frame included, that ends without body records (§12.3).
pub(crate) fn older_owner_without_records() -> Vec<u8> {
    let name = b"JMPartOwnerTransFunction\0";
    let mut bytes = vec![0; 96];
    bytes.extend(u32::try_from(name.len()).unwrap().to_le_bytes());
    bytes.extend(name);
    bytes.extend(2_u32.to_le_bytes());
    bytes.extend([0; 64]);
    bytes
}
