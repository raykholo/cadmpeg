// SPDX-License-Identifier: Apache-2.0
#![allow(clippy::unwrap_used)]

use super::embassy_table;

/// An embassy table of `entries`, each with the mark `mark`.
fn table(entries: &[(u32, u32)], mark: u8) -> Vec<u8> {
    let mut bytes = vec![0; 14];
    bytes.extend(u32::try_from(entries.len()).unwrap().to_le_bytes());
    bytes.push(0);
    for (embassy, reference) in entries {
        bytes.extend(embassy.to_le_bytes());
        bytes.push(mark);
        bytes.extend(reference.to_le_bytes());
    }
    bytes.extend([0; 45]);
    bytes
}

#[test]
fn an_embassy_table_pairs_its_entries() {
    let entries = [(7, 20), (8, 21)];
    assert_eq!(embassy_table(&table(&entries, 0x10)).unwrap(), entries);
}

#[test]
fn an_object_of_another_form_is_no_embassy_table() {
    assert!(embassy_table(&table(&[(7, 20)], 0x11)).is_none());
    let mut long = table(&[(7, 20)], 0x10);
    long[14..18].copy_from_slice(&100_u32.to_le_bytes());
    assert!(embassy_table(&long).is_none());
    assert!(embassy_table(&[0; 12]).is_none());
}
