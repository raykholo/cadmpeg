// SPDX-License-Identifier: Apache-2.0
//! The helix feature (`moHelix_c`).
#![cfg_attr(not(test), deny(clippy::arithmetic_side_effects))]

use super::{displays, f64s, feature, isblob, len_v, list, ptrs, sketch, BLOB_MARK};
use crate::carchive::reader::{bad, HelixWords, Reader, Res, V};

/// The values of the u32 word that follows the block after a helix's u32 `6`.
pub(super) const HELIX_FLAG_WORDS: [u32; 2] = [0, 1];

/// The bytes that open the table of range records a helix can carry in front of its display objects: a byte `1` and
/// u32 `2`.
pub(super) const HELIX_TABLE_MARK: [u8; 5] = [1, 2, 0, 0, 0];

/// The head of a range record of that table: u32 `8`, u32 `16` and u32 `1`.
pub(super) const HELIX_RECORD_HEAD: [u8; 12] = [8, 0, 0, 0, 16, 0, 0, 0, 1, 0, 0, 0];

pub(super) const HELIX_ZERO_RUN: usize = 200;

pub(super) fn skip_helix_zeros(reader: &mut Reader<'_>) {
    let zeros = reader.zero_run(reader.p, HELIX_ZERO_RUN);
    reader.skip(zeros);
}

/// The table of range records in front of a helix's display objects: [`HELIX_TABLE_MARK`] and records. A record is
/// [`HELIX_RECORD_HEAD`], a u32 count of `1` or `2` and that many f64. Returns the values of each record, empty where
/// the table is absent.
pub(super) fn helix_table(reader: &mut Reader<'_>) -> Res<Vec<Vec<f64>>> {
    let Some(record_at) = reader.p.checked_add(HELIX_TABLE_MARK.len()) else {
        return Ok(Vec::new());
    };
    if !reader.eq(reader.p, &HELIX_TABLE_MARK) || !reader.eq(record_at, &HELIX_RECORD_HEAD) {
        return Ok(Vec::new());
    }
    reader.skip(HELIX_TABLE_MARK.len());
    let mut records = Vec::new();
    while reader.eq(reader.p, &HELIX_RECORD_HEAD) {
        reader.skip(HELIX_RECORD_HEAD.len());
        let count = reader.u32()?;
        if !matches!(count, 1 | 2) {
            return Err(bad("helix table record"));
        }
        let mut values = Vec::with_capacity(usize::try_from(count).unwrap_or(2));
        for _ in 0..count {
            values.push(reader.f64()?);
        }
        records.push(values);
    }
    Ok(records)
}

pub(super) fn helix_flag(reader: &mut Reader<'_>) -> Res<u32> {
    let word = reader.u32()?;
    if HELIX_FLAG_WORDS.contains(&word) {
        Ok(word)
    } else {
        Err(bad("helix u32 0 or 1"))
    }
}

/// The `swVersion` from which six zero bytes, not four, follow a helix's u32 `6`.
const HELIX_SIX_ZEROS_VERSION: u32 = 5000;

/// The bytes between a helix's u32 `6` and its two flag words: zero bytes and an f64.
fn helix_flags_lead(reader: &Reader<'_>) -> usize {
    if super::ver_or(reader, u32::MAX) < HELIX_SIX_ZEROS_VERSION {
        12
    } else {
        14
    }
}

/// Skips the u16 `0` before the count of a helix's identity hops. An early file writes the count at
/// once: the feature's last word is that count then, and the first hop stands at the reader.
fn helix_hops_lead(reader: &mut Reader<'_>) -> Res<()> {
    if let Some(count_at) = reader.p.checked_sub(2).filter(|&at| {
        super::before_named_string(reader) && !reader.zeros(at, 2) && super::objat(reader, reader.p)
    }) {
        reader.p = count_at;
        return Ok(());
    }
    reader.expect_bytes(&[0, 0], "helix u16 0")
}

pub(crate) fn helix(reader: &mut Reader<'_>) -> Res<V> {
    let count = feature(reader, "moHelix_c")?;
    helix_hops_lead(reader)?;
    let found = reader.u16()?;
    ptrs(reader, usize::from(found))?;
    let mut length = 142_usize;
    for found in std::iter::once(142_usize).chain((136_usize..160).step_by(2)) {
        let Some(blob_at) = reader.p.checked_add(found) else {
            continue;
        };
        let Some(mark_at) = blob_at.checked_add(10) else {
            continue;
        };
        if isblob(reader, blob_at)? && reader.eq(mark_at, &BLOB_MARK) {
            length = found;
            break;
        }
    }
    reader.skip(length);
    sketch::blob(reader)?;
    reader.expect_bytes(&[6, 0, 0, 0], "helix u32 6")?;
    reader.skip(helix_flags_lead(reader));
    let first = reader.u32()?;
    let flag = helix_flag(reader)?;
    if flag == 0 && first > 1 {
        return Err(bad(format!("helix flags {first} {flag}")));
    }
    let pitch_at = reader
        .p
        .checked_add(size_of::<f64>())
        .ok_or(crate::carchive::reader::Stop::End(reader.p))?;
    let pitch_m = reader.pf64(pitch_at)?;
    let value = f64s(reader, 5)?;
    let number = reader.open.last().map(|(_, at)| *at);
    let number = number.and_then(|at| reader.feature_numbers.get(&at).copied());
    if let (Some(feature), true) = (number, first <= 1) {
        reader.helices.push(HelixWords {
            feature,
            along_normal: first == 1,
            clockwise: flag == 1,
            pitch_m,
        });
    }
    skip_helix_zeros(reader);
    let ranges = helix_table(reader)?;
    let records = ranges.len();
    if !ranges.is_empty() {
        reader.helix_ranges.push((number, ranges));
        skip_helix_zeros(reader);
    }
    let mut dims = Vec::new();
    displays(reader, &mut dims)?;
    reader.expect_bytes(&[0], "helix u8 0")?;
    Ok(V::map([
        ("n", count),
        ("values", list(value)),
        ("flag", V::from(flag)),
        ("table", len_v(records)?),
        ("dims", len_v(dims.len())?),
    ]))
}

#[cfg(test)]
mod tests {
    use super::{
        helix_flags_lead, helix_hops_lead, helix_table, HELIX_RECORD_HEAD, HELIX_TABLE_MARK,
    };
    use crate::test_support::carchive::{read_with, read_with_classes};

    #[test]
    fn the_hop_count_of_an_early_helix_has_no_zero_word_before_it() {
        let lead = |version: u32, bytes: &[u8]| {
            let classes = std::collections::HashMap::from([(1, "moWireEdgeIdRep_c".into())]);
            read_with_classes(bytes, classes, 9, Some(version), |reader| {
                reader.p = 2;
                helix_hops_lead(reader).ok().map(|()| reader.p)
            })
        };
        let counted = [1, 0, 1, 0x80, 7, 7, 7, 7, 7, 7];
        assert_eq!(lead(5000, &counted), Some(0));
        assert_eq!(lead(12_000, &counted), None);
        assert_eq!(lead(5000, &[1, 0, 0, 0, 1, 0, 1, 0x80, 7, 7]), Some(4));
        assert_eq!(lead(5000, &[0, 0, 1, 0x80, 7, 7, 7, 7]), None);
    }

    #[test]
    fn six_zero_bytes_stand_before_the_start_angle_from_version_5000() {
        let lead = |version| read_with(&[], version, |reader| helix_flags_lead(reader));
        assert_eq!([4400, 4700].map(|v| lead(Some(v))), [12, 12]);
        assert_eq!([5000, 6000].map(|v| lead(Some(v))), [14, 14]);
        assert_eq!(lead(None), 14);
    }

    #[test]
    fn helix_table_keeps_range_record_values() {
        let mut bytes = HELIX_TABLE_MARK.to_vec();
        bytes.extend_from_slice(&HELIX_RECORD_HEAD);
        bytes.extend_from_slice(&1_u32.to_le_bytes());
        bytes.extend_from_slice(&0.002_f64.to_le_bytes());
        bytes.extend_from_slice(&HELIX_RECORD_HEAD);
        bytes.extend_from_slice(&2_u32.to_le_bytes());
        bytes.extend_from_slice(&0.004_f64.to_le_bytes());
        bytes.extend_from_slice(&1.5_f64.to_le_bytes());
        let ranges = read_with(&bytes, None, |reader| helix_table(reader).unwrap());
        assert_eq!(ranges, vec![vec![0.002], vec![0.004, 1.5]]);
    }
}
