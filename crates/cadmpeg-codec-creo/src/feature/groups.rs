// SPDX-License-Identifier: Apache-2.0
//! Copy groups of the `MdlStatus` creation events and the operands of a
//! mirrored copy.

use std::collections::{BTreeMap, BTreeSet};

use crate::psb::{complete_compact_int, token};

/// Instruction type that names the mirror plane of a copy.
const MIRROR_PLANE_INSTRUCTION: u32 = 98;
/// Instruction type that names the source feature of a copy.
const COPY_SOURCE_INSTRUCTION: u32 = 909;

/// The bytes of a feature or icon name with its terminator.
const NAME_MAX_BYTES: usize = 96;

/// What the header of a copy group states about how it places its copies.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub(crate) enum CopyGroupKind {
    Mirror,
    Pattern,
}

/// One copy group: its header feature and the features that name it.
#[derive(Debug, Clone, PartialEq, Eq)]
pub(crate) struct CopyGroup {
    pub(crate) header_id: u32,
    pub(crate) kind: CopyGroupKind,
    pub(crate) copy_ids: BTreeSet<u32>,
}

/// One `created_features` row, the fields that state group membership.
struct CreatedFeature<'a> {
    feature_id: u32,
    group_header_id: Option<u32>,
    is_header: bool,
    icon: &'a [u8],
}

fn nullable(data: &[u8], offset: usize) -> Option<(Option<u32>, usize)> {
    if data.get(offset) == Some(&0xf6) {
        return Some((None, offset.checked_add(1)?));
    }
    complete_compact_int(data, offset).map(|(value, next)| (Some(value), next))
}

fn text(data: &[u8], offset: usize) -> Option<(&[u8], usize)> {
    let rest = data.get(offset..)?;
    let length = rest
        .iter()
        .take(NAME_MAX_BYTES)
        .position(|&byte| byte == 0)?;
    let value = rest.get(..length)?;
    (!value.is_empty() && value.iter().all(|byte| !byte.is_ascii_control()))
        .then_some((value, offset.checked_add(length)?.checked_add(1)?))
}

/// Read `feat_id ft_type comp_type prev_feat_id feat_name
/// pat_group_header_id is_header icon_name` at `offset`.
fn created_feature(data: &[u8], offset: usize) -> Option<CreatedFeature<'_>> {
    let (feature_id, offset) = complete_compact_int(data, offset)?;
    let (_, offset) = complete_compact_int(data, offset)?;
    (data.get(offset) == Some(&0xf6)).then_some(())?;
    let (_, offset) = nullable(data, offset.checked_add(1)?)?;
    let (_, offset) = text(data, offset)?;
    let (group_header_id, offset) = nullable(data, offset)?;
    let is_header = match data.get(offset)? {
        0 => false,
        1 => true,
        _ => return None,
    };
    let (icon, end) = text(data, offset.checked_add(1)?)?;
    let closed = matches!(data.get(end), Some(&(0xf1 | 0xf3 | token::COMPOUND_CLOSE)));
    (icon.iter().all(u8::is_ascii_lowercase) && closed).then_some(CreatedFeature {
        feature_id,
        group_header_id,
        is_header,
        icon,
    })
}

/// The mirror and pattern groups of one `MdlStatus` payload. A row starts after
/// a compound close or after the class reference of the first array element.
pub(crate) fn copy_groups(payload: &[u8]) -> Vec<CopyGroup> {
    let rows = (1..payload.len())
        .filter(|&offset| {
            payload.get(offset - 1) == Some(&token::COMPOUND_CLOSE)
                || offset.checked_sub(2).and_then(|start| payload.get(start))
                    == Some(&token::ENTITY_REF)
        })
        .filter_map(|offset| created_feature(payload, offset))
        .collect::<Vec<_>>();
    let mut groups = BTreeMap::new();
    for row in rows.iter().filter(|row| row.is_header) {
        let kind = match row.icon {
            b"mirrorgeom" => CopyGroupKind::Mirror,
            b"pattern" => CopyGroupKind::Pattern,
            _ => continue,
        };
        groups.insert(
            row.feature_id,
            CopyGroup {
                header_id: row.feature_id,
                kind,
                copy_ids: BTreeSet::new(),
            },
        );
    }
    for row in rows.iter().filter(|row| !row.is_header) {
        if let Some(group) = row.group_header_id.and_then(|id| groups.get_mut(&id)) {
            group.copy_ids.insert(row.feature_id);
        }
    }
    groups.into_values().collect()
}

/// The one geometry operand that the instruction rows of `kind` name, in the
/// form `e3 <kind> 18 f6 f6 <operand> f6`: zero offset, no dimension, no
/// reference and no second operand.
fn instruction_operand(body: &[u8], kind: u32) -> Option<u32> {
    let operands = (0..body.len())
        .filter_map(|offset| {
            (body.get(offset) == Some(&token::COMPOUND_CLOSE)).then_some(())?;
            let (found, next) = complete_compact_int(body, offset.checked_add(1)?)?;
            (found == kind).then_some(())?;
            let end = next.checked_add(3)?;
            (body.get(next..end) == Some(&[0x18, 0xf6, 0xf6])).then_some(())?;
            let (operand, next) = complete_compact_int(body, end)?;
            (body.get(next) == Some(&0xf6)).then_some(operand)
        })
        .collect::<BTreeSet<_>>();
    let mut operands = operands.into_iter();
    let operand = operands.next()?;
    operands.next().is_none().then_some(operand)
}

/// The source feature and the mirror plane geometry that the instruction rows
/// of one copy record name.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub(crate) struct MirrorOperands {
    pub(crate) source_id: u32,
    pub(crate) plane_id: u32,
}

/// The `FeatDefs` record of one feature that a copy group made.
#[derive(Debug, Clone, PartialEq, Eq)]
pub(crate) struct CopyRecord {
    pub(crate) feature_id: u32,
    pub(crate) header_id: u32,
    pub(crate) mirror: Option<MirrorOperands>,
}

fn mirror_operands(body: &[u8]) -> Option<MirrorOperands> {
    Some(MirrorOperands {
        source_id: instruction_operand(body, COPY_SOURCE_INSTRUCTION)?,
        plane_id: instruction_operand(body, MIRROR_PLANE_INSTRUCTION)?,
    })
}

/// The offset after `label` at `offset`.
fn after(data: &[u8], offset: usize, label: &[u8]) -> Option<usize> {
    data.get(offset..)?
        .starts_with(label)
        .then(|| offset.checked_add(label.len()))?
}

/// Read `e3 <feature id> f6 02` at `offset`: the identifier and the offset of
/// the group information that follows.
fn feature_record(data: &[u8], offset: usize) -> Option<(u32, usize)> {
    let offset = after(data, offset, &[token::COMPOUND_CLOSE])?;
    let (feature_id, offset) = complete_compact_int(data, offset)?;
    let offset = after(data, offset, b"\xf6\x02")?;
    matches!(data.get(offset), Some(&(0xe1 | token::COMPOUND_CLOSE)))
        .then_some((feature_id, offset))
}

/// The `head_feat_id` of the labelled group information at `offset`. The null
/// form `e1` names no group.
fn group_information(data: &[u8], offset: usize) -> Option<u32> {
    let offset = after(data, offset, b"\xe3\xe0\x01id\0")?;
    let (_, offset) = nullable(data, offset)?;
    let offset = after(data, offset, b"\xe0\x01type\0")?;
    let (_, offset) = complete_compact_int(data, offset)?;
    let offset = after(data, offset, b"\xe0\x01head_feat_id\0")?;
    complete_compact_int(data, offset).map(|(header_id, _)| header_id)
}

/// The records of copied features in one `FeatDefs` payload. A record ends at
/// the next feature record, at the next template and at the next section owner
/// label. Its section can follow under a label that names the source feature.
pub(crate) fn copy_records(payload: &[u8]) -> Vec<CopyRecord> {
    let is_label = |offset| {
        after(payload, offset, b"feat_defs_")
            .or_else(|| after(payload, offset, b"\xe0\x01feat_id\0"))
            .is_some()
    };
    let bounds = (0..payload.len())
        .filter(|&offset| is_label(offset) || feature_record(payload, offset).is_some())
        .collect::<Vec<_>>();
    let ends = bounds.iter().copied().skip(1).chain([payload.len()]);
    bounds
        .iter()
        .zip(ends)
        .filter_map(|(&start, end)| {
            let (feature_id, information) = feature_record(payload, start)?;
            let header_id = group_information(payload, information)?;
            Some(CopyRecord {
                feature_id,
                header_id,
                mirror: mirror_operands(payload.get(information..end)?),
            })
        })
        .collect()
}

#[cfg(test)]
mod tests {
    use super::{copy_groups, copy_records, CopyGroup, CopyGroupKind, CopyRecord, MirrorOperands};
    use std::collections::BTreeSet;

    fn records() -> Vec<u8> {
        let mut payload =
            b"\xf7\x2d\x68\x84\x50\xf6\x43Mirror 1\0\xf6\x01mirrorgeom\0\xf1".to_vec();
        payload
            .extend_from_slice(b"\xf7\x4f\xe3\x6b\x83\x95\xf6\x68Copy\0\x68\x00protextrude\0\xf3");
        payload.extend_from_slice(b"\xf7\x2d\x5f\x84\xd0\xf6\x28Pattern 1\0\xf6\x01pattern\0\xf1");
        payload.extend_from_slice(b"\xe3\x60\x83\x8f\xf6\x43Hole\0\x5f\x00feathole\0\xe3");
        payload.extend_from_slice(b"\x61\x83\x8f\xf6\x60Hole\0\x5f\x00feathole\0\xf3");
        payload
    }

    #[test]
    fn a_copy_names_its_mirror_or_pattern_header() {
        assert_eq!(
            copy_groups(&records()),
            [
                CopyGroup {
                    header_id: 95,
                    kind: CopyGroupKind::Pattern,
                    copy_ids: BTreeSet::from([96, 97]),
                },
                CopyGroup {
                    header_id: 104,
                    kind: CopyGroupKind::Mirror,
                    copy_ids: BTreeSet::from([107]),
                },
            ]
        );
    }

    #[test]
    fn a_member_of_another_group_is_not_a_copy() {
        let payload =
            b"\xe3\x68\x01\xf6\x43Group\0\xf6\x01group\0\xf1\xe3\x6b\x01\xf6\x68Member\0\x68\x00cut\0\xf3";
        assert_eq!(copy_groups(payload), []);
    }

    /// The labelled record of `feature` in the group with header 104, up to its
    /// instruction rows.
    fn head(feature: u8) -> Vec<u8> {
        let mut head = vec![0xe3, feature];
        head.extend_from_slice(
            b"\xf6\x02\xe3\xe0\x01id\0\x00\xe0\x01type\0\x49\xe0\x01head_feat_id\0\x68\
            \xe0\x00more_info\0\xe1\xf1\xf7\x07\xe3\x0f\x18\xe5",
        );
        head
    }

    /// The row that names plane 6 and the row that names source feature 67.
    const PLANE: &[u8] = b"\xe3\x62\x18\xf6\xf6\x06\xf6\x00\x00";
    const SOURCE: &[u8] = b"\xe3\x83\x8d\x18\xf6\xf6\x43\xf6\x00\x00";

    fn record(feature_id: u32, mirror: Option<(u32, u32)>) -> CopyRecord {
        CopyRecord {
            feature_id,
            header_id: 104,
            mirror: mirror.map(|(source_id, plane_id)| MirrorOperands {
                source_id,
                plane_id,
            }),
        }
    }

    #[test]
    fn a_copy_record_names_its_header_source_and_plane() {
        // The section after the record has a label that names the source.
        let payload = [
            head(107).as_slice(),
            PLANE,
            SOURCE,
            b"\xe0\x01feat_id\0\x43\xe0\x00ref_model_info\0",
        ]
        .concat();
        assert_eq!(copy_records(&payload), [record(107, Some((67, 6)))]);
    }

    #[test]
    fn a_copy_record_takes_no_operand_of_the_next_record() {
        for next in [
            head(108).as_slice(),
            b"\xe3\x6c\xf6\x02\xe1\xe3",
            b"feat_defs_917\0",
            b"\xe0\x01feat_id\0\x6c",
        ] {
            let payload = [head(107).as_slice(), PLANE, next, PLANE, SOURCE].concat();
            assert_eq!(copy_records(&payload)[0], record(107, None), "{next:?}");
        }
        let payload = [
            head(107).as_slice(),
            PLANE,
            SOURCE,
            head(108).as_slice(),
            PLANE,
        ]
        .concat();
        assert_eq!(
            copy_records(&payload),
            [record(107, Some((67, 6))), record(108, None)]
        );
    }

    #[test]
    fn a_feature_record_without_group_information_is_no_copy() {
        let payload = [
            b"\xe3\x6b\xf6\x02\xe1\xe3\x0f\x18\xe5".as_slice(),
            PLANE,
            SOURCE,
        ]
        .concat();
        assert_eq!(copy_records(&payload), []);
        // A record that ends in its group information names no header.
        assert_eq!(copy_records(&head(107)[..24]), []);
    }

    #[test]
    fn a_second_operand_of_one_kind_leaves_the_mirror_unread() {
        let other = b"\xe3\x62\x18\xf6\xf6\x04\xf6";
        for rows in [[PLANE, other, SOURCE].concat(), PLANE.to_vec()] {
            let payload = [head(107), rows].concat();
            assert_eq!(copy_records(&payload), [record(107, None)]);
        }
    }
}
