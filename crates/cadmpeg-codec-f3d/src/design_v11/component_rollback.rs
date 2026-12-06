// SPDX-License-Identifier: Apache-2.0
//! Component creation state from the Browser root occurrence map.
use crate::bytes::{take_reference, Reference};
use crate::container::ContainerScan;
use crate::loss::F3dLossCode;
use crate::metastream::{MetaStream, PrimaryRecordFrame};
use cadmpeg_core::container::ContainerRole;
use cadmpeg_core::decode::{bounded_len, View};
use cadmpeg_core::CodecError;
use cadmpeg_ir::report::loss::LossNote;
use std::collections::{BTreeMap, BTreeSet};
const GROUP: &str = "54F9ACE8-B5B8-4A6E-B582-64F629511DE4";
const STEP: &str = "2D6E13A1-BBEF-4FB3-9277-00D99F634136";
const OCCURRENCE: &str = "CE2913AA-CFE0-4F04-9102-24424ED3BCFA";
const ROOT: &str = "33F72249-4935-47EB-8282-B2C3D93546CE";
const NODE: &str = "DBD7EE26-FC31-4777-A1D2-A72EB3C65DB9";
pub(super) type Flags = BTreeMap<(String, u64), bool>;
fn typed(meta: &MetaStream, entity: u64, guid: &str) -> bool {
    meta.types.iter().any(|row| {
        row.type_guid.as_str().eq_ignore_ascii_case(guid)
            && row.entities.values().any(|id| *id == entity)
    })
}
fn frame<'a>(
    meta: &MetaStream,
    frames: &[PrimaryRecordFrame],
    bytes: &'a [u8],
    entity: u64,
) -> Option<&'a [u8]> {
    let record = frames.iter().find(|record| record.entity_id == entity)?;
    let body = bytes.get(record.start..record.member_end)?;
    meta.types
        .iter()
        .enumerate()
        .any(|(ordinal, row)| {
            row.entities.values().any(|id| *id == entity)
                && crate::metastream::indexed_header_selects(body, ordinal, entity)
        })
        .then_some(body)
}
fn local(bytes: &[u8], at: &mut usize) -> Option<u64> {
    let (target, inline) = take_reference(bytes, at)?.into_local()?;
    inline.is_none().then_some(target)
}
fn cross(bytes: &[u8], at: &mut usize) -> Option<(u32, u64)> {
    match take_reference(bytes, at)? {
        Reference::CrossSegment {
            target,
            segment,
            inline_type_guid: None,
            asset_guid: None,
        } => Some((segment, target)),
        _ => None,
    }
}
fn owner(bytes: &[u8], group: u64) -> Option<bool> {
    let mut at = crate::layout::derived_instance_relation_310_57::CARRIER_MARKER;
    local(bytes, &mut at)?;
    let separator = if *bytes.get(at)? == 1 {
        &[1, 0, 0][..]
    } else {
        &[0, 0][..]
    };
    if bytes.get(at..at + separator.len())? != separator {
        return None;
    }
    at += separator.len();
    local(bytes, &mut at)?;
    if *bytes.get(at)? != 0 {
        return None;
    }
    at += 1;
    let target = local(bytes, &mut at)?;
    (at == bytes.len()).then_some(target == group)
}
fn root_map(bytes: &[u8]) -> Option<Vec<((u32, u64), u64)>> {
    use crate::layout::browser_component_occurrence_map_prefix as layout;
    if bytes.get(layout::KEY..layout::ZERO_WORD)? != layout::KEY_VALUE {
        return None;
    }
    if View::u32_le_at(bytes, layout::ZERO_WORD)? != 0 {
        return None;
    }
    let mut at = layout::ROOT_INSTANCE;
    cross(bytes, &mut at)?;
    if at != layout::MARKER || *bytes.get(at)? != 1 {
        return None;
    }
    let count = View::u32_le_at(bytes, layout::PAIR_COUNT)?;
    at = layout::LEN;
    let count = bounded_len(u64::from(count), 26, bytes.len().checked_sub(at)?)?;
    let mut pairs = Vec::new();
    let mut keys = BTreeSet::new();
    let mut nodes = BTreeSet::new();
    for _ in 0..count {
        let key = cross(bytes, &mut at)?;
        let node = local(bytes, &mut at)?;
        if !keys.insert(key) || !nodes.insert(node) {
            return None;
        }
        pairs.push((key, node));
    }
    Some(pairs)
}
fn presence(
    meta: &MetaStream,
    frames: &[PrimaryRecordFrame],
    bytes: &[u8],
) -> Option<(BTreeSet<(u32, u64)>, BTreeSet<(u32, u64)>)> {
    let roots = frames
        .iter()
        .filter(|record| typed(meta, record.entity_id, ROOT))
        .collect::<Vec<_>>();
    let [root] = roots.as_slice() else {
        return None;
    };
    let pairs = root_map(frame(meta, frames, bytes, root.entity_id)?)?;
    let mut present = BTreeSet::new();
    let mut mapped = BTreeSet::new();
    for (key, node) in pairs {
        mapped.insert(key);
        let body = frame(meta, frames, bytes, node)?;
        if typed(meta, node, NODE) {
            let mut at = crate::layout::base_feature_browser_component_node::ROOT_INSTANCE;
            if cross(body, &mut at)? != key {
                return None;
            }
            present.insert(key);
        }
    }
    Some((mapped, present))
}
fn read_inner(scan: &ContainerScan<'_>, losses: &mut Vec<LossNote>) -> Result<Flags, CodecError> {
    let mut flags = Flags::new();
    let Some(asset) = scan.design_asset_folder() else {
        return Ok(flags);
    };
    let browsers = scan
        .entries
        .iter()
        .filter(|entry| {
            entry.name.starts_with(asset)
                && entry.name.ends_with("/MetaStream.dat")
                && entry.name.contains("/FusionBrowserSegmentType")
        })
        .collect::<Vec<_>>();
    let [browser] = browsers.as_slice() else {
        return Ok(flags);
    };
    let prefix = browser.name.strip_suffix("MetaStream.dat").unwrap();
    let meta = scan.parsed_metastream(&browser.name)?;
    let bytes = scan.entry_bytes(&format!("{prefix}BulkStream.dat"))?;
    let frames = crate::metastream::primary_record_frames(&meta, bytes.len())?;
    let Some((mapped, present)) = presence(&meta, &frames, bytes) else {
        return Ok(flags);
    };
    for entry in &scan.entries {
        if !scan.is_design_stream(entry, ContainerRole::Metastream) {
            continue;
        }
        let prefix = entry.name.strip_suffix("MetaStream.dat").unwrap();
        let bulk_name = format!("{prefix}BulkStream.dat");
        let meta = scan.parsed_metastream(&entry.name)?;
        let bytes = scan.entry_bytes(&bulk_name)?;
        let frames = crate::metastream::primary_record_frames(&meta, bytes.len())?;
        let mut header = View::over_retained(scan.entry_bytes(&entry.name)?);
        let Some(length) = header.u32_le().and_then(|n| usize::try_from(n).ok()) else {
            continue;
        };
        if header.take(length).is_none() {
            continue;
        }
        let Some(segment) = header.u32_le() else {
            continue;
        };
        if mapped.iter().any(|(key_segment, entity)| {
            *key_segment == segment && frame(&meta, &frames, bytes, *entity).is_none()
        }) {
            continue;
        }
        for group in frames
            .iter()
            .filter(|record| typed(&meta, record.entity_id, GROUP))
        {
            let Some(body) = frame(&meta, &frames, bytes, group.entity_id) else {
                continue;
            };
            let mut at = crate::layout::new_component_group_prefix::STEP_REFERENCE;
            if body.get(crate::layout::indexed_design_record_header::LEN..at) != Some(&[0; 14][..])
            {
                continue;
            }
            let Some(step) = local(body, &mut at).filter(|id| typed(&meta, *id, STEP)) else {
                continue;
            };
            let Some(body) = frame(&meta, &frames, bytes, step) else {
                continue;
            };
            let mut at = crate::layout::derived_instance_relation_310_57::CARRIER_MARKER;
            if body.get(crate::layout::indexed_design_record_header::LEN..at) != Some(&[0; 10][..])
            {
                continue;
            }
            let Some(carrier) = local(body, &mut at).filter(|id| typed(&meta, *id, OCCURRENCE))
            else {
                continue;
            };
            if frame(&meta, &frames, bytes, carrier).is_none() {
                continue;
            }
            if mapped.contains(&(segment, carrier)) && !present.contains(&(segment, carrier)) {
                continue;
            }
            match owner(body, group.entity_id) {
                Some(false) => continue,
                None => {
                    let message = format!(
                        "component creation {}: reciprocal occurrence-step owner unread; marker uses the forward occurrence join",
                        group.entity_id
                    );
                    losses.push(F3dLossCode::HistoryComponentOwnerUnread.note(message));
                }
                Some(true) => {}
            }

            flags.insert(
                (crate::ids::native_scope(&bulk_name), group.entity_id),
                !present.contains(&(segment, carrier)),
            );
        }
    }
    Ok(flags)
}
pub(super) fn read(
    scan: &ContainerScan<'_>,
    losses: &mut Vec<LossNote>,
) -> Result<Flags, CodecError> {
    match read_inner(scan, losses) {
        Ok(flags) => Ok(flags),
        Err(error @ CodecError::ResourceLimit(_)) => Err(error),
        Err(_) => Ok(Flags::new()),
    }
}

#[cfg(test)]
mod tests {
    use super::{local, owner, root_map};
    fn reference(target: u64, segment: Option<u32>) -> Vec<u8> {
        let mut out = vec![1];
        out.extend(target.to_le_bytes());
        out.push(0);
        out.push(u8::from(segment.is_some()));
        if let Some(segment) = segment {
            out.extend(segment.to_le_bytes());
        }
        out
    }
    #[test]
    fn forward_carrier_survives_an_unread_reciprocal_separator() {
        for separator in [vec![0, 0], vec![1, 0, 0], vec![0, 1, 0]] {
            let mut bytes = vec![0; 21];
            bytes.extend(reference(10, None));
            bytes.extend(&separator);
            bytes.extend(reference(11, None));
            bytes.push(0);
            bytes.extend(reference(12, None));
            let mut at = 21;
            assert_eq!(local(&bytes, &mut at), Some(10));
            if separator == [0, 1, 0] {
                assert_eq!(owner(&bytes, 12), None);
            } else {
                assert_eq!(owner(&bytes, 12), Some(true));
                assert_eq!(owner(&bytes, 13), Some(false));
            }
        }
    }
    #[test]
    fn occurrence_map_preserves_segment_keys_and_requires_a_complete_unique_run() {
        let mut bytes = vec![0; 15];
        bytes.extend(20u32.to_le_bytes());
        bytes.extend(b"PersistBrowserRootId");
        bytes.extend([0; 4]);
        bytes.extend(reference(1, Some(7)));
        bytes.push(1);
        bytes.extend(2u32.to_le_bytes());
        bytes.extend(reference(10, Some(7)));
        bytes.extend(reference(20, None));
        bytes.extend(reference(11, Some(7)));
        bytes.extend(reference(21, None));
        assert_eq!(root_map(&bytes), Some(vec![((7, 10), 20), ((7, 11), 21)]));
        assert_eq!(root_map(&bytes[..bytes.len() - 1]), None);
        let at = bytes.len() - 25;
        bytes[at..at + 8].copy_from_slice(&10u64.to_le_bytes());
        assert_eq!(root_map(&bytes), None);
    }
}
