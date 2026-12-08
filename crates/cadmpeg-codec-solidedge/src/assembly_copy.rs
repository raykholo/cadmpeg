// SPDX-License-Identifier: Apache-2.0
//! Native assembly copy definitions (§9.6).

use cadmpeg_core::decode::View;
use cadmpeg_ir::design::dimension::Dimension;
use cadmpeg_ir::design::feature::FeatureOperation;
use cadmpeg_ir::design::names::CodecName;
use cadmpeg_ir::design::options::{NativeOption, NativeOptions};
use cadmpeg_ir::document::CadIr;
use cadmpeg_ir::report::loss::LossNote;

use crate::layout::{assembly_copy_header as header, assembly_copy_options as options};
use crate::loss::SolidEdgeLossCode;
use crate::psm::{Cluster, TypeTable};

pub(crate) const CLASS: &str = "CLSID_JAssemblyCopyFeature";

fn integer(values: &mut NativeOptions, key: &str, value: u32) -> Option<()> {
    values.insert(
        CodecName::new(&cadmpeg_ir::codec_id!("solidedge"), key)?,
        NativeOption::Integer(Dimension::Literal(i64::from(value))),
    );
    Some(())
}

fn flag(values: &mut NativeOptions, key: &str, value: bool) -> Option<()> {
    values.insert(
        CodecName::new(&cadmpeg_ir::codec_id!("solidedge"), key)?,
        NativeOption::Bool(Dimension::Literal(value)),
    );
    Some(())
}

fn references(bytes: &[u8], at: &mut usize, key: &str, values: &mut NativeOptions) -> Option<()> {
    let count = View::u32_le_at(bytes, *at)?;
    *at = at.checked_add(4)?;
    if usize::try_from(count).ok()? > bytes.len().checked_sub(*at)? / 16 {
        return None;
    }
    for index in 0..count {
        if View::u32_le_at(bytes, *at)? != 2 {
            return None;
        }
        let length = usize::try_from(View::u32_le_at(bytes, at.checked_add(4)?)?).ok()?;
        *at = at.checked_add(8)?.checked_add(length)?;
        if View::u32_le_at(bytes, *at)? != 4 {
            return None;
        }
        *at = at.checked_add(4)?;
        integer(
            values,
            &format!("{key}-{index}"),
            View::u32_le_at(bytes, *at)?,
        )?;
        *at = at.checked_add(4)?;
    }
    Some(())
}

fn read(bytes: &[u8], values: &mut NativeOptions) -> Option<()> {
    let flags = View::u32_le_at(bytes, header::FLAGS)?;
    flag(values, "is-frozen", flags & 0x80 != 0)?;
    let count = usize::try_from(View::u32_le_at(bytes, header::NAME_COUNT)?).ok()?;
    let end = header::LEN.checked_add(count.checked_mul(2)?)?;
    let tail = bytes.get(end..)?;
    integer(
        values,
        "mirror-plane-object",
        View::u32_le_at(tail, options::PLANE)?,
    )?;
    for (key, offset) in [
        ("include-assembly-features", options::INCLUDE_FEATURES),
        ("add-new-components-on-update", options::ADD_NEW),
    ] {
        match tail.get(offset)? {
            0 => flag(values, key, false)?,
            1 => flag(values, key, true)?,
            value => integer(values, key, u32::from(*value))?,
        }
    }
    let mut at = options::EXCLUDED_COUNT;
    references(tail, &mut at, "excluded-occurrence", values)?;
    references(tail, &mut at, "seed-occurrence", values)
}

pub(crate) fn project(
    cluster: &Cluster<'_>,
    types: &TypeTable,
    ir: &mut CadIr,
    losses: &mut Vec<LossNote>,
) {
    for object in cluster
        .objects()
        .filter(|object| types.class_name(object.form, object.flags) == Some(CLASS))
    {
        let Some(feature) = ir
            .design
            .features
            .iter_mut()
            .find(|feature| feature.id == crate::features::feature_id(object.id))
        else {
            continue;
        };
        let FeatureOperation::Native { native_options, .. } = &mut feature.definition.operation
        else {
            continue;
        };
        if read(object.bytes, native_options).is_none() {
            losses.push(SolidEdgeLossCode::AssemblyCopyDefinitionUnread.note(
                "assembly copy definition is incomplete; readable native values are retained",
            ));
        }
        losses.push(SolidEdgeLossCode::AssemblyMirrorDefinitionUnread.note("assembly copy links and options are native; per-component action, local plane and remaining definition data are unread"));
    }
}

#[cfg(test)]
mod tests {
    use super::*;

    fn definition(name_count: usize) -> Vec<u8> {
        let mut bytes = vec![0; header::LEN + name_count * 2 + options::LEN + 4];
        bytes[header::NAME_COUNT..][..4]
            .copy_from_slice(&u32::try_from(name_count).expect("name count").to_le_bytes());
        let end = header::LEN + name_count * 2;
        bytes[end + options::PLANE..][..4].copy_from_slice(&37_u32.to_le_bytes());
        bytes
    }

    #[test]
    fn options_follow_the_name_and_keep_each_flag() {
        for count in [0, 1, 15, 32] {
            for frozen in [false, true] {
                for include in [false, true] {
                    for add in [false, true] {
                        let mut bytes = definition(count);
                        bytes[header::FLAGS] = if frozen { 0x80 } else { 0 };
                        let end = header::LEN + count * 2;
                        bytes[end + options::INCLUDE_FEATURES] = u8::from(include);
                        bytes[end + options::ADD_NEW] = u8::from(add);
                        let mut values = NativeOptions::new();
                        read(&bytes, &mut values).expect("copy definition");
                        let mut expected = NativeOptions::new();
                        flag(&mut expected, "is-frozen", frozen).expect("key");
                        flag(&mut expected, "include-assembly-features", include).expect("key");
                        flag(&mut expected, "add-new-components-on-update", add).expect("key");
                        integer(&mut expected, "mirror-plane-object", 37).expect("key");
                        assert_eq!(values, expected);
                    }
                }
            }
        }
    }

    #[test]
    fn truncated_definition_retains_frozen_state() {
        let mut bytes = definition(15);
        bytes.truncate(header::LEN);
        let mut values = NativeOptions::new();
        assert!(read(&bytes, &mut values).is_none());
        assert_eq!(values.len(), 1);
    }

    #[test]
    fn reference_lists_keep_exclusions_and_seeds() {
        let mut bytes = Vec::new();
        for id in [20_u32, 21] {
            for word in [1, 2, 0, 4, id] {
                bytes.extend_from_slice(&word.to_le_bytes());
            }
        }
        let mut values = NativeOptions::new();
        let mut at = 0;
        references(&bytes, &mut at, "excluded-occurrence", &mut values).expect("excluded list");
        references(&bytes, &mut at, "seed-occurrence", &mut values).expect("seed list");
        let mut expected = NativeOptions::new();
        integer(&mut expected, "excluded-occurrence-0", 20).expect("key");
        integer(&mut expected, "seed-occurrence-0", 21).expect("key");
        assert_eq!(values, expected);
        assert_eq!(at, bytes.len());
    }
}
