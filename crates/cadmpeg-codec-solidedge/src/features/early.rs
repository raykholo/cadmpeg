// SPDX-License-Identifier: Apache-2.0

use cadmpeg_core::decode::View;

use super::{Kind, Listed};
use crate::layout::early_navigator_view as layout;
use crate::psm::{Cluster, TypeTable};

pub(super) fn navigator(cluster: &Cluster<'_>, types: &TypeTable) -> Option<Vec<Listed>> {
    let found = cluster.objects().any(|object| {
        let bytes = object.bytes;
        types.class_name(object.form, object.flags) == Some("Feature Navigator View")
            && bytes.len() >= layout::LEN
            && bytes.get(layout::NAME..layout::NAME + layout::NAME_VALUE.len())
                == Some(&layout::NAME_VALUE[..])
            && View::u32_le_at(bytes, layout::NAME_COUNT) == Some(layout::NAME_VALUE.len() as u32)
            && View::u32_le_at(bytes, layout::REFERENCE_MARKER) == Some(16)
            && View::u32_le_at(bytes, layout::REFERENCE_SCOPE) == Some(0x80000000)
            && View::u32_le_at(bytes, layout::GRAPHIC_SUPPORT)
                .and_then(|id| cluster.object(id))
                .and_then(|target| types.class_name(target.form, target.flags))
                == Some("Part Graphic Support Object")
    });
    if !found {
        return None;
    }
    Some(
        cluster
            .objects()
            .filter_map(|object| {
                let class = types.class_name(object.form, object.flags)?;
                if !matches!(
                    class,
                    "PartObject" | "GrouFeatureObject" | "Construction object"
                ) {
                    return None;
                }
                let kind = counted_function(object.bytes, class).map_or_else(
                    || Kind::Other(class.to_owned()),
                    |name| Kind::Function(Some(name)),
                );
                Some(Listed {
                    object: object.id,
                    kind,
                    suppressed: None,
                })
            })
            .collect(),
    )
}

fn counted_function(bytes: &[u8], class: &str) -> Option<String> {
    use crate::layout::{
        early_construction_function as construction, early_group_function as group,
        early_part_function as part,
    };
    match class {
        "PartObject" => function_after_block(bytes, part::BLOCK_COUNT),
        "Construction object" => function_after_block(bytes, construction::BLOCK_COUNT),
        "GrouFeatureObject" => {
            (group::FIRST_COUNT..=group::LAST_COUNT).find_map(|at| function_at(bytes, at))
        }
        _ => None,
    }
}

fn function_after_block(bytes: &[u8], at: usize) -> Option<String> {
    let count = usize::try_from(View::u32_le_at(bytes, at)?).ok()?;
    function_at(bytes, at.checked_add(4)?.checked_add(count)?)
}

fn function_at(bytes: &[u8], at: usize) -> Option<String> {
    let count = usize::try_from(View::u32_le_at(bytes, at)?).ok()?;
    let start = at.checked_add(4)?;
    let raw = bytes.get(start..start.checked_add(count)?)?;
    let name = raw.strip_suffix(&[0]).unwrap_or(raw);
    if name.starts_with(b"JM")
        && name.iter().all(u8::is_ascii_alphanumeric)
        && (name.windows(8).any(|part| part == b"Function") || name.ends_with(b"Func"))
    {
        return String::from_utf8(name.to_vec()).ok();
    }
    None
}

pub(super) fn operand_span(bytes: &[u8], class: &str) -> Option<(String, usize)> {
    if class == "GrouFeatureObject" {
        use crate::layout::early_group_function as group;
        for at in group::FIRST_COUNT..=group::LAST_COUNT {
            if let Some(name) = function_at(bytes, at) {
                let count = usize::try_from(View::u32_le_at(bytes, at)?).ok()?;
                return Some((name, at.checked_add(4)?.checked_add(count)?));
            }
        }
        return None;
    }
    let at = match class {
        "PartObject" => crate::layout::early_part_function::BLOCK_COUNT,
        "Construction object" => crate::layout::early_construction_function::BLOCK_COUNT,
        _ => return None,
    };
    let block = usize::try_from(View::u32_le_at(bytes, at)?).ok()?;
    let count_at = at.checked_add(4)?.checked_add(block)?;
    let count = usize::try_from(View::u32_le_at(bytes, count_at)?).ok()?;
    let end = count_at.checked_add(4)?.checked_add(count)?;
    Some((function_at(bytes, count_at)?, end))
}

#[cfg(test)]
mod tests;
