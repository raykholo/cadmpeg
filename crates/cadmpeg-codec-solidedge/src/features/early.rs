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
                let kind = counted_function(object.bytes).map_or_else(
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

fn counted_function(bytes: &[u8]) -> Option<String> {
    let limit = bytes.len().checked_sub(4)?;
    for at in crate::layout::object_frame::LEN..limit {
        let count = usize::try_from(View::u32_le_at(bytes, at)?).ok()?;
        let start = at.checked_add(4)?;
        let Some(end) = start.checked_add(count) else {
            continue;
        };
        let Some(raw) = bytes.get(start..end) else {
            continue;
        };
        let name = raw.strip_suffix(&[0]).unwrap_or(raw);
        if name.starts_with(b"JM")
            && name.iter().all(u8::is_ascii_alphanumeric)
            && (name.windows(8).any(|part| part == b"Function") || name.ends_with(b"Func"))
        {
            return String::from_utf8(name.to_vec()).ok();
        }
    }
    None
}

#[cfg(test)]
mod tests;
