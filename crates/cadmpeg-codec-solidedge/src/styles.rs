// SPDX-License-Identifier: Apache-2.0
//! The style table of a document (`docs/formats/solidedge.md` §12.4).

use std::collections::BTreeMap;

use cadmpeg_core::decode::{DecodeContext, View};

use crate::layout::{
    style_manager_entry as entry, style_manager_entry_end as entry_end,
    style_manager_header as header, surface_style_object as surface,
};
use crate::psm::{Cluster, TypeTable};

/// The object classes that list the styles: of a part, of an assembly and of
/// an embedded document.
const MANAGER_CLASSES: [&str; 3] = ["StyleManager", "Style Manager", "CLSID_JStyleManager"];
/// The object classes of a surface style.
const SURFACE_CLASSES: [&str; 2] = ["JStyle3d Object", "CLSID_JStyle3d"];
/// The bit that a style word sets when it names a style.
const STYLE_BIT: u32 = 0x8000_0000;

/// The index that a style word names. `None` for the word of no style and for
/// a word without the style bit.
fn index(word: u32) -> Option<u32> {
    (word & STYLE_BIT != 0).then_some(word & !STYLE_BIT)
}

/// The material of a surface style.
#[derive(Debug, Clone, PartialEq)]
pub(crate) struct Material {
    pub(crate) index: u32,
    pub(crate) name: String,
    pub(crate) diffuse: [f32; 3],
    pub(crate) specular: [f32; 3],
    pub(crate) ambient: [f32; 3],
    pub(crate) emission: [f32; 3],
    pub(crate) shininess: f32,
    pub(crate) opacity: f32,
}

/// The styles with a material, by style index.
#[derive(Debug, Default)]
pub(crate) struct StyleTable {
    materials: BTreeMap<u32, Material>,
}

impl StyleTable {
    /// The table of the one style manager. `None` when the document does not
    /// hold one manager, or its entries do not read.
    pub(crate) fn read(
        ctx: &DecodeContext<'_>,
        cluster: &Cluster<'_>,
        types: &TypeTable,
    ) -> Option<Self> {
        let mut managers = cluster.objects().filter(|object| {
            types
                .class_name(object.form, object.flags)
                .is_some_and(|name| MANAGER_CLASSES.contains(&name))
        });
        let manager = managers.next()?;
        if managers.next().is_some() {
            return None;
        }
        let mut materials = BTreeMap::new();
        for (index, object, name) in entries(ctx, manager.bytes)? {
            let Some(style) = cluster.object(object) else {
                continue;
            };
            if !types
                .class_name(style.form, style.flags)
                .is_some_and(|name| SURFACE_CLASSES.contains(&name))
            {
                continue;
            }
            if let Some(material) = material(style.bytes, index, name) {
                if materials.insert(index, material).is_some() {
                    return None;
                }
            }
        }
        Some(Self { materials })
    }

    /// The material of the style that `word` names.
    pub(crate) fn material(&self, word: u32) -> Option<&Material> {
        self.materials.get(&index(word)?)
    }
}

/// The index, style object and name of each entry of a style manager.
fn entries(ctx: &DecodeContext<'_>, bytes: &[u8]) -> Option<Vec<(u32, u32, String)>> {
    let count = usize::try_from(View::u32_le_at(bytes, header::STYLE_COUNT)?).ok()?;
    let mut at = header::LEN;
    if count > bytes.len().checked_sub(at)? / (entry::LEN + entry_end::LEN) {
        return None;
    }
    let mut found = Vec::new();
    for _ in 0..count {
        let word = |offset: usize| View::u32_le_at(bytes, at.checked_add(offset)?);
        let units = usize::try_from(word(entry::NAME_COUNT)?).ok()?;
        let start = at.checked_add(entry::LEN)?;
        let end = start.checked_add(units.checked_mul(2)?)?;
        let name = ctx
            .utf16le_text(bytes.get(start..end)?, units, true, "Solid Edge style name")
            .ok()?;
        found.push((word(entry::INDEX)?, word(entry::OBJECT)?, name));
        at = end.checked_add(entry_end::LEN)?;
    }
    (at <= bytes.len()).then_some(found)
}

/// The material that a surface style object stores.
fn material(bytes: &[u8], index: u32, name: String) -> Option<Material> {
    if bytes.get(surface::MATERIAL) != Some(&1) {
        return None;
    }
    let real = |at: usize| View::f32_le_at(bytes, at).filter(|value| (0.0..=1.0).contains(value));
    let colour = |at: usize| Some([real(at)?, real(at + 4)?, real(at + 8)?]);
    Some(Material {
        index,
        name,
        diffuse: colour(surface::DIFFUSE)?,
        specular: colour(surface::SPECULAR)?,
        ambient: colour(surface::AMBIENT)?,
        emission: colour(surface::EMISSION)?,
        shininess: real(surface::SHININESS)?,
        opacity: real(surface::OPACITY)?,
    })
}

#[cfg(test)]
mod tests;
