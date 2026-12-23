// SPDX-License-Identifier: Apache-2.0
//! The limiting vertex of another document (`docs/formats/solidedge.md` §6.2):
//! the names a `CLSID_JExtRefObject` object stores after its vertex record.

use std::collections::BTreeMap;

use cadmpeg_core::decode::View;
use cadmpeg_core::text::NonBlankString;
use cadmpeg_ir::design::names::CodecName;
use cadmpeg_ir::design::options::NativeOption;
use cadmpeg_ir::report::loss::LossNote;

use super::{key_point_extent, named, slot, Cluster, Dimension, Object, TypeTable};
use super::{SolidEdgeLossCode, DEPTH_AFTER_NAME};
use crate::layout::{external_text, external_vertex_record};

/// The class of a link to an object of another document.
pub(super) const CLASS: &str = "CLSID_JExtRefObject";
/// Bytes of one UTF-16 code unit.
const UNIT: usize = 2;
/// The native options that hold the three names, in stored order.
const KEYS: [&str; 3] = [
    "key-point-source-document",
    "key-point-source-occurrence",
    "key-point-own-occurrence",
];

/// The names of an external vertex, `None` where they do not read.
pub(super) struct Link(Option<[NonBlankString; 3]>);

/// The counted text at `at`, and the offset after it.
fn text(bytes: &[u8], at: usize) -> Option<(NonBlankString, usize)> {
    let units = View::u32_le_at(bytes, at.checked_add(external_text::UNITS)?)?;
    let start = at.checked_add(external_text::LEN)?;
    let end = start.checked_add(usize::try_from(units).ok()?.checked_mul(UNIT)?)?;
    let units = bytes
        .get(start..end)?
        .chunks_exact(UNIT)
        .map(|unit| View::u16_le_at(unit, 0))
        .collect::<Option<Vec<_>>>()?;
    Some((NonBlankString::new(String::from_utf16(&units).ok()?)?, end))
}

/// The three names after the vertex record. They end at the object end.
fn names(bytes: &[u8]) -> Option<[NonBlankString; 3]> {
    let at = crate::proxy::key_point_record(bytes)?.checked_add(external_vertex_record::LEN)?;
    let (document, at) = text(bytes, at)?;
    let (source, at) = text(bytes, at)?;
    let (own, at) = text(bytes, at)?;
    (at == bytes.len()).then_some([document, source, own])
}

/// The link of the key-point limit of a feature with `profiles` profiles.
/// `None` where the limiting vertex is not an object of [`CLASS`].
pub(super) fn read(
    cluster: &Cluster<'_>,
    types: &TypeTable,
    object: &Object<'_>,
    end: usize,
    profiles: usize,
) -> Option<Link> {
    let shift = profiles
        .checked_sub(1)?
        .checked_mul(crate::sketches::LOFT_SECTION_STRIDE)?;
    let extent = slot(object, end.checked_add(shift)?, DEPTH_AFTER_NAME).ok()?;
    let (extent, _) = named(cluster, types, extent, "key point extent").ok()?;
    let vertex = slot(&extent, 0, key_point_extent::VERTEX).ok()?;
    let (vertex, class) = named(cluster, types, vertex, "limiting vertex").ok()?;
    (class == CLASS).then(|| Link(names(vertex.bytes)))
}

impl Link {
    /// The note that names the assumption and the severed link.
    pub(super) fn loss(&self, feature: u32) -> LossNote {
        let names = if self.0.is_some() {
            "the native options of the feature name its source document"
        } else {
            "the name of its source document does not read"
        };
        SolidEdgeLossCode::FeatureExternalVertexAssumed.note(format!(
            "feature object {feature:#x}: the key point is a vertex of another document; the \
             stored point is assumed to be its position, and an edit of that document does not \
             move the limit; {names}"
        ))
    }

    pub(super) fn options(self) -> BTreeMap<CodecName, NativeOption> {
        KEYS.into_iter()
            .zip(self.0.into_iter().flatten())
            .filter_map(|(key, name)| {
                Some((
                    CodecName::new(&cadmpeg_ir::codec_id!("solidedge"), key)?,
                    NativeOption::Text(Dimension::Literal(name)),
                ))
            })
            .collect()
    }
}
