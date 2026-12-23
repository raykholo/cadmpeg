// SPDX-License-Identifier: Apache-2.0
//! Vertices of other documents that a key-point extent names
//! (`docs/formats/solidedge.md` §6.2): the assembly in which the pick was
//! made, the occurrence of the document that holds the vertex and the
//! occurrence of the part itself.

use cadmpeg_core::decode::{DecodeContext, View};
use cadmpeg_core::text::NonBlankString;
use cadmpeg_core::CodecError;
use cadmpeg_ir::design::dimension::Dimension;
use cadmpeg_ir::design::names::{CodecName, NativeName, NativeNameValue};
use cadmpeg_ir::design::options::{NativeOption, NativeOptions};
use cadmpeg_ir::design::selection::{
    DefinitionRef, OccurrencePath, PathStep, PickContext, StepRef,
};
use cadmpeg_ir::document::CadIr;
use cadmpeg_ir::products::{ExternalDocument, ProductDefinition, Storage};

use crate::layout::{external_reference, external_vertex_names, reverse_site};
use crate::psm::{Cluster, Object, TypeTable};

/// The class of a reference to an entity of another document.
pub(super) const REFERENCE_CLASS: &str = "CLSID_JExtRefObject";
/// The class of the object that names the assembly of a reference.
const SITE_CLASS: &str = "CLSID_JReverseSite";
/// The word before each occurrence name.
const NAME_PRESENT: u32 = 1;
/// Bytes of one `u32`.
const WORD: usize = 4;
/// Bytes of one UTF-16 code unit.
const UNIT: usize = 2;

/// The names that an external vertex reference stores.
#[derive(Debug, Clone, PartialEq, Eq)]
pub(super) struct ExternalVertex {
    /// The identifier of the site object.
    site: u32,
    /// The path of the assembly document.
    assembly: NonBlankString,
    /// The path of the document that holds the vertex.
    document: NonBlankString,
    /// The occurrence of that document in the assembly.
    target: NonBlankString,
    /// The occurrence of this part in the assembly.
    own: NonBlankString,
}

/// The names of the external vertex reference `reference`. `None` where its
/// site or one of its names does not read, or bytes follow the last name.
pub(super) fn read(
    cluster: &Cluster<'_>,
    types: &TypeTable,
    reference: &Object<'_>,
) -> Option<ExternalVertex> {
    let site = cluster.object(View::u32_le_at(reference.bytes, external_reference::SITE)?)?;
    if types.class_name(site.form, site.flags) != Some(SITE_CLASS) {
        return None;
    }
    let assembly = terminated(site.bytes.get(reverse_site::PATH..)?)?;
    let names = reference
        .bytes
        .get(crate::proxy::key_point_end(reference.bytes)?..)?;
    let (document, at) = counted(names, external_vertex_names::PATH_UNITS)?;
    let (target, at) = present(names, at)?;
    let (own, at) = present(names, at)?;
    (at == names.len()).then_some(ExternalVertex {
        site: site.id,
        assembly,
        document,
        target,
        own,
    })
}

/// The text of the UTF-16LE code units of `raw`.
fn text(raw: &[u8]) -> Option<NonBlankString> {
    let units = raw
        .chunks_exact(UNIT)
        .map(|pair| View::u16_le_at(pair, 0))
        .collect::<Option<Vec<_>>>()?;
    if units.contains(&0) {
        return None;
    }
    NonBlankString::new(String::from_utf16(&units).ok()?)
}

/// The text before the first zero code unit of `bytes`.
fn terminated(bytes: &[u8]) -> Option<NonBlankString> {
    let units = bytes
        .chunks_exact(UNIT)
        .position(|pair| pair.iter().all(|byte| *byte == 0))?;
    text(bytes.get(..units.checked_mul(UNIT)?)?)
}

/// The text whose `u32` code-unit count is at `at`, and the offset after it.
fn counted(bytes: &[u8], at: usize) -> Option<(NonBlankString, usize)> {
    let units = usize::try_from(View::u32_le_at(bytes, at)?).ok()?;
    let start = at.checked_add(WORD)?;
    let end = start.checked_add(units.checked_mul(UNIT)?)?;
    Some((text(bytes.get(start..end)?)?, end))
}

/// The counted text after the present word at `at`, and the offset after it.
fn present(bytes: &[u8], at: usize) -> Option<(NonBlankString, usize)> {
    if View::u32_le_at(bytes, at)? != NAME_PRESENT {
        return None;
    }
    counted(bytes, at.checked_add(WORD)?)
}

impl ExternalVertex {
    /// The context in which the vertex pick resolves.
    pub(super) fn context(&self) -> PickContext {
        let path = |name: &NonBlankString| {
            Some(OccurrencePath(vec![PathStep {
                occurrence: StepRef::Native(NativeName {
                    codec: cadmpeg_ir::codec_id!("solidedge"),
                    value: NativeNameValue::Text(name.clone()),
                }),
                configuration: None,
            }]))
        };
        PickContext::InContext {
            assembly: DefinitionRef {
                definition: crate::assembly::site_definition(self.site),
                configuration: None,
            },
            own: path(&self.own),
            target: path(&self.target),
        }
    }

    /// State the assembly as an external product definition, and the path of
    /// the document that holds the vertex as a native option.
    pub(super) fn state(
        self,
        ctx: &DecodeContext<'_>,
        options: &mut NativeOptions,
        ir: &mut CadIr,
    ) -> Result<(), CodecError> {
        if let Some(key) = CodecName::new(&cadmpeg_ir::codec_id!("solidedge"), "key_point_document")
        {
            options.insert(key, NativeOption::Text(Dimension::Literal(self.document)));
        }
        let definition = crate::assembly::site_definition(self.site);
        let definitions = &mut ir.model.product_definitions;
        if definitions.iter().all(|row| row.id != definition) {
            ctx.charge_entities(1, "project Solid Edge referenced assembly")?;
            definitions.push(ProductDefinition::new(
                definition,
                Storage::External(ExternalDocument {
                    path: Some(self.assembly),
                    ..ExternalDocument::default()
                }),
            ));
        }
        Ok(())
    }
}

#[cfg(test)]
mod tests;
