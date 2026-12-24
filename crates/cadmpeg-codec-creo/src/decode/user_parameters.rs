// SPDX-License-Identifier: Apache-2.0
//! The parameters a user gives a part, a feature or a material, as source
//! attributes of their owner
//! ([spec §8.13](https://github.com/cadmpeg/cadmpeg/blob/main/docs/formats/creo_prt.md)).
//!
//! `LargeText` stores the parameters of each owner as a symbol set. A model
//! whose symbol sets are not read has the parameters of the `NeuPrtSld`
//! attribute list, which has no table of system parameters.

mod symbols;

use std::collections::{BTreeMap, BTreeSet};

use cadmpeg_core::decode::{u64_from_index, DecodeContext, DecodeDepth};
use cadmpeg_core::text::NonBlankString;
use cadmpeg_core::CodecError;
use cadmpeg_ir::attributes::{AttributeTarget, AttributeValue, SourceAttribute};
use cadmpeg_ir::design::ids::{FeatureId, ParameterId};
use cadmpeg_ir::design::parameter::DesignParameter;
use cadmpeg_ir::document::CadIr;
use cadmpeg_ir::ids::{AttributeId, Identity, PhysicalMaterialId};
use cadmpeg_ir::physics::PhysicalMaterial;
use cadmpeg_ir::report::loss::LossNote;
use cadmpeg_ir::scalar::FiniteReal;
use cadmpeg_ir::{AnnotationBuilder, Exactness};

use self::symbols::{Reading, Stored, SymbolSet};
use super::native::annotate;
use super::pmi::attributes::{self, Attribute, Value};
use crate::container::ContainerScan;
use crate::identity::{
    compose_checked, MODEL_FEATURE, MODEL_PHYSICAL_MATERIAL, MODEL_USER_PARAMETER,
};
use crate::loss::{CreoLossCode, NAMED_INSTANCES_PER_NOTE};

const SYMBOL_SECTION: &str = "LargeText";
const NEUTRAL_SECTION: &str = "NeuPrtSld";

/// Types of a parameter owner.
const PART_OWNER: i64 = 2;
const FEATURE_OWNER: i64 = 3;
const MATERIAL_OWNER: i64 = 17_001;

/// First letters of the names Creo gives its own parameters.
const SYSTEM_PREFIXES: [&str; 2] = ["PTC_", "PRO_MP_"];

/// The identity of the parameters that the model relations state.
const RELATION_PARAMETER: &str = "creo:relsym:parameter#";

/// Bytes of one parameter name.
// resource-cap: MAX_NAME = 2
const MAX_NAME: usize = 1024;
/// Bytes of one parameter text.
// resource-cap: MAX_TEXT = 2
const MAX_TEXT: usize = 65_536;

/// Bytes of a name that a note shows where the name is not text.
const NAMED_BYTES: usize = 64;

/// The owner of a parameter.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
enum Owner<'a> {
    Part,
    Feature(u32),
    /// The material of this name.
    Material(&'a [u8]),
    /// Creo itself: a table of system parameters.
    System,
    /// An owner of a type that is not read.
    Unread,
}

/// The unit of a stored number.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
enum StoredUnit<'a> {
    Unstated,
    Identifier(i64),
    Name(&'a [u8]),
}

/// One stored parameter.
#[derive(Debug, Clone, Copy, PartialEq)]
struct Parameter<'a> {
    /// The place of its owner in the record, and its place in the owner.
    key: (usize, usize),
    owner: Owner<'a>,
    name: &'a [u8],
    value: Stored<'a>,
    unit: StoredUnit<'a>,
    described: bool,
    offset: usize,
}

/// The parameters that one kind of note names.
#[derive(Default)]
struct Named(Vec<String>);

impl Named {
    fn charge(self, code: CreoLossCode, why: &str, losses: &mut Vec<LossNote>) {
        for names in self.0.chunks(NAMED_INSTANCES_PER_NOTE) {
            losses.push(code.note(format!("{why}: {}", names.join(", "))));
        }
    }
}

/// What the transfer does not state, or states by an assumption.
#[derive(Default)]
struct Drops {
    /// Rows with no name.
    unnamed: usize,
    system: Named,
    system_by_name: Named,
    owner: Named,
    name: Named,
    value: Named,
    description: Named,
    unit: Named,
}

impl Drops {
    fn charge(self, losses: &mut Vec<LossNote>) {
        if self.unnamed != 0 {
            losses.push(CreoLossCode::ProductParameterUnresolved.note(format!(
                "{} parameter row(s) have no name and are not stated as properties",
                self.unnamed
            )));
        }
        for (names, code, why) in [
            (
                self.system,
                CreoLossCode::ProductSystemParameterOmitted,
                "Parameters of a system table have a value and are not stated as properties",
            ),
            (
                self.system_by_name,
                CreoLossCode::ProductSystemParameterInferred,
                "Parameters of a user table are taken as system parameters by the start of their name, and are not stated as properties",
            ),
            (
                self.owner,
                CreoLossCode::ProductParameterUnresolved,
                "The document states no owner for these parameters",
            ),
            (
                self.name,
                CreoLossCode::ProductParameterUnresolved,
                "Parameter names that are not UTF-8 or are too long; the parameters are not stated",
            ),
            (
                self.value,
                CreoLossCode::ProductParameterUnresolved,
                "Parameters are stated without a value, because the stored value is not read",
            ),
            (
                self.description,
                CreoLossCode::ProductParameterUnresolved,
                "The descriptions of these parameters are not stated",
            ),
            (
                self.unit,
                CreoLossCode::ProductParameterUnitUnresolved,
                "Parameter values are the stored numbers; their units are not stated",
            ),
        ] {
            names.charge(code, why, losses);
        }
    }
}

/// States the user parameters of the model as attributes of the document, of
/// their feature or of their material, and adds to `losses` the notes for the
/// parameters that are not stated.
pub(super) fn transfer(
    ctx: &DecodeContext<'_>,
    scan: &ContainerScan<'_>,
    ir: &mut CadIr,
    annotations: &mut AnnotationBuilder,
    losses: &mut Vec<LossNote>,
) -> Result<(), CodecError> {
    let sets = super::pmi::section(scan, SYMBOL_SECTION)
        .map_or(Reading::Absent, symbols::symbol_sets);
    let (parameters, section, tag) = match &sets {
        Reading::Sets(sets) => (from_sets(sets), SYMBOL_SECTION, "symtbl"),
        Reading::Absent | Reading::Unread => {
            let rows = match super::pmi::section(scan, NEUTRAL_SECTION) {
                Some(neutral) => attributes::attributes(ctx, neutral)?.ok(),
                None => None,
            };
            if rows.is_none() && sets == Reading::Unread {
                losses.push(CreoLossCode::ProductParameterUnresolved.note(
                    "The symbol sets of the model hold a form that is not read; its parameters are not stated",
                ));
            }
            (
                from_neutral(rows.as_deref().unwrap_or_default()),
                NEUTRAL_SECTION,
                "attributes",
            )
        }
    };
    let mut drops = Drops::default();
    state(
        ctx,
        &parameters,
        (section, tag),
        ir,
        annotations,
        &mut drops,
    )?;
    drops.charge(losses);
    Ok(())
}

/// The parameters of the symbol sets. The set of the part has a null `id`. The
/// other part set, and each `alt_symtbl`, hold system parameters.
fn from_sets<'a>(sets: &[SymbolSet<'a>]) -> Vec<Parameter<'a>> {
    let mut parameters = Vec::new();
    for (place, set) in sets.iter().enumerate() {
        let owner = match (set.kind, set.id, set.name) {
            (Some(PART_OWNER), None, _) => Owner::Part,
            (Some(PART_OWNER), Some(_), _) => Owner::System,
            (Some(FEATURE_OWNER), Some(id), _) => {
                u32::try_from(id).map_or(Owner::Unread, Owner::Feature)
            }
            (Some(MATERIAL_OWNER), _, Some(name)) => Owner::Material(name),
            _ => Owner::Unread,
        };
        for (row, symbol) in set.symbols.iter().enumerate() {
            parameters.push(Parameter {
                key: (place, row),
                owner: if symbol.alternate {
                    Owner::System
                } else {
                    owner
                },
                name: symbol.name,
                value: symbol.value,
                unit: symbol
                    .unit
                    .map_or(StoredUnit::Unstated, StoredUnit::Identifier),
                described: symbol.described,
                offset: symbol.offset,
            });
        }
    }
    parameters
}

/// The parameters of the neutral attribute list. The rows of other owner types
/// are the attributes of annotations (§8.9).
fn from_neutral<'a>(rows: &[Option<Attribute<'a>>]) -> Vec<Parameter<'a>> {
    rows.iter()
        .enumerate()
        .filter_map(|(row, attribute)| {
            let attribute = attribute.as_ref()?;
            let owner = match (i64::from(attribute.owner_type?), attribute.owner) {
                (PART_OWNER, None) => Owner::Part,
                (FEATURE_OWNER, Some(id)) => Owner::Feature(id),
                (MATERIAL_OWNER, _) => Owner::Material(attribute.owner_name),
                _ => return None,
            };
            Some(Parameter {
                key: (0, row),
                owner,
                name: attribute.name,
                value: match attribute.value {
                    Value::Text(text) => Stored::Text(text),
                    Value::Real(value) => value.map_or(Stored::Unread, Stored::Real),
                    Value::Integer(value) => value.map_or(Stored::Unset, Stored::Integer),
                    Value::Logical(value) => value.map_or(Stored::Unread, Stored::Logical),
                },
                unit: if attribute.unit.is_empty() {
                    StoredUnit::Unstated
                } else {
                    StoredUnit::Name(attribute.unit)
                },
                described: false,
                offset: attribute.offset,
            })
        })
        .collect()
}

fn state(
    ctx: &DecodeContext<'_>,
    parameters: &[Parameter<'_>],
    (section, tag): (&str, &str),
    ir: &mut CadIr,
    annotations: &mut AnnotationBuilder,
    drops: &mut Drops,
) -> Result<(), CodecError> {
    let features = ir
        .design
        .features
        .iter()
        .map(|feature| &feature.id)
        .collect::<BTreeSet<_>>();
    let mut materials = BTreeMap::<&[u8], PhysicalMaterialId>::new();
    for parameter in parameters {
        if parameter.name.is_empty() {
            if parameter.owner != Owner::System {
                drops.unnamed += 1;
            }
            continue;
        }
        let Some(name) = text(parameter.name, MAX_NAME) else {
            drops.name.0.push(escaped(parameter.name));
            continue;
        };
        let target = match parameter.owner {
            Owner::System => {
                if !matches!(parameter.value, Stored::Unset | Stored::Text(b"")) {
                    drops.system.0.push(name);
                }
                continue;
            }
            // The names of a material's parameters are Creo's own, and the
            // material states them all the same.
            Owner::Material(material) => {
                let Some(id) = material_id(
                    ctx,
                    &mut ir.model.physical_materials,
                    &mut materials,
                    material,
                )? else {
                    drops.owner.0.push(name);
                    continue;
                };
                AttributeTarget::Record {
                    arena: NonBlankString::new("physical_materials")
                        .ok_or_else(|| CodecError::malformed("an arena name is blank"))?,
                    id: Identity::from(id),
                }
            }
            Owner::Part | Owner::Feature(_)
                if SYSTEM_PREFIXES
                    .iter()
                    .any(|prefix| name.starts_with(prefix)) =>
            {
                drops.system_by_name.0.push(name);
                continue;
            }
            Owner::Part => AttributeTarget::Document,
            Owner::Feature(id) => {
                // A geometry decode has no features to own an attribute.
                if ctx.depth() < DecodeDepth::Design {
                    continue;
                }
                let id = compose_checked::<FeatureId>(&MODEL_FEATURE, id)?;
                if !features.contains(&id) {
                    drops.owner.0.push(format!("{name} of {id}"));
                    continue;
                }
                AttributeTarget::Feature(id)
            }
            Owner::Unread => {
                drops.owner.0.push(name);
                continue;
            }
        };
        let relation = (parameter.owner == Owner::Part)
            .then(|| relation_parameter(&ir.design.parameters, &name))
            .flatten();
        let value = match relation {
            Some(id) => Some(AttributeValue::Parameter(id)),
            None => {
                let value = value(parameter.value);
                if value.is_none() && parameter.value != Stored::Unset {
                    drops.value.0.push(name.clone());
                }
                if let (Some(AttributeValue::Float(_) | AttributeValue::Integer(_)), Some(unit)) =
                    (&value, unit(parameter.unit))
                {
                    drops.unit.0.push(format!("{name} ({unit})"));
                }
                value
            }
        };
        if parameter.described {
            drops.description.0.push(name.clone());
        }
        let (owner, row) = parameter.key;
        let id = compose_checked::<AttributeId>(
            &MODEL_USER_PARAMETER,
            format_args!("{owner}:{row}"),
        )?;
        let characters = match &value {
            Some(AttributeValue::String(text)) => text.len(),
            _ => 0,
        };
        ctx.retain_bytes(
            u64_from_index(name.len().saturating_add(characters)),
            "retain Creo parameters",
        )?;
        ctx.charge_entities(1, "admit Creo parameters")?;
        annotate(
            annotations,
            &id,
            section,
            u64_from_index(parameter.offset),
            tag,
            Exactness::ByteExact,
        )?;
        ir.model.attributes.push(SourceAttribute {
            id,
            target: target.into(),
            name,
            values: vec![value],
        });
    }
    Ok(())
}

/// The record of the material `name`, which the first of its parameters adds.
fn material_id<'a>(
    ctx: &DecodeContext<'_>,
    materials: &mut Vec<PhysicalMaterial>,
    stated: &mut BTreeMap<&'a [u8], PhysicalMaterialId>,
    name: &'a [u8],
) -> Result<Option<PhysicalMaterialId>, CodecError> {
    if let Some(id) = stated.get(name) {
        return Ok(Some(id.clone()));
    }
    let Some(display) = text(name, MAX_NAME).filter(|name| !name.trim().is_empty()) else {
        return Ok(None);
    };
    ctx.charge_entities(1, "admit Creo materials")?;
    let id = compose_checked::<PhysicalMaterialId>(&MODEL_PHYSICAL_MATERIAL, stated.len())?;
    materials.push(PhysicalMaterial {
        id: id.clone(),
        name: Some(display),
        density: None,
        static_friction: None,
        dynamic_friction: None,
        restitution: None,
    });
    stated.insert(name, id.clone());
    Ok(Some(id))
}

/// The one design parameter of `name` that the model relations state.
fn relation_parameter(parameters: &[DesignParameter], name: &str) -> Option<ParameterId> {
    let mut found = parameters.iter().filter(|parameter| {
        parameter.id.as_str().starts_with(RELATION_PARAMETER)
            && parameter
                .name
                .as_ref()
                .is_some_and(|stated| stated.as_str() == name)
    });
    match (found.next(), found.next()) {
        (Some(parameter), None) => Some(parameter.id.clone()),
        _ => None,
    }
}

fn value(stored: Stored<'_>) -> Option<AttributeValue> {
    match stored {
        Stored::Unset | Stored::Unread => None,
        Stored::Text(bytes) => text(bytes, MAX_TEXT).map(AttributeValue::String),
        Stored::Real(value) => FiniteReal::new(value).map(AttributeValue::Float),
        Stored::Integer(value) => Some(AttributeValue::Integer(value)),
        Stored::Logical(value) => Some(AttributeValue::Boolean(value)),
    }
}

/// The unit of a number, as a note names it.
fn unit(stored: StoredUnit<'_>) -> Option<String> {
    match stored {
        StoredUnit::Unstated => None,
        StoredUnit::Identifier(id) => Some(format!("unit {id}")),
        StoredUnit::Name(name) => Some(escaped(name)),
    }
}

/// UTF-8 text of at most `limit` bytes. One byte `e8` can precede the text
/// (§8.9). It is not part of the text where the bytes after it are text and
/// the bytes with it are not.
fn text(bytes: &[u8], limit: usize) -> Option<String> {
    let bytes = (bytes.len() <= limit).then_some(bytes)?;
    std::str::from_utf8(bytes)
        .ok()
        .or_else(|| std::str::from_utf8(bytes.strip_prefix(b"\xe8")?).ok())
        .map(str::to_owned)
}

/// The start of `bytes` for a note.
fn escaped(bytes: &[u8]) -> String {
    bytes
        .iter()
        .take(NAMED_BYTES)
        .flat_map(|&byte| std::ascii::escape_default(byte))
        .map(char::from)
        .collect()
}

#[cfg(test)]
mod tests;
