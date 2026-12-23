// SPDX-License-Identifier: Apache-2.0
//! Trajectory sweeps and blends, which the feature form of a section-sweep
//! row selects and the recipe name of a feature name record confirms.

use super::super::operation::{Blend, Operation, Sweep};
use super::super::sketch_ids::model_sketch_id;
use super::super::sketch_transfer::recipe::feature_section_sweep_semantics_conflict;
use super::super::source_carriers::SourceUnitCarriers;
use super::super::uniqueness::{exactly_one, unique_feature_profile_ref};
use super::draft::section_sweep_boolean_operation;
use crate::container::ContainerScan;
use crate::feature::definitions::FeatureDefinition;
use crate::feature::entity::FeatureEntityTable;
use crate::feature::operations::{CurveChainReference, FeatureNameRecord};
use crate::feature::rows::{unanimous_form, BLEND_FORM, TRAJECTORY_SWEEP_FORM};
use crate::feature::schema::SchemaClass;

/// The recipe name of a trajectory sweep protrusion or cut.
const TRAJECTORY_SWEEP_RECIPE: &[u8] = b"featvarswp";
/// The recipe name of a blend protrusion. No blend cut recipe name is known.
const BLEND_PROTRUSION_RECIPE: &[u8] = b"protblend";

/// The sections of a blend whose stored order does not change its solid.
const BLEND_SECTIONS: usize = 2;

/// The reference type of a curve chain in a model reference list.
const CURVE_CHAIN_REFERENCE: u32 = 3;

/// Whether the name records of the feature state its form: `Some(true)` when
/// every record states `recipe` under the class of the rows, `Some(false)` when
/// the feature has no record, and `None` when a record states another recipe or
/// class.
fn name_record_witness(
    records: &[FeatureNameRecord],
    feature_id: u32,
    class: SchemaClass,
    recipe: Option<&[u8]>,
) -> Option<bool> {
    let mut witnessed = false;
    for record in records
        .iter()
        .filter(|record| record.feature_id == feature_id)
    {
        if record.schema != class || Some(record.recipe_name.as_slice()) != recipe {
            return None;
        }
        witnessed = true;
    }
    Some(witnessed)
}

/// The sections that definitions owned by the feature state, in stored order.
fn owned_sections(definitions: &[FeatureDefinition], feature_id: u32) -> Vec<&FeatureDefinition> {
    let mut owned = definitions
        .iter()
        .filter(|definition| definition.identity.owner_feature_id() == Some(feature_id))
        .collect::<Vec<_>>();
    owned.sort_by_key(|definition| definition.offset);
    owned
}

/// The sections of a blend: the feature owns exactly two section definitions,
/// and each of them resolves. A blend with more sections is not cut to two.
fn blend_sections<T>(
    definitions: &[FeatureDefinition],
    feature_id: u32,
    resolve: impl Fn(&FeatureDefinition) -> Option<T>,
) -> Option<Vec<T>> {
    let owned = owned_sections(definitions, feature_id);
    if owned.len() != BLEND_SECTIONS {
        return None;
    }
    owned.into_iter().map(resolve).collect()
}

/// The section that the one curve chain of the sweep's reference list names.
///
/// The list states the curves that the sweep refers to and the name of their
/// sketch. It does not state their role, so the caller reports an inference.
fn path_section<'a>(
    references: &[CurveChainReference],
    definitions: &'a [FeatureDefinition],
    feature_id: u32,
) -> Option<&'a FeatureDefinition> {
    let chain = exactly_one(references.iter().filter(|chain| {
        chain.referencing_feature_id == feature_id
            && chain.feature_id != feature_id
            && chain.reference_type == CURVE_CHAIN_REFERENCE
    }))?;
    exactly_one(definitions.iter().filter(|definition| {
        definition.identity.owner_feature_id() != Some(feature_id)
            && definition.section_name() == Some(chain.name_bytes.as_slice())
    }))
}

/// The generated-table class of the cap face at the start of a sweep or blend.
const START_CAP_CLASS: u32 = 204;
/// The generated-table class of the cap face at its end.
const END_CAP_CLASS: u32 = 203;

/// `Some(true)` where the one generated-entity table of `feature` names a cap
/// face at both ends. A protrusion or cut with both caps closes a volume; one
/// cap or none does not say what the result is. A surface sweep or blend can be
/// capped too, but its root class is not a protrusion or cut, so it does not
/// reach this rule.
fn capped_solid(tables: &[FeatureEntityTable], feature: u32) -> Option<bool> {
    let table = exactly_one(tables.iter().filter(|table| table.feature_id == feature))?;
    let has = |class| table.entries.iter().any(|entry| entry.class_id() == class);
    (has(START_CAP_CLASS) && has(END_CAP_CLASS)).then_some(true)
}

/// The sweep or blend of a protrusion or cut whose rows state its form.
pub(super) fn path_sweep_operation(
    scan: &ContainerScan,
    source_carriers: &SourceUnitCarriers,
    feature_id: u32,
    schema_class: Option<SchemaClass>,
) -> Option<Operation> {
    let class = schema_class?;
    let kind = match class {
        SchemaClass::Protrusion => "Protrusion",
        SchemaClass::Cut => "Cut",
        _ => return None,
    };
    if feature_section_sweep_semantics_conflict(scan, feature_id) {
        return None;
    }
    let records = &scan.features.name_records;
    let effect = section_sweep_boolean_operation(None, kind, false, source_carriers.prior_body());
    let solid = capped_solid(&scan.features.entity_tables, feature_id);
    match unanimous_form(&scan.features.rows, feature_id)? {
        TRAJECTORY_SWEEP_FORM => Some(Operation::Sweep(Sweep {
            profile: unique_feature_profile_ref(scan, source_carriers, feature_id),
            path: path_section(
                &scan.features.curve_chain_references,
                &scan.features.definitions,
                feature_id,
            )
            .and_then(|definition| model_sketch_id(scan, definition))
            .filter(|sketch| source_carriers.section(sketch).is_some()),
            effect,
            solid,
            witnessed: name_record_witness(
                records,
                feature_id,
                class,
                Some(TRAJECTORY_SWEEP_RECIPE),
            )?,
        })),
        BLEND_FORM => {
            let recipe = (class == SchemaClass::Protrusion).then_some(BLEND_PROTRUSION_RECIPE);
            let witnessed = name_record_witness(records, feature_id, class, recipe)?;
            let sections = blend_sections(&scan.features.definitions, feature_id, |definition| {
                model_sketch_id(scan, definition)
                    .filter(|sketch| source_carriers.section(sketch).is_some())
            })?;
            Some(Operation::Blend(Blend {
                sections,
                effect,
                solid,
                witnessed,
            }))
        }
        _ => None,
    }
}

#[cfg(test)]
mod tests {
    use std::collections::BTreeSet;

    use super::{blend_sections, capped_solid, name_record_witness, path_section};
    use crate::feature::definitions::{DefinitionIdentity, FeatureDefinition};
    use crate::feature::entity::{
        EntryPayload, FeatureEntityTable, FeatureEntityTableEntry, PlainClass,
    };
    use crate::feature::operations::{CurveChainReference, FeatureNameRecord};
    use crate::feature::schema::SchemaClass;

    fn definition(id: u32, owner: u32, name: &str) -> FeatureDefinition {
        let mut body = b"gsec_ptr\0\xe0\x0aname\0".to_vec();
        body.extend_from_slice(name.as_bytes());
        body.push(0);
        FeatureDefinition {
            identity: DefinitionIdentity::Parsed {
                schema_id: std::num::NonZeroU32::new(id),
                owner_feature_id: Some(owner),
            },
            body,
            parameter_frames: Vec::new(),
            outlines: Vec::new(),
            variables: None,
            segments: None,
            trim_entities: None,
            trim_vertices: None,
            order_table: None,
            section_3d: None,
            dimensions: None,
            relations: None,
            saved_section: None,
            offset: 0,
        }
    }

    fn chain(referencing_feature_id: u32, name: &str) -> CurveChainReference {
        CurveChainReference {
            referencing_feature_id,
            feature_id: 3,
            reference_type: 3,
            name_bytes: name.as_bytes().to_vec(),
            member_ids: vec![11, 12],
            offset: 0,
        }
    }

    fn record(schema: SchemaClass, recipe: &[u8]) -> FeatureNameRecord {
        FeatureNameRecord {
            feature_id: 7,
            schema,
            parent: 1,
            recipe_name: recipe.to_vec(),
            offset: 0,
        }
    }

    fn caps(feature: u32, classes: &[u32]) -> FeatureEntityTable {
        let entries = classes
            .iter()
            .zip(1..)
            .map(|(&class, entity_id)| FeatureEntityTableEntry {
                entity_id,
                payload: PlainClass::new(class)
                    .map_or(EntryPayload::Source { entity: None }, |class| {
                        EntryPayload::Plain { class }
                    }),
                prefixed: false,
                offset: 0,
                end_offset: 0,
            })
            .collect();
        FeatureEntityTable::new(feature, 29, entries, &BTreeSet::new(), 0)
    }

    #[test]
    fn a_cap_at_both_ends_states_a_solid() {
        assert_eq!(capped_solid(&[caps(7, &[204, 200, 203])], 7), Some(true));
        for classes in [&[204, 200][..], &[203, 200], &[200, 200], &[]] {
            assert_eq!(capped_solid(&[caps(7, classes)], 7), None);
        }
        assert_eq!(capped_solid(&[caps(8, &[204, 203])], 7), None);
        assert_eq!(capped_solid(&[caps(7, &[204]), caps(8, &[203])], 7), None);
        assert_eq!(capped_solid(&[], 7), None);
    }

    #[test]
    fn a_name_record_witnesses_refuses_or_is_absent() {
        let sweep = record(SchemaClass::Protrusion, b"featvarswp");
        let witness = |records: &[FeatureNameRecord]| {
            name_record_witness(records, 7, SchemaClass::Protrusion, Some(b"featvarswp"))
        };
        assert_eq!(witness(&[]), Some(false));
        assert_eq!(witness(&[sweep.clone(), sweep.clone()]), Some(true));
        for other in [
            record(SchemaClass::Protrusion, b"protblend"),
            record(SchemaClass::Protrusion, b"protextrude"),
            record(SchemaClass::Protrusion, b"unknownrecipe"),
            record(SchemaClass::Cut, b"featvarswp"),
        ] {
            assert_eq!(witness(std::slice::from_ref(&other)), None, "{other:?}");
            assert_eq!(witness(&[sweep.clone(), other]), None);
        }
        // No recipe name is known for this form, so any record refuses it.
        assert_eq!(
            name_record_witness(&[sweep], 7, SchemaClass::Protrusion, None),
            None
        );
    }

    #[test]
    fn a_blend_needs_exactly_two_owned_sections_that_both_resolve() {
        let definitions = [
            definition(1, 7, "First"),
            definition(2, 7, "Second"),
            definition(3, 7, "Third"),
        ];
        let id = |definition: &FeatureDefinition| Some(definition.identity.id());
        let two = blend_sections(definitions.get(..2).expect("two"), 7, id);
        assert_eq!(two, Some(vec![1, 2]));
        // A third section that does not resolve still counts.
        let resolved =
            |definition: &FeatureDefinition| id(definition).filter(|identifier| *identifier < 3);
        assert_eq!(blend_sections(&definitions, 7, resolved), None);
        assert_eq!(
            blend_sections(definitions.get(1..).expect("two"), 7, resolved),
            None
        );
    }

    #[test]
    fn one_chain_names_the_path_section() {
        let definitions = [definition(1, 3, "Path"), definition(2, 7, "Profile")];
        let path = path_section(&[chain(7, "Path")], &definitions, 7).expect("path");
        assert_eq!(path.identity.id(), 1);
    }

    #[test]
    fn a_path_needs_one_chain_and_one_section_of_its_name() {
        let definitions = [definition(1, 3, "Path")];
        assert!(path_section(&[], &definitions, 7).is_none());
        assert!(path_section(&[chain(8, "Path")], &definitions, 7).is_none());
        assert!(path_section(&[chain(7, "Path"), chain(7, "Path")], &definitions, 7).is_none());
        assert!(path_section(&[chain(7, "Other")], &definitions, 7).is_none());
        let repeated = [definition(1, 3, "Path"), definition(2, 4, "Path")];
        assert!(path_section(&[chain(7, "Path")], &repeated, 7).is_none());
    }
}
