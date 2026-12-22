// SPDX-License-Identifier: Apache-2.0
//! Trajectory sweeps and blends, which the feature form of a section-sweep
//! row selects.

use cadmpeg_ir::design::ids::SketchId;

use super::super::operation::{Blend, Operation, Sweep};
use super::super::sketch_ids::model_sketch_id;
use super::super::source_carriers::SourceUnitCarriers;
use super::super::uniqueness::unique_feature_profile_ref;
use super::draft::section_sweep_boolean_operation;
use crate::container::ContainerScan;
use crate::feature::definitions::FeatureDefinition;
use crate::feature::rows::FeatureRow;
use crate::feature::schema::SchemaClass;

const TRAJECTORY_SWEEP_FORM: u32 = 4;
const BLEND_FORM: u32 = 8;

/// The sections of a blend whose stored order does not change its solid.
const BLEND_SECTIONS: usize = 2;

/// The feature form that every row of the feature states.
fn unanimous_form(rows: &[FeatureRow], feature_id: u32) -> Option<u32> {
    let mut forms = rows
        .iter()
        .filter(|row| row.feature_id == feature_id)
        .map(FeatureRow::feature_form);
    let first = forms.next()??;
    forms.all(|form| form == Some(first)).then_some(first)
}

/// The sections that definitions owned by the feature state, in stored order.
fn owned_sections<'a>(
    definitions: &'a [FeatureDefinition],
    feature_id: u32,
) -> Vec<&'a FeatureDefinition> {
    let mut owned = definitions
        .iter()
        .filter(|definition| definition.identity.owner_feature_id() == Some(feature_id))
        .collect::<Vec<_>>();
    owned.sort_by_key(|definition| definition.offset);
    owned
}

/// The sweep or blend of a protrusion or cut whose rows state its form.
pub(super) fn path_sweep_operation(
    scan: &ContainerScan,
    source_carriers: &SourceUnitCarriers,
    feature_id: u32,
    schema_class: Option<SchemaClass>,
) -> Option<Operation> {
    let kind = match schema_class? {
        SchemaClass::Protrusion => "Protrusion",
        SchemaClass::Cut => "Cut",
        _ => return None,
    };
    let effect = section_sweep_boolean_operation(None, kind, false, source_carriers.prior_body());
    match unanimous_form(&scan.features.rows, feature_id)? {
        TRAJECTORY_SWEEP_FORM => Some(Operation::Sweep(Sweep {
            profile: unique_feature_profile_ref(scan, source_carriers, feature_id),
            effect,
            solid: None,
        })),
        BLEND_FORM => {
            let sections = owned_sections(&scan.features.definitions, feature_id)
                .into_iter()
                .filter_map(|definition| model_sketch_id(scan, definition))
                .filter(|sketch| source_carriers.section(sketch).is_some())
                .collect::<Vec<SketchId>>();
            (sections.len() == BLEND_SECTIONS).then_some(Operation::Blend(Blend {
                sections,
                effect,
                solid: None,
            }))
        }
        _ => None,
    }
}

#[cfg(test)]
mod tests {
    use super::unanimous_form;
    use crate::feature::rows::FeatureRow;
    use crate::feature::schema::SchemaClass;

    fn row(feature_id: u32, form: u8) -> FeatureRow {
        let mut body = b"\xe3\xf6\x83\x95\xe1".to_vec();
        body.push(form);
        FeatureRow {
            feature_id,
            root_schema_class: Some(SchemaClass::Protrusion),
            stream_offset: 0,
            body: body.try_into().expect("two-byte row"),
            body_offset: 100,
            offset: 99,
        }
    }

    #[test]
    fn one_form_over_every_row_is_read() {
        assert_eq!(
            unanimous_form(&[row(7, 4), row(7, 4), row(8, 8)], 7),
            Some(4)
        );
    }

    #[test]
    fn rows_that_state_two_forms_or_no_row_state_none() {
        assert_eq!(unanimous_form(&[row(7, 4), row(7, 8)], 7), None);
        assert_eq!(unanimous_form(&[row(8, 8)], 7), None);
    }
}
