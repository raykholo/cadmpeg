// SPDX-License-Identifier: Apache-2.0
//! Trajectory sweeps and blends, which the feature form of a section-sweep
//! row selects and the recipe name of a feature name record confirms.

use super::super::act_entity::datum_curve_feature;
use super::super::act_entity::datum_curve_feature;
use super::super::build::ir_features::compose_feature_id;
use super::super::build::ir_features::compose_feature_id;
use super::super::operation::{Blend, Operation, Sweep, SweepPath};
use super::super::sketch_ids::{model_sketch_id, sketch_entity_id};
use super::super::sketch_transfer::recipe::feature_section_sweep_semantics_conflict;
use super::super::source_carriers::SourceUnitCarriers;
use super::super::uniqueness::{exactly_one, unique_feature_profile_ref};
use super::draft::section_sweep_boolean_operation;
use crate::container::ContainerScan;
use crate::feature::definitions::{FeatureDefinition, FeatureSegmentKind};
use crate::feature::entity::{sketch_curve_sources, FeatureEntityTable};
use crate::feature::operations::{CurveChainReference, FeatureNameRecord, CURVE_CHAIN_REFERENCE};
use crate::feature::rows::{unanimous_form, BLEND_FORM, TRAJECTORY_SWEEP_FORM};
use crate::feature::schema::SchemaClass;
use crate::feature::segment_rows::SegmentRow;

/// The recipe name of a trajectory sweep protrusion or cut.
const TRAJECTORY_SWEEP_RECIPE: &[u8] = b"featvarswp";
/// The recipe name of a blend protrusion. No blend cut recipe name is known.
const BLEND_PROTRUSION_RECIPE: &[u8] = b"protblend";

/// The number of sections of a blend whose order does not change its solid.
const BLEND_SECTIONS: usize = 2;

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

/// The datum curve feature that the sweep's one curve chain names, where the
/// chain's one member is the curve's spline.
fn datum_curve_path(scan: &ContainerScan, feature_id: u32) -> Option<SweepPath> {
    let chain = exactly_one(scan.features.curve_chain_references.iter().filter(|chain| {
        chain.referencing_feature_id == feature_id
            && chain.feature_id != feature_id
            && chain.reference_type == CURVE_CHAIN_REFERENCE
    }))?;
    let spline = datum_curve_feature(scan, chain.feature_id)?;
    (chain.member_ids == [spline.id]).then_some(())?;
    compose_feature_id(chain.feature_id)
        .ok()
        .map(SweepPath::DatumCurve)
}

/// The datum curve that the sweep's reference list names, or else the curves
/// of the sketch that it names, in the order of their run, or the sketch where
/// a curve's row states no end points.
fn sweep_path(
    scan: &ContainerScan,
    source_carriers: &SourceUnitCarriers,
    feature_id: u32,
) -> Option<SweepPath> {
    if let Some(path) = datum_curve_path(scan, feature_id) {
        return Some(path);
    }
    let (chain, definition) = path_section(
        &scan.features.curve_chain_references,
        &scan.features.definitions,
        feature_id,
    )?;
    let sketch = model_sketch_id(scan, definition)
        .filter(|sketch| source_carriers.section(sketch).is_some())?;
    let sources = sketch_curve_sources(
        &scan.features.entity_tables,
        chain.feature_id,
        &chain.member_ids,
    )?;
    let segments = definition.segments.as_ref()?;
    let mut ends = Vec::new();
    let mut unordered = false;
    for &source in &sources {
        match segments.rows.get(source)? {
            SegmentRow::Ordinary(segment)
                if !matches!(segment.kind, FeatureSegmentKind::Point(_)) =>
            {
                ends.push((source, segment.point_ids()));
            }
            SegmentRow::Ordinary(_) | SegmentRow::Point(_) => return None,
            _ => unordered = true,
        }
    }
    let curves = if unordered {
        None
    } else {
        Some(
            connected_run(&ends)?
                .into_iter()
                .map(|source| sketch_entity_id(&sketch, source))
                .collect::<Option<Vec<_>>>()?,
        )
    };
    Some(SweepPath::Sketch { sketch, curves })
}

/// Order curves that share end points into one open or closed run. A branch,
/// a gap, or a second loop has none.
fn connected_run(curves: &[(u32, [u32; 2])]) -> Option<Vec<u32>> {
    let degree = |point: u32| {
        curves
            .iter()
            .flat_map(|(_, ends)| ends)
            .filter(|&&end| end == point)
            .count()
    };
    let mut open_ends = 0_usize;
    let mut start = None;
    for &(_, ends) in curves {
        for point in ends {
            match degree(point) {
                1 => {
                    open_ends += 1;
                    start.get_or_insert(point);
                }
                2 => {}
                _ => return None,
            }
        }
    }
    matches!(open_ends, 0 | 2).then_some(())?;
    let mut point = match start {
        Some(point) => point,
        None => curves.first()?.1[0],
    };
    let mut unused = curves.to_vec();
    let mut run = Vec::new();
    while let Some(index) = unused.iter().position(|(_, ends)| ends.contains(&point)) {
        let (curve, [first, second]) = unused.remove(index);
        run.push(curve);
        point = if first == point { second } else { first };
    }
    unused.is_empty().then_some(run)
}

/// The section that the one curve chain of the sweep's reference list names.
///
/// The list states the curves that the sweep refers to and the name of their
/// sketch. It does not state their role, so the caller reports an inference.
fn path_section<'a>(
    references: &'a [CurveChainReference],
    definitions: &'a [FeatureDefinition],
    feature_id: u32,
) -> Option<(&'a CurveChainReference, &'a FeatureDefinition)> {
    let chain = exactly_one(references.iter().filter(|chain| {
        chain.referencing_feature_id == feature_id
            && chain.feature_id != feature_id
            && chain.reference_type == CURVE_CHAIN_REFERENCE
    }))?;
    let definition = exactly_one(definitions.iter().filter(|definition| {
        definition.identity.owner_feature_id() != Some(feature_id)
            && definition.section_name() == Some(chain.name_bytes.as_slice())
    }))?;
    // A chain feature that owns a section names that one. A section of the same
    // name that another feature owns is then not the path.
    let of_chain =
        |section: &FeatureDefinition| section.identity.owner_feature_id() == Some(chain.feature_id);
    (of_chain(definition) || !definitions.iter().any(of_chain)).then_some((chain, definition))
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
            path: sweep_path(scan, source_carriers, feature_id),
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

    use super::{
        blend_sections, capped_solid, connected_run, model_sketch_id, name_record_witness,
        path_section, sweep_path, SweepPath,
    };
    use crate::feature::definitions::{
        DefinitionIdentity, FeatureCircleSegment, FeatureDefinition, FeatureSegment,
        FeatureSegmentKind, FeatureSegmentTable,
    };
    use crate::feature::entity::{
        entry_payload, EntryPayload, FeatureEntityTable, FeatureEntityTableEntry,
    };
    use crate::feature::operations::{CurveChainReference, FeatureNameRecord};
    use crate::feature::schema::SchemaClass;
    use crate::feature::segment_rows::SegmentRow;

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

    #[test]
    fn a_chain_on_a_datum_curve_spline_is_the_path() {
        let mut scan = crate::decode::act_entity::tests::curve_scan();
        let mut reference = chain(20, "Curve");
        reference.feature_id = 8;
        reference.member_ids = vec![12];
        scan.features.curve_chain_references.push(reference);
        let carriers = crate::decode::source_carriers::SourceUnitCarriers::default();
        assert!(matches!(
            sweep_path(&scan, &carriers, 20),
            Some(SweepPath::DatumCurve(id)) if id.as_str().ends_with("#8")
        ));
        if let Some(reference) = scan.features.curve_chain_references.last_mut() {
            reference.member_ids = vec![13];
        }
        assert_eq!(sweep_path(&scan, &carriers, 20), None);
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

    fn table(feature: u32, classes: &[u32]) -> FeatureEntityTable {
        let entries = classes
            .iter()
            .zip(1..)
            .map(|(&class, entity_id)| FeatureEntityTableEntry {
                entity_id,
                payload: entry_payload(class, None, None, None),
                prefixed: false,
                offset: 0,
                end_offset: 0,
            })
            .collect();
        FeatureEntityTable::new(feature, 29, entries, &BTreeSet::new(), 0)
    }

    #[test]
    fn only_a_cap_at_both_ends_in_one_table_states_a_solid() {
        assert_eq!(capped_solid(&[table(7, &[204, 200, 203])], 7), Some(true));
        for classes in [&[204, 200][..], &[203, 200], &[200, 200], &[]] {
            assert_eq!(capped_solid(&[table(7, classes)], 7), None);
        }
        for tables in [
            vec![],
            vec![table(8, &[204, 203])],
            vec![table(7, &[204]), table(8, &[203])],
            vec![table(7, &[204, 203]), table(7, &[204, 203])],
        ] {
            assert_eq!(capped_solid(&tables, 7), None);
        }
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
    fn a_path_is_its_curves_in_run_order_or_else_its_sketch() {
        let line = |external_id, points| {
            SegmentRow::Ordinary(FeatureSegment {
                kind: FeatureSegmentKind::Line(points),
                directions: [None; 3],
                center_id: None,
                arc_orientation: None,
                vertical_horizontal: None,
                radius_ref: None,
                radius2_ref: None,
                external_id,
                body: Vec::new(),
                offset: 0,
                construction: false,
            })
        };
        let circle = SegmentRow::Circle(FeatureCircleSegment {
            center_id: 9,
            radius_ref: 8,
            external_id: 6,
            offset: 0,
            construction: false,
        });
        let curve = |entity_id, source| FeatureEntityTableEntry {
            entity_id,
            payload: EntryPayload::SketchCurve { source },
            prefixed: true,
            offset: 0,
            end_offset: 1,
        };
        let path = |rows: Vec<SegmentRow>| {
            let mut scan = crate::test_support::empty_container_scan();
            scan.features.curve_chain_references = vec![chain(7, "Path")];
            scan.features.entity_tables = vec![FeatureEntityTable::new(
                3,
                81,
                vec![curve(11, 5), curve(12, 6)],
                &std::collections::BTreeSet::new(),
                0,
            )];
            let mut source = definition(1, 3, "Path");
            source.segments = Some(FeatureSegmentTable {
                declared_count: 2,
                has_elided_prototype: false,
                entity_ref: None,
                rows: rows.into_iter().collect(),
                offset: 0,
                positional: false,
            });
            scan.features.definitions.push(source);
            let sketch =
                model_sketch_id(&scan, &scan.features.definitions[0]).expect("sketch identity");
            let carriers = crate::decode::section::test_support::carriers(
                crate::decode::section::test_support::section(&sketch, Vec::new(), Vec::new()),
            );
            sweep_path(&scan, &carriers, 7).map(|path| match path {
                SweepPath::Sketch { curves, .. } => curves,
                other => panic!("a sketch path: {other:?}"),
            })
        };
        let ordered = path(vec![line(5, [1, 2]), line(6, [2, 3])])
            .expect("path")
            .expect("ordered curves");
        assert_eq!(ordered.len(), 2);
        assert!(ordered[0].as_str().ends_with(":5"), "{ordered:?}");
        assert!(ordered[1].as_str().ends_with(":6"), "{ordered:?}");
        assert_eq!(path(vec![line(5, [1, 2]), circle]), Some(None));
        assert_eq!(path(vec![line(5, [1, 2])]), None);
    }

    #[test]
    fn one_chain_names_the_path_section() {
        let definitions = [definition(1, 3, "Path"), definition(2, 7, "Profile")];
        let chains = [chain(7, "Path")];
        let path = path_section(&chains, &definitions, 7).expect("path");
        assert_eq!(path.1.identity.id(), 1);
    }

    #[test]
    fn a_path_needs_one_chain_and_one_section_of_its_name() {
        let definitions = [definition(1, 3, "Path")];
        assert!(path_section(&[], &definitions, 7).is_none());
        assert!(path_section(&[chain(8, "Path")], &definitions, 7).is_none());
        assert!(path_section(&[chain(7, "Path"), chain(7, "Path")], &definitions, 7).is_none());
        assert!(path_section(&[chain(7, "Other")], &definitions, 7).is_none());
        let other = [definition(1, 4, "Path")];
        assert!(path_section(&[chain(7, "Path")], &other, 7).is_some());
        // The chain is of feature 3, which owns a section of another name.
        let other = [definition(1, 4, "Path"), definition(2, 3, "Sketch")];
        assert!(path_section(&[chain(7, "Path")], &other, 7).is_none());
        let repeated = [definition(1, 3, "Path"), definition(2, 4, "Path")];
        assert!(path_section(&[chain(7, "Path")], &repeated, 7).is_none());
    }

    #[test]
    fn curves_that_share_end_points_form_one_run() {
        assert_eq!(
            connected_run(&[(9, [2, 3]), (5, [1, 2]), (8, [3, 4])]),
            Some(vec![5, 9, 8])
        );
        assert_eq!(
            connected_run(&[(5, [1, 2]), (9, [2, 3]), (8, [3, 1])]),
            Some(vec![5, 9, 8])
        );
        assert_eq!(connected_run(&[(5, [1, 2]), (8, [3, 4])]), None);
        assert_eq!(
            connected_run(&[(5, [1, 2]), (9, [2, 3]), (8, [2, 4])]),
            None
        );
    }
}
