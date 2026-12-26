// SPDX-License-Identifier: Apache-2.0
//! Trajectory sweeps and blends, which the feature form of a section-sweep row
//! selects and the recipe name of a feature name record confirms.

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

/// The sections of a blend in stored order: the feature owns exactly two section
/// definitions, and each of them resolves. A blend with more sections is not cut
/// to two.
fn blend_sections<T>(
    definitions: &[FeatureDefinition],
    feature_id: u32,
    resolve: impl Fn(&FeatureDefinition) -> Option<T>,
) -> Option<Vec<T>> {
    let mut owned = definitions
        .iter()
        .filter(|definition| definition.identity.owner_feature_id() == Some(feature_id))
        .collect::<Vec<_>>();
    owned.sort_by_key(|definition| definition.offset);
    if owned.len() != BLEND_SECTIONS {
        return None;
    }
    owned.into_iter().map(resolve).collect()
}

/// The curves of the sketch that the sweep's reference list names, in the order
/// of their run, or the sketch where a curve's row states no end points.
fn sweep_path(
    scan: &ContainerScan,
    source_carriers: &SourceUnitCarriers,
    feature_id: u32,
) -> Option<SweepPath> {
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
    Some(SweepPath { sketch, curves })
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
    let (_, [first, _]) = curves.first()?;
    let mut point = start.unwrap_or(*first);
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
    let form = unanimous_form(&scan.features.rows, feature_id)?;
    let recipe = match form {
        TRAJECTORY_SWEEP_FORM => Some(TRAJECTORY_SWEEP_RECIPE),
        BLEND_FORM => (class == SchemaClass::Protrusion).then_some(BLEND_PROTRUSION_RECIPE),
        _ => return None,
    };
    let witnessed = name_record_witness(&scan.features.name_records, feature_id, class, recipe)?;
    let effect = section_sweep_boolean_operation(None, kind, false, source_carriers.prior_body());
    let solid = capped_solid(&scan.features.entity_tables, feature_id);
    if form == BLEND_FORM {
        let sections = blend_sections(&scan.features.definitions, feature_id, |definition| {
            model_sketch_id(scan, definition)
                .filter(|sketch| source_carriers.section(sketch).is_some())
        })?;
        return Some(Operation::Blend(Blend {
            sections,
            effect,
            solid,
            witnessed,
        }));
    }
    Some(Operation::Sweep(Sweep {
        profile: unique_feature_profile_ref(scan, source_carriers, feature_id),
        path: sweep_path(scan, source_carriers, feature_id),
        effect,
        solid,
        witnessed,
    }))
}

#[cfg(test)]
mod tests {
    use super::{
        blend_sections, capped_solid, connected_run, model_sketch_id, name_record_witness,
        path_section, sweep_path,
    };
    use crate::decode::section::test_support::{carriers, section};
    use crate::feature::definitions::{
        FeatureCircleSegment, FeatureDefinition, FeatureSegmentKind, FeatureSegmentTable,
    };
    use crate::feature::entity::{EntryPayload, FeatureEntityTableEntry};
    use crate::feature::operations::{CurveChainReference, FeatureNameRecord};
    use crate::feature::schema::SchemaClass;
    use crate::feature::segment_rows::SegmentRow;
    use crate::test_support::{
        blank_definition, empty_container_scan, feature_entity_table, feature_segment, table_entry,
    };

    fn definition(id: u32, owner: u32, name: &str) -> FeatureDefinition {
        FeatureDefinition {
            body: [b"gsec_ptr\0\xe0\x0aname\0", name.as_bytes(), b"\0"].concat(),
            ..blank_definition(id, Some(owner))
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
    fn only_a_cap_at_both_ends_in_one_table_states_a_solid() {
        let table = |feature, classes: &[u32]| {
            let entries = classes.iter().zip(1..);
            let entries = entries.map(|(&class, id)| table_entry(id, class, None));
            feature_entity_table(feature, 29, entries.collect())
        };
        let both = || table(7, &[204, 200, 203]);
        assert_eq!(capped_solid(&[both()], 7), Some(true));
        for (label, tables) in [
            ("no end cap", vec![table(7, &[204, 200])]),
            ("no start cap", vec![table(7, &[203, 200])]),
            ("no cap", vec![table(7, &[200, 200])]),
            ("empty table", vec![table(7, &[])]),
            ("no table", vec![]),
            ("other feature", vec![table(8, &[204, 203])]),
            (
                "cap of another feature",
                vec![table(7, &[204]), table(8, &[203])],
            ),
            ("two tables", vec![both(), both()]),
        ] {
            assert_eq!(capped_solid(&tables, 7), None, "{label}");
        }
    }

    #[test]
    fn a_blend_needs_exactly_two_owned_sections_that_both_resolve() {
        let owned = |ids: &[u32]| {
            ids.iter()
                .map(|&id| definition(id, 7, "Section"))
                .collect::<Vec<_>>()
        };
        // Section 3 does not resolve. It still counts.
        let sections = |definitions: &[FeatureDefinition]| {
            blend_sections(definitions, 7, |definition| {
                Some(definition.identity.id()).filter(|&id| id != 3)
            })
        };
        assert_eq!(sections(&owned(&[1, 2])), Some(vec![1, 2]));
        for ids in [&[1][..], &[1, 3], &[1, 2, 3], &[1, 2, 4]] {
            assert_eq!(sections(&owned(ids)), None, "{ids:?}");
        }
        let foreign = [definition(1, 7, "Section"), definition(2, 8, "Section")];
        assert_eq!(sections(&foreign), None);
        let stored_last = FeatureDefinition {
            offset: 5,
            ..definition(1, 7, "Section")
        };
        assert_eq!(
            sections(&[stored_last, definition(2, 7, "Section")]),
            Some(vec![2, 1])
        );
    }

    fn line(external_id: u32, points: [u32; 2]) -> SegmentRow {
        SegmentRow::Ordinary(feature_segment(
            FeatureSegmentKind::Line(points),
            external_id,
            0,
        ))
    }

    /// The section entity numbers of the path that feature 7 reads from the
    /// curves 11 and 12 of feature 3, which the entities 5 and 6 draw.
    fn path(rows: Vec<SegmentRow>) -> Option<Option<Vec<String>>> {
        let curve = |entity_id, source| FeatureEntityTableEntry {
            payload: EntryPayload::SketchCurve { source },
            ..table_entry(entity_id, 0, None)
        };
        let mut scan = empty_container_scan();
        scan.features.curve_chain_references = vec![chain(7, "Path")];
        scan.features.entity_tables = vec![feature_entity_table(
            3,
            81,
            vec![curve(11, 5), curve(12, 6)],
        )];
        let source = FeatureDefinition {
            segments: Some(FeatureSegmentTable {
                declared_count: 2,
                has_elided_prototype: false,
                entity_ref: None,
                rows: rows.into_iter().collect(),
                offset: 0,
            }),
            ..definition(1, 3, "Path")
        };
        let sketch = model_sketch_id(&scan, &source).expect("sketch identity");
        scan.features.definitions.push(source);
        let carriers = carriers(section(&sketch, Vec::new(), Vec::new()));
        sweep_path(&scan, &carriers, 7).map(|path| {
            path.curves.map(|curves| {
                curves
                    .iter()
                    .filter_map(|curve| Some(curve.as_str().rsplit_once(':')?.1.to_owned()))
                    .collect()
            })
        })
    }

    #[test]
    fn a_path_is_its_curves_in_run_order_or_else_its_sketch() {
        let numbers = |ids: [&str; 2]| Some(Some(ids.map(str::to_owned).to_vec()));
        assert_eq!(
            path(vec![line(5, [1, 2]), line(6, [2, 3])]),
            numbers(["5", "6"])
        );
        assert_eq!(
            path(vec![line(5, [2, 3]), line(6, [2, 1])]),
            numbers(["5", "6"])
        );
        let circle = SegmentRow::Circle(FeatureCircleSegment {
            center_id: 9,
            radius_ref: 8,
            external_id: 6,
            offset: 0,
        });
        assert_eq!(path(vec![line(5, [1, 2]), circle]), Some(None));
    }

    #[test]
    fn curves_that_give_no_run_give_no_path() {
        let point = SegmentRow::Ordinary(feature_segment(FeatureSegmentKind::Point(4), 6, 0));
        for (label, rows) in [
            ("missing entity", vec![line(5, [1, 2])]),
            ("point entity", vec![line(5, [1, 2]), point]),
            ("gap", vec![line(5, [1, 2]), line(6, [3, 4])]),
        ] {
            assert_eq!(path(rows), None, "{label}");
        }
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
        let sketch = || definition(1, 3, "Path");
        let own = CurveChainReference {
            feature_id: 7,
            ..chain(7, "Path")
        };
        let other_type = CurveChainReference {
            reference_type: 0,
            ..chain(7, "Path")
        };
        for (label, chains, definitions, stated) in [
            ("no chain", vec![], vec![sketch()], false),
            (
                "other holder",
                vec![chain(8, "Path")],
                vec![sketch()],
                false,
            ),
            (
                "two chains",
                vec![chain(7, "Path"), chain(7, "Path")],
                vec![sketch()],
                false,
            ),
            ("own curves", vec![own], vec![sketch()], false),
            ("reference type", vec![other_type], vec![sketch()], false),
            ("other name", vec![chain(7, "Other")], vec![sketch()], false),
            (
                "section of a feature that the chain does not name",
                vec![chain(7, "Path")],
                vec![definition(1, 4, "Path")],
                true,
            ),
            (
                "chain feature with a section of another name",
                vec![chain(7, "Path")],
                vec![definition(1, 4, "Path"), definition(2, 3, "Sketch")],
                false,
            ),
            (
                "repeated name",
                vec![chain(7, "Path")],
                vec![sketch(), definition(2, 4, "Path")],
                false,
            ),
        ] {
            assert_eq!(
                path_section(&chains, &definitions, 7).is_some(),
                stated,
                "{label}"
            );
        }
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
        for (label, curves) in [
            ("gap", vec![(5, [1, 2]), (8, [3, 4])]),
            ("branch", vec![(5, [1, 2]), (9, [2, 3]), (8, [2, 4])]),
            (
                "second loop",
                vec![(5, [1, 2]), (6, [2, 1]), (8, [3, 4]), (9, [4, 3])],
            ),
        ] {
            assert_eq!(connected_run(&curves), None, "{label}");
        }
    }
}
