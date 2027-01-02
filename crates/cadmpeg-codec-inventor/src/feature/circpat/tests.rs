// SPDX-License-Identifier: Apache-2.0

use std::collections::HashMap;

use cadmpeg_ir::scalar::{Angle, FiniteReal};

use super::losses;
use crate::design::ParameterValue;
use crate::feature::node::{Node, Nodes};
use crate::feature::operation::{Operation, PatternLaw};
use crate::feature::tests::{
    neutral_parameter, raw_parameter, reference, reference_list, segment, test_header,
    test_projection_index, test_property,
};
use crate::feature::{
    history, pattern, PmDcFeaturePropertyKind, PmDcFeatureReferenceFamily, PmDcPatternFamily,
    PmDcPatternFeature, PmDcPatternFeaturePayload, CIRCULAR_PATTERN_FEATURE_TYPE,
};
use crate::record_identity::{Located, RecordTypeId};
use crate::test_support::test_fixtures::parse;

fn circular(slots: Vec<crate::pmdc::PmDcReference>) -> PmDcPatternFeature {
    Located::new(
        PmDcPatternFeaturePayload {
            save_version_major: 20,
            header: test_header(),
            state: -1,
            outline_value: 0,
            properties: reference_list(&[]),
            value: 0,
            participants: reference_list(&[5]),
            family: PmDcPatternFamily::Circular,
            property_slots: slots,
            control: 0,
            extension_values: Vec::new(),
        },
        RecordTypeId::from_bytes(CIRCULAR_PATTERN_FEATURE_TYPE),
        segment(),
        20,
    )
}

fn project_with_count_word(word: u32) -> (bool, Vec<String>) {
    let (operation, losses) = project_with(word, &pattern::Operands::default());
    (operation.is_some(), losses)
}

fn project_with(word: u32, operands: &pattern::Operands) -> (Option<Operation>, Vec<String>) {
    let mut slots = vec![reference(0); 6];
    slots.extend([87, 71, 72, 86].map(reference));
    slots.push(crate::pmdc::PmDcReference::new(word, false).expect("count word"));
    let source = circular(slots);
    let properties = [
        test_property(
            86,
            PmDcFeaturePropertyKind::RdxVariable {
                name: String::new(),
                name_value: 0,
                nominal_value: 3,
                model_value: 3,
            },
        ),
        test_property(
            71,
            PmDcFeaturePropertyKind::WorkAxis {
                entity_flags: 0,
                values: Vec::new(),
                references: reference_list(&[]),
                marker: false,
                origin: [FiniteReal::ZERO; 3],
                span: [
                    FiniteReal::ZERO,
                    FiniteReal::ZERO,
                    FiniteReal::new(1.0).expect("finite"),
                ],
                state: 0,
            },
        ),
        test_property(
            85,
            PmDcFeaturePropertyKind::References {
                family: PmDcFeatureReferenceFamily::ObjectCollection,
                items: reference_list(&[96]),
            },
        ),
        test_property(
            95,
            PmDcFeaturePropertyKind::SurfaceBody {
                body: reference(97),
            },
        ),
    ];
    let raw = [raw_parameter(70), raw_parameter(60)];
    let read = [
        neutral_parameter(&raw[0], ParameterValue::Angle(Angle::HALF_TURN)),
        neutral_parameter(
            &raw[1],
            ParameterValue::Real(FiniteReal::new(3.0).expect("finite")),
        ),
    ];
    let index = test_projection_index(&properties, &raw, &read, &[], &[], &[], &[], &[]);
    let mut history = history::History::default();
    for (record, ordinal) in [(4, 2), (20, 7)] {
        history.placements.insert(
            record,
            history::HistoryPlacement {
                ordinal,
                kind: history::HistoryNodeKind::Feature,
                below_end_of_part: false,
                model_history: true,
                model_root: 0,
                holder: history::WorkGeometryHolder::User,
            },
        );
    }
    let projected = parse(&[], |ctx, _| {
        super::project(
            ctx,
            &source,
            &index,
            operands,
            &history,
            &HashMap::new(),
            &pattern::SeedContext::default(),
        )
    })
    .map(|result| result.expect("synthetic circular projection"));
    let operations = index.operations.borrow().clone();
    let nodes = [Node::feature(&source.identity, source.id(), 0, None).expect("node")];
    let losses = losses(
        std::iter::once(&source),
        Nodes {
            nodes: &nodes,
            operations: &operations,
        },
        &properties,
        &HashMap::new(),
    )
    .iter()
    .map(|note| note.code.local_code().to_owned())
    .collect();
    let operation = projected.and_then(|_| operations.get(&source.id()).cloned());
    (operation, losses)
}

#[test]
fn a_circular_count_keeps_the_parameter_that_drives_it() {
    let driver = |operands: &pattern::Operands| match project_with(0, operands).0 {
        Some(Operation::Pattern {
            law:
                PatternLaw::Circular {
                    count: 3,
                    count_parameter,
                    ..
                },
            ..
        }) => count_parameter,
        _ => panic!("circular pattern"),
    };
    assert_eq!(driver(&pattern::Operands::default()), None);
    let mut operands = pattern::Operands::default();
    let source = circular(vec![reference(0); 6]);
    operands.count_bindings.insert(
        (source.identity.segment_token.as_str().to_owned(), 86),
        Some(reference(61)),
    );
    assert_eq!(
        driver(&operands),
        Some(cadmpeg_ir::design::ids::ParameterId::compose(
            &cadmpeg_ir::identity_namespace!("inventor", "design", "parameter"),
            raw_parameter(60).identity.key().expect("identity key"),
        ))
    );
}

#[test]
fn a_pattern_with_a_matching_count_word_projects_and_charges_the_assumption() {
    let (projected, losses) = project_with_count_word(3);
    assert!(projected);
    assert_eq!(losses, ["feature.circular-pattern-count-copy-assumed"]);
}

#[test]
fn a_pattern_with_a_null_tail_word_charges_no_count_assumption() {
    let (projected, losses) = project_with_count_word(0);
    assert!(projected);
    assert!(losses.is_empty());
}

#[test]
fn a_pattern_with_a_differing_count_word_stays_native() {
    let (projected, losses) = project_with_count_word(4);
    assert!(!projected);
    assert_eq!(losses, ["feature.circular-pattern-operands-native"]);
}

#[test]
fn circular_pattern_expands_sheet_metal_parents_and_skips_consumed_contour_children() {
    use crate::feature::sheet_metal::flange::{CONTOUR_TYPE, FACE_TYPE, TYPE};
    use crate::test_support::test_fixtures::content_at;
    use cadmpeg_test_support::bytes::push_fields;

    let parent_record = |type_id: [u8; 16], ordinal: u32, children: &[u32]| {
        let mut bytes = content_at(73, 19, &[]);
        push_fields(&mut bytes, "i32:-1 u16:2 u16:0x3000");
        let count = u32::try_from(children.len()).expect("count");
        bytes.extend_from_slice(&count.to_le_bytes());
        if count != 0 {
            for value in [1_u32, 0] {
                bytes.extend_from_slice(&value.to_le_bytes());
            }
        }
        for child in children {
            bytes.extend_from_slice(&(0x8000_0000 | (child + 1)).to_le_bytes());
        }
        bytes.extend_from_slice(&0_u32.to_le_bytes());
        let payload = parse(&bytes, |_, view| {
            crate::feature::sheet_metal::flange::parse(view, 19)
        })
        .expect("sheet-metal parent");
        Located::new(
            payload,
            RecordTypeId::from_bytes(type_id),
            segment(),
            ordinal,
        )
    };

    let mut slots = vec![reference(0); 6];
    slots.extend([87, 71, 72, 86].map(reference));
    let mut source = circular(slots);
    source.edit(|payload| {
        payload.participants = reference_list(&[7]);
    });
    let id_of = |ordinal: u32| {
        let mut identity = source.identity.clone();
        identity.record_ordinal = ordinal;
        crate::record_identity::history_feature_id(&identity).expect("seed id")
    };
    let properties = [
        test_property(
            86,
            PmDcFeaturePropertyKind::RdxVariable {
                name: String::new(),
                name_value: 0,
                nominal_value: 3,
                model_value: 3,
            },
        ),
        test_property(
            71,
            PmDcFeaturePropertyKind::WorkAxis {
                entity_flags: 0,
                values: Vec::new(),
                references: reference_list(&[]),
                marker: false,
                origin: [FiniteReal::ZERO; 3],
                span: [
                    FiniteReal::ZERO,
                    FiniteReal::ZERO,
                    FiniteReal::new(1.0).expect("finite"),
                ],
                state: 0,
            },
        ),
        test_property(
            85,
            PmDcFeaturePropertyKind::References {
                family: PmDcFeatureReferenceFamily::ObjectCollection,
                items: reference_list(&[96]),
            },
        ),
        test_property(
            95,
            PmDcFeaturePropertyKind::SurfaceBody {
                body: reference(97),
            },
        ),
    ];
    let raw = [raw_parameter(70)];
    let read = [neutral_parameter(
        &raw[0],
        ParameterValue::Angle(Angle::HALF_TURN),
    )];
    let mut history = history::History::default();
    for (record, ordinal) in [(2, 1), (4, 2), (5, 3), (20, 7)] {
        history.placements.insert(
            record,
            history::HistoryPlacement {
                ordinal,
                kind: history::HistoryNodeKind::Feature,
                below_end_of_part: false,
                model_history: true,
                model_root: 0,
                holder: history::WorkGeometryHolder::User,
            },
        );
    }
    for (type_id, consumed, expected) in [
        (FACE_TYPE, std::collections::BTreeMap::new(), vec![id_of(2)]),
        (
            TYPE,
            std::collections::BTreeMap::new(),
            vec![id_of(2), id_of(4), id_of(5)],
        ),
        (
            CONTOUR_TYPE,
            std::collections::BTreeMap::from([
                (("generated".to_owned(), 4), id_of(2)),
                (("generated".to_owned(), 5), id_of(2)),
            ]),
            vec![id_of(2)],
        ),
    ] {
        let children: &[u32] = if type_id == FACE_TYPE {
            &[2]
        } else {
            &[2, 4, 5]
        };
        let parent = parent_record(type_id, 6, children);
        let seed_ctx = pattern::SeedContext::new(std::iter::once(&parent), &consumed);
        let index = test_projection_index(&properties, &raw, &read, &[], &[], &[], &[], &[]);
        let projected = parse(&[], |ctx, _| {
            super::project(
                ctx,
                &source,
                &index,
                &pattern::Operands::default(),
                &history,
                &HashMap::new(),
                &seed_ctx,
            )
        });
        assert!(projected.is_some());
        let Some(Operation::Pattern { seeds, .. }) =
            index.operations.borrow().get(&source.id()).cloned()
        else {
            panic!("circular pattern")
        };
        let ids: Vec<_> = seeds
            .into_iter()
            .map(|seed| match seed {
                crate::feature::operation::Seed::Feature(id) => id,
                crate::feature::operation::Seed::Bodies(_) => panic!("expected feature seed"),
            })
            .collect();
        assert_eq!(ids, expected);
    }
}
