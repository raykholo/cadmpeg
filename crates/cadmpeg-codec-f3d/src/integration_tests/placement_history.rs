// SPDX-License-Identifier: Apache-2.0
//! Occurrence placements of a Design whose duplicate `Component Insert`
//! envelopes resolve through ASM history header links, decoded under
//! retained-byte allowances with and without room for history binding.

use cadmpeg_core::decode::{DecodeArena, DecodeContext, DecodePolicy};
use cadmpeg_ir::codec::{Codec, DecodeResult};
use cadmpeg_ir::transform::Transform;

use crate::loss::F3dLossCode;
use crate::test_support::body_map_fixture::f3d_with_breps_and_design;
use crate::test_support::component_insert_fixture::{
    component_insert_design, ComponentInsertEnvelope,
};
use crate::test_support::history_stream::DesignScale;
use crate::F3dCodec;

const SCALE: DesignScale = DesignScale {
    states: 20,
    bodies: 20,
    faces_per_body: 1,
    updates_per_state: 2,
};

const HISTORY_BOUND: ComponentInsertEnvelope = ComponentInsertEnvelope {
    translation_cm: [1.0, 2.0, 3.0],
    history_state_id: 3,
    previous_history_state_id: 2,
};

const UNBOUND: ComponentInsertEnvelope = ComponentInsertEnvelope {
    translation_cm: [4.0, 5.0, 6.0],
    history_state_id: 1_000,
    previous_history_state_id: 999,
};

struct Decoded {
    result: DecodeResult,
    retained_bytes: u64,
}

fn module_document(bulk: &[u8], meta: &[u8]) -> Vec<u8> {
    f3d_with_breps_and_design(
        &[(
            "BREP.module.smbh",
            &crate::test_support::smbh_geometry_fixture::synthetic_geometry_smbh(),
        )],
        bulk,
        meta,
    )
}

fn design() -> Vec<u8> {
    let (bulk, meta) = component_insert_design(&[HISTORY_BOUND, UNBOUND]);
    f3d_with_breps_and_design(
        &[("BREP.synthetic.smbh", &SCALE.history_smbh())],
        &bulk,
        &meta,
    )
}

fn decode(bytes: &[u8], max_retained_bytes: u64) -> Result<Decoded, String> {
    let mut policy = DecodePolicy::desktop();
    policy.limits.max_retained_bytes = max_retained_bytes;
    let arena = DecodeArena::new();
    let (ctx, root) = DecodeContext::from_root_bytes(bytes, &arena, &policy)
        .map_err(|error| error.to_string())?;
    let available = ctx.retained_bytes_available();
    let result = F3dCodec.decode_with_context(
        &ctx,
        root,
        &cadmpeg_ir::report::strictness::Strictness::default(),
        cadmpeg_ir::codec::ContentDigest::Record,
    );
    let retained_bytes = available - ctx.retained_bytes_available();
    if let Some(refusal) = ctx.resource_refusal() {
        return Err(format!("{refusal:?}"));
    }
    ctx.finish_session().map_err(|error| error.to_string())?;
    Ok(Decoded {
        result: result.map_err(|error| error.to_string())?,
        retained_bytes,
    })
}

fn decode_bound(bytes: &[u8]) -> Decoded {
    let bound = decode(bytes, DecodePolicy::desktop().limits.max_retained_bytes)
        .unwrap_or_else(|error| panic!("the design decodes under the desktop allowance: {error}"));
    assert!(!binding_skipped(&bound.result));
    bound
}

fn below_full_charge(
    bytes: &[u8],
    full_charge: u64,
    steps: u64,
) -> impl DoubleEndedIterator<Item = (u64, Result<Decoded, String>)> + '_ {
    (1..steps).map(move |step| {
        let allowance = full_charge * step / steps;
        (allowance, decode(bytes, allowance))
    })
}

fn binding_skipped(result: &DecodeResult) -> bool {
    result
        .report()
        .losses
        .iter()
        .any(|loss| loss.code == F3dLossCode::HistoryBindingBudgetExceeded.kind())
}

#[test]
fn an_allowance_that_skips_history_binding_keeps_the_placements() {
    let bytes = design();
    let bound = decode_bound(&bytes);
    let mut outcomes = Vec::new();
    let mut skipped = None;
    for (allowance, outcome) in below_full_charge(&bytes, bound.retained_bytes * 2, 128).rev() {
        match outcome {
            Ok(decoded) if binding_skipped(&decoded.result) => {
                skipped = Some(decoded);
                break;
            }
            Ok(decoded) => outcomes.push(format!("{allowance}: bound, {}", decoded.retained_bytes)),
            Err(error) => outcomes.push(format!("{allowance}: {error}")),
        }
    }
    let skipped = skipped.unwrap_or_else(|| {
        panic!(
            "no allowance skips history binding and still decodes; full charge {}: {outcomes:#?}",
            bound.retained_bytes
        )
    });
    assert_eq!(
        skipped.result.ir().model.occurrences,
        bound.result.ir().model.occurrences
    );
}

#[test]
fn attributed_local_children_repeat_under_each_containing_instance() {
    const TOLERANCE: f64 = 1e-12;
    let (bulk, meta) = crate::test_support::component_design::nested_local_component_design(&[300]);
    let bytes = module_document(&bulk, &meta);
    let result = super::decode(bytes);
    let model = &result.ir().model;
    let geometry = &result.ir().geometry;
    assert_eq!(geometry.bodies.len(), 1);
    // §8.1: the root component, the module, and the component; the module,
    // placed twice, owns its two children once, so the placed instance tree
    // has four leaves.
    assert_eq!(model.product_definitions.len(), 3);
    assert_eq!(model.occurrences.len(), 4);
    assert!(!result
        .report()
        .losses
        .iter()
        .any(|loss| loss.code == F3dLossCode::LocalOccurrenceUnplaced.kind()));
    let expanded = crate::tree::expand(
        &cadmpeg_core::decode::ResourceLimits::default(),
        &model.product_definitions,
        &model.occurrences,
        &std::collections::BTreeMap::new(),
    )
    .unwrap();
    let poses = crate::tree::world_poses(model);
    let leaves = expanded
        .occurrences
        .iter()
        .filter(|occurrence| {
            occurrence
                .id
                .as_str()
                .split('#')
                .next_back()
                .unwrap()
                .contains(':')
        })
        .collect::<Vec<_>>();
    assert_eq!(leaves.len(), 4);
    assert!(leaves
        .iter()
        .all(|leaf| leaf.prototype == leaves[0].prototype));
    for leaf in leaves {
        let pose = poses[&leaf.id];
        let child_b = leaf.id.as_str().ends_with("000000000403");
        let face = pose
            .apply_point(cadmpeg_ir::math::Point3::new(
                if child_b { 0.0 } else { 10.0 },
                0.0,
                0.0,
            ))
            .unwrap()
            .get();
        assert!((face.y - 50.0).abs() < TOLERANCE);
        assert!((face.x - 30.0).abs() < TOLERANCE);
    }
}

#[test]
fn unadmitted_membership_places_the_body_once_at_its_stored_frame() {
    for owners in [&[][..], &[200, 300][..], &[999][..]] {
        let (bulk, meta) =
            crate::test_support::component_design::nested_local_component_design(owners);
        let bytes = module_document(&bulk, &meta);
        let result = super::decode(bytes);
        assert_eq!(result.ir().geometry.bodies.len(), 1);
        assert_eq!(
            result
                .ir()
                .model
                .product_definitions
                .iter()
                .flat_map(|definition| &definition.bodies)
                .count(),
            1
        );
        let model = &result.ir().model;
        let definition = model
            .product_definitions
            .iter()
            .find(|definition| !definition.bodies.is_empty())
            .unwrap();
        let stored = model
            .occurrences
            .iter()
            .filter(|occurrence| occurrence.prototype == definition.id)
            .collect::<Vec<_>>();
        if model.occurrences.is_empty() {
            assert!(stored.is_empty());
        } else {
            assert_eq!(stored.len(), 1);
            assert!(crate::tree::owner_of(model, &stored[0].id)
                .is_some_and(cadmpeg_ir::products::ProductDefinition::is_root));
            assert_eq!(
                stored[0].transform,
                Some(cadmpeg_ir::transform::Transform::identity())
            );
            assert!(result
                .report()
                .losses
                .iter()
                .any(|loss| loss.code == F3dLossCode::StoredFrameOccurrence.kind()));
        }
        assert!(result.report().losses.iter().any(|loss| loss.code
            == if owners.is_empty() {
                F3dLossCode::ComponentBodyOwnerFallback.kind()
            } else {
                F3dLossCode::ComponentBodyOwnerUnresolved.kind()
            }));
    }
}

#[test]
fn consumed_pair_beside_a_listed_survivor_keeps_exactly_the_survivor() {
    use crate::test_support::component_body_fixture::{
        history_only_pairs_design, HistoryOnlyContainer as Container,
    };
    const BLOB: &str = "BREP.module.smbh";
    for (keys, survivor_key, consumed_key) in [([10, 20], 10, 20), ([10, 20], 20, 10)] {
        let (bulk, meta) = history_only_pairs_design(
            BLOB,
            &[
                (survivor_key, 350, Some(false)),
                (consumed_key, 351, Some(true)),
            ],
            Container::Lists(&[350]),
        );
        let bytes = f3d_with_breps_and_design(
            &[(
                BLOB,
                &crate::test_support::smbh_geometry_fixture::synthetic_two_body_smbh(keys),
            )],
            &bulk,
            &meta,
        );
        let result = super::decode(bytes);
        assert_eq!(result.ir().geometry.bodies.len(), 1, "{survivor_key}");
        assert_eq!(result.ir().geometry.faces.len(), 1, "{survivor_key}");
        let native = crate::test_support::native_fixture::f3d_native(result.ir());
        let native_keys = native
            .body_native_keys
            .iter()
            .map(|key| key.asm_body_key)
            .collect::<Vec<_>>();
        assert_eq!(native_keys, [Some(survivor_key)]);
        let mut pairs = native
            .design_body_bindings
            .iter()
            .map(|binding| {
                (
                    binding.entity_suffix,
                    binding.history_only,
                    binding.body.is_some(),
                    binding.component_owner.is_some(),
                )
            })
            .collect::<Vec<_>>();
        pairs.sort_unstable();
        assert_eq!(pairs, [(350, false, true, true), (351, true, false, false)]);
        let codes = result
            .report()
            .losses
            .iter()
            .map(|loss| loss.code.clone())
            .collect::<Vec<_>>();
        assert!(codes.contains(&F3dLossCode::HistoryOnlyBodyOmitted.kind()));
        assert!(!codes.contains(&F3dLossCode::DesignBodyBindingUnresolved.kind()));
    }
}

#[test]
fn empty_attribute_local_children_place_identity_matrix_and_nested_occurrences() {
    let (bulk, meta) =
        crate::test_support::empty_attribute_occurrences::empty_attribute_local_component_design(
            &[300],
        );
    let bytes = module_document(&bulk, &meta);
    let result = super::decode(bytes);
    super::assert_valid(&result);
    let model = &result.ir().model;
    // §8.1: the root component holds the two module occurrences, and the
    // module, placed by both, owns its two children once.
    assert_eq!(model.product_definitions.len(), 3);
    assert_eq!(model.occurrences.len(), 4);
    assert!(!result
        .report()
        .losses
        .iter()
        .any(|loss| loss.code == F3dLossCode::LocalOccurrenceUnplaced.kind()));
    let root = model
        .product_definitions
        .iter()
        .find(|definition| definition.is_root())
        .unwrap();
    let children = root
        .occurrences
        .iter()
        .map(|id| model.occurrences.iter().find(|o| &o.id == id).unwrap())
        .collect::<Vec<_>>();
    assert_eq!(children.len(), 2);
    assert_eq!(
        children
            .iter()
            .filter(|o| o.transform == Some(Transform::identity()))
            .count(),
        1
    );
    for child in children {
        assert_eq!(crate::tree::listed(model, &child.prototype).len(), 2);
    }
}

#[test]
fn a_later_fixed_identity_occurrence_places_its_component_at_the_identity() {
    let (bulk, meta) =
        crate::test_support::empty_attribute_occurrences::later_identity_local_component_design();
    let bytes = module_document(&bulk, &meta);
    let result = super::decode(bytes);
    super::assert_valid(&result);
    assert!(!result
        .report()
        .losses
        .iter()
        .any(|loss| loss.code == cadmpeg_ir::unknown::part::record_undecoded_kind()));
    // §8.1: the root component holds the module twice, and the module holds
    // its two children once.
    let model = &result.ir().model;
    assert_eq!(model.occurrences.len(), 4);
    let later = model
        .occurrences
        .iter()
        .find(|o| o.id.as_str().ends_with("000000000404"))
        .unwrap();
    assert_eq!(later.transform, Some(Transform::identity()));
    let first = model
        .occurrences
        .iter()
        .find(|o| o.id.as_str().ends_with("000000000401"))
        .unwrap();
    assert_eq!(later.prototype, first.prototype);
    assert_eq!(crate::tree::listed(model, &later.prototype).len(), 2);
}

#[test]
fn a_body_that_the_consumed_run_omits_reports_its_assumed_end() {
    use crate::design::decode::body_consumers::COMBINE_TYPE_GUID;
    use crate::test_support::component_body_fixture::{
        history_only_pairs_with_consumer, BodyConsumer, HistoryOnlyContainer as Container,
        BODY_CONSUMER_NODE, BODY_CONSUMER_SCOPE,
    };
    for (container, run, listed, bodies, assumed) in [
        (Container::Lists(&[]), Some(&[][..]), true, 0, true),
        (Container::Lists(&[]), Some(&[][..]), false, 0, false),
        (
            Container::Lists(&[]),
            Some(&[BODY_CONSUMER_NODE][..]),
            true,
            0,
            false,
        ),
        (Container::Lists(&[]), None, true, 0, false),
        (Container::Lists(&[350]), Some(&[][..]), true, 1, false),
    ] {
        let (bulk, meta) = history_only_pairs_with_consumer(
            "BREP.module.smbh",
            &[(0, 350, None)],
            container,
            true,
            Some(BodyConsumer {
                consumed_run: run,
                listed,
                ..BodyConsumer::of(COMBINE_TYPE_GUID)
            }),
        );
        let bytes = f3d_with_breps_and_design(
            &[(
                "BREP.module.smbh",
                &crate::test_support::smbh_geometry_fixture::synthetic_geometry_smbh(),
            )],
            &bulk,
            &meta,
        );
        let result = super::decode(bytes);
        assert_eq!(result.ir().geometry.bodies.len(), bodies, "{run:?}");
        let messages = result
            .report()
            .losses
            .iter()
            .filter(|loss| loss.code == F3dLossCode::ConsumedBodyEndAssumed.kind())
            .map(|loss| loss.message.as_str())
            .collect::<Vec<_>>();
        assert_eq!(
            messages.len(),
            usize::from(assumed),
            "{run:?} {listed} {messages:?}"
        );
        for message in messages {
            assert!(message.contains("Design body 350 "), "{message}");
            assert!(
                message.contains(&format!("scope(s) {BODY_CONSUMER_SCOPE} ")),
                "{message}"
            );
        }
    }
}

#[test]
fn attributed_version_two_occurrences_keep_definition_ownership_and_nested_world_poses() {
    let (bulk, meta) =
        crate::test_support::empty_attribute_occurrences::attributed_local_component_design();
    let bytes = module_document(&bulk, &meta);
    let result = super::decode(bytes);
    super::assert_valid(&result);
    let model = &result.ir().model;
    assert_eq!(model.occurrences.len(), 4);
    assert_eq!(
        model
            .product_definitions
            .iter()
            .flat_map(|definition| &definition.bodies)
            .count(),
        1
    );
    let placements = model
        .occurrences
        .iter()
        .filter_map(|occurrence| occurrence.transform)
        .collect::<Vec<_>>();
    assert!(placements.iter().any(|transform| [
        transform.rows()[0][3],
        transform.rows()[1][3],
        transform.rows()[2][3]
    ] == [30.0, 40.0, 0.0]));
    assert!(placements.iter().any(|transform| [
        transform.rows()[0][3],
        transform.rows()[1][3],
        transform.rows()[2][3]
    ] == [10.0, 0.0, 0.0]));
    for code in [
        F3dLossCode::LocalOccurrenceUnplaced,
        F3dLossCode::ComponentBodyOwnerUnresolved,
        F3dLossCode::LocalOccurrenceEnvelopeNative,
    ] {
        assert!(!result
            .report()
            .losses
            .iter()
            .any(|loss| loss.code == code.kind()));
    }
}

#[test]
fn pcb_library_occurrence_keys_and_frame_variants_decode_and_validate() {
    use crate::test_support::component_body_fixture::{
        append_body_owners, body_type, container_type,
    };
    use crate::test_support::streams_fixture::design_metastream_with_records;
    use crate::test_support::{indexed_header, lp_utf16};
    use cadmpeg_core::decode::u64_from_index;
    use cadmpeg_test_support::bytes::push_lp;

    const LONG_KEY: &str = "Connector-JST-XH|20165666|B2B-XH-H|21520415|21520416X4";
    const SPACED_KEY: &str =
        "Wurth_Connectors_WR-TBL Wire Protector|24746875|691101710002|24746886|24746888J1";
    const THERMAL_KEY: &str = "rcl|334|C1206|23125|23618C1";
    const PRELUDE_KEY: &str = "board_lib|1|SOIC8|2|U1";
    const UNMARKED2_KEY: &str = "board_lib|1|SOT23|2|Q1";
    const LOCAL_REF_KEY: &str = "board_lib|1|HDR4|2|J2";
    const CARRIER_GUID: &str = "00000000-0000-4000-8000-000000000999";

    enum Variant {
        FixedLong,
        FixedSpaced,
        ThermalNoPrefix,
        PreludeUnmarked,
        UnmarkedTwoBytePrefix,
        PlainLocalKeyRef,
        Malformed,
    }

    let build_design = |include_malformed: bool| {
        let mut bulk = Vec::new();
        let mut records = Vec::new();
        for (record, root, context) in [
            (100, 101_u64, "00000000-0000-4000-8000-000000000100"),
            (200, 201, "00000000-0000-4000-8000-000000000200"),
            (300, 301, "00000000-0000-4000-8000-000000000300"),
        ] {
            records.push((u64::from(record), u64_from_index(bulk.len())));
            indexed_header(&mut bulk, *b"256", record);
            bulk.push(1);
            bulk.extend_from_slice(&root.to_le_bytes());
            bulk.extend_from_slice(&[0; 2]);
            lp_utf16(&mut bulk, context);
        }
        records.push((400, u64_from_index(bulk.len())));
        indexed_header(&mut bulk, *b"257", 400);
        bulk.extend_from_slice(&0_u32.to_le_bytes());
        push_lp(&mut bulk, "rootInstance");
        bulk.push(1);
        bulk.extend_from_slice(&1_u32.to_le_bytes());
        bulk.push(1);
        bulk.extend_from_slice(&100_u64.to_le_bytes());
        bulk.extend_from_slice(&[0; 6]);
        bulk.push(1);
        bulk.extend_from_slice(&0_u32.to_le_bytes());

        let mut occurrence_entities = vec![400_u64];
        let mut push_occ = |record: u32,
                            definition: u64,
                            owner: u64,
                            ordinal: u32,
                            tx_cm: f64,
                            key: &str,
                            variant: Variant| {
            records.push((u64::from(record), u64_from_index(bulk.len())));
            occurrence_entities.push(u64::from(record));
            indexed_header(&mut bulk, *b"257", record);
            bulk.extend_from_slice(&[0; 8]);
            bulk.push(1);
            bulk.extend_from_slice(&1_u32.to_le_bytes());
            bulk.push(1);
            bulk.extend_from_slice(&definition.to_le_bytes());
            bulk.extend_from_slice(&[0; 2]);
            bulk.extend_from_slice(&0_u32.to_le_bytes());
            match variant {
                Variant::FixedLong | Variant::FixedSpaced => {
                    bulk.push(0);
                    bulk.extend_from_slice(&ordinal.to_le_bytes());
                }
                Variant::ThermalNoPrefix => {
                    bulk.push(1);
                    bulk.extend_from_slice(&1_u32.to_le_bytes());
                    push_lp(&mut bulk, "THERMALLOSS");
                    push_lp(&mut bulk, "IntrinsicMetaTypedouble");
                    bulk.extend_from_slice(&0.5_f64.to_le_bytes());
                    bulk.extend_from_slice(&ordinal.to_le_bytes());
                }
                Variant::PreludeUnmarked => {
                    bulk.push(0);
                    // Object prelude directly after terminator 0: null ref, 1 property name,
                    // flag 0, self ref, null map ref, component ref, persistent key.
                    bulk.push(0);
                    bulk.extend_from_slice(&1_u32.to_le_bytes());
                    push_lp(&mut bulk, "Transform");
                    bulk.push(0);
                    bulk.push(1);
                    bulk.extend_from_slice(&u64::from(record).to_le_bytes());
                    bulk.extend_from_slice(&[0; 2]);
                    bulk.push(0);
                    bulk.push(1);
                    bulk.extend_from_slice(&definition.to_le_bytes());
                    bulk.extend_from_slice(&[0; 2]);
                    lp_utf16(&mut bulk, &format!("1_{record}"));
                    bulk.push(0);
                    bulk.extend_from_slice(&ordinal.to_le_bytes());
                }
                Variant::UnmarkedTwoBytePrefix => {
                    bulk.push(0);
                    bulk.extend_from_slice(&[1, 0]);
                    bulk.extend_from_slice(&ordinal.to_le_bytes());
                }
                Variant::PlainLocalKeyRef => {
                    bulk.push(1);
                    bulk.extend_from_slice(&0_u32.to_le_bytes());
                    bulk.extend_from_slice(&[0, 0]);
                    bulk.extend_from_slice(&ordinal.to_le_bytes());
                }
                Variant::Malformed => {
                    bulk.push(0);
                    bulk.extend_from_slice(&ordinal.to_le_bytes());
                }
            }
            lp_utf16(&mut bulk, CARRIER_GUID);
            lp_utf16(&mut bulk, key);
            if matches!(variant, Variant::PlainLocalKeyRef) {
                bulk.push(1);
                bulk.extend_from_slice(&777_u64.to_le_bytes());
                bulk.extend_from_slice(&[0; 2]);
                bulk.push(0);
            } else {
                bulk.push(0);
            }
            bulk.push(1);
            bulk.extend_from_slice(&definition.to_le_bytes());
            bulk.extend_from_slice(&[0; 2]);
            let matrix = [
                [1.0_f64, 0.0, 0.0, tx_cm],
                [0.0, 1.0, 0.0, 0.0],
                [0.0, 0.0, 1.0, 0.0],
                [0.0, 0.0, 0.0, 1.0],
            ];
            bulk.push(0);
            for value in matrix.into_iter().flatten() {
                bulk.extend_from_slice(&value.to_le_bytes());
            }
            bulk.extend_from_slice(&[0; 9]);
            bulk.push(1);
            bulk.extend_from_slice(&owner.to_le_bytes());
            bulk.extend_from_slice(&[0; 2]);
            if matches!(variant, Variant::Malformed) {
                bulk.extend_from_slice(&[0xde, 0xad]);
            }
        };

        push_occ(401, 200, 101, 1, 1.0, LONG_KEY, Variant::FixedLong);
        push_occ(402, 200, 101, 2, 2.0, SPACED_KEY, Variant::FixedSpaced);
        push_occ(403, 300, 201, 1, 3.0, THERMAL_KEY, Variant::ThermalNoPrefix);
        push_occ(404, 300, 201, 2, 4.0, PRELUDE_KEY, Variant::PreludeUnmarked);
        push_occ(
            405,
            300,
            201,
            3,
            5.0,
            UNMARKED2_KEY,
            Variant::UnmarkedTwoBytePrefix,
        );
        push_occ(
            406,
            300,
            201,
            4,
            6.0,
            LOCAL_REF_KEY,
            Variant::PlainLocalKeyRef,
        );
        if include_malformed {
            push_occ(
                407,
                300,
                201,
                5,
                7.0,
                "board_lib|1|BAD|2|Z1",
                Variant::Malformed,
            );
        }

        records.push((500, u64_from_index(bulk.len())));
        indexed_header(&mut bulk, *b"258", 500);
        bulk.extend_from_slice(&[0; crate::design::body::GENERATED_BODY_MAP_ZERO_PREFIX_LEN]);
        bulk.extend_from_slice(&1_u32.to_le_bytes());
        bulk.extend_from_slice(&42_u64.to_le_bytes());
        bulk.extend_from_slice(&350_u64.to_le_bytes());
        bulk.extend_from_slice(&1793_u64.to_le_bytes());
        bulk.extend_from_slice(&0_u32.to_le_bytes());
        lp_utf16(&mut bulk, "BREP.module.smbh");
        let containers = append_body_owners(&mut bulk, &mut records, &[300]);
        let types = vec![
            (
                cadmpeg_f3d_native::records::body_ownership::COMPONENT_GUID,
                "",
                2,
                "Component",
                &[100, 200, 300][..],
            ),
            (
                cadmpeg_f3d_native::records::feature::assembly_features::OCCURRENCE_PLACEMENT_TYPE_GUID,
                "",
                2,
                "Component",
                occurrence_entities.as_slice(),
            ),
            (
                crate::design::body::BODY_MAP_CARRIER_TYPE_GUID,
                crate::design::body::BODY_MAP_CARRIER_BASE_TYPE_GUID,
                crate::design::body::BODY_MAP_CARRIER_TYPE_VERSION,
                "Body",
                &[500],
            ),
            (
                "00000000-0000-4000-8000-000000000011",
                "21F379C8-CAFD-4985-B461-767673A4C502",
                2,
                "Component",
                &[101, 201, 301],
            ),
            container_type(&containers),
            body_type(),
        ];
        let meta = design_metastream_with_records(&types, &records);
        (bulk, meta)
    };

    let (bulk, meta) = build_design(false);
    let result = super::decode(module_document(&bulk, &meta));
    let validation =
        cadmpeg_check::validate::validate_neutral(result.ir()).expect("validate neutral model");
    assert!(validation.is_ok(), "{validation:#?}");
    assert!(
        validation.findings.is_empty(),
        "expected 0 errors and 0 warnings, got: {validation:#?}"
    );
    for code in [
        F3dLossCode::LocalOccurrenceEnvelopeNative,
        F3dLossCode::LocalOccurrenceUnplaced,
        F3dLossCode::StoredFrameOccurrence,
        F3dLossCode::ComponentBodyOwnerUnresolved,
    ] {
        assert!(
            !result
                .report()
                .losses
                .iter()
                .any(|loss| loss.code == code.kind()),
            "unexpected loss {}: {:#?}",
            code.kind(),
            result.report().losses
        );
    }
    // 2 top-level occurrences (401, 402) owned by root 100 + 4 child occurrences (403..406)
    // owned by component 200 = 6 occurrences in the neutral product tree.
    let model = &result.ir().model;
    assert_eq!(model.occurrences.len(), 6);
    let translations_mm: Vec<f64> = model
        .occurrences
        .iter()
        .filter_map(|occ| occ.transform.map(|t| t.rows()[0][3]))
        .collect();
    for expected_mm in [10.0, 20.0, 30.0, 40.0, 50.0, 60.0] {
        assert!(
            translations_mm
                .iter()
                .any(|&x| (x - expected_mm).abs() < 1e-6),
            "missing translation {expected_mm} mm in {translations_mm:?}"
        );
    }
    assert!(model.occurrences.iter().any(|occ| occ
        .id
        .as_str()
        .contains("wurth_connectors_wr-tbl%20wire%20protector")));

    // Negative check: genuinely malformed trailing bytes still fail closed to
    // assembly.local-occurrence-envelope-native.
    let (bad_bulk, bad_meta) = build_design(true);
    let bad_result = super::decode(module_document(&bad_bulk, &bad_meta));
    super::assert_valid(&bad_result);
    assert!(
        bad_result
            .report()
            .losses
            .iter()
            .any(|loss| loss.code == F3dLossCode::LocalOccurrenceEnvelopeNative.kind()),
        "malformed record must fail closed to local-occurrence-envelope-native"
    );
}
