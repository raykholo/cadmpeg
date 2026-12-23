// SPDX-License-Identifier: Apache-2.0

use super::raw_body_map_pair;
use crate::test_support::body_map_fixture::resolved_body_binding;
use crate::test_support::smbh_geometry_fixture::synthetic_geometry_smbh;
use crate::test_support::zip_fixture::{f3d_with_smbh_and_protein, with_scan};

#[test]
fn single_pass_bulkstream_matches_legacy_binding() {
    let bindings = [
        resolved_body_binding(
            "Design/BulkStream.dat",
            100,
            11,
            "BREP.0.smbh",
            "f3d:model:body#1",
        ),
        resolved_body_binding(
            "Design/Other/BulkStream.dat",
            200,
            22,
            "BREP.1.smbh",
            "f3d:model:body#2",
        ),
        resolved_body_binding(
            "Design/Other/BulkStream.dat",
            300,
            33,
            "BREP.1.smbh",
            "f3d:model:body#3",
        ),
        resolved_body_binding(
            "Design/Other/BulkStream.dat",
            300,
            33,
            "BREP.1.smbh",
            "f3d:model:body#4",
        ),
    ];
    let index = crate::materials::index_body_bindings(&bindings);
    assert_eq!(
        crate::materials::resolved_body_for_map_pair_indexed(
            &index,
            "f3d:Design/BulkStream.dat:body-binding#100",
            7,
            100,
            11,
            108,
        )
        .unwrap()
        .as_ref()
        .map(cadmpeg_ir::ids::BodyId::as_str),
        Some("f3d:model:body#1")
    );
    assert_eq!(
        crate::materials::resolved_body_for_map_pair_indexed(
            &index,
            "f3d:Design/Other/BulkStream.dat:body-binding#200",
            7,
            200,
            22,
            208,
        )
        .unwrap()
        .as_ref()
        .map(cadmpeg_ir::ids::BodyId::as_str),
        Some("f3d:model:body#2")
    );
    assert!(crate::materials::resolved_body_for_map_pair_indexed(
        &index,
        "f3d:Design/BulkStream.dat:body-binding#999",
        7,
        999,
        99,
        1007,
    )
    .unwrap()
    .is_none());
    assert!(crate::materials::resolved_body_for_map_pair_indexed(
        &index,
        "f3d:Design/Other/BulkStream.dat:body-binding#300",
        7,
        300,
        33,
        308,
    )
    .is_err());

    let pairs = [
        raw_body_map_pair(100, 11),
        raw_body_map_pair(200, 22),
        raw_body_map_pair(300, 22),
    ];
    let pair_index = crate::materials::index_body_map(&pairs);
    assert_eq!(
        crate::materials::unique_body_map_pair_indexed(&pair_index, 11)
            .map(|pair| pair.asm_key_offset),
        Some(100)
    );
    for entity in [99, 22] {
        assert!(crate::materials::unique_body_map_pair_indexed(&pair_index, entity).is_none());
    }

    let archive = f3d_with_smbh_and_protein(&synthetic_geometry_smbh());
    with_scan(&archive, |scan| {
        let ctx = cadmpeg_core::decode::test_support::service_decode_context();
        let assets = crate::materials::decode_assets(&ctx, scan).unwrap();
        let assignments = crate::materials::decode_design_assignments(scan).unwrap();
        let split =
            crate::materials::bind_with_body_bindings(&ctx, scan, assets, &assignments, &bindings)
                .unwrap();
        let combined = crate::materials::decode_with_body_bindings(&ctx, scan, &bindings).unwrap();
        assert_eq!(split.appearances, combined.appearances);
        assert_eq!(split.bindings, combined.bindings);
        assert_eq!(split.physical_materials, combined.physical_materials);
        assert_eq!(split.mass_properties, combined.mass_properties);
        assert_eq!(
            split.body_presentation_names,
            combined.body_presentation_names
        );
        assert_eq!(split.losses, combined.losses);
    });
}

/// A record states nothing without its material envelope when it has the
/// envelope version or a later one, or stores no appearance.
#[test]
fn body_records_that_need_their_envelope_are_listed() {
    use crate::records::presentation::{
        APPEARANCE_LIBRARY_ID, BODY_PRESENTATION_BASE_TYPE_GUID, BODY_PRESENTATION_TYPE_GUID,
        PHYSICAL_MATERIAL_LIBRARY_ID,
    };
    let appearance = [
        PHYSICAL_MATERIAL_LIBRARY_ID,
        "PrismMaterial-018",
        "11111111-2222-3333-4444-555555555555",
        APPEARANCE_LIBRARY_ID,
    ];
    for (guid, version, strings, listed) in [
        (BODY_PRESENTATION_TYPE_GUID, 18, &appearance[..], false),
        (BODY_PRESENTATION_TYPE_GUID, 18, &[][..], true),
        (BODY_PRESENTATION_TYPE_GUID, 19, &appearance[..], true),
        (BODY_PRESENTATION_TYPE_GUID, 20, &appearance[..], true),
        (
            "99999999-0000-0000-0000-000000000000",
            19,
            &appearance[..],
            false,
        ),
    ] {
        let mut bytes = Vec::new();
        crate::test_support::lp_ascii(&mut bytes, "256");
        for value in strings {
            crate::test_support::lp_utf16(&mut bytes, value);
        }
        let metadata = crate::metastream::parse(
            &crate::test_support::streams_fixture::design_metastream_with_records(
                &[(
                    guid,
                    BODY_PRESENTATION_BASE_TYPE_GUID,
                    version,
                    "Body",
                    &[11],
                )],
                &[(11, 0)],
            ),
            "Design/MetaStream.dat",
        )
        .unwrap();
        let records = crate::materials::collect_body_appearances(&bytes, &metadata)
            .unwrap()
            .envelope_records;
        let expected = if listed {
            vec![(11, version)]
        } else {
            Vec::new()
        };
        assert_eq!(records, expected, "{guid} version {version}");
    }
}

/// An unread record charges a loss only for a model body. A consumed body, a
/// suffix without a body-map pair, and a suffix with two pairs name none.
#[test]
fn an_unread_body_record_charges_a_loss_only_for_a_model_body() {
    const STREAM: &str = "Design/BulkStream.dat";
    let model = resolved_body_binding(STREAM, 100, 11, "BREP.0.smbh", "f3d:model:body#1");
    let mut consumed = model.clone();
    consumed.body = None;
    consumed.history_only = true;
    for (binding, pairs, unread_suffix, charged) in [
        (&model, &[100][..], 11, true),
        (&consumed, &[100][..], 11, false),
        (&model, &[100][..], 12, false),
        (&model, &[100, 200][..], 11, false),
    ] {
        let mut body_appearances = crate::materials::BodyAppearances::default();
        body_appearances.envelope_records.push((unread_suffix, 20));
        let streams = [crate::materials::ScannedDesignBulkStream {
            stream: STREAM.into(),
            body_map: pairs
                .iter()
                .map(|offset| raw_body_map_pair(*offset, 11))
                .collect(),
            body_appearances,
            occurrence_appearances: crate::materials::occurrences::OccurrenceAppearances::default(),
            presentations: Vec::new(),
        }];
        let body_maps = [crate::materials::index_body_map(&streams[0].body_map)];
        let body_index = crate::materials::index_body_bindings(std::slice::from_ref(binding));
        let mut losses = Vec::new();
        crate::materials::report_unread_body_presentations(
            &streams,
            &body_maps,
            &body_index,
            &mut losses,
        )
        .unwrap();
        let codes = losses
            .iter()
            .map(|loss| loss.code.local_code())
            .collect::<Vec<_>>();
        let expected: &[&str] = if charged {
            &["material.body-presentation-record-unread"]
        } else {
            &[]
        };
        assert_eq!(codes, expected, "{unread_suffix} {pairs:?}");
    }
}
