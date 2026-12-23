// SPDX-License-Identifier: Apache-2.0
//! Which unmapped body presentations charge a loss, and what a bare owner
//! without a browser node binds.

use std::io::{Cursor, Write};

use super::generated_appearance::synthetic_rgba_protein_zip;
use crate::loss::F3dLossCode;
use crate::records::presentation::{
    BODY_PRESENTATION_BASE_TYPE_GUID, BODY_PRESENTATION_MATERIAL_ENVELOPE_ID,
    BODY_PRESENTATION_TYPE_GUID, BODY_PRESENTATION_TYPE_VERSION, BODY_SCENE_NODE_TYPE_GUID,
    BODY_SCENE_NODE_TYPE_VERSION, MODERN_APPEARANCE_LIBRARY_IDS, PHYSICAL_MATERIAL_LIBRARY_ID,
};
use crate::test_support::{lp_ascii, lp_utf16, push_reference_u64};

const VISUAL_GUID: &str = "11111111-2222-3333-4444-555555555531";

/// A design over two solved bodies whose body map pairs the ASM body keys 42 and
/// 43 with the entity suffixes 985 and 987. Each of `owners` is a bare body
/// presentation whose browser-node GUID no typed browser node stores.
fn bare_owner_archive(owners: &[(u64, &str)]) -> Vec<u8> {
    use crate::design::body::{
        BODY_MAP_CARRIER_BASE_TYPE_GUID, BODY_MAP_CARRIER_TYPE_GUID, BODY_MAP_CARRIER_TYPE_VERSION,
        GENERATED_BODY_MAP_ZERO_PREFIX_LEN,
    };
    use crate::records::entity_header::DESIGN_MODULE_BODY;

    let mut bulk = Vec::new();
    let mut records = vec![(899_u64, 0_u64)];
    lp_ascii(&mut bulk, "257");
    bulk.extend_from_slice(&899_u32.to_le_bytes());
    bulk.extend_from_slice(&[0; GENERATED_BODY_MAP_ZERO_PREFIX_LEN]);
    bulk.extend_from_slice(&2_u32.to_le_bytes());
    for value in [42_u64, 985, 43, 987] {
        bulk.extend_from_slice(&value.to_le_bytes());
    }
    bulk.extend_from_slice(&1793_u64.to_le_bytes());
    bulk.extend_from_slice(&0_u32.to_le_bytes());
    lp_utf16(&mut bulk, "BREP.synthetic.smbh");

    let mut owner_entities = Vec::new();
    let mut scene_nodes = Vec::new();
    for &(entity, name) in owners {
        owner_entities.push(entity);
        scene_nodes.push(entity + 1);
        records.push((entity, u64::try_from(bulk.len()).unwrap()));
        lp_ascii(&mut bulk, "256");
        bulk.extend_from_slice(&entity.to_le_bytes());
        lp_utf16(&mut bulk, BODY_PRESENTATION_MATERIAL_ENVELOPE_ID);
        lp_utf16(&mut bulk, PHYSICAL_MATERIAL_LIBRARY_ID);
        bulk.extend_from_slice(&[0; 4]);
        lp_utf16(&mut bulk, "PrismMaterial-018");
        push_reference_u64(&mut bulk, 1_900);
        bulk.push(0);
        lp_utf16(&mut bulk, "11111111-2222-8333-A444-555555555555");
        push_reference_u64(&mut bulk, entity + 1);
        bulk.extend_from_slice(&[0; 4]);
        lp_utf16(&mut bulk, name);
        bulk.extend_from_slice(&1.0f32.to_le_bytes());
        bulk.extend_from_slice(&[1, 1]);
        bulk.extend_from_slice(&[0; 10]);
        lp_utf16(&mut bulk, VISUAL_GUID);
        for marker in MODERN_APPEARANCE_LIBRARY_IDS {
            lp_utf16(&mut bulk, marker);
        }
    }

    let meta = crate::test_support::streams_fixture::design_metastream_with_records(
        &[
            (
                BODY_PRESENTATION_TYPE_GUID,
                BODY_PRESENTATION_BASE_TYPE_GUID,
                BODY_PRESENTATION_TYPE_VERSION,
                DESIGN_MODULE_BODY,
                &owner_entities,
            ),
            (
                BODY_MAP_CARRIER_TYPE_GUID,
                BODY_MAP_CARRIER_BASE_TYPE_GUID,
                BODY_MAP_CARRIER_TYPE_VERSION,
                DESIGN_MODULE_BODY,
                &[899],
            ),
            (
                BODY_SCENE_NODE_TYPE_GUID,
                "",
                BODY_SCENE_NODE_TYPE_VERSION,
                "",
                &scene_nodes,
            ),
        ],
        &records,
    );
    let protein = synthetic_rgba_protein_zip(
        &[(VISUAL_GUID, "Steel Satin", [0.2, 0.4, 0.6, 1.0])],
        &[(
            "22222222-2222-3333-4444-555555555531",
            "PrismMaterial-018",
            "Tool Steel",
            "33333333-2222-3333-4444-555555555531",
            7850.0,
        )],
    );

    let stored = crate::zip_write::file_options(zip::CompressionMethod::Stored);
    let smbh = crate::test_support::smbh_geometry_fixture::synthetic_two_body_smbh([42, 43]);
    let mut zip = zip::ZipWriter::new(Cursor::new(Vec::new()));
    crate::test_support::manifest_fixture::write_synthetic_manifests(&mut zip, stored);
    for (name, bytes) in [
        ("Breps.BlobParts/BREP.synthetic.smbh", &smbh),
        ("ProteinAssets.BlobParts/ProteinAsset.0.protein", &protein),
        ("Design1/BulkStream.dat", &bulk),
        ("Design1/MetaStream.dat", &meta),
    ] {
        zip.start_file(format!("FusionAssetName[Active]/{name}"), stored)
            .unwrap();
        zip.write_all(bytes).unwrap();
    }
    zip.finish().unwrap().into_inner()
}

fn owner_losses(owners: &[(u64, &str)]) -> usize {
    crate::test_support::native_fixture::decode_full(&bare_owner_archive(owners))
        .report()
        .losses
        .iter()
        .filter(|loss| loss.code == F3dLossCode::BodyPresentationOwnerUnresolved.kind())
        .count()
}

#[test]
fn an_unmapped_parameter_record_charges_no_loss_when_every_body_is_presented() {
    assert_eq!(
        owner_losses(&[(985, "Left"), (987, "Right"), (995, "Left")]),
        0
    );
}

#[test]
fn an_unmapped_owner_charges_a_loss_when_a_body_lacks_a_presentation() {
    assert_eq!(owner_losses(&[(985, "Left"), (995, "Right")]), 1);
}

#[test]
fn a_bare_owner_without_a_browser_node_binds_name_appearance_and_material() {
    let result = crate::test_support::native_fixture::decode_full(&bare_owner_archive(&[
        (985, "Left"),
        (987, "Right"),
    ]));
    let mut names = result
        .ir()
        .geometry
        .bodies
        .iter()
        .map(|body| body.name.as_deref())
        .collect::<Vec<_>>();
    names.sort();
    assert_eq!(names, vec![Some("Left"), Some("Right")]);
    let model = &result.ir().model;
    assert_eq!(model.appearance_bindings.len(), 2);
    assert_eq!(model.physical_materials.len(), 1);
    assert_eq!(model.mass_properties.len(), 2);
}
