// SPDX-License-Identifier: Apache-2.0
//! Design streams whose component paths name an occurrence several placements
//! inside an external occurrence.

use std::io::{Cursor, Write};

use cadmpeg_core::decode::u64_from_index;
use cadmpeg_ir::codec::{Codec, DecodeOptions};
use zip::CompressionMethod;

use super::super::{
    COMPONENT_PATH_TYPE_GUID, OCCURRENCE_PLACEMENT_TYPE_GUID, ROOT_COMPONENT_TYPE_GUID,
};
use super::occurrence_record_with_serializer_magic;
use crate::loss::F3dLossCode;
use crate::test_support::assembly_fixture::redirections_json;
use crate::test_support::manifest_fixture::write_synthetic_manifests;
use crate::test_support::native_fixture::f3d_native;
use crate::test_support::streams_fixture::design_metastream_with_records;
use crate::test_support::{local_reference, lp_ascii, lp_utf16};
use crate::F3dCodec;

const ROLE: &str = "aaaabbbb-cccc-dddd-eeee-ffff00001111";
const INNER_ROLE: &str = "bbbbcccc-dddd-eeee-ffff-000011112222";

fn cross_document(target: u64, type_guid: &str, link_name: &str) -> Vec<u8> {
    let mut bytes = vec![1];
    bytes.extend_from_slice(&target.to_le_bytes());
    lp_ascii(&mut bytes, type_guid);
    bytes.push(1);
    bytes.extend_from_slice(&0_u32.to_le_bytes());
    lp_utf16(&mut bytes, "11111111-2222-3333-4444-555555555555");
    bytes.push(0);
    lp_utf16(&mut bytes, link_name);
    bytes.push(0);
    bytes
}

/// A carrier whose path goes from the local `placement` through the contained
/// placements 496 and 497, with the identity pose.
fn carrier(placement: u64) -> Vec<u8> {
    let path = [
        local_reference(placement),
        cross_document(496, OCCURRENCE_PLACEMENT_TYPE_GUID, ROLE),
        cross_document(497, OCCURRENCE_PLACEMENT_TYPE_GUID, INNER_ROLE),
    ];
    let component = cross_document(152, ROOT_COMPONENT_TYPE_GUID, INNER_ROLE);
    let mut bytes = Vec::new();
    bytes.extend_from_slice(&3_u32.to_le_bytes());
    bytes.extend_from_slice(b"257");
    bytes.extend_from_slice(&11_u64.to_le_bytes());
    bytes.extend_from_slice(&0_u32.to_le_bytes());
    bytes.push(1);
    bytes.extend_from_slice(&4_u32.to_le_bytes());
    for element in path.iter().chain([&component]) {
        bytes.extend(element);
        bytes.extend_from_slice(&0_u32.to_le_bytes());
    }
    bytes.extend_from_slice(&[0, 1]);
    bytes.extend_from_slice(&3_u32.to_le_bytes());
    bytes.extend(path.concat());
    bytes.extend(component);
    bytes.extend(local_reference(3));
    bytes
}

/// A document that places one external occurrence with record 10 and stores a
/// carrier whose path starts at the record `named`.
fn document(named: u64) -> Vec<u8> {
    let mut bulk = occurrence_record_with_serializer_magic(
        ROLE,
        10,
        &[1],
        None,
        Some(crate::metastream::MODERN_SERIALIZER_MAGIC),
    );
    bulk[4..7].copy_from_slice(b"256");
    let carrier_at = u64_from_index(bulk.len());
    bulk.extend(carrier(named));
    let properties =
        br#"{"docstruct":{"version":"1.0.0","type":"assembly-design","subtype":"synthetic","attributes":{}}}"#;
    let mut zip = zip::ZipWriter::new(Cursor::new(Vec::new()));
    let stored = crate::zip_write::file_options(CompressionMethod::Stored);
    write_synthetic_manifests(&mut zip, stored);
    zip.start_file("Properties.dat", stored).unwrap();
    zip.write_all(&u32::try_from(properties.len()).unwrap().to_le_bytes())
        .unwrap();
    zip.write_all(properties).unwrap();
    zip.start_file("RedirectionsStream.dat", stored).unwrap();
    zip.write_all(redirections_json("root.f3d", &[("part.f3d", ROLE)]).as_bytes())
        .unwrap();
    zip.start_file("FusionAssetName[Active]/Design1/MetaStream.dat", stored)
        .unwrap();
    zip.write_all(&design_metastream_with_records(
        &[
            (OCCURRENCE_PLACEMENT_TYPE_GUID, "", 2, "Component", &[10]),
            (COMPONENT_PATH_TYPE_GUID, "", 0, "CommonData", &[11]),
        ],
        &[(10, 0), (11, carrier_at)],
    ))
    .unwrap();
    zip.start_file("FusionAssetName[Active]/Design1/BulkStream.dat", stored)
        .unwrap();
    zip.write_all(&bulk).unwrap();
    zip.finish().unwrap().into_inner()
}

#[test]
fn a_nested_path_from_no_placement_of_the_document_is_reported() {
    for (named, retained, reported) in [(10, 1, 0), (99, 0, 1)] {
        let decoded = F3dCodec
            .decode(&mut Cursor::new(document(named)), &DecodeOptions::default())
            .expect("synthetic XRef archive");
        let native = f3d_native(decoded.ir());
        assert_eq!(
            native.xref_references[0].nested_contained_poses.len(),
            retained,
            "{named}"
        );
        assert_eq!(
            decoded
                .report()
                .losses
                .iter()
                .filter(|loss| loss.code == F3dLossCode::XrefContainedPoseNative.kind())
                .count(),
            reported,
            "{named}"
        );
    }
}
