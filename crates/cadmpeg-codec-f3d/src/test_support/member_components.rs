// SPDX-License-Identifier: Apache-2.0
//! A document with a body and two timeline steps in each of two components.

use super::body_map_fixture::f3d_with_breps_and_design;
use super::component_body_fixture::{body_type, container_type};
use super::record_archive::with_secondary_records;
use super::remove_instance::{item_tail, Tail, APPLIED, MARKED};
use super::sketch_region_fixture::{triangle_bodies_smbh, TriangleBody, MODEL_BODY};
use super::streams_fixture::design_metastream_with_records;
use super::timeline_fixture::{append_timeline_of, TIMELINE_TYPE};
use super::{indexed_header, local_reference, lp_ascii, lp_utf16};
use cadmpeg_f3d_native::records::body_ownership::COMPONENT_GUID;
use cadmpeg_f3d_native::records::feature::assembly_features::OCCURRENCE_PLACEMENT_TYPE_GUID;
use cadmpeg_f3d_native::records::feature::occurrence_transfer::{CONTEXT_TYPE, OWNER_TYPE};

pub(crate) const INNER_CONTEXT: &str = "00000000-0000-4000-8000-000000000200";
pub(crate) const STEPS: [u32; 4] = [710, 711, 720, 721];

pub(crate) fn document() -> Vec<u8> {
    let mut bulk = Vec::new();
    let mut records = Vec::new();
    let mut secondary = Vec::new();
    let mut header = |bulk: &mut Vec<u8>, tag, record| {
        records.push((u64::from(record), u64::try_from(bulk.len()).unwrap()));
        indexed_header(bulk, tag, record);
    };
    for (component, root, context) in [
        (100, 101, "00000000-0000-4000-8000-000000000100"),
        (200, 201, INNER_CONTEXT),
    ] {
        header(&mut bulk, *b"256", component);
        bulk.extend(local_reference(root));
        lp_utf16(&mut bulk, context);
    }
    header(&mut bulk, *b"257", 400);
    bulk.extend(0_u32.to_le_bytes());
    lp_ascii(&mut bulk, "rootInstance");
    bulk.push(1);
    bulk.extend(1_u32.to_le_bytes());
    bulk.extend(local_reference(100));
    bulk.extend([0; 5]);

    header(&mut bulk, *b"258", 500);
    bulk.extend([0; crate::design::body::GENERATED_BODY_MAP_ZERO_PREFIX_LEN]);
    bulk.extend(2_u32.to_le_bytes());
    for (key, body) in [(0_u64, 350_u64), (1, 351)] {
        bulk.extend(key.to_le_bytes());
        bulk.extend(body.to_le_bytes());
    }
    bulk.extend(1793_u64.to_le_bytes());
    bulk.extend(0_u32.to_le_bytes());
    lp_utf16(&mut bulk, "BREP.components.smbh");
    for (body, container, component) in [(350, 501, 100), (351, 502, 200)] {
        header(&mut bulk, *b"261", body);
        header(&mut bulk, *b"260", container);
        bulk.extend(1_u32.to_le_bytes());
        for target in [body, component] {
            bulk.extend(local_reference(u64::from(target)));
        }
    }
    for (context, collection, component) in [(600, 610, 100), (601, 611, 200)] {
        header(&mut bulk, *b"262", context);
        bulk.extend(local_reference(u64::from(collection)));
        bulk.extend(local_reference(699));
        secondary.push((u64::from(context), u64::try_from(bulk.len()).unwrap()));
        indexed_header(&mut bulk, *b"265", context);
        bulk.extend([0; 8]);
        bulk.extend(local_reference(component));
        header(&mut bulk, *b"263", collection);
    }
    for (step, collection) in STEPS.into_iter().zip([610, 610, 611, 611]) {
        header(&mut bulk, *b"264", step);
        bulk.extend([0; 9]);
        lp_utf16(&mut bulk, "00000000-0000-0000-0000-000000000000");
        bulk.extend([0; 3]);
        bulk.extend(0_u32.to_le_bytes());
        bulk.extend(u32::MAX.to_le_bytes());
        lp_utf16(&mut bulk, "Extrude");
        bulk.extend(item_tail(Tail::Plain78, APPLIED));
        secondary.push((u64::from(step), u64::try_from(bulk.len()).unwrap()));
        indexed_header(&mut bulk, *b"265", step);
        bulk.extend([0; 8]);
        bulk.extend(local_reference(collection));
    }
    let mut types = vec![
        (COMPONENT_GUID, "", 2, "Component", &[100, 200][..]),
        (
            OCCURRENCE_PLACEMENT_TYPE_GUID,
            "",
            2,
            "Component",
            &[400][..],
        ),
        (
            crate::design::body::BODY_MAP_CARRIER_TYPE_GUID,
            crate::design::body::BODY_MAP_CARRIER_BASE_TYPE_GUID,
            crate::design::body::BODY_MAP_CARRIER_TYPE_VERSION,
            "Body",
            &[500][..],
        ),
        (
            "00000000-0000-4000-8000-000000000011",
            "21F379C8-CAFD-4985-B461-767673A4C502",
            2,
            "Component",
            &[101, 201][..],
        ),
        container_type(&[501, 502]),
        (
            body_type().0,
            body_type().1,
            body_type().2,
            "Body",
            &[350, 351][..],
        ),
        (CONTEXT_TYPE, "", 2, "Fusion", &[600, 601][..]),
        (OWNER_TYPE, "", 0, "Fusion", &[610, 611][..]),
        (
            crate::design::decode::body_consumers::EXTRUDE_TYPE_GUID,
            "",
            8,
            "Fusion",
            &[710, 711, 720, 721][..],
        ),
        (
            "CB844AB6-240D-4FC9-9C9F-3679DC896D6F",
            "",
            0,
            "Fusion",
            &[][..],
        ),
    ];
    for &(guid, version, module) in MARKED {
        types.push((guid, "", version, module, &[]));
    }
    let items = STEPS.map(u64::from);
    append_timeline_of(&mut bulk, &mut records, types.len(), &items);
    types.push(TIMELINE_TYPE);
    let meta = with_secondary_records(design_metastream_with_records(&types, &records), &secondary);
    let smbh = triangle_bodies_smbh(&[
        TriangleBody {
            key: 0,
            ..MODEL_BODY
        },
        TriangleBody {
            key: 1,
            ..MODEL_BODY
        },
    ]);
    f3d_with_breps_and_design(&[("BREP.components.smbh", &smbh)], &bulk, &meta)
}
