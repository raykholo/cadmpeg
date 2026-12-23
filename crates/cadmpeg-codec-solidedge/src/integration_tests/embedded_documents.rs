// SPDX-License-Identifier: Apache-2.0
//! Bodies of an assembly and of the document that it embeds
//! (`docs/formats/solidedge.md` §9.17 and §10).

use cadmpeg_ir::design::selection::{OccurrencePath, PathStep, StepRef};
use cadmpeg_ir::math::Point3;
use cadmpeg_ir::products::{ProductDefinition, Storage};

use super::*;
use crate::loss::SolidEdgeLossCode;
use test_support::{BodyCopySpec, EmbeddedSpec, OccurrenceSpec};

const EPS_POINT_MM: f64 = 1.0e-9;
const EMBEDDED_SITE: u32 = 60;

fn decode(bytes: Vec<u8>) -> cadmpeg_ir::codec::DecodeResult {
    SolidEdgeCodec
        .decode(&mut Cursor::new(bytes), &DecodeOptions::default())
        .unwrap()
}

/// An occurrence turned by 90 degrees about z and moved by (1, 2, 3) m.
fn occurrence() -> OccurrenceSpec {
    OccurrenceSpec {
        rotation: [0.0, 1.0, 0.0, -1.0, 0.0, 0.0, 0.0, 0.0, 1.0],
        translation: [1.0, 2.0, 3.0],
        ..OccurrenceSpec::at_identity(10, 50)
    }
}

fn copy() -> BodyCopySpec {
    BodyCopySpec {
        part: 20,
        reference: 21,
        node: 70,
        node_reference: 21,
    }
}

fn copied_body() -> Vec<u8> {
    test_support::role_partition_with_identifier(
        "MONIKER/BODY_ID_ATTRIB",
        "SE 9 Type94",
        Some(20.0),
    )
}

fn root(result: &cadmpeg_ir::codec::DecodeResult) -> &ProductDefinition {
    result
        .ir()
        .model
        .product_definitions
        .iter()
        .find(|definition| definition.is_root())
        .unwrap()
}

fn assert_valid(result: &cadmpeg_ir::codec::DecodeResult) {
    let mut ir = result.ir().clone();
    ir.source = None;
    let report = cadmpeg_ir::validate::validate_neutral(&ir).unwrap();
    assert!(report.is_ok(), "{:?}", report.findings);
}

#[test]
fn an_embedded_body_copy_is_an_instance_body_in_the_coordinates_of_its_document() {
    let result = decode(test_support::assembly_with_embedded_document(
        &occurrence(),
        EMBEDDED_SITE,
        &copy(),
        Some(copied_body()),
    ));
    let ir = result.ir();
    let [body] = &ir.geometry.bodies[..] else {
        panic!("one body: {:?}", ir.geometry.bodies);
    };
    let root = root(&result);
    assert!(root.bodies.is_empty());
    let [instance] = &root.instance_bodies[..] else {
        panic!("one instance entry: {:?}", root.instance_bodies);
    };
    assert_eq!(instance.bodies, std::slice::from_ref(&body.id));
    assert_eq!(
        instance.occurrence,
        OccurrencePath(vec![PathStep {
            occurrence: StepRef::Occurrence(root.occurrences[0].clone()),
            configuration: None,
        }])
    );
    // The part point (10, 0, 0) mm is at (0, 10, 0) R + t in the assembly.
    let point = body
        .transform
        .unwrap()
        .apply_point(Point3::new(1000.0, 2010.0, 3000.0))
        .unwrap()
        .get();
    for (value, expected) in [(point.x, 10.0), (point.y, 0.0), (point.z, 0.0)] {
        assert!(
            (value - expected).abs() < EPS_POINT_MM,
            "{value} {expected}"
        );
    }
    assert!(charged(
        &result,
        SolidEdgeLossCode::AssemblyInstanceBodyAssumed
    ));
    assert!(!charged(
        &result,
        SolidEdgeLossCode::AssemblyEmbeddedBodyUnlinked
    ));
    assert!(!charged(&result, SolidEdgeLossCode::BodyRoleAssumed));
    assert!(!charged(&result, SolidEdgeLossCode::BodiesPending));
    assert_valid(&result);
}

#[test]
fn an_embedded_body_without_a_mutual_link_belongs_to_an_unplaced_definition() {
    let result = decode(test_support::assembly_with_embedded_document(
        &occurrence(),
        EMBEDDED_SITE,
        &BodyCopySpec {
            node_reference: 22,
            ..copy()
        },
        Some(copied_body()),
    ));
    let ir = result.ir();
    let body = &ir.geometry.bodies[0];
    assert_eq!(body.transform, None);
    assert!(root(&result).bodies.is_empty());
    assert!(root(&result).instance_bodies.is_empty());
    let owner = ir
        .model
        .product_definitions
        .iter()
        .find(|definition| definition.bodies.contains(&body.id))
        .unwrap();
    assert_eq!(owner.storage, Storage::Embedded);
    assert!(ir.design.scopes[0].unproduced.contains(&body.id));
    assert!(ir
        .model
        .occurrences
        .iter()
        .all(|occurrence| occurrence.prototype != owner.id));
    assert!(charged(
        &result,
        SolidEdgeLossCode::AssemblyEmbeddedBodyUnlinked
    ));
    assert!(!charged(
        &result,
        SolidEdgeLossCode::AssemblyInstanceBodyAssumed
    ));
    assert_valid(&result);
}

#[test]
fn an_assembly_with_an_occurrence_reports_no_missing_body() {
    let without_body =
        test_support::assembly_with_embedded_document(&occurrence(), EMBEDDED_SITE, &copy(), None);
    let without_document = test_support::assembly_document(
        &[10],
        &[occurrence()],
        &[test_support::SiteSpec {
            id: 50,
            links: Some(["C:\\A\\PART.PAR", "PART.PAR"]),
            long: [None, None],
        }],
    );
    for bytes in [without_body, without_document] {
        let result = decode(bytes);
        assert!(result.ir().geometry.bodies.is_empty());
        assert_eq!(root(&result).occurrences.len(), 1);
        assert!(!charged(&result, SolidEdgeLossCode::BodiesPending));
        assert_valid(&result);
    }
}

#[test]
fn a_part_without_a_primary_partition_names_what_it_stores() {
    let result = decode(test_support::document(&[(
        "PARASOLID/SKETCH.P_B",
        test_support::sphere_partition(),
    )]));
    assert!(result.ir().geometry.bodies.is_empty());
    let loss = result
        .report()
        .losses
        .iter()
        .find(|loss| loss.code.local_code() == "body.decode-pending")
        .unwrap();
    assert!(loss.message.contains("PARASOLID/SKETCH.P_B"));
    assert!(loss.message.contains("0 body entry(ies)"));
}

/// A partition of one body with the identifier 20 and the role string
/// `SE 9 <role>`.
fn body_of_role(role: &str) -> Vec<u8> {
    test_support::role_partition_with_identifier(
        "MONIKER/BODY_ID_ATTRIB",
        &format!("SE 9 {role}"),
        Some(20.0),
    )
}

/// An assembly that embeds one document of the body `partition` and the
/// stream `parts_lite`.
fn embedding(partition: Vec<u8>, parts_lite: Option<Vec<u8>>) -> cadmpeg_ir::codec::DecodeResult {
    decode(test_support::assembly_with_embedded_documents(
        &occurrence(),
        &[EmbeddedSpec {
            site: EMBEDDED_SITE,
            copy: copy(),
            partition: Some(partition),
            parts_lite,
        }],
    ))
}

#[test]
fn an_entry_of_the_embedded_document_names_its_body() {
    let entry = test_support::body_entry(0x0010_0800, 1, 20, "Housing");
    let result = embedding(body_of_role("Type86"), Some(entry));
    let [body] = &result.ir().geometry.bodies[..] else {
        panic!("one body: {:?}", result.ir().geometry.bodies);
    };
    assert_eq!(body.name.as_deref(), Some("Housing"));
    assert_eq!(body.visible, Some(true));
    assert!(charged(&result, SolidEdgeLossCode::BodyNameAssumed));
    assert!(!charged(&result, SolidEdgeLossCode::BodyDisplayUnread));
    assert_valid(&result);
}

#[test]
fn a_copy_entry_states_the_display_of_an_embedded_body() {
    for (flags, visible) in [(0x0010_0800, true), (0x0010_0000, false)] {
        let entry = test_support::body_entry(flags, 4, 20, "Copy");
        let result = embedding(copied_body(), Some(entry));
        let body = &result.ir().geometry.bodies[0];
        assert_eq!(body.visible, Some(visible));
        assert_eq!(body.name, None);
        assert_eq!(root(&result).instance_bodies.len(), 1);
        assert!(charged(&result, SolidEdgeLossCode::BodyDisplayAssumed));
        assert!(!charged(&result, SolidEdgeLossCode::BodyDisplayUnread));
        assert_valid(&result);
    }
}

#[test]
fn a_construction_body_of_an_embedded_document_is_no_body_of_the_occurrence() {
    // The role string of the first body states no role number.
    for (partition, entry) in [
        (
            test_support::role_partition_with_identifier(
                "MONIKER/BODY_ID_ATTRIB",
                "SE 9",
                Some(20.0),
            ),
            test_support::older_body_entry(0x0800, 2, 20),
        ),
        (
            body_of_role("Type96"),
            test_support::body_entry(0x0010_0800, 2, 20, "Construction"),
        ),
    ] {
        let result = embedding(partition, Some(entry));
        let ir = result.ir();
        let body = &ir.geometry.bodies[0];
        assert_eq!(body.transform, None);
        assert!(root(&result).bodies.is_empty());
        assert!(root(&result).instance_bodies.is_empty());
        let owner = ir
            .model
            .product_definitions
            .iter()
            .find(|definition| definition.bodies.contains(&body.id))
            .unwrap();
        assert_eq!(owner.storage, Storage::Embedded);
        assert!(charged(&result, SolidEdgeLossCode::BodyConstruction));
        assert!(!charged(
            &result,
            SolidEdgeLossCode::AssemblyEmbeddedBodyUnlinked
        ));
        assert!(!charged(
            &result,
            SolidEdgeLossCode::AssemblyInstanceBodyAssumed
        ));
        assert_valid(&result);
    }
}

#[test]
fn an_embedded_body_without_an_entry_reports_its_unread_display() {
    let other = test_support::body_entry(0x0010_0800, 4, 21, "Copy");
    for (parts_lite, reason) in [
        (None, "is absent"),
        (Some(Vec::new()), "is present but empty"),
        (Some(other), "match no body entry"),
    ] {
        let result = embedding(copied_body(), parts_lite);
        assert_eq!(result.ir().geometry.bodies[0].visible, None);
        let unread: Vec<_> = result
            .report()
            .losses
            .iter()
            .filter(|loss| loss.code.local_code() == "body.display-unread")
            .collect();
        let [loss] = &unread[..] else {
            panic!("one loss for {reason}: {unread:?}");
        };
        assert!(loss.message.contains(reason), "{}", loss.message);
        assert!(loss.message.contains("JSite60"), "{}", loss.message);
    }
}

#[test]
fn an_embedded_document_without_a_body_reports_no_unread_display() {
    let result = decode(test_support::assembly_with_embedded_document(
        &occurrence(),
        EMBEDDED_SITE,
        &copy(),
        None,
    ));
    assert!(!charged(&result, SolidEdgeLossCode::BodyDisplayUnread));
}

#[test]
fn equal_identifiers_of_two_embedded_documents_read_their_own_entries() {
    let document = |site: u32, node: u32, flags: u32, name: &str| EmbeddedSpec {
        site,
        copy: BodyCopySpec { node, ..copy() },
        partition: Some(body_of_role("Type86")),
        parts_lite: Some(test_support::body_entry(flags, 1, 20, name)),
    };
    let result = decode(test_support::assembly_with_embedded_documents(
        &occurrence(),
        &[
            document(EMBEDDED_SITE, 70, 0x0010_0800, "First"),
            document(EMBEDDED_SITE + 1, 71, 0x0010_0000, "Second"),
        ],
    ));
    let mut states: Vec<_> = result
        .ir()
        .geometry
        .bodies
        .iter()
        .map(|body| (body.name.as_deref(), body.visible))
        .collect();
    states.sort_unstable();
    assert_eq!(
        states,
        [(Some("First"), Some(true)), (Some("Second"), Some(false))]
    );
}
