// SPDX-License-Identifier: Apache-2.0
//! Bodies of an assembly and of the document that it embeds
//! (`docs/formats/solidedge.md` §9.17 and §10).

use cadmpeg_ir::design::selection::{OccurrencePath, PathStep, StepRef};
use cadmpeg_ir::math::Point3;
use cadmpeg_ir::products::{ProductDefinition, Storage};

use super::*;
use crate::loss::SolidEdgeLossCode;
use test_support::{BodyCopySpec, OccurrenceSpec};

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
        embassy: None,
        cutouts: Vec::new(),
    }
}

/// The assembly of [`occurrence`] with a copy of its body that `cutouts`
/// change.
fn with_cutouts(
    embassy: Option<u32>,
    cutouts: &[(u32, u32, u32)],
) -> cadmpeg_ir::codec::DecodeResult {
    let result = decode(test_support::assembly_with_embedded_document(
        &occurrence(),
        EMBEDDED_SITE,
        &BodyCopySpec {
            embassy,
            cutouts: cutouts.to_vec(),
            ..copy()
        },
        Some(copied_body()),
    ));
    assert_valid(&result);
    result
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

#[test]
fn an_occurrence_shows_the_copy_that_an_active_cutout_changes() {
    for embassy in [None, Some(10)] {
        // The second case has a suppressed cutout before the active cutout.
        for cutouts in [&[(30, 20, 0)][..], &[(30, 20, 0x10), (31, 30, 0)]] {
            let result = with_cutouts(embassy, cutouts);
            let body = &result.ir().geometry.bodies[0];
            let [instance] = &root(&result).instance_bodies[..] else {
                panic!("one instance entry")
            };
            assert_eq!(instance.bodies, std::slice::from_ref(&body.id));
            let point = body
                .transform
                .unwrap()
                .apply_point(Point3::new(1000.0, 2010.0, 3000.0))
                .unwrap()
                .get();
            assert!((point.x - 10.0).abs() < EPS_POINT_MM);
            assert!(!charged(
                &result,
                SolidEdgeLossCode::AssemblyInstanceBodyAssumed
            ));
            assert!(!charged(
                &result,
                SolidEdgeLossCode::AssemblyEmbeddedBodyUnlinked
            ));
        }
    }
}

#[test]
fn an_occurrence_of_a_suppressed_cutout_shows_the_body_of_its_document() {
    for embassy in [None, Some(10)] {
        for cutouts in [&[(30, 20, 0x10)][..], &[(30, 20, 0x10), (31, 30, 0x58)]] {
            let result = with_cutouts(embassy, cutouts);
            let body = &result.ir().geometry.bodies[0];
            assert!(root(&result).instance_bodies.is_empty());
            assert!(root(&result).bodies.is_empty());
            let owner = result
                .ir()
                .model
                .product_definitions
                .iter()
                .find(|definition| definition.bodies.contains(&body.id))
                .unwrap();
            assert_eq!(owner.storage, Storage::Embedded);
            assert!(charged(
                &result,
                SolidEdgeLossCode::AssemblyInstanceBodyAssumed
            ));
            assert!(!charged(
                &result,
                SolidEdgeLossCode::AssemblyEmbeddedBodyUnlinked
            ));
        }
    }
}

#[test]
fn a_cutout_without_a_chain_to_a_copy_leaves_the_shown_body_assumed() {
    // A missing predecessor and a cycle.
    for other in [(31, 77, 0x10), (31, 31, 0x10)] {
        let result = with_cutouts(None, &[(30, 20, 0x10), other]);
        assert_eq!(root(&result).instance_bodies.len(), 1);
        assert!(charged(
            &result,
            SolidEdgeLossCode::AssemblyInstanceBodyAssumed
        ));
    }
}

#[test]
fn an_embassy_that_names_no_occurrence_links_no_copy() {
    let result = with_cutouts(Some(77), &[(30, 20, 0)]);
    assert!(root(&result).instance_bodies.is_empty());
    assert!(charged(
        &result,
        SolidEdgeLossCode::AssemblyEmbeddedBodyUnlinked
    ));
}
