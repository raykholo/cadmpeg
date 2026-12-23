// SPDX-License-Identifier: Apache-2.0
use super::*;
use cadmpeg_ir::design::dimension::Dimension;
use cadmpeg_ir::design::feature::{Feature, FeatureOperation, OperationFamily};
use cadmpeg_ir::topology::Unstated;

/// The object identifier of the construction.
const CONSTRUCTION: u32 = 10;

/// A document that lists a protrusion and a construction of `function` with
/// state word `state` and the first `slots` bytes after its name.
fn decoded(function: &str, state: u32, slots: usize) -> cadmpeg_ir::codec::DecodeResult {
    use test_support::{
        cluster_and_map, construction_body, document, navigator_body, part_body, type_table, Object,
    };
    let mut offset = construction_body(function, state);
    let end = offset.len();
    offset.resize(end + 128, 0);
    for (slot, id) in [(40, 11_u32), (68, 12), (96, 14), (124, 13)] {
        offset[end + slot..end + slot + 4].copy_from_slice(&id.to_le_bytes());
    }
    offset.truncate(end + slots);
    let mut dimension = vec![0; 182];
    for (at, value) in [(116, 1_u32), (120, 11), (170, 11)] {
        dimension[at..at + 4].copy_from_slice(&value.to_le_bytes());
    }
    dimension[174..182].copy_from_slice(&0.025_f64.to_le_bytes());
    // One cylindrical face of radius 5 mm about the z axis (§7.6).
    let face = test_support::face_record(23, [0.0; 3], 0.005);
    let proxy = test_support::topology_proxy(1, 10, 1, &face)[8..].to_vec();
    let mut objects = Vec::new();
    for id in 1..=3 {
        objects.push(Object {
            id,
            form: 0,
            flags: 0,
            body: vec![0; 8],
        });
    }
    for (id, form, body) in [
        (CONSTRUCTION, 1, offset),
        (11, 2, part_body("JMProtrusionFunction")),
        (12, 3, proxy),
        (13, 4, dimension),
        (14, 6, 2.0_f64.to_le_bytes().to_vec()),
        (5000, 5, navigator_body([1, 2, 3], &[11, CONSTRUCTION])),
    ] {
        objects.push(Object {
            id,
            form,
            flags: 0,
            body,
        });
    }
    let (cluster, map) = cluster_and_map(&objects);
    let bytes = document(&[
        ("PSMcluster0", cluster),
        ("PSMspacemap/0x00000000", map),
        (
            "PSMtypetable",
            type_table(
                &[
                    "ReferencePlaneObject",
                    "CLSID_JMConstruction",
                    "CLSID_JMPart",
                    "CLSID_JMTopologyProxy",
                    "CLSID_JDim",
                    "FeatureNavigatorObject",
                    "Double Value Object",
                ],
                &[],
            ),
        ),
    ]);
    let result = SolidEdgeCodec
        .decode(&mut Cursor::new(bytes), &DecodeOptions::default())
        .unwrap();
    let mut ir = result.ir().clone();
    ir.source = None;
    let report = cadmpeg_ir::validate::validate_neutral(&ir).unwrap();
    assert!(
        !report
            .findings
            .iter()
            .any(|f| f.severity >= cadmpeg_ir::report::Severity::Error),
        "{:?}",
        report.findings
    );
    result
}

fn construction(result: &cadmpeg_ir::codec::DecodeResult) -> &Feature {
    result
        .ir()
        .design
        .features
        .iter()
        .find(|f| f.id == crate::features::feature_id(CONSTRUCTION))
        .unwrap()
}

fn charges(result: &cadmpeg_ir::codec::DecodeResult, code: &str) -> bool {
    result
        .report()
        .losses
        .iter()
        .any(|l| l.code.local_code() == code)
}

#[test]
fn construction_offset_decodes_and_checks() {
    let result = decoded("JMOffsetSurfaceAssocFunc", 0, 128);
    let feature = construction(&result);
    assert_eq!(feature.unstated, None);
    assert!(matches!(
        feature.definition.operation,
        FeatureOperation::Offset(_)
    ));
    assert_eq!(feature.suppressed, Some(Dimension::Literal(false)));
    assert!(charges(&result, "feature.construction-offset-assumed"));
    assert!(charges(&result, "feature.construction-state-assumed"));
    assert!(!charges(&result, "feature.kind-unknown"));
}

#[test]
fn construction_state_word_states_suppression() {
    let result = decoded("JMOffsetSurfaceAssocFunc", 0x10, 128);
    assert_eq!(
        construction(&result).suppressed,
        Some(Dimension::Literal(true))
    );
}

#[test]
fn construction_offset_truncated_distance_retains_unstated_feature() {
    let result = decoded("JMOffsetSurfaceAssocFunc", 0, 127);
    let feature = construction(&result);
    assert_eq!(feature.unstated, Some(Unstated::Members));
    assert!(matches!(
        feature.definition.operation,
        FeatureOperation::Unresolved {
            family: OperationFamily::Offset,
            ..
        }
    ));
    assert!(charges(&result, "feature.construction-offset-unread"));
}

#[test]
fn a_construction_of_another_function_stays_native_under_its_name() {
    for function in ["JMMysteryFunction", "JMPartCopyFunction"] {
        let result = decoded(function, 0, 128);
        let FeatureOperation::Native { kind, .. } = &construction(&result).definition.operation
        else {
            panic!("expected a native operation");
        };
        assert_eq!(kind.as_str(), format!("solidedge:{function}"));
        assert!(charges(&result, "feature.kind-unknown"));
    }
}

/// A decoded part with the offset surface 10 on the protrusion 11, the given
/// body records, and one saved construction body with the identifier 11.
fn offset_with_body_records(records: &[Vec<u8>]) -> cadmpeg_ir::codec::DecodeResult {
    use test_support::{
        cluster_and_map, construction_body, document, navigator_body, part_body, part_owner_bodies,
        role_partition_with_identifier, type_table, Object,
    };
    let mut offset = construction_body("JMOffsetSurfaceAssocFunc", 0);
    let end = offset.len();
    offset.resize(end + 128, 0);
    for (slot, id) in [(40, 11_u32), (68, 12), (124, 13)] {
        offset[end + slot..end + slot + 4].copy_from_slice(&id.to_le_bytes());
    }
    let mut dimension = vec![0; 182];
    for (at, value) in [(116, 1_u32), (120, 11), (170, 11)] {
        dimension[at..at + 4].copy_from_slice(&value.to_le_bytes());
    }
    dimension[174..182].copy_from_slice(&0.025_f64.to_le_bytes());
    let objects = [
        (1, 0, vec![0; 8]),
        (2, 0, vec![0; 8]),
        (3, 0, vec![0; 8]),
        (10, 1, offset),
        (11, 2, part_body("JMProtrusionFunction")),
        (12, 3, vec![]),
        (13, 4, dimension),
        (14, 6, part_owner_bodies(3, records).split_off(8)),
        (5000, 5, navigator_body([1, 2, 3], &[11, 10])),
    ]
    .map(|(id, form, body)| Object {
        id,
        form,
        flags: 0,
        body,
    });
    let (cluster, map) = cluster_and_map(&objects);
    let types = type_table(
        &[
            "ReferencePlaneObject",
            "CLSID_JMConstruction",
            "CLSID_JMPart",
            "CLSID_JMTopologyProxy",
            "CLSID_JDim",
            "FeatureNavigatorObject",
            "CLSID_JMPartOwner",
        ],
        &[],
    );
    let partition =
        role_partition_with_identifier("MONIKER/BODY_ID_ATTRIB", "SE 7.0.0.1 Type96", Some(11.0));
    let bytes = document(&[
        ("PSMcluster0", cluster),
        ("PSMspacemap/0x00000000", map),
        ("PSMtypetable", types),
        ("PARASOLID/STREAM0.P_B", partition),
    ]);
    SolidEdgeCodec
        .decode(&mut Cursor::new(bytes), &DecodeOptions::default())
        .unwrap()
}

/// The stored identifiers and the resolved entities of the option
/// `result_body` of the offset 10.
fn result_picks(
    result: &cadmpeg_ir::codec::DecodeResult,
) -> Vec<(
    Option<cadmpeg_ir::design::names::NativeNameValue>,
    Option<Vec<cadmpeg_ir::design::refs::EntityRef>>,
)> {
    use cadmpeg_ir::design::feature::FeatureOperation;
    use cadmpeg_ir::design::options::NativeOption;
    use cadmpeg_ir::design::selection::Picks;
    let feature = result
        .ir()
        .design
        .features
        .iter()
        .find(|feature| feature.id == crate::features::feature_id(10))
        .unwrap();
    let FeatureOperation::Offset(offset) = &feature.definition.operation else {
        panic!("expected an offset");
    };
    offset
        .native_options
        .iter()
        .filter(|(name, _)| name.as_str() == "solidedge:result_body")
        .flat_map(|(_, option)| {
            let NativeOption::Selection(selection) = option else {
                panic!("expected a selection");
            };
            let Picks::Named(picks) = &selection.picks else {
                panic!("expected named picks");
            };
            assert!(!picks.as_slice().is_empty());
            picks.as_slice()
        })
        .map(|pick| {
            (
                pick.native.as_ref().map(|name| name.value.clone()),
                pick.resolved.clone(),
            )
        })
        .collect()
}

#[test]
fn an_offset_states_the_construction_body_whose_record_names_it() {
    use cadmpeg_ir::design::names::NativeNameValue;
    use cadmpeg_ir::design::refs::EntityRef;
    use test_support::{body_record, named_creator_body_record};
    let unread = |result: &cadmpeg_ir::codec::DecodeResult| {
        result
            .report()
            .losses
            .iter()
            .any(|loss| loss.code.local_code() == "feature.result-body-unread")
    };
    // The record of `named_creator_body_record` states the body 11, and the
    // record of `body_record` the body 1.
    let result = offset_with_body_records(&[named_creator_body_record(2, 10)]);
    let body = EntityRef::Body(result.ir().geometry.bodies[0].id.clone());
    assert_eq!(
        result_picks(&result),
        [(Some(NativeNameValue::Integers(vec![11])), Some(vec![body]))]
    );
    assert!(!unread(&result));
    let report = cadmpeg_ir::validate::validate_neutral(result.ir()).unwrap();
    assert!(report.is_ok(), "{:?}", report.findings);

    let result = offset_with_body_records(&[body_record(2, 0x0c, 10, &[10], "")]);
    assert_eq!(
        result_picks(&result),
        [(Some(NativeNameValue::Integers(vec![1])), None)]
    );
    assert!(unread(&result));

    for other in [
        body_record(1, 0x0c, 10, &[10], ""),
        named_creator_body_record(2, 15),
    ] {
        let result = offset_with_body_records(&[other]);
        assert!(result_picks(&result).is_empty());
        assert!(!unread(&result));
    }
}

/// A document whose offset surface takes the faces of `proxy`.
fn offset_of_faces(proxy: &[u8]) -> cadmpeg_ir::codec::DecodeResult {
    use test_support::{
        cluster_and_map, construction_body, document, navigator_body, part_body, type_table, Object,
    };
    let mut offset = construction_body("JMOffsetSurfaceAssocFunc", 0);
    let end = offset.len();
    offset.resize(end + 128, 0);
    for (slot, id) in [(40, 11_u32), (68, 12), (124, 13)] {
        offset[end + slot..end + slot + 4].copy_from_slice(&id.to_le_bytes());
    }
    let mut dimension = vec![0; 182];
    for (at, value) in [(116, 1_u32), (120, 11), (170, 11)] {
        dimension[at..at + 4].copy_from_slice(&value.to_le_bytes());
    }
    dimension[174..182].copy_from_slice(&0.025_f64.to_le_bytes());
    let objects: Vec<_> = [
        (1, 0, vec![0; 8]),
        (2, 0, vec![0; 8]),
        (3, 0, vec![0; 8]),
        (10, 1, offset),
        (11, 2, part_body("JMProtrusionFunction")),
        (12, 3, proxy[8..].to_vec()),
        (13, 4, dimension),
        (5000, 5, navigator_body([1, 2, 3], &[11, 10])),
    ]
    .into_iter()
    .map(|(id, form, body)| Object {
        id,
        form,
        flags: 0,
        body,
    })
    .collect();
    let (cluster, map) = cluster_and_map(&objects);
    let types = type_table(
        &[
            "ReferencePlaneObject",
            "CLSID_JMConstruction",
            "CLSID_JMPart",
            "CLSID_JMTopologyProxy",
            "CLSID_JDim",
            "FeatureNavigatorObject",
        ],
        &[],
    );
    let bytes = document(&[
        ("PSMcluster0", cluster),
        ("PSMspacemap/0x00000000", map),
        ("PSMtypetable", types),
    ]);
    SolidEdgeCodec
        .decode(&mut Cursor::new(bytes), &DecodeOptions::default())
        .unwrap()
}

#[test]
fn construction_offset_states_each_face_that_its_proxy_counts() {
    use cadmpeg_ir::design::feature::FeatureOperation;
    use cadmpeg_ir::design::selection::Picks;
    let faces = [
        test_support::face_record(14, [0.0; 3], 1.0),
        test_support::face_record(23, [0.0; 3], 0.005),
    ]
    .concat();
    for (count, unstated) in [
        (2, None),
        (3, Some(cadmpeg_ir::topology::Unstated::Members)),
    ] {
        let result = offset_of_faces(&test_support::topology_proxy(10, 1, count, &faces));
        let feature = result
            .ir()
            .design
            .features
            .iter()
            .find(|feature| feature.id == crate::features::feature_id(10))
            .unwrap();
        assert_eq!(feature.unstated, unstated);
        assert_eq!(
            result
                .report()
                .losses
                .iter()
                .any(|loss| loss.code.local_code() == "feature.selection-unread"),
            unstated.is_some()
        );
        let FeatureOperation::Offset(offset) = &feature.definition.operation else {
            panic!("expected an offset")
        };
        let Picks::Named(picks) = &offset.sets[0].faces.picks else {
            panic!("expected named faces")
        };
        assert_eq!(picks.as_slice().len(), 2);
        let mut ir = result.ir().clone();
        ir.source = None;
        let report = cadmpeg_ir::validate::validate_neutral(&ir).unwrap();
        assert!(!report
            .findings
            .iter()
            .any(|finding| finding.severity >= cadmpeg_ir::report::Severity::Error));
    }
}
