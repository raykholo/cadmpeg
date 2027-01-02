// SPDX-License-Identifier: Apache-2.0
//! End-to-end contract for the construction order of the features of a part.

use cadmpeg_ir::design::container::Container;
use cadmpeg_ir::design::refs::Member;
use cadmpeg_test_support::losses::charged_kind;

use crate::loss::NxLossCode;
use crate::test_support::decode_prt;
use crate::test_support::test_om::composed_feature_history_payload;
use crate::test_support::test_prt::ug_part_prt;

const CTC_03: &[u8] =
    include_bytes!("../../../../corpus/nist-pmi/nx/nist_ctc_03_asme1_nx1980_rc.prt");

/// The labels of the features of a part, in the order of its timeline.
fn timeline(bytes: Vec<u8>) -> Vec<String> {
    let result = decode_prt(bytes);
    let design = &result.ir().design;
    let [Container::Ordered { members, .. }] = design.containers.as_slice() else {
        panic!("one timeline");
    };
    members
        .iter()
        .map(|member| {
            let Member::Feature(id) = member else {
                panic!("a timeline of features");
            };
            let feature = design.features.iter().find(|feature| feature.id == *id);
            feature
                .and_then(|feature| feature.name.clone())
                .expect("an operation label")
        })
        .collect()
}

fn first(labels: &[String], label: &str) -> Option<usize> {
    labels.iter().position(|other| other == label)
}

#[test]
fn ctc_03_features_follow_the_chain_of_its_operations() {
    let labels = timeline(CTC_03.to_vec());
    // Nine more operations are the instances of patterns.
    assert_eq!(labels.len(), 109);
    assert_eq!(
        labels[..7],
        [
            "DATUM_CSYS",
            "DATUM_CSYS",
            "SKETCH",
            "EXTRUDE",
            "DATUM_PLANE",
            "DATUM_CSYS",
            "SKETCH"
        ]
    );
    // The stand-in record of the part is no step of the construction.
    assert_eq!(first(&labels, "DELETE"), None);
    assert!(first(&labels, "EXTRUDE") < first(&labels, "HOLE PACKAGE"));
}

#[test]
fn a_delete_of_a_body_outside_the_chain_leaves_the_order_by_offset() {
    /// Zero bytes in the payload of the `DELETE`, which has the second lowest offset.
    const ZEROS: std::ops::Range<usize> = 656_911..656_916;
    let mut bytes = CTC_03.to_vec();
    assert_eq!(bytes[ZEROS], [0; 5]);
    // A primary-body field.
    bytes[ZEROS].copy_from_slice(&[0x01, 0x02, 0x10, 0x41, 0xff]);
    let labels = timeline(bytes);
    assert_eq!(labels.len(), 119);
    assert_eq!(first(&labels, "DELETE"), Some(117));
    assert!(first(&labels, "HOLE PACKAGE") < first(&labels, "EXTRUDE"));
}

/// The losses of operations that do not read and of an assumed order.
fn order_losses(bytes: Vec<u8>) -> [Vec<String>; 2] {
    let result = decode_prt(bytes);
    [
        NxLossCode::OperationHeaderUnread,
        NxLossCode::OperationOrderAssumed,
    ]
    .map(|code| {
        let charged = charged_kind(&result.report().losses, &code.kind());
        charged.into_iter().map(str::to_owned).collect()
    })
}

#[test]
fn an_operation_that_does_not_read_and_an_assumed_order_are_losses() {
    // The header of the first operation in the chain, and one of a later one.
    const FIRST: usize = 656_698;
    const LATER: usize = 656_950;
    let none = [const { Vec::<String>::new() }; 2];
    assert_eq!(order_losses(CTC_03.to_vec()), none);
    // Without its first operation, the chain still has all others.
    for (marker, gives_order) in [(FIRST, true), (LATER, false)] {
        let mut part = CTC_03.to_vec();
        assert_eq!(part[marker..marker + 5], [0x80, 0xcd, 0x01, 0x04, 0x01]);
        part[marker + 3] = 0x05;
        let [unread, assumed] = order_losses(part);
        let [unread] = unread.as_slice() else {
            panic!("one loss: {unread:?}");
        };
        assert!(unread.contains(" 1 NX feature operation(s)"), "{unread}");
        assert_eq!(assumed.is_empty(), gives_order);
        for loss in assumed {
            // 118 of the 119 operations read.
            assert!(loss.contains(" 118 operation(s) of 1 "), "{loss}");
        }
    }
}

/// A made-up history has no table of objects, so its links give no order.
#[test]
fn an_operation_with_the_status_bit_is_a_feature() {
    let header = b"\x80\xcd\x01\x80\x83\x01\x2f\xa4\x7a\xe1\x47\xae\x14\x7b\xff\xff";
    let second = [&header[..], &[0xff; 4], b"\x03\x08SKETCH\0tail"].concat();
    for (payload, labels, flagged) in [
        (b"owned".to_vec(), vec!["BLOCK"], 0),
        (second, vec!["SKETCH", "BLOCK"], 1),
    ] {
        let operations = [(&[0xff; 4][..], "BLOCK", payload)];
        let part = ug_part_prt(composed_feature_history_payload(&operations, &[]));
        assert_eq!(timeline(part.clone()), labels);
        let [unread, assumed] = order_losses(part.clone());
        assert_eq!(unread, [""; 0]);
        // One operation has no order.
        assert_eq!(assumed.len(), labels.len() - 1);
        let result = decode_prt(part);
        let omitted = charged_kind(
            &result.report().losses,
            &NxLossCode::FeatureStateOmitted.kind(),
        );
        let omitted = omitted
            .iter()
            .filter(|loss| loss.contains("status bit 128"));
        assert_eq!(omitted.count(), flagged);
    }
}

/// The same operation with a real of one byte in its header. The header ends at
/// the same place, so that the chain and the payload stay as they are.
#[test]
fn a_header_with_a_short_real_gives_the_same_operation() {
    const MARKER: [u8; 5] = [0x80, 0xcd, 0x01, 0x04, 0x01];
    /// The header of an `EXTRACT_FACE`.
    const HEADER: usize = 656_950;
    let mut part = CTC_03.to_vec();
    assert_eq!(part[HEADER..HEADER + 5], MARKER);
    let start = [&[0x00; 7][..], &MARKER, &[0x03, 0xff, 0xff]].concat();
    part[HEADER..HEADER + start.len()].copy_from_slice(&start);
    assert_eq!(timeline(part.clone()), timeline(CTC_03.to_vec()));
    assert_eq!(order_losses(part), [const { Vec::<String>::new() }; 2]);
}
