// SPDX-License-Identifier: Apache-2.0
//! End-to-end contract for the rows of a link table that lead out of the part.

use cadmpeg_ir::codec::DecodeResult;
use cadmpeg_ir::design::construction::{
    Construction, ConstructionInput, ConstructionKind, InputReference,
};
use cadmpeg_ir::design::feature::FeatureOperation;
use cadmpeg_ir::design::ops::datum::DatumElement;
use cadmpeg_ir::design::selection::Picks;
use cadmpeg_test_support::losses::charged_kind;

use crate::loss::NxLossCode;
use crate::test_support::decode_prt;

const CTC_03: &[u8] =
    include_bytes!("../../../../corpus/nist-pmi/nx/nist_ctc_03_asme1_nx1980_rc.prt");
/// The first link row of the feature history.
const FIRST_ROW: usize = 695_520;
/// The entry of section 1 in the external references of the feature history.
const FIRST_SECTION: usize = 1_007_550;
/// The two entries in the external references of the model section.
const MODEL_SECTIONS: [usize; 2] = [1_004_851, 1_006_197];

/// The places of the datums that have one, and the number of sketch entities.
fn placed(result: &DecodeResult) -> (Vec<String>, usize) {
    fn place<K: ConstructionKind>(datum: &Construction<K>) -> Option<String> {
        datum.resolved.as_ref().map(|place| format!("{place:?}"))
    }
    let design = &result.ir().design;
    let places = design.features.iter().filter_map(|feature| {
        let FeatureOperation::Datum(datum) = &feature.definition.operation else {
            return None;
        };
        match &datum.element {
            DatumElement::Plane(plane) => place(plane),
            DatumElement::Frame(frame) => place(frame),
            _ => None,
        }
    });
    (places.collect(), design.sketch_entities.len())
}

/// The number of inputs of datums with a reference.
fn inputs(result: &DecodeResult) -> usize {
    let features = result.ir().design.features.iter();
    let inputs = features.map(|feature| match &feature.definition.operation {
        FeatureOperation::Datum(datum) => match &datum.element {
            DatumElement::Plane(plane) => referring(&plane.inputs),
            DatumElement::Frame(frame) => referring(&frame.inputs),
            _ => 0,
        },
        _ => 0,
    });
    inputs.sum()
}

fn referring(inputs: &[ConstructionInput]) -> usize {
    let refers = |input: &&ConstructionInput| match &input.reference {
        Some(InputReference::Picks(selection)) => matches!(selection.picks, Picks::Named(_)),
        Some(InputReference::Built(_)) => true,
        None => false,
    };
    inputs.iter().filter(refers).count()
}

#[test]
fn a_row_to_a_section_that_does_not_exist_does_not_shift_the_others() {
    let expected = placed(&decode_prt(CTC_03.to_vec()));
    // The coordinate systems and planes of the part.
    assert!(expected.0.len() >= 27 && expected.1 > 0);
    assert_eq!(CTC_03[FIRST_ROW..FIRST_ROW + 2], [0x05, 0x01]);
    for section in [0x03, 0xff] {
        let mut part = CTC_03.to_vec();
        part[FIRST_ROW + 1] = section;
        assert_eq!(placed(&decode_prt(part)), expected);
    }
}

#[test]
fn a_row_to_another_part_names_no_object_of_this_part() {
    assert_eq!(CTC_03[FIRST_SECTION..FIRST_SECTION + 5], [1, 0, 0, 0, 0]);
    let mut part = CTC_03.to_vec();
    part[FIRST_SECTION + 1] = 1;
    assert_eq!(placed(&decode_prt(part)), (Vec::new(), 0));
}

/// The model section has rows of its own: they name what a datum refers to.
#[test]
fn a_model_row_to_another_part_names_no_object_of_this_part() {
    let unread = |part: Vec<u8>| {
        let result = decode_prt(part);
        let losses = &result.report().losses;
        let kind = NxLossCode::FeatureDatumInputUnread.kind();
        let charged = charged_kind(losses, &kind).len();
        (format!("{:?}", placed(&result)), charged, inputs(&result))
    };
    let (places, charged, named) = unread(CTC_03.to_vec());
    let mut part = CTC_03.to_vec();
    for entry in MODEL_SECTIONS {
        assert_eq!(part[entry..entry + 5], [1, 0, 0, 0, 0]);
        part[entry + 1] = 1;
    }
    let (elsewhere, more_charged, fewer_named) = unread(part);
    assert_eq!(elsewhere, places);
    assert!(more_charged >= charged && charged > 0);
    assert!(fewer_named < named, "{fewer_named} of {named}");
}
