// SPDX-License-Identifier: Apache-2.0
//! Unit tests for the state in the object of an operation.

use super::{operation_states, OperationState, OperationStates};
use crate::om::TypeDefinition;
use crate::test_support::test_sections::SectionFixture;

const OLDEST: [u8; 4] = [0xf1, 0x65, 0x41, 0x11];
const NEWER: [[u8; 4]; 2] = [[0xdb, 0xc2, 0xcc, 0xf7], [0xae, 0x8b, 0xd4, 0x30]];
const NEWEST: [u8; 4] = [0x60, 0x3b, 0x4c, 0x73];
const UNKNOWN: [u8; 4] = [0xee; 4];

/// The states of the operations in `records`, whose class states `signature`.
fn read_all(names: &[&str], signature: [u8; 4], records: &[Vec<u8>]) -> OperationStates {
    let tail = [
        &[0x05, 0x00, 0xaa, 0xaa, 0xaa, 0xaa][..],
        &signature,
        &[0x01],
    ]
    .concat();
    let types = names
        .iter()
        .enumerate()
        .map(|(offset, name)| TypeDefinition {
            offset,
            name,
            registry_tail: &tail,
        });
    let types = types.collect::<Vec<_>>();
    let root = b"root".to_vec();
    let objects = [&[root][..], records, &[b"last".to_vec()]].concat();
    let section = SectionFixture {
        classes: &["UGS::OM::RootObject", "UGS::FEATURE_RECORD"],
        objects: &objects,
        rows: &[(1, 7)],
        // The data of a class behind the last record is no part of it.
        class_data: Some((records.len() + 1, b"shared".to_vec())),
        // The last object has no object ID, as in many histories.
        without_id: 1,
    };
    let section = section.bytes();
    // The records stand one behind the other.
    let all = records.concat();
    let mut place = section
        .windows(all.len())
        .position(|window| window == all)
        .expect("the records");
    let mut headers = Vec::new();
    for record in records {
        headers.push(place + 1);
        place += record.len();
    }
    let read = operation_states(&types, &section, &headers);
    // The first of these places is in the data of the class, and the second one
    // in front of the objects.
    let outside = operation_states(&types, &section, &[place + 1, 1]);
    assert_eq!(outside.states, [None, None]);
    read
}

/// The state of the one operation in `object`.
fn read_as(names: &[&str], signature: [u8; 4], object: &[u8]) -> Option<OperationState> {
    let read = read_all(names, signature, &[object.to_vec()]);
    let [state] = read.states.as_slice() else {
        panic!("one operation: {read:?}");
    };
    *state
}

fn read(signature: [u8; 4], object: &[u8]) -> Option<OperationState> {
    read_as(&["UGS::FEATURE_RECORD"], signature, object)
}

/// A record of the oldest form with the state `state` of a `SKETCH`.
fn oldest(state: u8) -> Vec<u8> {
    vec![0x2a, 0x00, 0xff, 0x03, state, 0x02, 0x04, 0, 1, 0, 0, 1]
}

fn newer(state: u8) -> Vec<u8> {
    vec![
        0x2a, 0x00, 0xff, 0x03, 0x02, state, 0x02, 0x04, 0, 1, 0, 0, 1,
    ]
}

fn newest(state: u8) -> Vec<u8> {
    [newer(state), vec![0]].concat()
}

#[test]
fn each_form_of_the_record_states_the_state_before_its_last_fields() {
    for state in [0x01, 0x02, 0x03, 0x05, 0x06, 0x0d, 0x11, 0x12] {
        let stated = Some(OperationState(state));
        assert_eq!(read(OLDEST, &oldest(state)), stated);
        for form in NEWER {
            assert_eq!(read(form, &newer(state)), stated);
        }
        assert_eq!(read(NEWEST, &newest(state)), stated);
    }
}

/// The records of a part have one form, so the layout of an unknown signature is
/// the one that fits all of them.
#[test]
fn an_unknown_signature_takes_the_one_layout_that_fits_every_record() {
    let read = |records: &[Vec<u8>]| read_all(&["UGS::FEATURE_RECORD"], UNKNOWN, records);
    let states = [0x01, 0x02].map(|state| Some(OperationState(state)));
    for form in [oldest, newer, newest] {
        let read = read(&[form(0x01), form(0x02)]);
        assert_eq!(read.states, states);
        assert!(read.form_assumed);
    }
    let none = |count| OperationStates {
        states: vec![None; count],
        form_assumed: false,
    };
    // One record that does not fit takes the states of all others away.
    assert_eq!(read(&[newer(0x01), newest(0x01)]), none(2));
    assert_eq!(read(&[newer(0x01), newer(0x80)]), none(2));
    // With the number 1, a newer record fits the oldest layout too.
    let mut both = newer(0x01);
    both[4] = 0x01;
    assert_eq!(read(&[both.clone()]), none(1));
    // The other record tells them apart.
    let read_both = read(&[both, newer(0x02)]);
    assert_eq!(
        (read_both.states, read_both.form_assumed),
        (states.to_vec(), true)
    );
}

/// The last field is a number, of which the known objects have 0 and 1.
#[test]
fn a_known_signature_accepts_each_last_number_of_one_byte() {
    let last = |mut object: Vec<u8>, number| {
        object.pop();
        [object, vec![number]].concat()
    };
    let known = [
        (OLDEST, oldest(0x02)),
        (NEWER[0], newer(0x02)),
        (NEWER[1], newer(0x02)),
        (NEWEST, newest(0x02)),
    ];
    for (form, object) in known {
        for number in [0x00, 0x01, 0x02, 0x7f] {
            let stated = read(form, &last(object.clone(), number));
            assert_eq!(stated, Some(OperationState(0x02)), "{number:02x}");
        }
        assert_eq!(read(form, &last(object.clone(), 0x80)), None);
        // The values choose the layout of an unknown signature.
        let one = last(object.clone(), 0x01);
        assert_eq!(read(UNKNOWN, &one), Some(OperationState(0x02)));
        assert_eq!(read(UNKNOWN, &last(object, 0x02)), None);
    }
}

#[test]
fn a_known_signature_takes_no_other_layout() {
    let class = ["UGS::FEATURE_RECORD"];
    for (form, records) in [
        (OLDEST, [newest(0x01), newest(0x02)]),
        (NEWER[0], [oldest(0x01), oldest(0x02)]),
        (NEWER[1], [newest(0x01), newest(0x02)]),
        (NEWEST, [newer(0x01), newer(0x02)]),
    ] {
        let read = read_all(&class, form, &records);
        assert_eq!((read.states, read.form_assumed), (vec![None; 2], false));
    }
    // A record that does not fit leaves the others as they are.
    let read = read_all(&class, NEWER[0], &[newer(0x01), newest(0x01)]);
    let first = Some(OperationState(0x01));
    assert_eq!((read.states, read.form_assumed), (vec![first, None], false));
}

#[test]
fn the_state_tells_an_active_operation_from_a_suppressed_one() {
    for (value, suppressed, follows, failed) in [
        (0x01, Some(false), false, false),
        (0x02, Some(true), false, false),
        (0x03, Some(true), false, false),
        (0x05, Some(false), false, true),
        (0x06, None, false, false),
        (0x0d, None, false, false),
        (0x11, Some(false), true, false),
        (0x12, Some(true), true, false),
        (0x21, None, false, false),
    ] {
        let state = OperationState(value);
        assert_eq!(state.suppressed(), suppressed);
        assert_eq!(state.follows_current_feature(), follows);
        assert_eq!(state.failed(), failed);
    }
}

/// A field around the state with another value than in the known records can
/// mean that the state is not at this place.
#[test]
fn a_record_with_another_value_beside_the_state_states_no_state() {
    let newer = newer(0x01);
    for (back, values) in [
        (1, &[0x80, 0xff][..]),
        (2, &[0x02]),
        (5, &[0x02]),
        (6, &[0x00, 0x05]),
        (7, &[0x00, 0x05]),
        (8, &[0x80, 0xff]),
        (9, &[0x00, 0x03]),
        (10, &[0x02, 0x04]),
    ] {
        for value in values {
            let mut object = newer.clone();
            let place = object.len() - back;
            object[place] = *value;
            assert_eq!(read(NEWER[0], &object), None, "{back} {value:02x}");
        }
    }
    for len in 1..10 {
        let short = &newer[newer.len() - len..];
        assert_eq!(read(NEWER[0], short), None, "{len}");
    }
    let mut kind = oldest(0x01);
    kind[3] = 0x02;
    assert_eq!(read(OLDEST, &kind), None);
}

#[test]
fn a_record_of_an_undeclared_class_states_no_state() {
    assert_eq!(read_as(&["UGS::A"], NEWER[0], &newer(0x01)), None);
    let twice = ["UGS::FEATURE_RECORD"; 2];
    assert_eq!(read_as(&twice, NEWER[0], &newer(0x01)), None);
    assert_eq!(read_as(&twice, UNKNOWN, &newer(0x01)), None);
}
