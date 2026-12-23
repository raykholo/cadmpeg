// SPDX-License-Identifier: Apache-2.0

use super::super::tests::{result_list, Form};
use super::results;

/// The object bytes of a group whose body starts with `body`.
fn object(body: Vec<u8>) -> Vec<u8> {
    let mut bytes = vec![0; 8];
    bytes.extend(body);
    bytes
}

#[test]
fn each_label_length_moves_the_next_identifier() {
    for form in [Form::Word, Form::Byte] {
        for ids in [&[7][..], &[7, 8, 9]] {
            let read = results(&object(result_list(4, form, ids)));
            assert_eq!(
                read.map(|read| (read.occurrences, read.ids)),
                Some((4, ids.to_vec())),
                "{form:?}"
            );
        }
    }
}

#[test]
fn a_list_that_does_not_fit_or_is_empty_does_not_read() {
    for form in [Form::Word, Form::Byte] {
        let whole = object(result_list(2, form, &[7, 8]));
        for length in 0..whole.len() {
            assert_eq!(results(&whole[..length]), None, "{form:?} {length}");
        }
        assert_eq!(results(&object(result_list(2, form, &[]))), None);
        assert_eq!(results(&object(result_list(0, form, &[7]))), None);
    }
}

#[test]
fn another_form_or_length_byte_does_not_read() {
    let whole = object(result_list(2, Form::Byte, &[7]));
    // From the end: the label of 11 bytes, its length byte, the identifier, the
    // zero byte, the count, the form and the word 1.
    let length_at = whole.len() - 11 - 1;
    let zero_at = length_at - 4 - 1;
    let form_at = zero_at - 4 - 1;
    let one_at = form_at - 4;
    for (at, value) in [(length_at, 43), (zero_at, 1), (form_at, 2), (one_at, 0)] {
        let mut bytes = whole.clone();
        bytes[at] = value;
        assert_eq!(results(&bytes), None, "{at}");
    }
}
