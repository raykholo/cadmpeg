// SPDX-License-Identifier: Apache-2.0

use super::{propagation_word, WORD_LEAD, WORD_TRAIL};

fn word(value: u32) -> Vec<u8> {
    [&WORD_LEAD[..], &value.to_le_bytes(), &WORD_TRAIL].concat()
}

#[test]
fn one_word_states_propagation() {
    let bytes = |value| [vec![0x55; 8], word(value), vec![0x55; 8]].concat();
    assert_eq!(propagation_word(&bytes(0)), Some(false));
    assert_eq!(propagation_word(&bytes(1)), Some(true));
}

#[test]
fn another_value_two_words_and_no_word_state_nothing() {
    assert_eq!(propagation_word(&word(2)), None);
    assert_eq!(propagation_word(&[word(0), word(0)].concat()), None);
    assert_eq!(propagation_word(&[word(0), word(1)].concat()), None);
    assert_eq!(propagation_word(&[0x55; 64]), None);
    let cut = word(0);
    assert_eq!(propagation_word(&cut[..cut.len() - 1]), None);
}
