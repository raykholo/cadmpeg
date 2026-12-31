// SPDX-License-Identifier: Apache-2.0
use super::*;
use crate::design::decode::scopes::parameter_scope::ItemForm;

const CARRIER: u32 = 10;
/// The relation of the insertion, of the first paste and of the second paste.
const INSERTED: u64 = 20;
const PASTED: u64 = 40;
const PASTED_AGAIN: u64 = 60;

fn flags(suppressed: bool, rolled_back: bool) -> DesignScopeTailFlags {
    DesignScopeTailFlags {
        suppression: [suppressed; 2],
        unevaluated: false,
        wide_state: None,
        state_offset: 0,
        no_result: false,
        rolled_back,
        no_result_offset: 0,
        envelope_offset: None,
    }
}

fn applied(relation: u64) -> Removal {
    Removal::Applied {
        relation,
        form: ItemForm::Marked,
        state: flags(false, false),
        other_prefix: false,
    }
}

/// A relation of the 58-byte form that states `state`.
fn relation(carrier: u32, state: [bool; 2]) -> Relation {
    Relation {
        carrier,
        state,
        stores_state: true,
        step: 7,
    }
}

/// A relation of a form without a state, of the item `step`.
fn stateless(step: u32) -> Relation {
    Relation {
        carrier: CARRIER,
        state: [false; 2],
        stores_state: false,
        step,
    }
}

/// The places of the halves `halves`, each with the carrier of its relation.
fn places(
    halves: Vec<(Option<Removal>, Option<u32>)>,
    relations: &[(u64, Option<Relation>)],
    inactive: &[(u64, Option<bool>)],
) -> Vec<Place> {
    let mut cuts = Cuts::default();
    for (entity, (half, carrier)) in (100..).zip(halves) {
        let record = RemoveRecord {
            entry: "Design/BulkStream.dat".to_owned(),
            entity,
            offset: None,
        };
        let source = Source {
            carrier,
            listed: true,
        };
        cuts.push(record, half.map(Box::new), source, false);
    }
    cuts.places(
        &relations.iter().copied().collect(),
        &inactive.iter().copied().collect(),
    )
    .into_iter()
    .map(|(_, place)| place)
    .collect()
}

fn cut(relation: u64) -> (Option<Removal>, Option<u32>) {
    (Some(applied(relation)), Some(CARRIER))
}

fn gone() -> Place {
    Place::None {
        carrier: CARRIER,
        state: flags(false, false),
    }
}

const LIVE: [bool; 2] = [false; 2];

#[test]
fn a_cut_occurrence_without_another_relation_has_no_place() {
    let other = (PASTED, Some(relation(CARRIER + 1, LIVE)));
    let source = (INSERTED, Some(relation(CARRIER, LIVE)));
    assert_eq!(places(vec![cut(INSERTED)], &[source, other], &[]), [gone()]);
}

#[test]
fn a_pasted_occurrence_keeps_its_place() {
    let relations = [
        (INSERTED, Some(relation(CARRIER, LIVE))),
        (PASTED, Some(relation(CARRIER, LIVE))),
    ];
    assert_eq!(
        places(vec![cut(INSERTED)], &relations, &[]),
        [Place::Stated]
    );
}

#[test]
fn an_occurrence_cut_twice_stands_where_the_second_paste_puts_it() {
    let mut relations = vec![
        (INSERTED, Some(relation(CARRIER, LIVE))),
        (PASTED, Some(relation(CARRIER, LIVE))),
    ];
    let twice = || vec![cut(INSERTED), cut(PASTED)];
    assert_eq!(places(twice(), &relations, &[]), [Place::Before, gone()]);
    relations.push((PASTED_AGAIN, Some(relation(CARRIER, LIVE))));
    assert_eq!(
        places(twice(), &relations, &[]),
        [Place::Stated, Place::Stated]
    );
}

/// The place of an occurrence that a removal half cuts from `INSERTED` and an
/// active Remove takes from `PASTED`.
fn cut_and_removed(half_listed: bool, remove_certain: bool, relations: &[u64]) -> Place {
    let mut cuts = Cuts::default();
    cuts.take(Some(applied(PASTED)), remove_certain);
    let record = RemoveRecord {
        entry: "Design/BulkStream.dat".to_owned(),
        entity: 100,
        offset: None,
    };
    let source = Source {
        carrier: Some(CARRIER),
        listed: half_listed,
    };
    cuts.push(record, Some(Box::new(applied(INSERTED))), source, false);
    let relations = relations
        .iter()
        .map(|index| (*index, Some(relation(CARRIER, LIVE))))
        .collect();
    let mut found = cuts.places(&relations, &HashMap::new());
    assert_eq!(found.len(), 1);
    found.remove(0).1
}

#[test]
fn a_remove_of_the_pasted_occurrence_takes_its_place_away() {
    assert_eq!(cut_and_removed(true, true, &[INSERTED, PASTED]), gone());
}

#[test]
fn a_removal_that_no_timeline_lists_takes_no_other_place_away() {
    assert_eq!(
        cut_and_removed(true, false, &[INSERTED, PASTED]),
        Place::Unread
    );
    let half_unlisted = |relations: &[u64]| cut_and_removed(false, true, relations);
    assert_eq!(half_unlisted(&[INSERTED]), Place::Unread);
    assert_eq!(half_unlisted(&[INSERTED, PASTED_AGAIN]), Place::Stated);
}

#[test]
fn a_relation_whose_state_contradicts_its_item_leaves_the_occurrence() {
    let source = (INSERTED, Some(relation(CARRIER, LIVE)));
    for (state, inactive) in [([true, true], false), ([true, false], false), (LIVE, true)] {
        assert_eq!(
            places(
                vec![cut(INSERTED)],
                &[source, (PASTED, Some(relation(CARRIER, state)))],
                &[(7, Some(inactive))]
            ),
            [Place::Unread],
            "{state:?} {inactive}"
        );
    }
}

#[test]
fn a_relation_of_an_inactive_item_gives_no_place() {
    let source = (INSERTED, Some(relation(CARRIER, LIVE)));
    for state in [[true, false], [true, true]] {
        assert_eq!(
            places(
                vec![cut(INSERTED)],
                &[source, (PASTED, Some(relation(CARRIER, state)))],
                &[]
            ),
            [gone()],
            "{state:?}"
        );
    }
    for (inactive, expected) in [
        (Some(true), gone()),
        (Some(false), Place::Stated),
        (None, Place::Unread),
    ] {
        assert_eq!(
            places(
                vec![cut(INSERTED)],
                &[source, (PASTED, Some(stateless(9)))],
                &[(9, inactive)]
            ),
            [expected],
            "{inactive:?}"
        );
    }
    assert_eq!(
        places(
            vec![cut(INSERTED)],
            &[source, (PASTED, Some(stateless(9)))],
            &[]
        ),
        [Place::Unread]
    );
}

#[test]
fn an_unread_record_leaves_the_occurrence_in_the_product() {
    let source = (INSERTED, Some(relation(CARRIER, LIVE)));
    assert_eq!(
        places(vec![cut(INSERTED)], &[source, (PASTED, None)], &[]),
        [Place::Unread]
    );
    assert_eq!(
        places(vec![cut(INSERTED), (None, None)], &[source], &[]),
        [Place::Unread, Place::Unread]
    );
    assert_eq!(
        places(vec![(Some(applied(INSERTED)), None)], &[source], &[]),
        [Place::Unread]
    );
}

#[test]
fn an_inactive_removal_half_takes_nothing() {
    let relations = [(INSERTED, Some(relation(CARRIER, LIVE)))];
    for state in [flags(true, false), flags(false, true)] {
        let half = (Some(Removal::Inactive(state)), None);
        assert_eq!(places(vec![half], &relations, &[]), [Place::Stated]);
    }
}
