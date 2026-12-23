// SPDX-License-Identifier: Apache-2.0
#![allow(clippy::unwrap_used)]

use cadmpeg_ir::ids::BodyId;

use super::{record_of, sole_creator};
use crate::body_records::DesignBody;
use crate::brep::StoredBodies;

fn record(body: Option<u32>, creator: Option<u32>) -> DesignBody {
    DesignBody {
        body,
        creator,
        features: creator.into_iter().collect(),
    }
}

/// Design bodies with the identifiers `keys`; `None` states no identifier.
fn stored(keys: &[Option<u32>]) -> StoredBodies {
    let design_ids: Vec<BodyId> = (0..keys.len())
        .map(|index| BodyId::mint(format!("solidedge:test:body#{index}")).unwrap())
        .collect();
    StoredBodies {
        keys: keys
            .iter()
            .zip(&design_ids)
            .filter_map(|(key, id)| Some(((*key)?, id.clone())))
            .collect(),
        sole: keys.len() == 1,
        design: keys.len(),
        design_ids,
    }
}

#[test]
fn the_one_record_of_one_design_body_is_assumed_only_without_an_identifier() {
    for (stated, key, by_identifier) in [
        (Some(4), Some(4), Some(true)),
        (None, Some(4), Some(false)),
        (Some(4), None, Some(false)),
        (Some(4), Some(5), None),
    ] {
        let stored = stored(&[key]);
        let records = [record(stated, Some(1))];
        assert_eq!(
            record_of(&stored.design_ids[0], &records, &stored),
            by_identifier.map(|by_identifier| (&records[0], by_identifier))
        );
    }
}

#[test]
fn several_records_bind_by_a_distinct_identifier_only() {
    let bodies = stored(&[Some(1), Some(2)]);
    let records = [record(Some(2), Some(20)), record(Some(1), Some(10))];
    assert_eq!(
        record_of(&bodies.design_ids[0], &records, &bodies),
        Some((&records[1], true))
    );
    for unread in [
        [record(None, Some(20)), record(Some(2), Some(10))],
        [record(Some(3), Some(20)), record(Some(2), Some(10))],
        [record(Some(1), Some(20)), record(Some(1), Some(10))],
    ] {
        assert_eq!(record_of(&bodies.design_ids[0], &unread, &bodies), None);
    }
    let equal = stored(&[Some(1), Some(1)]);
    for body in &equal.design_ids {
        assert_eq!(record_of(body, &records, &equal), None);
    }
}

#[test]
fn a_creator_of_two_records_or_by_text_is_no_sole_creator() {
    let two = [record(Some(1), Some(10)), record(Some(2), Some(10))];
    assert_eq!(sole_creator(&two[0], &two), None);
    let text = [record(Some(1), None), record(Some(2), Some(10))];
    assert_eq!(sole_creator(&text[0], &text), None);
    assert_eq!(sole_creator(&text[1], &text), Some(10));
}
