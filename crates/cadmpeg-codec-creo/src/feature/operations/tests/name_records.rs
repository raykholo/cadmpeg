// SPDX-License-Identifier: Apache-2.0

use super::super::{name_records, RECIPE_NAME_MAX_BYTES};

const PREFIX: &[u8] = b"\xf7\x01\x04\x83\x95\xf6\x02Sweep 1\0\xf6\x00";

#[test]
fn any_complete_recipe_name_is_read() {
    let records = name_records(&[PREFIX, b"featvarswp\0"].concat());
    let [record] = records.as_slice() else {
        panic!("one name record: {records:?}");
    };
    assert_eq!(record.feature_id, 4);
    assert_eq!(record.parent, 2);
    assert_eq!(record.recipe_name, b"featvarswp");
}

#[test]
fn an_incomplete_or_unbounded_recipe_name_is_refused() {
    for tail in [
        b"featvarswp".to_vec(),
        b"\0".to_vec(),
        b"feat\x01\0".to_vec(),
        [vec![b'a'; RECIPE_NAME_MAX_BYTES + 1], vec![0]].concat(),
    ] {
        let data = [PREFIX, &tail].concat();
        assert_eq!(name_records(&data), [], "{data:02x?}");
    }
}
