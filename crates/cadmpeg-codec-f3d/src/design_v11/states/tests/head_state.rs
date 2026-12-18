use super::*;

#[test]
fn the_head_is_the_largest_state_id_above_a_placeholder_state() {
    let states = [0, 2, 4, 12, 16]
        .into_iter()
        .map(|id| (id, format!("state{id}")))
        .collect::<BTreeMap<_, _>>();
    assert_eq!(head_state(&states), Some(16));
    assert_eq!(head_state(&BTreeMap::new()), None);
}
