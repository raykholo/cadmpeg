use super::symmetric_instance;

#[test]
fn symmetric_keys_alternate_from_the_negative_side() {
    let steps = [2, 3, 4, 5, 6, 7].map(symmetric_instance);
    assert_eq!(
        steps,
        [Some(-1), Some(1), Some(-2), Some(2), Some(-3), Some(3)]
    );
}

#[test]
fn the_seed_key_and_zero_name_no_symmetric_step() {
    assert_eq!(symmetric_instance(1), None);
    assert_eq!(symmetric_instance(0), None);
}
