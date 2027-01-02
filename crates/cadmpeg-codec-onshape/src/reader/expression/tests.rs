// SPDX-License-Identifier: Apache-2.0

#[test]
fn a_unit_after_a_computed_number_applies_to_that_number() {
    use super::{evaluate, Dimension};
    let history = crate::reader::history::History::default();
    let length = |source| {
        evaluate(source, Dimension::Length, &history)
            .ok()
            .map(|evaluated| evaluated.value)
    };
    for (source, value) in [
        ("3/8 in", 9.525),
        ("(3/8) in", 9.525),
        ("(2 + 1) / 4 mm", 0.75),
        ("-(1/2)in", -12.7),
        ("3/4 * 2 cm", 15.0),
        ("2 cm * 3 / 4", 15.0),
    ] {
        assert!(
            length(source).is_some_and(|read| (read - value).abs() < 1e-12),
            "{source}: {:?}",
            length(source)
        );
    }
    for source in [
        "3 3/8 in",
        "3 + 3/8 in",
        "1 mm / 2 in",
        "1/4 deg",
        "1/0 in",
        "1/4",
    ] {
        assert_eq!(length(source), None, "{source}");
    }
    let angle = evaluate("1/4 deg", Dimension::Angle, &history).unwrap();
    assert!((angle.value - 0.25_f64.to_radians()).abs() < 1e-15);
}

#[test]
fn variable_arithmetic_refuses_forward_references_wrong_units_and_excessive_nesting() {
    use super::{evaluate, Dimension};
    let history = crate::reader::history::History::default();
    for source in ["#missing", "1 mm + 2 deg", "1 mm / 0", "sin(2 mm)"] {
        assert!(
            evaluate(source, Dimension::Length, &history).is_err(),
            "{source}"
        );
    }
    let nested = format!("{}1 mm{}", "(".repeat(100), ")".repeat(100));
    assert!(evaluate(&nested, Dimension::Length, &history).is_err());
    assert_eq!(
        evaluate("2 * (3 mm + 1 cm)", Dimension::Length, &history)
            .unwrap()
            .value,
        26.0
    );
}
