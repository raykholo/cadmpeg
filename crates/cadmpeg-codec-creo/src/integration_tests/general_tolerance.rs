// SPDX-License-Identifier: Apache-2.0

use cadmpeg_ir::design::parameter::Deviations;
use cadmpeg_ir::products::{AngularGeneral, GeneralTolerance, LinearGeneral, LinearGeneralClass};
use cadmpeg_ir::scalar::FiniteReal;

use super::decode;
use crate::loss::CreoLossCode;
use crate::test_support::build_prt;
use crate::test_support::general_tolerance::{
    binary_record, text_record, text_standard, text_tables, BINARY_LINEAR, BINARY_NULL_TABLES,
    TEXT_ANGULAR, TEXT_LINEAR,
};

const INCH: &str = "Inch lbm Second (Pro/E Default)";
const MILLIMETRE: &str = "millimeter Newton Second (mmNs)";

/// A text model of the unit system `units` whose record ends with `rest`.
fn text_model(units: &str, rest: &str) -> Vec<u8> {
    let record = text_record(TEXT_LINEAR, TEXT_ANGULAR, rest);
    format!(
        "#UGC:2 PART 1\n#-END_OF_UGC_HEADER\n#P_OBJECT 6\n{record}\
         @principal_sys_units 25 10\n1 25 {units}\n\
         #END_OF_P_OBJECT\n#Pro/ENGINEER  TM  Version H-01-21\n"
    )
    .into_bytes()
}

/// A binary inch model with the section `record`.
fn binary_inch_model(record: Vec<u8>) -> Vec<u8> {
    let mut basic = record;
    basic.extend_from_slice(b"_principal_sys_units_id\0\x36");
    build_prt("general-tolerance", &[("BasicData", basic)])
}

/// What the one definition of the decoded model states, and whether the
/// decode reports a part that it does not.
fn stated(model: Vec<u8>) -> (Option<GeneralTolerance>, bool) {
    let decoded = decode(model);
    let [definition] = decoded.ir().model.product_definitions.as_slice() else {
        panic!("one definition");
    };
    let reported = decoded
        .report()
        .losses
        .iter()
        .any(|note| note.code == CreoLossCode::GeneralToleranceUnresolved.kind());
    (definition.general_tolerance.clone(), reported)
}

fn by_decimals(entries: impl IntoIterator<Item = (u8, f64)>) -> Vec<(u8, Deviations)> {
    entries
        .into_iter()
        .map(|(decimals, value)| {
            let bound = |value| FiniteReal::new(value).expect("finite");
            let (lower, upper) = (bound(-value), bound(value));
            (decimals, Deviations { lower, upper })
        })
        .collect()
}

/// The rule of the arrays in an inch model: millimetres and radians.
fn inch_arrays() -> GeneralTolerance {
    let linear = by_decimals([(1, 0.1 * 25.4), (2, 0.01 * 25.4), (3, 0.001 * 25.4)]);
    GeneralTolerance {
        linear: Some(LinearGeneral::ByDecimals(linear.into_iter().collect())),
        angular: Some(half_degree()),
    }
}

fn half_degree() -> AngularGeneral {
    let entries = by_decimals((1..=6).map(|decimals| (decimals, 0.5_f64.to_radians())));
    AngularGeneral::ByDecimals(entries.into_iter().collect())
}

#[test]
fn a_text_inch_model_states_its_arrays_in_canonical_units() {
    let null_tables = "@iso_tol_tbls_ptr 7 0\n2 7 NULL\n";
    for rest in [
        text_standard("0") + null_tables,
        text_standard("1") + &text_tables(-1, None),
        String::new(),
    ] {
        assert_eq!(
            stated(text_model(INCH, &rest)),
            (Some(inch_arrays()), false),
            "{rest}"
        );
    }
}

#[test]
fn a_text_iso_model_states_its_class() {
    for (code, class) in [
        (0, LinearGeneralClass::Fine),
        (1, LinearGeneralClass::Medium),
        (2, LinearGeneralClass::Coarse),
        (3, LinearGeneralClass::VeryCoarse),
    ] {
        let rest = text_standard("1") + &text_tables(code, None);
        let expected = GeneralTolerance {
            linear: Some(LinearGeneral::Iso2768(class)),
            angular: Some(half_degree()),
        };
        assert_eq!(
            stated(text_model(MILLIMETRE, &rest)),
            (Some(expected), false)
        );
    }
}

#[test]
fn a_binary_inch_model_states_its_arrays_in_canonical_units() {
    for framing in [&b""[..], b"\xf1"] {
        let record = binary_record(framing, BINARY_LINEAR, 0, BINARY_NULL_TABLES);
        assert_eq!(
            stated(binary_inch_model(record)),
            (Some(inch_arrays()), false)
        );
    }
}

#[test]
fn a_record_that_does_not_read_is_reported() {
    let record = b"\xe0\x00tol_default_ptr\0\xe3".to_vec();
    assert_eq!(stated(binary_inch_model(record)), (None, true));
}

/// The binary record: 0.1 for one decimal place to 1e-6 for six, and half a
/// degree from one decimal place on.
pub(super) fn nist_ctc_01_definition_states_its_general_tolerance(ir: &cadmpeg_ir::CadIr) {
    let stated: Vec<_> = ir
        .model
        .product_definitions
        .iter()
        .filter_map(|definition| definition.general_tolerance.as_ref())
        .collect();
    let [general] = stated.as_slice() else {
        panic!("one definition states a general tolerance: {stated:?}");
    };
    let Some(LinearGeneral::ByDecimals(linear)) = &general.linear else {
        panic!("lengths follow the decimals: {general:?}");
    };
    let Some(AngularGeneral::ByDecimals(angular)) = &general.angular else {
        panic!("angles follow the decimals: {general:?}");
    };
    let linear_at = |decimals| 0.1_f64.powi(decimals);
    let angular_at = |_| 0.5_f64.to_radians();
    let rules: [(_, &dyn Fn(i32) -> f64); 2] = [(linear, &linear_at), (angular, &angular_at)];
    for (rule, deviation) in rules {
        assert_eq!(rule.keys().copied().collect::<Vec<_>>(), [1, 2, 3, 4, 5, 6]);
        for (decimals, stated) in rule {
            let expected = deviation(i32::from(*decimals));
            assert!((stated.upper.get() - expected).abs() <= 1e-12);
            assert!((stated.lower.get() + expected).abs() <= 1e-12);
        }
    }
}
