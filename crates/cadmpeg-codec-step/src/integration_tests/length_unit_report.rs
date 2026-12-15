// SPDX-License-Identifier: Apache-2.0
//! Source length unit report contracts.

use std::io::Cursor;

use cadmpeg_ir::codec::{Codec, DecodeOptions};

use crate::{loss::StepLossCode, StepCodec};

fn decode(data: &str) -> cadmpeg_ir::report::decode::DecodeReport {
    let source = format!("ISO-10303-21;HEADER;FILE_DESCRIPTION(('units'),'2;1');FILE_NAME('synthetic','',(''),(''),'','','');FILE_SCHEMA(('AP242'));ENDSEC;DATA;{data}ENDSEC;END-ISO-10303-21;");
    let decoded = StepCodec::default()
        .decode(
            &mut Cursor::new(source.as_bytes()),
            &DecodeOptions::default(),
        )
        .expect("decode synthetic units");
    decoded.report().clone()
}

#[test]
fn si_length_unit_reports_name_and_prefix() {
    for (prefix, expected) in [(".MILLI.", "MILLI"), ("$", "none")] {
        let report = decode(&format!("#1=(LENGTH_UNIT() NAMED_UNIT(*) SI_UNIT({prefix},.METRE.));"));
        assert!(report.notes.contains(&format!(
            "source length unit #1: SI name=METRE, prefix={expected}"
        )));
        assert!(!report
            .losses
            .iter()
            .any(|loss| loss.code == StepLossCode::DocumentLengthUnitAssumed.kind()));
    }
}

#[test]
fn conversion_length_unit_reports_factor_and_reference() {
    let report = decode("#1=(LENGTH_UNIT() NAMED_UNIT(*) SI_UNIT(.MILLI.,.METRE.));#2=LENGTH_MEASURE_WITH_UNIT(LENGTH_MEASURE(25.4),#1);#3=(CONVERSION_BASED_UNIT('inch',#2) LENGTH_UNIT() NAMED_UNIT(*));");
    assert!(report.notes.contains(&"source length unit #3: conversion name=\"inch\", factor=25.4, reference unit=#1".to_owned()));
    assert!(report
        .notes
        .contains(&"source length unit #1: SI name=METRE, prefix=MILLI".to_owned()));
}

#[test]
fn absent_length_unit_reports_millimetre_assumption() {
    let report = decode("#1=CARTESIAN_POINT('',(1.,2.,3.));");
    let loss = report
        .losses
        .iter()
        .find(|loss| loss.code == StepLossCode::DocumentLengthUnitAssumed.kind())
        .expect("assumption loss");
    assert_eq!(
        loss.message,
        "no length unit is declared; assumes millimetres for unscoped coordinates"
    );
}
