// SPDX-License-Identifier: Apache-2.0

use cadmpeg_core::decode::View;
use cadmpeg_ir::design::units::UnitSymbol;

use super::{mass_record, unit_record, Integer, MASS_FIELD, MODEL_AXES, UNIT_FIELD};
use crate::test_support::mass_record as fixture;
use crate::test_support::mass_record::{MassFields, BASE_UNIT, KILOGRAM, MILLIMETRE};

const RELATIVE_ROUNDING: f64 = 1e-12;

/// The bytes after the header of the field.
fn value<'a>(bytes: &'a [u8], header: &[u8]) -> &'a [u8] {
    bytes.strip_prefix(header).expect("the field header")
}

#[test]
fn a_mass_record_reads_each_field() {
    let bytes = fixture::mass_record(&MassFields {
        revision: 7,
        mass: 3.0,
        volume: 2.0,
        area: 5.0,
        centroid: [1.5, 0.0, -4.0],
        density: 0.25,
        density_flag: 1,
        material: "ALLOY",
        ..MassFields::default()
    });
    let record = mass_record(&mut View::over_retained(value(&bytes, MASS_FIELD)))
        .expect("a complete mass record");
    assert_eq!(record.calculation.revision, Integer::Value(7));
    assert_eq!(record.calculation.coordinate_system, Integer::Null);
    assert_eq!(record.calculation.placement, MODEL_AXES);
    assert_eq!(record.calculation.mass, 3.0);
    assert_eq!(record.calculation.volume, 2.0);
    assert_eq!(record.calculation.surface_area, 5.0);
    assert_eq!(record.calculation.centroid, [1.5, 0.0, -4.0]);
    assert_eq!(record.density(), Ok(Some(0.25)));
    assert_eq!(record.material(), Some("ALLOY"));
}

#[test]
fn a_cut_off_mass_record_does_not_read() {
    let bytes = fixture::mass_record(&MassFields::default());
    let record = value(&bytes, MASS_FIELD);
    assert!(mass_record(&mut View::over_retained(record)).is_some());
    for end in 0..record.len() {
        assert_eq!(
            mass_record(&mut View::over_retained(&record[..end])),
            None,
            "{end}"
        );
    }
}

#[test]
fn an_unset_density_and_the_system_entry_are_no_material() {
    let bytes = fixture::mass_record(&MassFields::default());
    let record = mass_record(&mut View::over_retained(value(&bytes, MASS_FIELD)))
        .expect("a complete mass record");
    assert_eq!(record.density(), Ok(None));
    assert_eq!(record.material(), None);
}

#[test]
fn a_density_that_its_flag_contradicts_does_not_read() {
    for (density, density_flag, relative_density_flag) in
        [(0.25, 0, 0), (0.0, 1, 0), (-0.25, 1, 0), (0.25, 2, 0), (0.25, 1, 1)]
    {
        let bytes = fixture::mass_record(&MassFields {
            density,
            density_flag,
            relative_density_flag,
            ..MassFields::default()
        });
        let record = mass_record(&mut View::over_retained(value(&bytes, MASS_FIELD)))
            .expect("a complete mass record");
        assert!(record.density().is_err(), "{density} {density_flag}");
    }
}

#[test]
fn a_unit_record_scales_its_length_and_mass() {
    for (length, mass, length_mm, mass_kg, symbol) in [
        (MILLIMETRE, KILOGRAM, 1.0, 1.0, UnitSymbol::Kg),
        (BASE_UNIT, BASE_UNIT, 25.4, 0.453_592_37, UnitSymbol::Lb),
    ] {
        let bytes = fixture::unit_record(length, mass);
        let units = unit_record(&mut View::over_retained(value(&bytes, UNIT_FIELD)))
            .expect("a complete unit record");
        assert!((units.length_mm - length_mm).abs() <= length_mm * RELATIVE_ROUNDING);
        assert_eq!(units.mass_kg, mass_kg);
        assert_eq!(units.mass, Some(symbol));
        assert_eq!(units.time, Some(UnitSymbol::S));
    }
}

#[test]
fn a_mass_factor_of_no_known_unit_does_not_read() {
    // The stored form of 0.5.
    let bytes = fixture::unit_record(MILLIMETRE, b"\x0e");
    assert_eq!(
        unit_record(&mut View::over_retained(value(&bytes, UNIT_FIELD))),
        None
    );
}

#[test]
fn a_cut_off_unit_record_does_not_read() {
    let bytes = fixture::unit_record(MILLIMETRE, KILOGRAM);
    let record = value(&bytes, UNIT_FIELD);
    for end in 0..record.len() {
        assert_eq!(
            unit_record(&mut View::over_retained(&record[..end])),
            None,
            "{end}"
        );
    }
}
