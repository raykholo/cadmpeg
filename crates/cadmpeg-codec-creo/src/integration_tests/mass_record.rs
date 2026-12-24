// SPDX-License-Identifier: Apache-2.0

use cadmpeg_ir::declared_measures::{DeclaredQuantity, DeclaredTarget, MeasureBasis};
use cadmpeg_ir::design::units::UnitSymbol;
use cadmpeg_ir::physics::PhysicsTarget;
use cadmpeg_ir::CadIr;
use cadmpeg_test_support::EditableDecodeResult;

use super::decode;
use crate::loss::CreoLossCode;
use crate::test_support::build_prt;
use crate::test_support::mass_record::{
    mass_record, sections, unit_record, MassFields, BASE_UNIT, KILOGRAM, MILLIMETRE,
};

/// Selectors of the unit systems mmKs and inLbmS.
const MILLIMETRE_KILOGRAM: u8 = 55;
const INCH_POUND: u8 = 54;
const RELATIVE_ROUNDING: f64 = 1e-12;

fn millimetre_part(fields: &MassFields<'_>) -> EditableDecodeResult {
    let mut basic_text = mass_record(fields);
    basic_text.extend(unit_record(MILLIMETRE, KILOGRAM));
    decode(build_prt(
        "mass-record",
        &sections(basic_text, MILLIMETRE_KILOGRAM),
    ))
}

fn charged(result: &EditableDecodeResult, code: CreoLossCode) -> bool {
    let kind = code.kind();
    result.report().losses.iter().any(|loss| loss.code == kind)
}

fn states_nothing(ir: &CadIr) -> bool {
    ir.model.physical_materials.is_empty()
        && ir.model.mass_properties.is_empty()
        && ir.model.declared_measures.is_empty()
}

fn close(value: f64, expected: f64) -> bool {
    (value - expected).abs() <= expected.abs() * RELATIVE_ROUNDING
}

/// The part names the system entry, its density is unset, and it has no
/// calculation. The volume of its STEP twin is not zero.
pub(super) fn nist_ctc_01_mass_record_is_unset(result: &EditableDecodeResult) {
    let ir = result.ir();
    assert!(states_nothing(ir));
    for code in [
        CreoLossCode::MassRecordUnresolved,
        CreoLossCode::MassDensityFlagAssumed,
        CreoLossCode::MassCalculationAssumed,
    ] {
        assert!(!charged(result, code), "{code:?}");
    }
    let source = ir.source.as_ref().expect("source metadata");
    for (key, stored) in [
        ("mass_record.density", "unset"),
        ("mass_record.calculation", "unset"),
        ("mass_record.material_name", "PTC_SYSTEM_MTRL_PROPS"),
    ] {
        let value = source
            .attributes
            .iter()
            .find_map(|(name, value)| (name.as_str() == key).then_some(value.as_str()));
        assert_eq!(value, Some(stored), "{key}");
    }
    let units = ir
        .model
        .product_definitions
        .iter()
        .find_map(|definition| definition.units.as_ref())
        .expect("the definition states its units");
    assert_eq!(units.mass, Some(UnitSymbol::Kg));
    assert_eq!(units.time, Some(UnitSymbol::S));
}

#[test]
fn a_material_with_a_density_is_the_material_of_the_part() {
    let result = millimetre_part(&MassFields {
        density: 0.25,
        density_flag: 1,
        material: "ALLOY",
        ..MassFields::default()
    });
    let validation = cadmpeg_ir::validate_neutral(result.ir()).expect("validate the neutral model");
    assert!(validation.is_ok(), "{validation:#?}");
    let model = &result.ir().model;
    let [material] = model.physical_materials.as_slice() else {
        panic!("one material");
    };
    assert_eq!(material.name.as_deref(), Some("ALLOY"));
    let density = material.density.expect("a density").get();
    assert!(close(density, 0.25), "{density}");
    let [mass] = model.mass_properties.as_slice() else {
        panic!("one mass property record");
    };
    assert_eq!(mass.material.as_ref(), Some(&material.id));
    assert_eq!((mass.mass, mass.density), (None, None));
    let PhysicsTarget::Definition { definition } = &mass.target.entity else {
        panic!("the part is the target");
    };
    assert_eq!(definition, &model.product_definitions[0].id);
    assert!(charged(&result, CreoLossCode::MassDensityFlagAssumed));
    assert!(!charged(&result, CreoLossCode::MassRecordUnresolved));
}

#[test]
fn a_material_without_a_density_states_its_name_only() {
    let result = millimetre_part(&MassFields {
        material: "ALLOY",
        ..MassFields::default()
    });
    let [material] = result.ir().model.physical_materials.as_slice() else {
        panic!("one material");
    };
    assert_eq!(material.density, None);
    assert!(!charged(&result, CreoLossCode::MassDensityFlagAssumed));
    assert!(!charged(&result, CreoLossCode::MassRecordUnresolved));
}

#[test]
fn a_density_without_a_material_is_the_density_of_the_part() {
    let mut basic_text = mass_record(&MassFields {
        density: 0.25,
        density_flag: 1,
        ..MassFields::default()
    });
    basic_text.extend(unit_record(BASE_UNIT, BASE_UNIT));
    let result = decode(build_prt("mass-record", &sections(basic_text, INCH_POUND)));
    let model = &result.ir().model;
    assert!(model.physical_materials.is_empty());
    let [mass] = model.mass_properties.as_slice() else {
        panic!("one mass property record");
    };
    let density = mass.density.expect("a density").get();
    let expected = 0.25 * 0.453_592_37 / 25.4_f64.powi(3);
    assert!(close(density, expected), "{density}");
    assert_eq!(mass.material, None);
}

#[test]
fn an_unset_record_and_a_part_without_a_record_state_nothing() {
    for result in [
        millimetre_part(&MassFields::default()),
        decode(build_prt(
            "mass-record",
            &sections(Vec::new(), MILLIMETRE_KILOGRAM),
        )),
        decode(build_prt(
            "mass-record",
            &sections(
                b"\xe0\x00gen_mass_prop_data\0\xe1".to_vec(),
                MILLIMETRE_KILOGRAM,
            ),
        )),
    ] {
        assert!(states_nothing(result.ir()));
        assert!(!charged(&result, CreoLossCode::MassRecordUnresolved));
        assert!(!charged(&result, CreoLossCode::MassDensityFlagAssumed));
        assert!(!charged(&result, CreoLossCode::MassCalculationAssumed));
    }
}

#[test]
fn a_density_without_known_units_is_not_stated() {
    let fields = MassFields {
        density: 0.25,
        density_flag: 1,
        ..MassFields::default()
    };
    for (units, system) in [
        (Vec::new(), MILLIMETRE_KILOGRAM),
        (unit_record(MILLIMETRE, b"\x0e"), MILLIMETRE_KILOGRAM),
        (unit_record(MILLIMETRE, KILOGRAM), INCH_POUND),
    ] {
        let mut basic_text = mass_record(&fields);
        basic_text.extend(units);
        let result = decode(build_prt("mass-record", &sections(basic_text, system)));
        assert!(states_nothing(result.ir()));
        assert!(charged(&result, CreoLossCode::MassRecordUnresolved));
        assert!(!charged(&result, CreoLossCode::MassDensityFlagAssumed));
    }
}

#[test]
fn a_material_of_a_part_with_two_bodies_has_no_target() {
    let mut basic_text = mass_record(&MassFields {
        material: "ALLOY",
        ..MassFields::default()
    });
    basic_text.extend(unit_record(MILLIMETRE, KILOGRAM));
    let mut parts = sections(basic_text, MILLIMETRE_KILOGRAM);
    for (name, payload) in &mut parts {
        if *name == "Geomlists" {
            *payload = b"\xe0\x01n_bodies\0\x02".to_vec();
        }
    }
    let result = decode(build_prt("mass-record", &parts));
    assert_eq!(result.ir().model.physical_materials.len(), 1);
    assert!(result.ir().model.mass_properties.is_empty());
    assert!(charged(&result, CreoLossCode::MassRecordUnresolved));
}

#[test]
fn a_cut_off_record_is_reported() {
    let mut record = mass_record(&MassFields {
        material: "ALLOY",
        ..MassFields::default()
    });
    record.truncate(record.len() / 2);
    let result = decode(build_prt(
        "mass-record",
        &sections(record, MILLIMETRE_KILOGRAM),
    ));
    assert!(states_nothing(result.ir()));
    assert!(charged(&result, CreoLossCode::MassRecordUnresolved));
}

/// The calculated quantities are cached measures. The calculated mass is not
/// stated.
#[test]
fn a_calculation_with_a_revision_states_cached_measures() {
    let calculated = MassFields {
        revision: 7,
        mass: 3.0,
        volume: 2.0,
        area: 5.0,
        centroid: [1.5, 0.0, -4.0],
        ..MassFields::default()
    };
    let mut basic_text = mass_record(&calculated);
    basic_text.extend(unit_record(BASE_UNIT, BASE_UNIT));
    let result = decode(build_prt("mass-record", &sections(basic_text, INCH_POUND)));
    let model = &result.ir().model;
    assert!(model.mass_properties.is_empty());
    let [volume, area, centroid] = model.declared_measures.as_slice() else {
        panic!("three measures");
    };
    for measure in [volume, area, centroid] {
        assert_eq!(measure.basis, Some(MeasureBasis::Cache));
        assert!(matches!(measure.target, DeclaredTarget::Definition { .. }));
    }
    assert!(matches!(
        volume.quantity,
        DeclaredQuantity::Volume { value } if close(value.get(), 2.0 * 25.4_f64.powi(3))
    ));
    assert!(matches!(
        area.quantity,
        DeclaredQuantity::SolidArea { value } if close(value.get(), 5.0 * 25.4_f64.powi(2))
    ));
    let DeclaredQuantity::SolidCentroid { value } = &centroid.quantity else {
        panic!("a centroid");
    };
    let point = value.get();
    assert!(close(point.x, 1.5 * 25.4) && point.y == 0.0 && close(point.z, -4.0 * 25.4));
    assert!(charged(&result, CreoLossCode::MassCalculationAssumed));

    let placed = millimetre_part(&MassFields {
        coordinate_system: 9,
        ..calculated
    });
    assert_eq!(placed.ir().model.declared_measures.len(), 2);
    assert!(charged(&placed, CreoLossCode::MassRecordUnresolved));
}

#[test]
fn calculated_values_without_a_revision_are_not_stated() {
    let result = millimetre_part(&MassFields {
        volume: 2.0,
        area: 5.0,
        ..MassFields::default()
    });
    assert!(states_nothing(result.ir()));
    assert!(charged(&result, CreoLossCode::MassRecordUnresolved));
    assert!(!charged(&result, CreoLossCode::MassCalculationAssumed));
}
