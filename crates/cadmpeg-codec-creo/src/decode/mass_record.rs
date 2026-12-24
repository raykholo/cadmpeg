// SPDX-License-Identifier: Apache-2.0
//! The mass record (`gen_mass_prop_data`) and the unit record (`unit_arr`) of
//! a binary part's `BasicText` section
//! ([spec §8.13](https://github.com/cadmpeg/cadmpeg/blob/main/docs/formats/creo_prt.md#813-mass-and-unit-records)).

use cadmpeg_core::bytes::find_iter;
use cadmpeg_core::decode::{u64_from_index, DecodeContext, View};
use cadmpeg_core::CodecError;
use cadmpeg_ir::declared_measures::{
    DeclaredMeasure, DeclaredQuantity, DeclaredTarget, MeasureBasis,
};
use cadmpeg_ir::design::units::UnitSymbol;
use cadmpeg_ir::document::CadIr;
use cadmpeg_ir::ids::{
    DeclaredMeasureId, MassPropertiesId, PhysicalMaterialId, ProductDefinitionId,
};
use cadmpeg_ir::physics::{MassProperties, PhysicalMaterial, PhysicsTarget};
use cadmpeg_ir::references::InstanceTarget;
use cadmpeg_ir::report::loss::LossNote;
use cadmpeg_ir::scalar::{FiniteReal, PositiveReal};
use cadmpeg_ir::units::FinitePoint3;

use super::pmi::attributes::{self, class_ref, expect, integer, text, Integer, Value};
use crate::container::{section_region, ContainerScan};
use crate::legacy::PrincipalUnitSystem;
use crate::loss::CreoLossCode;

const SECTION: &str = "BasicText";
const MASS_FIELD: &[u8] = b"\xe0\x00gen_mass_prop_data\0";
const UNIT_FIELD: &[u8] = b"\xe0\x00unit_arr\0";
/// The entry that holds the system properties of a part without a material.
const SYSTEM_MATERIAL: &str = "PTC_SYSTEM_MTRL_PROPS";

const AXES: usize = 3;
const PLACEMENT_SLOTS: usize = 12;
const INERTIA_ENTRIES: usize = 9;
/// The placement of a calculation in the model's own axes.
const MODEL_AXES: [f64; PLACEMENT_SLOTS] =
    [1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0];

const UNIT_KINDS: usize = 3;
/// The units that a stored factor counts: the inch, the hour, and a pound of
/// 0.45359 kg.
const BASE_LENGTH_MM: f64 = 25.4;
const BASE_TIME_S: f64 = 3600.0;
const BASE_MASS_KG: f64 = 0.453_59;
/// The base pound has five digits, so a stored factor gives a mass unit with a
/// relative error of about 5e-6.
const MASS_UNIT_ROUNDING: f64 = 2e-5;
const UNIT_ROUNDING: f64 = 1e-9;
/// Mass units in kilograms: kilogram, gram, avoirdupois pound, and tonne.
const MASS_UNITS: [(f64, Option<UnitSymbol>); 4] = [
    (1.0, Some(UnitSymbol::Kg)),
    (0.001, Some(UnitSymbol::G)),
    (0.453_592_37, Some(UnitSymbol::Lb)),
    (1000.0, None),
];

/// One complete mass record.
#[derive(Debug, Clone, PartialEq)]
struct MassRecord {
    calculation: Calculation,
    density: f64,
    density_flag: Integer,
    relative_density: f64,
    relative_density_flag: Integer,
    material: String,
}

/// The `p_calc_obj_mp` object: the values of a mass calculation in model
/// units.
#[derive(Debug, Clone, PartialEq)]
struct Calculation {
    revision: Integer,
    coordinate_system: Integer,
    placement: [f64; PLACEMENT_SLOTS],
    mass: f64,
    volume: f64,
    average_density: f64,
    surface_area: f64,
    centroid: [f64; AXES],
}

/// One calculated quantity under the key of its record.
type KeyedQuantity = (&'static str, DeclaredQuantity);

/// The units of the unit record.
#[derive(Debug, Clone, Copy, PartialEq)]
struct Units {
    length_mm: f64,
    mass_kg: f64,
    mass: Option<UnitSymbol>,
    time: Option<UnitSymbol>,
}

/// The unread bytes after the one field `header` of the `BasicText` sections.
/// `None` is a model that does not store the field.
fn unique_field<'a>(
    scan: &'a ContainerScan<'_>,
    header: &'a [u8],
) -> Option<Result<View<'a>, &'static str>> {
    let mut fields = scan
        .framing
        .sections
        .iter()
        .filter(|section| section.name() == SECTION)
        .filter_map(|section| section_region(&scan.framing.data, section))
        .flat_map(|region| {
            find_iter(region, header)
                .filter_map(move |offset| region.get(offset.checked_add(header.len())?..))
        });
    let field = fields.next()?;
    if fields.next().is_some() {
        return Some(Err("the model stores the record more than once"));
    }
    Some(Ok(View::over_retained(field)))
}

/// The model's mass record. `None` is a model that stores none.
fn stored_mass(scan: &ContainerScan<'_>) -> Option<Result<MassRecord, &'static str>> {
    let mut view = match unique_field(scan, MASS_FIELD)? {
        Ok(view) => view,
        Err(why) => return Some(Err(why)),
    };
    if view.unread().first() == Some(&0xe1) {
        return None;
    }
    Some(mass_record(&mut view).ok_or("its fields do not read"))
}

/// The model's unit record, where its length unit is the model's.
fn stored_units(scan: &ContainerScan<'_>) -> Result<Units, &'static str> {
    let mut view = unique_field(scan, UNIT_FIELD).ok_or("the model stores no unit record")??;
    let units = unit_record(&mut view).ok_or("the unit record does not read")?;
    let model = scan
        .framing
        .principal_unit
        .and_then(PrincipalUnitSystem::length_scale_mm)
        .ok_or("the model's length unit is unread")?;
    if near(units.length_mm, model.get(), UNIT_ROUNDING) {
        Ok(units)
    } else {
        Err("the unit record and the model's unit system disagree")
    }
}

fn near(value: f64, expected: f64, relative: f64) -> bool {
    (value - expected).abs() <= expected * relative
}

fn mass_record(view: &mut View<'_>) -> Option<MassRecord> {
    expect(view, b"\xe3")?;
    integer_field(view, b"\xe0\x01attr\0")?;
    for null_object in [
        &b"\xe0\x00p_mp_report_data\0"[..],
        b"\xe0\x00p_calc_mp\0",
        b"\xe0\x00p_assign_mp\0",
    ] {
        field(view, null_object)?;
        expect(view, b"\xe1")?;
    }
    field(view, b"\xe0\x00p_calc_obj_mp\0")?;
    let calculation = calculation(view)?;
    field(view, b"\xe0\x00p_leg_dens_data\0")?;
    expect(view, b"\xe3")?;
    let density = real_field(view, b"\xe0\x02density\0")?;
    let density_flag = integer_field(view, b"\xe0\x05init_dens\0")?;
    let relative_density = real_field(view, b"\xe0\x02rel_density\0")?;
    let relative_density_flag = integer_field(view, b"\xe0\x05init_rel_dens\0")?;
    field(view, b"\xe0\x0amat_name_ptr\0")?;
    let material = std::str::from_utf8(text(view)?).ok()?.to_owned();
    expect(view, b"\xe0\x00material_arr\0")?;
    Some(MassRecord {
        calculation,
        density,
        density_flag,
        relative_density,
        relative_density_flag,
        material,
    })
}

fn calculation(view: &mut View<'_>) -> Option<Calculation> {
    expect(view, b"\xe3")?;
    let revision = integer_field(view, b"\xe0\x01revnum\0")?;
    integer_field(view, b"\xe0\x01attr\0")?;
    field(view, b"\xe0\x00eps_data\0")?;
    expect(view, b"\xe2")?;
    integer_field(view, b"\xe0\x01eps_type\0")?;
    real_field(view, b"\xe0\x02eps\0")?;
    integer_field(view, b"\xe0\x01inertia_origin\0")?;
    field(view, b"\xe0\x00p_csys_data\0")?;
    expect(view, b"\xe3")?;
    integer_field(view, b"\xe0\x01attr\0")?;
    let coordinate_system = integer_field(view, b"\xe0\x01csys_id\0")?;
    field(view, b"\xe0\x02transf_to_local\0")?;
    let placement = placement(view)?;
    field(view, b"\xe0\x00mass\0")?;
    expect(view, b"\xe2")?;
    integer_field(view, b"\xe0\x01attr\0")?;
    let mass = real_field(view, b"\xe0\x02value\0")?;
    field(view, b"\xe0\x00volume\0")?;
    let volume = measure(view)?;
    field(view, b"\xe0\x00aver_density\0")?;
    let average_density = measure(view)?;
    field(view, b"\xe0\x00surfarea\0")?;
    let surface_area = measure(view)?;
    field(view, b"\xe0\x00cg\0")?;
    expect(view, b"\xe2")?;
    field(view, b"\xe0\x00vector\0")?;
    expect(view, b"\xf8\x03")?;
    let centroid = measures(view)?;
    field(view, b"\xe0\x00inertia\0")?;
    expect(view, b"\xe2")?;
    field(view, b"\xe0\x00matrix\0")?;
    expect(view, b"\xf9\x09\x03")?;
    measures::<INERTIA_ENTRIES>(view)?;
    Some(Calculation {
        revision,
        coordinate_system,
        placement,
        mass,
        volume,
        average_density,
        surface_area,
        centroid,
    })
}

/// A field header and the framing before its value: `f1`, `f2`, `f3`, or
/// `f4 <count>`.
fn field(view: &mut View<'_>, header: &[u8]) -> Option<()> {
    expect(view, header)?;
    closes(view)
}

fn closes(view: &mut View<'_>) -> Option<()> {
    match view.unread().first().copied() {
        Some(0xf1..=0xf3) => view.skip(1),
        Some(0xf4) => view.skip(2),
        _ => Some(()),
    }
}

fn integer_field(view: &mut View<'_>, header: &[u8]) -> Option<Integer> {
    field(view, header)?;
    integer(view)
}

fn real_field(view: &mut View<'_>, header: &[u8]) -> Option<f64> {
    field(view, header)?;
    real(view)
}

fn real(view: &mut View<'_>) -> Option<f64> {
    match attributes::real(view)? {
        Value::Real(value) => value,
        _ => None,
    }
}

/// One measure without field names: `e2 [f7 <class>] <attr> <value>`.
fn measure(view: &mut View<'_>) -> Option<f64> {
    expect(view, b"\xe2")?;
    class_ref(view)?;
    integer(view)?;
    real(view)
}

/// The elements of a measure array, from the class reference after its extent.
fn measures<const N: usize>(view: &mut View<'_>) -> Option<[f64; N]> {
    class_ref(view)?;
    expect(view, b"\xfb")?;
    let mut values = [0.0; N];
    for value in &mut values {
        closes(view)?;
        class_ref(view)?;
        *value = measure(view)?;
    }
    Some(values)
}

/// The four rows of a placement: `f9 04 03` and 12 scalars. `e4` repeats the
/// preceding scalar once and `e5` twice.
fn placement(view: &mut View<'_>) -> Option<[f64; PLACEMENT_SLOTS]> {
    expect(view, b"\xf9\x04\x03")?;
    let mut values = [0.0; PLACEMENT_SLOTS];
    let mut slots = values.iter_mut();
    let mut previous = None;
    while slots.len() > 0 {
        let (value, count) = match view.unread().first()? {
            0xe4 => {
                view.skip(1)?;
                (previous?, 1)
            }
            0xe5 => {
                view.skip(1)?;
                (previous?, 2)
            }
            _ => (real(view)?, 1),
        };
        for _ in 0..count {
            *slots.next()? = value;
        }
        previous = Some(value);
    }
    Some(values)
}

/// The three rows of a unit record: one length, one mass, and one time unit.
fn unit_record(view: &mut View<'_>) -> Option<Units> {
    closes(view)?;
    expect(view, b"\xf8\x03")?;
    class_ref(view)?;
    expect(view, b"\xfb")?;
    let mut factors = [None; UNIT_KINDS];
    for row in 0..UNIT_KINDS {
        let (factor, kind) = if row == 0 {
            labelled_unit(view)?
        } else {
            positional_unit(view)?
        };
        let slot = factors.get_mut(usize::try_from(kind).ok()?)?;
        slot.replace(factor).is_none().then_some(())?;
    }
    expect(view, b"\xe0\x00p_unit_info\0")?;
    let [Some(length), Some(mass), Some(time)] = factors else {
        return None;
    };
    let mass = mass * BASE_MASS_KG;
    let (mass_kg, mass) = MASS_UNITS
        .into_iter()
        .find(|(unit, _)| near(mass, *unit, MASS_UNIT_ROUNDING))?;
    Some(Units {
        length_mm: length * BASE_LENGTH_MM,
        mass_kg,
        mass,
        time: near(time * BASE_TIME_S, 1.0, UNIT_ROUNDING).then_some(UnitSymbol::S),
    })
}

fn labelled_unit(view: &mut View<'_>) -> Option<(f64, u32)> {
    expect(view, b"\xe2")?;
    integer_field(view, b"\xe0\x01type\0")?;
    let factor = real_field(view, b"\xe0\x02factor\0")?;
    field(view, b"\xe0\x0aname\0")?;
    text(view)?;
    let kind = integer_field(view, b"\xe0\x01unit_type\0")?.value()?;
    closes(view)?;
    class_ref(view)?;
    Some((factor, kind))
}

fn positional_unit(view: &mut View<'_>) -> Option<(f64, u32)> {
    expect(view, b"\xe2")?;
    integer(view)?;
    let factor = real(view)?;
    text(view)?;
    Some((factor, integer(view)?.value()?))
}

impl MassRecord {
    /// The stored density in model units. `None` is an unset density.
    fn density(&self) -> Result<Option<f64>, &'static str> {
        if self.relative_density_flag != Integer::Value(0) || self.relative_density != 0.0 {
            return Err("its relative density is not unset");
        }
        match self.density_flag {
            Integer::Value(0) if self.density == 0.0 => Ok(None),
            Integer::Value(1) if self.density > 0.0 => Ok(Some(self.density)),
            _ => Err("its density and the flag of its density disagree"),
        }
    }

    /// The material that the record names, other than the system entry.
    fn material(&self) -> Option<&str> {
        let name = self.material.as_str();
        (!name.trim().is_empty() && name != SYSTEM_MATERIAL).then_some(name)
    }
}

impl Calculation {
    fn has_values(&self) -> bool {
        [
            self.mass,
            self.volume,
            self.average_density,
            self.surface_area,
        ]
        .iter()
        .chain(&self.centroid)
        .any(|value| *value != 0.0)
    }

    /// Whether the centroid is in the model's own axes.
    fn in_model_axes(&self) -> bool {
        self.coordinate_system == Integer::Null && self.placement == MODEL_AXES
    }

    /// The volume, the area of all faces, and the centroid in canonical units.
    /// `None` is a record without a calculation. A centroid in other axes than
    /// the model's is left out.
    fn quantities(
        &self,
        units: Result<Units, &'static str>,
    ) -> Result<Option<Vec<KeyedQuantity>>, &'static str> {
        if self.revision == Integer::Null {
            return if self.has_values() {
                Err("its calculated values have no revision")
            } else {
                Ok(None)
            };
        }
        let scale = units?.length_mm;
        let positive = |value: f64| {
            PositiveReal::new(value)
                .and_then(|value| FiniteReal::new(value.get()))
                .ok_or("a calculated volume or area is not positive")
        };
        let mut quantities = vec![
            (
                "volume",
                DeclaredQuantity::Volume {
                    value: positive(self.volume * scale.powi(3))?,
                },
            ),
            (
                "area",
                DeclaredQuantity::SolidArea {
                    value: positive(self.surface_area * scale.powi(2))?,
                },
            ),
        ];
        if self.in_model_axes() {
            let [x, y, z] = self.centroid.map(|value| FiniteReal::new(value * scale));
            let (Some(x), Some(y), Some(z)) = (x, y, z) else {
                return Err("a calculated centroid is not finite");
            };
            quantities.push((
                "centroid",
                DeclaredQuantity::SolidCentroid {
                    value: FinitePoint3::from_coordinates(x, y, z),
                },
            ));
        }
        Ok(Some(quantities))
    }
}

/// The mass and time units of the model's unit record.
pub(super) fn authored_units(scan: &ContainerScan<'_>) -> (Option<UnitSymbol>, Option<UnitSymbol>) {
    stored_units(scan).map_or((None, None), |units| (units.mass, units.time))
}

/// What the mass record stores, for the source metadata.
pub(super) fn source_attributes(scan: &ContainerScan<'_>) -> Vec<(&'static str, String)> {
    let Some(Ok(record)) = stored_mass(scan) else {
        return Vec::new();
    };
    let density = match record.density() {
        Ok(None) => "unset",
        Ok(Some(_)) => "set",
        Err(_) => "unread",
    };
    let calculation = match record.calculation.revision {
        Integer::Null => "unset".to_owned(),
        Integer::Value(revision) => format!("revision {revision}"),
    };
    let mut attributes = vec![
        ("mass_record.density", density.to_owned()),
        ("mass_record.calculation", calculation),
    ];
    if !record.material.trim().is_empty() {
        attributes.push(("mass_record.material_name", record.material));
    }
    attributes
}

/// States the material, density, and calculated quantities of the mass record
/// on the definition `root`, and returns a note for each part that is assumed
/// or not stated.
pub(super) fn state(
    ctx: &DecodeContext<'_>,
    scan: &ContainerScan<'_>,
    ir: &mut CadIr,
    root: &ProductDefinitionId,
) -> Result<Vec<LossNote>, CodecError> {
    let mut notes = Vec::new();
    let record = match stored_mass(scan) {
        None => return Ok(notes),
        Some(Err(why)) => {
            notes.push(unresolved(why));
            return Ok(notes);
        }
        Some(Ok(record)) => record,
    };
    let units = stored_units(scan);
    let density = canonical_density(&record, units).unwrap_or_else(|why| {
        notes.push(unresolved(why));
        None
    });
    if density.is_some() {
        notes.push(
            CreoLossCode::MassDensityFlagAssumed
                .note("the density of the mass record is read as set because its flag is 1"),
        );
    }
    state_material(ctx, scan, ir, root, record.material(), density, &mut notes)?;
    match record.calculation.quantities(units) {
        Ok(None) => {}
        Ok(Some(quantities)) => {
            notes.push(CreoLossCode::MassCalculationAssumed.note(
                "the calculated quantities of the mass record are read as the values of the last \
                 mass calculation; its mass and inertia are not stated, and no field shows that \
                 the calculation is current",
            ));
            if !record.calculation.in_model_axes() {
                notes.push(unresolved(
                    "its centroid is not in the coordinate system of the model",
                ));
            }
            state_quantities(ctx, ir, root, quantities)?;
        }
        Err(why) => notes.push(unresolved(why)),
    }
    Ok(notes)
}

fn unresolved(why: &str) -> LossNote {
    CreoLossCode::MassRecordUnresolved.note(format!(
        "a part of the model's mass record is not stated: {why}"
    ))
}

/// The density in kilograms per cubic millimetre.
fn canonical_density(
    record: &MassRecord,
    units: Result<Units, &'static str>,
) -> Result<Option<PositiveReal>, &'static str> {
    let Some(density) = record.density()? else {
        return Ok(None);
    };
    let units = units?;
    PositiveReal::new(density * units.mass_kg / units.length_mm.powi(3))
        .map(Some)
        .ok_or("its density is out of range")
}

/// Adds the named material, and the definition's material or density where the
/// part has one body. A part with more bodies can give each body its own
/// material.
fn state_material(
    ctx: &DecodeContext<'_>,
    scan: &ContainerScan<'_>,
    ir: &mut CadIr,
    root: &ProductDefinitionId,
    name: Option<&str>,
    density: Option<PositiveReal>,
    notes: &mut Vec<LossNote>,
) -> Result<(), CodecError> {
    if name.is_none() && density.is_none() {
        return Ok(());
    }
    let mut material = None;
    if let Some(name) = name {
        ctx.charge_entities(1, "admit Creo physical materials")?;
        ctx.retain_bytes(u64_from_index(name.len()), "retain Creo material names")?;
        let id = crate::identity::compose_checked::<PhysicalMaterialId>(
            &crate::identity::MODEL_PHYSICAL_MATERIAL,
            "part",
        )?;
        ir.model.physical_materials.push(PhysicalMaterial {
            id: id.clone(),
            name: Some(name.to_owned()),
            density,
            static_friction: None,
            dynamic_friction: None,
            restitution: None,
        });
        material = Some(id);
    }
    if scan.framing.declared_body_count != Some(1) {
        notes.push(unresolved(
            "its material and density have no body because the part does not declare one body",
        ));
        return Ok(());
    }
    ctx.charge_entities(1, "admit Creo mass properties")?;
    ir.model.mass_properties.push(MassProperties {
        id: crate::identity::compose_checked::<MassPropertiesId>(
            &crate::identity::MODEL_MASS_PROPERTIES,
            "part",
        )?,
        target: InstanceTarget::new(PhysicsTarget::Definition {
            definition: root.clone(),
        }),
        mass: None,
        density: if material.is_some() { None } else { density },
        center_of_mass: None,
        inertia: None,
        material,
    });
    Ok(())
}

fn state_quantities(
    ctx: &DecodeContext<'_>,
    ir: &mut CadIr,
    root: &ProductDefinitionId,
    quantities: Vec<KeyedQuantity>,
) -> Result<(), CodecError> {
    ctx.charge_entities(
        u64_from_index(quantities.len()),
        "admit Creo declared measures",
    )?;
    for (key, quantity) in quantities {
        let id = crate::identity::compose_checked::<DeclaredMeasureId>(
            &crate::identity::MODEL_DECLARED_MEASURE,
            format_args!("mass-record-{key}"),
        )?;
        ir.model.declared_measures.push(
            DeclaredMeasure::new(
                id,
                DeclaredTarget::Definition {
                    definition: root.clone(),
                },
                quantity,
            )
            .with_basis(MeasureBasis::Cache),
        );
    }
    Ok(())
}

#[cfg(test)]
mod tests;
