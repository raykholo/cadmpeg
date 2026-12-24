// SPDX-License-Identifier: Apache-2.0
//! Synthetic `gen_mass_prop_data` and `unit_arr` records.

/// Stored factors of the millimetre and the kilogram.
pub(crate) const MILLIMETRE: &[u8] = b"\x28\xa4\x28\x50\xa1\x42\x85\x0a";
pub(crate) const KILOGRAM: &[u8] = b"\x8c\xa3\x17\x39\x78\xb1\xab";
/// Stored factor of the inch and of the pound.
pub(crate) const BASE_UNIT: &[u8] = b"\x0f";
const SECOND: &[u8] = b"\x28\x32\x34\x56\x78\x9a\xbc\xdf";
/// The compact integer without a value.
pub(crate) const NULL: u8 = 0xf6;

/// The fields of a mass record that a test sets. The default is the record of
/// a part without a material and without a calculation.
#[derive(Debug, Clone)]
pub(crate) struct MassFields<'a> {
    pub(crate) revision: u8,
    pub(crate) coordinate_system: u8,
    pub(crate) mass: f64,
    pub(crate) volume: f64,
    pub(crate) area: f64,
    pub(crate) centroid: [f64; 3],
    pub(crate) density: f64,
    pub(crate) density_flag: u8,
    pub(crate) relative_density_flag: u8,
    pub(crate) material: &'a str,
}

impl Default for MassFields<'_> {
    fn default() -> Self {
        Self {
            revision: NULL,
            coordinate_system: NULL,
            mass: 0.0,
            volume: 0.0,
            area: 0.0,
            centroid: [0.0; 3],
            density: 0.0,
            density_flag: 0,
            relative_density_flag: 0,
            material: "PTC_SYSTEM_MTRL_PROPS",
        }
    }
}

/// The token `18` for zero, and the full-width form for each other value.
fn real(value: f64) -> Vec<u8> {
    if value == 0.0 {
        return vec![0x18];
    }
    let mut bytes = vec![0xed];
    bytes.extend_from_slice(&value.to_be_bytes());
    bytes
}

/// A mass record and the header of the field after it.
pub(crate) fn mass_record(fields: &MassFields<'_>) -> Vec<u8> {
    let [x, y, z] = fields.centroid.map(real);
    let mut inertia = b"\xe2\xf7\x13\x01\x18\xf1\xf7\x1b".to_vec();
    inertia.extend_from_slice(&b"\xe2\x01\x18".repeat(8));
    [
        &b"\xe0\x00gen_mass_prop_data\0\xe3\xe0\x01attr\0\x00"[..],
        b"\xe0\x00p_mp_report_data\0\xe1\xe0\x00p_calc_mp\0\xe1\xe0\x00p_assign_mp\0\xe1",
        b"\xe0\x00p_calc_obj_mp\0\xe3\xe0\x01revnum\0",
        &[fields.revision],
        b"\xe0\x01attr\0\x00\xe0\x00eps_data\0\xe2\xe0\x01eps_type\0\x01\xe0\x02eps\0\x18",
        b"\xe0\x01inertia_origin\0\xf1\x00\xe0\x00p_csys_data\0\xe3\xe0\x01attr\0\x00",
        b"\xe0\x01csys_id\0",
        &[fields.coordinate_system],
        b"\xe0\x02transf_to_local\0\xf9\x04\x03\x0f\x18\xe5\x0f\x18\xe5\x0f\x18\xe5",
        b"\xe0\x00mass\0\xf1\xe2\xe0\x01attr\0\x00\xe0\x02value\0",
        &real(fields.mass),
        b"\xe0\x00volume\0\xf1\xe2\xf7\x13\x01",
        &real(fields.volume),
        b"\xe0\x00aver_density\0\xe2\xf7\x13\x00\x18\xe0\x00surfarea\0\xe2\xf7\x13\x01",
        &real(fields.area),
        b"\xe0\x00cg\0\xe2\xe0\x00vector\0\xf8\x03\xf7\x19\xfb\xe2\xf7\x13\x01",
        &x,
        b"\xf7\x19\xe2\x01",
        &y,
        b"\xe2\x01",
        &z,
        b"\xe0\x00inertia\0\xf3\xe2\xe0\x00matrix\0\xf9\x09\x03\xf7\x1b\xfb",
        &inertia,
        b"\xe0\x00p_leg_dens_data\0\xf4\x04\xe3\xe0\x02density\0",
        &real(fields.density),
        b"\xe0\x05init_dens\0",
        &[fields.density_flag],
        b"\xe0\x02rel_density\0\x18\xe0\x05init_rel_dens\0",
        &[fields.relative_density_flag],
        b"\xe0\x0amat_name_ptr\0\xf2",
        fields.material.as_bytes(),
        b"\0\xe0\x00material_arr\0",
    ]
    .concat()
}

/// A unit record with the factors `length` and `mass`, and the header of the
/// field after it.
pub(crate) fn unit_record(length: &[u8], mass: &[u8]) -> Vec<u8> {
    [
        &b"\xe0\x00unit_arr\0\xf4\x06\xf8\x03\xf7\x2c\xfb\xe2\xe0\x01type\0\x0b"[..],
        b"\xe0\x02factor\0",
        length,
        b"\xe0\x0aname\0L\0\xe0\x01unit_type\0\x00\xf1\xf7\x2c\xe2\x0c",
        mass,
        b"M\0\x01\xe2\x0d",
        SECOND,
        b"SECS\0\x02\xe0\x00p_unit_info\0",
    ]
    .concat()
}

/// The sections of a part with one body: `basic_text`, the unit selector
/// `system`, and the body count.
pub(crate) fn sections(basic_text: Vec<u8>, system: u8) -> Vec<(&'static str, Vec<u8>)> {
    let mut data = b"\xe0\x01_principal_sys_units_id\0".to_vec();
    data.push(system);
    vec![
        ("BasicText", basic_text),
        ("BasicData", data),
        ("Geomlists", b"\xe0\x01n_bodies\0\x01".to_vec()),
    ]
}
