// SPDX-License-Identifier: Apache-2.0
//! The datum features of NIST CTC-01.

use crate::test_support::test_design as design;

pub(super) fn nist_ctc_01_default_coordinate_system_is_a_placed_datum(ir: &cadmpeg_ir::CadIr) {
    let feature = design::feature(ir, 7);
    assert_eq!(feature.name.as_deref(), Some("PRT_CSYS_DEF"));
    let frame = design::datum_frame(feature).expect("stored frame");
    assert_eq!(frame.origin, cadmpeg_ir::units::FinitePoint3::ZERO);
    assert_eq!(<[f64; 3]>::from(*frame.x_axis.as_raw()), [1.0, 0.0, 0.0]);
    assert_eq!(<[f64; 3]>::from(*frame.z_axis.as_raw()), [0.0, 0.0, 1.0]);
}
