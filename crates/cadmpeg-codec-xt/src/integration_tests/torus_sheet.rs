// SPDX-License-Identifier: Apache-2.0
//! The sheet that a face on a self-crossing torus lies on.

use cadmpeg_ir::geometry::procedural_surfaces::ProceduralSurfaceDefinition;
use cadmpeg_parasolid::test_support::xt_nodes::spindle_torus_point_face_stream;

use super::decode;
use crate::loss::XtLossCode;
use crate::test_support::transmit_file;

/// The point of the face boundary in metres, the sheet that the torus states,
/// and the loss that is charged.
const CASES: [([f64; 3], Option<bool>, Option<XtLossCode>); 4] = [
    ([0.008, 0.0, 0.0], Some(true), None),
    ([0.002, 0.0, 0.0], Some(false), None),
    (
        [0.0081, 0.0, 0.0],
        Some(true),
        Some(XtLossCode::GeometryTorusSheetAssumed),
    ),
    (
        [0.0, 0.0, 0.004],
        None,
        Some(XtLossCode::GeometryTorusSheetUnresolved),
    ),
];

#[test]
fn a_face_on_a_self_crossing_torus_states_the_sheet_of_its_boundary() {
    for (point, outer, loss) in CASES {
        let decoded = decode(&transmit_file(
            "binary",
            "\n",
            &spindle_torus_point_face_stream(point),
        ))
        .unwrap();
        let model = &decoded.ir().geometry;
        assert_eq!(model.faces.len(), 1, "{point:?}");
        let sheets: Vec<bool> = model
            .procedural_surfaces
            .iter()
            .filter_map(|construction| match construction.definition() {
                ProceduralSurfaceDefinition::DegenerateTorus { select_outer } => {
                    Some(*select_outer)
                }
                _ => None,
            })
            .collect();
        assert_eq!(sheets, Vec::from_iter(outer), "{point:?}");
        for code in [
            XtLossCode::GeometryTorusSheetAssumed,
            XtLossCode::GeometryTorusSheetUnresolved,
        ] {
            let charged = decoded
                .report()
                .losses
                .iter()
                .filter(|note| note.code == code.kind())
                .count();
            assert_eq!(charged, usize::from(loss == Some(code)), "{point:?}");
        }
    }
}
