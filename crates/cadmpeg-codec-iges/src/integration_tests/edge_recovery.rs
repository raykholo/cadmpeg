// SPDX-License-Identifier: Apache-2.0

use std::io::Cursor;

use cadmpeg_ir::codec::{Codec, DecodeOptions};
use cadmpeg_ir::examples::unit_cube;
use cadmpeg_ir::topology::EdgeCarrier;

use crate::test_support::{edge_recovery::attach_pcurve, plan_at};
use crate::{IgesCodec, IgesVersion};

#[test]
fn sampled_recovery_writes_shared_cube_edge_and_decodes_solid() {
    let mut ir = unit_cube().unwrap();
    let edge = ir.geometry.edges[0].id.clone();
    let uses: Vec<_> = ir
        .geometry
        .coedges
        .iter()
        .enumerate()
        .filter_map(|(i, coedge)| (coedge.edge == edge).then_some(i))
        .collect();
    assert_eq!(uses.len(), 2);
    for ordinal in uses {
        attach_pcurve(&mut ir, ordinal, false, 0.0);
    }
    ir.geometry.edges[0].carrier = EdgeCarrier::Free;
    let plan = plan_at(IgesVersion::V5_3, &ir, None).unwrap();
    let agreement = plan
        .report()
        .losses
        .iter()
        .find(|loss| loss.code.ends_with("edge-pcurve-agreement-sampled"))
        .unwrap();
    assert!(agreement.message.contains("0, 0.25, 0.5, 0.75, 1"));
    assert!(agreement.message.contains("between samples is assumed"));
    let mut bytes = Vec::new();
    plan.write_to(&mut bytes).unwrap();
    let decoded = IgesCodec
        .decode(&mut Cursor::new(bytes), &DecodeOptions::default())
        .unwrap();
    assert_eq!(decoded.ir().geometry.edges.len(), 12);
    assert_eq!(decoded.ir().geometry.faces.len(), 6);
    assert!(decoded
        .ir()
        .geometry
        .edges
        .iter()
        .all(|edge| edge.curve().is_some()));
    assert!(ir.geometry.edges[0].curve().is_none());
}
