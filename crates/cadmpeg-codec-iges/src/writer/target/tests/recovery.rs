// SPDX-License-Identifier: Apache-2.0

use std::borrow::Cow;
use std::collections::HashSet;

use cadmpeg_ir::codec::write::edge_recovery::EdgeRecovery;
use cadmpeg_ir::examples::unit_cube;

use super::super::recovery_losses;

#[test]
fn recovery_charges_only_sampled_operations() {
    let ir = unit_cube().unwrap();
    let mut recovered = EdgeRecovery {
        document: Cow::Borrowed(&ir),
        recovered_edges: HashSet::new(),
        sampled_agreements: Vec::new(),
        sampled_fits: Vec::new(),
        residual_limit: ir.tolerances.linear.get() / 4.0,
    };
    assert!(recovery_losses(&recovered).is_empty());
    recovered
        .sampled_agreements
        .push(ir.geometry.edges[0].id.clone());
    let losses = recovery_losses(&recovered);
    assert_eq!(losses.len(), 1);
    assert!(losses[0].message.contains("endpoint tolerances"));
    recovered.sampled_fits.push(ir.geometry.edges[0].id.clone());
    let losses = recovery_losses(&recovered);
    assert_eq!(losses.len(), 2);
    assert!(losses[1].message.contains("one quarter"));
    assert!(losses[1].message.contains("0, 0.125, 0.5, 0.875, 1"));
    assert!(losses[1].message.contains("between probes is assumed"));
}

#[test]
fn agreement_reports_the_largest_incident_tolerance() {
    use cadmpeg_ir::scalar::PositiveLength;
    for (edge_limit, vertex_limit, expected) in [(2.0, 1.0, "within 2 "), (1.0, 3.0, "within 3 ")] {
        let mut ir = unit_cube().unwrap();
        let id = ir.geometry.edges[0].id.clone();
        ir.geometry.edges[0].tolerance = PositiveLength::new(edge_limit);
        let start = ir.geometry.edges[0].ends.as_ref().unwrap().start.clone();
        ir.geometry
            .vertices
            .iter_mut()
            .find(|vertex| vertex.id == start)
            .unwrap()
            .tolerance = PositiveLength::new(vertex_limit);
        let recovered = EdgeRecovery {
            document: Cow::Borrowed(&ir),
            recovered_edges: HashSet::new(),
            sampled_agreements: vec![id],
            sampled_fits: Vec::new(),
            residual_limit: ir.tolerances.linear.get() / 4.0,
        };
        assert!(recovery_losses(&recovered)[0].message.contains(expected));
    }
}
