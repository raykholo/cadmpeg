// SPDX-License-Identifier: Apache-2.0

use cadmpeg_ir::codec::{Codec, DecodeOptions};
use cadmpeg_ir::geometry::{CurveGeometry, SolvedCurveGeometry};

use super::super::{brep_losses, Brep};

fn sphere_patch() -> Brep {
    let bytes = crate::test_support::container::sldprt_with_body(
        &crate::test_support::parasolid::sphere_patch_body(),
    );
    let decoded = crate::SldprtCodec
        .decode(&mut std::io::Cursor::new(bytes), &DecodeOptions::default())
        .unwrap();
    let geometry = &decoded.ir().geometry;
    assert_eq!(geometry.faces.len(), 1);
    assert_eq!(geometry.edges.len(), 4);
    assert_eq!(geometry.coedges.len(), 4);
    Brep {
        faces: geometry.faces.clone(),
        loops: geometry.loops.clone(),
        edges: geometry.edges.clone(),
        coedges: geometry.coedges.clone(),
        curves: geometry.curves.clone(),
        ..Brep::default()
    }
}

fn assert_unpaired(brep: &mut Brep, count: usize) {
    let losses = brep_losses(brep);
    let loss = losses
        .iter()
        .find(|loss| loss.code.local_code() == "topology.shell-edge-unpaired")
        .unwrap();
    assert_eq!(
        loss.message,
        format!("{count} shell edge(s) have other than two coedge uses; shell closure is not established.")
    );
}

fn pole_edge(brep: &Brep) -> usize {
    let curve = brep
        .curves
        .iter()
        .find(|curve| {
            matches!(
                curve.geometry,
                CurveGeometry::Solved(SolvedCurveGeometry::Degenerate(_))
            )
        })
        .unwrap();
    brep.edges
        .iter()
        .position(|edge| edge.curve() == Some(&curve.id))
        .unwrap()
}

#[test]
fn a_single_degenerate_pole_use_does_not_charge_shell_closure() {
    assert_unpaired(&mut sphere_patch(), 3);
}

#[test]
fn a_closed_nondegenerate_edge_still_charges_shell_closure() {
    let mut brep = sphere_patch();
    let circle = brep
        .curves
        .iter()
        .find(|curve| {
            matches!(
                curve.geometry,
                CurveGeometry::Solved(SolvedCurveGeometry::Circle(_))
            )
        })
        .unwrap()
        .geometry
        .clone();
    let curve = brep.edges[pole_edge(&brep)].curve().unwrap().clone();
    brep.curves
        .iter_mut()
        .find(|candidate| candidate.id == curve)
        .unwrap()
        .geometry = circle;
    assert_unpaired(&mut brep, 4);
}

#[test]
fn a_degenerate_edge_with_three_uses_still_charges_shell_closure() {
    let mut brep = sphere_patch();
    let edge = &brep.edges[pole_edge(&brep)];
    let coedge = brep
        .coedges
        .iter()
        .find(|coedge| coedge.edge == edge.id)
        .unwrap()
        .clone();
    for key in ["extra-a", "extra-b"] {
        let mut extra = coedge.clone();
        extra.id = format!("sldprt:test:coedge#{key}").try_into().unwrap();
        brep.coedges.push(extra);
    }
    assert_unpaired(&mut brep, 4);
}

#[test]
fn a_degenerate_carrier_with_distinct_vertices_still_charges_shell_closure() {
    let mut brep = sphere_patch();
    let pole = pole_edge(&brep);
    brep.edges[pole].ends.as_mut().unwrap().end = "sldprt:test:vertex#other".try_into().unwrap();
    assert_unpaired(&mut brep, 4);
}

#[test]
fn a_degenerate_single_use_with_another_radial_successor_still_charges_shell_closure() {
    let mut brep = sphere_patch();
    let edge = &brep.edges[pole_edge(&brep)];
    let coedge = brep
        .coedges
        .iter_mut()
        .find(|coedge| coedge.edge == edge.id)
        .unwrap();
    coedge.radial_next = "sldprt:test:coedge#other".try_into().unwrap();
    assert_unpaired(&mut brep, 4);
}

#[test]
fn a_self_radial_use_in_another_shell_does_not_clear_a_dangling_use() {
    let mut brep = sphere_patch();
    let edge = &brep.edges[pole_edge(&brep)];
    let coedge = brep
        .coedges
        .iter_mut()
        .find(|coedge| coedge.edge == edge.id)
        .unwrap();
    let mut other = coedge.clone();
    coedge.radial_next = "sldprt:test:coedge#missing".try_into().unwrap();
    let mut face = brep.faces[0].clone();
    face.id = "sldprt:test:face#other".try_into().unwrap();
    face.shell = "sldprt:test:shell#other".try_into().unwrap();
    let mut lp = brep.loops[0].clone();
    lp.id = "sldprt:test:loop#other".try_into().unwrap();
    lp.face = face.id.clone();
    other.id = "sldprt:test:coedge#other".try_into().unwrap();
    other.radial_next = other.id.clone();
    other.owner_loop = lp.id.clone();
    lp.boundary = cadmpeg_ir::topology::LoopBoundary::Ring(
        cadmpeg_ir::topology::LoopRing::new(vec![other.id.clone()], Vec::new()).unwrap(),
    );
    face.loops = cadmpeg_ir::topology::FaceLoops::unspecified(vec![lp.id.clone()]);
    brep.faces.push(face);
    brep.loops.push(lp);
    brep.coedges.push(other);
    assert_unpaired(&mut brep, 4);
}
