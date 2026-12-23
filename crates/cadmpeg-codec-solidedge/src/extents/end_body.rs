// SPDX-License-Identifier: Apache-2.0
//! The position of the end body of extent kind `15` relative to the start
//! plane (`docs/formats/solidedge.md` §6.2).

use std::collections::BTreeSet;

use cadmpeg_ir::document::CadIr;
use cadmpeg_ir::ids::BodyId;
use cadmpeg_ir::math::Vector3;
use cadmpeg_ir::topology::Edge;

use super::{plane_order, PlaneOrder};

/// The positions of the vertices of the stored body `body`.
fn vertex_positions(ir: &CadIr, body: &BodyId) -> Vec<Vector3> {
    let topology = &ir.geometry;
    let regions = topology
        .regions
        .iter()
        .filter(|region| &region.body == body)
        .map(|region| &region.id)
        .collect::<BTreeSet<_>>();
    let shells = topology
        .shells
        .iter()
        .filter(|shell| regions.contains(&shell.region))
        .map(|shell| &shell.id)
        .collect::<BTreeSet<_>>();
    let faces = topology
        .faces
        .iter()
        .filter(|face| shells.contains(&face.shell))
        .map(|face| &face.id)
        .collect::<BTreeSet<_>>();
    let loops = topology
        .loops
        .iter()
        .filter(|ring| faces.contains(&ring.face))
        .map(|ring| &ring.id)
        .collect::<BTreeSet<_>>();
    let edges = topology
        .coedges
        .iter()
        .filter(|coedge| loops.contains(&coedge.owner_loop))
        .map(|coedge| &coedge.edge)
        .collect::<BTreeSet<_>>();
    let vertices = topology
        .edges
        .iter()
        .filter(|edge| edges.contains(&edge.id))
        .flat_map(Edge::vertices)
        .collect::<BTreeSet<_>>();
    let points = topology
        .vertices
        .iter()
        .filter(|vertex| vertices.contains(&vertex.id))
        .map(|vertex| &vertex.point)
        .collect::<BTreeSet<_>>();
    topology
        .points
        .iter()
        .filter(|point| points.contains(&point.id))
        .map(|point| {
            let position = point.position().get();
            Vector3::new(position.x, position.y, position.z)
        })
        .collect()
}

/// The order of the start plane and the end body `body` along the profile
/// normal. The start plane has the height `constant` plus `gradient` times a
/// position. `None` where the vertices of the body do not lie on one side of
/// the plane.
pub(super) fn order(
    ir: &CadIr,
    body: &BodyId,
    normal: Vector3,
    (constant, gradient): (f64, Vector3),
) -> Option<PlaneOrder> {
    let (low, high) = vertex_positions(ir, body)
        .into_iter()
        .map(|position| normal.dot(position) - gradient.dot(position) - constant)
        .fold((f64::INFINITY, f64::NEG_INFINITY), |(low, high), height| {
            (low.min(height), high.max(height))
        });
    plane_order(low, high).filter(|order| *order != PlaneOrder::Unproved)
}

#[cfg(test)]
mod tests {
    #![allow(clippy::unwrap_used)]

    use std::io::Cursor;

    use cadmpeg_ir::codec::{Codec, DecodeOptions};
    use cadmpeg_ir::ids::BodyId;
    use cadmpeg_ir::math::Vector3;

    use super::{order, vertex_positions, PlaneOrder};

    #[test]
    fn a_body_on_one_side_of_the_start_plane_orders_the_limits() {
        let decoded = crate::SolidEdgeCodec
            .decode(
                &mut Cursor::new(crate::test_support::with_partitions(&[
                    crate::test_support::cube_partition(),
                ])),
                &DecodeOptions::default(),
            )
            .unwrap();
        let ir = decoded.ir();
        let body = &ir.geometry.bodies[0].id;
        let positions = vertex_positions(ir, body);
        assert_eq!(positions.len(), 8);
        let heights = positions.iter().map(|position| position.z);
        let low = heights.clone().fold(f64::INFINITY, f64::min);
        let high = heights.fold(f64::NEG_INFINITY, f64::max);
        let normal = Vector3::new(0.0, 0.0, 1.0);
        let level = Vector3::new(0.0, 0.0, 0.0);
        let at = |height: f64, gradient| order(ir, body, normal, (height, gradient));
        assert_eq!(at(low - 1.0, level), Some(PlaneOrder::Stored));
        assert_eq!(at(low, level), Some(PlaneOrder::Stored));
        assert_eq!(at(high, level), Some(PlaneOrder::Reversed));
        assert_eq!(at(high + 1.0, level), Some(PlaneOrder::Reversed));
        assert_eq!(at(low.midpoint(high), level), None);
        // A steep plane through the centre has vertices on both sides.
        let far = positions
            .iter()
            .map(|position| position.x.abs())
            .fold(1.0, f64::max);
        let steep = Vector3::new(1e3 * (high - low) / far, 0.0, 0.0);
        let centre = positions.iter().map(|position| position.x).sum::<f64>() / 8.0;
        assert_eq!(at(low - steep.x * centre, steep), None);
        let absent = BodyId::compose(
            &cadmpeg_ir::identity_namespace!("solidedge", "model", "body"),
            cadmpeg_ir::identity_key!("absent"),
        );
        assert_eq!(order(ir, &absent, normal, (0.0, level)), None);
    }
}
