// SPDX-License-Identifier: Apache-2.0
//! The decoded edge and vertex types an attachment support names.

use std::collections::{HashMap, HashSet};

use cadmpeg_ir::document::Topology;
use cadmpeg_ir::geometry::{CurveGeometry, SolvedCurveGeometry};
use cadmpeg_ir::topology::EdgeCarrier;

use crate::native::PropertyRecord;
use crate::topology_transfer::TopologyOccurrence;

pub(in crate::design::v11) struct SupportGeometry<'a> {
    shapes: HashMap<&'a str, Option<&'a str>>,
    occurrences: HashMap<(&'a str, &'a str, usize), Option<&'a str>>,
    straight_edges: HashSet<&'a str>,
    vertices: HashSet<&'a str>,
}

impl<'a> SupportGeometry<'a> {
    pub(in crate::design::v11) fn new(
        geometry: &'a Topology,
        properties: &'a [PropertyRecord],
        occurrences: &'a [TopologyOccurrence],
    ) -> Self {
        let mut shapes = HashMap::new();
        for property in properties.iter().filter(|property| property.name == "Shape") {
            let shape =
                (property.type_name == "Part::PropertyPartShape").then_some(property.id.as_str());
            shapes
                .entry(property.owner.as_str())
                .and_modify(|entry| *entry = None)
                .or_insert(shape);
        }
        let lines = geometry
            .curves
            .iter()
            .filter_map(|curve| {
                let CurveGeometry::Solved(basis) = &curve.geometry else {
                    return None;
                };
                let mut basis = basis;
                while let SolvedCurveGeometry::Transformed(placed) = basis {
                    basis = placed.basis();
                }
                matches!(basis, SolvedCurveGeometry::Line(_)).then_some(&curve.id)
            })
            .collect::<HashSet<_>>();
        let straight_edges = geometry
            .edges
            .iter()
            .filter_map(|edge| {
                let (EdgeCarrier::Curve(curve) | EdgeCarrier::Bounded(curve, _)) = &edge.carrier
                else {
                    return None;
                };
                lines.contains(curve).then_some(edge.id.as_str())
            })
            .collect();
        let points = geometry
            .points
            .iter()
            .map(|point| &point.id)
            .collect::<HashSet<_>>();
        let vertices = geometry
            .vertices
            .iter()
            .filter(|vertex| points.contains(&vertex.point))
            .map(|vertex| vertex.id.as_str())
            .collect();
        Self {
            shapes,
            occurrences: crate::design::resolve::index_occurrences(occurrences),
            straight_edges,
            vertices,
        }
    }

    pub(super) fn is_straight_edge(&self, link: &(String, Vec<String>)) -> bool {
        self.element(link, "Edge")
            .is_some_and(|id| self.straight_edges.contains(id))
    }

    pub(super) fn is_vertex(&self, link: &(String, Vec<String>)) -> bool {
        self.element(link, "Vertex")
            .is_some_and(|id| self.vertices.contains(id))
    }

    fn element(&self, (object, subelements): &(String, Vec<String>), kind: &str) -> Option<&str> {
        let [subelement] = subelements.as_slice() else {
            return None;
        };
        let indexed = subelement.rsplit('.').next()?;
        let index = indexed.strip_prefix(kind)?.parse::<usize>().ok()?;
        let shape = self.shapes.get(object.as_str()).copied().flatten()?;
        self.occurrences
            .get(&(shape, kind, index))
            .copied()
            .flatten()
    }
}
