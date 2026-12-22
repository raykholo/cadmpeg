// SPDX-License-Identifier: Apache-2.0
//! A neutral solid region whose shells are axis-aligned boxes.

use std::collections::BTreeSet;

use cadmpeg_ir::examples::unit_cube;
use cadmpeg_ir::geometry::analytic::{LineCurve, PlaneSurface};
use cadmpeg_ir::geometry::SurfaceGeometry;
use cadmpeg_ir::geometry::{CurveGeometry, SolvedCurveGeometry, SolvedSurfaceGeometry};
use cadmpeg_ir::math::Point3;
use cadmpeg_ir::topology::{LoopBoundary, LoopRing, ParameterInterval, Sense};
use cadmpeg_ir::units::FinitePoint3;
use cadmpeg_ir::CadIr;

/// Edge length of the cube that each box is built from.
const CUBE: f64 = 10.0;

/// One box shell of [`box_shells`].
#[derive(Debug, Clone, Copy)]
pub struct BoxShell {
    /// The corner with the least coordinates, in millimeters.
    pub min: [f64; 3],
    /// The corner with the greatest coordinates, in millimeters.
    pub max: [f64; 3],
    /// Whether the faces turn into the box, as the faces of a void do.
    pub void: bool,
}

/// One solid body with one region that lists the box `shells` in the given
/// order. The first box keeps the identities of [`unit_cube`].
#[must_use]
pub fn box_shells(shells: &[BoxShell]) -> CadIr {
    let (first, rest) = shells.split_first().expect("at least one shell");
    let mut ir = box_document(*first, 0);
    let region = ir.geometry.regions[0].id.clone();
    for (ordinal, shell) in rest.iter().enumerate() {
        let mut part = box_document(*shell, ordinal + 1);
        part.geometry.shells[0].region = region.clone();
        let id = part.geometry.shells[0].id.clone();
        ir.geometry.regions[0].push_shell(id);
        ir.geometry.shells.append(&mut part.geometry.shells);
        ir.geometry.faces.append(&mut part.geometry.faces);
        ir.geometry.loops.append(&mut part.geometry.loops);
        ir.geometry.coedges.append(&mut part.geometry.coedges);
        ir.geometry.edges.append(&mut part.geometry.edges);
        ir.geometry.vertices.append(&mut part.geometry.vertices);
        ir.geometry.points.append(&mut part.geometry.points);
        ir.geometry.surfaces.append(&mut part.geometry.surfaces);
        ir.geometry.curves.append(&mut part.geometry.curves);
    }
    ir.finalize();
    assert_distinct_identities(&ir);
    ir
}

/// The reorder of shells means nothing where two boxes share a record.
fn assert_distinct_identities(ir: &CadIr) {
    let geometry = &ir.geometry;
    let ids = std::iter::empty()
        .chain(geometry.shells.iter().map(|row| row.id.as_str()))
        .chain(geometry.faces.iter().map(|row| row.id.as_str()))
        .chain(geometry.loops.iter().map(|row| row.id.as_str()))
        .chain(geometry.coedges.iter().map(|row| row.id.as_str()))
        .chain(geometry.edges.iter().map(|row| row.id.as_str()))
        .chain(geometry.vertices.iter().map(|row| row.id.as_str()))
        .chain(geometry.points.iter().map(|row| row.id.as_str()))
        .chain(geometry.surfaces.iter().map(|row| row.id.as_str()))
        .chain(geometry.curves.iter().map(|row| row.id.as_str()));
    let mut seen = BTreeSet::new();
    for id in ids {
        assert!(seen.insert(id), "two records of the boxes share {id}");
    }
}

/// The unit cube moved onto `shell`, under identities of its own.
fn box_document(shell: BoxShell, ordinal: usize) -> CadIr {
    let mut ir = unit_cube().expect("unit cube fixture is admitted");
    if ordinal != 0 {
        let renamed = ir
            .to_canonical_json()
            .expect("canonical unit cube")
            .replace("synthetic:cube:", &format!("synthetic:box{ordinal}:"));
        ir = CadIr::from_json(&renamed).expect("renamed unit cube");
    }
    let size: [f64; 3] = std::array::from_fn(|axis| shell.max[axis] - shell.min[axis]);
    let moved = |p: Point3| {
        Point3::new(
            shell.min[0] + p.x / CUBE * size[0],
            shell.min[1] + p.y / CUBE * size[1],
            shell.min[2] + p.z / CUBE * size[2],
        )
    };
    for point in &mut ir.geometry.points {
        let position = FinitePoint3::new(moved(point.position().get())).expect("finite corner");
        point.set_position(position);
    }
    let mut lengths = Vec::new();
    for curve in &mut ir.geometry.curves {
        let CurveGeometry::Solved(SolvedCurveGeometry::Line(line)) = &curve.geometry else {
            panic!("a cube edge is a line");
        };
        let direction = *line.direction().as_raw();
        let length =
            direction.x.abs() * size[0] + direction.y.abs() * size[1] + direction.z.abs() * size[2];
        let line = LineCurve::try_new(moved(line.origin().get()), direction).expect("box edge");
        curve.geometry = CurveGeometry::Solved(SolvedCurveGeometry::Line(line));
        lengths.push((curve.id.clone(), length));
    }
    for edge in &mut ir.geometry.edges {
        let (_, length) = lengths
            .iter()
            .find(|(curve, _)| Some(curve) == edge.curve())
            .expect("every cube edge has a curve");
        let interval = ParameterInterval::new([0.0, *length]).expect("box edge interval");
        edge.set_param_range(Some(interval));
    }
    for surface in &mut ir.geometry.surfaces {
        let SurfaceGeometry::Solved(SolvedSurfaceGeometry::Plane(plane)) = &surface.geometry else {
            panic!("a cube face is a plane");
        };
        let plane = PlaneSurface::try_new(
            moved(plane.origin().get()),
            *plane.frame().axis().as_raw(),
            *plane.frame().reference().as_raw(),
        )
        .expect("box face");
        surface.geometry = SurfaceGeometry::Solved(SolvedSurfaceGeometry::Plane(plane));
    }
    if shell.void {
        for face in &mut ir.geometry.faces {
            face.sense = Sense::Reversed;
        }
        for loop_ in &mut ir.geometry.loops {
            let coedges = loop_.coedges().iter().rev().cloned().collect();
            loop_.boundary =
                LoopBoundary::Ring(LoopRing::new(coedges, Vec::new()).expect("reversed ring"));
        }
        for coedge in &mut ir.geometry.coedges {
            coedge.sense = match coedge.sense {
                Sense::Forward => Sense::Reversed,
                Sense::Reversed => Sense::Forward,
            };
        }
    }
    ir
}
