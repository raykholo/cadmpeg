// SPDX-License-Identifier: Apache-2.0

use cadmpeg_ir::geometry::pcurve::{
    LinePcurve, Pcurve, PcurveGeometry, PcurveMetadata, PcurveNurbs, PcurveNurbsPoles,
};
use cadmpeg_ir::geometry::procedural_curves::DirectedParameterRange;
use cadmpeg_ir::geometry::SolvedSurfaceGeometry;
use cadmpeg_ir::ids::PcurveId;
use cadmpeg_ir::math::{Point2, Point3, Vector3};
use cadmpeg_ir::topology::PcurveUse;
use cadmpeg_ir::CadIr;
pub(crate) fn attach_pcurve(ir: &mut CadIr, coedge_index: usize, reverse: bool, bow: f64) {
    let coedge = &ir.geometry.coedges[coedge_index];
    let edge = ir
        .geometry
        .edges
        .iter()
        .find(|edge| edge.id == coedge.edge)
        .unwrap();
    let at_vertex = |id: &cadmpeg_ir::ids::VertexId| {
        let vertex = ir
            .geometry
            .vertices
            .iter()
            .find(|vertex| &vertex.id == id)
            .unwrap();
        ir.geometry
            .points
            .iter()
            .find(|point| point.id == vertex.point)
            .unwrap()
            .position()
            .get()
    };
    let first = at_vertex(&edge.ends.as_ref().unwrap().start);
    let last = at_vertex(&edge.ends.as_ref().unwrap().end);
    let lp = ir
        .geometry
        .loops
        .iter()
        .find(|lp| lp.id == coedge.owner_loop)
        .unwrap();
    let face = ir
        .geometry
        .faces
        .iter()
        .find(|face| face.id == lp.face)
        .unwrap();
    let surface = ir
        .geometry
        .surfaces
        .iter()
        .find(|surface| surface.id == face.surface)
        .unwrap();
    let Some(SolvedSurfaceGeometry::Plane(plane)) = surface.geometry.solved() else {
        panic!("cube plane")
    };
    let origin = plane.origin().get();
    let u = *plane.frame().reference().as_raw();
    let v = plane.frame().axis().as_raw().cross(u);
    let uv = |point: Point3| {
        let d = Vector3::new(point.x - origin.x, point.y - origin.y, point.z - origin.z);
        Point2::new(d.dot(u), d.dot(v))
    };
    let (a, b) = if reverse {
        (uv(last), uv(first))
    } else {
        (uv(first), uv(last))
    };
    let geometry = if bow == 0.0 {
        PcurveGeometry::Line(LinePcurve::try_new(a, Point2::new(b.u - a.u, b.v - a.v)).unwrap())
    } else {
        PcurveGeometry::Nurbs {
            nurbs: PcurveNurbs::new(
                2,
                vec![0.0, 0.0, 0.0, 1.0, 1.0, 1.0],
                PcurveNurbsPoles::Polynomial {
                    points: vec![
                        a,
                        Point2::new(f64::midpoint(a.u, b.u), f64::midpoint(a.v, b.v) + bow),
                        b,
                    ],
                },
                false,
            )
            .unwrap(),
        }
    };
    let id = PcurveId::mint(format!("test:recovery:pcurve#{coedge_index}")).unwrap();
    ir.geometry.pcurves.push(Pcurve {
        id: id.clone(),
        geometry,
        metadata: PcurveMetadata::default(),
    });
    ir.geometry.coedges[coedge_index].pcurves.push(PcurveUse {
        pcurve: id,
        isoparametric: None,
        parameter_range: Some(DirectedParameterRange::new([0.0, 1.0]).unwrap()),
    });
}
