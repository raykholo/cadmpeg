// SPDX-License-Identifier: Apache-2.0
//! Attached contour flanges (`docs/formats/solidedge.md` §15.8): a
//! `JMContourFlangeFunction` feature sweeps an open profile along edges of an
//! existing sheet. It states the profile, the edges, the sheet thickness, the
//! inside bend radius and the bend relief.
//!
//! A feature whose profile or first edge does not read stays unresolved. A
//! slot that does not read adds `sheet-metal.contour-flange-unread` and leaves
//! its field unstated. Stored lengths are metres; the design states
//! millimetres.

use cadmpeg_core::text::NonBlankString;
use cadmpeg_ir::design::construction::FrameValue;
use cadmpeg_ir::design::dimension::Dimension;
use cadmpeg_ir::design::feature::FeatureOperation;
use cadmpeg_ir::design::ids::SketchId;
use cadmpeg_ir::design::ops::sheet_metal::{
    BendSpec, FlangeWidth, RadiusSide, Relief, ReliefShape, SheetMetal, SheetMetalKind,
};
use cadmpeg_ir::design::ops::sketch::{EntityDefinition, PlanarCurve};
use cadmpeg_ir::design::options::{NativeOption, NativeOptions, Thickness, WallSide};
use cadmpeg_ir::design::selection::{OrderedSelection, Picks};
use cadmpeg_ir::document::CadIr;
use cadmpeg_ir::math::Vector3;
use cadmpeg_ir::report::loss::LossNote;
use cadmpeg_ir::scalar::{FiniteReal, NonNegativeLength};
use cadmpeg_ir::topology::Unstated;

use super::{code_of, features_of, millimetres, option_key, positive};
use crate::extents::{
    double_slot, is, measure_slot, model_point, named, profile_selection, sketch_frame, slot,
};
use crate::features::{feature_id, Listed};
use crate::layout::attached_contour_slots as slots;
use crate::loss::SolidEdgeLossCode;
use crate::proxy::{edge_line, joined_sheet_edges, EdgeLine, UNREAD_EDGE_RECORD};
use crate::psm::{Cluster, Object, TypeTable};

/// The function of an attached contour flange.
const FUNCTION: &str = "JMContourFlangeFunction";
/// The class of an edge selection.
const PROXY_CLASS: &str = "CLSID_JMTopologyProxy";

/// The extent kind of a flange that runs to the end of each edge.
const KIND_TO_END: i64 = 14;
/// The side codes that put the sheet to the right of the profile (§15.8).
const THICKNESS_SIDE_RIGHT: i64 = 3;
const PROJECTION_SIDE_RIGHT: i64 = 2;
/// The relief types (§15.3).
const RELIEF_SQUARE: f64 = 51.0;
const RELIEF_ROUND: f64 = 52.0;
const RELIEF_NONE: f64 = 53.0;

/// Distance of a point from the profile plane or from the profile start at
/// which the point lies on it, in millimetres.
const EPS_ATTACHMENT: f64 = 1e-5;
/// Sine of the angle within which an edge is parallel to the profile normal.
const EPS_PARALLEL: f64 = 1e-6;

/// One feature and the losses of its slots.
struct Reader<'a, 'b> {
    cluster: &'a Cluster<'b>,
    types: &'a TypeTable,
    object: &'a Object<'b>,
    end: usize,
    entry: u32,
    unread: Vec<LossNote>,
}

impl<'a> Reader<'a, '_> {
    fn report(&mut self, reason: &str) {
        self.unread.push(
            SolidEdgeLossCode::SheetMetalContourFlangeUnread.note(format!(
                "the contour flange of feature object {:#x} does not state a field: {reason}",
                self.entry
            )),
        );
    }

    fn take<T>(&mut self, result: Result<T, String>) -> Option<T> {
        result.map_err(|reason| self.report(&reason)).ok()
    }

    fn double(&mut self, after: usize, what: &str) -> Option<f64> {
        let read = double_slot(self.cluster, self.types, self.object, self.end, after, what);
        self.take(read)
    }

    /// A whole-number code, kept as the native option `name`.
    fn code(
        &mut self,
        after: usize,
        name: &str,
        what: &str,
        options: &mut NativeOptions,
    ) -> Option<i64> {
        let value = self.double(after, what)?;
        let Some(code) = code_of(value) else {
            self.report(&format!("the {what} {value} is not a code"));
            return None;
        };
        if let Some(key) = option_key(name) {
            options.insert(key, NativeOption::Integer(Dimension::Literal(code)));
        }
        Some(code)
    }

    fn proxy(&self, after: usize, what: &str) -> Result<Object<'a>, String> {
        let id = slot(self.object, self.end, after)?;
        let (proxy, class) = named(self.cluster, self.types, id, what)?;
        if class == PROXY_CLASS {
            Ok(proxy)
        } else {
            Err(format!("the {what} object is of class {class}"))
        }
    }

    /// The edges of the flange, and the straight line of the first one.
    fn edges(&mut self) -> Result<(OrderedSelection, EdgeLine), String> {
        let first = self.proxy(slots::EDGE, "first edge")?;
        let line = edge_line(first.bytes)
            .ok_or_else(|| "the first edge object does not store a straight edge".to_owned())?;
        let mut proxies = vec![first];
        if slot(self.object, self.end, slots::MORE_EDGES) != Ok(0) {
            let more = self.proxy(slots::MORE_EDGES, "further edge");
            proxies.extend(self.take(more));
        }
        let (edges, complete) = joined_sheet_edges(&proxies)?;
        if !complete {
            self.report(UNREAD_EDGE_RECORD);
        }
        Ok((edges, line))
    }

    fn relief(&mut self) -> Option<Relief> {
        let code = self.double(slots::RELIEF_TYPE, "relief type")?;
        let shape = if is(code, RELIEF_NONE) {
            return None;
        } else if is(code, RELIEF_ROUND) {
            Some(ReliefShape::Obround)
        } else if is(code, RELIEF_SQUARE) {
            NonBlankString::new("square".to_owned()).map(ReliefShape::Native)
        } else {
            self.report(&format!("the relief type {code} is not 51, 52 or 53"));
            None
        };
        let mut length = |after, what: &str| {
            let metres = self.double(after, what)?;
            let length = positive(metres);
            if length.is_none() {
                self.report(&format!("the {what} {metres} is not positive"));
            }
            length
        };
        Some(Relief {
            shape,
            width: length(slots::RELIEF_WIDTH, "relief width"),
            width_ratio: None,
            depth: length(slots::RELIEF_LENGTH, "relief length"),
        })
    }
}

/// The start of the first written curve of a profile, in millimetres, where
/// that curve is a line.
fn profile_start(ir: &CadIr, sketch: &SketchId, frame: &FrameValue) -> Option<Vector3> {
    let first = ir
        .design
        .sketch_entities
        .iter()
        .find(|entity| &entity.sketch == sketch)?;
    let EntityDefinition::Free(PlanarCurve::Line { start, .. }) = &first.definition else {
        return None;
    };
    Some(model_point(frame, start.get().u, start.get().v))
}

/// The end of `edge` that lies on the profile plane, where the edge is normal
/// to that plane.
fn attachment(frame: &FrameValue, edge: &EdgeLine) -> Option<Vector3> {
    let normal = Vector3::from(frame.z_axis);
    if normal.cross(edge.direction).norm() > EPS_PARALLEL {
        return None;
    }
    let origin = frame.origin.get();
    let origin = Vector3::new(origin.x, origin.y, origin.z);
    [edge.start, edge.end()]
        .into_iter()
        .find(|end| (*end - origin).dot(normal).abs() <= EPS_ATTACHMENT)
}

/// Whether two of the straight edges of `edges` have an end in common.
fn edges_meet(edges: &OrderedSelection) -> bool {
    let Picks::Named(picks) = &edges.picks else {
        return false;
    };
    let ends: Vec<[Vector3; 2]> = picks
        .as_slice()
        .iter()
        .filter_map(|pick| pick.witness.as_ref()?.endpoints.as_ref())
        .map(|ends| {
            ends.each_ref().map(|end| {
                let end = end.get();
                Vector3::new(end.x, end.y, end.z)
            })
        })
        .collect();
    ends.iter().enumerate().any(|(index, edge)| {
        ends[index + 1..].iter().any(|other| {
            edge.iter()
                .any(|a| other.iter().any(|b| (*a - *b).norm() <= EPS_ATTACHMENT))
        })
    })
}

fn flange(reader: &mut Reader<'_, '_>, ir: &CadIr) -> Result<(SheetMetal, Vec<LossNote>), String> {
    let entry = reader.entry;
    let profile = slot(reader.object, reader.end, slots::PROFILE)?;
    let sketch = crate::sketches::stated_sketch(ir, &feature_id(entry), profile, "contour flange")?;
    let frame = sketch_frame(ir, &sketch).ok_or("the profile has no frame")?;
    let (edges, line) = reader.edges()?;
    let mut assumed = Vec::new();
    let mut assume = |what: &str| {
        assumed.push(
            SolidEdgeLossCode::SheetMetalContourFlangeAttachmentAssumed.note(format!(
                "the contour flange of feature object {entry:#x}: {what}"
            )),
        );
    };
    let mut native_options = NativeOptions::new();

    let attached = attachment(&frame, &line);
    let kind = reader.code(
        slots::KIND,
        "extent_kind",
        "extent kind",
        &mut native_options,
    );
    let to_end = kind == Some(KIND_TO_END);
    let width = if to_end && attached.is_some() {
        assume(
            "the extent kind 14 is read as the full length of each edge; the codes after the \
             relief length are not read",
        );
        if edges_meet(&edges) {
            assume(
                "two edges have an end in common; the walls are stated to that end, and the \
                 corner treatment that can end them before it is not read",
            );
        }
        Some(FlangeWidth::Full)
    } else {
        if to_end {
            reader.report("the first edge does not start on the profile plane along its normal, so the width is unstated");
        } else if let Some(kind) = kind {
            reader.report(&format!("the extent kind {kind} is not 14"));
            let distance = measure_slot(
                reader.cluster,
                reader.types,
                reader.object,
                reader.end,
                slots::DISTANCE,
                "extent",
            );
            if let (Some(key), Some(length)) = (
                option_key("extent_distance"),
                reader.take(distance).and_then(millimetres),
            ) {
                native_options.insert(key, NativeOption::Length(Dimension::Literal(length)));
            }
        }
        None
    };

    let codes = (
        reader.code(
            slots::THICKNESS_SIDE,
            "thickness_side",
            "thickness side",
            &mut native_options,
        ),
        reader.code(
            slots::PROJECTION_SIDE,
            "projection_side",
            "projection side",
            &mut native_options,
        ),
    );
    let thickness = reader
        .double(slots::THICKNESS, "thickness")
        .and_then(|metres| {
            let value = positive(metres);
            if value.is_none() {
                reader.report(&format!("the thickness {metres} is not positive"));
            }
            value
        });
    let from_edge = attached
        .zip(profile_start(ir, &sketch, &frame))
        .is_some_and(|(end, start)| (end - start).norm() <= EPS_ATTACHMENT);
    let side = if codes == (Some(THICKNESS_SIDE_RIGHT), Some(PROJECTION_SIDE_RIGHT)) && from_edge {
        // A side without a thickness is not stated, so it charges no assumption.
        if thickness.is_some() {
            assume("the side codes 3 and 2 are read as the sheet to the right of the profile");
        }
        Some(WallSide::Right)
    } else {
        reader.report("the side codes and the profile start do not give the side of the sheet");
        None
    };
    let thickness = thickness.map(|value| Thickness::OneSide {
        value: Some(value),
        side,
    });
    let radius = reader
        .double(slots::RADIUS, "bend radius")
        .and_then(|metres| {
            let radius = millimetres(metres)
                .filter(|_| metres > 0.0)
                .and_then(|radius| NonNegativeLength::new(radius.get()));
            if radius.is_none() {
                reader.report(&format!("the bend radius {metres} is not positive"));
            }
            radius
        })
        .map(Dimension::Literal);
    if let (Some(key), Some(factor)) = (
        option_key("neutral_factor"),
        reader
            .double(slots::NEUTRAL_FACTOR, "neutral factor")
            .and_then(FiniteReal::new),
    ) {
        native_options.insert(key, NativeOption::Real(Dimension::Literal(factor)));
    }
    let relief = reader.relief();
    if relief
        .as_ref()
        .is_some_and(|relief| relief.width.is_some() || relief.depth.is_some())
    {
        assume(
            "the slots at offsets 376 and 404 are read as the relief width and the relief length, \
             in this order",
        );
    }
    let operation = SheetMetal {
        kind: SheetMetalKind::ContourFlange {
            profile: profile_selection(&sketch)?,
            edges: Some(edges),
            width,
            extent: None,
            thickness,
            bend: BendSpec {
                radius,
                radius_side: Some(RadiusSide::Inside),
                relief,
            },
            vertex_bends: Vec::new(),
            rule: ir
                .design
                .sheet_metal_rules
                .first()
                .map(|rule| rule.id.clone()),
        },
        native_options,
        source_settings: NativeOptions::new(),
    };
    Ok((operation, assumed))
}

/// State each attached contour flange. A feature with a slot that does not
/// read is marked as incomplete.
pub(crate) fn project(
    cluster: &Cluster<'_>,
    types: &TypeTable,
    listed: &[Listed],
    ir: &mut CadIr,
    losses: &mut Vec<LossNote>,
) {
    for (entry, object, end) in features_of(cluster, types, listed, FUNCTION) {
        let mut reader = Reader {
            cluster,
            types,
            object: &object,
            end,
            entry,
            unread: Vec::new(),
        };
        let read = flange(&mut reader, ir);
        let incomplete = !reader.unread.is_empty();
        losses.append(&mut reader.unread);
        match read {
            Ok((operation, mut assumed)) => {
                losses.append(&mut assumed);
                let id = feature_id(entry);
                if let Some(feature) = ir.design.features.iter_mut().find(|row| row.id == id) {
                    feature.definition.operation =
                        FeatureOperation::SheetMetal(Box::new(operation));
                    if incomplete {
                        feature.unstated = Some(Unstated::Members);
                    }
                }
            }
            Err(reason) => losses.push(SolidEdgeLossCode::SheetMetalContourFlangeUnread.note(
                format!(
                    "the contour flange of feature object {entry:#x} does not read: {reason}; \
                     the feature stays unresolved"
                ),
            )),
        }
    }
}

#[cfg(test)]
mod tests;
