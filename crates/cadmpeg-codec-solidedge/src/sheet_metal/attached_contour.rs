// SPDX-License-Identifier: Apache-2.0
//! Attached contour flanges (`docs/formats/solidedge.md` §15.8): a
//! `JMContourFlangeFunction` feature sweeps an open profile along edges of an
//! existing sheet, or from the profile plane by a distance. It states the
//! profile, the edges or the extent, the sheet thickness, the inside bend
//! radius, the bend method and the bend relief. `CadIr` has no miter or corner
//! treatment for this operation, so both stay native options and mark the
//! feature incomplete.
//! The corner relief kind is a native option too. It changes no shape where the
//! flange meets no other flange.
//!
//! A feature whose profile, first edge or distance does not read stays
//! unresolved. A
//! slot that does not read adds `sheet-metal.contour-flange-unread` and leaves
//! its field unstated. Stored lengths are metres; the design states
//! millimetres.

use std::collections::BTreeSet;

use cadmpeg_core::text::NonBlankString;
use cadmpeg_ir::design::construction::FrameValue;
use cadmpeg_ir::design::dimension::Dimension;
use cadmpeg_ir::design::feature::FeatureOperation;
use cadmpeg_ir::design::ids::SketchId;
use cadmpeg_ir::design::ops::shared::{Limit, Span};
use cadmpeg_ir::design::ops::sheet_metal::{
    BendSpec, FlangeWidth, RadiusSide, Relief, ReliefShape, SheetMetal, SheetMetalKind,
};
use cadmpeg_ir::design::ops::sketch::{EntityDefinition, PlanarCurve};
use cadmpeg_ir::design::options::{
    NativeOption, NativeOptions, SymmetricMeasure, Thickness, WallSide,
};
use cadmpeg_ir::design::selection::{OrderedSelection, Picks};
use cadmpeg_ir::document::CadIr;
use cadmpeg_ir::math::Vector3;
use cadmpeg_ir::report::loss::LossNote;
use cadmpeg_ir::scalar::{Angle, Length, NonNegativeLength, PositiveLength};
use cadmpeg_ir::topology::Unstated;

use super::bend_method::{self, bound_objects, relations, Governing, MethodSlots, Slots};
use super::{code_of, features_of, millimetres, option_key, positive, ReliefVariables};
use crate::extents::{
    double_slot, is, measure_slot, model_point, named, profile_selection, sketch_frame, slot,
};
use crate::features::{feature_id, Listed};
use crate::layout::attached_contour_slots as slots;
use crate::loss::SolidEdgeLossCode;
use crate::patterns::PLANE_CLASS;
use crate::proxy::{edge_line, edge_lines, joined_sheet_edges, EdgeLine, UNREAD_EDGE_RECORD};
use crate::psm::{Cluster, Object, TypeTable};

/// The function of an attached contour flange.
const FUNCTION: &str = "JMContourFlangeFunction";
/// The class of an edge selection.
const PROXY_CLASS: &str = "CLSID_JMTopologyProxy";
/// The functions of the features that can meet the flange at a corner.
const BENT_FUNCTIONS: [&str; 4] = [
    FUNCTION,
    super::flange::FUNCTION,
    super::contour::FUNCTION,
    super::hem::FUNCTION,
];

/// The extent kind of a flange that runs a distance from the profile plane.
const KIND_FINITE: i64 = 13;
/// The extent kind of a flange that runs to the end of each edge.
const KIND_TO_END: i64 = 14;
/// The side codes that state the side of the sheet (§15.8).
const THICKNESS_SIDE: i64 = 3;
const PROJECTION_SIDE: i64 = 2;
/// The projection sides of a finite extent (§6.2).
const AGAINST_NORMAL: i64 = 1;
const ALONG_NORMAL: i64 = 2;
const BOTH_SIDES: i64 = 3;
/// The relief types (§15.3).
const RELIEF_SQUARE: f64 = 51.0;
const RELIEF_ROUND: f64 = 52.0;
const RELIEF_NONE: f64 = 53.0;
/// The corner relief kinds (§15.3).
const CORNER_RELIEF_BEND_ONLY: i64 = 54;
const CORNER_RELIEF_BEND_AND_FACE: i64 = 55;
const CORNER_RELIEF_NONE: i64 = 56;
const CORNER_RELIEF_CHAINED: i64 = 142;
/// The miter position of a flange without a miter (§15.8).
const MITER_NONE: i64 = 44;
/// The corner treatments (§15.8).
const CORNER_NONE: i64 = 175;
const CORNER_OPEN: i64 = 176;
const CORNER_CLOSED: i64 = 177;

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
    /// The own object and the variable object of each relation.
    relations: &'a BTreeSet<(u32, u32)>,
    /// The own objects that a relation binds to a document variable.
    bound: &'a BTreeSet<u32>,
    /// The losses of fields that the feature does not hold.
    unread: Vec<LossNote>,
    /// The losses of fields that the feature holds only as native options.
    native: Vec<LossNote>,
}

impl<'a> Reader<'a, '_> {
    fn note(&self, reason: &str) -> LossNote {
        SolidEdgeLossCode::SheetMetalContourFlangeUnread.note(format!(
            "the contour flange of feature object {:#x} does not state a field: {reason}",
            self.entry
        ))
    }

    fn report(&mut self, reason: &str) {
        let note = self.note(reason);
        self.unread.push(note);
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

    /// Whether the slot of the first edge names a reference plane.
    fn on_plane(&self) -> bool {
        slot(self.object, self.end, slots::EDGE)
            .and_then(|id| named(self.cluster, self.types, id, "first edge"))
            .is_ok_and(|(_, class)| class == PLANE_CLASS)
    }

    /// The edges of the flange and the straight line of one of them that
    /// starts at `start`, or the first line where no line does. `None` where
    /// the flange is on a reference plane and stores no edge.
    fn edges(
        &mut self,
        frame: &FrameValue,
        start: Option<Vector3>,
    ) -> Result<Option<(OrderedSelection, EdgeLine)>, String> {
        let (proxies, line) = if self.on_plane() {
            if slot(self.object, self.end, slots::MORE_EDGES)? == 0 {
                return Ok(None);
            }
            let chain = self.proxy(slots::MORE_EDGES, "edge chain")?;
            let line = edge_lines(chain.bytes)
                .find(|line| {
                    attachment(frame, line)
                        .zip(start)
                        .is_some_and(|(end, start)| (end - start).norm() <= EPS_ATTACHMENT)
                })
                .or_else(|| edge_line(chain.bytes))
                .ok_or("the edge chain object does not store a straight edge")?;
            (vec![chain], line)
        } else {
            let first = self.proxy(slots::EDGE, "first edge")?;
            let line = edge_line(first.bytes)
                .ok_or("the first edge object does not store a straight edge")?;
            let mut proxies = vec![first];
            if slot(self.object, self.end, slots::MORE_EDGES) != Ok(0) {
                let more = self.proxy(slots::MORE_EDGES, "further edge");
                proxies.extend(self.take(more));
            }
            (proxies, line)
        };
        let (edges, complete) = joined_sheet_edges(&proxies)?;
        if !complete {
            self.report(UNREAD_EDGE_RECORD);
        }
        Ok(Some((edges, line)))
    }

    /// The span of a flange without an edge, from the profile plane, and the
    /// projection side.
    fn extent(&mut self, options: &mut NativeOptions) -> Result<(Span<Length>, i64), String> {
        let kind = self.code(slots::KIND, "extent_kind", "extent kind", options);
        if kind != Some(KIND_FINITE) {
            return Err("the flange stores no edge and its extent kind is not 13".to_owned());
        }
        let metres = measure_slot(
            self.cluster,
            self.types,
            self.object,
            self.end,
            slots::DISTANCE,
            "extent",
        )?;
        let amount = positive(metres)
            .and(millimetres(metres))
            .ok_or_else(|| format!("the extent {metres} is not positive"))?;
        if let Some(key) = option_key("extent_distance") {
            options.insert(key, NativeOption::Length(Dimension::Literal(amount)));
        }
        let amount = Dimension::Literal(amount);
        let side = double_slot(
            self.cluster,
            self.types,
            self.object,
            self.end,
            slots::PROJECTION_SIDE,
            "projection side",
        )?;
        let origin = || Box::new(Limit::AtOrigin);
        let code = code_of(side);
        let (span, code) = match code {
            Some(code @ ALONG_NORMAL) => (
                Span::Between {
                    start: origin(),
                    end: Box::new(Limit::Amount(amount)),
                },
                code,
            ),
            Some(code @ AGAINST_NORMAL) => (
                Span::Between {
                    start: Box::new(Limit::Amount(amount)),
                    end: origin(),
                },
                code,
            ),
            Some(code @ BOTH_SIDES) => (
                Span::Symmetric {
                    amount: Some(amount),
                    measure: Some(SymmetricMeasure::Total),
                    limit: None,
                },
                code,
            ),
            _ => return Err(format!("the projection side {side} is not 1, 2 or 3")),
        };
        Ok((span, code))
    }

    /// The bend method and its value, as native options where the flange does
    /// not follow the rule.
    fn bend_method(&mut self, ir: &CadIr, options: &mut NativeOptions) {
        let mut method = bend_method::read(
            &Slots {
                cluster: self.cluster,
                types: self.types,
                object: self.object,
                end: self.end,
            },
            &MethodSlots {
                method: slots::BEND_METHOD,
                neutral_factor: slots::NEUTRAL_FACTOR,
                bend_deduction: slots::BEND_DEDUCTION,
                bend_allowance: slots::BEND_ALLOWANCE,
                optional: true,
            },
            self.entry,
            self.bound,
            Governing {
                rule: ir.design.sheet_metal_rules.first(),
                named: true,
            },
        );
        options.append(&mut method.options);
        for reason in &method.unread {
            self.report(reason);
        }
        self.native.extend(method.native);
    }

    /// The miter codes and angles, as native options.
    fn miter(&mut self, options: &mut NativeOptions) {
        let position = self.code(
            slots::MITER_POSITION,
            "miter_position",
            "miter position",
            options,
        );
        if matches!(position, None | Some(MITER_NONE)) {
            return;
        }
        for (after, name, what) in [
            (slots::MITER_TYPE_1, "miter_type_1", "first miter type"),
            (slots::MITER_TYPE_2, "miter_type_2", "second miter type"),
            (slots::MITER_SIDE_1, "miter_side_1", "first miter side"),
            (slots::MITER_SIDE_2, "miter_side_2", "second miter side"),
        ] {
            self.code(after, name, what, options);
        }
        for (after, name, what) in [
            (slots::MITER_ANGLE_1, "miter_angle_1", "first miter angle"),
            (slots::MITER_ANGLE_2, "miter_angle_2", "second miter angle"),
        ] {
            let angle = self.double(after, what).and_then(Angle::new);
            if let (Some(key), Some(angle)) = (option_key(name), angle) {
                options.insert(key, NativeOption::Angle(Dimension::Literal(angle)));
            }
        }
        self.report("CadIr has no miter for a contour flange; it stays native options");
    }

    /// The corner treatment and its gap, as native options. `false` where the
    /// slot of the treatment names no object.
    fn corner(&mut self, options: &mut NativeOptions) -> bool {
        let stored = slot(self.object, self.end, slots::CORNER_TREATMENT)
            .and_then(|id| named(self.cluster, self.types, id, "corner treatment"))
            .is_ok();
        if !stored {
            return false;
        }
        let treatment = self.code(
            slots::CORNER_TREATMENT,
            "corner_treatment",
            "corner treatment",
            options,
        );
        match treatment {
            None | Some(CORNER_NONE) => {}
            Some(CORNER_OPEN | CORNER_CLOSED) => {
                let gap = self.double(slots::CORNER_GAP, "corner gap");
                if let (Some(key), Some(gap)) =
                    (option_key("corner_gap"), gap.and_then(millimetres))
                {
                    options.insert(key, NativeOption::Length(Dimension::Literal(gap)));
                }
                self.report(
                    "CadIr has no corner treatment for a contour flange; it stays native options",
                );
            }
            Some(code) => self.report(&format!(
                "the corner treatment {code} is not 175, 176 or 177"
            )),
        }
        true
    }

    /// The corner relief kind, as a native option. `true` where the kind cuts
    /// a corner between two flanges.
    fn corner_relief(&mut self, options: &mut NativeOptions) -> bool {
        match self.code(
            slots::CORNER_RELIEF,
            "corner_relief",
            "corner relief kind",
            options,
        ) {
            None | Some(CORNER_RELIEF_NONE) => false,
            Some(CORNER_RELIEF_BEND_ONLY | CORNER_RELIEF_BEND_AND_FACE | CORNER_RELIEF_CHAINED) => {
                true
            }
            Some(code) => {
                self.report(&format!(
                    "the corner relief kind {code} is not 54, 55, 56 or 142"
                ));
                false
            }
        }
    }

    /// One dimension of the relief. `None` without a loss where a relation
    /// binds it to `variable`, the document variable of the rule: it follows
    /// the rule. A zero stays the native option `name`.
    fn relief_length(
        &mut self,
        after: usize,
        what: &str,
        name: &str,
        variable: Option<u32>,
        options: &mut NativeOptions,
    ) -> Option<Dimension<PositiveLength>> {
        if let Some(variable) = variable {
            let own = slot(self.object, self.end, after);
            if own.is_ok_and(|own| self.relations.contains(&(own, variable))) {
                return None;
            }
        }
        let metres = self.double(after, what)?;
        if variable.is_some() {
            if let Some(key) = option_key(&format!("{name}_overrides_rule")) {
                options.insert(key, NativeOption::Bool(Dimension::Literal(true)));
            }
        }
        if metres == 0.0 {
            if let (Some(key), Some(zero)) = (option_key(name), millimetres(0.0)) {
                options.insert(key, NativeOption::Length(Dimension::Literal(zero)));
            }
            let note = self.note(&format!(
                "the {what} is zero, which the relief cannot hold; it stays a native option"
            ));
            self.native.push(note);
            return None;
        }
        let length = positive(metres);
        if length.is_none() {
            self.report(&format!("the {what} {metres} is not positive"));
        }
        length
    }

    /// The bend relief. `rule` names the document variables of the stated rule.
    fn relief(&mut self, rule: ReliefVariables, options: &mut NativeOptions) -> Option<Relief> {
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
        Some(Relief {
            shape,
            width: self.relief_length(
                slots::RELIEF_WIDTH,
                "relief width",
                "relief_width",
                rule.width,
                options,
            ),
            width_ratio: None,
            depth: self.relief_length(
                slots::RELIEF_LENGTH,
                "relief length",
                "relief_length",
                rule.length,
                options,
            ),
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

/// The operation and its assumptions. `variables` names the relief variables of
/// the document, and `alone` is whether no other feature of the part bends the
/// sheet.
fn flange(
    reader: &mut Reader<'_, '_>,
    variables: ReliefVariables,
    alone: bool,
    ir: &CadIr,
) -> Result<(SheetMetal, Vec<LossNote>), String> {
    let entry = reader.entry;
    let profile = slot(reader.object, reader.end, slots::PROFILE)?;
    let sketch = crate::sketches::stated_sketch(ir, &feature_id(entry), profile, "contour flange")?;
    let frame = sketch_frame(ir, &sketch).ok_or("the profile has no frame")?;
    let start = profile_start(ir, &sketch, &frame);
    let attached_edges = reader.edges(&frame, start)?;
    let mut assumed = Vec::new();
    let mut assume = |what: &str| {
        assumed.push(
            SolidEdgeLossCode::SheetMetalContourFlangeAttachmentAssumed.note(format!(
                "the contour flange of feature object {entry:#x}: {what}"
            )),
        );
    };
    let mut native_options = NativeOptions::new();

    // The end of the edge on the profile, and the edge direction from there.
    let mut run = None;
    let mut extent = None;
    let mut width = None;
    let mut edges = None;
    if let Some((selection, line)) = attached_edges {
        edges = Some(selection);
        run = attachment(&frame, &line).map(|end| {
            let along = if (end - line.start).norm() <= EPS_ATTACHMENT {
                1.0
            } else {
                -1.0
            };
            let normal = Vector3::from(frame.z_axis);
            (end, along * line.direction.dot(normal) > 0.0)
        });
        let kind = reader.code(
            slots::KIND,
            "extent_kind",
            "extent kind",
            &mut native_options,
        );
        let to_end = kind == Some(KIND_TO_END);
        if to_end && run.is_some() {
            assume(
                "the extent kind 14 is read as the full length of each edge; the codes at \
                 offsets 320, 600, 628, 712 and 772 are not read",
            );
            width = Some(FlangeWidth::Full);
        } else if to_end {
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
    } else {
        let (span, projection) = reader.extent(&mut native_options)?;
        extent = Some(span);
        if projection == ALONG_NORMAL {
            run = start.map(|start| (start, true));
        } else {
            assume("the projection side 1 or 3 is read as for a base contour flange");
        }
    }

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
    // The sheet side and the loss are those of a profile that starts on the
    // edge, or on the sheet where the flange stores no edge.
    let run =
        run.filter(|(end, _)| start.is_some_and(|start| (*end - start).norm() <= EPS_ATTACHMENT));
    let side = match run {
        Some((_, along_normal)) if codes == (Some(THICKNESS_SIDE), Some(PROJECTION_SIDE)) => {
            // A side without a thickness is not stated, so it charges no assumption.
            if thickness.is_some() {
                assume(if edges.is_some() {
                    "the side codes 3 and 2 are read as the sheet to the left of the profile, \
                     walked from the edge and seen from the side that the edge runs to"
                } else {
                    "the side codes 3 and 2 are read as the sheet to the left of the profile, \
                     walked from the start of its first curve and seen from the side that the \
                     flange runs to"
                });
            }
            // The IR names the side as seen from the side of the profile normal.
            Some(if along_normal {
                WallSide::Left
            } else {
                WallSide::Right
            })
        }
        _ => {
            reader.report("the side codes and the profile start do not give the side of the sheet");
            None
        }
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
    reader.bend_method(ir, &mut native_options);
    let rule = if ir.design.sheet_metal_rules.is_empty() {
        ReliefVariables::default()
    } else {
        variables
    };
    let relief = reader.relief(rule, &mut native_options);
    let one_edge = match &edges {
        None => true,
        Some(edges) => matches!(&edges.picks, Picks::Named(picks) if picks.as_slice().len() == 1),
    };
    if reader.corner_relief(&mut native_options) && !(alone && one_edge) {
        assume(
            "the corner relief kind is a native option; whether the flange meets another flange \
             at a corner that it cuts is not established",
        );
    }
    reader.miter(&mut native_options);
    if !reader.corner(&mut native_options) {
        assume("the feature stores no corner treatment and none is assumed");
    }
    let operation = SheetMetal {
        kind: SheetMetalKind::ContourFlange {
            profile: profile_selection(&sketch)?,
            edges,
            width,
            extent,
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
    variables: ReliefVariables,
    ir: &mut CadIr,
    losses: &mut Vec<LossNote>,
) {
    let relations = relations(cluster, types);
    let bound = bound_objects(&relations);
    let bent: usize = BENT_FUNCTIONS
        .iter()
        .map(|function| features_of(cluster, types, listed, function).len())
        .sum();
    for (entry, object, end) in features_of(cluster, types, listed, FUNCTION) {
        let mut reader = Reader {
            cluster,
            types,
            object: &object,
            end,
            entry,
            relations: &relations,
            bound: &bound,
            unread: Vec::new(),
            native: Vec::new(),
        };
        let read = flange(&mut reader, variables, bent == 1, ir);
        let incomplete = !reader.unread.is_empty();
        losses.append(&mut reader.unread);
        losses.append(&mut reader.native);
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
