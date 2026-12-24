// SPDX-License-Identifier: Apache-2.0
//! The outlines of the sketch texts that an Extrude takes as its profile
//! (§6.1).
//!
//! The sketch stores the text and its font name, not its curves. The state
//! after the Extrude holds the outline as edges in the sketch plane, and a
//! sketch link on each of these edges names the text by its record index and
//! the curve by its number in the outline. The font is not read.

use std::collections::btree_map::Entry;
use std::collections::{BTreeMap, BTreeSet};

use cadmpeg_core::decode::{u64_from_index, DecodeContext, ResourceLimit};
use cadmpeg_core::serde_erase::json::to_value;
use cadmpeg_core::CodecError;
use cadmpeg_ir::attributes::AttributeTarget;
use cadmpeg_ir::design::construction::FrameValue;
use cadmpeg_ir::design::edit::state_view::{EvaluationResolver, ResolvedState};
use cadmpeg_ir::design::feature::{Feature, FeatureOperation};
use cadmpeg_ir::design::ids::{FeatureId, SketchEntityId, SketchId};
use cadmpeg_ir::design::ops::sketch::{
    EntityDefinition, EntityForm, Planar, PlanarCurve, Sketch, SketchEntity, SketchPlane,
};
use cadmpeg_ir::design::ops::swept::Extrude;
use cadmpeg_ir::design::options::NativeOptions;
use cadmpeg_ir::design::refs::{Evaluated, Member, Position};
use cadmpeg_ir::design::selection::{
    BoundaryUse, Members, PickTarget, Picked, Picks, SketchRegion,
};
use cadmpeg_ir::document::Topology;
use cadmpeg_ir::eval::{finite_or_refusal, nurbs_pcurve_uv};
use cadmpeg_ir::geometry::nurbs::{NurbsCurve, NurbsPoles3};
use cadmpeg_ir::geometry::pcurve::evaluator::PcurveEvaluatorLanes;
use cadmpeg_ir::geometry::pcurve::{PcurveNurbs, PcurveNurbsPoles, WeightedPole2};
use cadmpeg_ir::geometry::{Curve, SolvedCurveGeometry};
use cadmpeg_ir::ids::{CurveId, ProductDefinitionId, VertexId};
use cadmpeg_ir::math::{Point2, Point3, Vector3};
use cadmpeg_ir::report::loss::LossNote;
use cadmpeg_ir::scalar::PositiveLength;
use cadmpeg_ir::topology::{Body, Coedge, Edge, Point, Vertex};
use cadmpeg_ir::transform::Transform;
use cadmpeg_ir::units::{FinitePoint2, FinitePoint3};
use cadmpeg_ir::{CadIr, Exactness};
use serde_json::Value;

use super::exactness::Mark;
use super::records::Records;
use super::states::Scope;
use crate::design::geometry::point_in_polygon;
use crate::history_records::fast_map::{FastMap, FastSet};
use crate::ids::document_prefix;
use crate::loss::F3dLossCode;

/// The curves of one text that a sketch states.
// resource-cap: MAX_TEXT_CURVES = 4
const MAX_TEXT_CURVES: usize = 65_536;
/// The difference between the numbers of two successive curves of an outline.
const CURVE_NUMBER_STEP: i64 = 3;
/// The points on each knot span of a spline that stand for it where one ring
/// is compared with another.
const SPAN_POINTS: u32 = 8;

/// Why the outline of a text is not stated.
type Reason = &'static str;

const MISSING: Reason = "the state after the Extrude lacks a record of the outline";
const OPEN: Reason = "the edges of the outline do not make separate closed rings";
const APART: Reason = "a curve of the outline does not end on its vertices";
const SPLINE: Reason = "a spline of the outline has no planar form";

/// A text without an outline, or a refusal that ends the decode.
#[derive(Debug)]
enum Stop {
    Unstated(Reason),
    Refused(CodecError),
}

impl From<Reason> for Stop {
    fn from(reason: Reason) -> Self {
        Self::Unstated(reason)
    }
}

impl From<ResourceLimit> for Stop {
    fn from(limit: ResourceLimit) -> Self {
        Self::Refused(limit.into())
    }
}

impl From<CodecError> for Stop {
    fn from(error: CodecError) -> Self {
        Self::Refused(error)
    }
}

/// The texts that the Extrudes of one scope take, by native record.
#[derive(Debug, Default)]
pub(super) struct Texts(BTreeMap<String, Text>);

#[derive(Debug)]
struct Text {
    /// The number before the first number of the outline.
    base: Option<u64>,
    /// The characters that are not white space.
    letters: usize,
    /// The sketch links that name the text, or why they name no one text.
    links: Result<Vec<Link>, Reason>,
}

/// A sketch link of an outline curve.
#[derive(Debug)]
struct Link {
    number: i64,
    target: AttributeTarget,
}

/// A text that the profile of an Extrude names.
#[derive(Clone, Copy)]
struct Taken<'a> {
    entity: &'a SketchEntity<Planar>,
    /// The native record of the text.
    record: &'a str,
}

/// An Extrude of a scope that takes a text.
struct Use<'a> {
    /// The position of the Extrude in the members of the scope.
    at: usize,
    /// The position of the Extrude in the design.
    index: usize,
    feature: &'a Feature,
    texts: Vec<Taken<'a>>,
}

/// The outline of one text, as the curves of its sketch and the regions that
/// they bound.
struct Outline {
    entities: Vec<SketchEntity<Planar>>,
    regions: Vec<PickTarget>,
}

fn named(extrude: &Extrude) -> &[Picked] {
    match &extrude.profile.picks {
        Picks::Named(picks) => picks.as_slice(),
        Picks::Unread | Picks::Rule { .. } => &[],
    }
}

/// The Extrudes of `scope` that take a text, in timeline order.
fn uses<'a>(ir: &'a CadIr, scope: &Scope) -> Vec<Use<'a>> {
    let texts = ir
        .design
        .sketch_entities
        .iter()
        .filter(|entity| {
            matches!(&entity.definition, EntityDefinition::Defined { form, .. }
            if match &**form {
                EntityForm::Text(_) => true,
                EntityForm::Native(kind) => kind.as_str() == "f3d:text",
                _ => false,
            })
        })
        .filter_map(|entity| {
            let record = entity.native_ref.as_ref()?.as_str();
            Some((&entity.id, Taken { entity, record }))
        })
        .collect::<BTreeMap<_, _>>();
    if texts.is_empty() {
        return Vec::new();
    }
    let members = scope
        .members
        .iter()
        .enumerate()
        .filter_map(|(at, member)| match member {
            Member::Feature(id) => Some((id, at)),
            Member::Container(_) => None,
        })
        .collect::<BTreeMap<_, _>>();
    let mut uses = ir
        .design
        .features
        .iter()
        .enumerate()
        .filter_map(|(index, feature)| {
            let FeatureOperation::Extrude(extrude) = &feature.definition.operation else {
                return None;
            };
            let at = *members.get(&feature.id)?;
            let texts = named(extrude)
                .iter()
                .filter_map(|pick| match &pick.target {
                    PickTarget::SketchEntity(id) => texts.get(id),
                    _ => None,
                })
                .copied()
                .collect::<Vec<_>>();
            (!texts.is_empty()).then_some(Use {
                at,
                index,
                feature,
                texts,
            })
        })
        .collect::<Vec<_>>();
    uses.sort_by_key(|taking| taking.at);
    uses
}

/// The texts that the Extrudes of `scope` take, with the sketch links that
/// name each of them.
pub(super) fn gather(ir: &CadIr, records: &Records, scope: &Scope) -> Texts {
    let taken = uses(ir, scope)
        .iter()
        .flat_map(|taking| &taking.texts)
        .map(|taken| taken.record)
        .collect::<BTreeSet<_>>();
    if taken.is_empty() {
        return Texts::default();
    }
    // The texts of each document and record index.
    let mut indexed = BTreeMap::<(&str, u64), Vec<&str>>::new();
    for text in &records.sketch_texts {
        indexed
            .entry((document_prefix(&text.id), u64::from(text.record_index)))
            .or_default()
            .push(&text.id);
    }
    let mut links = BTreeMap::<&str, Vec<Link>>::new();
    for link in &records.sketch_curve_links {
        let Some([text]) = indexed
            .get(&(document_prefix(&link.id), link.ref_b))
            .map(Vec::as_slice)
        else {
            continue;
        };
        if taken.contains(text) {
            links.entry(*text).or_default().push(Link {
                number: link.sketch_curve_id,
                target: link.target.clone(),
            });
        }
    }
    Texts(
        records
            .sketch_texts
            .iter()
            .filter(|text| taken.contains(text.id.as_str()))
            .map(|text| {
                let key = (document_prefix(&text.id), u64::from(text.record_index));
                let alone = indexed.get(&key).is_some_and(|texts| texts.len() == 1);
                let links = if alone {
                    links
                        .remove(text.id.as_str())
                        .ok_or("no sketch link names the text")
                } else {
                    Err("several texts of the document have its record index")
                };
                (
                    text.id.clone(),
                    Text {
                        base: text.base_id,
                        letters: text
                            .text
                            .chars()
                            .filter(|letter| !letter.is_whitespace())
                            .count(),
                        links,
                    },
                )
            })
            .collect(),
    )
}

/// States the outline of each of `texts` as curves of its sketch, and names
/// the regions that they bound in the profile of each Extrude that takes the
/// text. A text whose outline the stored states do not prove stays in the
/// profile as a text, and a loss names the reason.
///
/// # Errors
///
/// A resource refusal, or an identity that is not admitted.
pub(super) fn resolve(
    ctx: &DecodeContext<'_>,
    ir: &mut CadIr,
    scope: &Scope,
    texts: &Texts,
    marks: &mut Vec<Mark>,
    losses: &mut Vec<LossNote>,
) -> Result<(), CodecError> {
    if texts.0.is_empty() {
        return Ok(());
    }
    let mut stated = BTreeMap::<SketchEntityId, Outline>::new();
    let mut taken = Vec::new();
    for (index, feature, found) in outlines(ctx, ir, scope, texts)? {
        let mut named = Vec::with_capacity(found.len());
        for (entity, outline) in found {
            let reason = match outline {
                Ok(outline) => {
                    if let Entry::Vacant(slot) = stated.entry(entity.clone()) {
                        ctx.charge_entities(
                            u64_from_index(outline.entities.len()),
                            "state the outline of an F3D sketch text",
                        )?;
                        slot.insert(outline);
                    }
                    None
                }
                Err(reason) => Some(reason),
            };
            named.push((entity, reason));
        }
        taken.push((index, feature, named));
    }
    let mut profiles = Vec::new();
    for (index, feature, named) in taken {
        let mut whole = BTreeSet::new();
        for (entity, reason) in named {
            // The state after one Extrude proves the outline for each other
            // Extrude of the same text.
            match reason {
                Some(reason) if !stated.contains_key(&entity) => {
                    losses.push(F3dLossCode::FeatureExtrudeTextOutlineUnstated.note(format!(
                        "feature {feature}: the profile names the sketch text {entity} without its outline: {reason}"
                    )));
                }
                _ => {
                    losses.push(F3dLossCode::FeatureExtrudeTextOutlineAsCurves.note(format!(
                        "feature {feature}: the profile names the sketch text {entity} as the curves of its stored outline, which do not follow a change of the text; no record states how many curves the outline has, so a letter that the Extrude leaves out at the end of the text is not known"
                    )));
                    whole.insert(entity);
                }
            }
        }
        if !whole.is_empty() {
            profiles.push((index, feature, whole));
        }
    }
    for (index, feature, whole) in profiles {
        let FeatureOperation::Extrude(extrude) =
            &mut ir.design.features[index].definition.operation
        else {
            continue;
        };
        let mut picks = Vec::new();
        let mut outlined = BTreeSet::new();
        for pick in named(extrude) {
            let outline = match &pick.target {
                PickTarget::SketchEntity(id) if whole.contains(id) => {
                    // A second pick of one text adds nothing.
                    if !outlined.insert(id) {
                        continue;
                    }
                    stated.get(id)
                }
                _ => None,
            };
            match outline {
                Some(outline) => picks.extend(outline.regions.iter().map(|region| Picked {
                    target: region.clone(),
                    ..pick.clone()
                })),
                None => picks.push(pick.clone()),
            }
        }
        extrude.profile.picks = Picks::Named(Members::new(picks).map_err(CodecError::malformed)?);
        marks.push(Mark {
            feature,
            field: "value.profile".to_owned(),
            exactness: Exactness::Inferred,
        });
    }
    ir.design
        .sketch_entities
        .extend(stated.into_values().flat_map(|outline| outline.entities));
    Ok(())
}

/// The outline of each text of one Extrude, by its sketch entity.
type Found = Vec<(SketchEntityId, Result<Outline, Reason>)>;

/// What the state after each Extrude that takes a text holds of the text, in
/// timeline order, with the position of the Extrude in the design.
fn outlines(
    ctx: &DecodeContext<'_>,
    ir: &CadIr,
    scope: &Scope,
    texts: &Texts,
) -> Result<Vec<(usize, FeatureId, Found)>, CodecError> {
    let uses = uses(ir, scope);
    let document = Document::new(ir, scope)?;
    let mut resolver = ir.evaluation_resolver();
    let mut found = Vec::with_capacity(uses.len());
    // Each stored state is based on the state after it, so the walk from the
    // last Extrude finds that base in the cache of the resolver.
    for taking in uses.iter().rev() {
        let resolved = state_after(ctx, ir, scope, &mut resolver, taking.at);
        let held = resolved.as_ref().map(|resolved| {
            let links = taking
                .texts
                .iter()
                .filter_map(|taken| texts.0.get(taken.record)?.links.as_ref().ok())
                .flatten();
            State::of(resolved.records(), links)
        });
        let mut outlines = Vec::with_capacity(taking.texts.len());
        for taken in &taking.texts {
            let outline = match (&held, texts.0.get(taken.record)) {
                (Ok(state), Some(text)) => {
                    match document.outline(ctx, state, taking.feature, taken.entity, text) {
                        Ok(outline) => Ok(outline),
                        Err(Stop::Unstated(reason)) => Err(reason),
                        Err(Stop::Refused(error)) => return Err(error),
                    }
                }
                (Err(reason), _) => Err(**reason),
                (_, None) => Err("its native record is not read"),
            };
            outlines.push((taken.entity.id.clone(), outline));
        }
        found.push((taking.index, taking.feature.id.clone(), outlines));
    }
    found.reverse();
    Ok(found)
}

/// The state directly after the member at `at`. Where only sketches and
/// datums follow the member, that is the current state.
fn state_after(
    ctx: &DecodeContext<'_>,
    ir: &CadIr,
    scope: &Scope,
    resolver: &mut EvaluationResolver<'_>,
    at: usize,
) -> Result<ResolvedState, Reason> {
    const ABSENT: Reason = "no stored state follows the Extrude";
    const UNRESOLVED: Reason = "the state after the Extrude does not resolve";
    let of = Evaluated::State(Position::After(scope.members[at].clone()));
    let mut stored = ir.design.evaluations.iter().filter(|evaluation| {
        evaluation.scope == scope.definition && evaluation.content.is_some() && evaluation.of == of
    });
    match (stored.next(), stored.next()) {
        (Some(evaluation), None) => resolver
            .resolve(&evaluation.id, &ctx.policy().limits)
            .map_err(|_| UNRESOLVED),
        (Some(_), Some(_)) => Err("several stored states follow the Extrude"),
        (None, _) => {
            let Position::After(last) = &scope.at else {
                return Err(ABSENT);
            };
            let end = scope.members.iter().position(|member| member == last);
            let later = end
                .and_then(|end| scope.members.get(at..=end))
                .and_then(<[Member]>::split_first)
                .ok_or(ABSENT)?
                .1;
            let keeps_bodies = later.iter().all(|member| {
                let Member::Feature(id) = member else {
                    return false;
                };
                ir.design.features.iter().any(|feature| {
                    &feature.id == id
                        && matches!(
                            feature.definition.operation,
                            FeatureOperation::Sketch(_)
                                | FeatureOperation::SpatialSketch(_)
                                | FeatureOperation::Datum(_)
                        )
                })
            });
            if !keeps_bodies {
                return Err(ABSENT);
            }
            resolver
                .resolve_current(&scope.definition, &scope.at)
                .map_err(|_| UNRESOLVED)
        }
    }
}

/// The records of a state that the sketch links of its texts lead to.
struct State<'a> {
    /// The edge that each linked coedge and edge is of.
    linked: FastMap<&'a str, &'a str>,
    /// The bodies that use each linked edge.
    bodies: FastMap<&'a str, Vec<&'a Body>>,
    edges: FastMap<&'a str, &'a Edge>,
    vertices: FastMap<&'a str, &'a Vertex>,
    points: FastMap<&'a str, &'a Point>,
    curves: FastMap<&'a str, &'a Curve>,
}

impl<'a> State<'a> {
    fn of<'l>(topology: &'a Topology, links: impl Iterator<Item = &'l Link>) -> Self {
        let targets = links
            .filter_map(|link| target_id(&link.target))
            .collect::<FastSet<_>>();
        let coedges = topology
            .coedges
            .iter()
            .filter(|coedge| {
                targets.contains(coedge.id.as_str()) || targets.contains(coedge.edge.as_str())
            })
            .collect::<Vec<&Coedge>>();
        let mut linked = FastMap::default();
        for coedge in &coedges {
            linked.insert(coedge.id.as_str(), coedge.edge.as_str());
            linked.insert(coedge.edge.as_str(), coedge.edge.as_str());
        }
        let edges = topology
            .edges
            .iter()
            .filter(|edge| linked.contains_key(edge.id.as_str()))
            .map(|edge| (edge.id.as_str(), edge))
            .collect::<FastMap<_, _>>();
        let vertices = by_id(
            &topology.vertices,
            edges
                .values()
                .flat_map(|edge| edge.vertices())
                .map(VertexId::as_str),
            |vertex| vertex.id.as_str(),
        );
        Self {
            bodies: bodies(topology, &coedges),
            points: by_id(
                &topology.points,
                vertices.values().map(|vertex| vertex.point.as_str()),
                |point| point.id.as_str(),
            ),
            curves: by_id(
                &topology.curves,
                edges
                    .values()
                    .filter_map(|edge| edge.curve())
                    .map(CurveId::as_str),
                |curve| curve.id.as_str(),
            ),
            linked,
            edges,
            vertices,
        }
    }

    fn edge(&self, target: &AttributeTarget) -> Option<&'a Edge> {
        let edge = self.linked.get(target_id(target)?)?;
        self.edges.get(edge).copied()
    }
}

fn target_id(target: &AttributeTarget) -> Option<&str> {
    match target {
        AttributeTarget::Coedge(id) => Some(id.as_str()),
        AttributeTarget::Edge(id) => Some(id.as_str()),
        _ => None,
    }
}

fn by_id<'a, T>(
    records: &'a [T],
    wanted: impl Iterator<Item = &'a str>,
    id: impl Fn(&'a T) -> &'a str,
) -> FastMap<&'a str, &'a T> {
    let wanted = wanted.collect::<FastSet<_>>();
    records
        .iter()
        .map(|record| (id(record), record))
        .filter(|(id, _)| wanted.contains(id))
        .collect()
}

/// The bodies that hold `coedges`, by the edge of each coedge.
fn bodies<'a>(topology: &'a Topology, coedges: &[&'a Coedge]) -> FastMap<&'a str, Vec<&'a Body>> {
    let loops = by_id(
        &topology.loops,
        coedges.iter().map(|coedge| coedge.owner_loop.as_str()),
        |record| record.id.as_str(),
    );
    let faces = by_id(
        &topology.faces,
        loops.values().map(|record| record.face.as_str()),
        |face| face.id.as_str(),
    );
    let shells = by_id(
        &topology.shells,
        faces.values().map(|face| face.shell.as_str()),
        |shell| shell.id.as_str(),
    );
    let regions = by_id(
        &topology.regions,
        shells.values().map(|shell| shell.region.as_str()),
        |region| region.id.as_str(),
    );
    let bodies = by_id(
        &topology.bodies,
        regions.values().map(|region| region.body.as_str()),
        |body| body.id.as_str(),
    );
    let mut held = FastMap::<&str, Vec<&Body>>::default();
    for coedge in coedges {
        let body = loops
            .get(coedge.owner_loop.as_str())
            .and_then(|record| faces.get(record.face.as_str()))
            .and_then(|face| shells.get(face.shell.as_str()))
            .and_then(|shell| regions.get(shell.region.as_str()))
            .and_then(|region| bodies.get(region.body.as_str()))
            .copied();
        if let Some(body) = body {
            held.entry(coedge.edge.as_str()).or_default().push(body);
        }
    }
    held
}

/// The records of the document that place an outline in its sketch.
struct Document<'a> {
    scope: &'a Scope,
    linear: f64,
    sketches: BTreeMap<&'a SketchId, &'a Sketch>,
    /// The component that the source names for each feature.
    components: BTreeMap<&'a FeatureId, Option<&'a ProductDefinitionId>>,
    /// The definitions that hold each body of the current geometry.
    definitions: FastMap<&'a str, Vec<&'a ProductDefinitionId>>,
    /// The sketches of which a feature takes everything, or a piece that the
    /// other curves of the sketch cut.
    divided: BTreeSet<String>,
}

impl<'a> Document<'a> {
    fn new(ir: &'a CadIr, scope: &'a Scope) -> Result<Self, CodecError> {
        let mut definitions = FastMap::<&str, Vec<_>>::default();
        for definition in &ir.model.product_definitions {
            for body in &definition.bodies {
                definitions
                    .entry(body.as_str())
                    .or_default()
                    .push(&definition.id);
            }
        }
        let mut divided = BTreeSet::new();
        for feature in &ir.design.features {
            if !matches!(feature.definition.operation, FeatureOperation::Sketch(_)) {
                let operation =
                    to_value(&feature.definition.operation).map_err(CodecError::malformed)?;
                divided_sketches(&operation, None, &mut divided);
            }
        }
        Ok(Self {
            scope,
            linear: ir.tolerances.linear.get(),
            sketches: ir
                .design
                .sketches
                .iter()
                .map(|sketch| (&sketch.id, sketch))
                .collect(),
            components: ir
                .design
                .features
                .iter()
                .map(|feature| (&feature.id, feature.component.as_ref()))
                .collect(),
            definitions,
            divided,
        })
    }

    /// The outline of the text `entity` that `state` holds after `extrude`.
    fn outline(
        &self,
        ctx: &DecodeContext<'_>,
        state: &State<'_>,
        extrude: &Feature,
        entity: &SketchEntity<Planar>,
        text: &Text,
    ) -> Result<Outline, Stop> {
        let sketch = *self
            .sketches
            .get(&entity.sketch)
            .ok_or("its sketch is not read")?;
        if entity.construction == Some(true) {
            return Err("the text is construction geometry".into());
        }
        if self.divided.contains(sketch.id.as_str()) {
            return Err(
                "a feature takes the whole sketch or a piece of one of its curves, which more curves would change"
                    .into(),
            );
        }
        let SketchPlane::Placed(placement) = &sketch.plane else {
            return Err("its sketch has no plane".into());
        };
        let frame = placement
            .resolved
            .as_ref()
            .ok_or("the plane of its sketch has no resolved frame")?;
        let plane = Plane::new(frame, self.linear);
        let edges = numbered(state, text)?;
        self.same_component(state, extrude, sketch, edges.values().copied())?;
        let mut pieces = Vec::with_capacity(edges.len());
        for edge in edges.values().copied() {
            pieces.push(piece(ctx, state, edge, &plane)?);
        }
        let regions = nested(&rings(&pieces, self.linear)?)?;
        if regions.len() < text.letters {
            return Err("the state after the Extrude holds fewer letters than the text".into());
        }
        let mut ids = Vec::with_capacity(edges.len());
        for number in edges.keys() {
            ids.push(
                SketchEntityId::mint(format!("{}:outline-{number}", entity.id))
                    .map_err(CodecError::malformed)?,
            );
        }
        let boundary = |ring: &[(usize, bool)]| {
            ring.iter()
                .map(|(index, reversed)| BoundaryUse {
                    entity: ids[*index].clone(),
                    fragment: None,
                    reversed: Some(*reversed),
                })
                .collect::<Vec<_>>()
        };
        let regions = regions
            .iter()
            .map(|region| PickTarget::SketchRegion {
                sketch: sketch.id.clone(),
                region: SketchRegion {
                    outer: boundary(&region.outer),
                    holes: region.holes.iter().map(|hole| boundary(hole)).collect(),
                },
            })
            .collect();
        Ok(Outline {
            entities: ids
                .iter()
                .zip(pieces)
                .map(|(id, piece)| SketchEntity {
                    id: id.clone(),
                    sketch: sketch.id.clone(),
                    definition: EntityDefinition::Free(piece.curve),
                    roles: Vec::new(),
                    construction: Some(false),
                    centerline: None,
                    native: None,
                    native_options: NativeOptions::new(),
                    source_settings: NativeOptions::new(),
                    native_ref: None,
                })
                .collect(),
            regions,
        })
    }

    /// Whether the coordinates of `edges` are those of `sketch`: the sketch,
    /// the Extrude and the bodies are of one component, and no placement moves
    /// the bodies in it.
    fn same_component<'s>(
        &self,
        state: &State<'s>,
        extrude: &Feature,
        sketch: &Sketch,
        edges: impl Iterator<Item = &'s Edge>,
    ) -> Result<(), Reason> {
        let component = extrude.component.as_ref();
        if self.components.get(&sketch.owner) != Some(&component) {
            return Err("the sketch and the Extrude are of different components");
        }
        let component = component.unwrap_or(&self.scope.definition);
        for edge in edges {
            let bodies = state.bodies.get(edge.id.as_str()).ok_or(MISSING)?;
            for body in bodies {
                let placed = body
                    .transform
                    .is_some_and(|transform| transform != Transform::identity());
                if placed {
                    return Err("a placement moves the body that holds the outline");
                }
                let foreign = self
                    .definitions
                    .get(body.id.as_str())
                    .is_some_and(|definitions| !definitions.contains(&component));
                if foreign {
                    return Err("a body of another component holds the outline");
                }
            }
        }
        Ok(())
    }
}

/// Adds to `divided` the sketches of which `value`, a part of a serialized
/// operation, takes everything or a piece of a curve. `sketch` is the sketch
/// of the region that holds `value`.
fn divided_sketches(value: &Value, sketch: Option<&str>, divided: &mut BTreeSet<String>) {
    match value {
        Value::Array(values) => {
            for value in values {
                divided_sketches(value, sketch, divided);
            }
        }
        Value::Object(fields) => {
            let text = |name: &str| fields.get(name).and_then(Value::as_str);
            if text("kind") == Some("sketch") {
                divided.extend(text("value").map(str::to_owned));
            }
            let sketch = text("sketch").or(sketch);
            if fields.contains_key("entity") && fields.contains_key("fragment") {
                divided.extend(sketch.map(str::to_owned));
            }
            for (name, value) in fields {
                // A pick that is only within a sketch names no curve of it.
                if name == "within" {
                    continue;
                }
                divided_sketches(value, sketch, divided);
            }
        }
        Value::Null | Value::Bool(_) | Value::Number(_) | Value::String(_) => {}
    }
}

/// The edge of each curve of the outline of `text`, by its number. The numbers
/// start after the base number of the text and have one difference, so a curve
/// that the state lacks before the last one shows as a gap.
fn numbered<'a>(state: &State<'a>, text: &Text) -> Result<BTreeMap<i64, &'a Edge>, Reason> {
    let links = text.links.as_ref().map_err(|reason| *reason)?;
    let mut edges = BTreeMap::<i64, &Edge>::new();
    let mut numbers = FastMap::<&str, i64>::default();
    for link in links {
        // A link can name an entity of a later state alone.
        let Some(edge) = state.edge(&link.target) else {
            continue;
        };
        if edges
            .insert(link.number, edge)
            .is_some_and(|held| held.id != edge.id)
        {
            return Err("several edges are one curve of the outline");
        }
        if numbers
            .insert(edge.id.as_str(), link.number)
            .is_some_and(|held| held != link.number)
        {
            return Err("one edge is several curves of the outline");
        }
    }
    if edges.is_empty() {
        return Err("the state after the Extrude holds no curve of the outline");
    }
    if edges.len() > MAX_TEXT_CURVES {
        return Err("the outline has more curves than one sketch states");
    }
    let base = text
        .base
        .and_then(|base| i64::try_from(base).ok())
        .ok_or("the text stores no base number of its outline")?;
    let mut next = base.checked_add(1);
    for number in edges.keys() {
        if next != Some(*number) {
            return Err("the state after the Extrude lacks a curve of the outline");
        }
        next = number.checked_add(CURVE_NUMBER_STEP);
    }
    Ok(edges)
}

/// The plane of a sketch.
struct Plane {
    origin: Point3,
    x: Vector3,
    y: Vector3,
    z: Vector3,
    linear: f64,
}

impl Plane {
    fn new(frame: &FrameValue, linear: f64) -> Self {
        Self {
            origin: frame.origin.get(),
            x: Vector3::from(frame.x_axis),
            y: Vector3::from(frame.y_axis),
            z: Vector3::from(frame.z_axis),
            linear,
        }
    }

    /// The sketch coordinates of `point`, which is on the plane.
    fn flat(&self, point: FinitePoint3) -> Result<FinitePoint2, Reason> {
        const OFF_PLANE: Reason = "the outline is not in the plane of its sketch";
        let from = point.get().vector_from(self.origin);
        let height = from.dot(self.z).abs();
        if height.is_nan() || height > self.linear {
            return Err(OFF_PLANE);
        }
        FinitePoint2::new(Point2::new(from.dot(self.x), from.dot(self.y))).ok_or(OFF_PLANE)
    }
}

/// One curve of an outline, in its own direction.
struct Piece<'a> {
    curve: PlanarCurve,
    ends: [&'a VertexId; 2],
    /// Points on the curve, from its start to its end.
    points: Vec<Point2>,
}

fn piece<'a>(
    ctx: &DecodeContext<'_>,
    state: &State<'a>,
    edge: &'a Edge,
    plane: &Plane,
) -> Result<Piece<'a>, Stop> {
    let ends = edge.ends.as_ref().ok_or(OPEN)?;
    let vertex = |id: &VertexId| -> Result<(FinitePoint3, Option<PositiveLength>), Reason> {
        let vertex = state.vertices.get(id.as_str()).ok_or(MISSING)?;
        let point = state.points.get(vertex.point.as_str()).ok_or(MISSING)?;
        Ok((point.position(), vertex.tolerance))
    };
    let (start, start_tolerance) = vertex(&ends.start)?;
    let (end, end_tolerance) = vertex(&ends.end)?;
    let tolerance = [edge.tolerance, start_tolerance, end_tolerance]
        .into_iter()
        .flatten()
        .map(PositiveLength::get)
        .fold(plane.linear, f64::max);
    // A distance that is not a number is not within the tolerance.
    let meet = |a: FinitePoint3, b: FinitePoint3| a.distance(b.get()) <= tolerance;
    let carrier = edge
        .curve()
        .and_then(|id| state.curves.get(id.as_str()))
        .ok_or(MISSING)?;
    match carrier.geometry.solved() {
        Some(SolvedCurveGeometry::Line(line)) => {
            let direction = Vector3::from(line.direction());
            let off = |point: FinitePoint3| {
                point
                    .get()
                    .vector_from(line.origin().get())
                    .cross(direction)
                    .norm()
            };
            let apart = |distance: f64| distance.is_nan() || distance > tolerance;
            if apart(off(start)) || apart(off(end)) {
                return Err(APART.into());
            }
            if meet(start, end) {
                return Err("a line of the outline has no length".into());
            }
            let (from, to) = (plane.flat(start)?, plane.flat(end)?);
            Ok(Piece {
                curve: PlanarCurve::Line {
                    start: from,
                    end: to,
                },
                ends: [&ends.start, &ends.end],
                points: vec![from.get(), to.get()],
            })
        }
        Some(SolvedCurveGeometry::Nurbs(spline)) => {
            let range = edge.param_range().ok_or(SPLINE)?.get();
            let poles = spline.control_points();
            let (true, [first, .., last]) = (is_whole(spline, range), poles.as_slice()) else {
                return Err(
                    "the outline uses a spline in part, as a cut through a letter does".into(),
                );
            };
            let ends = if meet(*first, start) && meet(*last, end) {
                [&ends.start, &ends.end]
            } else if meet(*first, end) && meet(*last, start) {
                [&ends.end, &ends.start]
            } else {
                return Err(APART.into());
            };
            let curve = planar_spline(spline, &poles, plane)?;
            let points = spline_points(ctx, &curve)?;
            Ok(Piece {
                curve: PlanarCurve::Nurbs(curve),
                ends,
                points,
            })
        }
        _ => Err("a curve of the outline is neither a line nor a spline".into()),
    }
}

/// Whether `range` is the whole of `spline`, and the spline starts at its
/// first pole and ends at its last.
fn is_whole(spline: &NurbsCurve, range: [f64; 2]) -> bool {
    let knots = spline.knots().as_slice();
    let Some(order) = usize::try_from(spline.degree())
        .ok()
        .and_then(|degree| degree.checked_add(1))
    else {
        return false;
    };
    let [first, last] = range;
    !spline.periodic()
        && first < last
        && knots
            .get(..order)
            .is_some_and(|knots| knots.iter().all(|knot| *knot == first))
        && knots
            .len()
            .checked_sub(order)
            .and_then(|start| knots.get(start..))
            .is_some_and(|knots| knots.iter().all(|knot| *knot == last))
}

/// `spline`, whose positions are `poles`, in the sketch.
fn planar_spline(
    spline: &NurbsCurve,
    poles: &[FinitePoint3],
    plane: &Plane,
) -> Result<PcurveNurbs, Reason> {
    let flat = poles
        .iter()
        .map(|pole| plane.flat(*pole))
        .collect::<Result<Vec<_>, _>>()?;
    let poles = match spline.pole_rows() {
        NurbsPoles3::Polynomial { .. } => PcurveNurbsPoles::Polynomial { points: flat },
        NurbsPoles3::Rational { points } => PcurveNurbsPoles::Rational {
            points: points
                .iter()
                .zip(flat)
                .map(|(pole, point)| {
                    (pole.weight.get() > 0.0)
                        .then_some(WeightedPole2 {
                            point,
                            weight: pole.weight,
                        })
                        .ok_or(SPLINE)
                })
                .collect::<Result<_, _>>()?,
        },
    };
    PcurveNurbs::new(spline.degree(), spline.knots().clone(), poles, false).map_err(|_| SPLINE)
}

fn spline_points(ctx: &DecodeContext<'_>, spline: &PcurveNurbs) -> Result<Vec<Point2>, Stop> {
    let lanes = PcurveEvaluatorLanes::new(spline.pole_rows());
    let knots = spline.knots().as_slice();
    let mut points = lanes
        .points()
        .first()
        .copied()
        .into_iter()
        .collect::<Vec<_>>();
    for span in knots.windows(2) {
        let [from, to] = [span[0], span[1]];
        if from >= to {
            continue;
        }
        for step in 1..=SPAN_POINTS {
            let part = f64::from(step) / f64::from(SPAN_POINTS);
            let point = finite_or_refusal(nurbs_pcurve_uv(
                ctx,
                spline.degree(),
                knots,
                lanes.points(),
                lanes.weights(),
                part.mul_add(to - from, from),
            ))?
            .ok_or(SPLINE)?;
            points.push(point.get());
        }
    }
    Ok(points)
}

/// One closed ring of an outline, counterclockwise.
struct Ring {
    /// The position of each curve, and whether the ring runs against it.
    uses: Vec<(usize, bool)>,
    points: Vec<Point2>,
    low: Point2,
    high: Point2,
}

/// The rings of `pieces`, in the order of their first curves. Letters that
/// touch, and a letter that a body's own edge closes, have a vertex that is not
/// on exactly two curve ends.
fn rings(pieces: &[Piece<'_>], linear: f64) -> Result<Vec<Ring>, Reason> {
    let mut joints = BTreeMap::<&VertexId, Vec<usize>>::new();
    for (index, piece) in pieces.iter().enumerate() {
        for end in piece.ends {
            joints.entry(end).or_default().push(index);
        }
    }
    let mut used = pieces.iter().map(|_| false).collect::<Vec<_>>();
    let mut rings = Vec::new();
    for (first, piece) in pieces.iter().enumerate() {
        if used[first] {
            continue;
        }
        let start = piece.ends[0];
        let mut uses = Vec::new();
        let mut points = Vec::new();
        let (mut index, mut vertex) = (first, start);
        loop {
            if std::mem::replace(&mut used[index], true) {
                return Err(OPEN);
            }
            let piece = &pieces[index];
            let reversed = piece.ends[0] != vertex;
            uses.push((index, reversed));
            // The last point of a curve is the first point of the next.
            let kept = piece.points.len().checked_sub(1).ok_or(OPEN)?;
            if reversed {
                points.extend(piece.points.iter().rev().take(kept));
            } else {
                points.extend(piece.points.iter().take(kept));
            }
            vertex = piece.ends[usize::from(!reversed)];
            let Some([one, other]) = joints.get(vertex).map(Vec::as_slice) else {
                return Err(OPEN);
            };
            if vertex == start {
                break;
            }
            index = if *one == index { *other } else { *one };
        }
        let area = doubled_area(&points);
        if area.is_nan() || area.abs() <= linear * linear {
            return Err("a ring of the outline bounds no area");
        }
        if area < 0.0 {
            uses = reversed_ring(&uses);
            points.reverse();
        }
        let (mut low, mut high) = (points[0], points[0]);
        for point in &points {
            low = Point2::new(low.u.min(point.u), low.v.min(point.v));
            high = Point2::new(high.u.max(point.u), high.v.max(point.v));
        }
        rings.push(Ring {
            uses,
            points,
            low,
            high,
        });
    }
    Ok(rings)
}

fn reversed_ring(uses: &[(usize, bool)]) -> Vec<(usize, bool)> {
    uses.iter()
        .rev()
        .map(|(index, reversed)| (*index, !reversed))
        .collect()
}

/// Twice the signed area of the polygon through `points`.
fn doubled_area(points: &[Point2]) -> f64 {
    let Some(about) = points.first() else {
        return 0.0;
    };
    points
        .windows(2)
        .map(|pair| {
            (pair[0].u - about.u).mul_add(
                pair[1].v - about.v,
                -((pair[0].v - about.v) * (pair[1].u - about.u)),
            )
        })
        .sum()
}

/// One region of an outline: its outer ring counterclockwise, and its holes
/// clockwise.
#[derive(Debug)]
struct Area {
    outer: Vec<(usize, bool)>,
    holes: Vec<Vec<(usize, bool)>>,
}

/// The regions that `rings` bound. A ring in an even number of others bounds a
/// region, and a ring in an odd number is a hole of the innermost of them.
fn nested(rings: &[Ring]) -> Result<Vec<Area>, Reason> {
    let mut around = Vec::with_capacity(rings.len());
    for (index, ring) in rings.iter().enumerate() {
        let mut holders = Vec::new();
        for (other, holder) in rings.iter().enumerate() {
            if other != index && holds(holder, ring)? {
                holders.push(other);
            }
        }
        around.push(holders);
    }
    let mut areas = BTreeMap::new();
    for (index, ring) in rings.iter().enumerate() {
        if around[index].len().is_multiple_of(2) {
            areas.insert(
                index,
                Area {
                    outer: ring.uses.clone(),
                    holes: Vec::new(),
                },
            );
        }
    }
    for (index, ring) in rings.iter().enumerate() {
        let depth = around[index].len();
        if depth.is_multiple_of(2) {
            continue;
        }
        let area = around[index]
            .iter()
            .find(|holder| around[**holder].len() + 1 == depth)
            .and_then(|holder| areas.get_mut(holder))
            .ok_or(OPEN)?;
        area.holes.push(reversed_ring(&ring.uses));
    }
    Ok(areas.into_values().collect())
}

/// Whether `ring` is inside `holder`.
fn holds(holder: &Ring, ring: &Ring) -> Result<bool, Reason> {
    if ring.low.u < holder.low.u
        || ring.low.v < holder.low.v
        || ring.high.u > holder.high.u
        || ring.high.v > holder.high.v
    {
        return Ok(false);
    }
    let mut inside = ring
        .points
        .iter()
        .map(|point| point_in_polygon(*point, &holder.points));
    let first = inside.next().ok_or(OPEN)?;
    if inside.any(|point| point != first) {
        return Err("two rings of the outline cross");
    }
    Ok(first)
}

#[cfg(test)]
mod tests;
