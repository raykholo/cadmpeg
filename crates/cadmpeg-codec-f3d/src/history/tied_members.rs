// SPDX-License-Identifier: Apache-2.0
//! Complete fillet and chamfer sets whose members keep several candidate edges.

use super::blend_spine::{
    blend_spines, cylinder_axes, edge_points, plane_rows, BlendSpine, EdgeRows,
};
use super::chamfer_blends::CHAMFER_ALONG_TOLERANCE;
use super::fillet_blends::{
    replaceable, FILLET_BLEND_EXTENT_TOLERANCE, FILLET_BLEND_RADIUS_TOLERANCE,
};
use super::topology_cache::BoundaryEdges;
use super::treatment_candidates::{
    shared_support_edges, treatment_face_supports, unique_face_carriers,
};
use crate::design::edge_resolve::group_edges::{
    GroupEdges, Treatment, TreatmentSet, TreatmentSize,
};
use crate::design::edge_resolve::{
    covering_edges, distinct_members_note, first_side_pair_note, first_side_shared_edges,
    has_first_side_candidates, is_edge_of_sole_faces, member_edge_readings, resolved_edge_operand,
    treated_pieces_note,
};
use crate::design::scope_members::Operands;
use cadmpeg_core::matching;
use cadmpeg_f3d_native::history_records::face_points::VertexPositions;
use cadmpeg_f3d_native::history_records::fast_map::{FastMap, FastSet};
use cadmpeg_f3d_native::history_records::keyed_rows::unique_rows;
use cadmpeg_f3d_native::history_records::{AsmHistoricalTopology, AsmHistoricalTransition};
use cadmpeg_f3d_native::ids::native_stream;
use cadmpeg_f3d_native::records::topology::construction::DesignConstructionOperandGroup;
use cadmpeg_f3d_native::records::topology::edge_identity::{
    DesignEdgeIdentityOperand, DesignEdgeOperand,
};
use cadmpeg_ir::math::{Point3, Vector3};
use cadmpeg_ir::report::loss::LossNote;
use std::collections::{BTreeSet, HashMap};

/// What the new faces of a transition show of the edges that it deletes.
#[derive(Clone, Debug, Default, PartialEq)]
pub(crate) struct ReplacedEdges {
    /// Each edge that a blend or a bevel replaces, with the radius of the blend.
    replaced: Vec<(i64, Option<f64>)>,
    /// The edges that two supports of a blend or a bevel share along it and
    /// that no blend or bevel replaces.
    passed: BTreeSet<i64>,
    /// The edges that two kept supports of a blend or a bevel share across it,
    /// where no blend or bevel replaces them and every new face beside them is
    /// read.
    crossed: BTreeSet<i64>,
    /// The deleted edges of the faces beside a new face whose supports are not
    /// all read, where no blend or bevel replaces them.
    open: BTreeSet<i64>,
}

impl ReplacedEdges {
    /// Whether the new faces allow that a set of `size` treats `edge`.
    fn allows(&self, edge: i64, size: TreatmentSize) -> bool {
        if self.passed.contains(&edge) || self.open.contains(&edge) {
            return false;
        }
        let TreatmentSize::Radius(radius) = size else {
            return true;
        };
        self.replaced
            .iter()
            .filter(|(replaced, _)| *replaced == edge)
            .filter_map(|(_, blend)| *blend)
            .all(|blend| (blend - radius).abs() <= FILLET_BLEND_RADIUS_TOLERANCE)
    }

    /// Those of the edges `candidates` of one member that a set of `size`
    /// treats. `None` where the new faces leave a candidate open.
    fn treated(&self, candidates: &[i64], size: TreatmentSize) -> Option<BTreeSet<i64>> {
        let mut treated = BTreeSet::new();
        for &edge in candidates {
            if self.replaced.iter().any(|(replaced, _)| *replaced == edge) {
                if !self.allows(edge, size) {
                    return None;
                }
                treated.insert(edge);
            } else if !self.crossed.contains(&edge) {
                return None;
            }
        }
        (!treated.is_empty()).then_some(treated)
    }
}

/// The surface of a new face that can replace an edge.
#[derive(Clone, Copy)]
enum Strip {
    Blend(BlendSpine),
    Bevel { origin: Point3, normal: Vector3 },
}

/// The rows of both states that locate the edge along a new face.
struct StripRows<'a> {
    edges: EdgeRows<'a>,
    points: FastMap<i64, Option<Point3>>,
    ends: VertexPositions,
    output_points: FastMap<i64, Option<Point3>>,
}

impl StripRows<'_> {
    /// The edges of `shared` along `strip`, or `None` where an edge has no
    /// usable axis row or tangent.
    fn along(&self, strip: Strip, shared: &BTreeSet<i64>) -> Option<Vec<i64>> {
        let mut along = Vec::new();
        for &edge in shared {
            let geometry = self.edges.geometry(edge);
            if !geometry.is_classified() {
                return None;
            }
            let runs = match strip {
                Strip::Blend(spine) => spine.admits(geometry),
                Strip::Bevel { normal, .. } => {
                    let tangent = geometry.tangent()?.unit()?;
                    normal.unit()?.dot(tangent).abs() <= CHAMFER_ALONG_TOLERANCE
                }
            };
            if runs {
                along.push(edge);
            }
        }
        Some(along)
    }

    /// The length by which the new face with `boundary` runs beside the
    /// straight `edge`.
    fn overlap(&self, edge: i64, boundary: &[i64]) -> Option<f64> {
        let direction = self.edges.geometry(edge).tangent()?.unit()?;
        let [start, end] = self.ends.edge_ends(edge)?;
        let position = |point: Point3| point.vector_from(start).dot(direction);
        let (mut low, mut high) = (f64::INFINITY, f64::NEG_INFINITY);
        for side in boundary {
            let at = position(self.output_points.get(side).copied().flatten()?);
            low = low.min(at);
            high = high.max(at);
        }
        let end = position(end);
        Some(high.min(end.max(0.0)) - low.max(end.min(0.0)))
    }

    /// The edges of `along` beside which the new face runs longest, and of
    /// edges with one length the nearest. `None` where a row is absent.
    fn longest(
        &self,
        along: &[i64],
        boundary: &[i64],
        distance: impl Fn(Point3) -> f64,
    ) -> Option<Vec<i64>> {
        let mut beside = Vec::new();
        for &edge in along {
            let point = self.points.get(&edge).copied().flatten()?;
            beside.push((edge, self.overlap(edge, boundary)?, distance(point)));
        }
        let length = beside.iter().map(|row| row.1).fold(0.0, f64::max);
        if length <= FILLET_BLEND_EXTENT_TOLERANCE {
            return Some(Vec::new());
        }
        beside.retain(|row| row.1 >= length - FILLET_BLEND_EXTENT_TOLERANCE);
        let nearest = beside.iter().map(|row| row.2).fold(f64::INFINITY, f64::min);
        beside.retain(|row| row.2 <= nearest + FILLET_BLEND_EXTENT_TOLERANCE);
        Some(beside.into_iter().map(|row| row.0).collect())
    }

    /// Whether the straight edge `piece` lies on the line of the straight
    /// `edge` and the new face with `boundary` runs beside its whole length.
    fn is_piece_beside(&self, piece: i64, edge: i64, boundary: &[i64]) -> bool {
        let read = || {
            let [start, end] = self.ends.edge_ends(edge)?;
            let direction = end.vector_from(start).unit()?;
            let [first, last] = self.ends.edge_ends(piece)?;
            let middle = |edge: i64| self.points.get(&edge).copied().flatten();
            let on_line = [middle(edge)?, first, middle(piece)?, last]
                .into_iter()
                .all(|point| {
                    point.vector_from(start).cross(direction).norm()
                        <= FILLET_BLEND_EXTENT_TOLERANCE
                });
            let length = last.vector_from(first).norm();
            let beside = self.overlap(piece, boundary)?;
            Some(on_line && beside >= length - FILLET_BLEND_EXTENT_TOLERANCE)
        };
        read().unwrap_or(false)
    }
}

/// The deleted edges of the input state by the surfaces of their two faces.
struct DeletedEdges {
    faces: FastMap<i64, Vec<i64>>,
    carriers: FastMap<i64, Option<i64>>,
}

impl DeletedEdges {
    fn new(
        input: &AsmHistoricalTopology,
        boundaries: &BoundaryEdges,
        deleted: &FastSet<i64>,
    ) -> Self {
        let mut faces = FastMap::<i64, Vec<i64>>::default();
        for (face, boundary) in boundaries.iter() {
            for &edge in boundary {
                if deleted.contains(&edge) {
                    faces.entry(edge).or_default().push(face);
                }
            }
        }
        Self {
            faces,
            carriers: unique_face_carriers(input),
        }
    }

    /// The surfaces of the two faces of `edge`, in slot order.
    fn surfaces(&self, edge: i64) -> Option<[i64; 2]> {
        let [left, right] = *self.faces.get(&edge)?.as_slice() else {
            return None;
        };
        let carrier = |face: i64| self.carriers.get(&face).copied().flatten();
        let mut surfaces = [carrier(left)?, carrier(right)?];
        surfaces.sort_unstable();
        Some(surfaces)
    }

    /// The other edges between the two surfaces of `edge` whose faces are all
    /// `admitted`.
    fn between_the_surfaces_of(&self, edge: i64, admitted: impl Fn(i64) -> bool) -> Vec<i64> {
        let Some(surfaces) = self.surfaces(edge) else {
            return Vec::new();
        };
        let mut pieces = self
            .faces
            .iter()
            .filter(|(piece, faces)| {
                **piece != edge
                    && faces.iter().all(|face| admitted(*face))
                    && self.surfaces(**piece) == Some(surfaces)
            })
            .map(|(piece, _)| *piece)
            .collect::<Vec<_>>();
        pieces.sort_unstable();
        pieces
    }
}

/// Each edge of an input face that is absent from the output together with its
/// surface, with these faces.
fn removed_face_edges(
    transition: &AsmHistoricalTransition,
    input: &AsmHistoricalTopology,
    output: &AsmHistoricalTopology,
    input_boundaries: &BoundaryEdges,
) -> FastMap<i64, Vec<i64>> {
    let carriers = unique_face_carriers(input);
    let used = output
        .face_surfaces
        .iter()
        .map(|row| row.carrier)
        .collect::<FastSet<_>>();
    let mut edges = FastMap::<i64, Vec<i64>>::default();
    for &face in &transition.topology.faces.deleted {
        let carrier = carriers.get(&face).copied().flatten();
        if carrier.is_none_or(|carrier| used.contains(&carrier)) {
            continue;
        }
        for &edge in input_boundaries.get(face).unwrap_or_default() {
            edges.entry(edge).or_default().push(face);
        }
    }
    edges
}

/// The input edges of the kept faces beside the new face with `boundary`.
///
/// `None` where an edge of the new face has no other face, and where a face
/// beside it is neither a face of the input nor on a new surface.
fn edges_beside<'a>(
    face: i64,
    boundary: &[i64],
    owners: &FastMap<i64, Vec<i64>>,
    on_new_surface: &FastSet<i64>,
    input_boundaries: &'a BoundaryEdges,
) -> Option<Vec<&'a [i64]>> {
    let mut beside = Vec::new();
    for edge in boundary {
        let others = owners.get(edge)?.iter().filter(|other| **other != face);
        let before = beside.len();
        for other in others {
            beside.push(if on_new_surface.contains(other) {
                &[][..]
            } else {
                input_boundaries.get(*other)?
            });
        }
        if beside.len() == before {
            return None;
        }
    }
    Some(beside)
}

/// Read the edges that the new faces of a transition replace.
///
/// A blend or a bevel replaces the deleted edge that two of its supports share
/// along it. Where they share several, it replaces the one beside which it
/// runs longest, and of edges with one length the nearest. A new face that
/// bounds an edge of a removed face took the place of that face there, so the
/// removed face is a support too, for the edge that the new face replaces.
/// Another deleted edge on the line of the replaced edge, between the same two
/// surfaces, is a further piece of it: the new face replaces the piece too
/// where it runs beside its whole length and each face of the piece is a
/// support or absent from the output. An edge beside a new face that the rows
/// do not read is neither replaced nor passed.
/// `None` where a face beside a new face is not read.
pub(super) fn replaced_edges(
    transition: &AsmHistoricalTransition,
    input: &AsmHistoricalTopology,
    output: &AsmHistoricalTopology,
) -> Option<ReplacedEdges> {
    let input_boundaries = BoundaryEdges::new(input);
    let output_boundaries = BoundaryEdges::new(output);
    let spines = blend_spines(output);
    let axes = cylinder_axes(output);
    let planes = plane_rows(output);
    let radii = unique_rows(
        output
            .surface_radii
            .iter()
            .map(|row| (row.surface, row.radius)),
    );
    let rows = StripRows {
        edges: EdgeRows::new(input),
        points: edge_points(input),
        ends: VertexPositions::new(input),
        output_points: edge_points(output),
    };
    let deleted = transition
        .topology
        .edges
        .deleted
        .iter()
        .copied()
        .collect::<FastSet<_>>();
    let mut found = ReplacedEdges::default();
    let mut unread = BTreeSet::new();
    let mut deleted_edges = None;
    let deleted_faces = transition
        .topology
        .faces
        .deleted
        .iter()
        .copied()
        .collect::<FastSet<_>>();
    let faces = treatment_face_supports(
        &transition.topology.faces.inserted,
        output,
        input,
        &output_boundaries,
    );
    let on_new_surface = faces.iter().map(|(face, ..)| *face).collect::<FastSet<_>>();
    let carriers = unique_face_carriers(output);
    let kept = input.surfaces.iter().copied().collect::<FastSet<_>>();
    let mut inserted = transition.topology.faces.inserted.iter();
    let every_surface_read = inserted.all(|face| {
        let carrier = carriers.get(face).copied().flatten();
        on_new_surface.contains(face) || carrier.is_some_and(|carrier| kept.contains(&carrier))
    });
    if !every_surface_read {
        return None;
    }
    let removed = removed_face_edges(transition, input, output, &input_boundaries);
    if faces.iter().any(|(.., complete)| !complete) {
        let mut owners = FastMap::<i64, Vec<i64>>::default();
        for (face, boundary) in output_boundaries.iter() {
            for &edge in boundary {
                owners.entry(edge).or_default().push(face);
            }
        }
        for (face, ..) in faces.iter().filter(|(.., complete)| !complete) {
            let boundary = output_boundaries.get(*face)?;
            let beside =
                edges_beside(*face, boundary, &owners, &on_new_surface, &input_boundaries)?;
            let beside = beside.into_iter().flatten().copied();
            found
                .open
                .extend(beside.filter(|edge| deleted.contains(edge)));
        }
        let between_removed = removed.iter().filter(|(_, faces)| faces.len() > 1);
        found.open.extend(
            between_removed
                .map(|(edge, _)| *edge)
                .filter(|edge| deleted.contains(edge)),
        );
    }
    for (face, carrier, kept_supports, _) in faces.iter().filter(|(.., complete)| *complete) {
        let boundary = output_boundaries.get(*face)?;
        let deleted_between = |supports: &[i64]| {
            shared_support_edges(supports, &input_boundaries)
                .map(|(_, edge)| edge)
                .filter(|edge| deleted.contains(edge))
                .collect::<BTreeSet<_>>()
        };
        let removed_supports = boundary
            .iter()
            .filter_map(|edge| removed.get(edge))
            .flatten()
            .copied()
            .collect::<BTreeSet<_>>();
        let replaces_face = !removed_supports.is_empty();
        let kept_shared = deleted_between(kept_supports);
        let mut supports = removed_supports;
        supports.extend(kept_supports);
        let shared = deleted_between(&supports.into_iter().collect::<Vec<_>>());
        let strip = spines.get(carrier).copied().map(Strip::Blend).or_else(|| {
            let (origin, normal) = planes.get(carrier).copied().flatten()?;
            Some(Strip::Bevel { origin, normal })
        });
        let read = strip.and_then(|strip| {
            let along = rows.along(strip, &shared)?;
            if along.is_empty() || (along.len() == 1 && !replaces_face) {
                return Some((along.clone(), along));
            }
            let beside = match strip {
                Strip::Blend(BlendSpine::Line { .. }) => {
                    let axis = axes.get(carrier)?;
                    rows.longest(&along, boundary, |point| axis.distance(point))?
                }
                Strip::Blend(BlendSpine::Circle { .. }) => return None,
                Strip::Bevel { origin, normal } => {
                    let normal = normal.unit()?;
                    rows.longest(&along, boundary, |point| {
                        point.vector_from(origin).dot(normal).abs()
                    })?
                }
            };
            (!replaces_face || !beside.is_empty()).then_some((beside, along))
        });
        let Some((beside, along)) = read else {
            unread.extend(shared);
            continue;
        };
        let across = kept_shared.iter().filter(|edge| !along.contains(edge));
        found.crossed.extend(across);
        found.passed.extend(along);
        let Some((edge, others)) = beside.split_first() else {
            continue;
        };
        let pieces = deleted_edges
            .get_or_insert_with(|| DeletedEdges::new(input, &input_boundaries, &deleted))
            .between_the_surfaces_of(*edge, |face| {
                kept_supports.contains(&face) || deleted_faces.contains(&face)
            })
            .into_iter()
            .filter(|piece| rows.is_piece_beside(*piece, *edge, boundary))
            .collect::<Vec<_>>();
        if others.iter().all(|other| pieces.contains(other)) {
            let radius = match strip {
                Some(Strip::Blend(_)) => radii.get(carrier).copied().flatten(),
                _ => None,
            };
            found.replaced.push((*edge, radius));
            found
                .replaced
                .extend(pieces.into_iter().map(|piece| (piece, radius)));
        }
    }
    for (edge, _) in &found.replaced {
        found.passed.remove(edge);
        found.crossed.remove(edge);
        found.open.remove(edge);
    }
    found.passed.retain(|edge| !unread.contains(edge));
    let (passed, open) = (&found.passed, &found.open);
    found
        .crossed
        .retain(|edge| !unread.contains(edge) && !passed.contains(edge) && !open.contains(edge));
    Some(found)
}

/// State the edges of each open set whose members have together as many
/// deleted candidate edges as the set has members.
///
/// The members of a set select distinct edges, so the set is all of these
/// edges, whichever member selects which. A set stays open where the new faces
/// of its transition pass one of the edges or replace it at another radius,
/// where another set of the feature holds one of them, and where its
/// transition is not read.
///
/// The only open set of a feature whose members have other candidates takes the
/// ones that the new faces replace, see [`treated_edges`]. A set whose members
/// have candidates from their selectors alone is read as in [`named_edges`].
///
/// Returns the edges that single members of a fillet set take, by group id and
/// in member order, see [`closed_members`].
pub(crate) fn complete(
    treatments: &mut [Treatment<'_>],
    operands: &[DesignEdgeOperand],
    identities: &[DesignEdgeIdentityOperand],
    replaced: &HashMap<String, ReplacedEdges>,
    losses: &mut Vec<LossNote>,
) -> HashMap<String, Vec<Option<i64>>> {
    let mut members = HashMap::new();
    let operands = &Operands::of(operands);
    for treatment in treatments {
        let (Some(state_id), Some(replaced)) = (
            treatment.scope.previous_history_state_id(),
            replaced.get(&treatment.scope.id),
        ) else {
            continue;
        };
        let open = |set: &&TreatmentSet<'_>| set.edges.complete().is_none();
        let sole_open = treatment.sets.iter().filter(open).count() == 1;
        let covered = treatment
            .sets
            .iter()
            .map(|set| {
                let covered = covered_edges(set, state_id, operands, identities)
                    .filter(|edges| edges.iter().all(|edge| replaced.allows(*edge, set.size)));
                let note: SetNote = if covered.is_some() {
                    first_side_pair_note
                } else {
                    treated_pieces_note
                };
                let edges = match covered {
                    None if sole_open => {
                        treated_edges(set, state_id, operands, identities, replaced)
                    }
                    covered => covered,
                };
                edges.map(|edges| (edges, note))
            })
            .collect();
        state_sets(&mut treatment.sets, state_id, covered, losses);
        let note: SetNote = distinct_members_note;
        let named = treatment
            .sets
            .iter()
            .map(|set| {
                named_edges(set, state_id, operands, identities, replaced)
                    .map(|edges| (edges, note))
            })
            .collect();
        state_sets(&mut treatment.sets, state_id, named, losses);
        if treatment.fillet {
            close_members(
                &mut treatment.sets,
                |set| closed_members(set, state_id, operands, identities, replaced),
                &mut members,
                losses,
            );
        }
    }
    members
}

/// Complete each of `sets` with its `edges`, where no other set has one of them.
fn state_sets(
    sets: &mut [TreatmentSet<'_>],
    state_id: i64,
    edges: Vec<Option<(Vec<i64>, SetNote)>>,
    losses: &mut Vec<LossNote>,
) {
    let held = sets
        .iter()
        .zip(&edges)
        .map(|(set, edges)| match (edges, &set.edges) {
            (Some((edges, _)), _) | (None, GroupEdges::State { slots: edges, .. }) => edges.clone(),
            (None, _) => Vec::new(),
        })
        .collect::<Vec<_>>();
    for (index, (set, edges)) in sets.iter_mut().zip(edges).enumerate() {
        let (Some(group), Some((edges, note))) = (set.group, edges) else {
            continue;
        };
        let shared = held
            .iter()
            .enumerate()
            .any(|(other, slots)| other != index && slots.iter().any(|slot| edges.contains(slot)));
        if shared {
            continue;
        }
        set.edges = GroupEdges::state(state_id, edges).assumed();
        losses.push(note(group));
    }
}

/// Give the members of the open `sets` of a fillet the edges that `closed`
/// states, where no other set of the fillet has one of these edges.
fn close_members(
    sets: &mut [TreatmentSet<'_>],
    closed: impl Fn(&TreatmentSet<'_>) -> Option<Vec<Option<i64>>>,
    members: &mut HashMap<String, Vec<Option<i64>>>,
    losses: &mut Vec<LossNote>,
) {
    let closed = sets.iter().map(closed).collect::<Vec<_>>();
    let held = sets
        .iter()
        .zip(&closed)
        .map(|(set, closed)| {
            let mut held = closed
                .iter()
                .flatten()
                .flatten()
                .copied()
                .collect::<BTreeSet<_>>();
            if let GroupEdges::State { slots, .. } = &set.edges {
                held.extend(slots);
            }
            held
        })
        .collect::<Vec<_>>();
    for (index, (set, closed)) in sets.iter_mut().zip(closed).enumerate() {
        let (Some(group), Some(closed)) = (set.group, closed) else {
            continue;
        };
        let own = &held[index];
        let mut others = held.iter().enumerate().filter(|(other, _)| *other != index);
        if others.any(|(_, other)| !other.is_disjoint(own)) {
            continue;
        }
        let GroupEdges::State {
            state_id, inferred, ..
        } = &mut set.edges
        else {
            continue;
        };
        *inferred = true;
        if own.len() == group.members().len() {
            set.edges = GroupEdges::state(*state_id, own.iter().copied()).assumed();
        }
        members.insert(group.id.clone(), closed);
        losses.push(distinct_members_note(group));
    }
}

/// The loss of a completed set.
type SetNote = fn(&DesignConstructionOperandGroup) -> LossNote;

/// The members of an open set and the edges that it states so far.
struct OpenSet<'a> {
    stated: &'a [i64],
    members: Vec<&'a DesignEdgeOperand>,
    identities: Vec<&'a DesignEdgeIdentityOperand>,
}

impl<'a> OpenSet<'a> {
    fn read(
        set: &'a TreatmentSet<'_>,
        state_id: i64,
        operands: &Operands<'a, DesignEdgeOperand>,
        identities: &'a [DesignEdgeIdentityOperand],
    ) -> Option<Self> {
        let group = replaceable(set)?;
        let stated = match &set.edges {
            GroupEdges::State {
                state_id: stated,
                slots,
                ..
            } if *stated == state_id => slots.as_slice(),
            GroupEdges::Unread => &[],
            _ => return None,
        };
        let stream = native_stream(&group.id);
        let mut records = BTreeSet::new();
        let mut members = Vec::new();
        for member in group.members() {
            let operand = operands.sole(group, member.value)?;
            if !records.insert(member.value) {
                return None;
            }
            members.push(operand);
        }
        let identities = identities
            .iter()
            .filter(|identity| {
                identity.scope_record_index == group.scope_record_index
                    && identity.group_record_index == group.record_index
                    && native_stream(&identity.id) == stream
            })
            .collect();
        Some(Self {
            stated,
            members,
            identities,
        })
    }

    /// Whether `edges` hold every edge that the set states or that a persistent
    /// identity of a member names, and no identity names another edge than the
    /// recipe of its member.
    fn agrees_with(&self, edges: &[i64]) -> bool {
        let named = self.identities.iter().flat_map(|identity| {
            let sole = identity.resolved_edge_slot.iter();
            sole.chain(&identity.resolved_edge_slots)
        });
        !self.is_contradicted() && named.chain(self.stated).all(|slot| edges.contains(slot))
    }

    /// Whether a persistent identity names another edge than the recipe of its
    /// member.
    fn is_contradicted(&self) -> bool {
        self.members.iter().any(|operand| {
            resolved_edge_operand(operand).is_some_and(|recipe| {
                self.identities
                    .iter()
                    .filter(|identity| identity.record_index() == operand.record_index())
                    .any(|identity| {
                        let slots = &identity.resolved_edge_slots;
                        identity
                            .resolved_edge_slot
                            .is_some_and(|slot| slot != recipe)
                            || (!slots.is_empty() && !slots.contains(&recipe))
                    })
            })
        })
    }

    /// The edges that the unresolved member `operand` can select in a set of
    /// `size`.
    ///
    /// `None` where the readings of its recipe name different edges, where an
    /// edge stays in the output, where an identity of the member leaves an edge
    /// out, and where the new faces exclude an edge. A new face must replace
    /// each edge that only the selectors of the recipe name.
    fn candidates(
        &self,
        operand: &DesignEdgeOperand,
        state_id: i64,
        replaced: &ReplacedEdges,
        size: TreatmentSize,
    ) -> Option<BTreeSet<i64>> {
        if !is_read_in(operand, state_id) {
            return None;
        }
        let mut readings = member_edge_readings(operand)
            .into_iter()
            .map(|edges| edges.into_iter().collect::<BTreeSet<_>>());
        let edges = readings.next()?;
        if readings.any(|other| other != edges) {
            return None;
        }
        let mut identities = self
            .identities
            .iter()
            .filter(|identity| identity.record_index() == operand.record_index());
        let excluded = identities.any(|identity| {
            let named = identity
                .resolved_edge_slot
                .iter()
                .chain(&identity.resolved_edge_slots)
                .collect::<BTreeSet<_>>();
            !named.is_empty() && edges.iter().any(|edge| !named.contains(edge))
        });
        let deleted = edges
            .iter()
            .all(|edge| operand.transition_deleted_edge_slots.contains(edge));
        if excluded || !deleted {
            return None;
        }
        let shown = if has_first_side_candidates(operand) {
            edges.iter().all(|edge| replaced.allows(*edge, size))
        } else {
            let named = edges.iter().copied().collect::<Vec<_>>();
            replaced.treated(&named, size).as_ref() == Some(&edges)
        };
        shown.then_some(edges)
    }
}

/// Whether no other state than `state_id` is the one of the recipe of `operand`.
fn is_read_in(operand: &DesignEdgeOperand, state_id: i64) -> bool {
    operand
        .recipe_state_id
        .is_none_or(|recipe| recipe == state_id)
}

/// The edges that the members of an open set have together as candidates, when
/// they are as many as the members and each member can take one of its own.
fn covered_edges(
    set: &TreatmentSet<'_>,
    state_id: i64,
    operands: &Operands<'_, DesignEdgeOperand>,
    identities: &[DesignEdgeIdentityOperand],
) -> Option<Vec<i64>> {
    let open = OpenSet::read(set, state_id, operands, identities)?;
    let edges = first_side_shared_edges(&open.members)?;
    open.agrees_with(&edges).then_some(edges)
}

/// The edges that the members of an open set have together, when they are as
/// many as the members and each member can take one of its own. The candidates
/// of an unresolved member are the ones of [`OpenSet::candidates`].
///
/// `None` where every member has its edge: this reading adds nothing there.
fn named_edges(
    set: &TreatmentSet<'_>,
    state_id: i64,
    operands: &Operands<'_, DesignEdgeOperand>,
    identities: &[DesignEdgeIdentityOperand],
    replaced: &ReplacedEdges,
) -> Option<Vec<i64>> {
    if !set.group?.lost_edge_references.is_empty() {
        return None;
    }
    let open = OpenSet::read(set, state_id, operands, identities)?;
    let mut members = open.members.iter();
    if members.all(|operand| resolved_edge_operand(operand).is_some()) {
        return None;
    }
    let candidates = open
        .members
        .iter()
        .map(|operand| match resolved_edge_operand(operand) {
            Some(edge) => (is_read_in(operand, state_id)
                && operand.transition_deleted_edge_slots.contains(&edge)
                && replaced.allows(edge, set.size))
            .then(|| vec![edge]),
            None => open
                .candidates(operand, state_id, replaced, set.size)
                .map(|edges| edges.into_iter().collect()),
        })
        .collect::<Option<Vec<Vec<i64>>>>()?;
    let edges = covering_edges(&candidates)?;
    open.agrees_with(&edges).then_some(edges)
}

/// The edges of the members of an open set that states some of its edges, where
/// unresolved members have together as many candidates as they are.
///
/// The members of a set select distinct edges, so the edges that the set states
/// are no candidates. `None` where no member takes an edge, and where the edges
/// that the set states are not one for each resolved member.
fn closed_members(
    set: &TreatmentSet<'_>,
    state_id: i64,
    operands: &Operands<'_, DesignEdgeOperand>,
    identities: &[DesignEdgeIdentityOperand],
    replaced: &ReplacedEdges,
) -> Option<Vec<Option<i64>>> {
    let GroupEdges::State { unresolved, .. } = &set.edges else {
        return None;
    };
    if !set.group?.lost_edge_references.is_empty() {
        return None;
    }
    let open = OpenSet::read(set, state_id, operands, identities)?;
    let is_open = |operand: &DesignEdgeOperand| unresolved.contains(&operand.id);
    let resolved = open.members.iter().filter(|operand| !is_open(operand));
    if open.stated.len() != resolved.count() || open.is_contradicted() {
        return None;
    }
    let mut own = Vec::new();
    let mut candidates = Vec::new();
    for operand in &open.members {
        let edge = resolved_edge_operand(operand);
        let mut edges = if edge.is_none() && is_open(operand) {
            open.candidates(operand, state_id, replaced, set.size)
        } else {
            None
        };
        if let Some(edges) = &mut edges {
            edges.retain(|edge| !open.stated.contains(edge));
            if edges.is_empty() {
                return None;
            }
        }
        own.push(edge.filter(|edge| open.stated.contains(edge)));
        candidates.push(edges);
    }
    let one_radius = matches!(set.size, TreatmentSize::Radius(_));
    let closed = closed_member_slots(&own, &candidates, one_radius);
    (closed != own).then_some(closed)
}

/// Give each set of open members its edges where, without the edges that other
/// members hold, the members with that candidate set are as many as its edges
/// and no open member has a smaller set inside it.
///
/// Several members with one candidate set take its edges in increasing slot
/// order where they are `interchangeable`, and stay open otherwise. No member
/// takes an edge where the open members cannot each have one of their own.
fn closed_member_slots(
    member_slots: &[Option<i64>],
    open: &[Option<BTreeSet<i64>>],
    interchangeable: bool,
) -> Vec<Option<i64>> {
    let mut slots = member_slots.to_vec();
    loop {
        let held = slots.iter().flatten().copied().collect::<BTreeSet<_>>();
        let remaining = open
            .iter()
            .zip(&slots)
            .map(|(candidates, slot)| {
                let candidates = candidates.as_ref().filter(|_| slot.is_none())?;
                Some(
                    candidates
                        .difference(&held)
                        .copied()
                        .collect::<BTreeSet<_>>(),
                )
            })
            .collect::<Vec<_>>();
        let sets = remaining.iter().flatten().collect::<Vec<_>>();
        if matching::complete(sets.len(), |member| sets[member].iter().copied()).is_none() {
            return member_slots.to_vec();
        }
        let closed = remaining.iter().flatten().find(|set| {
            let within = remaining
                .iter()
                .flatten()
                .filter(|other| other.is_subset(set))
                .collect::<Vec<_>>();
            (interchangeable || set.len() == 1)
                && within.len() == set.len()
                && within.iter().all(|other| other == set)
        });
        let Some(closed) = closed else {
            return slots;
        };
        let mut edges = closed.iter().copied();
        for (slot, set) in slots.iter_mut().zip(&remaining) {
            if set.as_ref() == Some(closed) {
                *slot = edges.next();
            }
        }
    }
}

/// The edges of an open set in which a member keeps several candidates: of each
/// such member the candidates that the new faces replace, of each other member
/// its edge.
///
/// Several members state one edge once where each of them names it by the only
/// two faces with its names, see [`is_edge_of_sole_faces`].
/// `None` where the readings of a recipe give a member other treated edges,
/// where a candidate is neither replaced nor crossed, where two members have
/// one edge in another way, and where no member has several candidates.
fn treated_edges(
    set: &TreatmentSet<'_>,
    state_id: i64,
    operands: &Operands<'_, DesignEdgeOperand>,
    identities: &[DesignEdgeIdentityOperand],
    replaced: &ReplacedEdges,
) -> Option<Vec<i64>> {
    let open = OpenSet::read(set, state_id, operands, identities)?;
    let mut edges = Vec::new();
    let mut repeatable = BTreeSet::new();
    let mut several = false;
    for operand in &open.members {
        if let Some(edge) = resolved_edge_operand(operand) {
            let sole = is_edge_of_sole_faces(operand, edge);
            if !(sole && repeatable.contains(&edge)) {
                edges.push(edge);
            }
            if sole {
                repeatable.insert(edge);
            }
            continue;
        }
        let readings = member_edge_readings(operand);
        several |= readings.iter().any(|candidates| candidates.len() > 1);
        let mut treated = readings
            .iter()
            .map(|candidates| replaced.treated(candidates, set.size));
        let first = treated.next()??;
        if treated.any(|other| other.as_ref() != Some(&first)) {
            return None;
        }
        edges.extend(first);
    }
    let distinct = edges.iter().collect::<BTreeSet<_>>();
    (several && distinct.len() == edges.len() && open.agrees_with(&edges)).then_some(edges)
}

#[cfg(test)]
mod tests;
