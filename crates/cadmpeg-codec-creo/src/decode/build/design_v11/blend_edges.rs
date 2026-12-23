// SPDX-License-Identifier: Apache-2.0
//! The edge a round or chamfer replaced, named by the two faces beside it.
//!
//! The contour changes of the blend state the edges it took. Each lies in the
//! removed contours of two faces that share no edge in the inserted contours.
//! These edges are the selection where they agree one to one with the faces the
//! blend made in the finished body.
//!
//! A blend without such a record can have its edges inferred. The finished body
//! holds the face the blend made, and the two faces the replaced edge lay
//! between are neighbors of that face. A selection is inferred only where every
//! face of the blend admits exactly one pair of neighbors; otherwise the
//! selection stays as the stored lists give it. An inferred reading carries a
//! loss code.

use std::collections::{BTreeMap, BTreeSet};

use cadmpeg_ir::design::dimension::Dimension;
use cadmpeg_ir::design::feature::FeatureOperation;
use cadmpeg_ir::design::ids::{FeatureId, SketchEntityId};
use cadmpeg_ir::design::names::{GenerationRole, Generator, NameKind, TopoName};
use cadmpeg_ir::design::ops::dressup::{ChamferSize, FilletSet, FilletSize};
use cadmpeg_ir::design::ops::shared::{Limit, Span};
use cadmpeg_ir::design::ops::swept::{ExtrudeDirection, ExtrudeOrigin};
use cadmpeg_ir::design::selection::{MemberOrder, PickTarget, Selection};
use cadmpeg_ir::document::{CadIr, Topology};
use cadmpeg_ir::geometry::{SolvedCurveGeometry, SolvedSurfaceGeometry};
use cadmpeg_ir::report::loss::LossNote;
use cadmpeg_ir::scalar::PositiveLength;
use cadmpeg_ir::topology::{LoopBoundary, Unstated};

use crate::container::ContainerScan;
use crate::decode::feature_history::selections::{
    agreed_feature_edge_ids, agreed_feature_geometry_ids,
};
use crate::decode::feature_record::FeatureRecord;
use crate::decode::operation::{ChamferPair, Operation};
use crate::feature::contours::FaceContours;
use crate::identity::numbered_identity;
use crate::vecmath::{cross, dot, normalize, scale, sub, unit_length};

use super::names::{Names, FACE, SURFACE};
use super::operations::{selections, Stated};
use super::sketches::Owners;

/// Departure of a cosine or sine from its exact value that still counts as it.
const ANGULAR: f64 = 1e-9;
/// Departure of a length, in model units, that still counts as equal.
const LINEAR: f64 = 1e-6;

#[derive(Debug, Clone, Copy)]
struct Plane {
    origin: [f64; 3],
    normal: [f64; 3],
}

#[derive(Debug, Clone, Copy)]
struct Line {
    origin: [f64; 3],
    direction: [f64; 3],
}

#[derive(Debug, Clone, Copy)]
enum Surface {
    Plane(Plane),
    Cylinder { axis: Line, radius: f64 },
    Other,
}

/// The faces of the finished body by surface id, and for each face the
/// carriers of the edges it shares with each neighbor. An edge whose carrier
/// is not a line is `None`.
#[derive(Debug, Default)]
struct Solid {
    surfaces: BTreeMap<u32, Surface>,
    neighbors: BTreeMap<u32, BTreeMap<u32, Vec<Option<Line>>>>,
}

/// What the blend states about its own size.
#[derive(Debug, Clone, Copy)]
enum Treatment {
    Round {
        radius: f64,
    },
    /// `distance` is the one setback the blend states for both faces.
    Chamfer {
        distance: Option<f64>,
    },
}

/// One replaced edge: the faces it lay between and, for a chamfer, the vector
/// across the edge from it to the blend's line on each of those faces.
#[derive(Debug, Clone, Copy, PartialEq)]
struct Replaced {
    faces: [u32; 2],
    offsets: Option<[[f64; 3]; 2]>,
}

/// The face on which the first of a chamfer's two values is measured.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
enum FirstFace {
    One(u32),
    /// The two values are the same from both faces.
    Either,
}

/// The size of a chamfer and, for each of its edges, the face of its first
/// value.
#[derive(Debug, Clone, PartialEq)]
struct SizedChamfer {
    size: ChamferSize,
    first: Vec<FirstFace>,
    /// The size is the feature's stored pair and not the measured setbacks.
    stored: bool,
}

fn solid(geometry: &Topology) -> Solid {
    let point = |p: cadmpeg_ir::math::Point3| [p.x, p.y, p.z];
    let surfaces = geometry
        .surfaces
        .iter()
        .filter_map(|surface| {
            Some((
                numbered_identity(surface.id.as_str(), SURFACE)?,
                match surface.geometry.solved() {
                    Some(SolvedSurfaceGeometry::Plane(plane)) => Surface::Plane(Plane {
                        origin: point(*plane.origin().as_raw()),
                        normal: unit_length(*plane.frame().axis()),
                    }),
                    Some(SolvedSurfaceGeometry::Cylinder(cylinder)) => Surface::Cylinder {
                        axis: Line {
                            origin: point(*cylinder.origin().as_raw()),
                            direction: unit_length(*cylinder.frame().axis()),
                        },
                        radius: cylinder.radius().get(),
                    },
                    _ => Surface::Other,
                },
            ))
        })
        .collect::<BTreeMap<_, _>>();
    let curves = geometry
        .curves
        .iter()
        .map(|curve| (&curve.id, curve))
        .collect::<BTreeMap<_, _>>();
    let lines = geometry
        .edges
        .iter()
        .map(|edge| {
            let line =
                edge.carrier
                    .curve()
                    .and_then(|id| match curves.get(id)?.geometry.solved()? {
                        SolvedCurveGeometry::Line(line) => Some(Line {
                            origin: point(*line.origin().as_raw()),
                            direction: unit_length(line.direction()),
                        }),
                        _ => None,
                    });
            (&edge.id, line)
        })
        .collect::<BTreeMap<_, _>>();
    // A face of the body carries its surface's id. A face in several regions
    // has one record for each, whose id continues that of the face.
    let faces = geometry
        .faces
        .iter()
        .filter_map(|face| {
            let id = numbered_identity(face.surface.as_str(), SURFACE)?;
            let region = face
                .id
                .as_str()
                .strip_prefix(FACE)?
                .strip_prefix(&id.to_string())?;
            (region.is_empty() || region.starts_with(":region:")).then_some((&face.id, id))
        })
        .collect::<BTreeMap<_, _>>();
    let loops = geometry
        .loops
        .iter()
        .map(|item| (&item.id, item))
        .collect::<BTreeMap<_, _>>();
    let mut uses = BTreeMap::new();
    for item in loops.values() {
        let (Some(&face), LoopBoundary::Ring(ring)) = (faces.get(&item.face), &item.boundary)
        else {
            continue;
        };
        for coedge in ring.coedges() {
            uses.insert(coedge, face);
        }
    }
    let mut beside = BTreeMap::new();
    for coedge in &geometry.coedges {
        if let Some(&face) = uses.get(&coedge.id) {
            beside
                .entry(&coedge.edge)
                .or_insert_with(BTreeSet::new)
                .insert(face);
        }
    }
    let mut neighbors = faces
        .values()
        .map(|&id| (id, BTreeMap::new()))
        .collect::<BTreeMap<_, BTreeMap<u32, Vec<Option<Line>>>>>();
    for (edge, around) in beside {
        let line = lines.get(edge).copied().flatten();
        for &face in &around {
            for &other in around.iter().filter(|&&other| other != face) {
                neighbors
                    .entry(face)
                    .or_default()
                    .entry(other)
                    .or_default()
                    .push(line);
            }
        }
    }
    Solid {
        surfaces: surfaces
            .into_iter()
            .filter(|(id, _)| neighbors.contains_key(id))
            .collect(),
        neighbors,
    }
}

fn length(vector: [f64; 3]) -> f64 {
    dot(vector, vector).sqrt()
}

fn parallel(left: [f64; 3], right: [f64; 3]) -> bool {
    length(cross(left, right)) <= ANGULAR
}

fn line_distance(point: [f64; 3], line: Line) -> f64 {
    length(cross(sub(point, line.origin), line.direction))
}

fn on_plane(line: Line, plane: Plane) -> bool {
    dot(line.direction, plane.normal).abs() <= ANGULAR
        && dot(sub(line.origin, plane.origin), plane.normal).abs() <= LINEAR
}

/// Whether the plane is tangent to the cylinder along every shared edge.
fn tangent_support(plane: Plane, axis: Line, radius: f64, edges: &[Option<Line>]) -> bool {
    dot(plane.normal, axis.direction).abs() <= ANGULAR
        && (dot(sub(axis.origin, plane.origin), plane.normal).abs() - radius).abs() <= LINEAR
        && !edges.is_empty()
        && edges.iter().all(|edge| {
            edge.is_some_and(|line| {
                parallel(line.direction, axis.direction)
                    && on_plane(line, plane)
                    && (line_distance(line.origin, axis) - radius).abs() <= LINEAR
            })
        })
}

/// The line in which two planes meet.
fn meet(first: Plane, second: Plane) -> Option<Line> {
    let cross_normals = cross(first.normal, second.normal);
    let sine = length(cross_normals);
    if sine <= ANGULAR {
        return None;
    }
    let first_offset = dot(first.normal, first.origin);
    let second_offset = dot(second.normal, second.origin);
    let toward_first = scale(cross(second.normal, cross_normals), first_offset);
    let toward_second = scale(cross(cross_normals, first.normal), second_offset);
    let origin = scale(
        [
            toward_first[0] + toward_second[0],
            toward_first[1] + toward_second[1],
            toward_first[2] + toward_second[2],
        ],
        1.0 / (sine * sine),
    );
    Some(Line {
        origin,
        direction: normalize(cross_normals)?,
    })
}

/// The one vector across `corner` from it to the edges a face shares with the
/// blend, where all of them run parallel to `corner` and lie in the face and in
/// the blend face.
fn offset(corner: Line, support: Plane, blend: Plane, edges: &[Option<Line>]) -> Option<[f64; 3]> {
    let mut found: Option<[f64; 3]> = None;
    for edge in edges {
        let line = (*edge)?;
        if !parallel(line.direction, corner.direction)
            || !on_plane(line, support)
            || !on_plane(line, blend)
        {
            return None;
        }
        let away = sub(line.origin, corner.origin);
        let across = sub(away, scale(corner.direction, dot(away, corner.direction)));
        if length(across) <= LINEAR
            || found.is_some_and(|other| length(sub(other, across)) > LINEAR)
        {
            return None;
        }
        found = Some(across);
    }
    found
}

/// A plane beside a blend face, with the edges they share.
type Beside<'a> = (u32, Plane, &'a [Option<Line>]);

/// The edge that `first` and `second` had in place of the blend face `made`,
/// where the blend face fits both.
fn between(
    made: &Surface,
    first: Beside<'_>,
    second: Beside<'_>,
    treatment: Treatment,
) -> Option<Replaced> {
    let corner = meet(first.1, second.1)?;
    let faces = [first.0, second.0];
    match (treatment, made) {
        (Treatment::Round { radius }, &Surface::Cylinder { axis, radius: own }) => {
            ((own - radius).abs() <= LINEAR
                && [first, second]
                    .iter()
                    .all(|(_, plane, edges)| tangent_support(*plane, axis, radius, edges)))
            .then_some(Replaced {
                faces,
                offsets: None,
            })
        }
        (Treatment::Chamfer { distance }, &Surface::Plane(blend)) => {
            let near = offset(corner, first.1, blend, first.2)?;
            let far = offset(corner, second.1, blend, second.2)?;
            distance
                .is_none_or(|stated| {
                    [near, far]
                        .iter()
                        .all(|across| (length(*across) - stated).abs() <= LINEAR)
                })
                .then_some(Replaced {
                    faces,
                    offsets: Some([near, far]),
                })
        }
        _ => None,
    }
}

/// The one pair of neighbors of `face` that the blend face admits as the faces
/// its replaced edge lay between. Every neighbor must be a plane, so that each
/// is decided.
fn supports(solid: &Solid, face: u32, treatment: Treatment) -> Option<Replaced> {
    let neighbors = solid
        .neighbors
        .get(&face)?
        .iter()
        .map(|(id, edges)| match solid.surfaces.get(id)? {
            Surface::Plane(plane) => Some((*id, *plane, edges.as_slice())),
            _ => None,
        })
        .collect::<Option<Vec<_>>>()?;
    let made = solid.surfaces.get(&face)?;
    match (treatment, made) {
        (Treatment::Round { radius }, &Surface::Cylinder { axis, .. }) => {
            let mut tangent = neighbors
                .iter()
                .filter(|(_, plane, edges)| tangent_support(*plane, axis, radius, edges));
            let (first, second) = (tangent.next()?, tangent.next()?);
            tangent.next().is_none().then_some(())?;
            between(made, *first, *second, treatment)
        }
        (Treatment::Chamfer { .. }, Surface::Plane(_)) => {
            let mut found = neighbors.iter().enumerate().flat_map(|(index, first)| {
                neighbors
                    .iter()
                    .skip(index + 1)
                    .filter_map(move |second| between(made, *first, *second, treatment))
            });
            let edge = found.next()?;
            found.next().is_none().then_some(edge)
        }
        _ => None,
    }
}

/// The edges a blend replaced, one for each face it made. `None` where a face
/// it made is not in the body, a face admits no single pair, two faces give one
/// pair, or a pair still shares an edge and so does not name one edge.
fn replaced_edges(solid: &Solid, made: &[u32], treatment: Treatment) -> Option<Vec<Replaced>> {
    let mut pairs = BTreeSet::new();
    let edges = made
        .iter()
        .map(|&face| {
            let edge = supports(solid, face, treatment)?;
            let [first, second] = edge.faces;
            let joined = solid
                .neighbors
                .get(&first)
                .is_some_and(|beside| beside.contains_key(&second));
            (!joined
                && !made.contains(&first)
                && !made.contains(&second)
                && pairs.insert(edge.faces))
            .then_some(edge)
        })
        .collect::<Option<Vec<_>>>()?;
    (!edges.is_empty()).then_some(edges)
}

/// The edges a blend took from its input, by the two faces beside each, the
/// lower id first. An edge id has the faces at the ends of the edge.
type Taken = BTreeMap<[u32; 2], BTreeMap<u32, BTreeSet<u32>>>;

/// The edges in the removed contours of two faces that share no edge in their
/// inserted contours. A blend that only trims an edge leaves its two faces with
/// a shorter one. `None` where a face has two records.
fn taken(changes: &[&FaceContours]) -> Option<Taken> {
    let edges = |contours: &[Vec<u32>]| contours.iter().flatten().copied().collect::<BTreeSet<_>>();
    let mut faces = BTreeMap::new();
    for change in changes {
        let sides = (edges(&change.removed), edges(&change.inserted));
        if faces.insert(change.surface_id, (*change, sides)).is_some() {
            return None;
        }
    }
    let mut taken = Taken::new();
    for (&first, (change, (removed, inserted))) in &faces {
        for (&second, (other, (removed_there, inserted_there))) in faces.range(first..).skip(1) {
            if !inserted.is_disjoint(inserted_there) {
                continue;
            }
            for edge in removed.intersection(removed_there) {
                // A face at an end of the edge has an edge in the contour that
                // holds it on either side.
                let around = |change: &FaceContours| {
                    change
                        .removed
                        .iter()
                        .filter(|contour| contour.contains(edge))
                        .flatten()
                        .copied()
                        .collect::<BTreeSet<_>>()
                };
                let (here, there) = (around(change), around(other));
                let ends = faces
                    .iter()
                    .filter(|(&face, (_, (removed, _)))| {
                        face != first
                            && face != second
                            && !removed.is_disjoint(&here)
                            && !removed.is_disjoint(&there)
                    })
                    .map(|(&face, _)| face)
                    .collect();
                taken
                    .entry([first, second])
                    .or_default()
                    .insert(*edge, ends);
            }
        }
    }
    Some(taken)
}

/// The edges on which the contour changes of a blend and its affected-edge list
/// contradict each other. The list holds edges of the removed contours that the
/// blend did not take, among them each one that no inserted contour has.
fn contradicted(changes: &[&FaceContours], taken: &Taken, affected: &[u32]) -> BTreeSet<u32> {
    let edges = |side: fn(&FaceContours) -> &[Vec<u32>]| {
        changes
            .iter()
            .flat_map(|change| side(change))
            .flatten()
            .copied()
            .collect::<BTreeSet<_>>()
    };
    let removed = edges(|change| &change.removed);
    let inserted = edges(|change| &change.inserted);
    let affected = affected.iter().copied().collect::<BTreeSet<_>>();
    let taken = taken
        .values()
        .flat_map(BTreeMap::keys)
        .copied()
        .collect::<BTreeSet<_>>();
    affected
        .iter()
        .filter(|&edge| taken.contains(edge) || !removed.contains(edge))
        .chain(removed.iter().filter(|&edge| {
            !inserted.contains(edge) && !taken.contains(edge) && !affected.contains(edge)
        }))
        .copied()
        .collect()
}

/// The note on the edges that the two stored lists of a blend contradict each
/// other on.
fn contradiction(scan: &ContainerScan, record: &FeatureRecord) -> Option<LossNote> {
    let blend = feature_number(&record.id)?;
    let changes = contour_changes(scan, blend);
    if changes.is_empty() {
        return None;
    }
    let affected = agreed_feature_edge_ids(
        &scan.features.affected_ids,
        &scan.features.replay_affected_ids,
        blend,
    )?;
    let edges = contradicted(&changes, &taken(&changes)?, affected);
    if edges.is_empty() {
        return None;
    }
    let named = edges
        .iter()
        .take(crate::loss::NAMED_INSTANCES_PER_NOTE)
        .map(u32::to_string)
        .collect::<Vec<_>>();
    let more = match edges.len() - named.len() {
        0 => String::new(),
        more => format!(" and {more} more"),
    };
    Some(crate::loss::CreoLossCode::FeatureBlendEdgesContradicted.note(format!(
        "The contour changes and the affected-edge list of a blend contradict each other on stored edges {}{more}; the affected-edge list does not change a selection that the contour changes give: {}",
        named.join(", "),
        record.id
    )))
}

fn contour_changes<'a>(scan: &'a ContainerScan<'_>, blend: u32) -> Vec<&'a FaceContours> {
    scan.features
        .face_contours
        .iter()
        .filter(|change| change.feature_id == blend)
        .collect()
}

/// One edge of a blend's selection: the two faces beside it and, where the two
/// faces share several, the two at its ends.
#[derive(Debug, Clone, PartialEq, Eq)]
struct Pick {
    faces: [u32; 2],
    ends: BTreeSet<u32>,
}

/// The edges of `taken` as the selection of a blend that made the faces `made`,
/// with what each blend face replaced. `None` unless every blend face lies
/// between the faces of exactly one taken edge and fits both, every taken edge
/// has its blend face, and the finished body holds no other edge between two
/// supports.
fn stored_edges(
    solid: &Solid,
    made: &[u32],
    treatment: Treatment,
    taken: &Taken,
) -> Option<(Vec<Replaced>, Vec<Pick>)> {
    let mut blended = BTreeMap::<[u32; 2], usize>::new();
    let edges = made
        .iter()
        .map(|face| {
            let neighbors = solid.neighbors.get(face)?;
            let mut pairs = taken
                .keys()
                .filter(|pair| pair.iter().all(|side| neighbors.contains_key(side)));
            let pair = *pairs.next()?;
            pairs.next().is_none().then_some(())?;
            let [first, second] = pair.map(|side| match solid.surfaces.get(&side)? {
                Surface::Plane(plane) => Some((side, *plane, neighbors.get(&side)?.as_slice())),
                _ => None,
            });
            *blended.entry(pair).or_default() += 1;
            between(solid.surfaces.get(face)?, first?, second?, treatment)
        })
        .collect::<Option<Vec<_>>>()?;
    let mut picks = Vec::new();
    for (&faces, shared) in taken {
        let [first, second] = faces;
        let joined = solid
            .neighbors
            .get(&first)
            .is_some_and(|beside| beside.contains_key(&second));
        if joined || blended.get(&faces) != Some(&shared.len()) {
            return None;
        }
        if shared.len() == 1 {
            picks.push(Pick {
                faces,
                ends: BTreeSet::new(),
            });
            continue;
        }
        for (index, ends) in shared.values().enumerate() {
            if ends.len() != 2 || shared.values().skip(index + 1).any(|other| other == ends) {
                return None;
            }
            picks.push(Pick {
                faces,
                ends: ends.clone(),
            });
        }
    }
    (!picks.is_empty()).then_some((edges, picks))
}

/// Whether a support face is one the blend can name: the stored geometry list
/// of the blend holds it, its producer comes before the blend, and every other
/// feature that lists it as affected does too.
fn admitted(
    face: u32,
    listed: &[u32],
    producer: u32,
    touching: impl IntoIterator<Item = u32>,
    precedes_blend: impl Fn(u32) -> bool,
    blend: u32,
) -> bool {
    listed.contains(&face)
        && precedes_blend(producer)
        && touching
            .into_iter()
            .all(|feature| feature == blend || precedes_blend(feature))
}

/// The start and end caps among the faces of a sweep along `direction`: exactly
/// two planes across it, the start being the one against the direction.
fn caps(solid: &Solid, made: &[u32], direction: [f64; 3]) -> Option<[u32; 2]> {
    let mut across = made.iter().filter_map(|id| match solid.surfaces.get(id)? {
        Surface::Plane(plane) if parallel(plane.normal, direction) => {
            Some((dot(plane.origin, direction), *id))
        }
        _ => None,
    });
    let (first, second) = (across.next()?, across.next()?);
    if across.next().is_some() || (first.0 - second.0).abs() <= LINEAR {
        return None;
    }
    Some(if first.0 < second.0 {
        [first.1, second.1]
    } else {
        [second.1, first.1]
    })
}

/// The end of a sweep that its only cap `face` is, by the distance of the cap
/// from the profile plane through `origin`. A boss or a cut leaves one cap where
/// the other end lies on the body or outside it.
fn lone_cap(
    solid: &Solid,
    face: u32,
    origin: [f64; 3],
    direction: [f64; 3],
    depth: f64,
) -> Option<GenerationRole> {
    let Surface::Plane(plane) = solid.surfaces.get(&face)? else {
        return None;
    };
    parallel(plane.normal, direction).then_some(())?;
    let distance = dot(sub(plane.origin, origin), direction);
    match (distance.abs() <= LINEAR, (distance - depth).abs() <= LINEAR) {
        (true, false) => Some(GenerationRole::Start),
        (false, true) => Some(GenerationRole::End),
        _ => None,
    }
}

/// Whether every listed face is beside a face the blend made. A blend lists
/// its support faces and the faces at the ends of its edges, so another listed
/// face shows that a face of the blend is gone and the edges are not all here.
fn borders_every(solid: &Solid, made: &[u32], listed: &[u32]) -> bool {
    listed.iter().all(|face| {
        made.iter()
            .filter_map(|id| solid.neighbors.get(id))
            .any(|beside| beside.contains_key(face))
    })
}

impl SizedChamfer {
    /// What the note on the inferred edge says of the size.
    fn note(&self) -> &'static str {
        match (&self.size, self.stored) {
            (_, true) => " and the face of the first of its two stored sizes",
            (ChamferSize::Distances { .. }, false) => " and its two setbacks, the smaller first,",
            _ => " and its setbacks",
        }
    }

    /// What the note on a stored edge says of the size.
    fn stored_edge_note(&self) -> &'static str {
        if self.stored {
            "The face of the first of the two stored chamfer sizes is"
        } else {
            "The chamfer setbacks are"
        }
    }

    /// The faces of the first value, for the note.
    fn sides(&self) -> String {
        let faces = self
            .first
            .iter()
            .filter_map(|first| match first {
                FirstFace::One(face) => Some(*face),
                FirstFace::Either => None,
            })
            .collect::<BTreeSet<_>>();
        if faces.is_empty() {
            return String::new();
        }
        let named = faces
            .iter()
            .take(crate::loss::NAMED_INSTANCES_PER_NOTE)
            .map(|face| format!("{FACE}{face}"))
            .collect::<Vec<_>>();
        let more = match faces.iter().skip(named.len()).count() {
            0 => String::new(),
            more => format!(" and {more} more"),
        };
        format!("; the first size is measured on {}{more}", named.join(", "))
    }
}

/// The face of the first value of `edge`, where `fits` takes the vectors to the
/// blend's line on the face of the first value and on the other face. `None`
/// where neither face fits.
fn first_face(edge: &Replaced, fits: impl Fn([f64; 3], [f64; 3]) -> bool) -> Option<FirstFace> {
    let [near, far] = edge.offsets?;
    let [first, second] = edge.faces;
    match (fits(near, far), fits(far, near)) {
        (true, true) => Some(FirstFace::Either),
        (true, false) => Some(FirstFace::One(first)),
        (false, true) => Some(FirstFace::One(second)),
        (false, false) => None,
    }
}

/// Whether `pair` gives the blend's line at `on` on the face of its first value
/// and at `other` on the other face.
fn fits(pair: ChamferPair, on: [f64; 3], other: [f64; 3]) -> bool {
    let is = |across, distance: PositiveLength| (length(across) - distance.get()).abs() <= LINEAR;
    match pair {
        ChamferPair::Distances([first, second]) => is(on, first) && is(other, second),
        ChamferPair::DistanceAngle { distance, angle } => {
            let back = scale(on, -1.0);
            let blend = sub(other, on);
            let measured = length(cross(back, blend)).atan2(dot(back, blend));
            is(on, distance) && (measured - angle.get()).abs() * length(blend) <= LINEAR
        }
    }
}

/// The size of a chamfer, where one size fits all of its edges: the stored
/// pair where the edges have it, otherwise the measured setbacks, the smaller
/// first.
fn chamfer_size(edges: &[Replaced], pair: Option<ChamferPair>) -> Option<SizedChamfer> {
    let stored = pair.and_then(|pair| {
        Some(SizedChamfer {
            first: edges
                .iter()
                .map(|edge| first_face(edge, |on, other| fits(pair, on, other)))
                .collect::<Option<_>>()?,
            size: match pair {
                ChamferPair::Distances([first, second]) => ChamferSize::Distances {
                    first: Some(Dimension::Literal(first)),
                    second: Some(Dimension::Literal(second)),
                },
                ChamferPair::DistanceAngle { distance, angle } => ChamferSize::DistanceAngle {
                    distance: Some(Dimension::Literal(distance)),
                    angle: Some(Dimension::Literal(angle)),
                },
            },
            stored: true,
        })
    });
    if stored.is_some() {
        return stored;
    }
    let [one, other] = edges.first()?.offsets?.map(length);
    let near = PositiveLength::new(one.min(other))?;
    let far = PositiveLength::new(one.max(other))?;
    let measured = ChamferPair::Distances([near, far]);
    Some(SizedChamfer {
        first: edges
            .iter()
            .map(|edge| first_face(edge, |on, other| fits(measured, on, other)))
            .collect::<Option<_>>()?,
        size: if far.get() - near.get() <= LINEAR {
            ChamferSize::Distance(Dimension::Literal(near))
        } else {
            ChamferSize::Distances {
                first: Some(Dimension::Literal(near)),
                second: Some(Dimension::Literal(far)),
            }
        },
        stored: false,
    })
}

fn feature_number(id: &FeatureId) -> Option<u32> {
    numbered_identity(id.as_str(), super::names::FEATURE)
}

/// The blend's treatment as the projected feature states it.
fn treatment(operation: &FeatureOperation) -> Option<Treatment> {
    match operation {
        FeatureOperation::Fillet(fillet) => match fillet.sets.as_slice() {
            [FilletSet::Edges { section, .. }] => match section.size {
                Some(FilletSize::Radius(Dimension::Literal(radius))) => Some(Treatment::Round {
                    radius: radius.get(),
                }),
                _ => None,
            },
            _ => None,
        },
        FeatureOperation::Chamfer(chamfer) => match chamfer.sets.as_slice() {
            [set] => match set.size {
                Some(ChamferSize::Distance(Dimension::Literal(distance))) => {
                    Some(Treatment::Chamfer {
                        distance: Some(distance.get()),
                    })
                }
                None => Some(Treatment::Chamfer { distance: None }),
                _ => None,
            },
            _ => None,
        },
        _ => None,
    }
}

/// The names of the faces of one extrude: a side face by the profile entity
/// that swept it, a cap by its end of the sweep.
struct Sweep<'a> {
    scan: &'a ContainerScan<'a>,
    ir: &'a CadIr,
    solid: &'a Solid,
    stated: &'a Stated<'a>,
    owners: &'a Owners<'a>,
}

impl Sweep<'_> {
    fn made(&self, feature: u32) -> Vec<u32> {
        self.scan
            .surfaces
            .rows
            .iter()
            .filter(|row| row.feature_id == feature && self.solid.neighbors.contains_key(&row.id))
            .map(|row| row.id)
            .collect()
    }

    fn source(&self, feature: u32, face: u32) -> Option<u32> {
        let mut sources = self
            .scan
            .features
            .entity_tables
            .iter()
            .filter(|table| table.feature_id == feature)
            .flat_map(|table| &table.entries)
            .filter(|entry| entry.entity_id == face && entry.class_id() == 200)
            .filter_map(crate::feature::entity::FeatureEntityTableEntry::source_entity_id);
        let first = sources.next()?;
        sources.all(|other| other == first).then_some(first)
    }

    fn name(&self, producer: &FeatureId, face: u32) -> Option<TopoName> {
        let number = feature_number(producer)?;
        let made = self.made(number);
        let (role, generator) = match self.source(number, face) {
            Some(source) => {
                if made
                    .iter()
                    .filter(|&&other| self.source(number, other) == Some(source))
                    .count()
                    != 1
                {
                    return None;
                }
                (
                    GenerationRole::Side,
                    Some(self.generator(producer, source)?),
                )
            }
            None => (self.cap(producer, number, face)?, None),
        };
        Some(TopoName::Generated {
            kind: NameKind::Face,
            feature: producer.clone(),
            role: Some(role),
            generator,
            index: None,
        })
    }

    fn generator(&self, producer: &FeatureId, source: u32) -> Option<Generator> {
        let sketch = self.owners.profile(producer)?;
        let id: SketchEntityId = crate::decode::sketch_ids::sketch_entity_id(sketch, source)?;
        self.ir
            .design
            .sketch_entities
            .iter()
            .any(|entity| entity.id == id)
            .then_some(Generator::SketchEntity(id))
    }

    fn cap(&self, producer: &FeatureId, number: u32, face: u32) -> Option<GenerationRole> {
        let feature = self
            .ir
            .design
            .features
            .iter()
            .find(|feature| feature.id == *producer)?;
        let FeatureOperation::Extrude(extrude) = &feature.definition.operation else {
            return None;
        };
        let Some(ExtrudeDirection::ProfileNormal {
            reversed: Some(Dimension::Literal(reversed)),
        }) = extrude.direction
        else {
            return None;
        };
        let frame = self.stated.profile_frame(producer)?;
        let normal = unit_length(frame.z_axis);
        let direction = scale(normal, if reversed { -1.0 } else { 1.0 });
        let sides = self
            .made(number)
            .into_iter()
            .filter(|&other| self.source(number, other).is_none())
            .collect::<Vec<_>>();
        if sides == [face] {
            if extrude.origin != Some(ExtrudeOrigin::ProfilePlane) {
                return None;
            }
            let Some(Span::Between { start, end }) = &extrude.span else {
                return None;
            };
            let (Limit::AtOrigin, Limit::Amount(Dimension::Literal(depth))) = (&**start, &**end)
            else {
                return None;
            };
            let origin = frame.origin.as_raw();
            return lone_cap(
                self.solid,
                face,
                [origin.x, origin.y, origin.z],
                direction,
                depth.get(),
            );
        }
        let [start, end] = caps(self.solid, &sides, direction)?;
        if face == start {
            Some(GenerationRole::Start)
        } else {
            (face == end).then_some(GenerationRole::End)
        }
    }
}

/// The features that list `face` as affected geometry.
fn touching<'a>(scan: &'a ContainerScan<'_>, face: u32) -> impl Iterator<Item = u32> + 'a {
    let stored = scan
        .features
        .affected_ids
        .iter()
        .filter(move |row| {
            row.kind == crate::feature::rows::AffectedIdKind::Geometry && row.ids.contains(&face)
        })
        .map(|row| row.feature_id);
    let replayed = scan
        .features
        .replay_affected_ids
        .iter()
        .filter(move |row| row.geometry_ids.contains(&face))
        .map(|row| row.feature_id);
    stored.chain(replayed)
}

/// What one blend's selection becomes.
struct Inference {
    feature: FeatureId,
    picks: Vec<TopoName>,
    size: Option<SizedChamfer>,
    choices: bool,
    /// The feature stores the edges.
    stored: bool,
}

/// The names of `edges` as picks of the feature `blend`. `None` where a face
/// has no name or its producer does not come before the blend.
fn stored_picks(
    edges: &[Pick],
    blend: &FeatureId,
    sweep: &Sweep<'_>,
    names: &Names,
) -> Option<Vec<TopoName>> {
    let named = |face: u32| {
        let producer = names.producer(NameKind::Face, face)?;
        names
            .precedes(&producer, blend)
            .then(|| sweep.name(&producer, face))
            .flatten()
    };
    edges
        .iter()
        .map(|edge| {
            let faces = edge
                .faces
                .into_iter()
                .map(named)
                .collect::<Option<BTreeSet<_>>>()?;
            let ends = edge
                .ends
                .iter()
                .copied()
                .map(named)
                .collect::<Option<BTreeSet<_>>>()?;
            (faces.len() == 2 && ends.len() == edge.ends.len()).then_some(TopoName::Bounded {
                faces,
                ends,
                index: None,
            })
        })
        .collect()
}

fn inference(
    scan: &ContainerScan,
    ir: &CadIr,
    solid: &Solid,
    record: &FeatureRecord,
    sweep: &Sweep<'_>,
    names: &Names,
) -> Option<Inference> {
    let blend = feature_number(&record.id)?;
    let feature = ir
        .design
        .features
        .iter()
        .find(|feature| feature.id == record.id)?;
    let treatment = treatment(&feature.definition.operation)?;
    let made = scan
        .surfaces
        .rows
        .iter()
        .filter(|row| row.feature_id == blend)
        .map(|row| row.id)
        .collect::<Vec<_>>();
    let pair = match &record.operation {
        Operation::Chamfer(chamfer) => chamfer.pair,
        _ => None,
    };
    let sized = |edges: &[Replaced]| match treatment {
        Treatment::Chamfer { distance: None } => chamfer_size(edges, pair).map(Some),
        _ => Some(None),
    };
    let changes = contour_changes(scan, blend);
    let stored = taken(&changes)
        .and_then(|taken| stored_edges(solid, &made, treatment, &taken))
        .and_then(|(edges, picks)| {
            Some(Inference {
                feature: record.id.clone(),
                picks: stored_picks(&picks, &record.id, sweep, names)?,
                size: sized(&edges)?,
                choices: record.choices,
                stored: true,
            })
        });
    if stored.is_some() {
        return stored;
    }
    let edges = replaced_edges(solid, &made, treatment)?;
    let listed = agreed_feature_geometry_ids(
        &scan.features.affected_ids,
        &scan.features.replay_affected_ids,
        blend,
    )?;
    if !borders_every(solid, &made, listed) {
        return None;
    }
    let precedes = |number: u32| {
        FeatureId::mint(format!("{}{number}", super::names::FEATURE))
            .is_ok_and(|other| names.precedes(&other, &record.id))
    };
    let mut picks = Vec::new();
    for edge in &edges {
        let mut faces = BTreeSet::new();
        for face in edge.faces {
            let producer = names.producer(NameKind::Face, face)?;
            if !admitted(
                face,
                listed,
                feature_number(&producer)?,
                touching(scan, face),
                precedes,
                blend,
            ) {
                return None;
            }
            faces.insert(sweep.name(&producer, face)?);
        }
        if faces.len() != 2 {
            return None;
        }
        picks.push(TopoName::Bounded {
            faces,
            ends: BTreeSet::new(),
            index: None,
        });
    }
    Some(Inference {
        feature: record.id.clone(),
        picks,
        size: sized(&edges)?,
        choices: record.choices,
        stored: false,
    })
}

/// A selection at the blend's input of the edges with these names; `None`
/// where two edges have one name.
fn selection<O: MemberOrder>(names: Vec<TopoName>) -> Option<Selection<O>> {
    selections::named(
        names
            .into_iter()
            .map(|name| selections::picked(PickTarget::Entity(name)))
            .collect(),
    )
}

/// Replaces the edge selection of each round and chamfer whose replaced edges
/// its contour changes state or the finished body settles, and notes what is
/// inferred.
pub(super) fn apply(
    scan: &ContainerScan,
    ir: &mut CadIr,
    timeline: &[&FeatureRecord],
    owners: &Owners<'_>,
    names: &Names,
    losses: &mut Vec<LossNote>,
) {
    let blends = timeline
        .iter()
        .filter(|record| {
            matches!(
                record.operation,
                Operation::Round(_) | Operation::Chamfer(_)
            )
        })
        .collect::<Vec<_>>();
    if blends.is_empty() {
        return;
    }
    losses.extend(
        blends
            .iter()
            .filter_map(|record| contradiction(scan, record)),
    );
    let inferred = {
        let solid = solid(&ir.geometry);
        let stated = Stated::new(&ir.design.sketches, owners, names);
        let sweep = Sweep {
            scan,
            ir,
            solid: &solid,
            stated: &stated,
            owners,
        };
        blends
            .into_iter()
            .filter_map(|record| inference(scan, ir, &solid, record, &sweep, names))
            .collect::<Vec<_>>()
    };
    for inference in inferred {
        let Some(feature) = ir
            .design
            .features
            .iter_mut()
            .find(|feature| feature.id == inference.feature)
        else {
            continue;
        };
        let note = match (&inference.size, inference.stored) {
            (None, true) => None,
            (Some(size), true) => Some(format!(
                "{} read from the finished body: {}{}",
                size.stored_edge_note(),
                feature.id,
                size.sides()
            )),
            (size, false) => {
                let (note, sides) = size
                    .as_ref()
                    .map_or(("", String::new()), |size| (size.note(), size.sides()));
                Some(format!(
                    "Each blended edge{note} is inferred from the faces beside the blend face in the finished body; no stored list names the picked edge: {}{sides}",
                    feature.id
                ))
            }
        };
        let sized = inference.size.is_some();
        match &mut feature.definition.operation {
            FeatureOperation::Fillet(fillet) => {
                let (Some(FilletSet::Edges { edges, .. }), Some(picks)) =
                    (fillet.sets.first_mut(), selection(inference.picks))
                else {
                    continue;
                };
                edges.picks = picks.picks;
            }
            FeatureOperation::Chamfer(chamfer) => {
                let (Some(set), Some(picks)) =
                    (chamfer.sets.first_mut(), selection(inference.picks))
                else {
                    continue;
                };
                set.edges.picks = picks.picks;
                if sized {
                    set.size = inference.size.map(|sized| sized.size);
                }
            }
            _ => continue,
        }
        if sized {
            feature.unstated = inference.choices.then_some(Unstated::Members);
        }
        losses.extend(
            note.map(|note| crate::loss::CreoLossCode::FeatureBlendEdgeInferred.note(note)),
        );
    }
}

#[cfg(test)]
mod tests;
