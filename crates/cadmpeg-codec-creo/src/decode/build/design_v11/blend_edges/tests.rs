// SPDX-License-Identifier: Apache-2.0
use cadmpeg_core::json;
use cadmpeg_ir::design::ids::SketchId;
use cadmpeg_ir::math::Point2;
use cadmpeg_ir::products::ProductDefinitionKind;
use cadmpeg_ir::scalar::{InteriorAngle, NonZeroLength};
use serde_json::Value;

use super::super::{project, root_definition};
use super::*;
use crate::decode::feature_history::draft::schema_operation;
use crate::decode::operation::{
    Chamfer, Effect, Extrude, ExtrudeExtent, Operand, Profile, Round, Travel,
};
use crate::decode::section::test_support::{entity, section};
use crate::decode::section::SectionGeometry;
use crate::decode::sketch_ids::sketch_entity_id;
use crate::decode::source_carriers::SourceUnitCarriers;
use crate::feature::edge_refs::FeatureEdgeRefs;
use crate::feature::entity::{EntryPayload, FeatureEntityTable, FeatureEntityTableEntry};
use crate::feature::rows::{
    AffectedIdKind, FeatureAffectedIds, FeatureReplayAffectedIds, ReplayExtentSource,
};
use crate::feature::schema::SchemaClass;
use crate::test_support::{dim_array, DimSlot};

fn plane(origin: [f64; 3], normal: [f64; 3]) -> Surface {
    Surface::Plane(Plane {
        origin,
        normal: normalize(normal).expect("normal"),
    })
}

fn line(origin: [f64; 3], direction: [f64; 3]) -> Line {
    Line {
        origin,
        direction: normalize(direction).expect("direction"),
    }
}

/// Records that two faces share an edge.
fn join(solid: &mut Solid, face: u32, other: u32, edge: Option<Line>) {
    for (from, to) in [(face, other), (other, face)] {
        solid
            .neighbors
            .entry(from)
            .or_default()
            .entry(to)
            .or_default()
            .push(edge);
    }
}

/// A box corner along z, rounded with radius 2: blend face 9, sides 1 and 2,
/// caps 3 and 4.
fn rounded() -> Solid {
    let mut solid = Solid {
        surfaces: BTreeMap::from([
            (
                9,
                Surface::Cylinder {
                    axis: line([8.0, 13.0, 0.0], [0.0, 0.0, 1.0]),
                    radius: 2.0,
                },
            ),
            (1, plane([0.0, 15.0, 0.0], [0.0, 1.0, 0.0])),
            (2, plane([10.0, 0.0, 0.0], [1.0, 0.0, 0.0])),
            (3, plane([0.0, 0.0, 0.0], [0.0, 0.0, 1.0])),
            (4, plane([0.0, 0.0, 10.0], [0.0, 0.0, 1.0])),
        ]),
        neighbors: BTreeMap::new(),
    };
    join(
        &mut solid,
        9,
        1,
        Some(line([8.0, 15.0, 0.0], [0.0, 0.0, 1.0])),
    );
    join(
        &mut solid,
        9,
        2,
        Some(line([10.0, 13.0, 0.0], [0.0, 0.0, 1.0])),
    );
    join(&mut solid, 9, 3, None);
    join(&mut solid, 9, 4, None);
    solid
}

/// The top edge along x at y = 15, z = 10, chamfered by `side` down the face
/// y = 15 (face 2) and `top` across the face z = 10 (face 1); caps 3 and 4.
fn chamfered(top: f64, side: f64) -> Solid {
    let (y, z) = (15.0 - top, 10.0 - side);
    let mut solid = Solid {
        surfaces: BTreeMap::from([
            (9, plane([0.0, y, 10.0], [0.0, side, top])),
            (1, plane([0.0, 0.0, 10.0], [0.0, 0.0, 1.0])),
            (2, plane([0.0, 15.0, 0.0], [0.0, 1.0, 0.0])),
            (3, plane([10.0, 0.0, 0.0], [1.0, 0.0, 0.0])),
            (4, plane([-10.0, 0.0, 0.0], [-1.0, 0.0, 0.0])),
        ]),
        neighbors: BTreeMap::new(),
    };
    join(
        &mut solid,
        9,
        1,
        Some(line([0.0, y, 10.0], [1.0, 0.0, 0.0])),
    );
    join(
        &mut solid,
        9,
        2,
        Some(line([0.0, 15.0, z], [1.0, 0.0, 0.0])),
    );
    join(
        &mut solid,
        9,
        3,
        Some(line([10.0, y, 10.0], [0.0, top, -side])),
    );
    join(
        &mut solid,
        9,
        4,
        Some(line([-10.0, y, 10.0], [0.0, top, -side])),
    );
    solid
}

fn faces(solid: &Solid, treatment: Treatment) -> Option<[u32; 2]> {
    supports(solid, 9, treatment).map(|edge| edge.faces)
}

const ROUND: Treatment = Treatment::Round { radius: 2.0 };

#[test]
fn a_round_names_the_two_faces_tangent_to_it() {
    assert_eq!(faces(&rounded(), ROUND), Some([1, 2]));
}

#[test]
fn a_round_with_three_tangent_neighbors_names_no_edge() {
    let mut solid = rounded();
    solid
        .surfaces
        .insert(5, plane([6.0, 0.0, 0.0], [1.0, 0.0, 0.0]));
    join(
        &mut solid,
        9,
        5,
        Some(line([6.0, 13.0, 0.0], [0.0, 0.0, 1.0])),
    );
    assert_eq!(faces(&solid, ROUND), None);
}

#[test]
fn a_round_whose_radius_does_not_fit_names_no_edge() {
    assert_eq!(faces(&rounded(), Treatment::Round { radius: 3.0 }), None);
}

#[test]
fn a_neighbor_that_is_not_a_plane_leaves_the_edge_unread() {
    let mut solid = rounded();
    solid.surfaces.insert(3, Surface::Other);
    assert_eq!(faces(&solid, ROUND), None);
}

#[test]
fn an_equal_chamfer_names_its_two_faces_and_one_distance() {
    let solid = chamfered(1.0, 1.0);
    let stated = Treatment::Chamfer {
        distance: Some(1.0),
    };
    assert_eq!(faces(&solid, stated), Some([1, 2]));
    let edges =
        replaced_edges(&solid, &[9], Treatment::Chamfer { distance: None }).expect("one edge");
    let sized = chamfer_size(&edges, None).expect("size");
    assert!(matches!(sized.size, ChamferSize::Distance(_)));
    assert_eq!(sized.first, [FirstFace::Either]);
}

#[test]
fn an_unequal_chamfer_states_both_setbacks() {
    let solid = chamfered(1.0, 2.0);
    let edges =
        replaced_edges(&solid, &[9], Treatment::Chamfer { distance: None }).expect("one edge");
    assert_eq!(edges.first().map(|edge| edge.faces), Some([1, 2]));
    let sized = chamfer_size(&edges, None).expect("size");
    let ChamferSize::Distances {
        first: Some(Dimension::Literal(first)),
        second: Some(Dimension::Literal(second)),
    } = sized.size
    else {
        panic!("two setbacks");
    };
    assert!((first.get() - 1.0).abs() < LINEAR && (second.get() - 2.0).abs() < LINEAR);
    assert_eq!(sized.first, [FirstFace::One(1)]);
}

fn distances(first: f64, second: f64) -> ChamferPair {
    ChamferPair::Distances(
        [first, second].map(|value| PositiveLength::new(value).expect("distance")),
    )
}

fn distance_angle(distance: f64, degrees: f64) -> ChamferPair {
    ChamferPair::DistanceAngle {
        distance: PositiveLength::new(distance).expect("distance"),
        angle: InteriorAngle::new(degrees.to_radians()).expect("angle"),
    }
}

/// The size of the chamfer with the setbacks `top` on face 1 and `side` on
/// face 2 whose rows store `pair`.
fn sized(top: f64, side: f64, pair: ChamferPair) -> SizedChamfer {
    let edges = replaced_edges(
        &chamfered(top, side),
        &[9],
        Treatment::Chamfer { distance: None },
    )
    .expect("one edge");
    chamfer_size(&edges, Some(pair)).expect("size")
}

/// The stored numbers of a size: the first distance, and the second distance or
/// the angle.
fn numbers(size: &ChamferSize) -> (f64, f64) {
    match size {
        ChamferSize::Distances {
            first: Some(Dimension::Literal(first)),
            second: Some(Dimension::Literal(second)),
        } => (first.get(), second.get()),
        ChamferSize::DistanceAngle {
            distance: Some(Dimension::Literal(distance)),
            angle: Some(Dimension::Literal(angle)),
        } => (distance.get(), angle.get()),
        other => panic!("one size: {other:?}"),
    }
}

#[test]
fn two_stored_distances_keep_their_order_and_name_the_face_of_the_first() {
    // The same volume and area either way: only the faces tell the two apart.
    for (top, side, first, second, face) in [
        (1.0, 2.0, 1.0, 2.0, 1),
        (1.0, 2.0, 2.0, 1.0, 2),
        (2.0, 1.0, 1.0, 2.0, 2),
        (2.0, 1.0, 2.0, 1.0, 1),
    ] {
        let sized = sized(top, side, distances(first, second));
        assert!(sized.stored);
        assert!(matches!(sized.size, ChamferSize::Distances { .. }));
        assert_eq!(numbers(&sized.size), (first, second));
        assert_eq!(sized.first, [FirstFace::One(face)]);
    }
}

#[test]
fn a_stored_distance_and_angle_name_the_face_they_are_measured_from() {
    let other = 2.0 * 30.0_f64.to_radians().tan();
    for (top, side, face) in [(2.0, other, 1), (other, 2.0, 2)] {
        let sized = sized(top, side, distance_angle(2.0, 30.0));
        assert!(sized.stored);
        assert!(matches!(sized.size, ChamferSize::DistanceAngle { .. }));
        assert_eq!(numbers(&sized.size), (2.0, 30.0_f64.to_radians()));
        assert_eq!(sized.first, [FirstFace::One(face)]);
    }
}

#[test]
fn a_stored_pair_that_is_the_same_from_both_faces_names_no_first_face() {
    for pair in [distances(1.0, 1.0), distance_angle(1.0, 45.0)] {
        let sized = sized(1.0, 1.0, pair);
        assert!(sized.stored);
        assert_eq!(sized.first, [FirstFace::Either]);
        assert_eq!(sized.sides(), "");
    }
}

#[test]
fn a_stored_pair_that_the_faces_do_not_show_leaves_the_measured_setbacks() {
    for pair in [
        distances(1.0, 3.0),
        distance_angle(2.0, 30.0),
        // The angle from the other face.
        distance_angle(1.0, 30.0),
    ] {
        let sized = sized(1.0, 2.0, pair);
        assert!(!sized.stored);
        let (first, second) = numbers(&sized.size);
        assert!((first - 1.0).abs() < LINEAR && (second - 2.0).abs() < LINEAR);
        assert_eq!(sized.first, [FirstFace::One(1)]);
    }
}

#[test]
fn a_stated_chamfer_distance_that_does_not_fit_names_no_edge() {
    let stated = Treatment::Chamfer {
        distance: Some(1.5),
    };
    assert_eq!(faces(&chamfered(1.0, 1.0), stated), None);
}

#[test]
fn every_blend_face_names_its_own_edge() {
    let mut solid = rounded();
    solid.surfaces.insert(
        8,
        Surface::Cylinder {
            axis: line([-8.0, 13.0, 0.0], [0.0, 0.0, 1.0]),
            radius: 2.0,
        },
    );
    solid
        .surfaces
        .insert(5, plane([-10.0, 0.0, 0.0], [-1.0, 0.0, 0.0]));
    join(
        &mut solid,
        8,
        1,
        Some(line([-8.0, 15.0, 0.0], [0.0, 0.0, 1.0])),
    );
    join(
        &mut solid,
        8,
        5,
        Some(line([-10.0, 13.0, 0.0], [0.0, 0.0, 1.0])),
    );
    let edges = replaced_edges(&solid, &[8, 9], ROUND).expect("two edges");
    let pairs = edges.iter().map(|edge| edge.faces).collect::<Vec<_>>();
    assert_eq!(pairs, [[1, 5], [1, 2]]);
}

#[test]
fn a_blend_face_that_is_not_in_the_body_leaves_every_edge_unread() {
    assert_eq!(replaced_edges(&rounded(), &[9, 7], ROUND), None);
}

#[test]
fn support_faces_that_still_share_an_edge_name_no_single_edge() {
    let mut solid = rounded();
    join(
        &mut solid,
        1,
        2,
        Some(line([10.0, 15.0, 0.0], [0.0, 0.0, 1.0])),
    );
    assert_eq!(replaced_edges(&solid, &[9], ROUND), None);
}

#[test]
fn a_support_is_refused_where_a_later_feature_touches_it() {
    let precedes = |feature: u32| feature < 10;
    assert!(admitted(1, &[1, 2], 4, [10, 5], precedes, 10));
    assert!(!admitted(1, &[1, 2], 4, [12], precedes, 10));
    assert!(!admitted(1, &[1, 2], 12, [], precedes, 10));
    assert!(!admitted(3, &[1, 2], 4, [], precedes, 10));
}

#[test]
fn caps_are_the_two_planes_across_the_sweep() {
    let solid = rounded();
    let up = [0.0, 0.0, 1.0];
    assert_eq!(caps(&solid, &[1, 2, 4, 3], up), Some([3, 4]));
    assert_eq!(caps(&solid, &[1, 2, 4, 3], [0.0, 0.0, -1.0]), Some([4, 3]));
    assert_eq!(caps(&solid, &[1, 2, 3], up), None);
}

#[test]
fn the_body_states_which_faces_share_which_edges() {
    fn item<T: serde::de::DeserializeOwned>(value: &Value) -> T {
        serde_json::from_str(&value.to_string()).expect("topology record")
    }
    let mut geometry = Topology::default();
    for face in [1, 2] {
        geometry.surfaces.push(item(&json!({
            "id": format!("creo:visibgeom:surface#{face}"),
            "geometry": {"kind": "solved", "value": {"kind": "plane",
                "origin": {"x": 0.0, "y": 0.0, "z": 0.0},
                "normal": {"x": 1.0, "y": 0.0, "z": 0.0},
                "u_axis": {"x": 0.0, "y": 1.0, "z": 0.0}}},
        })));
        geometry.faces.push(item(&json!({
            "id": format!("creo:visibgeom:face#{face}"),
            "surface": format!("creo:visibgeom:surface#{face}"),
            "shell": "creo:visibgeom:shell#1",
            "sense": "forward",
            "loops": {"kind": "classified", "outer": format!("creo:visibgeom:loop#{face}"), "inner": []},
        })));
        geometry.loops.push(item(&json!({
            "id": format!("creo:visibgeom:loop#{face}"),
            "face": format!("creo:visibgeom:face#{face}"),
            "boundary": {"kind": "ring", "vertex_uses": [],
                "coedges": [format!("creo:visibgeom:coedge#3:{face}")]},
        })));
        geometry.coedges.push(item(&json!({
            "id": format!("creo:visibgeom:coedge#3:{face}"),
            "edge": "creo:visibgeom:edge#3",
            "owner_loop": format!("creo:visibgeom:loop#{face}"),
            "radial_next": format!("creo:visibgeom:coedge#3:{}", 3 - face),
            "sense": "forward",
            "pcurves": [],
        })));
    }
    geometry.curves.push(item(&json!({
        "id": "creo:visibgeom:curve#3",
        "geometry": {"kind": "solved", "value": {"kind": "line",
            "origin": {"x": 0.0, "y": 0.0, "z": 0.0},
            "direction": {"x": 0.0, "y": 0.0, "z": 1.0}}},
    })));
    geometry.edges.push(item(&json!({
        "id": "creo:visibgeom:edge#3",
        "carrier": {"curve": "creo:visibgeom:curve#3", "param_range": [0.0, 1.0]},
    })));
    let solid = solid(&geometry);
    let shared = solid
        .neighbors
        .get(&1)
        .and_then(|beside| beside.get(&2))
        .expect("faces share the edge");
    assert!(matches!(shared.as_slice(), [Some(_)]));
    assert_eq!(solid.surfaces.len(), 2);
}

#[test]
fn a_face_in_several_regions_is_one_face_of_the_body() {
    let mut geometry = topology(&rounded());
    let region = "creo:visibgeom:face#3:region:1";
    for face in &mut geometry.faces {
        if face.id.as_str() == "creo:visibgeom:face#3" {
            face.id = serde_json::from_str(&json!(region).to_string()).expect("face id");
        }
    }
    for item in &mut geometry.loops {
        if item.face.as_str() == "creo:visibgeom:face#3" {
            item.face = serde_json::from_str(&json!(region).to_string()).expect("face id");
        }
    }
    let solid = solid(&geometry);
    assert!(solid.surfaces.contains_key(&3));
    assert!(solid
        .neighbors
        .get(&9)
        .is_some_and(|beside| beside.contains_key(&3)));
}

/// The contours that blend 50 changes on `surface_id`.
fn change(surface_id: u32, removed: &[&[u32]], inserted: &[&[u32]]) -> FaceContours {
    let owned = |contours: &[&[u32]]| contours.iter().map(|edges| edges.to_vec()).collect();
    FaceContours {
        feature_id: 50,
        surface_id,
        removed: owned(removed),
        inserted: owned(inserted),
    }
}

/// The contours that a blend of the edge 12 between faces 1 and 2 changes. The
/// edge ends on faces 3 and 4, and face 9 takes its place. The edges from 113
/// on are what is left of the edges 13 to 24.
fn corner() -> Vec<FaceContours> {
    vec![
        change(1, &[&[12, 13, 14]], &[&[19, 113, 114]]),
        change(2, &[&[12, 23, 24]], &[&[29, 123, 124]]),
        change(3, &[&[13, 23]], &[&[39, 113, 123]]),
        change(4, &[&[14, 24]], &[&[49, 114, 124]]),
    ]
}

fn taken_edges(changes: &[FaceContours]) -> Option<Taken> {
    taken(&changes.iter().collect::<Vec<_>>())
}

#[test]
fn the_contours_state_the_edge_a_blend_took_and_not_the_edges_it_trimmed() {
    assert_eq!(
        taken_edges(&corner()),
        Some(Taken::from([(
            [1, 2],
            BTreeMap::from([(12, BTreeSet::from([3, 4]))])
        )]))
    );
}

#[test]
fn a_face_with_two_contour_records_states_no_taken_edge() {
    let mut changes = corner();
    changes.push(change(2, &[&[12]], &[&[29]]));
    assert_eq!(taken_edges(&changes), None);
}

/// The affected-edge list of [`corner`].
const TRIMMED: [u32; 4] = [13, 14, 23, 24];

#[test]
fn the_affected_edges_are_those_the_blend_trimmed_and_not_the_one_it_took() {
    let changes = corner();
    let changes = changes.iter().collect::<Vec<_>>();
    let against = |affected: &[u32]| {
        contradicted(&changes, &taken(&changes).expect("taken edges"), affected)
            .into_iter()
            .collect::<Vec<_>>()
    };
    assert!(against(&TRIMMED).is_empty());
    // The taken edge, an edge of no removed contour, and a missing edge.
    assert_eq!(against(&[12, 13, 14, 23, 24]), [12]);
    assert_eq!(against(&[13, 14, 23, 24, 99]), [99]);
    assert_eq!(against(&[13, 14, 23]), [24]);
}

#[test]
fn an_affected_edge_that_keeps_its_identifier_is_no_contradiction() {
    // Edge 31 stays in both contours of face 1, and is affected or not.
    let mut changes = corner();
    changes[0] = change(1, &[&[12, 13, 14, 31]], &[&[19, 113, 114, 31]]);
    let changes = changes.iter().collect::<Vec<_>>();
    let taken = taken(&changes).expect("taken edges");
    assert!(contradicted(&changes, &taken, &TRIMMED).is_empty());
    assert!(contradicted(&changes, &taken, &[13, 14, 23, 24, 31]).is_empty());
}

#[test]
fn lists_that_contradict_each_other_are_noted() {
    let record = FeatureRecord::new(
        FeatureId::mint("creo:model:feature#50").expect("feature id"),
        stored_blend(SchemaClass::Round, &[RADIUS_2]),
    );
    let mut scan = crate::test_support::empty_container_scan();
    scan.features.face_contours = corner();
    assert!(contradiction(&scan, &record).is_none());
    let list = |edge_ids: &[u32]| FeatureReplayAffectedIds {
        feature_id: 50,
        geometry_ids: vec![1, 2, 3, 4],
        edge_ids: edge_ids.to_vec(),
        geometry_extent: ReplayExtentSource::Explicit,
        edge_extent: ReplayExtentSource::Explicit,
        offset: 0,
    };
    scan.features.replay_affected_ids = vec![list(&TRIMMED)];
    assert!(contradiction(&scan, &record).is_none());
    scan.features.replay_affected_ids = vec![list(&[12, 13, 14, 23, 24])];
    let note = contradiction(&scan, &record).expect("a contradiction");
    assert_eq!(
        note.code,
        crate::loss::CreoLossCode::FeatureBlendEdgesContradicted.kind()
    );
    assert!(
        note.message.contains("stored edges 12;"),
        "{}",
        note.message
    );
}

fn one_taken_edge() -> Taken {
    Taken::from([([1, 2], BTreeMap::from([(12, BTreeSet::from([3, 4]))]))])
}

#[test]
fn a_taken_edge_that_the_blend_face_fits_is_the_selection() {
    // A curved face at the end of the edge does not decide the supports.
    let mut curved_end = rounded();
    curved_end.surfaces.insert(3, Surface::Other);
    let distance = Treatment::Chamfer {
        distance: Some(1.0),
    };
    for (solid, treatment) in [
        (rounded(), ROUND),
        (curved_end, ROUND),
        (chamfered(1.0, 1.0), distance),
    ] {
        let (edges, picks) =
            stored_edges(&solid, &[9], treatment, &one_taken_edge()).expect("one edge");
        assert_eq!(edges.len(), 1);
        assert_eq!(edges[0].faces, [1, 2]);
        assert_eq!(
            picks,
            [Pick {
                faces: [1, 2],
                ends: BTreeSet::new(),
            }]
        );
    }
}

#[test]
fn taken_edges_that_do_not_match_the_blend_faces_are_unread() {
    let with = |pair: [u32; 2]| {
        let mut taken = one_taken_edge();
        taken.insert(pair, BTreeMap::from([(12, BTreeSet::new())]));
        taken
    };
    let mut no_support = rounded();
    no_support.surfaces.remove(&2);
    let mut curved_support = rounded();
    curved_support.surfaces.insert(2, Surface::Other);
    let mut joined = rounded();
    join(
        &mut joined,
        1,
        2,
        Some(line([10.0, 15.0, 0.0], [0.0, 0.0, 1.0])),
    );
    let one = one_taken_edge;
    for (case, solid, made, treatment, taken) in [
        ("no edge is taken", rounded(), &[9][..], ROUND, Taken::new()),
        (
            "no taken edge has both supports beside the blend face",
            rounded(),
            &[9][..],
            ROUND,
            Taken::from([([1, 5], BTreeMap::from([(12, BTreeSet::new())]))]),
        ),
        (
            "two pairs are beside the blend face",
            rounded(),
            &[9][..],
            ROUND,
            with([1, 3]),
        ),
        (
            "a taken edge has no blend face",
            rounded(),
            &[9][..],
            ROUND,
            with([5, 6]),
        ),
        (
            "a blend face is not in the body",
            rounded(),
            &[9, 7][..],
            ROUND,
            one(),
        ),
        (
            "a support face is missing",
            no_support,
            &[9][..],
            ROUND,
            one(),
        ),
        (
            "a support face is not a plane",
            curved_support,
            &[9][..],
            ROUND,
            one(),
        ),
        (
            "the supports still share an edge",
            joined,
            &[9][..],
            ROUND,
            one(),
        ),
        (
            "the radius does not fit",
            rounded(),
            &[9][..],
            Treatment::Round { radius: 3.0 },
            one(),
        ),
        (
            "the setback does not fit",
            chamfered(1.0, 1.0),
            &[9][..],
            Treatment::Chamfer {
                distance: Some(1.5),
            },
            one(),
        ),
        (
            "the supports are not tangent to the blend face",
            rounded(),
            &[9][..],
            ROUND,
            Taken::from([([1, 3], BTreeMap::from([(12, BTreeSet::new())]))]),
        ),
    ] {
        assert!(
            stored_edges(&solid, made, treatment, &taken).is_none(),
            "{case}"
        );
    }
}

/// `rounded()` with a second blend face 8 on the same two walls, between caps
/// 5 and 6.
fn rounded_twice() -> Solid {
    let mut solid = rounded();
    solid.surfaces.extend([
        (
            8,
            Surface::Cylinder {
                axis: line([8.0, 13.0, 20.0], [0.0, 0.0, 1.0]),
                radius: 2.0,
            },
        ),
        (5, plane([0.0, 0.0, 20.0], [0.0, 0.0, 1.0])),
        (6, plane([0.0, 0.0, 30.0], [0.0, 0.0, 1.0])),
    ]);
    for (wall, start) in [(1, [8.0, 15.0, 20.0]), (2, [10.0, 13.0, 20.0])] {
        join(&mut solid, 8, wall, Some(line(start, [0.0, 0.0, 1.0])));
    }
    join(&mut solid, 8, 5, None);
    join(&mut solid, 8, 6, None);
    solid
}

#[test]
fn two_edges_between_the_same_faces_are_told_apart_by_their_ends() {
    let solid = rounded_twice();
    let taken = |ends: [&[u32]; 2]| {
        let ends = ends.map(|faces| faces.iter().copied().collect::<BTreeSet<_>>());
        Taken::from([([1, 2], [12, 13].into_iter().zip(ends).collect())])
    };
    let (edges, picks) =
        stored_edges(&solid, &[8, 9], ROUND, &taken([&[3, 4], &[5, 6]])).expect("two edges");
    assert_eq!(edges.len(), 2);
    assert_eq!(
        picks,
        [[3, 4], [5, 6]].map(|ends| Pick {
            faces: [1, 2],
            ends: BTreeSet::from(ends),
        })
    );
    // The same ends, one end, and one blend face for the two edges.
    assert_eq!(
        stored_edges(&solid, &[8, 9], ROUND, &taken([&[3, 4], &[3, 4]])),
        None
    );
    assert_eq!(
        stored_edges(&solid, &[8, 9], ROUND, &taken([&[3, 4], &[5]])),
        None
    );
    assert_eq!(
        stored_edges(&solid, &[9], ROUND, &taken([&[3, 4], &[5, 6]])),
        None
    );
}

#[test]
fn an_only_cap_is_the_end_of_the_sweep_it_stands_at() {
    let solid = rounded();
    let up = [0.0, 0.0, 1.0];
    let cap = |face, z, depth| lone_cap(&solid, face, [3.0, 4.0, z], up, depth);
    assert_eq!(cap(4, 0.0, 10.0), Some(GenerationRole::End));
    assert_eq!(cap(4, 10.0, 10.0), Some(GenerationRole::Start));
    assert_eq!(cap(4, 0.0, 20.0), None);
    // A wall, and a face that is not in the body.
    assert_eq!(cap(1, 0.0, 10.0), None);
    assert_eq!(cap(7, 0.0, 10.0), None);
}

/// The faces and edges of `solid`, whose planes and cylinder axes it states.
fn topology(solid: &Solid) -> Topology {
    fn item<T: serde::de::DeserializeOwned>(value: &Value) -> T {
        serde_json::from_str(&value.to_string()).expect("topology record")
    }
    let xyz = |[x, y, z]: [f64; 3]| json!({"x": x, "y": y, "z": z});
    let across = |axis: [f64; 3]| {
        let other = if axis[0].abs() < 0.9 {
            [1.0, 0.0, 0.0]
        } else {
            [0.0, 1.0, 0.0]
        };
        normalize(cross(axis, other)).expect("direction across the axis")
    };
    let mut geometry = Topology::default();
    let mut edges = BTreeMap::new();
    for (&face, surface) in &solid.surfaces {
        let value = match *surface {
            Surface::Plane(plane) => json!({"kind": "plane", "origin": xyz(plane.origin),
                "normal": xyz(plane.normal), "u_axis": xyz(across(plane.normal))}),
            Surface::Cylinder { axis, radius } => json!({"kind": "cylinder",
                "origin": xyz(axis.origin), "axis": xyz(axis.direction),
                "ref_direction": xyz(across(axis.direction)), "radius": radius}),
            Surface::Other => panic!("no carrier for this face"),
        };
        geometry.surfaces.push(item(&json!({
            "id": format!("creo:visibgeom:surface#{face}"),
            "geometry": {"kind": "solved", "value": value},
        })));
        let mut coedges = Vec::new();
        for (&other, shared) in solid.neighbors.get(&face).into_iter().flatten() {
            let edge = face.min(other) * 100 + face.max(other);
            coedges.push(format!("creo:visibgeom:coedge#{edge}:{face}"));
            edges.insert(edge, (face.min(other), face.max(other), shared[0]));
        }
        geometry.faces.push(item(&json!({
            "id": format!("creo:visibgeom:face#{face}"),
            "surface": format!("creo:visibgeom:surface#{face}"),
            "shell": "creo:visibgeom:shell#1",
            "sense": "forward",
            "loops": {"kind": "classified",
                "outer": format!("creo:visibgeom:loop#{face}"), "inner": []},
        })));
        geometry.loops.push(item(&json!({
            "id": format!("creo:visibgeom:loop#{face}"),
            "face": format!("creo:visibgeom:face#{face}"),
            "boundary": {"kind": "ring", "vertex_uses": [], "coedges": coedges},
        })));
    }
    for (edge, (first, second, carrier)) in edges {
        for (face, other) in [(first, second), (second, first)] {
            geometry.coedges.push(item(&json!({
                "id": format!("creo:visibgeom:coedge#{edge}:{face}"),
                "edge": format!("creo:visibgeom:edge#{edge}"),
                "owner_loop": format!("creo:visibgeom:loop#{face}"),
                "radial_next": format!("creo:visibgeom:coedge#{edge}:{other}"),
                "sense": "forward",
                "pcurves": [],
            })));
        }
        let line = carrier.unwrap_or(Line {
            origin: [0.0; 3],
            direction: [0.0, 0.0, 1.0],
        });
        geometry.curves.push(item(&json!({
            "id": format!("creo:visibgeom:curve#{edge}"),
            "geometry": {"kind": "solved", "value": {"kind": "line",
                "origin": xyz(line.origin), "direction": xyz(line.direction)}},
        })));
        geometry.edges.push(item(&json!({
            "id": format!("creo:visibgeom:edge#{edge}"),
            "carrier": {"curve": format!("creo:visibgeom:curve#{edge}"),
                "param_range": [0.0, 1.0]},
        })));
    }
    geometry
}

/// The design of extrusion 10, which made faces 1 to 4 of `solid`, and blend
/// 50, which made face 9 and lists `listed`; and the losses of its projection.
fn decoded(solid: &Solid, blend: Operation, listed: &[u32]) -> (CadIr, Vec<LossNote>) {
    decoded_with_contours(solid, blend, listed, Vec::new())
}

/// [`decoded`] where blend 50 stores the contour changes `contours`.
fn decoded_with_contours(
    solid: &Solid,
    blend: Operation,
    listed: &[u32],
    contours: Vec<FaceContours>,
) -> (CadIr, Vec<LossNote>) {
    decoded_with_lists(solid, blend, listed, contours, Vec::new())
}

/// [`decoded`] where blend 50 stores `contours` and the edge references
/// `edge_refs`.
fn decoded_with_lists(
    solid: &Solid,
    blend: Operation,
    listed: &[u32],
    contours: Vec<FaceContours>,
    edge_refs: Vec<FeatureEdgeRefs>,
) -> (CadIr, Vec<LossNote>) {
    decoded_with_wall_of(solid, blend, listed, contours, edge_refs, 10)
}

/// [`decoded_with_lists`] where feature `wall_maker` made the second wall, face
/// 2. Features 10, 50 and 60 follow each other.
fn decoded_with_wall_of(
    solid: &Solid,
    blend: Operation,
    listed: &[u32],
    contours: Vec<FaceContours>,
    edge_refs: Vec<FeatureEdgeRefs>,
    wall_maker: u32,
) -> (CadIr, Vec<LossNote>) {
    let feature =
        |key: u32| FeatureId::mint(format!("creo:model:feature#{key}")).expect("feature id");
    let sketch = SketchId::mint("creo:model:sketch#10").expect("sketch id");
    let curve = |source| sketch_entity_id(&sketch, source).expect("sketch entity id");
    let section = section(
        &sketch,
        [21, 22]
            .map(|source| {
                let line = SectionGeometry::line(
                    Point2::new(0.0, f64::from(source)),
                    Point2::new(1.0, f64::from(source)),
                )
                .expect("line");
                entity(&curve(source), line)
            })
            .to_vec(),
        Vec::new(),
    );
    let extrude = Operation::Extrude(Extrude {
        measured_from_section: true,
        profile: Profile::Sketch(sketch.clone()),
        travel: Travel::new([0.0, 0.0, 1.0]),
        extent: Some(ExtrudeExtent::OneSided(
            NonZeroLength::new(10.0).expect("depth"),
        )),
        effect: Effect::Join,
        solid: Some(true),
    });
    let mut carriers = SourceUnitCarriers::default();
    for record in [
        FeatureRecord::new(feature(10), extrude),
        FeatureRecord::new(feature(50), blend),
        FeatureRecord::new(
            feature(60),
            Operation::Native {
                kind: "Later Feature".to_owned(),
            },
        ),
    ] {
        carriers.admit_feature(record).expect("feature");
    }
    carriers.admit_section(section);

    let mut scan = crate::test_support::empty_container_scan();
    scan.surfaces.rows = [(1, 10), (2, wall_maker), (3, 10), (4, 10), (9, 50)]
        .map(|(id, feature_id)| crate::surface::SurfaceRow {
            id,
            kind: crate::surface::SurfaceKind::Plane,
            feature_id,
            reversed: false,
            boundary_type: crate::surface::BoundaryType::Code00,
            next_surface: 0,
            offset: 0,
        })
        .to_vec();
    let side = |entity_id, source| FeatureEntityTableEntry {
        entity_id,
        payload: EntryPayload::Source {
            entity: Some(source),
        },
        prefixed: false,
        offset: 0,
        end_offset: 1,
    };
    scan.features.entity_tables = vec![FeatureEntityTable::new(
        10,
        29,
        vec![side(1, 21), side(2, 22)],
        &BTreeSet::from([1, 2]),
        0,
    )];
    scan.features.affected_ids = vec![FeatureAffectedIds {
        feature_id: 50,
        kind: AffectedIdKind::Geometry,
        ids: listed.to_vec(),
        offset: 0,
    }];
    scan.features.face_contours = contours;
    scan.features.edge_refs = edge_refs;

    let mut ir = CadIr::empty();
    ir.geometry = topology(solid);
    let definition = crate::decode::with_service_context(|ctx| {
        root_definition(ctx, &mut ir, ProductDefinitionKind::Part)
    })
    .expect("root definition");
    let mut losses = Vec::new();
    crate::decode::with_service_context(|ctx| {
        project(ctx, &scan, &carriers, &mut ir, &definition, &mut losses)
    })
    .expect("projection");
    (ir, losses)
}

/// The note that a blend's edges are inferred.
fn inferred(losses: &[LossNote]) -> Option<&str> {
    let kind = crate::loss::CreoLossCode::FeatureBlendEdgeInferred.kind();
    losses
        .iter()
        .find(|loss| loss.code == kind)
        .map(|loss| loss.message.as_str())
}

#[test]
fn a_decoded_round_names_its_edge_only_where_every_listed_face_borders_it() {
    let round = || {
        Operation::Round(Round {
            edges: Operand::Unread,
            radius: PositiveLength::new(2.0),
        })
    };
    let (ir, losses) = decoded(&rounded(), round(), &[1, 2, 3, 4]);
    assert!(inferred(&losses).is_some());
    let blend = ir
        .design
        .features
        .iter()
        .find(|feature| feature.id.as_str() == "creo:model:feature#50")
        .expect("blend feature");
    let wire = serde_json::to_string(&blend.definition.operation).expect("operation");
    assert!(wire.contains("creo:featdefs:sketch_entity#10:21"), "{wire}");
    assert!(wire.contains("creo:featdefs:sketch_entity#10:22"), "{wire}");

    // Face 7 is listed and borders no blend face that is left.
    let (_, losses) = decoded(&rounded(), round(), &[1, 2, 3, 4, 7]);
    assert_eq!(inferred(&losses), None);
}

/// The operation of blend 50 that a file states with these `dim_array`
/// elements after its prototype, the radius 3 of another feature.
fn stored_blend(class: SchemaClass, elements: &[&[u8]]) -> Operation {
    const PROTOTYPE: &[u8] =
        b"\xe3\xe0\x01type\0\x08\xe0\x01dim_type\0\x03\xe0\x01feat_id\0\x11\xe0\x01attr_arr\0\xf8\0\xe0\0dim_dat_ptr\0\xe3\xe0\x02value\0\x2f\x08\0";
    let mut slots = vec![DimSlot::Prototype(PROTOTYPE)];
    slots.extend(elements.iter().map(|element| DimSlot::Later(element)));
    let (array, _) = dim_array(b"", &slots);
    let scan = crate::container::scan_bytes_ok(crate::test_support::build_prt(
        "c",
        &[("FullMData", array)],
    ));
    assert_eq!(scan.features.dimensions.len(), slots.len());
    blend_of(&scan, class)
}

/// The operation of blend 50 of `scan`.
fn blend_of(scan: &crate::container::ContainerScan, class: SchemaClass) -> Operation {
    crate::decode::with_service_context(|ctx| {
        schema_operation(
            ctx,
            scan,
            &CadIr::empty(),
            &SourceUnitCarriers::default(),
            50,
            Some(class),
            "",
        )
    })
    .expect("operation")
}

/// The wire form of blend 50, decoded with `solid` as the finished body, and
/// the note on its edge.
fn stated(solid: &Solid, blend: Operation) -> (Value, String) {
    let (ir, losses) = decoded(solid, blend, &[1, 2, 3, 4]);
    let note = inferred(&losses).expect("inferred edge").to_owned();
    (blend_wire(&ir), note)
}

/// The wire form of blend 50.
fn blend_wire(ir: &CadIr) -> Value {
    let feature = ir
        .design
        .features
        .iter()
        .find(|feature| feature.id.as_str() == "creo:model:feature#50")
        .expect("blend feature");
    let wire = serde_json::to_string(&feature.definition.operation).expect("operation");
    serde_json::from_str(&wire).expect("wire form")
}

/// Asserts that the set selects the one edge between the walls of section
/// entities 21 and 22 of extrusion 10.
fn assert_edge_between_the_walls(set: &Value) {
    let picks = set["edges"]["picks"]["value"].as_array().expect("picks");
    assert_eq!(picks.len(), 1);
    assert_eq!(set["edges"]["at"]["kind"], "input");
    assert_eq!(picks[0]["target"]["value"]["kind"], "bounded");
    let faces = picks[0]["target"]["value"]["value"]["faces"]
        .as_array()
        .expect("faces");
    let walls = faces
        .iter()
        .map(|face| {
            let face = &face["value"];
            assert_eq!(face["feature"], "creo:model:feature#10");
            assert_eq!(face["role"]["kind"], "side");
            face["generator"]["value"].as_str().expect("section entity")
        })
        .collect::<BTreeSet<_>>();
    assert_eq!(
        walls,
        BTreeSet::from([
            "creo:featdefs:sketch_entity#10:21",
            "creo:featdefs:sketch_entity#10:22",
        ])
    );
}

/// A bare `dim_array` element of feature 50.
const RADIUS_2: &[u8] = b"\xe3\x08\x03\x32\xe3\x2f\0\0";
const DISTANCE_1: &[u8] = b"\xe3\x08\x09\x32\xe3\x0f";
const DISTANCE_2: &[u8] = b"\xe3\x08\x09\x32\xe3\x2f\0\0";
const ANGLE_30: &[u8] = b"\xe3\x08\x15\x32\xe3\x2f\x3e\0";

#[test]
fn a_round_goes_from_its_stored_radius_to_a_stated_step() {
    let blend = stored_blend(SchemaClass::Round, &[RADIUS_2]);
    let (wire, _) = stated(&rounded(), blend);
    assert_eq!(wire["kind"], "fillet");
    let set = &wire["value"]["sets"][0];
    assert_eq!(set["section"]["size"]["kind"], "radius");
    assert_eq!(set["section"]["size"]["value"]["value"], 2.0);
    assert_edge_between_the_walls(set);
}

#[test]
fn a_chamfer_goes_from_its_stored_values_to_a_stated_step() {
    let other = 2.0 * 30.0_f64.to_radians().tan();
    for (elements, top, side, size, face) in [
        (
            &[DISTANCE_1][..],
            1.0,
            1.0,
            json!({"kind": "distance", "value": {"kind": "literal", "value": 1.0}}),
            None,
        ),
        (
            &[DISTANCE_1, DISTANCE_2][..],
            1.0,
            2.0,
            json!({"kind": "distances", "value": {
                "first": {"kind": "literal", "value": 1.0},
                "second": {"kind": "literal", "value": 2.0}}}),
            Some(1),
        ),
        (
            &[DISTANCE_1, DISTANCE_2][..],
            2.0,
            1.0,
            json!({"kind": "distances", "value": {
                "first": {"kind": "literal", "value": 1.0},
                "second": {"kind": "literal", "value": 2.0}}}),
            Some(2),
        ),
        (
            &[DISTANCE_2, ANGLE_30][..],
            2.0,
            other,
            json!({"kind": "distance_angle", "value": {
                "distance": {"kind": "literal", "value": 2.0},
                "angle": {"kind": "literal", "value": 30.0_f64.to_radians()}}}),
            Some(1),
        ),
        (
            &[DISTANCE_2, ANGLE_30][..],
            other,
            2.0,
            json!({"kind": "distance_angle", "value": {
                "distance": {"kind": "literal", "value": 2.0},
                "angle": {"kind": "literal", "value": 30.0_f64.to_radians()}}}),
            Some(2),
        ),
    ] {
        let blend = stored_blend(SchemaClass::Chamfer, elements);
        let (wire, note) = stated(&chamfered(top, side), blend);
        assert_eq!(wire["kind"], "chamfer");
        let set = &wire["value"]["sets"][0];
        assert_eq!(set["size"], size);
        assert_edge_between_the_walls(set);
        match face {
            Some(face) => assert!(
                note.ends_with(&format!("creo:visibgeom:face#{face}")),
                "{note}"
            ),
            None => assert!(!note.contains(FACE), "{note}"),
        }
    }
}

#[test]
fn a_chamfer_with_no_stored_pair_states_its_setbacks_and_the_face_of_the_smaller() {
    let chamfer = || {
        Operation::Chamfer(Chamfer {
            edges: Operand::Unread,
            distance: None,
            distance_from_dimension: false,
            pair: None,
        })
    };
    for (top, side, unequal) in [(1.0, 2.0, true), (1.0, 1.0, false)] {
        let (_, note) = stated(&chamfered(top, side), chamfer());
        assert_eq!(note.contains("the smaller first"), unequal, "{note}");
        assert_eq!(note.contains("creo:visibgeom:face#1"), unequal, "{note}");
    }
}

#[test]
fn a_stored_edge_is_stated_without_an_inferred_edge_note() {
    let round = || stored_blend(SchemaClass::Round, &[RADIUS_2]);
    // Face 7 is beside no blend face, so the body alone settles no edge.
    let listed = [1, 2, 3, 4, 7];
    let (_, losses) = decoded(&rounded(), round(), &listed);
    assert_eq!(inferred(&losses), None);

    let (ir, losses) = decoded_with_contours(&rounded(), round(), &listed, corner());
    assert_eq!(inferred(&losses), None);
    assert_edge_between_the_walls(&blend_wire(&ir)["value"]["sets"][0]);
}

#[test]
fn contours_that_contradict_the_body_leave_the_edge_inferred() {
    let contours = vec![change(1, &[&[13]], &[&[19]]), change(3, &[&[13]], &[&[39]])];
    let (ir, losses) = decoded_with_contours(
        &rounded(),
        stored_blend(SchemaClass::Round, &[RADIUS_2]),
        &[1, 2, 3, 4],
        contours,
    );
    let note = inferred(&losses).expect("inferred edge");
    assert!(note.starts_with("Each blended edge is inferred"), "{note}");
    assert_edge_between_the_walls(&blend_wire(&ir)["value"]["sets"][0]);
}

#[test]
fn a_stored_chamfer_edge_notes_only_the_size_read_from_the_body() {
    let chamfer = Operation::Chamfer(Chamfer {
        edges: Operand::Unread,
        distance: None,
        distance_from_dimension: false,
        pair: None,
    });
    let (ir, losses) =
        decoded_with_contours(&chamfered(1.0, 1.0), chamfer, &[1, 2, 3, 4], corner());
    let note = inferred(&losses).expect("measured size");
    assert!(note.starts_with("The chamfer setbacks are read"), "{note}");
    let wire = blend_wire(&ir);
    let set = &wire["value"]["sets"][0];
    assert_eq!(set["size"]["kind"], "distance");
    assert_edge_between_the_walls(set);
}

#[test]
fn a_stored_chamfer_distance_is_stated_where_the_body_agrees_with_it() {
    let (ir, losses) = decoded_with_contours(
        &chamfered(2.0 - 4e-14, 2.0 - 4e-14),
        stored_blend(SchemaClass::Chamfer, &[DISTANCE_2]),
        &[1, 2, 3, 4],
        corner(),
    );
    let wire = blend_wire(&ir);
    let set = &wire["value"]["sets"][0];
    assert_eq!(set["size"]["kind"], "distance");
    assert_eq!(set["size"]["value"]["value"].as_f64(), Some(2.0));
    assert_edge_between_the_walls(set);
    assert_eq!(inferred(&losses), None);
    let assumed = crate::loss::CreoLossCode::FeatureChamferDistanceAssumed;
    assert_eq!(notes_of(&losses, assumed).len(), 1);
}

#[test]
fn a_stored_chamfer_distance_that_the_body_contradicts_gives_way_to_the_setbacks() {
    let chamfer = || stored_blend(SchemaClass::Chamfer, &[DISTANCE_2]);
    let solid = chamfered(1.0, 1.0);
    let listed = [1, 2, 3, 4];
    let (ir, losses) = decoded_with_contours(&solid, chamfer(), &listed, corner());
    let wire = blend_wire(&ir);
    let set = &wire["value"]["sets"][0];
    assert_eq!(set["size"]["kind"], "distance");
    let size = set["size"]["value"]["value"].as_f64().expect("setback");
    assert!((size - 1.0).abs() < LINEAR);
    assert_edge_between_the_walls(set);
    let notes = notes_of(
        &losses,
        crate::loss::CreoLossCode::FeatureBlendEdgeInferred,
    );
    assert_eq!(notes.len(), 2);
    assert!(
        notes[0].starts_with("The stored distance of a chamfer contradicts"),
        "{}",
        notes[0]
    );
    assert!(
        notes[1].starts_with("The chamfer setbacks are read"),
        "{}",
        notes[1]
    );
    let assumed = crate::loss::CreoLossCode::FeatureChamferDistanceAssumed;
    assert!(notes_of(&losses, assumed).is_empty());

    // Without stored edges, the contradicted distance names no edge.
    let (ir, losses) = decoded(&solid, chamfer(), &listed);
    let set = &blend_wire(&ir)["value"]["sets"][0];
    assert_eq!(set["edges"]["picks"]["kind"], "unread");
    assert_eq!(set["size"]["value"]["value"].as_f64(), Some(2.0));
    assert_eq!(inferred(&losses), None);
}

/// The `AllFeatur` rows of a cut that carries the labels, and of blend 50 of
/// schema class `schema` with the edge references `given` and the contour
/// changes `contours`. Each identifier takes one byte.
fn blend_rows(schema: u8, given: &[u8], contours: &[FaceContours]) -> Vec<u8> {
    const ENVELOPE: &[u8] = b"\x01\0\x18\x2f\x08\0\x18\x0f";
    let byte = |value: usize| u8::try_from(value).expect("one byte");
    let id = |value: u32| u8::try_from(value).expect("one byte");
    let array = |class: u8, contours: &[Vec<u32>]| {
        let mut bytes = vec![
            0xf8,
            byte(contours.len()),
            0xf7,
            class,
            0xfb,
            0xe2,
            0xf7,
            0x15,
        ];
        for edges in contours {
            bytes.extend([0xf8, byte(edges.len())]);
            bytes.extend(edges.iter().copied().map(id));
            bytes.push(id(edges[0]));
            bytes.extend_from_slice(ENVELOPE);
        }
        bytes
    };
    let mut rows = b"\x03\xeb\x04\xe3\xf6\x83\x94\xe1\xe0\0contours\0\xf2\xf8\x01\xf7\x10\xfb\xe2\xf7\x11\xe0\0removed\0\xf8\x01\xf7\x12\xfb\xe2\xe0\0inserted\0\xf2\xf8\x01\xf7\x14\xfb\xe2".to_vec();
    rows.extend_from_slice(
        b"\xe3\xf7\x33\xe3\xe0\0edge_refs\0\xf8\x01\xf7\x36\xfb\xe2\xf7\x35\x07\x01\xe1\xe3",
    );
    rows.extend([50, 0xeb, 0x04, 0xe3, 0xf6, 0x83, schema, 0xe1]);
    if !contours.is_empty() {
        rows.extend([
            0xe3,
            1,
            0xf8,
            byte(contours.len()),
            0xf7,
            0x10,
            0xfb,
            0xe2,
            0xf7,
            0x11,
        ]);
        for (index, change) in contours.iter().enumerate() {
            if index > 0 {
                rows.extend_from_slice(b"\xf3\xf7\x10\xe2");
            }
            rows.extend([id(change.surface_id), id(change.surface_id)]);
            rows.extend(array(0x12, &change.removed));
            rows.extend_from_slice(b"\xf2\xf7\x14");
            rows.extend(array(0x14, &change.inserted));
        }
    }
    rows.extend_from_slice(b"\xf1\xe1\xf5\x96\x92\0\xe3\xe3");
    rows.extend([0xf8, byte(given.len()), 0xf7, 0x36, 0xfb, 0xe2, 0xf7, 0x35]);
    for (index, &edge) in given.iter().enumerate() {
        match index {
            0 => {}
            1 => rows.extend_from_slice(b"\xf1\xf7\x36\xe2"),
            _ => rows.push(0xe2),
        }
        rows.extend([edge, 1]);
    }
    if given.len() > 1 {
        rows.extend_from_slice(b"\xf3\xf7\x37");
    }
    rows.extend_from_slice(b"\xe1\xe1\xe1\0\xe3");
    rows
}

const ROUND_CLASS: u8 = 0x91;
const CHAMFER_CLASS: u8 = 0x92;

/// [`decoded`] where the bytes of blend 50 hold the edge references `given` and
/// the contour changes `contours`.
fn decoded_from_bytes(
    solid: &Solid,
    blend: Operation,
    listed: &[u32],
    given: &[u8],
    contours: &[FaceContours],
) -> (CadIr, Vec<LossNote>) {
    let (schema, name) = match blend {
        Operation::Chamfer(_) => (CHAMFER_CLASS, &b"Chamfer id 50\0"[..]),
        _ => (ROUND_CLASS, &b"Round id 50\0"[..]),
    };
    let mut scan = crate::container::scan_bytes_ok(crate::test_support::build_prt(
        "c",
        &[
            ("AllFeatur", blend_rows(schema, given, contours)),
            ("MdlStatus", name.to_vec()),
        ],
    ));
    let edge_refs = std::mem::take(&mut scan.features.edge_refs);
    assert_eq!(
        edge_refs,
        [FeatureEdgeRefs {
            feature_id: 50,
            edges: given.iter().copied().map(u32::from).collect(),
        }]
    );
    let read = std::mem::take(&mut scan.features.face_contours);
    assert_eq!(read, contours);
    decoded_with_lists(solid, blend, listed, read, edge_refs)
}

#[test]
fn a_chamfer_with_one_equal_distance_row_for_each_edge_states_that_distance() {
    // The radius 3 of another feature is the first row.
    const PROTOTYPE: &[u8] =
        b"\xe3\xe0\x01type\0\x08\xe0\x01dim_type\0\x03\xe0\x01feat_id\0\x11\xe0\x01attr_arr\0\xf8\0\xe0\0dim_dat_ptr\0\xe3\xe0\x02value\0\x2f\x08\0";
    let distance = |rows: &[&[u8]], given: &[u8]| {
        let mut slots = vec![DimSlot::Prototype(PROTOTYPE)];
        slots.extend(rows.iter().map(|row| DimSlot::Later(row)));
        let (array, _) = dim_array(b"", &slots);
        let scan = crate::container::scan_bytes_ok(crate::test_support::build_prt(
            "c",
            &[
                ("AllFeatur", blend_rows(CHAMFER_CLASS, given, &[])),
                ("FullMData", array),
                ("MdlStatus", b"Chamfer id 50\0".to_vec()),
            ],
        ));
        assert_eq!(scan.features.dimensions.len(), slots.len());
        assert_eq!(scan.features.edge_refs.len(), 1);
        match blend_of(&scan, SchemaClass::Chamfer) {
            Operation::Chamfer(chamfer) => {
                assert_eq!(chamfer.distance_from_dimension, chamfer.distance.is_some());
                chamfer.distance.map(PositiveLength::get)
            }
            other => panic!("not a chamfer: {other:?}"),
        }
    };
    assert_eq!(distance(&[DISTANCE_2; 3], &[12, 13, 14]), Some(2.0));
    // An edge without a row, and a row of another distance.
    assert_eq!(distance(&[DISTANCE_2; 3], &[12, 13, 14, 15]), None);
    assert_eq!(
        distance(&[DISTANCE_2, DISTANCE_2, DISTANCE_1], &[12, 13, 14]),
        None
    );
}

/// A round whose one radius the file does not state, as for a variable radius.
fn unsized_round() -> Operation {
    Operation::Round(Round {
        edges: Operand::Unread,
        radius: None,
    })
}

fn unsized_chamfer() -> Operation {
    Operation::Chamfer(Chamfer {
        edges: Operand::Unread,
        distance: None,
        distance_from_dimension: false,
        pair: None,
    })
}

fn notes_of(losses: &[LossNote], code: crate::loss::CreoLossCode) -> Vec<&str> {
    losses
        .iter()
        .filter(|loss| loss.code == code.kind())
        .map(|loss| loss.message.as_str())
        .collect()
}

fn no_edge_note(losses: &[LossNote]) -> bool {
    use crate::loss::CreoLossCode::{
        FeatureBlendEdgeInferred, FeatureBlendEdgesContradicted, FeatureBlendEdgesUnnamed,
    };
    [
        FeatureBlendEdgeInferred,
        FeatureBlendEdgesContradicted,
        FeatureBlendEdgesUnnamed,
    ]
    .into_iter()
    .all(|code| notes_of(losses, code).is_empty())
}

/// `solid` after a later cut that removes the blend face 9. Its two walls still
/// meet the caps.
fn without_blend_face(mut solid: Solid) -> Solid {
    solid.surfaces.remove(&9);
    solid.neighbors.remove(&9);
    for beside in solid.neighbors.values_mut() {
        beside.remove(&9);
    }
    for (wall, cap) in [(1, 3), (1, 4), (2, 3), (2, 4)] {
        join(&mut solid, wall, cap, None);
    }
    solid
}

#[test]
fn a_blend_goes_from_the_bytes_of_its_edge_references_to_its_selection() {
    for (solid, chamfer) in [
        (rounded(), false),
        (without_blend_face(rounded()), false),
        (without_blend_face(chamfered(1.0, 1.0)), true),
    ] {
        let blend = || {
            if chamfer {
                unsized_chamfer()
            } else {
                unsized_round()
            }
        };
        let listed = [1, 2, 3, 4];
        let (ir, losses) = decoded_from_bytes(&solid, blend(), &listed, &[12], &corner());
        assert_edge_between_the_walls(&blend_wire(&ir)["value"]["sets"][0]);
        assert!(no_edge_note(&losses), "{losses:?}");
        // The contours alone need the blend face and its size.
        let (ir, _) = decoded_with_contours(&solid, blend(), &listed, corner());
        let set = &blend_wire(&ir)["value"]["sets"][0];
        assert_eq!(set["edges"]["picks"]["kind"], "unread");
    }
}

/// The count of incomplete recognized features for blend 50 in the design of
/// `ir`, where its row `blend` lists edges that the blend trimmed.
fn incomplete(ir: &CadIr, mut blend: Operation) -> usize {
    let trimmed = Operand::Native("creo:allfeatur:replay_edgs_affected#50:13,14".to_owned());
    match &mut blend {
        Operation::Round(round) => round.edges = trimmed,
        Operation::Chamfer(chamfer) => chamfer.edges = trimmed,
        other => panic!("not a blend: {other:?}"),
    }
    let id = FeatureId::mint("creo:model:feature#50").expect("feature id");
    let mut coverage = cadmpeg_ir::report::decode::Coverage::default();
    crate::decode::build::coverage::collect_feature_coverage(
        &crate::test_support::empty_container_scan(),
        &[FeatureRecord::new(id, blend)],
        &ir.design.features,
        0,
        &mut coverage,
    );
    coverage
        .get(crate::coverage::TRANSFERRED_INCOMPLETE_RECOGNIZED_FEATURE_COUNT.as_str())
        .copied()
        .expect("measure")
}

#[test]
fn a_blend_is_complete_where_each_edge_is_named_and_the_size_is_stated() {
    let listed = [1, 2, 3, 4];
    let round = || stored_blend(SchemaClass::Round, &[RADIUS_2]);
    for (solid, blend) in [
        (rounded(), round()),
        (
            chamfered(2.0, 2.0),
            stored_blend(SchemaClass::Chamfer, &[DISTANCE_2]),
        ),
        // The body gives the size.
        (chamfered(1.0, 1.0), unsized_chamfer()),
    ] {
        let (ir, _) = decoded_from_bytes(&solid, blend.clone(), &listed, &[12], &corner());
        assert_eq!(incomplete(&ir, blend), 0);
    }

    // No row and no body states the radius.
    let (ir, _) = decoded_from_bytes(&rounded(), unsized_round(), &listed, &[12], &corner());
    assert_eq!(incomplete(&ir, unsized_round()), 1);
    // The design layer is not decoded.
    assert_eq!(incomplete(&CadIr::empty(), round()), 1);
}

#[test]
fn a_round_with_an_edge_that_no_faces_name_stays_incomplete() {
    let round = || stored_blend(SchemaClass::Round, &[RADIUS_2]);
    for contours in [&corner()[..], &[]] {
        let (ir, _) =
            decoded_from_bytes(&rounded(), round(), &[1, 2, 3, 4], &[12, 99], contours);
        assert_eq!(incomplete(&ir, round()), 1);
    }
}

#[test]
fn a_referenced_chamfer_edge_keeps_the_size_read_from_the_body() {
    let (ir, losses) = decoded_from_bytes(
        &chamfered(1.0, 1.0),
        unsized_chamfer(),
        &[1, 2, 3, 4],
        &[12],
        &corner(),
    );
    let wire = blend_wire(&ir);
    let set = &wire["value"]["sets"][0];
    assert_eq!(set["size"]["kind"], "distance");
    assert_edge_between_the_walls(set);
    let note = inferred(&losses).expect("measured size");
    assert!(note.starts_with("The chamfer setbacks are read"), "{note}");
}

#[test]
fn edge_references_that_contradict_the_contours_leave_the_edges_unread() {
    for (given, named) in [(&[12, 13][..], "edges 13;"), (&[99][..], "edges 12, 99;")] {
        for (solid, blend) in [
            (rounded(), stored_blend(SchemaClass::Round, &[RADIUS_2])),
            (chamfered(1.0, 1.0), unsized_chamfer()),
        ] {
            let (ir, losses) = decoded_from_bytes(&solid, blend, &[1, 2, 3, 4], given, &corner());
            let set = &blend_wire(&ir)["value"]["sets"][0];
            assert_eq!(set["edges"]["picks"]["kind"], "unread");
            assert_eq!(inferred(&losses), None);
            let code = crate::loss::CreoLossCode::FeatureBlendEdgesContradicted;
            let notes = notes_of(&losses, code);
            assert_eq!(notes.len(), 1);
            assert!(notes[0].contains(named), "{}", notes[0]);
        }
    }
}

#[test]
fn an_edge_reference_with_unknown_faces_is_stated_by_its_identifier_and_counted() {
    let (ir, losses) =
        decoded_from_bytes(&rounded(), unsized_round(), &[1, 2, 3, 4], &[12, 99], &[]);
    let wire = blend_wire(&ir);
    let picks = wire["value"]["sets"][0]["edges"]["picks"]["value"]
        .as_array()
        .expect("picks");
    assert_eq!(picks.len(), 2);
    for pick in picks {
        assert_eq!(pick["target"]["kind"], "native", "{pick:#}");
        assert!(!pick["native"].is_null(), "{pick:#}");
    }
    let code = crate::loss::CreoLossCode::FeatureBlendEdgesUnnamed;
    let notes = notes_of(&losses, code);
    assert_eq!(notes.len(), 1);
    assert!(notes[0].starts_with("2 of the 2 edges"), "{}", notes[0]);
}

#[test]
fn an_edge_beside_a_face_of_a_later_feature_keeps_its_identifier_in_the_input_state() {
    let refs = || {
        vec![FeatureEdgeRefs {
            feature_id: 50,
            edges: vec![12],
        }]
    };
    for (wall_maker, kind, unnamed) in [(10, "entity", 0), (60, "native", 1)] {
        let (ir, losses) = decoded_with_wall_of(
            &rounded(),
            stored_blend(SchemaClass::Round, &[RADIUS_2]),
            &[1, 2, 3, 4],
            corner(),
            refs(),
            wall_maker,
        );
        let wire = blend_wire(&ir);
        let edges = &wire["value"]["sets"][0]["edges"];
        assert_eq!(edges["at"]["kind"], "input");
        assert_eq!(edges["picks"]["value"][0]["target"]["kind"], kind);
        let code = crate::loss::CreoLossCode::FeatureBlendEdgesUnnamed;
        assert_eq!(notes_of(&losses, code).len(), unnamed);
    }
}

#[test]
fn the_body_names_the_referenced_edges_where_the_contours_do_not_read() {
    let round = || stored_blend(SchemaClass::Round, &[RADIUS_2]);
    let (ir, losses) = decoded_from_bytes(&rounded(), round(), &[1, 2, 3, 4], &[12], &[]);
    assert_edge_between_the_walls(&blend_wire(&ir)["value"]["sets"][0]);
    let note = inferred(&losses).expect("inferred faces");
    assert!(
        note.contains("the stored edge references name no face"),
        "{note}"
    );
    // The body settles one edge, and the blend refers to two.
    let (_, losses) = decoded_from_bytes(&rounded(), round(), &[1, 2, 3, 4], &[12, 99], &[]);
    assert_eq!(inferred(&losses), None);
}

#[test]
fn a_referenced_edge_is_named_only_where_its_faces_and_ends_tell_it_apart() {
    let solid = without_blend_face(rounded());
    let ends = |faces: &[u32]| faces.iter().copied().collect::<BTreeSet<_>>();
    let taken = |second: &[u32]| {
        Taken::from([(
            [1, 2],
            BTreeMap::from([(12, ends(&[3, 4])), (13, ends(second))]),
        )])
    };
    assert_eq!(
        told_apart(&solid, &one_taken_edge(), 12),
        Some(Pick {
            faces: [1, 2],
            ends: ends(&[]),
        })
    );
    assert_eq!(
        told_apart(&solid, &taken(&[5, 6]), 13),
        Some(Pick {
            faces: [1, 2],
            ends: ends(&[5, 6]),
        })
    );
    // The same ends, one end, and an edge that is not taken.
    assert_eq!(told_apart(&solid, &taken(&[3, 4]), 13), None);
    assert_eq!(told_apart(&solid, &taken(&[5]), 13), None);
    assert_eq!(told_apart(&solid, &one_taken_edge(), 13), None);
    // The body still holds an edge between the two faces.
    let mut joined = solid;
    join(&mut joined, 1, 2, None);
    assert_eq!(told_apart(&joined, &one_taken_edge(), 12), None);
}
