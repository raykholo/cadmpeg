// SPDX-License-Identifier: Apache-2.0

use super::{closed_member_slots, complete, replaced_edges, ReplacedEdges};
use crate::design::edge_resolve::group_edges::{
    bind, BindInputs, GroupEdges, Treatment, TreatmentSet, TreatmentSize,
};
use crate::design::edge_resolve::{
    distinct_members_note, first_side_pair_note, treated_pieces_note,
};
use crate::test_support::history::{
    edge_sample, face_edge_transition, history_scope, operand_group_wire, recipe_operand_reference,
    single_loop_faces,
};
use cadmpeg_core::serde_erase::json;
use cadmpeg_f3d_native::history_records::{
    AsmHistoricalCarrierBinding, AsmHistoricalCurveAxis, AsmHistoricalCylinder, AsmHistoricalEdge,
    AsmHistoricalOptionalCarrierBinding, AsmHistoricalPlane, AsmHistoricalPoint,
    AsmHistoricalSurfaceRadius, AsmHistoricalTopology, AsmHistoricalTransition,
};
use cadmpeg_f3d_native::records::feature::scope::{DesignFeatureKind, DesignParameterScope};
use cadmpeg_f3d_native::records::topology::construction::{
    DesignConstructionOperandGroup, DesignMemberEvidence, DesignUnresolvedMember,
    DesignUnresolvedMemberReason,
};
use cadmpeg_f3d_native::records::topology::edge_identity::{
    DesignEdgeIdentityLayout, DesignEdgeIdentityOperand, DesignEdgeIdentityOperandDraft,
    DesignEdgeOperand,
};
use cadmpeg_f3d_native::records::topology::edge_recipe::{
    DesignEdgeRecipeSelectorContext, DesignEdgeRecipeStructure, DesignTopologyRecipeSide,
};
use cadmpeg_ir::design::ids::FeatureId;
use cadmpeg_ir::math::{Point3, Vector3};
use cadmpeg_ir::report::loss::LossNote;
use std::collections::{BTreeSet, HashMap, HashSet};

const SCOPE_ID: &str = "f3d:Design/BulkStream.dat:scope#42";

fn z() -> Vector3 {
    Vector3::new(0.0, 0.0, 1.0)
}

/// Edge `edge` along z at (`x`, 0) from height `start` to height `end`.
fn upright(topology: &mut AsmHistoricalTopology, edge: i64, x: f64, [start, end]: [f64; 2]) {
    let ends = [start, end].map(|height| Point3::new(x, 0.0, height));
    straight(topology, edge, ends, z());
}

/// The straight edge `edge` between `ends` along the unit vector `direction`.
fn straight(
    topology: &mut AsmHistoricalTopology,
    edge: i64,
    ends: [Point3; 2],
    direction: Vector3,
) {
    let [start, end] = ends;
    let middle = Point3::new(
        f64::midpoint(start.x, end.x),
        f64::midpoint(start.y, end.y),
        f64::midpoint(start.z, end.z),
    );
    topology.edges.push(edge);
    topology
        .edge_curves
        .push(AsmHistoricalOptionalCarrierBinding {
            entity: edge,
            carrier: Some(100 + edge),
        });
    topology.curve_axes.push(AsmHistoricalCurveAxis {
        curve: 100 + edge,
        origin: middle,
        direction,
    });
    topology
        .edge_samples
        .push(edge_sample(edge, middle, Some(direction)));
    let (start_vertex, end_vertex) = (1_000 * edge + 1, 1_000 * edge + 2);
    topology.edge_vertices.push(AsmHistoricalEdge {
        edge,
        start_vertex,
        end_vertex,
    });
    for (vertex, position) in [(start_vertex, start), (end_vertex, end)] {
        topology.vertex_points.push(AsmHistoricalCarrierBinding {
            entity: vertex,
            carrier: vertex + 500,
        });
        topology.point_positions.push(AsmHistoricalPoint {
            point: vertex + 500,
            position,
        });
    }
}

/// Faces 10 and 11 share edges 17 and 18, each given by its x and its span.
fn input(edges: [(f64, [f64; 2]); 2]) -> AsmHistoricalTopology {
    let mut topology = single_loop_faces(&[(10, &[17, 18]), (11, &[17, 18])]);
    for (edge, (x, span)) in [17, 18].into_iter().zip(edges) {
        upright(&mut topology, edge, x, span);
    }
    topology
}

/// Two edges on one line, one above the other.
fn stacked() -> AsmHistoricalTopology {
    input([(0.0, [0.0, 4.0]), (0.0, [6.0, 10.0])])
}

/// Faces 10 and 11 with a new face between them for each of `spans`: face 20
/// with the boundary edges 30 and 31, face 21 with 32 and 33.
fn output(spans: &[[f64; 2]]) -> AsmHistoricalTopology {
    let topology = match spans {
        [_] => single_loop_faces(&[(10, &[30]), (11, &[31]), (20, &[30, 31])]),
        _ => single_loop_faces(&[
            (10, &[30, 32]),
            (11, &[31, 33]),
            (20, &[30, 31]),
            (21, &[32, 33]),
        ]),
    };
    with_ends(topology, spans)
}

/// `topology` with the points of the boundary edges 30 and 31 at the ends of
/// the first of `spans`, and of 32 and 33 at the ends of the second.
fn with_ends(mut topology: AsmHistoricalTopology, spans: &[[f64; 2]]) -> AsmHistoricalTopology {
    for (first, span) in [30, 32].into_iter().zip(spans) {
        for (edge, height) in [first, first + 1].into_iter().zip(span) {
            topology.edge_samples.push(edge_sample(
                edge,
                Point3::new(1.0, 1.0, *height),
                Some(Vector3::new(1.0, 0.0, 0.0)),
            ));
        }
    }
    topology
}

/// Make the surface of `face` a cylinder of `radius` along z.
fn cylinder(topology: &mut AsmHistoricalTopology, face: i64, radius: f64) {
    let surface = 100 + face;
    topology.surface_cylinders.push(AsmHistoricalCylinder {
        surface,
        origin: Point3::new(radius, radius, 0.0),
        axis: z(),
        radius,
    });
    topology
        .surface_radii
        .push(AsmHistoricalSurfaceRadius { surface, radius });
}

/// A blend of 3 mm along each of the edges of `stacked()`.
fn two_blends() -> AsmHistoricalTopology {
    let mut topology = output(&[[0.0, 4.0], [6.0, 10.0]]);
    cylinder(&mut topology, 20, 3.0);
    cylinder(&mut topology, 21, 3.0);
    topology
}

fn shown(input: &AsmHistoricalTopology, output: &AsmHistoricalTopology) -> ReplacedEdges {
    replaced_edges(&inserted_faces(output), input, output).expect("read supports")
}

/// The transition that deletes edges 17 and 18 and inserts the new faces of
/// `output`.
fn inserted_faces(output: &AsmHistoricalTopology) -> AsmHistoricalTransition {
    let inserted = [20, 21]
        .into_iter()
        .filter(|face| output.faces.contains(face));
    face_edge_transition(&inserted.collect::<Vec<_>>(), &[17, 18])
}

fn found(replaced: &[(i64, Option<f64>)], passed: &[i64]) -> ReplacedEdges {
    ReplacedEdges {
        replaced: replaced.to_vec(),
        passed: passed.iter().copied().collect::<BTreeSet<_>>(),
        ..ReplacedEdges::default()
    }
}

fn scope() -> DesignParameterScope {
    history_scope(SCOPE_ID, DesignFeatureKind::Fillet, 42, Some(2), Some(1))
}

fn group(record_index: u32, members: &[u32]) -> DesignConstructionOperandGroup {
    let id = format!("f3d:Design/BulkStream.dat:group#{record_index}");
    let mut wire = operand_group_wire(&id, 42, members);
    wire["record_index"] = record_index.into();
    wire["role"] = 34_359_738_368_u64.into();
    json::from_value(wire).unwrap()
}

/// The members of a set with their candidate edges, its edges and its radius.
type Set<'a> = (&'a [(u32, &'a [i64])], GroupEdges, f64);

const TIED: [i64; 2] = [17, 18];
const TIED_MEMBERS: [(u32, &[i64]); 2] = [(50, &TIED), (54, &TIED)];

/// A set of 3 mm whose two members share edges 17 and 18.
fn tied_set() -> Set<'static> {
    (&TIED_MEMBERS, GroupEdges::Unread, 3.0)
}

/// A member whose first side names two faces that share `edges`.
fn member(record_index: u32, edges: &[i64]) -> DesignEdgeOperand {
    let mut operand: DesignEdgeOperand = json::from_value(cadmpeg_core::json!({
        "id": format!("f3d:Design/BulkStream.dat:edge-operand#{record_index}"),
        "scope_record_index": 42,
        "scope_reference_ordinal": 0,
        "record_index": record_index,
        "byte_offset": 0,
        "class_tag": "297",
        "paired_byte_offset": 16,
        "paired_class_tag": "259",
        "recipe_record_index": record_index + 3,
        "recipe_record_byte_offset": 32,
        "recipe_id": "f3d:test:recipe",
        "recipe_prefix_offset": 43,
        "recipe_prefix_bytes": "",
        "recipe_references": [],
        "recipe_program_offset": 0,
        "recipe_program": [-1, -1, 2, 0, -1, 1, -1, 2, -1],
        "changed_boundary_edge_slots": [],
        "deleted_boundary_edge_slots": [],
        "next_record_index": record_index + 4,
        "next_byte_offset": 160,
    }))
    .unwrap();
    let side = |second| DesignTopologyRecipeSide {
        header_value: 1,
        scalars: vec![0, second],
        payload_prefix: vec![0],
        entries: Vec::new(),
    };
    operand.recipe_structure = Some(DesignEdgeRecipeStructure {
        root: 2,
        sides: vec![side(2), side(3)],
    });
    operand.recipe_reference_contexts = (0..2)
        .map(|ordinal| {
            json::from_value(cadmpeg_core::json!({
                "reference_ordinal": ordinal,
                "result_faces": [],
                "result_shared_edge_slots": [],
                "preceding_faces": [format!("f3d:brep:entity#{}", 10 + ordinal)],
                "shared_edge_slots": [],
                "changed_shared_edge_slots": [],
                "changed_reference_edge_slots": edges,
            }))
            .unwrap()
        })
        .collect();
    operand.transition_deleted_edge_slots = vec![17, 18, 19];
    operand
}

/// A member that has `edge`, at whose first end four faces meet. The first
/// clause of its recipe names them all.
fn member_with_four_faces_at_an_end(record_index: u32, edge: i64) -> DesignEdgeOperand {
    let mut operand = member(record_index, &[edge]);
    let side = &mut operand.recipe_structure.as_mut().unwrap().sides[0];
    side.header_value = 3;
    side.scalars = vec![2, 1, 0];
    operand.resolved_edge_slot = Some(edge);
    operand
}

/// The sets of a fillet after completion, where `shown` is what the new faces
/// show.
fn completed(sets: &[Set<'_>], shown: Option<ReplacedEdges>) -> (Vec<GroupEdges>, Vec<LossNote>) {
    let operands = sets
        .iter()
        .flat_map(|(members, ..)| *members)
        .map(|(record, edges)| member(*record, edges))
        .collect::<Vec<_>>();
    completed_of(sets, shown, &operands, &[])
}

fn completed_of(
    sets: &[Set<'_>],
    shown: Option<ReplacedEdges>,
    operands: &[DesignEdgeOperand],
    identities: &[DesignEdgeIdentityOperand],
) -> (Vec<GroupEdges>, Vec<LossNote>) {
    let (edges, _, losses) = completed_with_members(sets, shown, operands, identities);
    (edges, losses)
}

/// The sets of a treatment after completion, the edges that their members take
/// from their candidates by group id, and the losses.
type Completed = (
    Vec<GroupEdges>,
    HashMap<String, Vec<Option<i64>>>,
    Vec<LossNote>,
);

/// The sets of a fillet after completion.
fn completed_with_members(
    sets: &[Set<'_>],
    shown: Option<ReplacedEdges>,
    operands: &[DesignEdgeOperand],
    identities: &[DesignEdgeIdentityOperand],
) -> Completed {
    completed_groups(&groups_of(sets), sets, true, shown, operands, identities)
}

/// The groups of `sets`, from record 43 on.
fn groups_of(sets: &[Set<'_>]) -> Vec<DesignConstructionOperandGroup> {
    (43..)
        .zip(sets)
        .map(|(record, (members, ..))| {
            let members = members.iter().map(|member| member.0).collect::<Vec<_>>();
            group(record, &members)
        })
        .collect()
}

/// As [`completed_with_members`], for the sets of `groups` in a fillet or in a
/// chamfer.
fn completed_groups(
    groups: &[DesignConstructionOperandGroup],
    sets: &[Set<'_>],
    fillet: bool,
    shown: Option<ReplacedEdges>,
    operands: &[DesignEdgeOperand],
    identities: &[DesignEdgeIdentityOperand],
) -> Completed {
    let scope = scope();
    let mut treatment = Treatment {
        scope: &scope,
        feature: FeatureId::mint("f3d:test:feature#42").expect("identity grammar"),
        fillet,
        sets: groups
            .iter()
            .zip(sets)
            .map(|(group, (_, edges, radius))| TreatmentSet {
                group: Some(group),
                edges: edges.clone(),
                size: TreatmentSize::Radius(*radius),
            })
            .collect(),
    };
    let replaced = shown
        .map(|shown| (SCOPE_ID.to_owned(), shown))
        .into_iter()
        .collect::<HashMap<_, _>>();
    let mut losses = Vec::new();
    let members = complete(
        std::slice::from_mut(&mut treatment),
        operands,
        identities,
        &replaced,
        &mut losses,
    );
    let edges = treatment.sets.into_iter().map(|set| set.edges).collect();
    (edges, members, losses)
}

#[test]
fn tied_members_take_the_edges_that_each_have_a_blend() {
    let seen = shown(&stacked(), &two_blends());
    assert_eq!(seen, found(&[(17, Some(3.0)), (18, Some(3.0))], &[]));
    let (edges, losses) = completed(&[tied_set()], Some(seen));
    assert_eq!(edges, [GroupEdges::state(1, TIED).assumed()]);
    assert_eq!(losses, [first_side_pair_note(&group(43, &[50, 54]))]);
}

#[test]
fn a_member_with_an_edge_of_its_own_stays_beside_tied_members() {
    let stated = GroupEdges::State {
        state_id: 1,
        slots: vec![19],
        unresolved: vec!["f3d:Design/BulkStream.dat:edge-operand#54".into()],
        inferred: false,
    };
    let members: [(u32, &[i64]); 3] = [(50, &TIED), (54, &TIED), (58, &[19])];
    let (edges, _) = completed(&[(&members, stated, 3.0)], Some(ReplacedEdges::default()));
    assert_eq!(edges, [GroupEdges::state(1, [17, 18, 19]).assumed()]);
}

#[test]
fn an_edge_that_a_blend_consumes_leaves_the_set_open() {
    // Edge 18 runs beside half of the one blend, which rounds edge 17.
    let input = input([(0.0, [0.0, 4.0]), (1.5, [0.0, 2.0])]);
    let mut output = output(&[[0.0, 4.0]]);
    cylinder(&mut output, 20, 3.0);
    let seen = shown(&input, &output);
    assert_eq!(seen, found(&[(17, Some(3.0))], &[18]));
    let (edges, losses) = completed(&[tied_set()], Some(seen));
    assert_eq!(edges, [GroupEdges::Unread]);
    assert!(losses.is_empty());
}

#[test]
fn a_blend_replaces_the_nearest_of_two_edges_of_one_length() {
    let input = input([(0.0, [0.0, 4.0]), (-1.5, [0.0, 4.0])]);
    let mut output = output(&[[0.0, 4.0]]);
    cylinder(&mut output, 20, 3.0);
    assert_eq!(shown(&input, &output), found(&[(17, Some(3.0))], &[18]));
}

#[test]
fn an_edge_beside_an_unread_face_is_not_passed() {
    // Face 21 has no surface row, so it can replace edge 18.
    let mut output = output(&[[0.0, 4.0], [6.0, 10.0]]);
    cylinder(&mut output, 20, 3.0);
    assert_eq!(shown(&stacked(), &output), found(&[(17, Some(3.0))], &[]));
}

#[test]
fn bevels_replace_the_edges_beside_them() {
    let mut output = output(&[[0.0, 4.0], [6.0, 10.0]]);
    for surface in [120, 121] {
        output.surface_planes.push(AsmHistoricalPlane {
            surface,
            origin: Point3::new(1.0, 0.0, 0.0),
            normal: Vector3::new(1.0, 1.0, 0.0),
        });
    }
    assert_eq!(
        shown(&stacked(), &output),
        found(&[(17, None), (18, None)], &[])
    );
}

#[test]
fn an_edge_with_a_blend_of_another_radius_leaves_the_set_open() {
    let mut output = output(&[[0.0, 4.0], [6.0, 10.0]]);
    cylinder(&mut output, 20, 3.0);
    cylinder(&mut output, 21, 5.0);
    let seen = shown(&stacked(), &output);
    for radius in [3.0, 5.0] {
        let set = (&TIED_MEMBERS[..], GroupEdges::Unread, radius);
        let (edges, losses) = completed(&[set], Some(seen.clone()));
        assert_eq!(edges, [GroupEdges::Unread], "radius {radius}");
        assert!(losses.is_empty());
    }
}

#[test]
fn an_edge_belongs_to_one_set() {
    let seen = shown(&stacked(), &two_blends());
    let own: [(u32, &[i64]); 1] = [(58, &[18])];
    let stated = GroupEdges::state(1, [18]);
    let (edges, losses) = completed(
        &[tied_set(), (&own, stated.clone(), 3.0)],
        Some(seen.clone()),
    );
    assert_eq!(edges, [GroupEdges::Unread, stated]);
    assert!(losses.is_empty());

    let same: [(u32, &[i64]); 2] = [(58, &TIED), (62, &TIED)];
    let (edges, losses) = completed(&[tied_set(), (&same, GroupEdges::Unread, 3.0)], Some(seen));
    assert_eq!(edges, [GroupEdges::Unread, GroupEdges::Unread]);
    assert!(losses.is_empty());
}

#[test]
fn members_with_another_number_of_edges_leave_the_set_open() {
    let one: [(u32, &[i64]); 1] = [(50, &TIED)];
    let three: [(u32, &[i64]); 3] = [(50, &TIED), (54, &TIED), (58, &TIED)];
    let wide: [(u32, &[i64]); 2] = [(50, &TIED), (54, &[17, 18, 19])];
    for members in [&one[..], &three, &wide] {
        let set = (members, GroupEdges::Unread, 3.0);
        let (edges, _) = completed(&[set], Some(ReplacedEdges::default()));
        assert_eq!(edges, [GroupEdges::Unread], "{members:?}");
    }
}

#[test]
fn a_set_without_a_read_transition_stays_open() {
    let (edges, losses) = completed(&[tied_set()], None);
    assert_eq!(edges, [GroupEdges::Unread]);
    assert!(losses.is_empty());
}

#[test]
fn a_new_face_without_all_its_supports_leaves_the_transition_unread() {
    // No other face has edge 33 of face 21.
    let mut incomplete = single_loop_faces(&[
        (10, &[30, 32]),
        (11, &[31]),
        (20, &[30, 31]),
        (21, &[32, 33]),
    ]);
    cylinder(&mut incomplete, 20, 3.0);
    cylinder(&mut incomplete, 21, 5.0);
    let mut without_carrier = two_blends();
    without_carrier.face_surfaces.retain(|row| row.entity != 21);
    for output in [incomplete, without_carrier] {
        let transition = inserted_faces(&output);
        assert_eq!(replaced_edges(&transition, &stacked(), &output), None);
    }
}

fn identity(record_index: u32, slot: i64) -> DesignEdgeIdentityOperand {
    DesignEdgeIdentityOperand::try_new(DesignEdgeIdentityOperandDraft {
        id: format!("f3d:Design/BulkStream.dat:edge-identity#{record_index}"),
        scope_record_index: 42,
        group_record_index: 43,
        group_member_ordinal: 0,
        record_index,
        byte_offset: 0,
        class_tag: "369".to_owned().try_into().unwrap(),
        layout: DesignEdgeIdentityLayout::Full,
        local_id: 1,
        asset_id: "0a1b2c3d-4e5f-4a6b-8c7d-9e0f1a2b3c4d"
            .to_owned()
            .try_into()
            .unwrap(),
        asset_id_offset: 42,
        context_id: "1b2c3d4e-5f6a-4b7c-8d9e-0f1a2b3c4d5e"
            .to_owned()
            .try_into()
            .unwrap(),
        context_id_offset: 118,
        historical: None,
        treatment_radius_candidates: Vec::new(),
        transition_edge_candidates: Vec::new(),
        resolved_edge_slots: Vec::new(),
        resolved_edge_slot: Some(slot),
        resolution_identity_id: None,
    })
    .unwrap()
}

#[test]
fn a_member_whose_identity_names_another_edge_leaves_the_set_open() {
    let mut first = member(50, &TIED);
    first.resolved_edge_slot = Some(17);
    let operands = [first, member(54, &TIED)];
    for (slot, completes) in [(17, true), (18, false)] {
        let identity = identity(50, slot);
        let (edges, losses) = completed_of(
            &[tied_set()],
            Some(ReplacedEdges::default()),
            &operands,
            &[identity],
        );
        let expected = if completes {
            GroupEdges::state(1, TIED).assumed()
        } else {
            GroupEdges::Unread
        };
        assert_eq!(edges, [expected]);
        assert_eq!(losses.is_empty(), !completes);
    }
}

/// Edge 18 leaves the end of edge 17 at a right angle.
fn crossing() -> AsmHistoricalTopology {
    let mut topology = single_loop_faces(&[(10, &[17, 18]), (11, &[17, 18])]);
    upright(&mut topology, 17, 0.0, [0.0, 4.0]);
    let ends = [0.0, 5.0].map(|x| Point3::new(x, 0.0, 4.0));
    straight(&mut topology, 18, ends, Vector3::new(1.0, 0.0, 0.0));
    topology
}

/// A bevel along edge 17 of `crossing()`.
fn one_bevel() -> AsmHistoricalTopology {
    beveled(output(&[[0.0, 4.0]]))
}

/// `output` with a bevel along z as face 20.
fn beveled(mut output: AsmHistoricalTopology) -> AsmHistoricalTopology {
    output.surface_planes.push(AsmHistoricalPlane {
        surface: 120,
        origin: Point3::new(1.0, 0.0, 0.0),
        normal: Vector3::new(1.0, 1.0, 0.0),
    });
    output
}

const ONE_MEMBER: [(u32, &[i64]); 1] = [(50, &TIED)];

#[test]
fn a_member_takes_each_piece_that_the_step_treats() {
    let seen = shown(&stacked(), &two_blends());
    let members: [(u32, &[i64]); 2] = [(50, &TIED), (54, &[19])];
    let mut own = member(54, &[19]);
    own.resolved_edge_slot = Some(19);
    let operands = [member(50, &TIED), own];
    let set = (&members[..], GroupEdges::Unread, 3.0);
    let (edges, losses) = completed_of(&[set], Some(seen), &operands, &[]);
    assert_eq!(edges, [GroupEdges::state(1, [17, 18, 19]).assumed()]);
    assert_eq!(losses, [treated_pieces_note(&group(43, &[50, 54]))]);
}

#[test]
fn a_member_leaves_out_the_candidate_that_the_bevel_crosses() {
    let seen = shown(&crossing(), &one_bevel());
    assert_eq!(
        seen,
        ReplacedEdges {
            crossed: BTreeSet::from([18]),
            ..found(&[(17, None)], &[])
        }
    );
    let set = (&ONE_MEMBER[..], GroupEdges::Unread, 3.0);
    let (edges, losses) = completed(&[set], Some(seen));
    assert_eq!(edges, [GroupEdges::state(1, [17]).assumed()]);
    assert_eq!(losses, [treated_pieces_note(&group(43, &[50]))]);
}

#[test]
fn a_member_with_an_open_candidate_stays_open() {
    let set = || (&ONE_MEMBER[..], GroupEdges::Unread, 3.0);
    let untreated = ReplacedEdges {
        crossed: BTreeSet::from(TIED),
        ..ReplacedEdges::default()
    };
    // Edge 18 is beside a new face that is not read, runs along the blend of
    // edge 17, or has a blend of another radius.
    for shown in [
        untreated,
        found(&[(17, Some(3.0))], &[]),
        found(&[(17, Some(3.0))], &[18]),
        found(&[(17, Some(3.0)), (18, Some(5.0))], &[]),
    ] {
        let (edges, losses) = completed(&[set()], Some(shown.clone()));
        assert_eq!(edges, [GroupEdges::Unread], "{shown:?}");
        assert!(losses.is_empty());
    }
}

#[test]
fn pieces_that_two_sets_can_have_stay_open() {
    let seen = shown(&stacked(), &two_blends());
    let other: [(u32, &[i64]); 1] = [(58, &[17, 19])];
    let one = || (&ONE_MEMBER[..], GroupEdges::Unread, 3.0);
    let (edges, _) = completed(
        &[one(), (&other, GroupEdges::Unread, 3.0)],
        Some(seen.clone()),
    );
    assert_eq!(edges, [GroupEdges::Unread, GroupEdges::Unread]);

    let own: [(u32, &[i64]); 1] = [(58, &[18])];
    let stated = GroupEdges::state(1, [18]);
    let (edges, _) = completed(&[one(), (&own, stated.clone(), 3.0)], Some(seen));
    assert_eq!(edges, [GroupEdges::Unread, stated]);
}

#[test]
fn a_member_whose_readings_name_other_pieces_stays_open() {
    let blends = [17, 18, 19].map(|edge| (edge, Some(3.0)));
    // The clauses of the recipe name the edges of its references, and then
    // another edge with a blend in place of edge 17.
    for (clauses, completes) in [(TIED, true), ([18, 19], false)] {
        let mut operand = member(50, &TIED);
        operand.clause_edge_slots = clauses.to_vec();
        let set = (&ONE_MEMBER[..], GroupEdges::Unread, 3.0);
        let (edges, losses) = completed_of(&[set], Some(found(&blends, &[])), &[operand], &[]);
        let expected = if completes {
            GroupEdges::state(1, TIED).assumed()
        } else {
            GroupEdges::Unread
        };
        assert_eq!(edges, [expected], "{clauses:?}");
        assert_eq!(losses.is_empty(), !completes);
    }
}

#[test]
fn a_new_face_beside_a_rewritten_surface_opens_the_edges_of_its_neighbours() {
    let mut input =
        single_loop_faces(&[(10, &[17, 18]), (11, &[17, 18]), (12, &[19]), (13, &[19])]);
    upright(&mut input, 17, 0.0, [0.0, 4.0]);
    upright(&mut input, 18, 0.0, [6.0, 10.0]);
    // Face 13 has another surface without a row, so it is no read support of
    // the new face 22.
    let output = single_loop_faces(&[
        (10, &[30, 32]),
        (11, &[31, 33]),
        (12, &[34]),
        (13, &[35]),
        (20, &[30, 31]),
        (21, &[32, 33]),
        (22, &[34, 35]),
    ]);
    let mut output = with_ends(output, &[[0.0, 4.0], [6.0, 10.0]]);
    cylinder(&mut output, 20, 3.0);
    cylinder(&mut output, 21, 3.0);
    output.surfaces.push(213);
    for row in &mut output.face_surfaces {
        if row.entity == 13 {
            row.carrier = 213;
        }
    }
    let transition = face_edge_transition(&[20, 21, 22], &[17, 18, 19]);
    let seen = replaced_edges(&transition, &input, &output).expect("read neighbours");
    assert_eq!(
        seen,
        ReplacedEdges {
            open: BTreeSet::from([19]),
            ..found(&[(17, Some(3.0)), (18, Some(3.0))], &[])
        }
    );
    let beside: [(u32, &[i64]); 2] = [(50, &[17, 19]), (54, &[17, 19])];
    for (members, expected) in [
        (&ONE_MEMBER[..], GroupEdges::state(1, TIED).assumed()),
        (&beside[..], GroupEdges::Unread),
    ] {
        let set = (members, GroupEdges::Unread, 3.0);
        let (edges, _) = completed(&[set], Some(seen.clone()));
        assert_eq!(edges, [expected], "{members:?}");
    }
}

#[test]
fn a_replaced_edge_beside_a_new_face_without_all_its_supports_is_not_open() {
    let mut input = single_loop_faces(&[(10, &[17, 18, 19]), (11, &[17, 18]), (13, &[19])]);
    upright(&mut input, 17, 0.0, [0.0, 4.0]);
    upright(&mut input, 18, 0.0, [6.0, 10.0]);
    // The new face 22 lies beside the face 10 of the blends, and the surface
    // of the face 13 on its other side has no row.
    let output = single_loop_faces(&[
        (10, &[30, 32, 34]),
        (11, &[31, 33]),
        (13, &[35]),
        (20, &[30, 31]),
        (21, &[32, 33]),
        (22, &[34, 35]),
    ]);
    let mut output = with_ends(output, &[[0.0, 4.0], [6.0, 10.0]]);
    cylinder(&mut output, 20, 3.0);
    cylinder(&mut output, 21, 3.0);
    output.surfaces.push(213);
    for row in &mut output.face_surfaces {
        if row.entity == 13 {
            row.carrier = 213;
        }
    }
    let transition = face_edge_transition(&[20, 21, 22], &[17, 18, 19]);
    let seen = replaced_edges(&transition, &input, &output).expect("read neighbours");
    assert_eq!(
        seen,
        ReplacedEdges {
            open: BTreeSet::from([19]),
            ..found(&[(17, Some(3.0)), (18, Some(3.0))], &[])
        }
    );
    let (edges, _) = completed(&[tied_set()], Some(seen));
    assert_eq!(edges, [GroupEdges::state(1, TIED).assumed()]);
}

#[test]
fn a_bevel_that_consumes_a_face_replaces_the_edge_of_that_face() {
    // The bevel 20 runs from face 10 to edge 31, the far edge of face 14.
    let output = single_loop_faces(&[(10, &[30]), (12, &[31]), (20, &[30, 31])]);
    let output = beveled(with_ends(output, &[[0.0, 4.0]]));
    let seen = |span: [f64; 2], removed: &[i64]| {
        let mut input = single_loop_faces(&[(10, &[17, 18]), (12, &[31]), (14, &[17, 18, 31])]);
        upright(&mut input, 17, 0.0, span);
        let ends = [0.0, 5.0].map(|x| Point3::new(x, 0.0, 4.0));
        straight(&mut input, 18, ends, Vector3::new(1.0, 0.0, 0.0));
        let mut transition = face_edge_transition(&[20], &TIED);
        transition.topology.faces.deleted = removed.to_vec();
        replaced_edges(&transition, &input, &output).expect("read supports")
    };
    assert_eq!(seen([0.0, 4.0], &[14]), found(&[(17, None)], &[]));
    // The bevel is not beside the edge, or the face is not removed.
    assert_eq!(seen([6.0, 10.0], &[14]), ReplacedEdges::default());
    assert_eq!(seen([0.0, 4.0], &[]), ReplacedEdges::default());
}

/// Edges 17 and 18 on one line. Face 10 bounds both, face 11 bounds edge 17,
/// and face 14 on the surface of face 11 bounds edge 18. The blend 20 of 3 mm
/// runs beside the line over `blend`.
fn divided(second: (f64, [f64; 2]), blend: [f64; 2]) -> [AsmHistoricalTopology; 2] {
    let mut input = single_loop_faces(&[(10, &[17, 18]), (11, &[17]), (14, &[18])]);
    for row in &mut input.face_surfaces {
        if row.entity == 14 {
            row.carrier = 111;
        }
    }
    upright(&mut input, 17, 0.0, [0.0, 4.0]);
    upright(&mut input, 18, second.0, second.1);
    let mut output = output(&[blend]);
    cylinder(&mut output, 20, 3.0);
    [input, output]
}

fn seen_with_removed(
    [input, output]: &[AsmHistoricalTopology; 2],
    removed: &[i64],
) -> ReplacedEdges {
    let mut transition = inserted_faces(output);
    transition.topology.faces.deleted = removed.to_vec();
    replaced_edges(&transition, input, output).expect("read supports")
}

#[test]
fn a_blend_replaces_the_piece_of_its_edge_on_a_consumed_face() {
    let states = divided((0.0, [6.0, 10.0]), [0.0, 10.0]);
    let seen = seen_with_removed(&states, &[14]);
    assert_eq!(seen, found(&[(17, Some(3.0)), (18, Some(3.0))], &[]));
    let set = (&ONE_MEMBER[..], GroupEdges::Unread, 3.0);
    let (edges, losses) = completed(&[set], Some(seen));
    assert_eq!(edges, [GroupEdges::state(1, TIED).assumed()]);
    assert_eq!(losses, [treated_pieces_note(&group(43, &[50]))]);
}

#[test]
fn a_blend_replaces_both_pieces_of_an_edge_between_its_supports() {
    let mut output = output(&[[0.0, 10.0]]);
    cylinder(&mut output, 20, 3.0);
    assert_eq!(
        shown(&stacked(), &output),
        found(&[(17, Some(3.0)), (18, Some(3.0))], &[])
    );
}

#[test]
fn edges_of_one_length_between_other_surfaces_are_no_pieces_of_each_other() {
    // Face 14 keeps a surface of its own and bounds the blend beside edge 18.
    let [mut input, _] = divided((0.0, [6.0, 10.0]), [0.0, 10.0]);
    for row in &mut input.face_surfaces {
        if row.entity == 14 {
            row.carrier = 114;
        }
    }
    let output = single_loop_faces(&[(10, &[30]), (11, &[31]), (14, &[32]), (20, &[30, 31, 32])]);
    let mut output = with_ends(output, &[[0.0, 10.0], [0.0, 10.0]]);
    cylinder(&mut output, 20, 3.0);
    assert_eq!(shown(&input, &output), found(&[], &TIED));
}

#[test]
fn an_edge_that_is_no_whole_piece_beside_the_blend_is_not_replaced() {
    let first = found(&[(17, Some(3.0))], &[]);
    // The blend ends before the piece, or within it.
    for end in [5.0, 8.0] {
        let states = divided((0.0, [6.0, 10.0]), [0.0, end]);
        assert_eq!(seen_with_removed(&states, &[14]), first, "{end}");
    }
    // The second edge lies on a parallel line.
    let states = divided((0.5, [6.0, 10.0]), [0.0, 10.0]);
    assert_eq!(seen_with_removed(&states, &[14]), first);
    // The face of the second edge stays away from the blend.
    let states = divided((0.0, [6.0, 10.0]), [0.0, 10.0]);
    assert_eq!(seen_with_removed(&states, &[]), first);
    // The face of the second edge has another surface.
    let [mut input, output] = divided((0.0, [6.0, 10.0]), [0.0, 10.0]);
    for row in &mut input.face_surfaces {
        if row.entity == 14 {
            row.carrier = 114;
        }
    }
    assert_eq!(seen_with_removed(&[input, output], &[14]), first);
}

#[test]
fn two_members_state_one_edge_where_its_faces_are_the_only_ones_with_their_names() {
    let seen = shown(&stacked(), &two_blends());
    let members: [(u32, &[i64]); 3] = [(50, &TIED), (54, &[19]), (58, &[19])];
    let set = || (&members[..], GroupEdges::Unread, 3.0);
    let read = |operands: &[DesignEdgeOperand]| {
        let (edges, _) = completed_of(&[set()], Some(seen.clone()), operands, &[]);
        edges
    };
    let mut operands = [
        member(50, &TIED),
        member(54, &[19]),
        member_with_four_faces_at_an_end(58, 19),
    ];
    assert_eq!(
        read(&operands),
        [GroupEdges::state(1, [17, 18, 19]).assumed()]
    );
    // One Design reference of the second name of the last member joins another
    // face.
    let name = |faces: &[&[i64]]| {
        faces
            .iter()
            .map(|faces| recipe_operand_reference(2, "side", 7, faces))
            .collect::<Vec<_>>()
    };
    for (faces, completes) in [
        ([&[11][..], &[11][..]], true),
        ([&[11][..], &[11, 12][..]], false),
    ] {
        let mut references = vec![recipe_operand_reference(1, "top", 7, &[10])];
        references.extend(name(&faces));
        operands[2].recipe_references = references;
        let expected = if completes {
            GroupEdges::state(1, [17, 18, 19]).assumed()
        } else {
            GroupEdges::Unread
        };
        assert_eq!(read(&operands), [expected]);
    }
    operands[2].recipe_references.clear();
    // A second face has the first name of the last member.
    operands[2].recipe_reference_contexts[0]
        .preceding_faces
        .push(cadmpeg_ir::ids::FaceId::mint("f3d:brep:entity#12").expect("identity grammar"));
    assert_eq!(read(&operands), [GroupEdges::Unread]);
}

#[test]
fn a_divided_edge_and_an_edge_that_two_members_name_complete_one_set() {
    // The blend 20 replaces both pieces, one of them on a consumed face. The
    // members 54 and 58 named the pieces of edge 19, which is one edge now.
    let states = divided((0.0, [6.0, 10.0]), [0.0, 10.0]);
    let seen = seen_with_removed(&states, &[14]);
    let operands = [
        member_with_four_faces_at_an_end(54, 19),
        member(50, &TIED),
        member(58, &[19]),
    ];
    let members: [(u32, &[i64]); 3] = [(54, &[19]), (50, &TIED), (58, &[19])];
    let stated = GroupEdges::State {
        state_id: 1,
        slots: vec![19],
        unresolved: vec!["f3d:Design/BulkStream.dat:edge-operand#50".into()],
        inferred: false,
    };
    let (edges, losses) = completed_of(&[(&members, stated, 3.0)], Some(seen), &operands, &[]);
    assert_eq!(edges, [GroupEdges::state(1, [19, 17, 18]).assumed()]);
    assert_eq!(losses, [treated_pieces_note(&group(43, &[54, 50, 58]))]);
}

/// A member whose recipe names `edges` with its selectors alone, in a feature
/// that deletes the edges `deleted`.
fn selector_member(record_index: u32, edges: &[i64], deleted: &[i64]) -> DesignEdgeOperand {
    let mut operand = member(record_index, &[]);
    operand.recipe_program.clear();
    operand.recipe_structure = None;
    operand.recipe_reference_contexts.clear();
    operand.recipe_selectors = vec![DesignEdgeRecipeSelectorContext {
        selector: 0,
        clauses: Vec::new(),
        incidence_matching_edge_slots: edges.to_vec(),
        boundary_count_matching_edge_slots: Vec::new(),
    }];
    operand.transition_deleted_edge_slots = deleted.to_vec();
    operand
}

/// The one set of a fillet whose members have the edges `candidates` by their
/// selectors alone, where the feature deletes `deleted` and a blend replaces
/// each edge of `blended`.
fn selected_by_selectors(
    candidates: &[&[i64]],
    deleted: &[i64],
    blended: &[i64],
) -> (Vec<GroupEdges>, Vec<LossNote>) {
    let members = (50..).zip(candidates.iter().copied()).collect::<Vec<_>>();
    let operands = members
        .iter()
        .map(|(record, edges)| selector_member(*record, edges, deleted))
        .collect::<Vec<_>>();
    let blends = blended
        .iter()
        .map(|edge| (*edge, Some(3.0)))
        .collect::<Vec<_>>();
    let set = (&members[..], GroupEdges::Unread, 3.0);
    completed_of(&[set], Some(found(&blends, &[])), &operands, &[])
}

#[test]
fn members_whose_candidates_close_take_the_edge_set() {
    let candidates: [&[i64]; 4] = [&[11, 12], &[11, 12], &[13, 14], &[13, 14]];
    let deleted = [11, 12, 13, 14, 15];
    let (edges, losses) = selected_by_selectors(&candidates, &deleted, &deleted);
    assert_eq!(edges, [GroupEdges::state(1, [11, 12, 13, 14]).assumed()]);
    assert_eq!(
        losses,
        [distinct_members_note(&group(43, &[50, 51, 52, 53]))]
    );

    // No blend replaces edge 14.
    let (edges, losses) = selected_by_selectors(&candidates, &deleted, &[11, 12, 13]);
    assert_eq!(edges, [GroupEdges::Unread]);
    assert!(losses.is_empty());
}

#[test]
fn edges_that_only_selectors_name_leave_another_set_its_own() {
    let seen = found(&[17, 18, 19].map(|edge| (edge, Some(3.0))), &[]);
    let selected: [(u32, &[i64]); 2] = [(58, &[]), (62, &[])];
    let operands = [
        member(50, &TIED),
        member(54, &TIED),
        selector_member(58, &[18, 19], &[17, 18, 19]),
        selector_member(62, &[18, 19], &[17, 18, 19]),
    ];
    let (edges, losses) = completed_of(
        &[tied_set(), (&selected, GroupEdges::Unread, 3.0)],
        Some(seen),
        &operands,
        &[],
    );
    assert_eq!(
        edges,
        [GroupEdges::state(1, TIED).assumed(), GroupEdges::Unread]
    );
    assert_eq!(losses, [first_side_pair_note(&group(43, &[50, 54]))]);
}

#[test]
fn members_whose_candidates_leave_a_choice_of_set_take_none() {
    let open: [(&[&[i64]], &[i64]); 3] = [
        // Two members, three edges.
        (&[&[11, 12], &[12, 13]], &[11, 12, 13]),
        // Two members that only one edge can take.
        (&[&[11], &[11], &[12, 13]], &[11, 12, 13, 14]),
        // A candidate that the transition keeps.
        (
            &[&[11, 12, 13], &[11, 12, 13], &[11, 12, 13]],
            &[11, 12, 14, 15],
        ),
    ];
    for (candidates, deleted) in open {
        let blended = [11, 12, 13, 14, 15];
        let (edges, losses) = selected_by_selectors(candidates, deleted, &blended);
        assert_eq!(edges, [GroupEdges::Unread], "{candidates:?}");
        assert!(losses.is_empty(), "{candidates:?}");
    }
}

#[test]
fn a_partial_fillet_group_closes_the_members_left_with_as_many_edges() {
    let deleted = [21, 22, 23, 24, 25];
    let mut settled = selector_member(50, &[], &deleted);
    settled.recipe_selectors.clear();
    settled.resolved_edge_slot = Some(21);
    let operands = [
        settled,
        selector_member(51, &[21, 22, 23], &deleted),
        selector_member(52, &[21, 22, 23], &deleted),
        selector_member(53, &[24, 25], &deleted),
    ];
    let members: [(u32, &[i64]); 4] = [(50, &[]), (51, &[]), (52, &[]), (53, &[])];
    let stated = GroupEdges::State {
        state_id: 1,
        slots: vec![21],
        unresolved: operands[1..].iter().map(|op| op.id.clone()).collect(),
        inferred: false,
    };
    let blends = deleted.map(|edge| (edge, Some(3.0)));
    let (edges, closed_members, losses) = completed_with_members(
        &[(&members, stated.clone(), 3.0)],
        Some(found(&blends, &[])),
        &operands,
        &[],
    );
    assert_eq!(edges, [stated.assumed()]);
    let mut bound = [group(43, &[50, 51, 52, 53])];
    assert_eq!(losses, [distinct_members_note(&bound[0])]);
    assert_eq!(
        losses[0].code.local_code(),
        "history.edge-selection-distinct-members-assumed"
    );

    let [edges] = <[GroupEdges; 1]>::try_from(edges).unwrap();
    let selected = HashMap::from([(bound[0].id.clone(), edges)]);
    let mut bind_losses = Vec::new();
    bind(
        &mut bound,
        &BindInputs {
            scopes: &[scope()],
            histories: &[],
            scope_histories: &HashMap::new(),
            selected: &selected,
            operands: &operands,
            identities: &[],
            equal_radius_blend_groups: &HashSet::new(),
            closed_members: &closed_members,
        },
        &mut bind_losses,
    );
    assert!(bind_losses.is_empty());
    let selection = bound[0].selected.as_ref().expect("partial selection");
    assert_eq!(selection.member_slots, [Some(21), Some(22), Some(23), None]);
    assert!(selection.slots.is_empty());
    assert!(selection.inferred);
    assert_eq!(
        selection.member_evidence[3],
        Some(DesignMemberEvidence::Unresolved(DesignUnresolvedMember {
            reason: DesignUnresolvedMemberReason::MultipleCandidates,
            candidate_slots: vec![24, 25],
        }))
    );
}

/// The members of a set that states edge 21 for its first member, with two members
/// that share edges 17 and 18 and one that can take several edges.
fn partial_set() -> (Vec<DesignEdgeOperand>, GroupEdges) {
    let mut operands = vec![
        member(50, &[21]),
        member(54, &TIED),
        member(58, &TIED),
        member(62, &[22, 23]),
    ];
    for operand in &mut operands {
        operand.transition_deleted_edge_slots = vec![17, 18, 21, 22, 23];
    }
    let stated = GroupEdges::State {
        state_id: 1,
        slots: vec![21],
        unresolved: operands[1..].iter().map(|op| op.id.clone()).collect(),
        inferred: false,
    };
    (operands, stated)
}

const PARTIAL_MEMBERS: [(u32, &[i64]); 4] = [(50, &[]), (54, &[]), (58, &[]), (62, &[])];

#[test]
fn a_partial_group_stays_open_where_its_transition_or_another_set_excludes_the_edges() {
    let (operands, stated) = partial_set();
    let set = || (&PARTIAL_MEMBERS[..], stated.clone(), 3.0);
    let (edges, members, _) =
        completed_with_members(&[set()], Some(ReplacedEdges::default()), &operands, &[]);
    assert_eq!(edges, [stated.clone().assumed()]);
    assert_eq!(
        members["f3d:Design/BulkStream.dat:group#43"],
        [Some(21), Some(17), Some(18), None]
    );

    // Edge 18 runs along a new face that replaces no edge there.
    let (edges, members, losses) =
        completed_with_members(&[set()], Some(found(&[], &[18])), &operands, &[]);
    assert_eq!(edges, [stated.clone()]);
    assert!(members.is_empty() && losses.is_empty());

    // Another set has edge 18.
    let own: [(u32, &[i64]); 1] = [(66, &[18])];
    let other = GroupEdges::state(1, [18]);
    let mut with_other = operands.clone();
    with_other.push(member(66, &[18]));
    let (edges, members, losses) = completed_with_members(
        &[set(), (&own, other.clone(), 3.0)],
        Some(ReplacedEdges::default()),
        &with_other,
        &[],
    );
    assert_eq!(edges, [stated.clone(), other]);
    assert!(members.is_empty() && losses.is_empty());
}

#[test]
fn a_group_with_a_lost_edge_reference_takes_no_candidates() {
    let deleted = [11, 12];
    let operands = [50, 51].map(|record| selector_member(record, &deleted, &deleted));
    let members: [(u32, &[i64]); 2] = [(50, &[]), (51, &[])];
    let sets: [Set<'_>; 1] = [(&members, GroupEdges::Unread, 3.0)];
    let shown = found(&deleted.map(|edge| (edge, Some(3.0))), &[]);
    let mut groups = groups_of(&sets);
    for (lost, expected) in [
        (false, GroupEdges::state(1, deleted).assumed()),
        (true, GroupEdges::Unread),
    ] {
        if lost {
            groups[0].lost_edge_references = vec!["f3d:Design/BulkStream.dat:lost-edge#1".into()];
        }
        let (edges, _, losses) =
            completed_groups(&groups, &sets, true, Some(shown.clone()), &operands, &[]);
        assert_eq!(edges, [expected]);
        assert_eq!(losses.is_empty(), lost);
    }

    let (operands, stated) = partial_set();
    let sets: [Set<'_>; 1] = [(&PARTIAL_MEMBERS, stated.clone(), 3.0)];
    let mut groups = groups_of(&sets);
    groups[0].lost_edge_references = vec!["f3d:Design/BulkStream.dat:lost-edge#1".into()];
    let shown = Some(ReplacedEdges::default());
    let (edges, members, losses) = completed_groups(&groups, &sets, true, shown, &operands, &[]);
    assert_eq!(edges, [stated]);
    assert!(members.is_empty() && losses.is_empty());
}

#[test]
fn a_partial_chamfer_group_keeps_its_unresolved_members() {
    let (operands, stated) = partial_set();
    let sets: [Set<'_>; 1] = [(&PARTIAL_MEMBERS, stated.clone(), 3.0)];
    let shown = Some(ReplacedEdges::default());
    let (edges, members, losses) =
        completed_groups(&groups_of(&sets), &sets, false, shown, &operands, &[]);
    assert_eq!(edges, [stated]);
    assert!(members.is_empty() && losses.is_empty());
}

#[test]
fn the_last_open_member_completes_its_group() {
    // The identity of the first member names edge 21, its recipe no edge that
    // the feature treats.
    let deleted = [21, 22, 24, 25];
    let operands = [
        selector_member(50, &[24, 25], &deleted),
        selector_member(51, &[21, 22], &deleted),
    ];
    let stated = GroupEdges::State {
        state_id: 1,
        slots: vec![21],
        unresolved: vec![operands[1].id.clone()],
        inferred: false,
    };
    let members: [(u32, &[i64]); 2] = [(50, &[]), (51, &[])];
    let (edges, members, losses) = completed_with_members(
        &[(&members, stated, 3.0)],
        Some(found(&[(21, Some(3.0)), (22, Some(3.0))], &[])),
        &operands,
        &[identity(50, 21)],
    );
    assert_eq!(edges, [GroupEdges::state(1, [21, 22]).assumed()]);
    let group = group(43, &[50, 51]);
    assert_eq!(members[&group.id], [None, Some(22)]);
    assert_eq!(losses, [distinct_members_note(&group)]);
}

#[test]
fn a_resolved_member_joins_the_candidates_only_in_the_state_of_the_feature() {
    let deleted = [11, 12, 13];
    let blends = deleted.map(|edge| (edge, Some(3.0)));
    let members: [(u32, &[i64]); 3] = [(50, &[]), (51, &[]), (52, &[])];
    for (state, completes) in [(None, true), (Some(1), true), (Some(2), false)] {
        let mut resolved = selector_member(50, &[13], &deleted);
        resolved.resolved_edge_slot = Some(13);
        resolved.recipe_state_id = state;
        let operands = [
            resolved,
            selector_member(51, &[11, 12], &deleted),
            selector_member(52, &[11, 12], &deleted),
        ];
        let set = (&members[..], GroupEdges::Unread, 3.0);
        let (edges, losses) = completed_of(&[set], Some(found(&blends, &[])), &operands, &[]);
        let expected = if completes {
            GroupEdges::state(1, deleted).assumed()
        } else {
            GroupEdges::Unread
        };
        assert_eq!(edges, [expected], "{state:?}");
        assert_eq!(losses.is_empty(), !completes);

        // A set without an unresolved member has no candidates to share.
        let set = (&members[..1], GroupEdges::Unread, 3.0);
        let (edges, losses) = completed_of(&[set], Some(found(&blends, &[])), &operands, &[]);
        assert_eq!(edges, [GroupEdges::Unread], "{state:?}");
        assert!(losses.is_empty());
    }
}

fn open(edges: &[i64]) -> Option<BTreeSet<i64>> {
    Some(edges.iter().copied().collect())
}

#[test]
fn members_close_on_the_edges_that_other_members_leave() {
    let shared = open(&[30, 31, 32, 33]);
    let member_slots = [None, Some(33), None, None];
    let candidates = [shared.clone(), None, shared.clone(), shared];
    assert_eq!(
        closed_member_slots(&member_slots, &candidates, true),
        [Some(30), Some(33), Some(31), Some(32)]
    );
    // The members of a set without one radius are not interchangeable.
    assert_eq!(
        closed_member_slots(&member_slots, &candidates, false),
        member_slots
    );
}

#[test]
fn a_closed_member_narrows_the_members_that_share_its_edge() {
    for interchangeable in [true, false] {
        assert_eq!(
            closed_member_slots(
                &[None, None, Some(2)],
                &[open(&[1, 3]), open(&[1, 2]), None],
                interchangeable,
            ),
            [Some(3), Some(1), Some(2)]
        );
    }
}

#[test]
fn members_that_leave_a_choice_of_edges_take_none() {
    // Fewer members than edges, more members than edges, a member with a
    // candidate outside the others' set, and two members with one sole edge.
    for candidates in [
        vec![open(&[1, 2, 3]), open(&[1, 2, 3])],
        vec![open(&[1, 2]), open(&[1, 2]), open(&[1, 2])],
        vec![open(&[1, 2]), open(&[2, 3])],
        vec![open(&[1]), open(&[1]), open(&[2])],
    ] {
        let members = vec![None; candidates.len()];
        assert_eq!(
            closed_member_slots(&members, &candidates, true),
            members,
            "{candidates:?}"
        );
    }
}
