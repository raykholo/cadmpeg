// SPDX-License-Identifier: Apache-2.0
//! The common operand face of a termination group in the state before its
//! Extrude.

use super::*;
use crate::design::decode::operands::limit_places::{ConfirmedEnd, LimitPlace};
use crate::design::scope_members::OperandPlaces;
use crate::history::extrude_target::Target;
use crate::loss::F3dLossCode;
use crate::test_support::extrusion::group;
use crate::test_support::history::{
    bounded_face_operand, box_topology, delta_state, history_scope, recipe_operand_reference,
    set_nodes_of_first_operand,
};
use cadmpeg_f3d_native::history_records::{
    AsmEntityVersion, AsmHistoricalCarrierBinding, AsmHistoricalPlane,
};
use cadmpeg_f3d_native::records::feature::extrude::limit_face::DesignOccurrencePlace;
use cadmpeg_f3d_native::records::sketch_placement::SketchPlacementMatrix;

/// The face of the prefix operand that both nodes name.
const COMMON: i64 = 20;
const X: Vector3 = Vector3 {
    x: 1.0,
    y: 0.0,
    z: 0.0,
};
const Z: Vector3 = Vector3 {
    x: 0.0,
    y: 0.0,
    z: 1.0,
};

/// An Extrude along Z that ends at a group of one operand, whose two recipe
/// nodes both name the prefix operand of the face [`COMMON`].
struct End {
    scope: DesignParameterScope,
    group: DesignConstructionOperandGroup,
    operand: DesignFaceOperand,
    history: AsmHistory,
}

/// The end whose face lies in a plane with the normal `facing`.
fn end(facing: Vector3) -> End {
    let mut topology = box_topology();
    let surface = COMMON + 10_000;
    topology.surfaces.push(surface);
    topology.face_surfaces.push(AsmHistoricalCarrierBinding {
        entity: COMMON,
        carrier: surface,
    });
    topology.surface_planes.push(AsmHistoricalPlane {
        surface,
        origin: Point3::new(0.0, 0.0, 4.0),
        normal: facing,
    });
    let versions = topology
        .faces
        .iter()
        .map(|face| AsmEntityVersion {
            entity_ref: *face,
            record_ref: *face,
        })
        .collect::<Vec<_>>();
    let states = [2, 1]
        .into_iter()
        .map(|state_id| {
            (
                delta_state(
                    format!("f3d:history:state#{state_id}"),
                    "f3d:history",
                    state_id,
                ),
                Some(topology.clone()),
                versions.clone(),
            )
        })
        .collect();
    let mut operand = bounded_face_operand(vec![
        recipe_operand_reference(0, "a", 300, &[COMMON]),
        recipe_operand_reference(1, "b", 300, &[10]),
        recipe_operand_reference(2, "c", 300, &[30]),
    ]);
    set_nodes_of_first_operand(&mut operand, &[1, 2]);
    End {
        scope: history_scope(
            "f3d:Design/BulkStream.dat:design-parameter-scope#42",
            DesignFeatureKind::Extrude,
            42,
            Some(2),
            Some(1),
        ),
        group: group(
            42,
            100,
            &[110],
            DesignConstructionOperandRole::ExtrudeFaces {
                encoding: DesignExtrudeFaceEncoding::Faces,
                usage: DesignExtrudeFaceRole::Termination,
            },
        ),
        operand,
        history: crate::test_support::history::history(
            "f3d:history".into(),
            0,
            None,
            false,
            states,
        ),
    }
}

impl End {
    fn to_face(&self) -> TravelEnd {
        TravelEnd::Faces {
            group: self.group.id.clone(),
            offset: Some(0.0),
        }
    }

    /// Bind the end of an Extrude with `sides`, and give the faces of its
    /// operand and the faces that the common operand gives.
    fn bind(
        &mut self,
        sides: TravelSides,
        targets: &Targets,
        limits: &HashMap<String, LimitPlaces>,
    ) -> (Vec<i64>, Vec<i64>) {
        let profile = ProfileRef::Planar(PlanarProfileRef::Sketch(
            SketchId::mint("f3d:test:sketch#1").unwrap(),
        ));
        let travel = travel_of(DesignExtrudeOperation::Join, sides);
        let common = bind(
            &[extrusion(&self.scope, profile, travel)],
            &[],
            &mut Inputs {
                resolution: ExtrudeFaceResolution {
                    places: &OperandPlaces::of(std::slice::from_ref(&self.operand)),
                    faces: &[],
                    surfaces: &[],
                    groups: std::slice::from_ref(&self.group),
                    operands: std::slice::from_mut(&mut self.operand),
                    linear_tolerance: LINEAR_TOLERANCE,
                    angular_tolerance: ANGULAR_TOLERANCE,
                },
                targets,
                limits,
                normals: &HashMap::from([(self.scope.id.clone(), Z)]),
                histories: std::slice::from_ref(&self.history),
                scope_histories: &HashMap::new(),
            },
        )
        .unwrap();
        (
            self.operand.resolved_face_slots.clone(),
            common.iter().map(|common| common.face).collect(),
        )
    }

    fn both_sides(&self) -> [TravelSides; 2] {
        [
            TravelSides::Two(self.to_face(), distance(4.0)),
            TravelSides::Two(distance(4.0), self.to_face()),
        ]
    }
}

#[test]
fn a_side_of_two_ends_at_the_common_operand_face() {
    for side in 0..2 {
        let mut end = end(Z);
        let sides = end.both_sides()[side].clone();
        assert_eq!(
            end.bind(sides, &Targets::new(), &HashMap::new()),
            (vec![COMMON], vec![COMMON])
        );
    }
}

#[test]
fn a_common_operand_face_along_the_travel_ends_no_side() {
    let none = (Vec::new(), Vec::new());
    for side in 0..2 {
        let mut end = end(X);
        let sides = end.both_sides()[side].clone();
        assert_eq!(end.bind(sides, &Targets::new(), &HashMap::new()), none);
    }
    let mut end = end(X);
    let sides = TravelSides::One(end.to_face());
    assert_eq!(end.bind(sides, &Targets::new(), &HashMap::new()), none);
}

#[test]
fn a_target_without_a_face_keeps_the_common_operand_face_out() {
    let mut end = end(Z);
    let targets = Targets::from([(
        end.scope.id.clone(),
        Target {
            group: end.group.id.clone(),
            face: None,
        },
    )]);
    let sides = TravelSides::One(end.to_face());
    assert_eq!(
        end.bind(sides, &targets, &HashMap::new()),
        (Vec::new(), Vec::new())
    );
}

#[test]
fn an_end_in_another_component_has_no_common_operand_face() {
    let place = |context: &str| LimitPlace {
        context: context.to_owned().try_into().unwrap(),
        place: DesignOccurrencePlace {
            keys: vec![context.to_owned().try_into().unwrap()],
            placement: SketchPlacementMatrix::IDENTITY,
        },
    };
    let mut end = end(Z);
    let limits = HashMap::from([(
        end.group.id.clone(),
        LimitPlaces {
            own: place("11111111-1111-1111-1111-111111111111"),
            target: place("22222222-2222-2222-2222-222222222222"),
            confirmed: Some(ConfirmedEnd { own_copy: None }),
        },
    )]);
    let [sides, _] = end.both_sides();
    assert_eq!(
        end.bind(sides, &Targets::new(), &limits),
        (Vec::new(), Vec::new())
    );
}

#[test]
fn only_an_operand_that_keeps_its_common_operand_face_is_charged() {
    let mut operand = end(Z).operand;
    let common = [CommonOperandFace {
        operand: operand.id.clone(),
        face: COMMON,
    }];
    for (slots, charged) in [(vec![COMMON], 1), (vec![10], 0), (Vec::new(), 0)] {
        operand.resolved_face_slots = slots;
        let losses = CommonOperandFace::charge(&common, std::slice::from_ref(&operand));
        assert_eq!(losses.len(), charged);
        assert!(losses.iter().all(|loss| {
            loss.code == F3dLossCode::FeatureExtrudeFaceRecipeCommonOperandAssumed.kind()
        }));
    }
}
