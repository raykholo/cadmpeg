// SPDX-License-Identifier: Apache-2.0
//! Which way a Revolve axis runs against the turn of a planar face profile.
//!
//! A profile that is a face of the preceding state has the outward normal of
//! the face as its normal. The turn carries the face toward that normal, so
//! the side of the axis on which the boundary of the face lies directs the
//! axis.

use std::collections::HashMap;

use cadmpeg_core::CodecError;
use cadmpeg_ir::features::profiles::{PlanarProfileRef, ProfileRef};
use cadmpeg_ir::features::{Feature, FeatureDefinition, FeatureOperation};
use cadmpeg_ir::math::{Point3, Vector3};

use crate::design::feature_project::revolve::oriented_axis_in_plane;
use crate::history_records::{AsmHistoricalRelation, AsmHistoricalTopology, AsmHistory};
use crate::records::feature::scope::DesignParameterScope;
use crate::records::topology::construction::DesignConstructionOperandGroup;
use crate::records::topology::face::DesignFaceOperand;

/// Two outward normals that differ by less than this agree.
const EPS_SAME_NORMAL: f64 = 1.0e-9;

/// The arenas that bind and orient Revolve face profiles.
pub(crate) struct FaceProfileInputs<'a> {
    pub(crate) scopes: &'a [DesignParameterScope],
    pub(crate) groups: &'a [DesignConstructionOperandGroup],
    pub(crate) operands: &'a [DesignFaceOperand],
    pub(crate) histories: &'a [AsmHistory],
    pub(crate) scope_histories: &'a HashMap<String, String>,
    /// Linear and angular tolerance.
    pub(crate) tolerances: (f64, f64),
}

/// Give each Revolve whose profile group is native the planar faces of its
/// preceding state that the group selects. For a partial turn about an axis,
/// direct the axis from the plane and the boundary of those faces; the axis
/// stays unplaced when they show no side.
pub(crate) fn bind_face_profiles(
    features: &mut [Feature],
    input: &FaceProfileInputs<'_>,
) -> Result<(), CodecError> {
    for feature in features {
        let Some(scope) = feature
            .native_ref
            .as_deref()
            .and_then(|native| input.scopes.iter().find(|scope| scope.id == native))
        else {
            continue;
        };
        let state = super::face_selections::face_selection_state(
            feature,
            input.scopes,
            input.scope_histories,
            input.histories,
        );
        let reversed = matches!(
            scope.payload(),
            crate::records::feature::scope::DesignScopePayload::Revolve(Some(
                crate::records::feature::path_features::DesignRevolveConstruction {
                    reversed: true,
                    ..
                }
            ))
        );
        let feature_id = feature.id.clone();
        let mut failure = None;
        feature.evaluation.edit(|definition, _| {
            let FeatureDefinition::Operation(FeatureOperation::Revolve { construction, .. }) =
                definition
            else {
                return;
            };
            if let Some(PlanarProfileRef::Native(group)) = construction.profile() {
                let Some(group) = input.groups.iter().find(|held| held.id == *group) else {
                    return;
                };
                match crate::design::face_resolve::resolved_profile_face_group(
                    scope,
                    group,
                    input.operands,
                ) {
                    Ok(Some(ProfileRef::Planar(
                        profile @ PlanarProfileRef::HistoricalFaces { .. },
                    ))) => {
                        if let Some(held) = construction.profile_mut() {
                            *held = profile;
                        }
                    }
                    Ok(_) => return,
                    Err(error) => {
                        failure = Some(error);
                        return;
                    }
                }
            }
            let Some(PlanarProfileRef::HistoricalFaces {
                state: profile_state,
                faces,
                ..
            }) = construction.profile()
            else {
                return;
            };
            if is_full_turn(construction) {
                return;
            }
            let Some(axis) = construction.axis().cloned() else {
                return;
            };
            let slots = faces
                .as_slice()
                .iter()
                .map(|face| face.as_str().rsplit_once(':')?.1.parse::<i64>().ok())
                .collect::<Option<Vec<_>>>();
            let oriented = state.zip(slots).and_then(|(state, slots)| {
                if *profile_state
                    != crate::ids::feature_input_topology_id(&feature_id, state.previous_state_id)
                {
                    return None;
                }
                let history = input.histories.get(state.history)?;
                let topology = history.topology(history.states().get(state.previous)?)?;
                let (normal, points) = face_plane_points(topology, &slots)?;
                oriented_axis_in_plane(&axis, normal, points, reversed, input.tolerances)
            });
            construction.set_axis(oriented);
        });
        if let Some(error) = failure {
            return Err(error);
        }
    }
    Ok(())
}

/// Whether the extent of a Revolve is exactly one full turn.
fn is_full_turn(construction: &cadmpeg_ir::features::revolve::RevolveConstruction) -> bool {
    use cadmpeg_ir::features::extents::AngularTermination;
    use cadmpeg_ir::features::revolve::RevolveExtent;
    matches!(
        construction.extent(),
        Some(RevolveExtent::OneSided {
            termination: AngularTermination::Angle { angle },
        }) if *angle == cadmpeg_ir::scalar::PositiveAngle::FULL_TURN
    )
}

/// The common outward normal of the planar faces `slots` of `topology`, with
/// the boundary points of those faces.
fn face_plane_points(
    topology: &AsmHistoricalTopology,
    slots: &[i64],
) -> Option<(Vector3, Vec<Point3>)> {
    let mut normal: Option<Vector3> = None;
    let mut points = Vec::new();
    for slot in slots {
        let outward = super::extrude_start_offset::historical_outward(topology, *slot)?.unit()?;
        match normal {
            None => normal = Some(outward),
            Some(held) if 1.0 - held.dot(outward) <= EPS_SAME_NORMAL => {}
            Some(_) => return None,
        }
        points.extend(face_points(topology, *slot));
    }
    Some((normal?, points))
}

/// The vertices of the boundary of a face, and the interior sample of each of
/// its edges.
fn face_points(topology: &AsmHistoricalTopology, face: i64) -> Vec<Point3> {
    let members = |rows: &'_ [AsmHistoricalRelation], owner: i64| -> Vec<i64> {
        rows.iter()
            .filter(|row| row.owner_ref == owner)
            .flat_map(|row| row.member_refs.iter().copied())
            .collect()
    };
    let position = |vertex: i64| {
        let point = topology
            .vertex_points
            .iter()
            .find(|binding| binding.entity == vertex)?
            .carrier;
        topology
            .point_positions
            .iter()
            .find(|held| held.point == point)
            .map(|held| held.position)
    };
    let mut points = Vec::new();
    for face_loop in members(&topology.face_loops, face) {
        for coedge in members(&topology.loop_coedges, face_loop) {
            for row in topology
                .coedge_topology
                .iter()
                .filter(|row| row.coedge == coedge)
            {
                for ends in topology
                    .edge_vertices
                    .iter()
                    .filter(|ends| ends.edge == row.edge)
                {
                    points.extend(
                        [ends.start_vertex, ends.end_vertex]
                            .into_iter()
                            .filter_map(position),
                    );
                }
                points.extend(
                    topology
                        .edge_samples
                        .iter()
                        .filter(|sample| sample.edge == row.edge)
                        .map(|sample| sample.interior),
                );
            }
        }
    }
    points
}

#[cfg(test)]
mod tests;
