// SPDX-License-Identifier: Apache-2.0
//! Thin walls in the pinned design layer.

use std::collections::HashMap;

use cadmpeg_ir::design::dimension::Dimension;
use cadmpeg_ir::design::ops::sketch::EntityDefinition;
use cadmpeg_ir::design::ops::swept::Extrude;
use cadmpeg_ir::design::options::{BodyForm, NativeOption, Thickness, ThinWall, WallSide};
use cadmpeg_ir::design::parameter::DesignParameter;
use cadmpeg_ir::design::selection::{OrderedSelection, PickTarget, Picks};
use cadmpeg_ir::design::units::{Quantity, ValueKind};

use super::super::parameters::OwnerPlace;
use super::super::sketch::Sketches;
use crate::records::feature::extrude::DesignExtrudeWallLocation;
use crate::records::feature::scope::DesignParameterScope;

pub(super) fn bind(
    extrude: &mut Extrude,
    scope: Option<&DesignParameterScope>,
    parameters: &[&DesignParameter],
    places: &HashMap<String, OwnerPlace>,
    sketches: &Sketches,
    losses: &mut Vec<cadmpeg_ir::report::loss::LossNote>,
    stored_profile: Option<OrderedSelection>,
) {
    let Some(scope) = scope else { return };
    let roles = [
        (
            "Side1WallThickness",
            cadmpeg_ir::codec_name!("f3d:Side1WallThickness"),
        ),
        (
            "Side2WallThickness",
            cadmpeg_ir::codec_name!("f3d:Side2WallThickness"),
        ),
    ];
    let has_role = |parameter: &&DesignParameter, role: &str| {
        parameter.kind == ValueKind::Quantity(Quantity::LENGTH)
            && matches!(parameter.source_settings.get(&cadmpeg_ir::codec_name!("f3d:role")), Some(NativeOption::Text(Dimension::Literal(value))) if value.as_str() == role)
    };
    let held = roles
        .iter()
        .any(|(role, _)| parameters.iter().any(|parameter| has_role(parameter, role)));
    if scope.extrude_walls().is_some_and(|walls| !walls.thin)
        || (!held && scope.extrude_walls().is_none())
    {
        return;
    }
    for (role, key) in &roles {
        let mut candidates = parameters
            .iter()
            .filter(|parameter| has_role(parameter, role));
        if let (Some(parameter), None) = (candidates.next(), candidates.next()) {
            extrude.native_options.insert(
                key.clone(),
                NativeOption::Length(Dimension::Parameter(parameter.id.clone())),
            );
        }
    }
    let Some(walls) = scope.extrude_walls() else {
        if extrude.output.body == Some(BodyForm::Solid) {
            extrude.output.body = Some(BodyForm::Thin(ThinWall {
                thickness: Thickness::Native(cadmpeg_core::nonblank_literal!("f3d:wall")),
                ends: None,
                corner_round: None,
            }));
            losses.push(crate::loss::F3dLossCode::FeatureExtrudeThinWallNative.note(
                "The thin-wall block is not located; wall parameters stay in native options.",
            ));
        }
        return;
    };
    if let Some(profile) = stored_profile.filter(|profile| {
        matches!(&profile.picks, Picks::Named(picks) if !picks.as_slice().is_empty() && picks.as_slice().iter().all(|pick| matches!(pick.target, PickTarget::SketchEntity(_) | PickTarget::SketchRegion { .. })))
    }) {
        extrude.profile = profile;
    }
    let mut sides = None;
    let mut regions = false;
    if let Picks::Named(picks) = &extrude.profile.picks {
        regions = !picks.as_slice().is_empty()
            && picks
                .as_slice()
                .iter()
                .all(|pick| matches!(pick.target, PickTarget::SketchRegion { .. }));
        let curves: Option<Vec<_>> = picks
            .as_slice()
            .iter()
            .map(|pick| {
                let PickTarget::SketchEntity(id) = &pick.target else {
                    return None;
                };
                let entity = sketches.entities.iter().find(|entity| entity.id == *id)?;
                match &entity.definition {
                    EntityDefinition::Free(curve) => Some(curve),
                    EntityDefinition::Defined { .. } => None,
                }
            })
            .collect();
        sides = curves.and_then(|curves| super::chain::wall_sides(&curves));
    }
    let mut thickness = None;
    for (index, (role, key, location_key)) in [
        (
            "Side1WallThickness",
            cadmpeg_ir::codec_name!("f3d:Side1WallThickness"),
            cadmpeg_ir::codec_name!("f3d:side1_wall_location"),
        ),
        (
            "Side2WallThickness",
            cadmpeg_ir::codec_name!("f3d:Side2WallThickness"),
            cadmpeg_ir::codec_name!("f3d:side2_wall_location"),
        ),
    ]
    .into_iter()
    .enumerate()
    {
        let stored = walls.sides[index];
        let mut candidates = parameters.iter().filter(|parameter| {
            parameter.kind == ValueKind::Quantity(Quantity::LENGTH)
                && matches!(parameter.source_settings.get(&cadmpeg_ir::codec_name!("f3d:role")), Some(NativeOption::Text(Dimension::Literal(value))) if value.as_str() == role)
                && parameter.native_ref.as_ref().and_then(|id| places.get(id)).is_some_and(|place| {
                    Some(place.owner_index) == stored.owner && crate::ids::native_stream(&scope.id) == Some(place.list.0.as_str())
                })
        });
        let parameter = match (candidates.next(), candidates.next()) {
            (Some(parameter), None) => *parameter,
            _ => {
                if stored.owner.is_some() {
                    losses
                        .push(crate::loss::F3dLossCode::FeatureExtrudeThinWallNative.note(
                            "The thin-wall owner has no unique thickness parameter binding.",
                        ));
                }
                continue;
            }
        };
        let value = Dimension::Parameter(parameter.id.clone());
        let raw = match stored.location {
            DesignExtrudeWallLocation::Side1 => 0,
            DesignExtrudeWallLocation::Center => 1,
            DesignExtrudeWallLocation::Side2 => 2,
        };
        let side = match (stored.location, regions, sides.as_ref()) {
            (DesignExtrudeWallLocation::Center, _, _) => None,
            (DesignExtrudeWallLocation::Side1, true, _) => Some(WallSide::Inside),
            (DesignExtrudeWallLocation::Side2, true, _) => Some(WallSide::Outside),
            (DesignExtrudeWallLocation::Side1, false, Some(sides)) => Some(sides[0].clone()),
            (DesignExtrudeWallLocation::Side2, false, Some(sides)) => Some(sides[1].clone()),
            _ => {
                losses.push(crate::loss::F3dLossCode::FeatureExtrudeThinWallNative.note("The profile has no resolved neutral wall side; the stored location stays in native options."));
                extrude.native_options.insert(
                    location_key.clone(),
                    NativeOption::Integer(Dimension::Literal(raw)),
                );
                Some(WallSide::Native(if index == 0 {
                    cadmpeg_core::nonblank_literal!("f3d:side1_wall_location")
                } else {
                    cadmpeg_core::nonblank_literal!("f3d:side2_wall_location")
                }))
            }
        };
        if index == 0 {
            extrude.native_options.remove(&key);
            thickness = Some(match side {
                None => Thickness::Symmetric(value),
                Some(side) => Thickness::OneSide {
                    value: Some(value),
                    side: Some(side),
                },
            });
        } else {
            extrude.native_options.insert(
                key,
                NativeOption::Length(Dimension::Parameter(parameter.id.clone())),
            );
            extrude
                .native_options
                .insert(location_key, NativeOption::Integer(Dimension::Literal(raw)));
            losses.push(crate::loss::F3dLossCode::FeatureExtrudeThinWallNative.note("The second extent wall stays in native options because the pinned ThinWall has no start wall field."));
        }
    }
    if extrude.output.body == Some(BodyForm::Solid) {
        if thickness.is_none() {
            losses.push(
                crate::loss::F3dLossCode::FeatureExtrudeThinWallNative.note(
                    "The first extent wall has no bound thickness; the wall form stays native.",
                ),
            );
        }
        extrude.output.body = Some(BodyForm::Thin(ThinWall {
            thickness: thickness
                .unwrap_or_else(|| Thickness::Native(cadmpeg_core::nonblank_literal!("f3d:wall"))),
            ends: None,
            corner_round: None,
        }));
    }
}
