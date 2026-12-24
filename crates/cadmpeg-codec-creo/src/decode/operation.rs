// SPDX-License-Identifier: Apache-2.0
//! The operation of a feature, as the decoder reads it from the rows.
//!
//! Each operand has a field of its own. A producer states an operation in the
//! unit of the file; [`Operation::read`] states its lengths in millimetres.

use std::collections::BTreeSet;

use cadmpeg_core::text::NonBlankString;
use cadmpeg_core::CodecError;
use cadmpeg_ir::design::construction::{FrameValue, PlaneValue};
use cadmpeg_ir::design::ids::FeatureId;
use cadmpeg_ir::design::ids::{SketchEntityId, SketchId};
use cadmpeg_ir::design::ops::sheet_metal::{HeightDatum, NormalSide};
use cadmpeg_ir::ids::{EdgeId, FaceId};
use cadmpeg_ir::math::{Point3, Vector3};
use cadmpeg_ir::scalar::{
    Angle, InteriorAngle, Length, NonNegativeLength, NonZeroLength, PositiveAngle, PositiveLength,
    PositiveReal,
};
use cadmpeg_ir::units::{FinitePoint3, NonzeroVector3};
use cadmpeg_ir::units::{Tolerances, UnitVector3};

use super::build::units::{
    scale_finite_point3, scale_length, scale_nonnegative_length, scale_nonzero_length,
    scale_positive_length,
};

/// The section a sweep consumes.
#[derive(Debug, Clone, PartialEq, Eq)]
pub(super) enum Profile {
    /// A section with at least one closed profile.
    Sketch(SketchId),
    /// The record of a section the decoder holds without a closed profile.
    Native(String),
    Unread,
}

/// The boundary of a fill.
#[derive(Debug, Clone, PartialEq, Eq)]
pub(super) enum FillBoundary {
    Sketch(SketchId),
    Unread,
}

/// Entities an operation names. The geometry ids are the file's own.
#[derive(Debug, Clone, PartialEq, Eq)]
pub(super) enum Operand<I> {
    /// Entities of the current geometry.
    Current {
        entities: Vec<I>,
        native: String,
    },
    /// Geometry ids of entities in the results of the features that generate
    /// them.
    Generated {
        entities: Vec<(FeatureId, u32)>,
        native: NonBlankString,
    },
    /// Geometry ids in source order, of which the current geometry holds some
    /// and no producer's result names the others.
    Partial {
        ids: Vec<u32>,
        native: NonBlankString,
    },
    /// The source's record of a selection whose entities are in no one state.
    Native(String),
    Unread,
}

pub(super) type Faces = Operand<FaceId>;
pub(super) type Edges = Operand<EdgeId>;

impl<I> Operand<I> {
    /// Entities in their producers' results, or the native record alone where
    /// it names no entity or one entity twice.
    pub(super) fn generated(entities: Vec<(FeatureId, u32)>, native: String) -> Self {
        let distinct = entities.iter().collect::<BTreeSet<_>>().len() == entities.len();
        match NonBlankString::new(native.clone()) {
            Some(native) if distinct && !entities.is_empty() => {
                Self::Generated { entities, native }
            }
            _ => Self::Native(native),
        }
    }

    /// The features in whose results the operand names entities.
    pub(super) fn producers(&self) -> impl Iterator<Item = &FeatureId> {
        match self {
            Self::Generated { entities, .. } => entities.as_slice(),
            Self::Current { .. } | Self::Partial { .. } | Self::Native(_) | Self::Unread => &[],
        }
        .iter()
        .map(|(feature, _)| feature)
    }
}

/// How a sweep changes the bodies of the model.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub(super) enum Effect {
    NewBody,
    Join,
    Cut,
    Unread,
}

impl Effect {
    /// Whether the decoder infers the effect. The file stores that a sweep
    /// adds material. That it starts a body or joins one follows from the
    /// features before it.
    pub(super) const fn is_inferred(self) -> bool {
        matches!(self, Self::NewBody | Self::Join)
    }
}

/// The depth of an extrusion about its section plane.
#[derive(Debug, Clone, Copy, PartialEq)]
pub(super) enum ExtrudeExtent {
    OneSided(NonZeroLength),
    /// The total depth of two equal sides.
    Symmetric(NonZeroLength),
    TwoSided {
        first: NonZeroLength,
        second: NonZeroLength,
    },
}

/// A resolved travel vector and an extent when its limits are established.
pub(super) type SweepTravel = (Option<ExtrudeExtent>, [f64; 3]);

/// The travel of an extrusion.
#[derive(Debug, Clone, Copy, PartialEq)]
pub(super) enum Travel {
    Vector(NonzeroVector3),
    /// A travel whose vector has no finite direction.
    Indefinite,
    /// The decoder reads no travel.
    Unread,
}

impl Travel {
    pub(super) fn new(direction: [f64; 3]) -> Self {
        NonzeroVector3::new(Vector3::from(direction)).map_or(Self::Indefinite, Self::Vector)
    }
}

#[derive(Debug, Clone, PartialEq)]
pub(super) struct Extrude {
    pub(super) profile: Profile,
    pub(super) travel: Travel,
    pub(super) extent: Option<ExtrudeExtent>,
    pub(super) measured_from_section: bool,
    pub(super) effect: Effect,
    /// Whether the result is a solid or a sheet.
    pub(super) solid: Option<bool>,
}

/// The axis of a revolution.
#[derive(Debug, Clone, Copy, PartialEq)]
pub(super) struct RevolutionAxis {
    pub(super) origin: FinitePoint3,
    pub(super) direction: NonzeroVector3,
}

#[derive(Debug, Clone, PartialEq)]
pub(super) struct Revolve {
    pub(super) profile: Profile,
    pub(super) axis: Option<RevolutionAxis>,
    pub(super) angle: Option<PositiveAngle>,
    pub(super) effect: Effect,
    /// Whether the result is a solid or a sheet.
    pub(super) solid: Option<bool>,
}

/// The path of a sweep.
#[derive(Debug, Clone, PartialEq)]
pub(super) enum SweepPath {
    /// Curves of a sketch.
    Sketch {
        sketch: SketchId,
        /// The curves of one connected run, in its order. `None` where a curve
        /// states no end points, so the path is the sketch.
        curves: Option<Vec<SketchEntityId>>,
    },
    /// The curve of a datum curve feature.
    DatumCurve(FeatureId),
}

/// One point of a datum curve.
#[derive(Debug, Clone, PartialEq)]
pub(super) struct DatumCurvePoint {
    pub(super) position: FinitePoint3,
    /// The datum point feature and point index that the curve's reference list
    /// names for this point.
    pub(super) datum: Option<(FeatureId, u32)>,
}

/// A section moved along one path.
#[derive(Debug, Clone, PartialEq)]
pub(super) struct Sweep {
    /// The record of the section the feature owns.
    pub(super) profile: Profile,
    /// The curves that the sweep's curve reference names, inferred as the path.
    pub(super) path: Option<SweepPath>,
    pub(super) effect: Effect,
    /// Whether the result is a solid or a sheet.
    pub(super) solid: Option<bool>,
    /// Whether a feature name record states the sweep beside the feature form.
    pub(super) witnessed: bool,
}

/// Sections joined into one solid or sheet.
#[derive(Debug, Clone, PartialEq)]
pub(super) struct Blend {
    /// The sections the feature owns, in stored order.
    pub(super) sections: Vec<SketchId>,
    pub(super) effect: Effect,
    /// Whether the result is a solid or a sheet.
    pub(super) solid: Option<bool>,
    /// Whether a feature name record states the blend beside the feature form.
    pub(super) witnessed: bool,
}

/// The head and bottom of a hole.
#[derive(Debug, Clone, Copy, PartialEq)]
pub(super) enum HoleForm {
    Simple,
    Drilled {
        point_angle: InteriorAngle,
    },
    Counterbore {
        diameter: Option<PositiveLength>,
        depth: Option<PositiveLength>,
    },
    Unread,
}

/// Where a hole lies.
#[derive(Debug, Clone, Copy, PartialEq)]
pub(super) enum HolePlacement {
    /// A position and the sense of drilling.
    Directed {
        position: FinitePoint3,
        direction: NonzeroVector3,
    },
    /// The axis of the bore, whose sense is not established.
    Axis {
        origin: FinitePoint3,
        axis: NonzeroVector3,
    },
}

/// How far a hole goes.
#[derive(Debug, Clone, Copy, PartialEq)]
pub(super) enum HoleDepth {
    Unread,
    /// The depth that the dimension table of the hole states.
    Stored(NonZeroLength),
    /// A depth measured on the geometry of the hole.
    Computed(NonZeroLength),
    /// The feature row selects the through-all depth.
    ThroughAll,
}

#[derive(Debug, Clone, PartialEq)]
pub(super) struct Hole {
    /// The face the hole enters.
    pub(super) entry: Option<Faces>,
    pub(super) placements: Vec<HolePlacement>,
    /// The direction is the stored sign of the bore's axis. No record ties
    /// that sign to the drilling sense.
    pub(super) direction_from_axis: bool,
    pub(super) form: HoleForm,
    pub(super) diameter: Option<PositiveLength>,
    pub(super) depth: HoleDepth,
    pub(super) flat_bottom: bool,
    /// The datum plane a through hole starts on.
    pub(super) start_plane: Option<u32>,
    pub(super) offsets: HoleOffsets,
    pub(super) pattern: Option<HolePattern>,
}

/// How a pattern made a hole from its leader.
#[derive(Debug, Clone, Copy, PartialEq)]
pub(super) struct HolePattern {
    /// Feature identifier of the pattern header.
    pub(super) header: u32,
    /// Feature identifier of the hole that the pattern copies.
    pub(super) leader: u32,
    /// The displacement from the leader to this hole.
    pub(super) translation: [Length; 3],
}

/// The distance of a hole from a reference plane, along the plane's normal.
#[derive(Debug, Clone, Copy, PartialEq)]
pub(super) struct HoleOffset {
    /// Geometry identifier of the plane.
    pub(super) plane: u32,
    pub(super) distance: Length,
    /// The model dimension that drives the distance.
    pub(super) dimension: Option<u32>,
}

/// The offset references that the definition entry of a hole states.
#[derive(Debug, Clone, PartialEq)]
pub(super) enum HoleOffsets {
    None,
    /// The references put the hole at its one position.
    Position([HoleOffset; 2]),
    /// The references do not put the hole at its position.
    Stored(Vec<HoleOffset>),
}

impl HoleOffsets {
    fn as_mut_slice(&mut self) -> &mut [HoleOffset] {
        match self {
            Self::None => &mut [],
            Self::Position(offsets) => offsets,
            Self::Stored(offsets) => offsets,
        }
    }
}

#[derive(Debug, Clone, PartialEq)]
pub(super) struct Round {
    pub(super) edges: Edges,
    pub(super) radius: Option<PositiveLength>,
}

#[derive(Debug, Clone, PartialEq)]
pub(super) struct Chamfer {
    pub(super) edges: Edges,
    pub(super) distance: Option<PositiveLength>,
    /// The distance is the feature's only dimension row, not a generated
    /// surface measurement.
    pub(super) distance_from_dimension: bool,
    /// The two values that the dimension rows of the feature store.
    pub(super) pair: Option<ChamferPair>,
}

/// The two stored values of a chamfer, in the order of their dimension rows.
#[derive(Debug, Clone, Copy, PartialEq)]
pub(super) enum ChamferPair {
    Distances([PositiveLength; 2]),
    DistanceAngle {
        distance: PositiveLength,
        angle: InteriorAngle,
    },
}

#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub(super) enum ThickenSide {
    Forward,
    Reverse,
}

#[derive(Debug, Clone, PartialEq)]
pub(super) struct Thicken {
    pub(super) faces: Faces,
    pub(super) offset: Option<(PositiveLength, ThickenSide)>,
}

/// The frame of a datum plane.
#[derive(Debug, Clone, Copy, PartialEq)]
pub(super) struct PlaneFrame {
    pub(super) origin: FinitePoint3,
    pub(super) normal: NonzeroVector3,
    pub(super) u_axis: NonzeroVector3,
}

impl PlaneFrame {
    /// A frame whose two directions are perpendicular within the tolerances
    /// the design layer checks.
    pub(super) fn new(origin: Point3, normal: Vector3, u_axis: Vector3) -> Option<Self> {
        let frame = Self {
            origin: FinitePoint3::new(origin)?,
            normal: NonzeroVector3::new(normal)?,
            u_axis: NonzeroVector3::new(u_axis)?,
        };
        frame
            .value()?
            .is_orthonormal(&Tolerances::default())
            .then_some(frame)
    }

    /// The plane, its directions normalized.
    pub(super) fn value(&self) -> Option<PlaneValue> {
        Some(PlaneValue {
            origin: self.origin,
            normal: UnitVector3::normalized_nonzero(self.normal.into())?,
            x_axis: UnitVector3::normalized_nonzero(self.u_axis.into())?,
        })
    }
}

/// The right-handed orthonormal frame of a coordinate system.
#[derive(Debug, Clone, Copy, PartialEq)]
pub(super) struct CoordinateFrame {
    pub(super) origin: FinitePoint3,
    pub(super) x_axis: UnitVector3,
    pub(super) y_axis: UnitVector3,
    pub(super) z_axis: UnitVector3,
}

impl CoordinateFrame {
    /// A frame whose three directions are unit, and perpendicular and
    /// right-handed within the tolerances the design layer checks.
    pub(super) fn new(
        origin: Point3,
        x_axis: Vector3,
        y_axis: Vector3,
        z_axis: Vector3,
    ) -> Option<Self> {
        let frame = Self {
            origin: FinitePoint3::new(origin)?,
            x_axis: UnitVector3::new(x_axis)?,
            y_axis: UnitVector3::new(y_axis)?,
            z_axis: UnitVector3::new(z_axis)?,
        };
        frame
            .value()
            .is_orthonormal(&Tolerances::default())
            .then_some(frame)
    }

    pub(super) fn value(&self) -> FrameValue {
        FrameValue {
            origin: self.origin,
            x_axis: self.x_axis,
            y_axis: self.y_axis,
            z_axis: self.z_axis,
        }
    }
}

/// A helix a curve relation states.
#[derive(Debug, Clone, PartialEq)]
pub(super) struct Helix {
    pub(super) axis: HelixAxis,
    pub(super) revolutions: PositiveReal,
    pub(super) start_angle: Angle,
    pub(super) clockwise: bool,
}

#[derive(Debug, Clone, PartialEq)]
pub(super) enum HelixAxis {
    Placed {
        origin: FinitePoint3,
        direction: NonzeroVector3,
        /// The direction from which the start angle is measured.
        reference: NonzeroVector3,
        radius: PositiveLength,
        pitch: NonZeroLength,
    },
    /// A helix in a frame the decoder does not read.
    Native {
        radius: PositiveLength,
        rise: Length,
    },
}

/// A node of the model tree that builds nothing.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub(super) enum TreeNode {
    Annotations,
    CrossSections,
    SolidBodies,
    SurfaceBodies,
}

/// The part of its attached edge that a flange wall spans.
#[derive(Debug, Clone, Copy, PartialEq)]
pub(super) enum FlangeSpan {
    Full,
    /// The wall starts `first` from the end that `direction` leaves and stops
    /// `second` before the end that it reaches.
    Setbacks {
        first: NonNegativeLength,
        second: NonNegativeLength,
        direction: UnitVector3,
    },
}

/// The sizes of the corner between two walls of one flange.
#[derive(Debug, Clone, Copy, PartialEq)]
pub(super) struct FlangeCorner {
    /// The distance between the inner edges of the two wall ends.
    pub(super) gap: PositiveLength,
    pub(super) relief: Option<FlangeCornerRelief>,
}

/// The relief at the crossing of the inner bend tangent lines of a corner.
#[derive(Debug, Clone, Copy, PartialEq)]
pub(super) enum FlangeCornerRelief {
    Round { diameter: PositiveLength },
    Square { width: PositiveLength },
}

/// The operation of a feature.
#[derive(Debug, Clone, PartialEq)]
pub(super) enum Operation {
    Sketch(Option<SketchId>),
    DatumPlane(Option<PlaneFrame>),
    CoordinateSystem(Option<CoordinateFrame>),
    /// A feature that geometry names and no row lists.
    StoredGeometry,
    /// The stored points of a datum point feature, in record order.
    DatumPoints(Vec<FinitePoint3>),
    /// The stored points of a datum curve feature, in curve order.
    DatumCurve(Vec<DatumCurvePoint>),
    Extrude(Extrude),
    Revolve(Revolve),
    Sweep(Sweep),
    Blend(Blend),
    Hole(Hole),
    Round(Round),
    Chamfer(Chamfer),
    /// A draft about the plane of one face.
    Draft {
        neutral: Faces,
    },
    Thicken(Thicken),
    Shell {
        removed: Faces,
        /// Whether `removed` is the face that the shell's entity table
        /// references, not the affected-geometry roster (DE-45).
        removed_from_reference: bool,
        thickness: Option<PositiveLength>,
        side: Option<cadmpeg_ir::design::options::WallSide>,
    },
    /// A surface merge of quilts.
    Merge {
        faces: Faces,
    },
    Fill(FillBoundary),
    Wall {
        profile: Profile,
        thickness: Option<NonZeroLength>,
        /// The side of the section normal that holds the material.
        side: Option<NormalSide>,
    },
    Flange {
        angle: Option<Angle>,
        /// The wall height with the sharp corner it is measured from.
        height: Option<(PositiveLength, HeightDatum)>,
        /// The inside bend radius.
        radius: Option<PositiveLength>,
        /// The part of the attached edge that the wall spans.
        width: Option<FlangeSpan>,
        /// The sizes of the corner between two walls of the flange.
        corner: Option<FlangeCorner>,
    },
    BoundaryBlend,
    /// The curves where two sets of surfaces meet.
    Intersect,
    Mirror,
    /// A feature that a mirror made from `source` about the datum plane that
    /// `plane_feature` owns.
    MirrorCopy {
        source: FeatureId,
        plane_feature: FeatureId,
        plane: PlaneFrame,
    },
    TreeNode(TreeNode),
    Helix(Helix),
    /// A curve relation that states no curve of a known kind.
    CurveEquation {
        /// The frame the relation's coordinates are in.
        frame: Option<CoordinateFrame>,
    },
    /// An operation whose meaning is not established.
    Native {
        kind: String,
    },
}

impl Operation {
    /// The operation with its lengths in millimetres.
    pub(super) fn read(
        mut stored: Self,
        length_scale_mm: Option<PositiveReal>,
    ) -> Result<Self, CodecError> {
        let Some(scale) = length_scale_mm else {
            return Ok(stored);
        };
        match &mut stored {
            Self::DatumPlane(Some(frame)) | Self::MirrorCopy { plane: frame, .. } => {
                scale_finite_point3(&mut frame.origin, scale)?;
            }
            Self::DatumPoints(points) => {
                for point in points {
                    scale_finite_point3(point, scale)?;
                }
            }
            Self::DatumCurve(points) => {
                for point in points {
                    scale_finite_point3(&mut point.position, scale)?;
                }
            }
            Self::CoordinateSystem(Some(frame)) | Self::CurveEquation { frame: Some(frame) } => {
                scale_finite_point3(&mut frame.origin, scale)?;
            }
            Self::Extrude(extrude) => match &mut extrude.extent {
                Some(ExtrudeExtent::OneSided(length) | ExtrudeExtent::Symmetric(length)) => {
                    scale_nonzero_length(length, scale)?;
                }
                Some(ExtrudeExtent::TwoSided { first, second }) => {
                    scale_nonzero_length(first, scale)?;
                    scale_nonzero_length(second, scale)?;
                }
                None => {}
            },
            Self::Wall { thickness, .. } => {
                if let Some(thickness) = thickness {
                    scale_nonzero_length(thickness, scale)?;
                }
            }
            Self::Flange {
                height,
                radius,
                width,
                corner,
                ..
            } => {
                let height = height.as_mut().map(|(value, _)| value);
                for length in height.into_iter().chain(radius) {
                    scale_positive_length(length, scale)?;
                }
                if let Some(FlangeSpan::Setbacks { first, second, .. }) = width {
                    scale_nonnegative_length(first, scale)?;
                    scale_nonnegative_length(second, scale)?;
                }
                if let Some(FlangeCorner { gap, relief }) = corner {
                    scale_positive_length(gap, scale)?;
                    if let Some(
                        FlangeCornerRelief::Round { diameter: size }
                        | FlangeCornerRelief::Square { width: size },
                    ) = relief
                    {
                        scale_positive_length(size, scale)?;
                    }
                }
            }
            Self::Revolve(revolve) => {
                if let Some(axis) = &mut revolve.axis {
                    scale_finite_point3(&mut axis.origin, scale)?;
                }
            }
            Self::Hole(hole) => {
                for placement in &mut hole.placements {
                    match placement {
                        HolePlacement::Directed { position, .. } => {
                            scale_finite_point3(position, scale)?;
                        }
                        HolePlacement::Axis { origin, .. } => scale_finite_point3(origin, scale)?,
                    }
                }
                if let HoleForm::Counterbore { diameter, depth } = &mut hole.form {
                    for length in diameter.iter_mut().chain(depth) {
                        scale_positive_length(length, scale)?;
                    }
                }
                if let Some(diameter) = &mut hole.diameter {
                    scale_positive_length(diameter, scale)?;
                }
                if let HoleDepth::Stored(depth) | HoleDepth::Computed(depth) = &mut hole.depth {
                    scale_nonzero_length(depth, scale)?;
                }
                for offset in hole.offsets.as_mut_slice() {
                    scale_length(&mut offset.distance, scale)?;
                }
                for length in hole.pattern.iter_mut().flat_map(|it| &mut it.translation) {
                    scale_length(length, scale)?;
                }
            }
            Self::Round(Round {
                radius: Some(length),
                ..
            })
            | Self::Shell {
                thickness: Some(length),
                ..
            }
            | Self::Thicken(Thicken {
                offset: Some((length, _)),
                ..
            }) => scale_positive_length(length, scale)?,
            Self::Chamfer(chamfer) => {
                let pair: &mut [PositiveLength] = match &mut chamfer.pair {
                    None => &mut [],
                    Some(ChamferPair::Distances(distances)) => distances,
                    Some(ChamferPair::DistanceAngle { distance, .. }) => {
                        std::slice::from_mut(distance)
                    }
                };
                for length in chamfer.distance.iter_mut().chain(pair) {
                    scale_positive_length(length, scale)?;
                }
            }
            Self::Helix(helix) => match &mut helix.axis {
                HelixAxis::Placed {
                    origin,
                    radius,
                    pitch,
                    ..
                } => {
                    scale_finite_point3(origin, scale)?;
                    scale_positive_length(radius, scale)?;
                    scale_nonzero_length(pitch, scale)?;
                }
                HelixAxis::Native { radius, rise } => {
                    scale_positive_length(radius, scale)?;
                    scale_length(rise, scale)?;
                }
            },
            Self::Sketch(_)
            | Self::Sweep(_)
            | Self::Blend(_)
            | Self::DatumPlane(None)
            | Self::CoordinateSystem(None)
            | Self::StoredGeometry
            | Self::Round(_)
            | Self::Draft { .. }
            | Self::Thicken(_)
            | Self::Shell { .. }
            | Self::Merge { .. }
            | Self::Fill(_)
            | Self::BoundaryBlend
            | Self::Intersect
            | Self::Mirror
            | Self::TreeNode(_)
            | Self::CurveEquation { .. }
            | Self::Native { .. } => {}
        }
        Ok(stored)
    }

    /// The features in whose results the operands name entities.
    pub(super) fn producers(&self) -> Vec<&FeatureId> {
        let mut producers = Vec::new();
        let named: Box<dyn Iterator<Item = &FeatureId>> = match self {
            Self::Hole(Hole {
                entry: Some(faces), ..
            })
            | Self::Thicken(Thicken { faces, .. })
            | Self::Merge { faces }
            | Self::Shell { removed: faces, .. } => Box::new(faces.producers()),
            Self::Round(Round { edges, .. }) | Self::Chamfer(Chamfer { edges, .. }) => {
                Box::new(edges.producers())
            }
            Self::MirrorCopy {
                source,
                plane_feature,
                ..
            } => Box::new([source, plane_feature].into_iter()),
            _ => Box::new(std::iter::empty()),
        };
        for feature in named {
            if !producers.contains(&feature) {
                producers.push(feature);
            }
        }
        producers
    }
}
