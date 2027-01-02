// SPDX-License-Identifier: Apache-2.0
//! The sketch geometry a feature selects.

use cadmpeg_ir::design::ids::{SketchEntityId, SketchId};
use cadmpeg_ir::design::regions::TrimmedUse;

#[derive(Debug, Clone, PartialEq, Eq)]
pub(super) struct Entities {
    pub(super) sketch: SketchId,
    pub(super) entities: Vec<SketchEntityId>,
}

#[derive(Debug, Clone, PartialEq, Eq)]
pub(super) struct Picked {
    pub(super) ids: Vec<String>,
}

#[derive(Debug, Clone)]
pub(super) enum Profile {
    Sketch(SketchId),
    Entities(Entities),
    Regions {
        sketch: SketchId,
        regions: Vec<TrimmedRegion>,
        /// The query selects the sketch as a whole, so a feature that takes curves takes every
        /// solid curve of the sketch.
        every_curve: bool,
    },
    /// Regions of different sketches in one plane.
    Several(Vec<Profile>),
}

impl Profile {
    /// The sketch of the profile, or the first of its sketches.
    pub(super) fn sketch(&self) -> Option<&SketchId> {
        match self {
            Self::Sketch(sketch) | Self::Regions { sketch, .. } => Some(sketch),
            Self::Entities(entities) => Some(&entities.sketch),
            Self::Several(parts) => parts.first()?.sketch(),
        }
    }

    /// The profile of a feature that takes curves or points: the sketch where the query selects
    /// it as a whole.
    pub(super) fn into_curves(self) -> Self {
        match self {
            Self::Regions {
                sketch,
                every_curve: true,
                ..
            } => Self::Sketch(sketch),
            profile => profile,
        }
    }
}

#[derive(Debug, Clone, PartialEq)]
pub(super) struct TrimmedRegion {
    pub(super) outer: Vec<RingUse>,
    pub(super) holes: Vec<Vec<RingUse>>,
}

/// One use of a sketch curve in a ring of a region. The interval runs in the
/// direction of the solved curve.
#[derive(Debug, Clone, PartialEq, serde::Serialize)]
pub(super) struct RingUse {
    pub(super) entity: SketchEntityId,
    #[serde(rename = "parameter_range")]
    pub(super) interval: [f64; 2],
    pub(super) reversed: bool,
}

impl<'a> From<&'a RingUse> for TrimmedUse<'a> {
    fn from(usage: &'a RingUse) -> Self {
        Self {
            entity: &usage.entity,
            interval: usage.interval,
            reversed: usage.reversed,
        }
    }
}

#[derive(Debug, Clone, PartialEq)]
pub(super) struct Axis {
    pub(super) origin: [f64; 3],
    pub(super) direction: [f64; 3],
    pub(super) line: Option<(SketchId, SketchEntityId)>,
}
