// SPDX-License-Identifier: Apache-2.0
//! The entity that the axis reference of a circular pattern or a revolution
//! names (`docs/formats/sldprt.md` §2).

use cadmpeg_ir::design::construction::{kinds, AxisValue, Construction};
use cadmpeg_ir::design::selection::PickTarget;
use cadmpeg_ir::math::{Point3, Vector3};
use cadmpeg_parasolid::xt::emitted::carrier::LINEAR_RESOLUTION_MM;

use super::super::read::selections::Stored;
use super::pattern::copies::axis_line;
use super::revolve::named_axis;
use super::{picks, Reader};
use crate::classification::{classify, FeatureClass};
use crate::loss::SldprtLossCode;
use crate::resolved_features::axis_references::{AxisReference, AxisTarget};

/// The largest sine of the angle between two directions that are one.
const EPS_AXIS_REFERENCE_SINE: f64 = 1e-6;

/// Whether the line through `origin` along the unit `along` is the line of
/// `axis`, in either sense.
fn on_line(axis: &AxisValue, origin: Point3, along: Vector3) -> bool {
    let direction = *axis.direction.as_raw();
    let offset = origin.vector_from(axis.origin.get());
    direction.cross(along).norm() < EPS_AXIS_REFERENCE_SINE
        && offset.cross(direction).norm() <= LINEAR_RESOLUTION_MM
}

impl Reader<'_> {
    /// The construction of `axis` from the one entity that the axis references
    /// of the record name. The references are those that store the axis `own`.
    /// `None` where the record has no such reference, and with a note where a
    /// reference gives no pick or two give different picks.
    pub(super) fn referenced_axis(
        &mut self,
        own: &AxisValue,
        axis: &AxisValue,
    ) -> Option<Construction<kinds::Axis>> {
        let context = self.context;
        let references = context.read.objects.axis_references.get(&self.record.id)?;
        let mut stated = None;
        for reference in references.iter().filter(|reference| {
            on_line(
                own,
                reference.axis.origin.get(),
                *reference.axis.direction.as_raw(),
            )
        }) {
            let why = match self.axis_pick(reference, axis) {
                Err(why) => why,
                Ok(read) if stated.as_ref().is_none_or(|stated| *stated == read) => {
                    stated = Some(read);
                    continue;
                }
                Ok(_) => "another axis reference of the record names another entity",
            };
            self.out
                .unread_axis_references
                .push(SldprtLossCode::DesignAxisReferenceUnread.note(format!(
                    "{}: the axis reference at +{} of {}, whose class is {}, gives no pick: {why}.",
                    self.feature.id,
                    reference.offset,
                    reference.lane,
                    reference.target.class(),
                )));
            return None;
        }
        stated
    }

    /// The construction of `axis` from the entity that `reference` names, else
    /// why there is none.
    fn axis_pick(
        &mut self,
        reference: &AxisReference,
        axis: &AxisValue,
    ) -> Result<Construction<kinds::Axis>, &'static str> {
        match &reference.target {
            AxisTarget::SketchLine { source, line } => self.axis_line_pick(*source, *line, axis),
            AxisTarget::Datum { source } => self.axis_datum_pick(*source, axis),
            AxisTarget::Vector { marker } => self.axis_face_pick(&reference.lane, *marker, axis),
            AxisTarget::Unread => Err("its component has no form that the decoder reads"),
        }
    }

    fn axis_line_pick(
        &self,
        source: u32,
        line: u16,
        axis: &AxisValue,
    ) -> Result<Construction<kinds::Axis>, &'static str> {
        let sketch = self
            .context
            .read
            .record_of_source(source)
            .and_then(|record| self.sketch_of(&record.id))
            .ok_or("no single earlier planar sketch has the source identifier it stores")?;
        named_axis(&sketch, line, axis, self.context)
            .ok_or("the sketch line at the position it stores is not known to lie on its axis")
    }

    fn axis_datum_pick(
        &self,
        source: u32,
        axis: &AxisValue,
    ) -> Result<Construction<kinds::Axis>, &'static str> {
        let context = self.context;
        let (record, feature) = context
            .read
            .record_of_source(source)
            .filter(|record| classify(record) == Some(FeatureClass::ReferenceAxis))
            .and_then(|record| Some((record, context.features.get(&record.id)?)))
            .filter(|(_, feature)| context.precedes(feature, &self.feature.id))
            .ok_or("no single earlier reference axis has the source identifier it stores")?;
        let stored = context.read.datums.axes.get(&record.id);
        let line = stored.and_then(|stored| stored.line);
        if line.is_some_and(|(origin, along)| !on_line(axis, origin, along)) {
            return Err("the reference axis it names stores another line");
        }
        let mut construction = picks::coincident(Self::picked(PickTarget::Datum {
            feature: feature.clone(),
            part: None,
        }));
        if let [input] = construction.inputs.as_mut_slice() {
            input.reversed = line
                .is_some_and(|(_, along)| along.dot(*axis.direction.as_raw()) < 0.0)
                .then_some(true);
        }
        construction.resolved = Some(axis.clone());
        Ok(construction)
    }

    fn axis_face_pick(
        &mut self,
        lane: &str,
        marker: u64,
        axis: &AxisValue,
    ) -> Result<Construction<kinds::Axis>, &'static str> {
        let context = self.context;
        let hops = context
            .read
            .face_hops(lane, marker)
            .ok_or("no record states that its vector belongs to a face, or its hop is unread")?;
        if self.off_axis(hops, axis) {
            return Err("the face it names is not a surface of revolution about its axis");
        }
        let stored = Stored {
            hops,
            path: String::new(),
            owner: None,
            producers: &[],
        };
        let reference = self
            .faces(std::iter::once(&stored))
            .ok_or("no earlier feature makes the face it names")?;
        let mut construction = picks::axis_of(reference);
        construction.resolved = Some(axis.clone());
        Ok(construction)
    }

    /// Whether the stored solid holds a face that `hops` name and whose
    /// surface has no axis or has another axis than `axis`.
    fn off_axis(&self, hops: &[Vec<u32>], axis: &AxisValue) -> bool {
        let context = self.context;
        context
            .names
            .identities()
            .iter()
            .chain(context.names.wrapped())
            .filter(|identity| hops.first() == Some(&identity.values))
            .filter_map(|identity| context.faces.iter().find(|face| face.id == identity.target))
            .filter_map(|face| {
                context
                    .surfaces
                    .iter()
                    .find(|surface| surface.id == face.surface)
            })
            .filter_map(|surface| surface.geometry.solved())
            .any(|surface| {
                !axis_line(surface).is_some_and(|(origin, along)| on_line(axis, origin, along))
            })
    }
}
