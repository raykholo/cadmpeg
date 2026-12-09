// SPDX-License-Identifier: Apache-2.0

use std::collections::{BTreeMap, HashMap};

use cadmpeg_core::text::NonBlankString;
use cadmpeg_ir::design::dimension::Dimension;
use cadmpeg_ir::design::feature::{Feature, FeatureOperation};
use cadmpeg_ir::design::ops::dressup::{HoleShape, StandardSize, Thread, ThreadLength, ThreadSpec};
use cadmpeg_ir::design::options::{Hand, NativeOption, NativeOptions};
use cadmpeg_ir::design::selection::{Anchor, Picks, SetSelection};
use cadmpeg_ir::features::selections::{FaceSelection, NativeSelections};
use cadmpeg_ir::features::{CosmeticThreadExtent, FeatureOperation as LegacyOperation};
use cadmpeg_ir::report::loss::LossNote;
use cadmpeg_ir::scalar::PositiveLength;
use cadmpeg_ir::CadIr;

use crate::loss::F3dLossCode;
use crate::records::feature::scope::DesignParameterScope;
use crate::records::feature::thread::DesignThreadConstruction;

const MILLIMETRES_PER_CENTIMETRE: f64 = 10.0;

pub(super) fn project(ir: &mut CadIr, scopes: &[DesignParameterScope], losses: &mut Vec<LossNote>) {
    let legacy = ir
        .model
        .features
        .iter()
        .filter(|feature| {
            matches!(
                feature.evaluation.definition().operation(),
                LegacyOperation::CosmeticThread { .. }
            )
        })
        .map(|feature| (&feature.id, feature))
        .collect::<HashMap<_, _>>();
    if legacy.is_empty() {
        return;
    }
    let scopes = scopes
        .iter()
        .map(|scope| (scope.id.as_str(), scope))
        .collect::<HashMap<_, _>>();
    let mut owner_counts = HashMap::<_, usize>::new();
    for source in legacy.values() {
        let Some(scope) = source.native_ref.as_deref().and_then(|id| scopes.get(id)) else {
            continue;
        };
        let Some(owner) = scope
            .thread_construction()
            .and_then(|construction| construction.form.hole_reference())
        else {
            continue;
        };
        *owner_counts
            .entry((crate::ids::native_stream(&scope.id), owner.value.get()))
            .or_default() += 1;
    }
    for legacy in legacy.values() {
        let Some(scope) = legacy.native_ref.as_deref().and_then(|id| scopes.get(id)) else {
            continue;
        };
        let Some(construction) = scope.thread_construction() else {
            continue;
        };
        let LegacyOperation::CosmeticThread { face, extent, .. } =
            legacy.evaluation.definition().operation()
        else {
            continue;
        };
        if let Some(owner) = construction.form.hole_reference() {
            let unique = owner_counts
                .get(&(crate::ids::native_stream(&scope.id), owner.value.get()))
                == Some(&1);
            let owner = scopes.values().find(|candidate| {
                unique
                    && candidate.record_index == owner.value.get()
                    && crate::ids::native_stream(&candidate.id)
                        == crate::ids::native_stream(&scope.id)
            });
            let hole = owner.and_then(|owner| {
                ir.design
                    .features
                    .iter_mut()
                    .find(|feature| feature.native_ref.as_deref() == Some(owner.id.as_str()))
            });
            let resolved = hole.and_then(|hole| {
                tap(
                    hole,
                    spec(construction, extent.as_ref()),
                    options(construction),
                    losses,
                )
            });
            if resolved.is_none() {
                losses.push(F3dLossCode::ThreadHoleNative.note(format!(
                    "Thread {} retains its specification natively because its owning Hole has no admitted v11 construction.", scope.id
                )));
            }
            continue;
        }
        let Some(feature) = ir
            .design
            .features
            .iter_mut()
            .find(|feature| feature.id == legacy.id)
        else {
            continue;
        };
        let Some(mut projected_face) = selection(face) else {
            continue;
        };
        let features = ir
            .model
            .features
            .iter()
            .map(|feature| feature.id.clone())
            .collect();
        let (witnessed, _) = super::selections::faces(face, &ir.model, &legacy.id, &features);
        if matches!(witnessed.picks, Picks::Named(_)) {
            projected_face = witnessed;
        }
        if let FaceSelection::Resolved { faces, native } = face {
            if let Some(mut selection) = resolved_selection(faces, native, &ir.model, &legacy.id) {
                selection.native = projected_face.native.clone();
                projected_face = selection;
            }
        }

        feature.definition.operation = FeatureOperation::Thread(Box::new(Thread {
            face: projected_face,
            start: None,
            spec: spec(construction, extent.as_ref()),
            native_options: options(construction),
            source_settings: BTreeMap::new(),
        }));
    }
}

/// State `thread` on `hole`. The bore of a hole without a stored diameter is
/// assumed to be the minor diameter of its thread.
fn tap(
    hole: &mut Feature,
    thread: ThreadSpec,
    native_options: NativeOptions,
    losses: &mut Vec<LossNote>,
) -> Option<()> {
    let FeatureOperation::Hole(operation) = &mut hole.definition.operation else {
        return None;
    };
    if let HoleShape::Bore(bore) = &mut operation.shape {
        if bore.diameter.is_none() && thread.minor_diameter.is_some() {
            bore.diameter.clone_from(&thread.minor_diameter);
            losses.push(F3dLossCode::HoleThreadMinorDiameterAssumed.note(format!(
                "Hole {} uses its Thread minor diameter as the bore because its stored HoleDiameter is absent.",
                hole.id
            )));
        }
    }
    operation.standard = None;
    operation.thread = Some(thread);
    operation.native_options.extend(native_options);
    Some(())
}

fn selection(face: &FaceSelection) -> Option<SetSelection> {
    let native = match face {
        FaceSelection::Native(native) | FaceSelection::Resolved { native, .. } => native.clone(),
        FaceSelection::Historical { native, .. }
        | FaceSelection::HistoricalPartial { native, .. } => native.as_str().to_owned(),
        _ => return None,
    };
    Some(SetSelection {
        at: Anchor::Input,
        picks: Picks::Unread,
        native: Some(NativeSelections::try_from(vec![native]).ok()?),
    })
}

fn resolved_selection(
    faces: &[cadmpeg_ir::ids::FaceId],
    native: &str,
    model: &cadmpeg_ir::document::Model,
    feature: &cadmpeg_ir::features::FeatureId,
) -> Option<SetSelection> {
    let input = (|| {
        let mut inputs = model
            .feature_input_topologies
            .iter()
            .filter(|input| input.input_of == *feature);
        let input = inputs.next()?;
        inputs.next().is_none().then(|| {
            (
                AsRef::<cadmpeg_ir::ids::Identity>::as_ref(&input.id).key(),
                input,
            )
        })
    })();
    let mut pick = super::selections::named(native, None).ok()?;
    pick.resolved = Some(
        faces
            .iter()
            .cloned()
            .map(cadmpeg_ir::design::refs::EntityRef::Face)
            .collect(),
    );
    let witnesses = input.as_ref().and_then(|(prefix, input)| {
        faces
            .iter()
            .map(|face| {
                let slot = crate::history::body_closures::stable_ref(face.as_str())?;
                let historical = crate::ids::history_input_face_id(prefix, slot);
                if !input.faces.contains(&historical) {
                    return None;
                }
                let mut samples = input
                    .face_geometry
                    .iter()
                    .filter(|sample| sample.face == historical);
                let sample = samples.next()?;
                samples
                    .next()
                    .is_none()
                    .then(|| super::selections::face_witness(sample))
            })
            .collect::<Option<Vec<_>>>()
    });
    pick.witness = witnesses.and_then(|witnesses| {
        let first = witnesses.first()?;
        witnesses
            .iter()
            .all(|witness| witness == first)
            .then(|| first.clone())
    });
    super::selections::selection(vec![pick]).ok()
}

fn options(construction: &DesignThreadConstruction) -> NativeOptions {
    construction
        .external()
        .into_iter()
        .map(|external| {
            (
                cadmpeg_ir::codec_name!("f3d:external"),
                NativeOption::Bool(Dimension::Literal(external)),
            )
        })
        .collect()
}

fn spec(
    construction: &DesignThreadConstruction,
    extent: Option<&CosmeticThreadExtent>,
) -> ThreadSpec {
    let length = extent.map(|extent| match extent {
        CosmeticThreadExtent::Through {} => ThreadLength::Full,
        CosmeticThreadExtent::Blind { length } => ThreadLength::Blind(Dimension::Literal(*length)),
    });
    let millimetres =
        |value| PositiveLength::new(value * MILLIMETRES_PER_CENTIMETRE).map(Dimension::Literal);
    ThreadSpec {
        standard: Some(StandardSize {
            standard: construction.profile.clone(),
            kind: None,
            size: Some(Dimension::Literal(construction.designation.clone())),
            class: construction.class().and_then(NonBlankString::new),
        }),
        major_diameter: millimetres(construction.diameters.major()),
        minor_diameter: millimetres(construction.diameters.minor()),
        pitch_diameter: millimetres(construction.diameters.pitch()),
        pitch: millimetres(construction.pitch.get()),
        hand: construction
            .extended
            .as_ref()
            .and_then(|extended| extended.right_handed)
            .map(|right| if right { Hand::Right } else { Hand::Left }),
        length,
        modeled: Some(Dimension::Literal(construction.modeled)),
    }
}

#[cfg(test)]
mod tests;
