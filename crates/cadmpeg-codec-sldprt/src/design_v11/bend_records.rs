// SPDX-License-Identifier: Apache-2.0
//! The timeline items that record one bend of a sheet-metal body and build
//! nothing (`docs/formats/sldprt.md` §2, sheet metal).
//!
//! The owner of a bend makes the bend: the states that the source stores lie
//! before the owner and after its last bend, and the bends between them add
//! no geometry of their own. A flattened bend acts on the flat state alone.

use std::collections::{BTreeMap, HashMap};

use cadmpeg_core::text::NonBlankString;
use cadmpeg_ir::design::dimension::Dimension;
use cadmpeg_ir::design::feature::{Feature, FeatureOperation, TimelineMarker};
use cadmpeg_ir::design::names::CodecName;
use cadmpeg_ir::design::ops::sheet_metal::SheetMetalKind;
use cadmpeg_ir::design::options::NativeOption;
use cadmpeg_ir::ids::Identity;

use super::sheet_native::{is_flattened, kind_of};
use crate::records::{Feature as Record, FeatureHistory};

/// States each bend child whose owner `owners` names as a record of a bend,
/// with the owner's feature in the source setting `sldprt:bend_owner`.
///
/// A bend keeps its native kind where its owner is no feature of the
/// timeline, where the source suppresses one of the two alone, or where the
/// owner's operation is a flat wall, which states no bend.
///
/// A flattened bend is a record of the bend that `flattened` names, with that
/// bend's feature in the source setting `sldprt:flattened_bend` and, where
/// `owners` names its flat pattern, that feature in `sldprt:flat_pattern`. One
/// with no such bend keeps its native kind.
pub(super) fn project(
    features: &mut [Feature],
    histories: &[FeatureHistory],
    owners: &BTreeMap<String, String>,
    flattened: &BTreeMap<String, String>,
) {
    let positions = positions(features);
    let records = histories
        .iter()
        .flat_map(|history| &history.features)
        .map(|record| (record.id.as_str(), record))
        .collect::<HashMap<_, _>>();
    for history in histories {
        for record in &history.features {
            let held = |id: &str| positions.get(id).copied().flatten();
            if is_flattened(record, &history.features) {
                let id =
                    |record: &String| Some(features[held(record.as_str())?].id.as_str().to_owned());
                let (Some(at), Some(bend)) =
                    (held(&record.id), flattened.get(&record.id).and_then(id))
                else {
                    continue;
                };
                let mut settings = vec![(cadmpeg_ir::codec_name!("sldprt:flattened_bend"), bend)];
                if let Some(flat) = owners.get(&record.id).and_then(id) {
                    settings.push((cadmpeg_ir::codec_name!("sldprt:flat_pattern"), flat));
                }
                let operation = &mut features[at].definition.operation;
                state(operation, record, history, &settings);
                continue;
            }
            let Some(owner) = owners.get(&record.id) else {
                continue;
            };
            let (Some(at), Some(owner_at)) = (held(&record.id), held(owner)) else {
                continue;
            };
            if records
                .get(owner.as_str())
                .is_none_or(|owner| owner.suppressed != record.suppressed)
                || is_wall(&features[owner_at])
            {
                continue;
            }
            let owner = features[owner_at].id.as_str().to_owned();
            state(
                &mut features[at].definition.operation,
                record,
                history,
                &[(cadmpeg_ir::codec_name!("sldprt:bend_owner"), owner)],
            );
        }
    }
}

/// The position in `features` of the feature of each native record, or `None`
/// where several features name the record.
fn positions(features: &[Feature]) -> HashMap<String, Option<usize>> {
    let mut positions = HashMap::new();
    for (at, feature) in features.iter().enumerate() {
        if let Some(record) = feature.native_ref.as_ref().map(Identity::as_str) {
            positions
                .entry(record.to_owned())
                .and_modify(|slot| *slot = None)
                .or_insert(Some(at));
        }
    }
    positions
}

fn is_wall(feature: &Feature) -> bool {
    matches!(&feature.definition.operation, FeatureOperation::SheetMetal(sheet)
        if matches!(sheet.kind, SheetMetalKind::Wall { .. }))
}

/// Marks the native `operation` of `record` as a record of a bend, with its
/// source kind and the features of `settings`.
fn state(
    operation: &mut FeatureOperation,
    record: &Record,
    history: &FeatureHistory,
    settings: &[(CodecName, String)],
) {
    let FeatureOperation::Native {
        kind,
        marker: marker @ None,
        source_settings,
        ..
    } = operation
    else {
        return;
    };
    let Some(source_kind) = kind_of(record, &history.features)
        .and_then(|kind| CodecName::new(&cadmpeg_ir::codec_id!("sldprt"), kind))
    else {
        return;
    };
    *kind = source_kind;
    *marker = Some(TimelineMarker::BendRecord);
    for (key, feature) in settings {
        if let Some(feature) = NonBlankString::new(feature.as_str()) {
            source_settings.insert(key.clone(), NativeOption::Text(Dimension::Literal(feature)));
        }
    }
}
