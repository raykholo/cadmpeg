// SPDX-License-Identifier: Apache-2.0
//! Native controls of corner relief and hem features.

use std::collections::BTreeMap;

use cadmpeg_ir::report::loss::LossNote;

use crate::carchive::reader::hex;
use crate::loss::SldprtLossCode;
use crate::records::{FeatureHistory, FeatureInputLane};

pub(crate) fn enrich(
    histories: &mut [FeatureHistory],
    lanes: &[FeatureInputLane],
) -> Vec<LossNote> {
    let children = histories
        .iter()
        .flat_map(|history| &history.features)
        .filter(|feature| {
            feature.kind == "HemBend" || super::component_paths::is_profile_feature_object(feature)
        })
        .filter_map(crate::records::Feature::source_value)
        .collect::<std::collections::HashSet<_>>();
    let mut notes = Vec::new();
    for feature in histories
        .iter_mut()
        .flat_map(|history| &mut history.features)
    {
        if !matches!(
            feature.input_class.as_deref(),
            Some("moHem_c" | "moCornerRelief_c")
        ) {
            continue;
        }
        let Some(source) = feature.source_value() else {
            continue;
        };
        for (lane_index, lane) in lanes.iter().enumerate() {
            let Some(begin) = lane
                .names
                .iter()
                .filter(|name| {
                    name.object_id.and_then(crate::records::ObjectId::value) == Some(source)
                })
                .map(|name| name.offset)
                .min()
            else {
                continue;
            };
            let end = lane
                .names
                .iter()
                .filter(|name| {
                    name.object_id
                        .and_then(crate::records::ObjectId::value)
                        .is_some_and(|id| id != source && !children.contains(&id))
                        && name.offset > begin
                })
                .map(|name| name.offset)
                .min()
                .unwrap_or(cadmpeg_core::decode::u64_from_index(
                    lane.native_payload.len(),
                ));
            for (key, value) in controls(lane, begin, end) {
                feature.properties.insert(
                    cadmpeg_core::nonblank_literal!("SheetFinish")
                        .with_suffix(&format!(".{lane_index}.{key}")),
                    value,
                );
            }
        }
        notes.push(SldprtLossCode::DesignSheetFinishUnread.note(format!(
            "{} retains native sheet-metal controls; the form controls and input topology are unresolved",
            feature.id,
        )));
    }
    notes
}

fn controls(lane: &FeatureInputLane, begin: u64, end: u64) -> BTreeMap<String, String> {
    let mut classes = lane
        .classes
        .iter()
        .filter(|class| class.offset >= begin && class.offset < end)
        .collect::<Vec<_>>();
    classes.sort_by_key(|class| class.offset);
    let mut out = BTreeMap::new();
    for (index, scalar) in lane.scalars.iter().enumerate() {
        if scalar.offset < begin || scalar.offset >= end {
            continue;
        }
        let Some(name) = lane.names.iter().find(|name| name.id == scalar.name) else {
            continue;
        };
        out.insert(format!("Scalar.{index}.Name"), name.value.clone());
        out.insert(
            format!("Scalar.{index}.Value"),
            scalar.value.get().to_string(),
        );
    }

    for (index, class) in classes.iter().enumerate() {
        if !is_control(&class.name) {
            continue;
        }
        let stop = classes.get(index + 1).map_or(end, |next| next.offset);
        let (Ok(start), Ok(stop)) = (usize::try_from(class.offset), usize::try_from(stop)) else {
            continue;
        };
        let Some(bytes) = lane.native_payload.get(start..stop) else {
            continue;
        };
        out.insert(format!("{index}.Class"), class.name.clone());
        out.insert(format!("{index}.Record"), hex(bytes));
    }
    out
}

fn is_control(name: &str) -> bool {
    matches!(
        name,
        "moOneCornerRelief_c"
            | "moCircularCornerReliefParameters_c"
            | "moRectangularCornerReliefParameters_c"
            | "moTearCornerReliefParameters_c"
            | "moHemEdgeChainData_c"
            | "moHemEdgeChain_c"
            | "moHemEdgeChainElement_c"
    )
}

#[cfg(test)]
mod tests;
