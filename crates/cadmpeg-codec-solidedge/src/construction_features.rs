// SPDX-License-Identifier: Apache-2.0
//! Construction surface operations.

use crate::extents::{measure_slot, slot, MM_PER_M};
use crate::features::{feature_id, Kind, Listed};
use crate::layout::construction_offset_slots;
use crate::loss::SolidEdgeLossCode;
use crate::psm::{Cluster, TypeTable};
use cadmpeg_core::decode::View;
use cadmpeg_ir::design::dimension::Dimension;
use cadmpeg_ir::design::feature::FeatureOperation;
use cadmpeg_ir::design::ops::dressup::{Offset, OffsetResult, OffsetSet};
use cadmpeg_ir::design::options::SheetOutput;
use cadmpeg_ir::design::selection::{Anchor, NativeSelections, Picks, Selection};
use cadmpeg_ir::document::CadIr;
use cadmpeg_ir::report::loss::LossNote;
use cadmpeg_ir::scalar::Length;
use std::collections::BTreeMap;

fn function_end(bytes: &[u8]) -> Option<usize> {
    let name = b"JMOffsetSurfaceAssocFunc\0";
    let mut ends = bytes
        .windows(name.len())
        .enumerate()
        .filter_map(|(at, value)| {
            (value == name
                && at
                    .checked_sub(4)
                    .and_then(|start| View::u32_le_at(bytes, start))
                    == Some(name.len() as u32))
            .then_some(at + name.len())
        });
    let end = ends.next()?;
    ends.next().is_none().then_some(end)
}

pub(crate) fn project(
    cluster: &Cluster<'_>,
    types: &TypeTable,
    listed: &[Listed],
    ir: &mut CadIr,
    losses: &mut Vec<LossNote>,
) {
    for entry in listed.iter().filter(
        |entry| matches!(&entry.kind, Kind::Other(class) if class == "CLSID_JMConstruction"),
    ) {
        let Some(object) = cluster.object(entry.object) else {
            continue;
        };
        let Some(end) = function_end(object.bytes) else {
            continue;
        };
        let source = slot(&object, end, construction_offset_slots::SOURCE).ok();
        let proxy = slot(&object, end, construction_offset_slots::FACES).ok();
        let distance = measure_slot(
            cluster,
            types,
            &object,
            end,
            construction_offset_slots::DISTANCE,
            "surface offset distance",
        )
        .ok()
        .and_then(|value| Length::new(value * MM_PER_M))
        .map(Dimension::Literal);
        let native = source.zip(proxy).and_then(|(source, proxy)| {
            NativeSelections::try_from(vec![format!(
                "solidedge:feature:{source:#x}/proxy:{proxy:#x}"
            )])
            .ok()
        });
        let Some(feature) = ir
            .design
            .features
            .iter_mut()
            .find(|feature| feature.id == feature_id(entry.object))
        else {
            continue;
        };
        feature.definition.operation = FeatureOperation::Offset(Box::new(Offset {
            sets: vec![OffsetSet {
                faces: Selection {
                    at: Anchor::Input,
                    picks: Picks::Unread,
                    native,
                },
                distance,
            }],
            result: OffsetResult::Copy(SheetOutput {
                solid: None,
                boolean: None,
            }),
            join: None,
            face_meeting: None,
            native_options: BTreeMap::new(),
            source_settings: BTreeMap::new(),
        }));
        losses.push(SolidEdgeLossCode::FeatureConstructionOffsetAssumed.note("the counted offset-surface function is read as a copy offset; the dimension is read along the selected surface normals; face membership and output closure are not resolved"));
    }
}

#[cfg(test)]
mod tests {
    use super::function_end;
    #[test]
    fn offset_function_requires_count_and_unique_name() {
        let name = b"JMOffsetSurfaceAssocFunc\0";
        let mut bytes = (name.len() as u32).to_le_bytes().to_vec();
        bytes.extend_from_slice(name);
        assert_eq!(function_end(&bytes), Some(bytes.len()));
        bytes[0] = 0;
        assert_eq!(function_end(&bytes), None);
        bytes[0] = name.len() as u8;
        bytes.extend_from_within(..);
        assert_eq!(function_end(&bytes), None);
    }
}
