// SPDX-License-Identifier: Apache-2.0
use std::collections::BTreeMap;

use cadmpeg_ir::design::dimension::Dimension;
use cadmpeg_ir::design::feature::FeatureOperation;
use cadmpeg_ir::design::ops::body::{ScaleFactors, TransformBodies, TransformStep, Transformation};
use cadmpeg_ir::design::selection::{Anchor, Picks, Selection};
use cadmpeg_ir::document::CadIr;
use cadmpeg_ir::report::loss::LossNote;
use cadmpeg_ir::scalar::NonZeroReal;

use crate::extents::double_slot;
use crate::features::{feature_id, function_span, Kind, Listed};
use crate::layout::scale_feature;
use crate::loss::SolidEdgeLossCode;
use crate::psm::{Cluster, TypeTable};

pub(crate) fn project(
    cluster: &Cluster<'_>,
    types: &TypeTable,
    listed: &[Listed],
    ir: &mut CadIr,
    losses: &mut Vec<LossNote>,
) {
    for entry in listed {
        if !matches!(&entry.kind, Kind::Function(Some(name)) if name == "JMScaleBodyFunction") {
            continue;
        }
        let factors = read_factors(cluster, types, entry.object);
        let Some(factors) = factors else {
            losses.push(
                SolidEdgeLossCode::FeatureScaleUnread
                    .note("body-scale factors do not resolve in the fixed header form"),
            );
            continue;
        };
        let Some(feature) = ir
            .design
            .features
            .iter_mut()
            .find(|f| f.id == feature_id(entry.object))
        else {
            continue;
        };
        feature.definition.operation =
            FeatureOperation::TransformBodies(Box::new(TransformBodies {
                bodies: Selection {
                    at: Anchor::Input,
                    picks: Picks::Unread,
                    native: None,
                },
                transformation: Transformation {
                    steps: vec![TransformStep::Scale {
                        center: None,
                        factors: ScaleFactors::PerAxis {
                            factors,
                            frame: None,
                        },
                    }],
                    resolved: None,
                },
                mode: None,
                native_options: BTreeMap::new(),
                source_settings: BTreeMap::new(),
            }));
        losses.push(
            SolidEdgeLossCode::FeatureScaleSelectionUnread
                .note("body-scale source body and origin references are not resolved"),
        );
    }
}

fn read_factors(
    cluster: &Cluster<'_>,
    types: &TypeTable,
    id: u32,
) -> Option<[Dimension<NonZeroReal>; 3]> {
    let object = cluster.object(id)?;
    let (name, end) = function_span(&object)?;
    if name != "JMScaleBodyFunction" || end != scale_feature::FUNCTION_NAME + name.len() + 1 {
        return None;
    }
    let read = |at| {
        NonZeroReal::new(double_slot(cluster, types, &object, 0, at, "scale factor").ok()?)
            .map(Dimension::Literal)
    };
    Some([
        read(scale_feature::X_FACTOR)?,
        read(scale_feature::Y_FACTOR)?,
        read(scale_feature::Z_FACTOR)?,
    ])
}

#[cfg(test)]
mod tests {
    use super::*;
    use crate::psm::SpaceMap;
    use crate::test_support::{cluster_and_map, part_body, type_table, Object};

    #[test]
    fn independent_scale_factors_and_invalid_scalar() {
        for values in [
            [2.0_f64, 1.0, 1.0],
            [1.0, 2.0, 1.0],
            [1.0, 1.0, 2.0],
            [2.0, 3.0, 4.0],
            [3.0, 3.0, 4.0],
            [0.0, 3.0, 4.0],
        ] {
            let mut body = part_body("JMScaleBodyFunction");
            body.splice(124..134, 43_u32.to_le_bytes().into_iter().chain([0; 43]));
            body.resize(407 - 8, 0);
            let mut objects = Vec::new();
            for (i, at) in [363, 383, 403].into_iter().enumerate() {
                let id = u32::try_from(i + 2).expect("scalar id");
                body[at - 8..at - 4].copy_from_slice(&id.to_le_bytes());
                objects.push(Object {
                    id,
                    form: 1,
                    flags: 0,
                    body: values[i].to_le_bytes().to_vec(),
                });
            }
            objects.push(Object {
                id: 1,
                form: 0,
                flags: 0,
                body,
            });
            let (bytes, map) = cluster_and_map(&objects);
            let map = SpaceMap::parse(&map).expect("space map");
            let cluster = Cluster::parse(&bytes, &map).expect("cluster");
            let table = type_table(&["CLSID_JMPart", "Double Value Object"], &[]);
            let types = TypeTable::parse(&table).expect("types");
            let found = read_factors(&cluster, &types, 1);
            if values[0] == 0.0 {
                assert!(found.is_none());
            } else {
                assert_eq!(
                    found.expect("factors"),
                    values.map(|v| Dimension::Literal(NonZeroReal::new(v).expect("nonzero")))
                );
            }
        }
    }
}
