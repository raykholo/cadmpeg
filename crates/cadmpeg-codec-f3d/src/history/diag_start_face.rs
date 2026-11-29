// SPDX-License-Identifier: Apache-2.0
//! Temporary start-face diagnostics.

use crate::history_records::{AsmHistoricalPlane, AsmHistoricalTopology, AsmHistory};
use crate::records::feature::scope::DesignParameterScope;
use cadmpeg_ir::features::evaluation::FeatureInputTopology;
use cadmpeg_ir::features::extents::ExtrudeStart;
use cadmpeg_ir::features::selections::FaceSelection;
use cadmpeg_ir::features::{Feature, FeatureDefinition, FeatureOperation};
use std::collections::HashMap;

fn stable_token(value: &str) -> u64 {
    let local = value
        .rsplit('@')
        .next()
        .unwrap_or(value)
        .trim_start_matches("f3d:");
    local.bytes().fold(0xcbf29ce484222325, |hash, byte| {
        (hash ^ u64::from(byte)).wrapping_mul(0x100000001b3)
    })
}

fn enabled() -> bool {
    std::env::var_os("CADMPEG_DIAG_START_FACE").is_some()
}

pub(crate) fn final_rows(features: &[Feature]) {
    if !enabled() {
        return;
    }
    for (ordinal, f) in features.iter().enumerate() {
        let extrude = matches!(
            f.evaluation.definition(),
            FeatureDefinition::Operation(FeatureOperation::Extrude { .. })
        );
        eprintln!(
            "diag3 final ordinal={ordinal} feature_token={} extrude={extrude}",
            stable_token(f.id.as_str())
        );
    }
}

#[derive(Default)]
struct Tokens;
impl Tokens {
    fn get(&mut self, value: impl ToString) -> u64 {
        stable_token(&value.to_string())
    }
}

fn plane(t: &AsmHistoricalTopology, slot: i64) -> Option<&AsmHistoricalPlane> {
    if !t.faces.contains(&slot) {
        return None;
    }
    let mut bindings = t.face_surfaces.iter().filter(|b| b.entity == slot);
    let b = bindings.next()?;
    if bindings.next().is_some() {
        return None;
    }
    let mut planes = t.surface_planes.iter().filter(|p| p.surface == b.carrier);
    let p = planes.next()?;
    planes.next().is_none().then_some(p)
}

fn evidence(
    t: &AsmHistoricalTopology,
    slot: i64,
    linear: f64,
) -> (usize, bool, Option<bool>, bool) {
    let index = super::historical_index::HistoricalIndex::new(t);
    let edges: Vec<_> = index.face_edges(slot).collect();
    let bounds = index.edge_bounds(&edges);
    let samples: Vec<_> = t
        .edge_samples
        .iter()
        .filter(|s| edges.contains(&s.edge))
        .collect();
    let agreement = plane(t, slot).filter(|_| !samples.is_empty()).map(|p| {
        samples
            .iter()
            .all(|s| s.interior.vector_from(p.origin).dot(p.normal).abs() <= linear)
    });
    (
        t.face_surfaces.iter().filter(|b| b.entity == slot).count(),
        plane(t, slot).is_some(),
        agreement,
        !edges.is_empty() && bounds.missing_evidence.is_empty(),
    )
}

pub(crate) fn emit(
    features: &[Feature],
    sketches: &[cadmpeg_ir::sketches::Sketch],
    inputs: &[FeatureInputTopology],
    scopes: &[DesignParameterScope],
    histories: &[AsmHistory],
    bindings: &HashMap<String, String>,
    linear: f64,
    angular: f64,
) {
    if std::env::var_os("CADMPEG_DIAG_START_FACE").is_none() {
        return;
    }
    static CALL: std::sync::atomic::AtomicU64 = std::sync::atomic::AtomicU64::new(0);
    let call = CALL.fetch_add(1, std::sync::atomic::Ordering::Relaxed);
    let mut tokens = Tokens;
    for (ordinal, f) in features.iter().enumerate() {
        let scope = scopes
            .iter()
            .find(|s| Some(s.id.as_str()) == f.native_ref.as_deref());
        let is_extrude = scope.is_some_and(|s| {
            crate::design::design_feature_family(&s.kind())
                == Some(crate::design::DesignFeatureFamily::Extrude)
        });
        let definition = match f.evaluation.definition() {
            FeatureDefinition::Operation(FeatureOperation::Extrude { start, .. }) => Some(start),
            _ => None,
        };
        if definition.is_none() && !is_extrude {
            continue;
        }
        eprintln!("diag3 pre call={call} local_ordinal={ordinal} feature_token={} definition_available={}", stable_token(f.id.as_str()), definition.is_some());
        let input = inputs.iter().find(|i| i.input_of == f.id);
        let state = super::face_selections::face_selection_state(f, scopes, bindings, histories);
        let scope_history = scope
            .and_then(|s| super::history_states::bound_scope_history(&s.id, bindings, histories));
        let previous = state.and_then(|s| {
            histories[s.history].topology(&histories[s.history].states()[s.previous])
        });
        let selected_state = super::selection::feature_selected_input_state_id(f);
        let selected_pair = scope_history.and_then(|h| {
            h.states()
                .iter()
                .find(|s| {
                    input
                        .and_then(|i| i.native_ref.as_deref())
                        .is_some_and(|id| id == s.id)
                })
                .or_else(|| {
                    selected_state.and_then(|id| h.states().iter().find(|s| s.state_id == id))
                })
                .map(|s| (h, s))
        });
        let selected_topology = selected_pair.and_then(|(h, s)| h.topology(s));
        let (start_variant, selection) = match definition {
            Some(ExtrudeStart::FromFace { face, .. }) => ("from_face", Some(face)),
            Some(ExtrudeStart::ProfilePlane {}) => ("profile_plane", None),
            Some(ExtrudeStart::OffsetProfilePlane { .. }) => ("offset", None),
            Some(ExtrudeStart::FromPlane { .. }) => ("from_plane", None),
            Some(ExtrudeStart::Unresolved {}) => ("unresolved", None),
            None => ("unavailable", None),
        };
        let (variant, ids, historical) = match selection {
            Some(FaceSelection::Historical { faces, .. }) => (
                "historical",
                faces.iter().map(|v| v.as_str()).collect::<Vec<_>>(),
                true,
            ),
            Some(FaceSelection::HistoricalPartial { faces, .. }) => (
                "historical_partial",
                faces.iter().map(|v| v.as_str()).collect(),
                true,
            ),
            Some(FaceSelection::Resolved { faces, .. }) => (
                "resolved",
                faces.iter().map(|v| v.as_str()).collect(),
                false,
            ),
            Some(FaceSelection::Faces(faces)) => {
                ("faces", faces.iter().map(|v| v.as_str()).collect(), false)
            }
            Some(FaceSelection::Native(_)) => ("native", Vec::new(), false),
            Some(_) => ("other", Vec::new(), false),
            None => ("none", Vec::new(), false),
        };
        let guard = if definition.is_none() {
            "definition"
        } else if selection.is_none() {
            "start_not_face"
        } else if input.is_none() {
            "input"
        } else if scope_history.is_none() {
            "scope_history"
        } else if state.is_none() {
            "scope_state_pair"
        } else if selected_topology.is_none() {
            "selected_topology"
        } else if previous.is_none() {
            "scope_topology"
        } else if ids.is_empty() {
            "selected_ids"
        } else {
            "none"
        };
        eprintln!("diag3 call={call} status ordinal={ordinal} operation={} start={start_variant} selection={variant} input={} selected_history={:?} scope_history={:?} selected_state={:?} scope_state={:?} preceding_state={:?} failed_guard={guard}", if definition.is_some() { "extrude" } else { "unavailable" }, input.is_some(), selected_pair.map(|(h,_)| tokens.get(&h.id)), scope_history.map(|h| tokens.get(&h.id)), selected_state.map(|s| tokens.get(format!("state:{s}"))), scope.and_then(|s| s.history_state_id()).map(|s| tokens.get(format!("state:{s}"))), state.map(|s| tokens.get(format!("state:{}",s.previous_state_id))));
        for id in ids {
            let slot = if historical {
                id.rsplit_once(':').and_then(|(_, s)| s.parse::<i64>().ok())
            } else {
                super::body_closures::stable_ref(id)
            };
            let token = tokens.get(id);
            let member = input.map(|i| i.faces.iter().any(|v| v.as_str() == id));
            eprintln!("diag3 call={call} slot ordinal={ordinal} token={token} lhs_kind={} rhs_kind=face_slot same_kind={} selected_input={member:?} selected_topology={:?} scope_topology={:?}", if historical { "historical_face_slot" } else { "face_entity" }, historical, slot.and_then(|s| selected_topology.map(|t| t.faces.contains(&s))), slot.and_then(|s| previous.map(|t| t.faces.contains(&s))));
            let Some(slot) = slot else {
                continue;
            };
            for (path, t) in [
                ("selected", selected_topology),
                ("scope", previous),
                (
                    "head",
                    scope_history.and_then(|h| h.states().last().and_then(|s| h.topology(s))),
                ),
            ] {
                eprintln!("diag3 call={call} face ordinal={ordinal} token={token} binding={path}:face_slot-face_surface-surface_plane evidence={:?}", t.filter(|t| t.faces.contains(&slot)).map(|t| evidence(t,slot,linear)));
            }
            let Some(h) = scope_history else {
                continue;
            };
            let target = selected_topology.and_then(|t| plane(t, slot));
            if !historical {
                let projected = input.and_then(|i| {
                    selected_pair.map(|(_, state)| {
                        let prefix = crate::ids::feature_input_prefix(&f.id, state.state_id);
                        let face = crate::ids::history_input_face_id(&prefix, slot);
                        (
                            i.faces.iter().any(|v| v == &face),
                            i.edge_geometry
                                .iter()
                                .any(|e| e.faces.iter().any(|v| v == &face)),
                            i.face_geometry.iter().any(|g| g.face == face),
                        )
                    })
                });
                eprintln!("diag3 entity call={call} feature_token={} entity_token={token} input_state={:?} projected_membership_edges_surface={projected:?} unavailable={}", stable_token(f.id.as_str()), selected_pair.map(|(_,s)| stable_token(&s.id)), if target.is_some() { "none" } else { "input_face_plane" });
                for (label, topology) in [
                    ("input", selected_topology),
                    ("head", h.states().last().and_then(|s| h.topology(s))),
                ] {
                    eprintln!("diag3 entity_binding call={call} entity_token={token} state_role={label} carrier_token={:?} evidence={:?}", topology.and_then(|t| t.face_surfaces.iter().find(|b| b.entity == slot)).map(|b| stable_token(&format!("carrier:{}", b.carrier))), topology.map(|t| evidence(t,slot,linear)));
                }
                for h in histories {
                    for state in h.states() {
                        if let Some(t) = h.topology(state).filter(|t| t.faces.contains(&slot)) {
                            eprintln!("diag3 entity_state call={call} entity_token={token} history={} state={} is_input={} plane_agreement={:?}", stable_token(&h.id), stable_token(&state.id), selected_pair.is_some_and(|(ih,is)| ih.id == h.id && is.id == state.id), target.zip(plane(t,slot)).map(|(a,b)| a.normal.cross(b.normal).length() <= angular && b.origin.vector_from(a.origin).dot(a.normal).abs() <= linear));
                        }
                    }
                }
            }
            for (producer, p) in features[..ordinal].iter().enumerate() {
                let Some(ps) =
                    super::face_selections::face_selection_state(p, scopes, bindings, histories)
                else {
                    continue;
                };
                if histories[ps.history].id != h.id {
                    continue;
                }
                let ph = &histories[ps.history];
                let before = ph.topology(&ph.states()[ps.previous]);
                let after = ph.topology(&ph.states()[ps.state]);
                let sweep = match p.evaluation.definition() {
                    FeatureDefinition::Operation(FeatureOperation::Extrude {
                        profile,
                        direction,
                        ..
                    }) => {
                        use cadmpeg_ir::features::extents::ExtrudeDirection;
                        let normal =
                            crate::design::face_resolve::extrude_profile_sketch_id(profile)
                                .and_then(|id| sketches.iter().find(|s| s.id == *id))
                                .and_then(cadmpeg_ir::sketches::Sketch::resolved_placement)
                                .map(|(_, n, _)| n.get());
                        match direction {
                            ExtrudeDirection::Explicit { vector, .. } => Some(vector.get()),
                            ExtrudeDirection::ProfileNormal {} => normal,
                            ExtrudeDirection::ReversedProfileNormal {} => {
                                normal.map(|n| n.scale(-1.0))
                            }
                            _ => None,
                        }
                    }
                    _ => None,
                };
                let sign = |v: f64| {
                    if v.abs() <= angular {
                        0
                    } else if v < 0.0 {
                        -1
                    } else {
                        1
                    }
                };
                eprintln!("diag3 producer call={call} feature_token={} producer_token={} direction_selected_normal_sign={:?} entity_result_plane_agreement={:?} entity_head_plane_agreement={:?} unavailable_direction={}", stable_token(f.id.as_str()), stable_token(p.id.as_str()), sweep.zip(target).map(|(d,t)| sign(d.dot(t.normal))), target.zip(after.and_then(|t| plane(t,slot))).map(|(a,b)| a.normal.cross(b.normal).length() <= angular && b.origin.vector_from(a.origin).dot(a.normal).abs() <= linear), target.zip(h.states().last().and_then(|s| h.topology(s)).and_then(|t| plane(t,slot))).map(|(a,b)| a.normal.cross(b.normal).length() <= angular && b.origin.vector_from(a.origin).dot(a.normal).abs() <= linear), sweep.is_none());
                let caps: Vec<_> = after
                    .into_iter()
                    .flat_map(|t| {
                        t.faces
                            .iter()
                            .filter(move |s| before.is_some_and(|b| !b.faces.contains(s)))
                            .filter_map(move |s| plane(t, *s))
                    })
                    .filter(|p| {
                        target
                            .is_some_and(|t| (p.normal.dot(t.normal).abs() - 1.0).abs() <= angular)
                    })
                    .collect();
                let signed: Vec<_> = caps
                    .iter()
                    .filter_map(|p| target.map(|t| p.origin.vector_from(t.origin).dot(t.normal)))
                    .collect();
                let directed: Vec<_> = caps
                    .iter()
                    .filter_map(|cap| {
                        target
                            .zip(sweep)
                            .map(|(t, d)| cap.origin.vector_from(t.origin).dot(d))
                    })
                    .collect();
                let start_cap = directed.iter().copied().reduce(f64::min);
                let end_cap = directed.iter().copied().reduce(f64::max);
                eprintln!("diag3 caps call={call} feature_token={} producer_token={} producer_input_state={} producer_result_state={} start_agreement={:?} end_agreement={:?} start_sign={:?} end_sign={:?}", stable_token(f.id.as_str()), stable_token(p.id.as_str()), stable_token(&ph.states()[ps.previous].id), stable_token(&ph.states()[ps.state].id), start_cap.map(|v| v.abs() <= linear), end_cap.map(|v| v.abs() <= linear), start_cap.map(|v| if v.abs() <= linear {0} else if v < 0.0 {-1} else {1}), end_cap.map(|v| if v.abs() <= linear {0} else if v < 0.0 {-1} else {1}));
                let near = signed.iter().copied().reduce(f64::min);
                let far = signed.iter().copied().reduce(f64::max);
                eprintln!("diag3 call={call} producer ordinal={ordinal} token={token} producer={producer} lhs_kind=face_slot rhs_kind=face_slot absent_before={:?} present_after={:?} parallel_caps={} near_agreement={:?} far_agreement={:?} near_sign={:?} far_sign={:?} bounds={:?}",before.map(|t| !t.faces.contains(&slot)),after.map(|t| t.faces.contains(&slot)),caps.len(),near.map(|v| v.abs()<=linear),far.map(|v| v.abs()<=linear),near.map(|v| if v.abs()<=linear {0} else if v<0.0 {-1} else {1}),far.map(|v| if v.abs()<=linear {0} else if v<0.0 {-1} else {1}),after.map(|t| evidence(t,slot,linear).3));
            }
        }
    }
}
