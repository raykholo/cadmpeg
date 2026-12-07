// SPDX-License-Identifier: Apache-2.0
//! Solid Edge document decode.

use cadmpeg_core::decode::{ArenaClass, DecodeContext, View};
use cadmpeg_core::CodecError;
use cadmpeg_ir::codec::{DecodeBody, Decoded};
use cadmpeg_ir::document::SourceMeta;
use cadmpeg_ir::hash::digest::Sha256Digest;
use cadmpeg_ir::ids::ProductDefinitionId;
use cadmpeg_ir::products::{ExternalDocument, ProductDefinition};
use cadmpeg_ir::report::decode::DecodeTransfer;
use cadmpeg_ir::unknown::part::{Cause, DecodeParts, GivenUpRecord, Part};
use cadmpeg_ir::{CadIr, SourceFidelity};

use crate::{
    assembly, brep, container, dialect, features, loss::SolidEdgeLossCode, partition, parts_lite,
    settings,
};
use cadmpeg_container::compound::CompoundEntry;
use cadmpeg_parasolid::precision;
use cadmpeg_parasolid::records::PrimaryRecords;

pub(crate) fn decode(ctx: &DecodeContext<'_>, root: View<'_>) -> Result<Decoded, CodecError> {
    let snapshot = container::open(ctx, root)?;
    let mut ir = CadIr::empty();
    ir.source = Some(SourceMeta::classified(
        dialect::layers(),
        std::collections::BTreeMap::default(),
    ));
    let mut body = DecodeBody::new(DecodeTransfer::at(ctx.depth(), false));
    let mut fidelity = SourceFidelity::new(Sha256Digest::digest(root.window()));
    body.losses.extend(
        snapshot.deviations().map(|deviation| {
            SolidEdgeLossCode::ContainerNoncanonical.note(deviation.description())
        }),
    );
    let mut stored_resolutions = std::collections::BTreeMap::new();
    if !ctx.container_only() {
        let definition = root_definition();
        let mut product = ProductDefinition::root(definition.clone(), ExternalDocument::default());
        let cluster = match snapshot.stream(settings::CLUSTER_STREAM) {
            Some(entry) => match snapshot.open(ctx, entry) {
                Ok(cluster) => Ok(cluster),
                Err(error @ CodecError::ResourceLimit(_)) => return Err(error),
                Err(error) => Err(format!(
                    "the {} stream could not be read: {error}",
                    settings::CLUSTER_STREAM
                )),
            },
            None => Err(format!(
                "the document has no {} stream",
                settings::CLUSTER_STREAM
            )),
        };
        product.units = match &cluster {
            Ok(cluster) => {
                let sets = settings::property_sets(ctx, cluster.window());
                settings::unit_system(&sets, &mut body.losses)
            }
            Err(reason) => {
                body.losses
                    .push(SolidEdgeLossCode::UnitsUnread.note(format!(
                        "{reason}; the document unit system is not transferred"
                    )));
                None
            }
        };
        ir.model.product_definitions.push(product);
        if let Ok(cluster) = cluster {
            assembly::project(
                ctx,
                &snapshot,
                cluster,
                &definition,
                &mut ir,
                &mut body.losses,
            )?;
            features::project(
                ctx,
                &snapshot,
                cluster,
                &definition,
                &mut ir,
                &mut body.losses,
            )?;
        }
        let displays = match snapshot.stream(parts_lite::STREAM) {
            Some(entry) => match snapshot.open(ctx, entry) {
                Ok(stream) => parts_lite::display_states(stream.window()),
                Err(error @ CodecError::ResourceLimit(_)) => return Err(error),
                Err(_) => std::collections::BTreeMap::new(),
            },
            None => std::collections::BTreeMap::new(),
        };
        let mut found = false;
        let mut kernels = Vec::new();
        let mut given_up = Vec::new();
        for (ordinal, entry) in snapshot.entries().iter().enumerate() {
            let CompoundEntry::Stream(entry) = entry else {
                continue;
            };
            if !partition::is_primary(entry.path()) {
                continue;
            }
            found = true;
            // The losses of a partition that does not decode leave no body
            // to describe, so they join the report only with the partition.
            let mut partition_losses = vec![SolidEdgeLossCode::PrimaryStateAssumed.note(
                "primary partition supplies the saved body state; delta selection is unresolved",
            )];
            let source = match ctx.run_part(|| snapshot.open(ctx, entry))? {
                Ok(source) => source,
                Err(error) => {
                    let stream = cadmpeg_ir::ids::Identity::compose(
                        &cadmpeg_ir::identity_namespace!("solidedge", "container", "stream"),
                        cadmpeg_ir::ids::IdentityKey::encode_key_text(entry.path()),
                    );
                    body.losses.push(
                        GivenUpRecord::new(
                            stream,
                            Cause::Unreadable.of(&error),
                            format_args!("partition stream does not open: {error}"),
                        )
                        .loss(),
                    );
                    continue;
                }
            };
            let stream_name = cadmpeg_ir::stream_name!("solidedge:").with_suffix(entry.path());
            let mut cause = Cause::Unreadable;
            let result = ctx.run_part(|| {
                let payload = partition::payload(source).map_err(CodecError::from)?;
                let origin = brep::Origin::new(
                    stream_name.clone(),
                    cadmpeg_core::decode::u64_from_index(
                        payload.start().checked_sub(source.start()).ok_or_else(|| {
                            CodecError::Malformed(
                                "Parasolid payload lies before its partition stream".into(),
                            )
                        })?,
                    ),
                );
                let Some(records) = PrimaryRecords::read(payload.window())? else {
                    cause = Cause::Undecoded;
                    return Err(CodecError::Malformed(
                        "unsupported Parasolid partition header".into(),
                    ));
                };
                kernels.push((
                    partition::schema(payload).map_err(CodecError::from)?,
                    cadmpeg_parasolid::Carrier::new(entry.path().to_owned()),
                ));
                if !records.is_terminated() {
                    partition_losses.push(SolidEdgeLossCode::PartitionIncomplete.note(format!(
                        "partition node framing stopped at {}",
                        records.stop_offset().unwrap_or(0)
                    )));
                }
                let stream = u32::try_from(ordinal).map_err(|_| {
                    cause = Cause::Undecoded;
                    CodecError::Malformed("too many partition streams".into())
                })?;
                let (mut candidate, resolutions) = brep::project(
                    ctx,
                    &records,
                    stream,
                    &origin,
                    &displays,
                    &mut partition_losses,
                )?;
                candidate.finalize();
                // A partition is admitted as a document of its own; the decoded
                // document states one root over the bodies of every partition.
                candidate.state_root_definition(
                    ctx,
                    root_definition(),
                    ExternalDocument::default(),
                )?;
                // Past the projection, the decoder cannot tell a source defect
                // from a form it does not decode.
                cause = Cause::Undecoded;
                let report =
                    cadmpeg_ir::validate::validate_neutral_for_decode(ctx, &candidate, Vec::new())?;
                candidate
                    .model
                    .product_definitions
                    .retain(|definition| !definition.is_root());
                if std::env::var("SOLIDEDGE_DIAG_EDGES").as_deref() == Ok("1") {
                    diag_edges(ctx, &records, stream, &candidate, &report);
                }
                if !report.is_ok() {
                    return Err(CodecError::Malformed(
                        report
                            .findings
                            .iter()
                            .filter(|finding| {
                                finding.severity >= cadmpeg_ir::report::Severity::Error
                            })
                            .map(|finding| finding.message.as_str())
                            .collect::<Vec<_>>()
                            .join("; "),
                    ));
                }
                ctx.charge_entities(
                    cadmpeg_core::decode::u64_from_index(candidate.geometry.entity_count()),
                    "admit Solid Edge partition entities",
                )?;
                ir.try_append(
                    candidate.geometry,
                    candidate.model,
                    candidate.native,
                    |_| Ok(Ok::<_, CodecError>(())),
                )??;
                stored_resolutions.extend(resolutions);
                Ok::<_, CodecError>(())
            })?;
            match result {
                Ok(()) => body.losses.extend(partition_losses),
                Err(error) => {
                    let part = Part::at(
                        "solidedge",
                        "partition",
                        0,
                        source.window(),
                        [ArenaClass::Model],
                    )
                    .in_stream(stream_name);
                    given_up.push(ctx.give_up_part(part, cause, error)?);
                }
            }
        }
        if !found {
            body.losses.push(
                SolidEdgeLossCode::BodiesPending.note("document has no primary partition stream"),
            );
        }
        let mut layers = dialect::layers();
        for message in cadmpeg_parasolid::push_extras(
            &mut layers,
            cadmpeg_parasolid::extra_layers(kernels, &[]),
        ) {
            body.losses
                .push(SolidEdgeLossCode::KernelUnverified.note(message));
        }
        for matched in layers.iter() {
            if let Some(message) = cadmpeg_parasolid::unverified_message(matched) {
                body.losses
                    .push(SolidEdgeLossCode::KernelUnverified.note(message));
            }
        }
        ir.source = Some(SourceMeta::classified(
            layers,
            std::collections::BTreeMap::default(),
        ));
        ir.state_root_definition(ctx, root_definition(), ExternalDocument::default())?;
        for part in given_up {
            body.losses.push(part.commit(ctx, &mut ir, &mut fidelity)?);
        }
        body.losses.push(
            SolidEdgeLossCode::AttributesPending.note("body names and colours remain undecoded"),
        );
    }
    let mut precisions = Vec::new();
    for held in &ir.geometry.bodies {
        let res_linear = stored_resolutions.get(&held.id).copied().flatten();
        if let Some(linear) = res_linear.and_then(precision::linear_precision) {
            precisions.push(linear);
            continue;
        }
        let code = if res_linear.is_some() {
            SolidEdgeLossCode::BodyResolutionInvalid
        } else {
            SolidEdgeLossCode::BodyResolutionUnread
        };
        body.losses
            .push(code.note(precision::unusable_resolution_message(
                held.id.as_str(),
                res_linear,
            )));
    }
    ir.tolerances = precision::part_tolerances(precisions);
    body.transfer = DecodeTransfer::at(ctx.depth(), !ir.geometry.bodies.is_empty());
    Ok(Decoded {
        ir,
        body,
        source_fidelity: fidelity,
    })
}

fn root_definition() -> ProductDefinitionId {
    ProductDefinitionId::compose(
        &cadmpeg_ir::identity_namespace!("solidedge", "model", "product-definition"),
        cadmpeg_ir::identity_key!("root"),
    )
}

fn diag_edges(
    ctx: &DecodeContext<'_>,
    records: &PrimaryRecords,
    stream: u32,
    ir: &CadIr,
    report: &cadmpeg_ir::report::check::ValidationReport,
) {
    use cadmpeg_ir::ids::EdgeId;
    use cadmpeg_ir::math::Point3;
    use cadmpeg_ir::units::{binding_allowance, coincidence_allowance, tolerance_in_force};
    use cadmpeg_parasolid::records::node_type as kind;
    use std::collections::{BTreeMap, BTreeSet};

    let nodes: crate::geometry::Nodes<'_> =
        records.nodes().map(|node| (node.index(), node)).collect();
    let index = cadmpeg_ir::index::ModelIndex::new_model_only(ir);
    let mut census = BTreeMap::<u16, [usize; 5]>::new();
    for node in nodes.values().filter(|node| node.kind() == kind::EDGE) {
        let id = EdgeId::compose(
            &cadmpeg_ir::identity_namespace!("solidedge", "brep", "edge"),
            (u64::from(stream) << 32) | u64::from(node.index()),
        );
        let Some(edge) = ir.geometry.edges.iter().find(|edge| edge.id == id) else {
            continue;
        };
        let fins: Vec<_> = nodes
            .values()
            .filter(|fin| fin.kind() == kind::FIN && fin.pointer("edge") == Some(node.index()))
            .copied()
            .collect();
        let source = node
            .pointer("curve")
            .and_then(|id| nodes.get(&id).copied())
            .or_else(|| {
                fins.iter()
                    .find_map(|fin| fin.pointer("curve").and_then(|id| nodes.get(&id).copied()))
            });
        let Some(source) = source else { continue };
        let sign = |node: cadmpeg_parasolid::records::primary::Node<'_>| match node.char("sense") {
            Some(b'-') => "-",
            Some(b'+') => "+",
            _ => "0",
        };
        let counts = census.entry(source.kind()).or_default();
        counts[0] += 1;
        counts[1] += usize::from(sign(source) == "+");
        counts[2] += usize::from(sign(source) == "-");
        counts[3] += usize::from(fins.iter().any(|fin| sign(*fin) == "+"));
        counts[4] += usize::from(fins.iter().any(|fin| sign(*fin) == "-"));
        let mut chain = Vec::new();
        let mut seen = BTreeSet::new();
        let mut basis = source;
        while seen.insert(basis.index()) {
            chain.push(format!("{}:{}", basis.kind(), sign(basis)));
            if basis.kind() != kind::TRIMMED_CURVE {
                break;
            }
            let Some(next) = basis.pointer("basis_curve").and_then(|id| nodes.get(&id)) else {
                break;
            };
            basis = *next;
        }
        for _finding in report.findings.iter().filter(|finding| {
            finding.severity >= cadmpeg_ir::report::Severity::Error
                && finding.entity.as_deref() == Some(id.as_str())
                && (finding.rule
                    == cadmpeg_ir::rule_name!(
                        "geometry_consistency.edge-runs-against-curve-start-vertex"
                    )
                    || finding.rule
                        == cadmpeg_ir::rule_name!(
                            "geometry_consistency.edge-curve-endpoints-miss-edge-vertex"
                        ))
        }) {
            let measured = (|| {
                let curve = edge
                    .curve()
                    .and_then(|id| ir.geometry.curves.iter().find(|c| &c.id == id))?;
                let domain = edge
                    .param_range()
                    .map(|range| range.get())
                    .or_else(|| cadmpeg_ir::eval::bounded_curve_domain(curve))?;
                let ends = edge.ends.as_ref()?;
                let (start, start_tol) = index.vertex_position(ends.start.as_str())?;
                let (end, end_tol) = index.vertex_position(ends.end.as_str())?;
                let at_start =
                    cadmpeg_ir::eval::decode::curve_point(ctx, &curve.geometry, domain[0])
                        .ok()?
                        .get();
                let at_end = cadmpeg_ir::eval::decode::curve_point(ctx, &curve.geometry, domain[1])
                    .ok()?
                    .get();
                let fit = index
                    .procedural_curves_for_curve(
                        curve.id.as_str(),
                        cadmpeg_ir::index::StandardIndex,
                    )
                    .and_then(|curves| curves.first())
                    .and_then(|p| p.cache_fit_tolerance())
                    .map(|v| v.get());
                let tolerances = [edge.tolerance.map(|v| v.get()), *start_tol, *end_tol];
                let magnitude = [at_start, at_end, *start, *end]
                    .iter()
                    .flat_map(|p| [p.x, p.y, p.z])
                    .filter(|v| v.is_finite())
                    .fold(0.0_f64, |a, b| a.max(b.abs()));
                let bound = coincidence_allowance(
                    tolerance_in_force(ir.tolerances.linear, &tolerances),
                    &[fit],
                    magnitude,
                )
                .max(binding_allowance(
                    ir.tolerances.linear,
                    &[tolerances[0], tolerances[1], tolerances[2], fit],
                ));
                Some((
                    Point3::distance(at_start, *start).max(Point3::distance(at_end, *end)),
                    Point3::distance(at_start, *end).max(Point3::distance(at_end, *start)),
                    bound,
                ))
            })();
            let (fwd, rev, bound) = measured.unwrap_or((f64::NAN, f64::NAN, f64::NAN));
            let fin_senses = fins
                .iter()
                .map(|fin| sign(*fin))
                .collect::<Vec<_>>()
                .join(",");
            eprintln!("DIAG edge carrier={} carrier_sense={} basis_chain={} fin_senses={} trimmed={} trim_resolved={} fwd={:e} rev={:e} bound={:e}",
                source.kind(), sign(source), chain.join(","), if fin_senses.is_empty() { "0" } else { &fin_senses },
                u8::from(source.kind() == kind::TRIMMED_CURVE), u8::from(edge.param_range().is_some()), fwd, rev, bound);
        }
    }
    for (class, [edges, plus, minus, fin_plus, fin_minus]) in census {
        eprintln!("DIAG census carrier={class} edges={edges} carrier_plus={plus} carrier_minus={minus} fin_plus={fin_plus} fin_minus={fin_minus}");
    }
}
