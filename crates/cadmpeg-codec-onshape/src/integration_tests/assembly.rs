// SPDX-License-Identifier: Apache-2.0
//! Assembly product, placement and mate admission.
use crate::test_support::{assembly::*, read_bytes, Charge, Report};
use cadmpeg_core::json;
use cadmpeg_core::serde_erase::json;
use std::path::Path;

fn read(definition: serde_json::Value) -> (crate::reader::Model, Report) {
    let mut report = Report::default();
    let model = read_bytes(
        Path::new("synthetic.onshape-bundle"),
        &bundle(definition),
        &mut report,
    )
    .unwrap();
    let validation = cadmpeg_ir::validate::validate_neutral(&model.ir).unwrap();
    assert!(
        !validation
            .findings
            .iter()
            .any(|finding| finding.severity == cadmpeg_ir::report::Severity::Error),
        "{:?}",
        validation.findings
    );
    (model, report)
}
#[test]
fn shared_part_instances_keep_transforms_and_fixed_state() {
    let (model, report) = read(definition());
    assert_eq!(model.ir.geometry.bodies.len(), 1);
    assert_eq!(model.ir.model.occurrences.len(), 2);
    let first = model
        .ir
        .model
        .occurrences
        .iter()
        .find(|o| o.name.as_deref() == Some("first"))
        .unwrap();
    let second = model
        .ir
        .model
        .occurrences
        .iter()
        .find(|o| o.name.as_deref() == Some("second"))
        .unwrap();
    assert_eq!(first.prototype, second.prototype);
    assert_eq!(
        first.transform.unwrap().affine_rows(),
        [[0., -1., 0., 10.], [1., 0., 0., 20.], [0., 0., 1., 0.]]
    );
    assert_eq!(
        second.transform.unwrap().affine_rows(),
        [[0., -1., 0., 30.], [1., 0., 0., 40.], [0., 0., 1., 0.]]
    );
    let prototype = model
        .ir
        .model
        .product_definitions
        .iter()
        .find(|p| p.id == first.prototype)
        .unwrap();
    assert_eq!(
        prototype.bodies,
        vec![model.ir.geometry.bodies[0].id.clone()],
        "{:?}",
        report.losses()
    );
    assert_eq!(grounded_ids(&model.ir).len(), 1);
    assert!(joint_features(&model.ir).is_empty());
}
#[test]
fn nested_assembly_uses_parent_relative_placement() {
    const NESTED_TRANSLATION_TOLERANCE: f64 = 1e-12;
    let mut definition = definition();
    definition["rootAssembly"]["instances"] = json!([{"id":"sub","name":"sub","type":"Assembly","documentId":"document","elementId":"nested","configuration":"default"}]);
    definition["rootAssembly"]["occurrences"] = json!([
        {"path":["sub"],"transform":[1.,0.,0.,0.01,0.,1.,0.,0.,0.,0.,1.,0.,0.,0.,0.,1.]},
        {"path":["sub","child"],"transform":[1.,0.,0.,0.03,0.,1.,0.,0.,0.,0.,1.,0.,0.,0.,0.,1.]}
    ]);
    definition["subAssemblies"] = json!([{"documentId":"document","elementId":"nested","configuration":"default","instances":[part("child")]}]);
    let (model, _) = read(definition);
    assert_eq!(model.ir.model.occurrences.len(), 2);
    let child = model
        .ir
        .model
        .occurrences
        .iter()
        .find(|o| o.name.as_deref() == Some("child"))
        .unwrap();
    assert!(
        (child.transform.unwrap().affine_rows()[0][3] - 20.).abs() < NESTED_TRANSLATION_TOLERANCE
    );
}
#[test]
fn suppressed_instance_retains_its_product() {
    let mut definition = definition();
    definition["rootAssembly"]["instances"][1]["suppressed"] = json!(true);
    let (model, _) = read(definition);
    let second = model
        .ir
        .model
        .occurrences
        .iter()
        .find(|o| o.name.as_deref() == Some("second"))
        .unwrap();
    assert_eq!(second.suppressed, Some(true));
}
#[test]
fn mates_keep_evaluated_frames_and_report_unresolved_limits() {
    let mut definition = definition();
    let mut revolute = mate("revolute", "REVOLUTE");
    revolute["featureData"]["limits"] = json!({"minimum":-0.5,"maximum":1.0});
    definition["rootAssembly"]["features"] = json!([
        mate("fastened", "FASTENED"),
        revolute,
        mate("unsupported", "GEAR")
    ]);
    let (model, report) = read(definition);
    let joints = joint_features(&model.ir);
    assert_eq!(joints.len(), 2);
    assert_eq!(grounded_ids(&model.ir).len(), 1);
    let revolute = joints
        .iter()
        .map(|feature| joint_of(feature))
        .find(|joint| {
            matches!(
                joint.kind,
                cadmpeg_ir::design::ops::shared::JointKind::Motion {
                    motion: cadmpeg_ir::design::ops::shared::JointMotion::Revolute { .. },
                    ..
                }
            )
        })
        .unwrap();
    assert_eq!(
        connector_frame(revolute, 0).affine_rows(),
        [[1., 0., 0., 1.], [0., 1., 0., 2.], [0., 0., 1., 3.]]
    );
    assert!(report
        .losses()
        .iter()
        .any(|l| l.code.as_deref() == Some("onshape/assembly.mate-unsupported")));
    assert!(report
        .losses()
        .iter()
        .any(|l| l.code.as_deref() == Some("onshape/assembly.mate-limits-unresolved")));
}

#[test]
fn several_studios_have_distinct_geometry_identities() {
    let mut definition = definition();
    definition["rootAssembly"]["instances"][1]["elementId"] = json!("other");
    let mut other = definition["parts"][0].clone();
    other["elementId"] = json!("other");
    definition["parts"].as_array_mut().unwrap().push(other);
    let bytes = bundle_with_studios(definition, true);
    let mut report = Report::default();
    let model = read_bytes(Path::new("synthetic.onshape-bundle"), &bytes, &mut report).unwrap();
    assert_eq!(model.ir.geometry.bodies.len(), 2);
    assert_ne!(
        model.ir.geometry.bodies[0].id,
        model.ir.geometry.bodies[1].id
    );
    let first = model
        .ir
        .model
        .occurrences
        .iter()
        .find(|o| o.name.as_deref() == Some("first"))
        .unwrap();
    let second = model
        .ir
        .model
        .occurrences
        .iter()
        .find(|o| o.name.as_deref() == Some("second"))
        .unwrap();
    assert_ne!(first.prototype, second.prototype);
}

/// A record one studio drops leaves every record of another studio, also
/// where both studios' STEP text states the same instance labels.
#[test]
fn a_record_one_studio_drops_leaves_the_records_of_another_studio() {
    use cadmpeg_ir::codec::{Codec, DecodeOptions};
    use std::io::Cursor;
    let mut definition = definition();
    definition["rootAssembly"]["instances"][1]["elementId"] = json!("other");
    let mut other = definition["parts"][0].clone();
    other["elementId"] = json!("other");
    definition["parts"].as_array_mut().unwrap().push(other);
    let text = String::from_utf8(crate::test_support::step().to_vec()).unwrap();
    let unread = unreadable_plane_placement(&text);
    let bytes = bundle_with_other_studio(definition, Some(unread.as_bytes()));
    let result = crate::test_support::codec()
        .decode(&mut Cursor::new(bytes), &DecodeOptions::default())
        .unwrap();
    assert!(
        result
            .report()
            .losses
            .iter()
            .any(|loss| cadmpeg_ir::unknown::part::gives_up(&loss.code)),
        "{:#?}",
        result.report().losses
    );
    let ir = result.ir();
    let faces_of = |shell: &cadmpeg_ir::topology::Shell| {
        ir.geometry
            .faces
            .iter()
            .filter(|face| face.shell == shell.id)
            .count()
    };
    let mut counts = ir.geometry.shells.iter().map(faces_of).collect::<Vec<_>>();
    counts.sort_unstable();
    // The other studio's cube loses the face on the given-up plane; this
    // studio's cube keeps all six.
    assert_eq!(counts, [5, 6], "{:#?}", ir.geometry.faces);
}

/// `text` with the placement of its first plane holding a token that is no
/// parameter, so the placement is given up and the plane and its face drop
/// with it.
fn unreadable_plane_placement(text: &str) -> String {
    let refs = |line: &str| {
        line.split('#')
            .skip(1)
            .map(|tail| {
                tail.chars()
                    .take_while(char::is_ascii_digit)
                    .collect::<String>()
            })
            .collect::<Vec<_>>()
    };
    let instance = |line: &str| {
        let (label, rest) = line.split_once('=')?;
        Some((label.trim().to_owned(), rest.trim_start().to_owned()))
    };
    let plane = text
        .lines()
        .filter_map(instance)
        .find(|(_, rest)| rest.starts_with("PLANE("))
        .expect("a plane");
    let placement = format!("#{}", refs(&plane.1).last().cloned().expect("a placement"));
    text.lines()
        .map(|line| match instance(line) {
            Some((label, rest)) if label == placement => {
                let location = refs(&rest).first().cloned().expect("a location");
                format!("{label}=AXIS2_PLACEMENT_3D('',#{location},%,%);")
            }
            _ => line.to_owned(),
        })
        .collect::<Vec<_>>()
        .join("\n")
}

#[test]
fn malformed_placement_and_external_parts_retain_other_instances() {
    let mut definition = definition();
    definition["rootAssembly"]["occurrences"][1]["transform"] = json!([1., 2.]);
    definition["rootAssembly"]["instances"][1]["documentId"] = json!("external");
    let (model, report) = read(definition);
    assert_eq!(model.ir.model.occurrences.len(), 2);
    assert!(report
        .losses()
        .iter()
        .any(|loss| loss.code.as_deref() == Some("onshape/assembly.record-unsupported")));
    assert!(report
        .losses()
        .iter()
        .any(|loss| loss.code.as_deref() == Some("onshape/assembly.reference-unresolved")));
}

#[test]
fn evaluated_supported_mate_families_keep_their_degrees_of_freedom() {
    let mut definition = definition();
    definition["rootAssembly"]["features"] = json!([
        mate("slider", "SLIDER"),
        mate("cylindrical", "CYLINDRICAL"),
        mate("planar", "PLANAR"),
        mate("ball", "BALL")
    ]);
    let (model, _) = read(definition);
    let motions: Vec<_> = joint_features(&model.ir)
        .iter()
        .map(|feature| match &joint_of(feature).kind {
            cadmpeg_ir::design::ops::shared::JointKind::Motion { motion, .. } => motion.clone(),
            other => panic!("{other:?}"),
        })
        .collect();
    for expected in [
        cadmpeg_ir::design::ops::shared::JointMotion::Slider {
            axis: cadmpeg_ir::design::construction::FrameAxis::Z,
        },
        cadmpeg_ir::design::ops::shared::JointMotion::Cylindrical {
            axis: cadmpeg_ir::design::construction::FrameAxis::Z,
        },
        cadmpeg_ir::design::ops::shared::JointMotion::Planar {
            axis: cadmpeg_ir::design::construction::FrameAxis::Z,
        },
        cadmpeg_ir::design::ops::shared::JointMotion::Ball,
    ] {
        assert!(motions.contains(&expected), "{motions:?}");
    }
}

#[test]
fn unresolved_mate_quantities_remain_in_the_definition_asset() {
    use cadmpeg_ir::assets::AssetContent;
    use cadmpeg_ir::codec::{Codec, DecodeOptions};
    use std::io::Cursor;
    let mut definition = definition();
    let mut revolute = mate("revolute", "REVOLUTE");
    revolute["featureData"]["limits"] = json!({"minimum": -0.5, "maximum": 1.0});
    definition["rootAssembly"]["features"] = json!([revolute]);
    let bytes = bundle(definition.clone());
    let result = crate::test_support::codec()
        .decode(&mut Cursor::new(bytes), &DecodeOptions::default())
        .unwrap();
    let (ir, _, _) = result.into_parts();
    let asset = ir
        .model
        .assets
        .iter()
        .find(|asset| {
            asset
                .name
                .as_ref()
                .is_some_and(|name| name.as_str() == "assemblies/assembly/definition.json")
        })
        .unwrap();
    let AssetContent::Embedded { data } = &asset.content else {
        panic!("definition asset must be embedded");
    };
    assert_eq!(
        json::from_slice::<serde_json::Value>(data.as_bytes()).unwrap(),
        definition
    );
}

/// The `record.unreadable` losses of `report` that name the source record at
/// `address`.
fn charges(report: &Report, address: &str) -> Vec<String> {
    let record = crate::archive::source_record(address);
    let code = cadmpeg_ir::unknown::part::record_unreadable_kind().to_string();
    report
        .losses()
        .iter()
        .filter(|loss| {
            loss.code.as_deref() == Some(code.as_str())
                && loss
                    .detail
                    .split_whitespace()
                    .any(|word| word == record.as_str())
        })
        .map(|loss| loss.detail.clone())
        .collect()
}

const DEFINITION: &str = "assemblies/assembly/definition.json";

#[test]
fn an_instance_without_a_type_is_given_up_with_the_mates_that_need_it() {
    let mut definition = definition();
    definition["rootAssembly"]["instances"][1]
        .as_object_mut()
        .unwrap()
        .remove("type");
    definition["rootAssembly"]["features"] = json!([mate("fastened", "FASTENED")]);
    let (model, report) = read(definition);
    let charges = charges(&report, &format!("{DEFINITION}#/rootAssembly/instances/1"));
    let [charge] = charges.as_slice() else {
        panic!("one charge: {:?}", report.losses());
    };
    let joint = crate::reader::id("joint", "[]:fastened");
    assert!(
        charge.ends_with(&format!("; dropped=[{joint}]")),
        "{charge}"
    );
    assert!(joint_features(&model.ir)
        .iter()
        .all(|feature| feature.id.as_str() != joint));
    assert!(model
        .ir
        .model
        .occurrences
        .iter()
        .all(|placed| placed.name.as_deref() != Some("second")));
    assert_eq!(
        report
            .losses()
            .iter()
            .filter(|loss| loss.detail.contains(&joint))
            .count(),
        1,
        "{:?}",
        report.losses()
    );
}

/// A given-up instance names among its dropped records only the joints its
/// mates map to: a planar mate's sense needs the lost placement, and a mate
/// whose other connector has no frame maps to no joint.
#[test]
fn a_given_up_instance_names_only_the_joints_its_mates_map_to() {
    let mut definition = definition();
    definition["rootAssembly"]["instances"][1]
        .as_object_mut()
        .unwrap()
        .remove("type");
    let mut frameless = mate("frameless", "FASTENED");
    frameless["featureData"]["matedEntities"][0]
        .as_object_mut()
        .unwrap()
        .remove("matedCS");
    definition["rootAssembly"]["features"] = json!([
        mate("planar", "PLANAR"),
        frameless,
        mate("fastened", "FASTENED")
    ]);
    let (_, report) = read(definition);
    let charges = charges(&report, &format!("{DEFINITION}#/rootAssembly/instances/1"));
    let [charge] = charges.as_slice() else {
        panic!("one charge: {:?}", report.losses());
    };
    let joint = crate::reader::id("joint", "[]:fastened");
    assert!(
        charge.ends_with(&format!("; dropped=[{joint}]")),
        "{charge}"
    );
}

#[test]
fn a_repeated_instance_id_is_given_up_only_where_its_content_differs() {
    let repeat = format!("{DEFINITION}#/rootAssembly/instances/2");
    let mut same = definition();
    let first = same["rootAssembly"]["instances"][0].clone();
    same["rootAssembly"]["instances"]
        .as_array_mut()
        .unwrap()
        .push(first.clone());
    let (_, report) = read(same);
    assert!(
        charges(&report, &repeat).is_empty(),
        "{:?}",
        report.losses()
    );
    let mut different = definition();
    let mut other = first;
    other["name"] = json!("renamed");
    different["rootAssembly"]["instances"]
        .as_array_mut()
        .unwrap()
        .push(other);
    let (model, report) = read(different);
    assert_eq!(charges(&report, &repeat).len(), 1, "{:?}", report.losses());
    assert_eq!(model.ir.model.occurrences.len(), 2);
}

#[test]
fn assembly_rows_that_are_no_array_are_given_up() {
    for (path, address) in [
        (
            ["rootAssembly", "instances"].as_slice(),
            "#/rootAssembly/instances",
        ),
        (["parts"].as_slice(), "#/parts"),
        (
            ["rootAssembly", "features"].as_slice(),
            "#/rootAssembly/features",
        ),
    ] {
        let mut definition = definition();
        let field = path
            .iter()
            .fold(&mut definition, |value, key| &mut value[*key]);
        *field = json!(path.last());
        let (_, report) = read(definition);
        assert_eq!(
            charges(&report, &format!("{DEFINITION}{address}")).len(),
            1,
            "{address}: {:?}",
            report.losses()
        );
    }
}

#[test]
fn a_repeated_mate_id_is_given_up_only_where_its_content_differs() {
    let repeat = format!("{DEFINITION}#/rootAssembly/features/1");
    let mut same = definition();
    same["rootAssembly"]["features"] =
        json!([mate("fastened", "FASTENED"), mate("fastened", "FASTENED")]);
    let (_, report) = read(same);
    assert!(
        charges(&report, &repeat).is_empty(),
        "{:?}",
        report.losses()
    );
    let mut different = definition();
    different["rootAssembly"]["features"] =
        json!([mate("fastened", "FASTENED"), mate("fastened", "REVOLUTE")]);
    let (model, report) = read(different);
    assert_eq!(charges(&report, &repeat).len(), 1, "{:?}", report.losses());
    assert_eq!(joint_features(&model.ir).len(), 1);
    assert_eq!(grounded_ids(&model.ir).len(), 1);
}

#[test]
fn fetched_external_part_binds_final_part_id() {
    use std::io::{Cursor, Write};
    for (version, fetched, format, bound) in [
        ("v", true, 1, true),
        ("other", true, 1, false),
        ("v", false, 1, false),
        ("v", true, 0, false),
    ] {
        let mut definition = definition();
        for pointer in ["/rootAssembly/instances", "/parts"] {
            for row in definition
                .pointer_mut(pointer)
                .unwrap()
                .as_array_mut()
                .unwrap()
            {
                row["documentId"] = json!("remote");
                row["documentVersion"] = json!(version);
                row["configuration"] = json!("Yj0yO2E9MQ==");
            }
        }
        let mut entry = json!({"documentId":"remote","elementId":"studio","versionId":"v","configuration":"YT0xO2I9Mg=="});
        if fetched {
            entry["fetched"] = json!("external/0");
        }
        let members = json!({
            "manifest.json":{"schema":"dutchman.onshape-bundle/1","document":{"id":"document","microversion":"microversion"},"elements":[{"id":"assembly","type":"ASSEMBLY"}],"external_format":format,"external":[entry]},
            "assemblies/assembly/definition.json":definition,
            "assemblies/assembly/features.json":{"features":[]},
            "external/0/features.json":{"features":[]},
            "external/0/bodydetails.json":{"bodies":[{"id":"part","properties":{"name":"unit cube"}}]}
        });
        let mut zip = zip::ZipWriter::new(Cursor::new(Vec::new()));
        let options = zip::write::SimpleFileOptions::default();
        for (name, value) in members.as_object().unwrap() {
            zip.start_file(name, options).unwrap();
            zip.write_all(&json::to_vec(value).unwrap()).unwrap();
        }
        zip.start_file("external/0/export.step", options).unwrap();
        zip.write_all(crate::test_support::step()).unwrap();
        let bytes = zip.finish().unwrap().into_inner();
        let mut report = Report::default();
        let model = read_bytes(Path::new("synthetic.onshape-bundle"), &bytes, &mut report).unwrap();
        for occurrence in &model.ir.model.occurrences {
            let part = model
                .ir
                .model
                .product_definitions
                .iter()
                .find(|part| part.id == occurrence.prototype)
                .unwrap();
            assert_eq!(!part.bodies.is_empty(), bound);
        }
    }
}

/// A bundle with one fetched external studio. Each instance
/// and part row names the document `remote` and carries the fields that
/// `rows` leaves in it.
fn external_bundle(entry: &serde_json::Value, rows: impl Fn(&mut serde_json::Value)) -> Vec<u8> {
    use std::io::{Cursor, Write};
    let mut definition = definition();
    for pointer in ["/rootAssembly/instances", "/parts"] {
        for row in definition
            .pointer_mut(pointer)
            .unwrap()
            .as_array_mut()
            .unwrap()
        {
            row["documentId"] = json!("remote");
            row["configuration"] = json!("Yj0yO2E9MQ==");
            rows(row);
        }
    }
    let members = json!({
        "manifest.json":{"schema":"dutchman.onshape-bundle/1","document":{"id":"document","microversion":"microversion"},"elements":[{"id":"assembly","type":"ASSEMBLY"}],"external_format":1,"external":[entry]},
        "assemblies/assembly/definition.json":definition,
        "assemblies/assembly/features.json":{"features":[]},
        "external/0/features.json":{"features":[]},
        "external/0/bodydetails.json":{"bodies":[{"id":"part","properties":{"name":"unit cube"}}]}
    });
    let mut zip = zip::ZipWriter::new(Cursor::new(Vec::new()));
    let options = zip::write::SimpleFileOptions::default();
    for (name, value) in members.as_object().unwrap() {
        zip.start_file(name, options).unwrap();
        zip.write_all(&json::to_vec(value).unwrap()).unwrap();
    }
    zip.start_file("external/0/export.step", options).unwrap();
    zip.write_all(crate::test_support::step()).unwrap();
    zip.finish().unwrap().into_inner()
}

#[test]
fn omitted_or_empty_instance_microversion_binds_the_entrys() {
    let entry = json!({"documentId":"remote","elementId":"studio","microversionId":"m","configuration":"YT0xO2I9Mg==","fetched":"external/0"});
    for stated in [None, Some("")] {
        let bytes = external_bundle(&entry, |row| {
            if let Some(value) = stated {
                row["documentMicroversion"] = json!(value);
            }
        });
        let mut report = Report::default();
        let model = read_bytes(Path::new("synthetic.onshape-bundle"), &bytes, &mut report).unwrap();
        assert!(
            !report.losses().iter().any(|loss| {
                loss.states("external.reference-mismatch", Charge::Any)
                    || loss.states("assembly.reference-unresolved", Charge::Any)
            }),
            "{:?}",
            report.losses()
        );
        for occurrence in &model.ir.model.occurrences {
            let part = model
                .ir
                .model
                .product_definitions
                .iter()
                .find(|part| part.id == occurrence.prototype)
                .unwrap();
            assert!(!part.bodies.is_empty());
        }
    }
}

#[test]
fn captured_studio_histories_keep_their_placed_components() {
    let mut definition = definition();
    let mut other_part = part("third");
    other_part["elementId"] = json!("other");
    definition["rootAssembly"]["instances"]
        .as_array_mut()
        .unwrap()
        .push(other_part);
    definition["rootAssembly"]["occurrences"]
        .as_array_mut()
        .unwrap()
        .push(json!({"path":["third"],"transform":placement(0.05,0.06),"hidden":true}));
    let mut other = definition["parts"][0].clone();
    other["elementId"] = json!("other");
    definition["parts"].as_array_mut().unwrap().push(other);
    let bytes = edited(definition, |members| {
        members["manifest.json"]["elements"]
            .as_array_mut()
            .unwrap()
            .push(json!({"id":"other","type":"PARTSTUDIO"}));
        for studio in ["studio", "other"] {
            members[format!("partstudios/{studio}/features.json")] = json!({"features":[{
                "featureId":format!("{studio}-operation"),"name":studio,
                "featureType":"unknownFeature","suppressed":false,"parameters":[]
            }]});
        }
    });
    let mut archive = zip::ZipArchive::new(std::io::Cursor::new(bytes)).unwrap();
    let mut members = serde_json::Map::new();
    use std::io::Read;
    for index in 0..archive.len() {
        let mut member = archive.by_index(index).unwrap();
        if member.name().unwrap().ends_with(".json") {
            let mut data = Vec::new();
            member.read_to_end(&mut data).unwrap();
            members.insert(
                member.name().unwrap().to_owned(),
                json::from_slice(&data).unwrap(),
            );
        }
    }
    let bytes = pack(
        &serde_json::Value::Object(members),
        Some(crate::test_support::step()),
    );
    let mut report = Report::default();
    let model = read_bytes(Path::new("synthetic.onshape-bundle"), &bytes, &mut report).unwrap();
    let ir = &model.ir;
    assert_eq!(ir.model.occurrences.len(), 3);
    let occurrence = |name| {
        ir.model
            .occurrences
            .iter()
            .find(|o| o.name.as_deref() == Some(name))
            .unwrap()
    };
    assert_ne!(occurrence("first").id, occurrence("second").id);
    assert_eq!(
        occurrence("first").prototype,
        occurrence("second").prototype
    );
    assert_ne!(occurrence("first").prototype, occurrence("third").prototype);
    assert_eq!(occurrence("third").visible, Some(false));
    for (name, x, y) in [
        ("first", 10., 20.),
        ("second", 30., 40.),
        ("third", 50., 60.),
    ] {
        assert_eq!(
            occurrence(name).transform.unwrap().affine_rows(),
            [[0., -1., 0., x], [1., 0., 0., y], [0., 0., 1., 0.]]
        );
    }
    for (studio, placed) in [("studio", "first"), ("other", "third")] {
        let feature = ir
            .design
            .features
            .iter()
            .find(|f| f.name.as_deref() == Some(studio))
            .unwrap();
        assert_eq!(
            feature.component.as_ref(),
            Some(&occurrence(placed).prototype)
        );
        let scope = ir
            .design
            .scopes
            .iter()
            .find(|scope| scope.definition.as_str().ends_with(&format!("/{studio}")))
            .unwrap();
        assert!(!scope.roots.is_empty());
        assert!(!scope.current.is_empty());
        let roots: Vec<_> = ir
            .design
            .containers
            .iter()
            .filter(|container| scope.roots.contains(container.id()))
            .collect();
        assert_eq!(roots.len(), scope.roots.len());
        assert!(roots.iter().any(|container| match container {
            cadmpeg_ir::design::container::Container::Ordered { members, .. } => members.contains(
                &cadmpeg_ir::design::refs::Member::Feature(feature.id.clone())
            ),
            _ => false,
        }));
    }
    let validation = cadmpeg_ir::validate::validate_neutral(ir).unwrap();
    assert!(
        !validation
            .findings
            .iter()
            .any(|f| f.severity == cadmpeg_ir::report::Severity::Error),
        "{:?}",
        validation.findings
    );
}

#[test]
fn several_parts_do_not_assign_the_studio_history_to_one_part() {
    let mut definition = definition();
    let mut extra = definition["parts"][0].clone();
    extra["partId"] = json!("another");
    extra["name"] = json!("another body");
    definition["parts"].as_array_mut().unwrap().push(extra);
    let bytes = edited(definition, |members| {
        members["partstudios/studio/features.json"] = json!({"features":[{
            "featureId":"operation","name":"studio history","featureType":"unknownFeature",
            "suppressed":false,"parameters":[]
        }]});
    });
    let mut report = Report::default();
    let model = read_bytes(Path::new("synthetic.onshape-bundle"), &bytes, &mut report).unwrap();
    assert!(report
        .losses()
        .iter()
        .any(|loss| loss.code.as_deref() == Some("onshape/assembly.history-ownership-unresolved")));
    assert!(model
        .ir
        .design
        .features
        .iter()
        .find(|feature| feature.name.as_deref() == Some("studio history"))
        .unwrap()
        .component
        .is_none());
    assert_eq!(model.ir.model.occurrences.len(), 2);
}

#[test]
fn rotated_nested_placement_composes_to_captured_world_frame() {
    const TOLERANCE: f64 = 1e-12;
    let mut definition = definition();
    definition["rootAssembly"]["instances"] = json!([{"id":"sub","name":"sub","type":"Assembly","documentId":"document","elementId":"nested","configuration":"default"}]);
    definition["rootAssembly"]["occurrences"] = json!([
        {"path":["sub"],"transform":placement(0.01,0.02)},
        {"path":["sub","child"],"transform":placement(0.01,0.05)}
    ]);
    definition["subAssemblies"] = json!([{"documentId":"document","elementId":"nested","configuration":"default","instances":[part("child")]}]);
    let (model, _) = read(definition);
    let frame = |name| {
        model
            .ir
            .model
            .occurrences
            .iter()
            .find(|occurrence| occurrence.name.as_deref() == Some(name))
            .unwrap()
            .transform
            .unwrap()
            .affine_rows()
    };
    let parent = frame("sub");
    let child = frame("child");
    let expected = [[0., -1., 0., 10.], [1., 0., 0., 50.], [0., 0., 1., 0.]];
    for row in 0..3 {
        for column in 0..4 {
            let world = (0..3)
                .map(|k| parent[row][k] * child[k][column])
                .sum::<f64>()
                + if column == 3 { parent[row][3] } else { 0. };
            assert!((world - expected[row][column]).abs() < TOLERANCE);
        }
    }
}

#[test]
fn missing_studio_does_not_bind_another_studios_history() {
    let mut definition = definition();
    definition["rootAssembly"]["instances"][1]["elementId"] = json!("missing");
    let bytes = edited(definition, |members| {
        members["partstudios/studio/features.json"] = json!({"features":[{
            "featureId":"operation","name":"owned","featureType":"unknownFeature",
            "suppressed":false,"parameters":[]
        }]});
    });
    let mut report = Report::default();
    let model = read_bytes(Path::new("synthetic.onshape-bundle"), &bytes, &mut report).unwrap();
    let occurrences = &model.ir.model.occurrences;
    let first = occurrences
        .iter()
        .find(|o| o.name.as_deref() == Some("first"))
        .unwrap();
    let second = occurrences
        .iter()
        .find(|o| o.name.as_deref() == Some("second"))
        .unwrap();
    assert_ne!(first.prototype, second.prototype);
    let feature = model
        .ir
        .design
        .features
        .iter()
        .find(|f| f.name.as_deref() == Some("owned"))
        .unwrap();
    assert_eq!(feature.component.as_ref(), Some(&first.prototype));
    assert!(report
        .losses()
        .iter()
        .any(|loss| loss.states("assembly.reference-unresolved", Charge::Any)));
}

#[test]
fn missing_transform_keeps_the_other_instances_placement() {
    let mut definition = definition();
    definition["rootAssembly"]["occurrences"][1]
        .as_object_mut()
        .unwrap()
        .remove("transform");
    let (model, report) = read(definition);
    let first = model
        .ir
        .model
        .occurrences
        .iter()
        .find(|o| o.name.as_deref() == Some("first"))
        .unwrap();
    let second = model
        .ir
        .model
        .occurrences
        .iter()
        .find(|o| o.name.as_deref() == Some("second"))
        .unwrap();
    assert!(second.transform.is_none());
    assert_eq!(
        first.transform.unwrap().affine_rows(),
        [[0., -1., 0., 10.], [1., 0., 0., 20.], [0., 0., 1., 0.]]
    );
    assert!(report
        .losses()
        .iter()
        .any(|loss| loss.states("assembly.record-unsupported", Charge::Any)));
}

#[test]
fn recursive_subassembly_is_bounded_and_retains_unrelated_parts() {
    let mut definition = definition();
    let sub = json!({"id":"sub","name":"sub","type":"Assembly","documentId":"document","elementId":"nested","configuration":"default"});
    definition["rootAssembly"]["instances"]
        .as_array_mut()
        .unwrap()
        .push(sub.clone());
    definition["subAssemblies"] = json!([{"documentId":"document","elementId":"nested","configuration":"default","instances":[sub]}]);
    let (model, report) = read(definition);
    assert!(model
        .ir
        .model
        .occurrences
        .iter()
        .any(|o| o.name.as_deref() == Some("first") && o.transform.is_some()));
    assert!(model.ir.model.occurrences.len() <= 66);
    assert!(report.losses().iter().any(|loss| loss
        .states("assembly.record-unsupported", Charge::Any)
        && loss.detail.contains("depth limit")));
}
