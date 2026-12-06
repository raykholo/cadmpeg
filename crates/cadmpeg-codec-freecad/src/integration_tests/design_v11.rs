// SPDX-License-Identifier: Apache-2.0
//! The v11 design layer of every authored fixture.

use std::path::Path;

use super::*;
use cadmpeg_ir::report::check::Check;

#[test]
fn every_fixture_states_at_most_one_scope_that_passes_the_design_rules() {
    let fixtures =
        Path::new(env!("CARGO_MANIFEST_DIR")).join("../../corpus/freecad_fcstd/fixtures");
    let mut paths: Vec<_> = std::fs::read_dir(&fixtures)
        .expect("FreeCAD corpus fixtures")
        .map(|entry| entry.expect("fixture entry").path())
        .filter(|path| {
            path.extension()
                .is_some_and(|extension| extension == "FCStd")
        })
        .collect();
    paths.sort();
    assert!(paths
        .iter()
        .any(|path| path.ends_with("design_history.FCStd")));
    for path in paths {
        let bytes = std::fs::read(&path).expect("fixture bytes");
        let decoded = FcstdCodec
            .decode(&mut Cursor::new(bytes), &DecodeOptions::default())
            .expect("decode fixture");
        let ir = decoded.ir();
        assert!(ir.design.scopes.len() <= 1, "{}", path.display());
        let findings = cadmpeg_ir::validate_neutral(ir, Vec::new())
            .expect("validate the neutral model")
            .findings
            .into_iter()
            .filter(|finding| finding.check == Check::Design)
            .collect::<Vec<_>>();
        assert!(findings.is_empty(), "{}: {findings:#?}", path.display());
    }
}

#[test]
fn python_body_member_resolves_tip_and_unresolved_tip_keeps_body() {
    use cadmpeg_ir::design::container::{Container, OrderedKind, Rollback};
    use cadmpeg_ir::design::feature::FeatureOperation;
    use cadmpeg_ir::design::refs::{Member, Position};

    for tip in ["Bend", "Free", "Missing"] {
        let document = format!(
            r#"<Document SchemaVersion="4" FileVersion="1">
<Objects Count="5">
<Object type="PartDesign::Body" name="Body"/>
<Object type="Sketcher::SketchObject" name="Sketch"/>
<Object type="PartDesign::Pad" name="Pad"/>
<Object type="PartDesign::FeaturePython" name="Bend"/>
<Object type="Part::Feature" name="Free"/>
</Objects><ObjectData Count="5">
<Object name="Body"><Properties Count="3">
<Property name="Group" type="App::PropertyLinkList"><LinkList count="3"><Link value="Sketch"/><Link value="Pad"/><Link value="Bend"/></LinkList></Property>
<Property name="Tip" type="App::PropertyLink"><Link value="{tip}"/></Property>
<Property name="Shape" type="Part::PropertyPartShape"><Part file="Body.Shape.brp"/></Property>
</Properties></Object>
<Object name="Sketch"><Properties Count="0"/></Object>
<Object name="Pad"><Properties Count="1"><Property name="Shape" type="Part::PropertyPartShape"><Part file="Pad.Shape.brp"/></Property></Properties></Object>
<Object name="Bend"><Properties Count="2">
<Property name="Proxy" type="App::PropertyPythonObject"><Python type="BendProxy" module="BendModule"/></Property>
<Property name="Shape" type="Part::PropertyPartShape"><Part file="Bend.Shape.brp"/></Property>
</Properties></Object>
<Object name="Free"><Properties Count="0"/></Object>
</ObjectData></Document>"#
        );
        let brep = b"CASCADE Topology V1, (c) Matra-Datavision\nLocations 0\nCurve2ds 0\nCurves 0\nPolygon3D 0\nPolygonOnTriangulations 0\nSurfaces 0\nTriangulations 0\nTShapes 1\nVe 0.001 0 0 0 0 0 1001000 *\n+1 0 *";
        let bytes = archive_entries(&[
            ("Document.xml", document.as_bytes()),
            ("Body.Shape.brp", brep),
            ("Pad.Shape.brp", brep),
            ("Bend.Shape.brp", brep),
        ]);
        let decoded = FcstdCodec
            .decode(&mut Cursor::new(bytes), &DecodeOptions::default())
            .expect("synthetic Body");
        let ir = decoded.ir();
        let (id, members, rollback) = ir
            .design
            .containers
            .iter()
            .find_map(|container| match container {
                Container::Ordered {
                    id,
                    kind: OrderedKind::Body,
                    members,
                    rollback,
                    ..
                } => Some((id, members, rollback)),
                _ => None,
            })
            .expect("Body ordered container");
        let names = members
            .iter()
            .map(|member| {
                let Member::Feature(id) = member else {
                    panic!("feature member")
                };
                ir.design
                    .features
                    .iter()
                    .find(|feature| &feature.id == id)
                    .unwrap()
                    .native_ref
                    .as_deref()
                    .unwrap()
            })
            .collect::<Vec<_>>();
        assert_eq!(names, ["Sketch", "Pad", "Bend"]);
        let bend = ir
            .design
            .features
            .iter()
            .find(|feature| feature.native_ref.as_deref() == Some("Bend"))
            .unwrap();
        assert!(
            matches!(&bend.definition.operation, FeatureOperation::Native { kind, .. } if kind.as_str() == "fcstd:PartDesign::FeaturePython")
        );
        let at = if tip == "Bend" {
            assert_eq!(*rollback, Some(Rollback::End));
            Position::After(members[2].clone())
        } else {
            assert!(rollback.is_none());
            Position::After(Member::Container(id.clone()))
        };
        let current = ir.design.scopes[0]
            .current
            .iter()
            .find(|state| state.at == at)
            .expect("Body current state");
        assert_eq!(
            current.bodies,
            ir.geometry
                .bodies
                .iter()
                .map(|body| body.id.clone())
                .collect::<Vec<_>>()
        );
        assert_eq!(current.bodies.len(), 1);
        assert!(!ir.design.scopes[0]
            .current
            .iter()
            .any(|state| state.native_ref.as_deref() == Some("Pad")));
        let findings = cadmpeg_ir::validate_neutral(ir, Vec::new())
            .expect("validation")
            .findings;
        assert!(
            findings
                .iter()
                .all(|finding| finding.check != Check::Design),
            "{findings:#?}"
        );
        assert_valid_document(ir);
    }
}
