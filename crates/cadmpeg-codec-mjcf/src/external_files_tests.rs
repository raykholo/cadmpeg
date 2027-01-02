// SPDX-License-Identifier: Apache-2.0
//! Clean-room unit tests for MJCF `<include file="..."/>`, `<compiler meshdir>` /
//! `assetdir`, external binary and ASCII STL `<mesh file="..."/>`, and security
//! / path-escape / cycle-detection bounds.

use std::collections::BTreeMap;
use std::io::Cursor;

use cadmpeg_check::validate::validate_neutral;
use cadmpeg_core::decode::{
    Companion, CompanionError, Companions, DecodeArena, DecodeContext, DecodePolicy,
};
use cadmpeg_ir::codec::{Codec, ContentDigest, DecodeOptions, DecodeResult};
use cadmpeg_ir::physics::ColliderShape;
use cadmpeg_ir::report::strictness::Strictness;
use cadmpeg_ir::report::Severity;
use cadmpeg_ir::tessellation::TessellationMesh;
use cadmpeg_test_support::decode::with_companions;

use crate::MjcfCodec;

#[derive(Debug, Default)]
struct MemTree {
    root_name: Option<String>,
    files: BTreeMap<String, Vec<u8>>,
}

impl MemTree {
    fn with_root(name: impl Into<String>) -> Self {
        Self {
            root_name: Some(name.into()),
            files: BTreeMap::new(),
        }
    }

    fn insert(&mut self, path: impl Into<String>, bytes: Vec<u8>) {
        self.files.insert(path.into(), bytes);
    }

    fn resolve_key(anchor: Option<&str>, path: &str) -> Result<String, CompanionError> {
        let mut stack: Vec<&str> = Vec::new();
        if let Some(anc) = anchor {
            if let Some((dir, _)) = anc.rsplit_once('/') {
                for seg in dir.split('/') {
                    if !seg.is_empty() && seg != "." {
                        stack.push(seg);
                    }
                }
            }
        }
        if path.starts_with('/') || path.starts_with('\\') {
            return Err(CompanionError::Unread(
                "absolute path escapes the allowed folder".to_owned(),
            ));
        }
        for seg in path.split(['/', '\\']) {
            match seg {
                "" | "." => {}
                ".." => {
                    if stack.pop().is_none() {
                        return Err(CompanionError::Unread(
                            "path escapes the allowed folder".to_owned(),
                        ));
                    }
                }
                other => stack.push(other),
            }
        }
        Ok(stack.join("/"))
    }
}

impl Companions for MemTree {
    fn root_id(&self) -> Option<String> {
        self.root_name.clone()
    }

    fn open(
        &self,
        anchor: Option<&str>,
        path: &str,
        max_bytes: u64,
    ) -> Result<Companion, CompanionError> {
        let key = Self::resolve_key(anchor, path)?;
        let bytes = self.files.get(&key).ok_or(CompanionError::NotFound)?;
        if cadmpeg_core::decode::u64_from_index(bytes.len()) > max_bytes {
            return Err(CompanionError::Unread(format!(
                "exceeds the remaining input budget of {max_bytes} bytes"
            )));
        }
        Ok(Companion {
            id: key,
            bytes: bytes.clone(),
        })
    }
}

fn binary_stl_cube(side: f32) -> Vec<u8> {
    let h = side * 0.5;
    let c = [
        [-h, -h, -h],
        [h, -h, -h],
        [h, h, -h],
        [-h, h, -h],
        [-h, -h, h],
        [h, -h, h],
        [h, h, h],
        [-h, h, h],
    ];
    let tris = [
        [c[0], c[2], c[1]],
        [c[0], c[3], c[2]],
        [c[4], c[5], c[6]],
        [c[4], c[6], c[7]],
        [c[0], c[1], c[5]],
        [c[0], c[5], c[4]],
        [c[2], c[3], c[7]],
        [c[2], c[7], c[6]],
        [c[1], c[2], c[6]],
        [c[1], c[6], c[5]],
        [c[3], c[0], c[4]],
        [c[3], c[4], c[7]],
    ];
    let mut out = vec![0_u8; 80];
    out[..16].copy_from_slice(b"solid cube_bin  ");
    out.extend(u32::try_from(tris.len()).unwrap().to_le_bytes());
    for tri in tris {
        out.extend([0_u8; 12]);
        for v in tri {
            for coord in v {
                out.extend(coord.to_le_bytes());
            }
        }
        out.extend([0_u8; 2]);
    }
    out
}

fn ascii_stl_wedge() -> Vec<u8> {
    b"solid wedge\n\
      facet normal 0 0 -1\n\
        outer loop\n\
          vertex 0 0 0\n\
          vertex 0 0.1 0\n\
          vertex 0.1 0 0\n\
        endloop\n\
      endfacet\n\
      facet normal 0 -1 0\n\
        outer loop\n\
          vertex 0 0 0\n\
          vertex 0.1 0 0\n\
          vertex 0 0 0.1\n\
        endloop\n\
      endfacet\n\
      facet normal 1 1 1\n\
        outer loop\n\
          vertex 0.1 0 0\n\
          vertex 0 0.1 0\n\
          vertex 0 0 0.1\n\
        endloop\n\
      endfacet\n\
      facet normal -1 0 0\n\
        outer loop\n\
          vertex 0 0 0\n\
          vertex 0 0 0.1\n\
          vertex 0 0.1 0\n\
        endloop\n\
      endfacet\n\
    endsolid wedge\n"
        .to_vec()
}

fn assert_clean_check(decoded: &DecodeResult) {
    let report = validate_neutral(decoded.ir()).expect("validate_neutral");
    let bad: Vec<_> = report
        .findings
        .iter()
        .filter(|f| matches!(f.severity, Severity::Error | Severity::Warning))
        .collect();
    assert!(bad.is_empty(), "check findings: {bad:#?}");
}

#[test]
fn reads_external_stl_with_meshdir_assetdir_default_stem_and_inertiafromgeom() {
    let mut tree = MemTree::with_root("model.xml");
    // 0.2 m cube (volume = 0.008 m^3, mass at default density 1000 = 8.0 kg).
    tree.insert("geo/unit_box.stl", binary_stl_cube(0.2));
    tree.insert("geo/wedge_mesh.STL", ascii_stl_wedge());

    // `meshdir` overrides `assetdir`.
    let xml = br#"<mujoco model="ext_meshes">
      <compiler assetdir="wrong_dir" meshdir="geo" inertiafromgeom="auto"/>
      <asset>
        <mesh file="unit_box.stl"/>
        <mesh name="tall_wedge" file="wedge_mesh.STL" scale="1 1 2"/>
      </asset>
      <worldbody>
        <body name="block" pos="0.5 0 0">
          <joint name="slide_x" type="slide" axis="1 0 0"/>
          <geom name="g_box" type="mesh" mesh="unit_box"/>
        </body>
        <body name="fin" pos="0 0.3 0">
          <inertial pos="0 0 0" mass="1.0" diaginertia="0.01 0.01 0.01"/>
          <joint name="hinge_z" type="hinge" axis="0 0 1"/>
          <geom name="g_wedge" type="mesh" mesh="tall_wedge" pos="0 0 0.05"/>
        </body>
      </worldbody>
    </mujoco>"#;

    let decoded = with_companions(&MjcfCodec, xml, &tree).expect("decode");
    assert!(
        decoded.report().losses.is_empty(),
        "unexpected losses: {:#?}",
        decoded.report().losses
    );
    assert!(decoded.report().geometry_transferred());
    assert_clean_check(&decoded);

    let ir = decoded.ir();
    assert_eq!(ir.model.tessellations.len(), 2);
    assert_eq!(ir.model.colliders.len(), 2);
    assert!(ir
        .model
        .colliders
        .iter()
        .all(|c| c.shape == ColliderShape::ConvexHull));

    // Verify `inertiafromgeom="auto"` derived exact mass (8.0 kg) from the external STL cube!
    let block_occ = ir
        .model
        .occurrences
        .iter()
        .find(|o| o.name.as_deref() == Some("block"))
        .expect("block occ");
    let block_mp = ir
        .model
        .mass_properties
        .iter()
        .find(|mp| {
            matches!(
                &mp.target.entity,
                cadmpeg_ir::physics::PhysicsTarget::Occurrence { occurrence }
                    if occurrence == &block_occ.id
            )
        })
        .expect("derived mass properties for external STL cube");
    let mass = block_mp.mass.expect("mass").get();
    assert!((mass - 8.0).abs() < 1e-4, "derived mass={mass}");

    // Verify `tall_wedge` scale (z * 2 -> 0..200 mm) + geom pos z=50 mm -> max z = 250 mm.
    let wedge = &ir.model.tessellations[1];
    let TessellationMesh::List { vertices, .. } = wedge.mesh() else {
        panic!("expected list mesh");
    };
    let max_z = vertices
        .iter()
        .map(|p| p.get().z)
        .fold(f64::NEG_INFINITY, f64::max);
    assert!((max_z - 250.0).abs() < 1e-3, "max_z={max_z}");
}

#[test]
fn multi_file_mjcf_include_matches_equivalent_single_file_model() {
    let mut tree = MemTree::with_root("scene.xml");
    tree.insert("assets/cube.stl", binary_stl_cube(0.1));
    tree.insert(
        "common/materials.xml",
        br#"<mujocoinclude>
          <material name="paint" rgba="0.2 0.6 0.8 1.0"/>
        </mujocoinclude>"#
            .to_vec(),
    );
    tree.insert(
        "sub/arm.xml",
        br#"<mujoco model="arm_sub">
          <compiler angle="radian" assetdir="assets"/>
          <default>
            <joint damping="0.5"/>
          </default>
          <asset>
            <include file="../common/materials.xml"/>
            <mesh name="link_cube" file="cube.stl" scale="1 2 1"/>
          </asset>
          <worldbody>
            <body name="base" pos="0 0 0.1">
              <inertial pos="0 0 0" mass="2.0" diaginertia="0.02 0.02 0.02"/>
              <geom name="base_g" type="mesh" mesh="link_cube" material="paint"/>
              <include file="forearm.xml"/>
            </body>
          </worldbody>
          <actuator>
            <position name="act_elbow" joint="elbow" kp="25"/>
          </actuator>
        </mujoco>"#
            .to_vec(),
    );
    tree.insert(
        "sub/forearm.xml",
        br#"<mujocoinclude>
          <body name="forearm" pos="0 0 0.25">
            <joint name="elbow" type="hinge" axis="0 1 0" range="-1.0 1.0"/>
            <inertial pos="0 0 0.1" mass="1.0" diaginertia="0.01 0.01 0.005"/>
            <geom name="forearm_g" type="mesh" mesh="link_cube"/>
          </body>
        </mujocoinclude>"#
            .to_vec(),
    );

    let scene_xml = br#"<mujoco model="combined">
      <default>
        <geom friction="0.7"/>
      </default>
      <include file="sub/arm.xml"/>
    </mujoco>"#;

    let multi = with_companions(&MjcfCodec, scene_xml, &tree).expect("decode multi-file");
    assert!(
        multi.report().losses.is_empty(),
        "unexpected multi-file losses: {:#?}",
        multi.report().losses
    );
    assert_clean_check(&multi);

    // Equivalent single-file MJCF (same external STL mesh, no includes).
    let single_xml = br#"<mujoco model="combined">
      <compiler angle="radian" assetdir="assets"/>
      <default>
        <geom friction="0.7"/>
        <joint damping="0.5"/>
      </default>
      <asset>
        <material name="paint" rgba="0.2 0.6 0.8 1.0"/>
        <mesh name="link_cube" file="cube.stl" scale="1 2 1"/>
      </asset>
      <worldbody>
        <body name="base" pos="0 0 0.1">
          <inertial pos="0 0 0" mass="2.0" diaginertia="0.02 0.02 0.02"/>
          <geom name="base_g" type="mesh" mesh="link_cube" material="paint"/>
          <body name="forearm" pos="0 0 0.25">
            <joint name="elbow" type="hinge" axis="0 1 0" range="-1.0 1.0"/>
            <inertial pos="0 0 0.1" mass="1.0" diaginertia="0.01 0.01 0.005"/>
            <geom name="forearm_g" type="mesh" mesh="link_cube"/>
          </body>
        </body>
      </worldbody>
      <actuator>
        <position name="act_elbow" joint="elbow" kp="25"/>
      </actuator>
    </mujoco>"#;
    let single = with_companions(&MjcfCodec, single_xml, &tree).expect("decode single-file");
    assert!(single.report().losses.is_empty());
    assert_clean_check(&single);

    // Multi-file MJCF must produce the exact same bodies, placements, joints, meshes, and colliders!
    assert_eq!(
        multi.ir().model.occurrences,
        single.ir().model.occurrences,
        "occurrences mismatch"
    );
    assert_eq!(
        multi.ir().model.tessellations,
        single.ir().model.tessellations,
        "tessellations mismatch"
    );
    assert_eq!(
        multi.ir().model.colliders,
        single.ir().model.colliders,
        "colliders mismatch"
    );
    assert_eq!(
        multi.ir().model.mass_properties,
        single.ir().model.mass_properties,
        "mass properties mismatch"
    );
    assert_eq!(
        multi.ir().design.features,
        single.ir().design.features,
        "joint features mismatch"
    );
}

#[test]
fn detects_direct_and_indirect_include_cycles_and_depth_limit() {
    let mut tree = MemTree::with_root("root.xml");
    let root_xml = br#"<mujoco model="cycles">
      <include file="root.xml"/>
      <include file="a.xml"/>
      <include file="deep_0.xml"/>
      <worldbody>
        <body name="survivor" pos="0 0 0.5">
          <inertial pos="0 0 0" mass="1.0" diaginertia="0.01 0.01 0.01"/>
          <geom type="sphere" size="0.1"/>
        </body>
      </worldbody>
    </mujoco>"#;
    tree.insert("root.xml", root_xml.to_vec());
    tree.insert(
        "a.xml",
        br#"<mujocoinclude><include file="b.xml"/></mujocoinclude>"#.to_vec(),
    );
    tree.insert(
        "b.xml",
        br#"<mujocoinclude><include file="a.xml"/></mujocoinclude>"#.to_vec(),
    );
    for i in 0..36 {
        let next = i + 1;
        tree.insert(
            format!("deep_{i}.xml"),
            format!("<mujocoinclude><include file=\"deep_{next}.xml\"/></mujocoinclude>")
                .into_bytes(),
        );
    }
    tree.insert("deep_36.xml", b"<mujocoinclude/>".to_vec());

    let decoded = with_companions(&MjcfCodec, root_xml, &tree).expect("decode cycles safely");
    assert_clean_check(&decoded);
    // Survivor body is still decoded!
    assert_eq!(decoded.ir().model.occurrences.len(), 1);
    assert_eq!(
        decoded.ir().model.occurrences[0].name.as_deref(),
        Some("survivor")
    );

    let inc_losses: Vec<&str> = decoded
        .report()
        .losses
        .iter()
        .filter(|l| l.code.local_code() == "include.not-followed")
        .map(|l| l.message.as_str())
        .collect();
    assert!(
        inc_losses
            .iter()
            .any(|m| m.contains("root.xml") && m.contains("cycle")),
        "{inc_losses:#?}"
    );
    assert!(
        inc_losses
            .iter()
            .any(|m| m.contains("a.xml") && m.contains("cycle")),
        "{inc_losses:#?}"
    );
    assert!(
        inc_losses
            .iter()
            .any(|m| m.contains("maximum include depth")),
        "{inc_losses:#?}"
    );
}

#[test]
fn refuses_path_escapes_malformed_includes_and_bad_meshes_while_keeping_remainder() {
    let mut tree = MemTree::with_root("main.xml");
    tree.insert("bad.xml", b"<mujocoinclude><unclosed>".to_vec());
    tree.insert("wrong_root.xml", b"<robot name=\"r\"/>".to_vec());
    tree.insert("meshes/good.stl", ascii_stl_wedge());
    tree.insert("meshes/corrupt.stl", b"not an stl".to_vec());

    let xml = br#"<mujoco model="security">
      <compiler meshdir="meshes"/>
      <include file="../escape.xml"/>
      <include file="/etc/passwd"/>
      <include file="bad.xml"/>
      <include file="wrong_root.xml"/>
      <include file="missing.xml"/>
      <asset>
        <mesh name="esc" file="../../escape.stl"/>
        <mesh name="abs" file="/etc/passwd.stl"/>
        <mesh name="obj" file="part.obj"/>
        <mesh name="corrupt" file="corrupt.stl"/>
        <mesh name="absent" file="absent.stl"/>
        <mesh name="good" file="good.stl"/>
      </asset>
      <worldbody>
        <geom name="g_good" type="mesh" mesh="good"/>
      </worldbody>
    </mujoco>"#;

    let decoded = with_companions(&MjcfCodec, xml, &tree).expect("decode safely");
    assert_clean_check(&decoded);
    assert_eq!(decoded.ir().model.tessellations.len(), 1);

    let inc_losses: Vec<&str> = decoded
        .report()
        .losses
        .iter()
        .filter(|l| l.code.local_code() == "include.not-followed")
        .map(|l| l.message.as_str())
        .collect();
    assert_eq!(inc_losses.len(), 5, "{inc_losses:#?}");

    let mesh_losses: Vec<&str> = decoded
        .report()
        .losses
        .iter()
        .filter(|l| l.code.local_code() == "mesh.external-not-read")
        .map(|l| l.message.as_str())
        .collect();
    assert_eq!(mesh_losses.len(), 5, "{mesh_losses:#?}");

    // Also test escaping meshdir itself.
    let bad_dir = br#"<mujoco model="bad_meshdir">
      <compiler meshdir="../outside"/>
      <asset><mesh name="m" file="a.stl"/></asset>
      <worldbody><geom type="sphere" size="0.1"/></worldbody>
    </mujoco>"#;
    let decoded_dir = MjcfCodec
        .decode(&mut Cursor::new(bad_dir), &DecodeOptions::default())
        .expect("decode bad meshdir");
    assert!(decoded_dir.report().losses.iter().any(|l| {
        l.code.local_code() == "mesh.external-not-read" && l.message.contains("escapes")
    }));
}

#[test]
fn reports_oversized_external_stl_against_input_budget() {
    let mut tree = MemTree::with_root("main.xml");
    tree.insert("big.stl", binary_stl_cube(0.2));
    let xml = br#"<mujoco model="budget">
      <asset><mesh name="big" file="big.stl"/></asset>
      <worldbody>
        <geom name="m" type="mesh" mesh="big"/>
        <geom name="s" type="sphere" size="0.1"/>
      </worldbody>
    </mujoco>"#;

    let mut policy = DecodePolicy::default();
    policy.limits.max_input_bytes = u64::try_from(xml.len() + 100).unwrap();
    let arena = DecodeArena::new();
    let (ctx, view) = DecodeContext::from_root_bytes(xml, &arena, &policy).expect("ctx");
    let ctx = ctx.with_companions(&tree);
    let decoded = MjcfCodec
        .decode_with_context(&ctx, view, &Strictness::default(), ContentDigest::Record)
        .expect("decode completes");
    ctx.finish_session().expect("session finishes");

    assert!(decoded.report().losses.iter().any(|l| {
        l.code.local_code() == "mesh.external-not-read" && l.message.contains("big.stl")
    }));
    // Sphere collider still survived.
    assert_eq!(decoded.ir().model.colliders.len(), 1);
}
