// SPDX-License-Identifier: Apache-2.0
//! The placed sections of the NIST CTC-01 Creo part.

/// Each `NONAME` placement closes its frame with four null fields. The frames
/// are on the top face, the lower face and the end face of the plate, and one
/// looks down from the top face.
pub(super) fn nist_ctc_01_nameless_sections_state_their_frames(ir: &cadmpeg_ir::CadIr) {
    let native = ir
        .native
        .namespace_any("creo")
        .expect("native Creo records");
    let transforms = native
        .arenas()
        .get("feature_section_transforms")
        .expect("section transforms");
    for (section, origin, normal) in [
        ("917:405276", [0.0, 0.0, 0.0], [0.0, 0.0, 1.0]),
        ("917:409356", [0.0, 0.0, 0.0], [0.0, 0.0, 1.0]),
        ("1232:411195", [0.0, 0.0, 0.0], [0.0, 0.0, -1.0]),
        ("916:422071", [0.0, 0.0, -100.0], [0.0, 0.0, 1.0]),
        ("916:432878", [400.0, 0.0, 0.0], [1.0, 0.0, 0.0]),
    ] {
        let identity = format!("creo:feature:section_transform#{section}");
        let fields = transforms
            .iter()
            .find(|record| record.id() == identity)
            .unwrap_or_else(|| panic!("section {section} states a frame"))
            .fields()
            .expect("fields");
        let vector = |name: &str| {
            fields[name]
                .as_array()
                .expect("vector")
                .iter()
                .map(|value| value.as_f64().expect("coordinate"))
                .collect::<Vec<_>>()
        };
        assert_eq!(vector("origin"), origin, "{section}");
        assert_eq!(vector("normal"), normal, "{section}");
    }
}
