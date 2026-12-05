// SPDX-License-Identifier: Apache-2.0

use cadmpeg_ir::design::ids::SketchId;
use std::sync::OnceLock;

pub(super) fn emit(sketch: &SketchId, record: Option<u32>, stage: &str, counts: &[(&str, usize)]) {
    static ENABLED: OnceLock<bool> = OnceLock::new();
    if !*ENABLED
        .get_or_init(|| std::env::var("CADMPEG_F3D_PROFILE_PROBE").is_ok_and(|value| value == "1"))
    {
        return;
    }
    #[derive(serde::Serialize)]
    struct Event<'a> {
        sketch: &'a SketchId,
        record: Option<u32>,
        stage: &'a str,
        counts: &'a [(&'a str, usize)],
    }
    if let Ok(event) = serde_json::to_string(&Event {
        sketch,
        record,
        stage,
        counts,
    }) {
        eprintln!("cadmpeg-f3d-profile {event}");
    }
}
