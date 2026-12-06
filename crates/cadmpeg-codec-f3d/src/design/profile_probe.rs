// SPDX-License-Identifier: Apache-2.0

use cadmpeg_ir::design::ids::SketchId;
use std::sync::OnceLock;

#[derive(serde::Serialize)]
struct Event<'a, T> {
    sketch: &'a SketchId,
    record: Option<u32>,
    stage: &'a str,
    counts: &'a [(&'a str, T)],
}

pub(super) fn emit(sketch: &SketchId, record: Option<u32>, stage: &str, counts: &[(&str, usize)]) {
    static ENABLED: OnceLock<bool> = OnceLock::new();
    if !*ENABLED
        .get_or_init(|| std::env::var("CADMPEG_F3D_PROFILE_PROBE").is_ok_and(|value| value == "1"))
    {
        return;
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

mod programs;
pub(super) use programs::{compact, counted};

pub(super) fn program(sketch: &SketchId, record: u32, stage: &str, counts: &[(&str, u64)]) {
    if !full_enabled() {
        return;
    }
    if let Ok(event) = serde_json::to_string(&Event {
        sketch,
        record: Some(record),
        stage,
        counts,
    }) {
        eprintln!("cadmpeg-f3d-profile {event}");
    }
}

pub(super) fn require<T>(
    sketch: &SketchId,
    record: u32,
    guard: &str,
    value: Option<T>,
) -> Option<T> {
    if value.is_none() {
        program(sketch, record, guard, &[]);
    }
    value
}

pub(super) fn full_enabled() -> bool {
    std::env::var("CADMPEG_PROFILE_PROBE_ALL").is_ok_and(|v| v == "1")
        && std::env::var("CADMPEG_F3D_PROFILE_PROBE").is_ok_and(|v| v == "1")
}

#[cfg(test)]
mod tests;

#[derive(serde::Serialize)]
struct ScopedEvent<'a> {
    stream: &'a str,
    scope_record: u32,
    record: u32,
    stage: &'a str,
    counts: &'a [(&'a str, usize)],
}

pub(crate) fn scoped(
    stream: &str,
    scope_record: u32,
    record: u32,
    stage: &str,
    counts: &[(&str, usize)],
) {
    if !full_enabled() {
        return;
    }
    if let Ok(event) = serde_json::to_string(&ScopedEvent {
        stream,
        scope_record,
        record,
        stage,
        counts,
    }) {
        eprintln!("cadmpeg-f3d-profile {event}");
    }
}

pub(crate) fn face(
    operand: &crate::records::topology::face::DesignFaceOperand,
    stage: &str,
    counts: &[(&str, usize)],
) {
    if let Some(stream) = crate::ids::native_stream(&operand.id) {
        scoped(
            stream,
            operand.scope_record_index,
            operand.record_index(),
            stage,
            counts,
        );
    }
}
