//! Scratch probe: never merged. Writes the arenas CADIR omits.

pub(crate) fn report(model: &cadmpeg_ir::document::Model) {
    if std::env::var_os("CADMPEG_F3D_PROBE").is_none() {
        return;
    }
    let probe = serde_json::json!({
        "features": &model.features,
        "sketches": &model.sketches,
        "history_bodies": &model.history_bodies,
        "feature_input_topologies": &model.feature_input_topologies,
        "feature_result_topologies": &model.feature_result_topologies,
        "product_definitions": &model.product_definitions,
        "occurrences": &model.occurrences,
    });
    eprintln!("CADMPEG_F3D_PROBE {probe}");
}
