// SPDX-License-Identifier: Apache-2.0
//! Region picks that name the first stroke of a sketch text of one character.
//!
//! The sketch stores no outline of a letter, so such a pick is stated as the text itself.

use serde_json::Value;

use super::{
    id, kind, operation, query, rows, sketch, text, topology, Mapping, SketchEntityId, SketchId,
    SolvedGeometry, SolvedSketch,
};
use crate::reader::features::one_outline;
use crate::reader::selection::Entities;

const FIRST_STROKE: &str = ".sketch_text.stroke-0";

/// The texts that `queries` pick, and the other queries; `None` where no query picks a text.
pub(super) fn split(
    queries: &[Value],
    inputs: &topology::Inputs<'_>,
) -> Mapping<Option<(Entities, Vec<Value>)>> {
    let sketches = inputs.sketches.borrow();
    let mut ids_absent = true;
    for source in queries {
        ids_absent &= rows(source, "deterministicIds")?.is_empty();
    }
    let mut texts: Option<Entities> = None;
    let mut others = Vec::new();
    for source in queries {
        let one_face = ids_absent || rows(source, "deterministicIds")?.len() == 1;
        let leaves = query::resolved_leaves(source).unwrap_or_default();
        let picked = match leaves.as_slice() {
            [leaf] if one_face => letter(leaf, &sketches),
            _ => None,
        };
        let Some((sketch, entity)) = picked else {
            others.push(source.clone());
            continue;
        };
        let known = texts.get_or_insert_with(|| Entities {
            sketch: sketch.clone(),
            entities: Vec::new(),
        });
        if known.sketch != sketch {
            return Err("letters of texts in several sketches are not supported yet".into());
        }
        if !known.entities.contains(&entity) {
            known.entities.push(entity);
        } else if !ids_absent {
            return Err("two sketch-region ids name the same letter of a text".into());
        }
    }
    Ok(texts.map(|texts| (texts, others)))
}

/// The text whose one letter is the face that `leaf` selects.
fn letter(leaf: &Value, sketches: &[SolvedSketch]) -> Option<(SketchId, SketchEntityId)> {
    kind(leaf, "FACE", "IMPRINT").ok()?;
    let native = operation(leaf, ".imprint").ok()?;
    let [boundary] = rows(leaf, "disambiguationData").ok()? else {
        return None;
    };
    if text(boundary, "disambiguationType").ok()? != "TOPOLOGY" {
        return None;
    }
    let [listed] = rows(boundary, "entities").ok()? else {
        return None;
    };
    let [edge, side] = listed.as_array()?.as_slice() else {
        return None;
    };
    // The letter lies on this side of its stroke.
    if side.as_i64() != Some(-1) || edge.get("disambiguationData").is_some() {
        return None;
    }
    kind(edge, "EDGE", "IMPRINT").ok()?;
    let source = edge.get("derivedFrom")?;
    kind(source, "EDGE", "SKETCH_ENTITY").ok()?;
    if operation(edge, ".imprint").ok()? != native || operation(source, ".wireOp").ok()? != native {
        return None;
    }
    let name = text(source, "sketchEntityId")
        .ok()?
        .strip_suffix(FIRST_STROKE)?;
    let solved = sketch::find(sketches, &id("sketch", native))?;
    let entity = solved.entity(&id("entity", &format!("{native}/{name}")))?;
    let SolvedGeometry::Text { content, .. } = &entity.geometry else {
        return None;
    };
    let mut drawn = content
        .content
        .as_str()
        .chars()
        .filter(|character| !character.is_whitespace());
    let single = drawn.next().is_some_and(one_outline) && drawn.next().is_none();
    (single && !entity.construction).then(|| (solved.id.clone(), entity.id.clone()))
}
