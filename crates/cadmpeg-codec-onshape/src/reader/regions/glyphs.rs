// SPDX-License-Identifier: Apache-2.0
//! Filtered sketch regions of a sketch whose one solid curve entity is a text.

use super::{Mapping, SolvedSketch};
use crate::reader::sketch::{self, SolvedGeometry};

const WITH_CURVES: &str = "a filtered sketch-region query reads a sketch that joins a text with other curves or a second text; the text outlines are not stored, so the regions cannot be stated";
const UNSTATED_CONTROL: &str = "the sketch text stores a mirror, a control box or another field that the design text does not state";
const NO_OUTLINE_SOURCE: &str =
    "the sketch text stores no font, ascent or baseline direction, so its outlines are not determined";
const UNKNOWN_CHARACTER: &str =
    "the sketch text has a character whose count of outer outlines is not known";
const COUNT_DIFFERS: &str =
    "the sketch region ids do not count one region for each outer outline of the text characters";

/// Whether `stored` filtered region ids select the outlines of the text of `sketch`. `None`
/// when the sketch has no solid text.
pub(super) fn whole_text(
    sketch: &str,
    stored: usize,
    sketches: &[SolvedSketch],
) -> Option<Mapping<()>> {
    let solid = || {
        sketch::find(sketches, sketch)
            .into_iter()
            .flat_map(|solved| &solved.entities)
            .filter(|entity| !entity.construction && entity.geometry.kind() != "point")
    };
    solid().find(|entity| matches!(entity.geometry, SolvedGeometry::Text { .. }))?;
    let mut entities = solid();
    Some(match (entities.next(), entities.next()) {
        (Some(entity), None) => admit(&entity.geometry, stored),
        _ => Err(WITH_CURVES.into()),
    })
}

fn admit(geometry: &SolvedGeometry, stored: usize) -> Mapping<()> {
    let SolvedGeometry::Text {
        content,
        controls_stated,
        ..
    } = geometry
    else {
        return Err(WITH_CURVES.into());
    };
    if !controls_stated {
        return Err(UNSTATED_CONTROL.into());
    }
    if content.font.is_none() || content.height.is_none() || content.angle.is_none() {
        return Err(NO_OUTLINE_SOURCE.into());
    }
    let mut outlines = 0_usize;
    for character in content.content.as_str().chars() {
        outlines += outer_outlines(character).ok_or(UNKNOWN_CHARACTER)?;
    }
    if outlines == 0 || outlines != stored {
        return Err(COUNT_DIFFERS.into());
    }
    Ok(())
}

/// The outlines of `character` that no other outline of it contains, in an upright Latin text
/// font. The stored region count checks the sum.
fn outer_outlines(character: char) -> Option<usize> {
    match character {
        'i' | 'j' | ':' | ';' | '=' | '!' | '?' | '"' => Some(2),
        'a'..='z' | 'A'..='Z' | '0'..='9' => Some(1),
        '.' | ',' | '-' | '+' | '/' | '(' | ')' | '\'' | '_' | '&' => Some(1),
        ' ' => Some(0),
        _ => None,
    }
}
