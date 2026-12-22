// SPDX-License-Identifier: Apache-2.0
use super::{cross, json, unit, vector, xyz, Value};
use crate::reader::topology::{next::roundoff, sub};

pub(super) fn carrier(edge: &Value) -> Result<(Value, f64), String> {
    let curve = &edge["curve"];
    let geometry = &edge["geometry"];
    let center = vector(&curve["origin"], 1000.0)?;
    let start = vector(&geometry["startPoint"], 1000.0)?;
    let middle = vector(&geometry["midPoint"], 1000.0)?;
    let end = vector(&geometry["endPoint"], 1000.0)?;
    let sweep = crate::reader::number(geometry, "arcSweep")?;
    if sweep <= 0.0 || sweep > std::f64::consts::TAU {
        return Err("rollback circle arc sweep is outside (0, one turn]".into());
    }
    let clockwise = geometry["arcIsClockwise"]
        .as_bool()
        .ok_or("rollback circle arc turning sense is missing")?;
    let normal = unit(vector(&curve["normal"], 1.0)?)?;
    let axis = normal.map(|v| if clockwise { -v } else { v });
    let reference = unit(sub(start, center))?;
    let side = cross(axis, reference);
    let radius = crate::reader::number(curve, "radius")? * 1000.0;
    if radius <= 0.0 {
        return Err("rollback circle radius is not positive".into());
    }
    let tolerance = roundoff(&[center, start, middle, end]);
    if axis
        .iter()
        .zip(reference)
        .map(|(a, r)| a * r)
        .sum::<f64>()
        .abs()
        > super::super::PROFILE_NORMAL_PARALLEL_TOLERANCE
    {
        return Err("rollback circle start point is outside the carrier plane".into());
    }
    for (point, angle) in [(start, 0.0), (middle, sweep / 2.0), (end, sweep)] {
        if (0..3).any(|i| {
            let expected =
                center[i] + radius * (reference[i] * angle.cos() + side[i] * angle.sin());
            (point[i] - expected).abs() > tolerance
        }) {
            return Err("rollback circle stored points contradict its radius, turning axis, or arc sweep; parameter range is unstated".into());
        }
    }
    Ok((
        json!({"kind":"solved","value":{"kind":"circle","center":xyz(center),
        "axis":xyz(axis),"ref_direction":xyz(reference),"radius":radius}}),
        sweep,
    ))
}

#[cfg(test)]
mod tests;
