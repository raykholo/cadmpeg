### Breaking

- A Fusion decode reads a sketch curve as profile geometry when a stored profile region selection names it as a boundary member, also when its curve tail states construction. Extrude profiles whose region boundaries include such curves resolve to sketch regions again instead of native picks, and the decode reports `sketch.selected-curve-construction-released`.
