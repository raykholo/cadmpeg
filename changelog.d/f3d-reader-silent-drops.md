### Fixed

- The Fusion reader states ellipses and elliptical arcs of 3D sketches, and
  the points at the center and the ends of a sketch ellipse.
- The Fusion reader counts a face that one step removes and adds again once.
- The Fusion reader places a work point of rule 1 on its vertex.
- The Fusion reader infers the body form of a Revolve whose record has no
  solid flag, and states the readable angle of a Draft of two angles.
- The Fusion reader reports each operand of a sketch, work point, Extrude,
  Revolve, Hole, Draft, Coil, joint, and mesh Reduce that it read but left out
  without a message. The new loss codes are `sketch.spatial-curve-degenerate`,
  `sketch.geometry-ownerless`, `sketch.entity-owner-unprojected`,
  `sketch.derivation-conflict`, `feature.parameter-value-unbound`,
  `feature.hole-position-sketch-point-unresolved`, `feature.hole-start-face-first-assumed`,
  `assembly.joint-motion-native`, `assembly.joint-limits-native`, and
  `assembly.rigid-group-member-unresolved`.
