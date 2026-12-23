### Added

- Creo: edges of a rolling-ball fillet surface are read. An edge against a
  plane face is the carrier boundary in that plane, and a seam between two
  fillet faces is the boundary at the angle that the edge's stored UV samples
  hold. A face bounded by two such arcs is admitted, so a swept tube with two
  flat caps transfers as a solid body.
