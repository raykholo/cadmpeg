### Added

- Creo: the path of a trajectory sweep along a spline curve chain is the spline
  that the sweep definition stores, where the swept faces are centred on it. It
  transfers as a spatial sketch before the sweep
  (`feature.sweep-path-inferred`). A circular section of such a sweep is placed
  at the path start (`feature.sweep-section-frame-inferred`).
- Creo: a labelled datum table with a positional second entry is read, so the
  sections on its planes have their feature. The trajectory chain definition of
  a sweep is not counted as a section of it.
- Creo: a trajectory sweep or blend with a cap face at both ends is stated as a
  solid (`feature.sweep-solid-inferred`). A sweep whose circular section is
  placed at the path start names that sketch as its profile.
