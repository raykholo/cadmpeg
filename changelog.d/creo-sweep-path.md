### Fixed

- Creo: the path of a trajectory sweep is the curves that its curve reference
  names, not the whole sketch. A path with a curve that states no end points,
  such as a circle or a spline, still names the sketch. Both are marked as
  inferred (`feature.sweep-path-inferred`).
