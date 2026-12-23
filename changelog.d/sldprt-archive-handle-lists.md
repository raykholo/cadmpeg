### Fixed

- SolidWorks: do not read the archive references of a sketch handle as sketch coordinates, arc end points or operand links, and do not read arc end points from the tail of a sentinel record. An arc with such a handle keeps its typed loss, and its profile is not reported as complete.
