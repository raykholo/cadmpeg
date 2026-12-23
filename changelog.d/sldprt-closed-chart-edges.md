### Fixed

- Keep the boundary of a SOLIDWORKS body closed where its edges run on surface intersections of a thread. An edge that passes through the start point of a closed intersection curve keeps its stored direction instead of taking the other arc of the curve, an intersection curve on a thread flank is refined on the turn that carries it, and an intersection curve trimmed past the start point of its chart is refined like any other.
