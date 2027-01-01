### Fixed

- Parasolid: the search for a point on a revolution, or on an offset of one, keeps the angle in one period around its start. An angle no longer ends up to 1e14 out, where its rounding alone moves the point.
- Parasolid: the search for a point on a sweep goes on until it converges. It no longer stops at the first point within the tolerance of the chart, which can be a millimeter away.
