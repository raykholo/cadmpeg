### Fixed

- Creo: a feature row now ends where the row of an unlisted feature begins, so
  an extrude or a hole no longer takes the datum tables and generated entities
  of the internal sketches stored after it.
- Creo: datum tables are read when the one labelled table stands in the row of
  an internal sketch.
- Creo: the sketch plane of a section whose location record closes with its
  null fields is now read, so the depth of its extrusion can be stated.
- Creo: an extrude whose side faces a later feature shortens keeps the depth
  between its two cap planes.
