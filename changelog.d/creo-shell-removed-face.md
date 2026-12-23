### Fixed

- Creo: a shell that stores no list of affected faces now states the face it
  removes, where its entity table references exactly one face without an
  offset. A shell with two such references, or on a body with another face that
  it does not offset, still reports its removed faces as unread.
