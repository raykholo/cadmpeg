### Fixed

- Creo: a section arc is drawn counterclockwise from its first endpoint, as its
  file states. It was drawn the other way, which gave the remaining part of its
  circle.
- Creo: a section arc whose stored orientation has no read sense, or whose
  stored angles disagree with its endpoints, is left unread instead of drawn.
