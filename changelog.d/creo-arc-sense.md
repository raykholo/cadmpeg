### Fixed

- Creo: a section arc is drawn only in the sense its file states as read
  (`arcorient` 0). An arc with another value is left unread instead of being
  drawn counterclockwise, which could give the other side of its circle.
