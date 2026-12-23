### Fixed

- SLDPRT fillets and chamfers name an edge that lies beside a face of a later copy of a pattern, a mirror, or a shell, and resolve it in the stored state before the feature.
- SLDPRT face fillets state their two face sets from the item pairs that the fillet object stores. A form that the reader does not know leaves both sets unread.
- An SLDPRT fillet whose name repeats a class tag that the archive walk does not reach is a fillet and not a native operation, where the declaration order of its lane settles the tag.
