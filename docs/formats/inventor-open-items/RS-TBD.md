# RS-TBD. Segment family record semantics

**Question.** Which record classes in each RSe segment family have a complete field grammar and ownership joins?

**Known.** A segment pair consists of metadata and bulk streams with equal nonempty suffixes in the same storage. The metadata segment identifier selects a registry entry whose type name identifies the family. Metadata type descriptors give record class identifiers. Stored block descriptors give record payload lengths. The native segment-pair arena retains the structural pair independently of typed record projections. The `rse.segment-pair-untyped` charge counts these pairs, including pairs with typed records. It does not identify which class lacks semantics.

**Need.** Save a document with one construction in the selected segment family. Change one construction operand, save again, then suppress the construction and save again. Compare the registry type, metadata class identifiers, payload lengths, changed fields, and owner references. Group records by registry type, class identifier, and payload length. Establish exact framing and ownership before assigning construction semantics. Keep each unresolved record and its loss. Compare features, bodies, and retained records before and after a decoder change.
