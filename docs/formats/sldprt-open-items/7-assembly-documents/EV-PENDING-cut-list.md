### EV-PENDING. Cut-list membership and feature results

**Question.** Which references in a `moCutListFolder_c` establish the selected bodies and the result of a neutral design operation?

**Known.** A `moCutListFolder_c` is a child of `moSolidBodyFolder_c`. It stores a feature, zero bytes, a `suObList` of bodies, and items. Each item stores identifiers and a `moCompSolidBody_c` or `moCompFeature_c` component. An item can also store property names, type names, expressions and values. The folder tail stores a word with value `2` or `3`. The body list establishes membership. The relation between the item identifiers, component references and history result bodies is unresolved.

**Need.** Save a part with two bodies in one cut-list item. Save it again after moving one body to another item, then after changing one item property. Compare the body list, item identifiers, component references and history result bodies. Establish whether each item only groups existing bodies or defines a body result.

**Note.** Assign an EV identifier before publication.
