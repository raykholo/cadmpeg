### DI-PENDING. Composite curve operands

**Question.** Which feature-input records define the ordered segments, segment senses, closure, and result reference of a composite curve?

**Known.** The Keywords history stores feature type text. Configuration object-name records supply source identity and construction order. These fields identify a history member; they do not establish its ordered curve operands. Section 2 defines component-reference curve source records for sweep paths. A reference to a composite curve does not define that curve's segments.

**Need.** Save a composite curve made from two sketch segments. Reverse the selection order, reverse one segment, then replace one segment with a model edge. Compare the owning feature-input records and their source references. Repeat with an open chain and a closed chain. Establish the segment count, ordering, orientation, and result namespace before assigning a neutral curve definition.

**Note.** The identifier is pending allocation by the reviewer.
