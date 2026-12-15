### XX-TBD. Parasolid auxiliary list roles

**Question.** Which owner and list-type combinations of a Parasolid LIST identify design dependencies that must enter the neutral design history?

**Known.** The LIST fields are `node_id, list_type, notransmit, owner, next, previous, list_length, block_length, finger_index, finger_block, list_block`. `list_type` is a byte and `notransmit` is a logical. POINTER_LIS_BLOCK stores `n_entries, index_map_offset, next_block, entries[count]`. Its variable count precedes the XMT identity. The next-block pointer is independent of the counted entries. The field grammar is specified in `parasolid.md`, section 2. The field grammar alone does not establish a design operation or a dependency role for each owner and list type.

**Need.** Save a construction with one dependency, then change its referenced feature, suppress that feature, and restore it. Compare the LIST owner, list type, block chain, and counted entries across the saves. Repeat with a second dependency to distinguish ordered operands from auxiliary membership.
