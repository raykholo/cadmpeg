# Solid Edge open items

### DR-1010. Active partition stream and framing

**Question.** How does the document select active partition indices and apply paired delta streams?

**Known.** Primary partitions use `PARASOLID/STREAM<n>.P_B`. Paired `.D_B` streams contain Parasolid delta transmit data.

**Need.** Establish the site-to-partition reference and the saved delta-state selector.

### DR-1011. Governing versions and length units

**Question.** Which outer version fields govern document streams, and which field declares document display units?

**Known.** The root contains `Versions`, `DocVersion2`, and `BuildVersions`. The embedded kernel token selects the Parasolid grammar. Kernel geometry uses metres, which the reader converts to CADIR millimetres.

**Need.** Establish the outer version record fields, version admission rules, and display-unit declaration.

### DR-1013. Intersection direction without a chart

**Question.** Which native rule fixes intersection-curve parameter direction when the chart supplies no usable direction?

**Known.** An intersection record references two support surfaces and a chart, and carries a sense byte. A chart carries base-parameter, scale, and point fields.

**Need.** Establish chart-null semantics, the effects of support order and support sense, and the native parameter gauge.

### DR-1053. Swept surface with a stated scale

**Question.** What does a stated `scale` of a swept surface (type 67) do to the sweep parameter?

**Known.** A swept surface stores a `section` curve, a unit `sweep` direction, and `scale`. With a null `scale` the sweep parameter is the distance along the direction.

**Need.** A part whose swept face stores a non-null `scale`, with its edge or pcurve parameters along the sweep.

### DR-1015. Feature suppression, rollback and folders

**Question.** Which fields store a feature's suppressed state, the feature-tree rollback position, and the features a folder holds?

**Known.** The feature navigator object lists the features in order (§4.1). A folder is a `CLSID_JMFeatureGroup` entry of the navigator list. In documents without suppressed features and without a rollback, the navigator flag word is `0x08000003` or `0x08800013`.

**Need.** A document saved with one feature suppressed, one saved with the rollback position moved, and a no-edit resave of each.

### DR-1097. Body role values and the position of body records

**Question.** Which role numbers other than 86 and 96 occur, which role number does a design sheet body or a design wire body carry, which field locates the first body record in a `CLSID_JMPartOwner` object, and what do the other bits of the flag word of a body entry state?

**Known.** The role numbers 86 and 96 are stated in §13.1. Body records and body entries are stated in §13.2 and §13.3. The position of the first body record differs between objects of different content.

**Need.** A part with a design sheet body and a part with a design wire body, and parts with a body in each state that changes bits of the flag word other than `0x0800`.

**Note.** A design sheet body and a design wire body cannot be created through the producer's automation interface: converting an open construction surface to a design body produces no model.

### DR-1021. Topology proxy selections

**Question.** Which faces does a `CLSID_JMTopologyProxy` object select, how does an edge proxy select a curved edge, where does a thin wall with several open faces store the faces after the first, and how does a proxy name the topology of its creating feature?

**Known.** The geometry records of straight-edge, planar-face, vertex and circular-edge proxies are in §7.6. A 559-byte proxy selects one straight edge. It holds `16`, `0x80000000` and the identifier of a `CLSID_JMPart` feature at object offset 360. In every read proxy that feature is the only feature before the selecting feature, so whether it is the feature that created the edge is not established. A byte at object offset 70 differs between edges of one feature. An 827-byte proxy selects the reference face of a chamfer or the open faces of a thin wall. A thin wall stores a proxy of 881 bytes 152 bytes after the end of its function name, whatever number of faces the thin wall opens.

**Need.** A thin wall with two open faces whose volume shows both, and a chamfer on an edge that a cut created.

### DR-1025. Round set kinds

**Question.** What do the blend shape and the setback of a round set store?

**Known.** Set kind `1` is a constant radius and set kind `2` is a variable radius (§7.3). A corner round with unequal radii holds one set of kind `1` for each edge.

**Need.** A round with a conic or G2 blend shape and a round with a setback, each with a copy that differs in one value, saved from the Solid Edge user interface.

### DR-1027. Tapped hole with counterbore

**Question.** What does a hole of type `3` that has a counterbore remove, and which field stores the thread depth method?

**Known.** A tapped M6 hole of type `3` with a 12.7 mm by 12.7 mm counterbore stores a tap drill diameter of 5 mm and the thread values of §7.2. Its solid removes about 200 mm³ more than a 5 mm bore with that counterbore. A tapping treatment without a selected thread does not change the stored type: a counterbore hole stores `2` and a plain hole stores `0`. Both store the thread depth at offset 92.

**Need.** A hole with a selected thread and a counterbore, and a copy with another counterbore depth, each with its removed volume. A tapped hole with each thread depth method, saved with the same thread depth.

### DR-1028. Lofted feature operands

**Question.** Where does a lofted feature store its centreline and its ruled option?

**Known.** A lofted feature stores its sections, guide curves and closed option at the §5.3 positions. The slot 112 + 20·`n` bytes after the end of the function name names a `Double Value Object` of value `1`, and the slots 168 + 20·`n` and 196 + 20·`n` name no object, in an open loft, a closed loft and a guided loft.

**Need.** A loft with a centreline, and a ruled loft, each with a copy that changes the option.

**Note.** The Solid Edge automation interface has no argument or member for a ruled loft or a centreline, so a copy cannot be saved from it.

### DR-1034. Flange constants and options

**Question.** Which options set the flange object slots that hold the same value in every stored flange, and which values can the offset kind, the dimension side and the corner relief take?

**Known.** The `Double Value Object` slots at offsets 268, 352 and 460 of §10.3, the constants that follow the relief type, and the zero-valued `CLSID_JDim` that follows them hold the same value in every stored flange. The field that selects the 8-byte header extension of a 563-byte edge proxy (§7.6) is not established.

**Need.** A flange with each offset type, the dimension side, the corner relief option, and a flange of each kind created by the Flange command.

### DR-1102. Member record fields and activation in larger families

**Question.** What do the two words after the occurrence identifier of a replacement entry and the bytes after the occurrence list before the state word state (§9.5)? What selects a later active member when the first record lacks state bit 1 and all later records have state 3? What does the counted identifier list after the replacements state? What do the other state bits state?

**Known.** After the exclusion list a count precedes replacement triples and a counted object-identifier list and a zero word. Each block starts with `u32` `1`, carries class identifier `f0d6d0b1-a0d8-11ce-8aa2-08003601e988`, and ends with `u32` `0`. The last 3 bytes of an occurrence entry are zero. The state of each record after the first can be 3 with different members active. State 5 accompanies variable-length data after the occurrence list. `FamilyInfo` and the member table header can retain the first member name across activation changes.

**Need.** Two independent saves with component replacement in different members to check the replacement triples and resolve the two remaining words. Save a family with `FamilyInfo` naming a member other than the first. Vary member population and update controls separately, and compare the trailing data and state bits. Read the active member both before closing and after reopening.

**Conflict.** Activation before save and activation after reopen can differ while `FamilyInfo` retains the first name. The first record's bit 1 alone does not select a unique member in a larger family.

**Note.** The count tables contain 22 cases: 18 saved and reopened, and four failed. All 3202 stream extractions succeeded. The root name, property flags and publish streams have constant lengths of 10, 4 and 68 bytes. The master member table has 1655 bytes for the reference and independent equal control. Replacement controls increase its length by 36, 72 or 108 bytes. Relation controls increase its length by 8, 16, 0 or 4 bytes. These whole-stream length changes do not locate a field or establish an identifier's meaning. Population, update and member-property controls retain the master table length. Equal lengths do not establish equal bytes. The byte-comparison table is absent. The reader has no branch that skips that table after extraction; the supplied tables do not establish why it is absent. Compare the bytes before assigning replacement words, relation identifiers or state bits.
