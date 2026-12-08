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

### DR-1097. Body roles, owner framing and active-body selection

**Question.** Which role numbers other than 86 and 96 occur, which role number does a design sheet body or a design wire body carry, which field locates the first body record in a `CLSID_JMPartOwner` object, what does the word at body-record offset 37 state, and which fields select the active body and the body type?

**Known.** Role numbers 86 and 96 are stated in §12.1. Body entries and owner body records are stated in §12.2 and §12.3. The position of the first owner body record depends on object content. The word at body-record offset 37 can differ from the PartsLiteData entry ordinal. Suppression can change the entry ordinal while that word stays the same. A change of active body leaves the two streams with growth steps of 54 and 102 bytes unchanged. Thus those streams do not select the active body. The 54-byte growth is three 18-byte space-map items; it does not establish a body-record stride. The 102-byte growth includes object frames; its division into body records remains unknown. A change of active body changes bit `0x02` of the word at PartsLiteData body-entry offset 12. The relation between this bit and the selected body remains unknown. Additional streams have the compound-file signature `D0 CF 11 E0 A1 B1 1A E1` and equal first 64 bytes. These bytes describe a compound container, rather than a body-type declaration.

**Need.** Use builder controls `base`, `bodies2-act2`, `bodies2-act1`, and `bodies3` with an entry for every body, explicit active-body readback and unmasked numeric owner fields. Change only the active body. Compare the offset-12 word for every entry and references for every owner. Add builder controls `features3`, `features3-suppress-first`, `features3-suppress-middle`, and `features3-suppress-last`: keep three features on one body and suppress only the named feature. Compare the count, first-record locator, record boundaries and trailing word. Add `bodies2-suppress-body1` and `bodies2-suppress-body2` to distinguish a body ordinal from an owner state word. Use `bodytype-igPartType` and `bodytype-igSheetMetalType` with successful type readback and compare the child stream payloads and owner references. Create a design sheet body and a design wire body through the user interface and compare role attributes. Change each remaining entry flag independently.

**Conflict.** A requested sheet-metal type reads back as part type. This control does not establish a sheet-metal type word.

**Note.** The complete-entry table has one entry per control, including controls with two and three bodies. Its offset-12 bit change cannot establish selector polarity for the omitted bodies. The object-frame table has zero rows. The child-reference table has zero rows with 11 failed stream extractions; the failures hide data needed for child-reference and body-type hypotheses. Storage and root extraction failure counts are zero. Seven owner prefixes pass the kind-1-or-2 filter. They contain one feature each. Their trailing words are 1 and 5. Equal trailing words occur for distinct body identifiers; thus this word is not a unique body identifier. The filter omits forms with other kind bytes and cannot establish the first-record locator or count grammar. Numeric owner words outside these prefixes are partly masked. A 41-byte prefix does not establish the next record boundary. The failed child streams have lengths 369, 394 and 403 bytes; each extraction exits with code 2. The byte counts of the error output do not state the cause. The codec charges `body.selection-unread` for unresolved body selection metadata.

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
