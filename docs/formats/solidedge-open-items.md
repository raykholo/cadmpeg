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

**Known.** A swept surface stores a `section` curve, a unit `sweep` direction, and `scale`. With a null `scale` the sweep parameter is the distance along the direction. §10 states which fields of the lateral surface of a finite extrusion change with the depth, the profile dimensions, and the extrusion side. The lateral swept surface of an ordered-mode finite extrusion of one closed profile curve stores a null `scale` in each of 13 saves, which include copies of the part at a uniform scale factor and at a scale factor in one axis only. A copy at a uniform scale factor other than one keeps the swept record of the control after the equality mask: 0 runs, the same `sweep` signs, and an ELLIPSE (type 32) section. A copy at a scale factor in one axis only replaces the section with a B_CURVE (type 134) and gives 10 runs in the swept record. A drafted extrusion has no swept lateral surface that compares with the control. On no face of a swept surface in these saves does a fin carry an SP-curve or an edge carry a trimmed curve, so the saves do not relate a parameter span to a displacement along the sweep.

**Note.** Three scalar-reference slots at object offsets 363, 383, and 403 select x, y, and z factors, respectively. Their targets store the factor as an `f64` at offset 8. Each independent factor change from 2 to 3 changes one target value. The mixed factors are (2,3,4); the x-factor change gives (3,3,4). The no-edit repeat and source-size change preserve these values. Slots 423 and 443 retain zero scalar values under the origin changes. The origin changes alter repeated geometry coordinates, with displacement magnitudes 0.01, 0.02, and 0.03 for factors 2, 3, and 4. These coordinates do not locate an origin operand. A source-size change alters the feature record as well as its result coordinates. Two selected-body comparisons omit 3860 of 9860 field rows each. Empty swept-record tables with zero partition-coverage notes establish no surface inventory.

**Need.** Compare the two selected-body states directly, with a separate complete budget for feature-header fields and topology-proxy references. Locate the scale function name and the grammar that selects its operand block. Compare origin references through topology proxies to vertices with factors fixed, changing one origin coordinate by 0.01 m. Separate operand fields from the geometry embedded in the feature record. Enumerate primary partitions with an inspection executable that emits partition-coverage notes. Build a swept face with a non-null scale and an SP-curve or trimmed curve on that face; compare signed parameter span with displacement along the unit sweep. The independent-factor controls do not replace this swept-face control.

### DR-1015. Feature suppression, rollback and folders

**Question.** Which fields store a feature's suppressed state, the feature-tree rollback position, and the features a folder holds?

**Known.** The feature navigator object lists the features in order (§4.1). A folder is a `CLSID_JMFeatureGroup` entry of the navigator list. In documents without suppressed features and without a rollback, the navigator flag word is `0x08000003` or `0x08800013`.

**Need.** A document saved with one feature suppressed, one saved with the rollback position moved, and a no-edit resave of each.

### DR-1017. Group feature kind and feature operands

**Question.** Which field separates a mirror copy from a pattern in a `CLSID_JMGroup` feature, and where do swept, lofted, hole, round, chamfer and thin-wall features store their operands?

**Known.** A `CLSID_JMGroup` object has a different layout from a `CLSID_JMPart` object after its frame. Extruded and revolved features store their parameters in the slots of §6.1. Swept and lofted features store their first profile at the §5.3 position.

**Need.** Mirror and pattern documents that differ in one parameter, and documents of each other feature kind that differ in one parameter.

### DR-1097. Body role values and the position of body records

**Question.** Which role numbers other than 86 and 96 occur, which role number does a design sheet body or a design wire body carry, which field locates the first body record in a `CLSID_JMPartOwner` object, and what do the other bits of the flag word of a body entry state?

**Known.** The role numbers 86 and 96 are stated in §10.1. Body records and body entries are stated in §10.2 and §10.3. The position of the first body record differs between objects of different content.

**Need.** A part with a design sheet body and a part with a design wire body, and parts with a body in each state that changes bits of the flag word other than `0x0800`.

**Note.** A design sheet body and a design wire body cannot be created through the producer's automation interface: converting an open construction surface to a design body produces no model.

### DR-1021. Thin wall faces after the first

**Question.** Where does a thin wall with several open faces store the faces after the first?

**Known.** A thin wall stores a proxy of 881 bytes 152 bytes after the end of its function name, whatever number of faces the thin wall opens.

**Need.** A thin wall whose volume shows two open faces, saved from the Solid Edge user interface.

**Note.** The automation interface opens only the first face of a face array, so it cannot build the document.

### DR-1022. Tapped hole thread data

**Question.** At which offset does a tapped hole's `CLSID_JMHolePropData` object store its thread diameters and designation?

**Known.** A tapped hole's property data holds two `f64` diameters in millimetres, then a `u32` character count and the UTF-16LE thread designation. The block's offset varies with the object length. A tapped M6 hole with a 12.7 mm by 12.7 mm counterbore stores a tap drill diameter of 5 mm, and its solid removes about 200 mm³ more than a 5 mm bore with that counterbore.

**Need.** Tapped holes of two thread sizes, with and without a counterbore.

### DR-1025. Round set kinds

**Question.** What do the blend shape and the setback of a round set store?

**Known.** Set kind `1` is a constant radius and set kind `2` is a variable radius (§7.3). A corner round with unequal radii holds one set of kind `1` for each edge.

**Need.** A round with a conic or G2 blend shape and a round with a setback, each with a copy that differs in one value, saved from the Solid Edge user interface.
