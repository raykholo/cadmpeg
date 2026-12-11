# Solid Edge open items

### DR-1010. Active partition stream and framing

**Question.** How does the document select active partition indices and apply paired delta streams?

**Known.** Primary partitions use `PARASOLID/STREAM<n>.P_B`. Paired `.D_B` streams contain Parasolid delta transmit data.

**Need.** Establish the site-to-partition reference and the saved delta-state selector.

### DR-1011. Governing versions

**Question.** Which outer version fields govern document streams?

**Known.** The root contains `Versions`, `DocVersion2`, and `BuildVersions`. The embedded kernel token selects the Parasolid grammar.

**Need.** Save a part after a change to the document version setting. Compare the outer version record fields and the document stream forms to establish version admission rules.

### DR-1013. Intersection direction without a chart

**Question.** Which native rule fixes intersection-curve parameter direction when the chart supplies no usable direction?

**Known.** An intersection record references two support surfaces and a chart, and carries a sense byte. A chart carries base-parameter, scale, and point fields.

**Need.** Establish chart-null semantics, the effects of support order and support sense, and the native parameter gauge.

### DR-1053. Swept surface with a stated scale

**Question.** What does a stated `scale` of a swept surface (type 67) do to the sweep parameter?

**Known.** A swept surface stores a `section` curve, a unit `sweep` direction, and `scale`. With a null `scale` the sweep parameter is the distance along the direction.

**Need.** A part whose swept face stores a non-null `scale`, with its edge or pcurve parameters along the sweep.

### DR-1017. Group feature kind and feature operands

**Question.** Which field separates a mirror copy from a pattern in a `CLSID_JMGroup` feature, where do functions outside §5.3 and `CLSID_JMGroup` features store their profiles, and where do swept, lofted, hole, round, chamfer and thin-wall features store their operands?

**Known.** A `CLSID_JMGroup` object has a different layout from a `CLSID_JMPart` object after its frame. A `CLSID_JMPart` object stores its function name at the position in §4.2. The profile positions for the nine functions in §5.3 are settled. Extruded and revolved features store their parameters in the slots of §6.1. Swept and lofted features store their first profile at the §5.3 position. The profile object stores its own frame and a plane identifier. The plane class and equality of its origin, `A` and `B` with the profile frame are unverified.

**Need.** Save mirror and pattern documents with one parameter changed. Save features with functions outside §5.3 with only the profile changed. Save documents of each other feature kind that differ in one parameter. Compare the feature operands. Save a profile on a moved or rotated plane and compare the profile frame with the referenced plane record.

### DR-1097. Body role values and the position of body records

**Question.** Which role numbers other than 86 and 96 occur, which role number does a design sheet body or a design wire body carry, which field locates the first body record in a `CLSID_JMPartOwner` object, and what do the other bits of the flag word of a body entry state?

**Known.** The role numbers 86 and 96 are stated in §13.1. Body records and body entries are stated in §13.2 and §13.3. The position of the first body record differs between objects of different content.

**Need.** A part with a design sheet body and a part with a design wire body, and parts with a body in each state that changes bits of the flag word other than `0x0800`.

**Note.** A design sheet body and a design wire body cannot be created through the producer's automation interface: converting an open construction surface to a design body produces no model.

### DR-1021. Thin wall faces after the first

**Question.** Where does a thin wall with several open faces store the faces after the first?

**Known.** The function stores an 827-byte planar proxy at name-relative offset 124 and an 881-byte planar proxy at offset 152. Their geometry records start at object offsets 108 and 162. Both one-face and two-face walls store these proxies. The first plane has normal +z; the second has normal -x, including when the other open face is +x. The second proxy does not identify the second open face. The slots at offsets 180 and 208 name no topology proxies. The feature object contains no other direct topology proxy reference. The reader states only the first open face and reports an unread selection because the complete open-face set is unknown.

**Need.** Compare the face-selection lists and proxy data of walls that open one face and two faces. Establish the stored count and reference scope that distinguish the added open face.

### DR-1261. Topology proxy creating feature

**Question.** Where do straight-edge proxies of other lengths store their creating-feature references?

**Known.** A 559-byte straight-edge proxy stores marker `16`, flags `0x80000000` and the creating `CLSID_JMPart` identifier at offsets 360, 364 and 368. The reader resolves this cluster-scoped reference for that form. Straight-edge proxies also have lengths 563 and 575; their geometry records follow their geometry class identifiers. The creating-feature reference positions for these forms remain unresolved. The meaning of the differing byte at object offset 70 remains unresolved. An 827-byte proxy selects the reference face of a chamfer.

**Need.** Save a chamfer on an edge that a cut created. Compare the creating-feature reference and header fields of each straight-edge proxy form with the selected edge's creating feature.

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

**Question.** Which controls set the remaining flange constants, the zero dimension and the edge-proxy header extension?

**Known.** For a full-edge flange, the `Double Value Object` at offset 352 after the function name holds `57`. The objects at offsets 552, 580, 608, 636, 664 and 720 hold `175`, `0.00254`, `0`, `0.001`, `44` and `44`. The dimension side, relief-extension kind, corner-relief kind and option mask are defined in §10.3. The zero-valued `CLSID_JDim` after the relief fields and the selector for the 8-byte header extension of a 563-byte edge proxy remain unresolved.

**Need.** A flange with an active offset and a changed offset value; a flange of each alternate Flange-command kind; and an edge selection with a changed proxy header extension. Compare the remaining constants and zero dimension against equal-construction controls.

**Note.** The automation interface requires additional selections for alternate flange kinds. The attempted legacy creation route fails before saving.

### DR-1056. Base contour flange corner relief

**Question.** Which slot of §10.5 states the corner relief of a base contour flange?

**Known.** The slots from offset 292 on hold relief and corner codes, among them 57, 44, 76, 5, 79 and 80, and are the same in every stored base contour flange.

**Need.** A base contour flange with a different corner relief. The interface that creates a base contour flange has no relief argument.

### DR-1103. Helical protrusion start and option selectors

**Question.** What selects the taper side and the slot at 520, how do end pitch and pitch increment define the pitch law, and where are the start angle and start plane stored?

**Known.** After the function name, the double slots at 352, 408, 436, 464 and 492 store the taper angle, end pitch, pitch increment, start radius and end radius. The slot at 520 holds `1`. A plane-limited helix uses extent kind `15`; a finite helix uses `13`. A profile on either side of the axis leaves these option slots unchanged.

**Need.** A helix with each taper side, two end pitches, two pitch increments, a start angle, and a start plane away from the profile. Compare each with a constant-pitch finite helix and with its option cleared.

**Note.** The automation interface has no writable taper-angle member on the helical protrusion. A start plane alone is rejected. A pair of limiting planes selects kind `15`.

### DR-1258. Type declaration relation word

**Question.** Which class relationship does the finite declaration relation word select?

**Known.** The declaration has a sequential index, marker `1`, and a relation word that is `0xFFFF` or finite. Both forms have the same name and trailing-text boundaries. Compact links retain their declaration-index reading. Older-release documents store finite relation words in about one declaration in twenty-three. In assembly documents the word is finite on the `JAsmRefPlane` and `ReferencePlaneObject` declarations once the document holds a user reference plane, and `0xFFFF` before; a second plane, another template or an added face style leaves it unchanged. Its value there equals the index of the `Style Manager` declaration. That declaration has the same index in documents from every assembly and weldment template of one release, so the saves do not separate a declaration index from a fixed code.

**Need.** A document from another release whose `Style Manager` declaration has another index, with and without a user reference plane. Compare the relation word with that index.

### DR-1263. Short dimension form

**Question.** Does the scalar of the 402-byte dimension form state the dimension value in the units of the standard form?

**Known.** The 402-byte form stores a marker at offset 112, a target identifier at 116, a repeated target at 166 and a finite scalar at 170. Extruded protrusions and cutouts store their finite depth through this form. Builder documents with set depths store their depths in the standard form.

**Need.** A part saved in the release that writes the 402-byte form, with one extrusion depth changed and the set value recorded. Compare the scalar at 170 with the set value.

### DR-1264. Additional extrusion extent forms

**Question.** What references govern extent kind `72` side `1`, and does through-all cutout side `6` extend on both sides?

**Known.** The parameter slots of §6.1 can hold extent kind `72` with side `1`, `2` or `3`. A through-all cutout can store side `6`. The decoder reads that side as through all on both sides and charges `feature.extent-side-assumed`. Extruded-feature objects can store double-value references at name-relative positions `120`, `148` and `176`, or `160`, `188` and `216`, instead of the §6.1 positions. The profile entry count at name-relative position `64` selects those positions: count `2` adds 20 bytes and count `4` adds 60 bytes. Kind `72` names a `CLSID_JMKeyPointExtent` at the depth slot. Its finite scalar at object offset `280` agrees with a one-sided depth for side `2` and a depth on each side for side `3`. The decoder applies that reading with `feature.extent-keypoint-assumed`. Side `1` remains unread because its scalar does not establish the limiting body planes.

**Need.** Save a through-all cutout with each direction and compare its side code and removed material. Save an extrusion of kind `72` with side `1` and change only its selected keypoint. Compare the extent object, its topology proxy and the limiting body planes.

### DR-1269. Swept path topology proxy

**Question.** How does a swept feature select a path through a topology proxy?

**Known.** A `JMMultiSweepProtrusionFunction` can name a `CLSID_JMTopologyProxy` 72 bytes after its function name and a `CLSID_JProfile` 104 bytes after the name. A straight-edge proxy stores the geometry stated in §7.6. The sketch path reader requires a profile identifier.

**Need.** Save a sweep along a selected body edge and a copy with another edge selected. Compare the path proxy and the section reference.

### DR-1270. Cutout extent selectors

**Question.** What extent does kind `72` select, and what direction does side
`6` select for a through-all cutout?

**Known.** The extent-kind and side slots of `JMCutoutFunction` reference
`Double Value Object` records. Kind `16` occurs with side `6`. Kind `72`
occurs with side `1` or `3`. `JMProtrusionFunction` also stores kind `72`
with side `2` or `3`. Kind `72` names a `CLSID_JMKeyPointExtent` whose
finite scalar at offset `280` supplies the distance for side `2` and the
distance on each side for side `3`. Side `1` does not establish the limiting
body planes. The decoder charges `feature.extent-keypoint-assumed` for the
stored-distance reading and `feature.extent-side-assumed` for the reading
of side `6` as through all on both sides. This item and DR-1264 retain the
same unresolved direction and keypoint-selection cases.

**Need.** Save a cutout with each through-all direction and a protrusion
with each limiting-face option. Change only the direction or limit between
saves. Compare the extent-kind, side and limiting-object slots.

### DR-1266. Boolean feature operands

**Question.** Which operations and body states do the Boolean feature slots select?

**Known.** After its function name, `JMMultibodyBooleanFunction` stores a design-body proxy at 72, a design-body proxy or reference plane at 104, a double operation selector at 124, a double option at 152, and double flags at 180 and 208, and a part reference at 236. Operation `44` with flags `0,0` intersects the two bodies, keeps the second body identity, and consumes the first body. Operation `44` with a plane and flags `1,1` splits the first body and keeps both pieces. A design-body proxy stores the body identifier as a little-endian `u32` at object offset 21.

**Need.** Save union, subtraction and intersection operations with distinct target and tool bodies. Change only the operation, then only the target, then only the tool. Save each retained side of a plane split. Determine the other operation values, the option double, and the independent meanings of the two flags.

### DR-1265. Remaining sketch relation and dimension forms

**Question.** Which stored kinds and operand selectors define angular dimensions, point-to-point distances, and the parallel, tangent, equal, concentric and symmetric relations? Does a relation reference to a curve absent from the profile member list establish profile membership?

**Known.** A profile-2d member list names curve, keypoint, constraint and dimension objects. Line length, circle and arc diameter, hole radius, perpendicular line pairs and line/arc endpoint connections use the forms in §5.2. Dimension kind `257` measures line length, `260` measures hole radius and `261` measures circle or arc diameter. Sketch dimensions have their own target and value prefix and do not use the repeated-target rule of feature dimensions.

**Need.** Save a sketch with one angular dimension, one point-to-point distance, and one relation of each remaining kind. Change one operand, endpoint order or dimension value per copy. Compare the kinds, selectors, references and numeric values. For membership, save a sketch constrained to a projected edge and a copy constrained to an in-sketch line; compare the member list and ownership references.

### DR-1268. Close-corner topology selection

**Question.** Which topology proxy records select the two flange edges of a close corner?

**Known.** A `JMCloseCornerAssocFunction` stores a `CLSID_JMTopologyProxy` identifier after its function name (§10.7). The closure code selects closed or overlapped faces. The treatment code selects the relief form. The gap is a dimension, and the overlap ratio is dimensionless.

**Need.** Save two adjacent flanges with a close corner. Change one selected edge without changing the closure parameters. Compare the proxy references and the selected body edges. Repeat with the flange order reversed.

### DR-1262. Early navigator form

**Question.** Where does the early form store the feature order, group membership, rollback position, suppression and feature operands? Which fields locate the group function's preceding counted block?

**Known.** A `Feature Navigator View` object stores the counted name `JMFeatureNavigatorPartModified` at offset 111 and a scoped graphic-support reference at 182. Its marker and scope at 174 and 178 are `16` and `0x80000000`. The reference names `Part Graphic Support Object`. Feature records have classes `PartObject`, `GrouFeatureObject` and `Construction object`. A counted block at 132 in a part record or 136 in a construction record precedes its counted function name. In a group record the function-name count lies at offsets 224 through 323; a counted block at a variable position precedes it. Function names start with `JM` and contain `Function` or end with `Func`. The reader retains these records, assumes cluster order, and charges `feature.early-order-assumed`. A record without a readable function remains a native operation. An early `PartObject` with function `JMProtrusionFunction` or `JMCutoutFunction` uses profile, extent-kind, side, profile-side and depth references at 72, 100, 128, 156 and 184 bytes after the counted name. The referenced classes include `Profile Object`, `Pattern Profile Object`, `Double Value Object` and `JDim Object`. A `JDim Object` of 332 bytes stores the depth at 142 and repeats it at 231; a form of 296 bytes stores it at 130 and repeats it at 219. A `Profile Object` uses the frame at 26, 50 and 74 and a `Profile2d Object` reference at 127 or 148. The reference can precede or follow the profile identifier. A 289-byte `JDim Object` stores its value at 130 and a 325-byte form stores it at 142. Early revolution kind `17` is a full turn with no angle operand. An early `JMBaseTabFunction` names its profile, thickness and side at 68, 96 and 124 bytes after the function name. Its curve classes are `Line Object`, `Circle Object` and `Arc Object`. `JMExtrudedSurfaceAssocFunc` stores the profile, kind and side at 72, 100 and 128 bytes after the name and its depth at 156. Pattern-profile placement remains assumed under DR-1271. Side code `6` retains a cutout profile and native extent controls with `feature.extrude-side-unread`; its oriented span and reversal remain unstated. Early holes retain side code `3` and the extent-kind code in native options; their one-sided direction and extent remain unstated. The reader assumes these operand positions and charges `feature.early-operands-assumed`. Unsupported extrusion profile and extent forms retain native operations with named losses. Early revolutions retain their axis with an unread profile selection; native options retain the profile identifier and side code. A one-sided partial revolution without a profile frame retains its unsigned sweep angle in native options and leaves its oriented span unstated.

**Need.** A document saved in the early release with one feature moved in the tree, one suppressed, and one feature parameter changed. Compare the navigator, graphic-support, group and feature records before and after each change.

### DR-1271. Early pattern placement and contour-flange fields

**Question.** How does a pattern generator place each cached profile? How do unread early guide profiles state their frames? Which controls define contour material side, bend radius, bend angle and width? Which operand slots define `JMFlangeFunction`?

**Known.** A `Pattern Profile Object` has a member count at 12 and curve identifiers at 16. The reader uses the frame of the first ordinary profile that owns all cached members and charges `feature.early-pattern-frame-assumed`. A unique scoped group reference is retained as `generator-group` in sketch native options. This association does not establish a generator transform. Cached-profile extrusions charge `feature.early-extrude-body-assumed` for unconfirmed wall placement and finite depth correspondence with the final body. Early lofts charge `feature.early-loft-body-assumed` for unconfirmed section-plane, face-count and end-area correspondence. Cached entity identities include the cache identifier. An early loft retains its readable sections when a guide sketch is unread. Native options retain each unread guide object identifier with `feature.loft-guide-unread`. Early mirror functions name their seed and plane at 40 and 68 bytes after their counted name. Early smart and fast patterns name their seed and profile at the same positions. The early pattern parameter suffix uses kind, counts and steps at 6, 18, 22, 26 and 34 bytes after its last parameter GUID.

`JMBaseContourFlangeFunction` names profile, thickness, material side, extent kind, extent side and depth at 68, 96, 124, 152, 180 and 208 bytes after the counted name. `JMContourFlangeFunction` names profile, edge proxy, material side, thickness, extent kind and extent side at those positions. Both use a contour-flange operation. The reader retains thickness and control codes in native options and charges `sheet-metal.contour-flange-field-unread`. An attached contour flange retains its edge selection. A base contour flange states a positive finite symmetric extent when the depth object reads and side code is `3`. Bend and width fields remain unstated. A material-side code does not yet select a neutral thickness side.

**Need.** Save an early pattern with a changed placement. Compare the generator and cached profile records. Save a contour flange with one changed material side, bend angle, bend radius or width at a time. Compare its function and dimension records. Save one `JMFlangeFunction` with a changed height and angle.
