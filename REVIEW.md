# Onshape loss condition review

Scope: sentences added or changed from `origin/main` in `docs/formats/onshape.md`. Code references use the prefix `crates/cadmpeg-codec-onshape/src/`. The heading is included as item 23. No added sentence states a severity.

1. Corrected. Old: A `consistent` value of `false` charges `record.malformed`; each response then uses its own pinned microversion for admission.
   New: A `consistent` value of `false` charges `record.malformed`.
   Code: reader.rs:426.

2. Kept: In an assembly bundle, the decoder gives up a `PARTSTUDIO` element without a nonblank `id`, and the give-up reason names `assembly.reference-unresolved`.
   Code: reader/assembly.rs:116.

3. Corrected. Old: It gives up an element whose ID has another character, and the reason names `assembly.record-unsupported`.
   New: It gives up a Part Studio element whose ID has another character, and the reason names `assembly.record-unsupported`.
   Code: reader/assembly.rs:131.

4. Kept: It gives up a Part Studio element that does not decode, and the reason names `assembly.reference-unresolved`; when the decode stops at a resource bound, the element charges `assembly.reference-unresolved` without a give-up.
   Code: reader/assembly.rs:145.

5. Corrected. Old: An absent STEP member charges `step.unreadable` when the feature list has a feature that is not suppressed and is not a sketch or a variable assignment.
   New: An absent STEP member charges `step.unreadable` when a feature other than `newSketch` or `assignVariable` has suppression other than `true`.
   Code: reader.rs:682.

6. Kept: An absent `features.json` member charges `history.not-supported`, and the Part Studio has no feature history.
   Code: reader.rs:636.

7. Kept: These two charges do not apply to a member that the decoder gave up (section 5).
   Code: reader.rs:636, reader.rs:687.

8. Kept: A feature that repeats an earlier feature with the same `featureId` and the same content charges `record.malformed`; the earlier feature stands.
   Code: reader.rs:771.

9. Kept: The decoder gives up a feature whose `featureId` repeats with other content and a feature without a nonblank `featureId`; the give-up reason names `record.malformed`.
   Code: reader.rs:779.

10. Kept: An absent `rollbackIndex` in a nonempty feature list, or a value that is not such a position, charges `history.rollback-unread`; the decoder puts the bar after the last feature.
   Code: reader.rs:330.

11. Corrected. Old: A rollback index that the decoder cannot read charges `record.malformed`; features that need rollback topology keep the final STEP geometry.
   New: A body-details rollback index that the decoder cannot read charges `record.malformed`; features that need rollback topology keep the final STEP geometry.
   Code: reader/topology.rs:170.

12. Kept: An edge whose geometry the decoder cannot sample charges `topology.edge-geometry-unsampled`, and the decoder omits that sample.
   Code: reader/topology.rs:723.

13. Corrected. Old: When a Part Studio has more than one final body and a name claim does not bind each body to the `extrude`, `revolve` or `sweep` feature that made it, the decoder charges `history.part-not-matched`; the unbound parts keep no part identity or colour.
   New: When a Part Studio has more than one final body and at least one active `NEW` creator of type `extrude`, `revolve` or `sweep`, incomplete body name bindings charge `history.part-not-matched`. The unbound parts keep no part identity or colour.
   Code: reader.rs:731.

14. Corrected. Old: In a Part Studio with an `importDerived` feature, a created part whose rollback body has a name and has no matched final body charges `history.intermediate-part-name-untransferred`.
   New: With an active `importDerived` feature, a mapped active `NEW` extrusion or revolution that creates one named rollback body charges `history.intermediate-part-name-untransferred` when that body is absent from the final rollback state and has no final body binding.
   Code: reader.rs:976.

15. Corrected. Old: A feature that the decoder does not map charges one code and keeps the final STEP geometry, or the supported sketch geometry when the STEP member is absent.
   New: A failed feature mapping keeps the final STEP geometry, or the supported sketch geometry when final STEP geometry is absent.
   Code: reader.rs:140.

16. Corrected. Old: A custom feature, with a namespaced feature type, charges `history.not-supported`.
   New: A failed mapping of a feature with a nonempty string `namespace` charges `history.not-supported`.
   Code: reader.rs:106.

17. Corrected. Old: A thin `extrude` charges `extrude.thin-not-supported`.
   New: A failed thin `extrude` mapping charges `extrude.thin-not-supported` when the region recovery budget is not exhausted.
   Code: reader.rs:109.

18. Corrected. Old: A valid `sweep` record charges `sweep.not-supported`.
   New: A failed `sweep` mapping charges `sweep.not-supported` when its suppression and record are valid, the region recovery budget is not exhausted, and the refusal is not a path budget refusal.
   Code: reader.rs:114.

19. Kept: A `cPlane` whose `cplaneType` is not `OFFSET`, whose `oppositeDirection`, `flipNormal` or `flipAlignment` is `true` (ONSHAPE-008), or whose form the decoder refuses, charges `plane.not-supported`.
   Code: reader/planes.rs:45.

20. Kept: A valid `shell` record in a form that section 4 excludes charges `shell.not-supported`.
   Code: reader.rs:123.

21. Corrected. Old: When the region recovery work bound stops the decode, a thin extrusion or a sweep charges `history.not-supported`.
   New: When the region recovery budget is exhausted, a failed thin extrusion or sweep mapping charges `history.not-supported`.
   Code: reader.rs:109.

22. Corrected. Old: Each other feature that the decoder does not map charges `history.not-supported`.
   New: Other failed mappings charge `history.not-supported` before design projection.
   Code: reader.rs:136.

23. Kept: ### 3.2 Design projection
   Code: reader/design.rs:479.

24. Corrected. Old: The decoder projects each feature into the design layer.
   New: The decoder projects the retained feature sources into the design layer.
   Code: reader/design.rs:540.

25. Corrected. Old: A feature that the projection cannot state as a typed operation becomes an unresolved operation of its family with the stored parameters, and charges `history.design-operation-unresolved`.
   New: A refused design projection stores the parameters in an unresolved operation when the feature type has a family. Otherwise it stores them in a native operation.
   Code: reader/design/operation.rs:297.

26. Corrected. Old: When its feature type has no family, the feature becomes a native operation and charges `history.design-operation-native`.
   New: A parameter refusal charges `history.design-operation-unresolved`.
   Code: reader/design/operation.rs:316.

27. Corrected. Old: A feature that the decoder reads and for which no typed projection exists, such as an `importDerived` feature, also becomes a native operation and charges `history.design-operation-native`.
   New: A stored-geometry feature with no typed design projection charges `history.design-operation-native`.
   Code: reader/design/operation.rs:255.

28. Kept: A form refusal of a solid feature in section "Solid feature parameter forms" charges the code of that feature instead.
   Code: reader/design/operation.rs:327.

29. Corrected. Old: A feature that already charged a code for the same refusal does not charge a second code.
   New: A legacy refusal that covers the design refusal suppresses the design refusal code.
   Code: reader/design.rs:589.

30. Corrected. Old: Each stored parameter of a projected feature or a variable assignment that has no design field, or only a partial design field, charges `history.parameter-not-projected`.
   New: For a projected noncustom feature or a noncustom variable assignment, each stored parameter that is not fully accounted for charges `history.parameter-not-projected`.
   Code: reader/design.rs:616, reader/parameter_usage.rs:108.

31. Kept: A design parameter whose expression has no neutral translation keeps the Onshape source text and charges `parameter.expression-text`.
   Code: reader/design.rs:656.

32. Kept: A `chamfer` with two setbacks, or with a setback and an angle, puts the first setback on the face whose loop runs along the edge direction; a `true` `oppositeDirection` exchanges the faces.
   Code: reader/design/operation/dressup.rs:27.

33. Kept: This chamfer charges `history.chamfer-side-assumed` (ONSHAPE-013).
   Code: reader/design.rs:579.

34. Corrected. Old: A sketch entity whose geometry the decoder cannot read or admit charges `sketch.geometry-not-supported`; the entity keeps a native geometry record.
   New: A sketch entity whose geometry the decoder cannot read or admit charges `sketch.geometry-not-supported`; the entity keeps a native geometry record with the refusal reason.
   Code: reader/sketch.rs:499.

35. Kept: A constraint that the decoder does not type charges `sketch.constraint-not-supported`, and the solved sketch geometry stays.
   Code: reader/sketch.rs:587.

36. Kept: A constraint that the design states only as a native relation also charges `sketch.constraint-not-supported`.
   Code: reader/design.rs:499.

37. Kept: When that row is absent or does not give a frame on the datum plane, the decoder takes the in-plane frame of the datum plane and charges `sketch.plane-assumed`.
   Code: reader/sketch.rs:413.

38. Kept: A sketch feature that the decoder does not map does not keep this charge.
   Code: reader.rs:906.

39. Corrected. Old: A sweep with a scale control states the scale as a linear ramp from unity to the stored end scale, and charges `sweep.scale-interpolation-assumed`.
   New: A typed design sweep with a scale control states the scale as a linear ramp from unity to the stored end scale, and charges `sweep.scale-interpolation-assumed`.
   Code: reader/design.rs:606.

40. Kept: A one-sided thin wall on such a line takes its side from the stored line direction and charges `extrude.thin-not-supported`.
   Code: reader/thin.rs:272, reader.rs:876.

41. Kept: A thin extrusion whose design feature the projection refuses, or which is in a Part Studio without a design layer, also charges `extrude.thin-not-supported`.
   Code: reader.rs:1070.

42. Corrected. Old: A `pitch` value that does not give a finite positive pitch charges `record.malformed`; the thread stays without a pitch.
   New: A stored thread `pitch` that cannot be read as a finite positive millimetre pitch charges `record.malformed`; the thread stays without a pitch.
   Code: reader/features.rs:1290.

43. Corrected. Old: A parameter expression that contains `#` refers to a Part Studio variable.
   New: The evaluated-variable check selects parameter expressions that contain `#`.
   Code: reader/features.rs:430.

44. Corrected. Old: When no design parameter drives that value and the feature uses the parameter, the decoder keeps the evaluated value and charges `history.variable-evaluated`.
   New: For an active mapped feature other than a sketch or variable assignment, a selected expression without a driving design parameter charges `history.variable-evaluated` unless the control makes it unused. The decoder keeps the evaluated value.
   Code: reader.rs:956, reader/features.rs:438.

45. Corrected. Old: A feature quantity that the decoder cannot prepare, or a variable reference that it cannot check, charges `record.malformed`.
   New: A quantity preparation failure for a noncustom feature with valid suppression charges `record.malformed`. A failure in the evaluated-variable check also charges `record.malformed`.
   Code: reader.rs:951.

46. Kept: The decoder does not map the hollow form, a `true` `oppositeDirection`, or another shell form that it refuses; a valid record in such a form charges `shell.not-supported`.
   Code: reader.rs:123.

47. Kept: A later member with the name of an earlier member adds no record when its method and stored bytes are equal to those of the earlier member; it charges `member.unreadable`.
   Code: archive.rs:120.

48. Corrected. Old: The give-up reason of a member names `member.unreadable` for an invalid name, a repeated name, encryption, an unsupported method, a failed open, JSON that does not parse, or a microversion that differs.
   New: For a member other than `manifest.json`, the give-up reason names `member.unreadable` for an invalid name, a conflicting repeated name, encryption, an unsupported method, a failed open other than the STEP case below, JSON that does not parse, or a microversion that differs.
   Code: archive.rs:119, archive.rs:213, archive.rs:279, archive.rs:388.

49. Kept: For a failed open of an `export.step` member, the reason names `step.unreadable`.
   Code: archive.rs:190.

50. Kept: A member of a referenced studio whose captured manifest has no microversion is given up, and the reason names `member.unreadable`.
   Code: archive.rs:368.

51. Corrected. Old: The give-up of a member over a size bound or a part resource bound names no Onshape code.
   New: A member size bound or a part resource bound during member opening gives up the member with no Onshape code.
   Code: archive.rs:156.

52. Kept: A member with no bytes stays no asset and charges `container.empty-member`.
   Code: archive.rs:517.

53. Kept: The reason of a `features.json` give-up for its `features` array names `history.not-supported`, and the reason of a give-up for a failed nested decode of `export.step` names `step.unreadable`.
   Code: reader.rs:625, reader.rs:664.

54. Kept: It gives up an instance without an `id` and an instance that it cannot map; the give-up reason names `assembly.record-unsupported`.
   Code: reader/assembly.rs:758.

55. Kept: It gives up an instance whose `id` repeats at its level with different content; the reason names `assembly.record-repeated`.
   Code: reader/assembly.rs:781.

56. Kept: An instance whose `id` repeats with the same content drops nothing and charges `assembly.record-repeated`; the first instance stands.
   Code: reader/assembly.rs:775.

57. Corrected. Old: An occurrence whose `path` repeats with the same placement charges `assembly.record-repeated`.
   New: An occurrence whose `path` repeats with the same complete record charges `assembly.record-repeated`.
   Code: reader/assembly/index.rs:96.

58. Corrected. Old: The decoder gives up an occurrence whose `path` repeats with a different placement, and the reason names `assembly.record-repeated`; the first placement stands.
   New: The decoder gives up an occurrence whose `path` repeats with different record content, and the reason names `assembly.record-repeated`; the first record stands.
   Code: reader/assembly/index.rs:103.

59. Kept: It gives up an occurrence that it cannot read, and the reason names `assembly.record-unsupported`; an occurrence `path` longer than the assembly path depth bound charges `assembly.record-unsupported` without a give-up.
   Code: reader/assembly/index.rs:115.

60. Kept: A mate whose `id` repeats at its level with different content is given up, and the reason names `assembly.record-repeated`; the first joint stands.
   Code: reader/assembly/mates.rs:110.

61. Kept: A mate whose `id` repeats with the same content charges `assembly.mate-unsupported`.
   Code: reader/assembly/mates.rs:103.

62. Kept: The reason names `assembly.mate-unsupported` for `features` and `assembly.record-unsupported` for each other field.
   Code: reader/assembly/mates.rs:52, reader/assembly/index.rs:369.

63. Kept: A field that holds more rows than the row limit is a bound, and the rows are not read; the field charges the same code.
   Code: reader/assembly/mates.rs:52, reader/assembly/index.rs:383.

64. Kept: A `subAssemblies` record without an `instances` field decodes as an empty subassembly and charges `assembly.instances-missing`.
   Code: reader/assembly/index.rs:164.

65. Corrected. Old: The decoder gives up a `root_element` that is not a string or an object with a string `id`, a root assembly ID with a character outside the ID set, a subassembly element ID with such a character, and a definition without a readable `rootAssembly`; each give-up reason names `assembly.record-unsupported`.
   New: The decoder gives up a nonnull `root_element` that is not a string or an object with a string `id`, a root assembly ID with a character outside the ID set, a subassembly record without a valid element ID, and a definition without a readable `rootAssembly`; each give-up reason names `assembly.record-unsupported`.
   Code: reader/assembly.rs:231, reader/assembly.rs:267, reader/assembly/index.rs:150, reader/assembly.rs:357.

66. Kept: An absent definition member that the decoder did not give up charges `assembly.record-unsupported`.
   Code: reader/assembly.rs:280.

67. Kept: Each of these conditions charges `assembly.record-unsupported` without a give-up: expanded instances over their bound, subassembly expansion at the assembly path depth bound, an occurrence without a resolved `transform`, and an unresolved ancestor placement.
   Code: reader/assembly.rs:746, reader/assembly.rs:895, reader/assembly.rs:844, reader/assembly.rs:868.

68. Kept: In the last two cases the local placement stays unstated.
   Code: reader/assembly.rs:852.

69. Kept: An assembly feature whose `featureType` is not `mate` keeps its native response and charges `assembly.feature-unsupported`.
   Code: reader/assembly/mates.rs:84.

70. Kept: A mate charges `assembly.mate-unsupported` and keeps its native response when it has no `featureData`, does not have two evaluated connectors, has a connector path or `mateType` that the decoder cannot read, or has a `mateType` outside the table.
   Code: reader/assembly/mates.rs:213.

71. Kept: A `PLANAR` mate with an unstated sense charges `assembly.mate-frame-unresolved` and keeps its native response.
   Code: reader/assembly/mates.rs:232.

72. Kept: Each other mapped mate with an unstated sense charges `assembly.mate-frame-unresolved`.
   Code: reader/assembly/mates.rs:129.

73. Kept: A connector frame whose axes are not orthonormal within the document tolerance states no resolved frame and charges `assembly.mate-frame-unresolved`.
   Code: reader/design/assembly.rs:72.

74. Corrected. Old: A mate whose connector path passes through a subassembly reads `matedCS` in the coordinates of the placed part and charges `assembly.mate-frame-assumed` (ONSHAPE-011).
   New: A mapped mate whose connector path passes through a subassembly reads `matedCS` in the coordinates of the placed part and charges `assembly.mate-frame-assumed` (ONSHAPE-011).
   Code: reader/assembly/mates.rs:121.

75. Corrected. Old: A mate with mate parameters that are enabled or that the decoder does not classify keeps those parameters in its native response and charges `assembly.mate-limits-unresolved`.
   New: A mapped mate with parameter values that remain after classification keeps those values in its native response and charges `assembly.mate-limits-unresolved`.
   Code: reader/assembly/mates.rs:139, reader/assembly/mates.rs:448.

76. Corrected. Old: A `parameters` value of a mate that is not an array charges `assembly.record-unsupported`.
   New: A mapped mate whose `parameters` value cannot be read as an array within the row bound charges `assembly.record-unsupported`.
   Code: reader/assembly/mates.rs:394.

77. Corrected. Old: The mate diagnostics bounds of section 5 apply to these mate notes.
   New: The mate diagnostics bounds of section 5 apply to notes sent through the mate diagnostic counter.
   Code: reader/assembly.rs:696.

78. Kept: The decoder counts the notes that the bounds omit and charges one `assembly.mate-diagnostics-aggregated` with that count.
   Code: reader/assembly.rs:368.

79. Kept: When the expanded mate and parameter work reaches the row limit, the decoder charges `assembly.mate-work-limited` once and reads no further mates; the remaining feature responses stay assets.
   Code: reader/assembly.rs:675.

80. Kept: A part that binds no final body charges `assembly.reference-unresolved`, and its definition leaves its members unstated.
   Code: reader/assembly.rs:1010.

81. Kept: An instance whose product reference does not resolve, or a `Part` instance whose part record the decoder cannot read, charges `assembly.reference-unresolved`; the instance keeps the reference.
   Code: reader/assembly.rs:908, reader/assembly.rs:1060.

82. Kept: The design projection (section 3.2) does not type these three features and keeps their stored parameters.
   Code: reader/design/operation/surface.rs:118.

83. Kept: A `fill` charges `surface.fill-boundary-unresolved`, because its edge groups do not state the boundary traversal and the support-side conditions.
   Code: reader/design/operation/surface.rs:120.

84. Kept: A `boundarySurface` charges `surface.boundary-network-unsupported`, because its two profile arrays have no admitted CADIR surface network form.
   Code: reader/design/operation/surface.rs:121.

85. Kept: A `ruledSurface` charges `surface.ruled-frame-unsupported`, because its station frames, corner treatment and vertex overrides have no admitted line-section form.
   Code: reader/design/operation/surface.rs:122.

86. Kept: A `compositePartOption` other than `DELETE` charges `delete-bodies.form-unsupported`.
   Code: reader/design/operation/solid.rs:39.

87. Kept: A `transformType` other than `TRANSLATION_3D` or `ROTATION` charges `transform.form-unsupported`.
   Code: reader/design/operation/solid.rs:58.

88. Kept: A `patternType` other than `PART` or `FACE`, or a part mirror with another `operationType`, charges `mirror.form-unsupported`.
   Code: reader/design/operation/solid.rs:129.

89. Kept: A `true` `keepTools` has no typed thicken disposition and charges `thicken.form-unsupported`.
   Code: reader/design/operation/solid.rs:174.

90. Kept: The design projection (section 3.2) does not type `draft`, `rib` or `enclose`.
   Code: reader/design/operation/solid.rs:30.

91. Kept: A `draft` charges `draft.form-unsupported`, because the sign of the draft angle and the pull-side convention are unresolved.
   Code: reader/design/operation/solid.rs:32.

92. Kept: A `rib` charges `rib.form-unsupported`, because the rib merge scope and the wall-side convention are unresolved.
   Code: reader/design/operation/solid.rs:33.

93. Kept: An `enclose` charges `enclose.cells-unresolved`, because the enclosed cells have no containing-point selections.
   Code: reader/design/operation/solid.rs:34.
