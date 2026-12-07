# CATIA V5 fixture builder

Builder version: 2026.12.06.2. Not yet checked on a real CATIA run.

Download: [FixtureBuilder.CATScript](https://fixtures.dutchmancad.xyz/builders/catia/FixtureBuilder.CATScript).

Run FixtureBuilder.CATScript with Tools → Macro → Macros in CATIA V5. Choose an existing parent folder. Each execution creates FixtureBuilder-CATIA-2026.12.06.2, then -2, -3 on collision. We never reuse, clear or overwrite an existing run folder.

We script P01a/P01b pads and P04a/P04b/P04c constant-radius fillets: five recipes with volume, body-count and vertex bounding-box read-back from the recipe expectations. Fillets select a unique straight edge by measured midpoint, direction and chord length, never by its index. Failed checks raise before saving the CATPart. Each recipe runs independently; results.json records id, status, call and error.

Other profiles, pockets, shafts, holes, variable fillets and chamfers remain not yet. Circle pads need curved-edge extrema read-back; offset planes need confirmed reference setup. Shaft.RevoluteAxis orientation, Hole.BottomLimit through-all setup, variable fillet radius-point members, and AddNewChamfer mode/orientation enums and reference-face members remain unconfirmed here. No pocket-only recipe exists in the current shared spec; pocket support and read-back are not implemented. Polygon-only pads also have no recipe in that spec. Unsupported rows name the missing feature rather than substituting another feature.

We have no CATIA host for validation. SPA units, topology searches, selection references, fillet propagation and saved geometry still require a real CATIA run. Generated-source tests are not runtime evidence. Review native files and API error text before sharing results; there is no STEP or zip export yet.
