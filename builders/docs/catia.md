# CATIA V5 fixture builder

Builder version: 2026.12.10.1. Not yet checked on a real CATIA run.

Download: [FixtureBuilder.CATScript](https://fixtures.dutchmancad.xyz/builders/catia/FixtureBuilder.CATScript).

Run FixtureBuilder.CATScript with Tools → Macro → Macros in CATIA V5. Choose an existing parent folder. Each execution creates FixtureBuilder-CATIA-2026.12.10.1, then -2, -3 on collision. We never reuse, clear or overwrite an existing run folder.

We script P01a/P01b pads and P04a/P04b/P04c constant-radius fillets: six scripted designs with volume, body-count and vertex bounding-box read-back from the recipe expectations. Fillets select a unique straight edge by measured midpoint, direction and chord length, never by its index. Failed checks raise before saving the CATPart. Each recipe runs independently; results.json records id, status, call and error.

Other profiles, pockets, shafts, holes, variable fillets and chamfers remain not yet. Circle pads need curved-edge extrema read-back; offset planes need confirmed reference setup. Shaft.RevoluteAxis orientation, Hole.BottomLimit through-all setup, variable fillet radius-point members, and AddNewChamfer mode/orientation enums and reference-face members remain unconfirmed here. No pocket-only recipe exists in the current shared spec; pocket support and read-back are not implemented. Polygon-only pads also have no recipe in that spec. Unsupported rows name the missing feature rather than substituting another feature.

We have no CATIA host for validation. SPA units, topology searches, selection references, fillet propagation and saved geometry still require a real CATIA run. Generated-source tests are not runtime evidence. Review native files and API error text before sharing results; there is no STEP or zip export yet.

CATIA-only family C (2026.12.10.1) is not yet checked on a real CATIA run.
We declare four recipes and six separately named saves. C02a uses the existing
rectangle/pad calls and checks volume, bounds, body count and six faces before
saving. We do not claim that a surface Split preserves both sides or imprints a
solid face. C01a/b, C02b and C03a remain scripted:false with explicit reasons in
the CATIA spec. C04a also remains scripted:false until multiple-body construction
and circular extrema read-back are implemented. No placeholder CATParts are saved.

| Save | Geometry and answer key (mm, mm³) |
| --- | --- |
| C01a | XY sheet, corners (0,0) to (100,60); area 6000, volume 0, 1 face |
| C01b | Same sheet, interior line x=40 from y=0 to 60; area 6000, volume 0, 2 faces |
| C02a | Pad from (0,0,0) to (100,60,20); volume 120000, 6 faces |
| C02b | Same pad, top face alone divided at x=40; volume 120000, 7 faces |
| C03a | Same final geometry as C02b; profile and split curve precede the pad; volume 120000, 7 faces |
| C04a | C02a plus disjoint triangular and circular pads; 3 bodies, 14 faces, volume 144000 + 8000π |

For C04a the triangle vertices are (120,0), (180,0), (120,40),
extruded 20; its volume is 24000 and it has 5 faces. The circle is centered
at (220,30), radius 20, extruded 20; its volume is 8000π and it has 3 faces.
The total bounds are (0,0,0) to (240,60,20). Face counts count trimmed regions,
including the cylindrical lateral face, rather than distinct carrier surfaces.
Every variant letter reserves its own CATPart filename; unsupported variants
report not_scripted and do not replace or overwrite an earlier save.
