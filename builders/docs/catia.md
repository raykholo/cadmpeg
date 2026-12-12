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

## 3DEXPERIENCE CATIA (V6 / 3DX), no admin rights

Use the generated `3dx/probe_3dx.catvbs` and
`3dx/FixtureBuilder-3DX.catvbs` beside the V5 pack. No installation or admin
rights are needed: Tools > Macro > Macros runs VBScript `.catvbs` files.
VBA macros instead need the VBA component, an installation option. If company
policy blocks macros, this pack cannot run; please report that result.

1. Run `probe_3dx.catvbs` first (allow about two minutes). It records configuration,
   service availability, ActiveEditor, PLMCreate and Part lookup, then attempts
   the P01a rectangle pad, update and SPA volume/body/vertex read-back routes.
   It writes `probe-3dx.json` and `probe-3dx.txt` in a new run folder.
2. Run `FixtureBuilder-3DX.catvbs`. It attempts the same supported recipes as V5,
   preserving explicit not-scripted reasons for the others. `results.json` is
   an ordered diagnostic event stream: each design starts with its id, followed
   by exact calls, errors, built flag and measured values where available.
   `results.txt` is the readable counterpart. Zip the whole `FixtureOut-3DX`
   folder by hand in Explorer > Send to > Compressed folder and send that zip.
   No PowerShell is required.

Both files touch only new folders under
`%USERPROFILE%\Documents\FixtureOut-3DX` and session-only parts. Existing run
folders are never reused. Read-back logs volume in m³ and vertex coordinates
in metres; recipe checks convert to mm³ and mm. Errors include the exact call
chain. Check the close/discard result before ending the session; if the release
rejects it, close the created editors manually and choose discard, never save.

3DX documents are PLM objects in the platform database. This pack requests
`CATIA.GetSessionService("PLMNewService").PLMCreate "3DPart", editor`, then
tries `editor.ActiveObject.GetItem("Part")` with ActiveObject itself as the
fallback. Part, Bodies, ShapeFactory, HybridShapeFactory, Sketches and Factory2D
are the V5 part-design automation objects; the editor/document access differs
by release. Parts are created in session and closed without saving: nothing
is propagated or saved to the platform database by these macros. Merely finding
PLMExportService or XCADExchangeService does not establish an export method.
No local export route is currently confirmed, so results explicitly say
"no local export route found"; there are no guessed export calls or placeholder
geometry. A host-confirmed export signature is needed before local STEP,
3dxml or CATPart output can be enabled.

**Not yet confirmed on 3DEXPERIENCE.** Nothing 3DX-specific, including
configuration properties, close/discard, SPA access and units, is confirmed
yet: the probe results tell us. Review the diagnostics for company-sensitive
information before sharing.
