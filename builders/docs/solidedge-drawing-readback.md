# Drawing read-back coverage

Every drawing plan is checked against its normalized recipe after the saved DFT is reopened. The drawing recipes currently have empty `expect` dictionaries; their drawing assertions come from `draft.sheets`, not the solid-volume comparator. D04a and D06a are source parts, whose volume and bounds are checked by the part path.

| Recipes | Saved drawing checks |
| --- | --- |
| D01a–D01h | Working sheets, views per sheet, sheet size, view scales, dimensions where present, note and title metadata where specified, PDF bytes and pages |
| D02a | Both working sheets and their individual view counts, PDF pages |
| D03a–D03c | Working sheets, view counts, radial/diameter dimension values, PDF pages |
| D05a, D07a | Each sheet and its views, linear/aligned/angular dimensions, PDF pages; nonempty DXF or ZIP export |
| D08a–D08b | Sheets, views, parts list and balloons where specified, PDF pages |
| D09a–D09b | Sheets, views, PDF pages; the edited drawing is reopened before PDF export |
| D10a–D19a | Companion drawing sheets, views, scales, dimensions, PDF pages, plus specified notes and annotations |
| D20a–D20c | Sheets, views, dimensions where specified, PDF pages |

Dimension creation validates the recipe's requested value. Reopening now checks each stored dimension against that validated value, in sheet and dimension order. Lengths use millimetres with a 0.01 mm tolerance; angles use degrees with a 0.05 degree tolerance. A changed count fails independently. The saved value is retained for angle comparisons because the measured angle API can return the supplement accepted at creation. Nonfinite values fail.

The existing measured Draft API behavior remains relevant: dimension `Value` is in metres or radians; reference objects and ViewToSheet place annotations on the view; AddAngleBetweenObjects depends on edge order. PDF export selects all sheets explicitly because the installed default exports only the active sheet, and restores the prior setting. After a model edit, PDF export uses the reopened drawing because export from the updating session produced a 16-byte file. No new by-hand exception is needed for the four drawing checks.

The mock exercises every drawing, including companions, with corrupted reopened sheet counts, per-sheet view counts, dimension values where present, and PDF page counts. These checks verify the plan and failure cleanup; the emitted source comparison check guards the reopened dimension path. Native application validation still requires running the builder in Solid Edge.

The builder this page describes: https://fixtures.dutchmancad.xyz/builders/solidedge/FixtureBuilder-SolidEdge.zip
