# Mock signature coverage

The checked-in `builders/tests/solidedge-signatures.txt` contains 34 reflected
method signatures for builder calls whose receiver and member are present in
the measured API inventory. The regression test compares member names and full
parameter counts with the mock. Methods outside this excerpt are not certified
by this check; helper methods are local builder code rather than COM APIs.

The comparison found these differences between the old mock counts and the
reflected counts:

| Member | Old count | Reflected count |
| --- | ---: | ---: |
| Models.AddFiniteExtrudedProtrusion | 4 | 8 |
| Models.AddFiniteRevolvedProtrusion | 5 | 7 |
| Models.AddLoftedProtrusion | 16 | 18 |
| Models.AddFiniteBaseHelix | 9 | 17 |
| HoleDataCollection.Add | 7 | 21 |
| Rounds.Add | 3 | 7 |
| Rounds.AddVariable | 5 | 9 |

These differences are optional parameter tails. The mock now records the full
counts and separately records the minimum accepted counts. Existing emitted
calls legally omit the tails, so they need no changes. The arity rejection test
now supplies more arguments than the full signature permits.

No member rename was established. `RevolvedCutouts.AddFinite` is absent from
the measured listing, but that listing only includes the collection's multibody
methods. Absence from this partial inventory is not proof that a member is
invalid. Receiver types absent from the inventory also remain unverified.

Reflection does not certify COM array marshalling or geometry. Typed-array
validation remains separate from this parameter-count check.

The builder these signatures serve: https://fixtures.dutchmancad.xyz/builders/solidedge/FixtureBuilder-SolidEdge.zip
