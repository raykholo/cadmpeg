# Emitted API member coverage

`SolidEdgeApiMemberCoverageTests` scans the distributed VB for `.Member(`
expressions after removing strings and comments. The checked-in call inventory
classifies each receiver/member pair as COM or managed code. New calls, removed
calls and changes to the known gaps require review. Indexed properties are
included. Calls made through reflection, implicit default properties and plain
property reads/writes are outside this test.

The signature excerpt comes from `se-api-signatures.txt`. It retains reflected
owner names, parameters and return types for called member names. Duplicate
owner/member signatures are collapsed; this checks names, not overloads or
argument compatibility. The test compares member names across owners because
late-bound VB locals can hold several COM types. It does not prove that a member
belongs to the receiver's runtime type.

The mock check uses the executable mock's `SIGNATURES`, excluding builder helpers.
It does not add fictional executable methods to make the inventory pass. The
`known_gaps` arrays identify every call whose member name is missing from those
signatures or the reflected excerpt. Existing gaps remain visible and a new gap
fails the regression test. Consequently this is a coverage ratchet, not a claim
that every emitted call is currently covered.

The supplied reflection capture lacks Draft, geometry and many collection types.
Absence from this excerpt is not evidence that Solid Edge lacks a member.
In particular, `doc.UpdateAll(True)` is in the drawing edit function and uses a
DraftDocument. It must not be reported as a PartDocument call. PartDocument has
no UpdateAll, but this scan establishes no emitted call to that nonexistent
member. No additional unsupported Solid Edge member is confirmed by this audit.

Completing strict coverage requires reflected signatures for the missing types,
receiver type resolution, and executable mock implementations for the recorded
mock gaps. Review ambiguous locals in context when updating the inventory.

The builder this page describes: https://fixtures.dutchmancad.xyz/builders/solidedge/FixtureBuilder-SolidEdge.zip
