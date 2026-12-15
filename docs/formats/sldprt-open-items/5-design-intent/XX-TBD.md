<!-- SPDX-License-Identifier: CC-BY-4.0 -->

## XX-TBD: Helix placement and planar spiral mode

- Question: Which `moHelix_c` fields select a planar spiral and bind its placement circle?
- Known: The feature stores identity hops before a compressed construction body. Its scalar tail holds total rise, pitch, revolution count, taper angle and a length. History dimensions `D3`, `D4`, `D5` and `D7` state total rise, pitch, revolutions and start angle. `D6` states the taper magnitude.
- Need: Save a circle sketch with a cylindrical helix, then change only the construction mode to a planar spiral. Compare the feature references, flags, scalar tail and history dimensions. Change the circle plane and radius separately and compare the references.
