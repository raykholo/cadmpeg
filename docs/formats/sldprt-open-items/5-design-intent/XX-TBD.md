### XX-TBD. Sweep binary controls and guide operands

**Question.** Which binary fields select sweep orientation, twist and guide operands for solid, cut and thin sweeps?

**Known.** The sweep options follow the path component-reference suffix and occupy 105 bytes. The circular-section selector is a u16 at +86, followed by a zero u16 at +88 and a diameter f64 in metres at +90. The preceding 86 bytes and the final seven bytes have no established control mapping. The general-curve reference before the wire contact selects the section. The general-curve reference after the wire-contact body selects the path.

**Need.** Save a sweep with one profile and one path. Change only orientation, then only twist angle. Add one guide and then a second guide. Compare owned reference records and option fields after each change. Repeat for a cut sweep and a thin sweep, changing only the wall thickness in the latter.
