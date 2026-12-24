## Summary

Alibre parts now state more of their parameters and say why the rest is not stated.

- **Equations.** An equation over other parameters becomes a live expression when it gives the stored value. `smp_box` holds a name and a name divided by a number. Sums, products, signs, and parentheses are read as ordinary arithmetic, and `alibre/history.parameter-equation-assumed` names each one. An equation that does not translate keeps its text and the parameters it names, and `alibre/history.parameter-equation-unmapped` gives the reason.
- **Units.** A part states degrees as its angle unit beside its length unit. A parameter without an equation has its literal in the display unit of the document: the quarter turn of `varfillet_revolve` is `90[deg]`, and a length of 10 mm in an inch document is `0.393700787401575[in]`. The stored value in millimetres or radians does not change.
- **Parameter stream.** Tests hold the entry order, the unit codes, and the empty form of `DESIGN_PARAMETER_DATA`.
- **Sketch constraints.** A constraint is stated where the stored geometry of the sketch holds it. All 426 constraints of the committed parts agree.
- **Dimensions.** The report states whether the two feet of a dimension lie the value of its parameter apart, and whether its third point lies over their middle. It names a measured value that differs from the parameter, and a tolerance, which is not mapped.
- **Assemblies.** The parameters of an assembly are design parameters, and the distance and angle constraints are driven by them: `M03a` states the offset `Mate` of 7.5 mm, and `M04a` the angle `Angle` of `30[deg]`. An assembly states its display units.
- **Malformed files.** A refused `STEP_DATA` stream names the limit or the place where it is cut off, the instance, and the byte. A reference to an instance that is not there is reported, and the rest of the stream still reads.

The specification and the open items ALB-08, ALB-21, ALB-26, and ALB-4065A state what the files show and what stays open.

## Breaking change

An Alibre parameter has no `unit`, and its literal is in the display unit of the document instead of millimetres or radians. Read `value` for the canonical number. The offset or angle of an assembly joint is a reference to its parameter where the file has one, and no literal number.

## Checklist

- [x] Signed off: I certify this PR under the [Developer Certificate of Origin](https://developercertificate.org/). See [CONTRIBUTING.md](../CONTRIBUTING.md).

## Provenance declaration (decoder or format-spec changes only)

I derived this contribution solely by analyzing CAD files I am legally entitled to possess and from publicly available information. I did not use vendor SDKs, decompiled binaries, confidential or NDA-covered material, or any source listed as forbidden in LEGAL.md.
