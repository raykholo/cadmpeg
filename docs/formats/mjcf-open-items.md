<!-- SPDX-License-Identifier: CC-BY-4.0 -->

# MJCF open items

### MJCF-01. External files, closed loops, and MuJoCo-compiled checks

**Question.** Which remaining MJCF features require multi-file or simulator-level lowering?

**Known.** Decoding lowers `<compiler>` (including `inertiafromgeom`, `inertiagrouprange`, `meshdir`, `assetdir`, `texturedir`, and `strippath`), `<option>`, multi-file `<include file="..."/>` splicing (with root-jail, depth/file/byte caps, and cycle detection), nested `<default>` classes with `childclass` propagation, `<asset>` materials (including `emission`), inline meshes, and caller-supplied external binary and ASCII STL `<mesh file="..."/>` assets, `<worldbody>` body trees (with `pos`, `quat`, `euler`, `axisangle`, `xyaxes`, `zaxis`), `<inertial>` (`diaginertia` and `fullinertia`), analytic `inertiafromgeom` derivation (primitives, `fromto`, and closed inline or external STL meshes), `<camera>` saved views, `<site>` datum frames, `<geom>` primitives (`box`, `sphere`, `capsule`, `cylinder`, `ellipsoid`, `plane`, inline and external STL `mesh`, and `fromto`), `<joint>`/`<freejoint>`, linear `<equality><joint>` couplings, `<equality><weld>` and `<equality><connect>` closed-loop constraints, `<tendon><fixed>`, `<contact><exclude>`/`<pair>`, `<sensor>` metadata, and `<actuator>` drives with `<keyframe>` initial controls.

**Need.** External non-STL `<mesh file="..."/>` formats (OBJ, GMSH), external textures, spatial `<tendon><spatial>` routing, `<equality><distance>`/`<flex>`/`<tendon>` constraints, heightfield/SDF geom lowering, and verification against compiled MuJoCo models.
