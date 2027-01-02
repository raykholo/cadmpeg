<!-- SPDX-License-Identifier: CC-BY-4.0 -->

# URDF open items

### URDF-01. External meshes, textures, and xacro macros

**Question.** Which remaining URDF features require external assets or preprocessing?

**Known.** Decoding lowers top-level and inline `<material>` colors, `<link>` kinematic trees, `<inertial>` mass properties (with full inertia tensor eigendecomposition), `<visual>` and `<collision>` primitive geometry (`box`, `cylinder`, `sphere`) and caller-supplied external binary and ASCII STL `<mesh filename="..." scale="..."/>` assets (relative paths and `package://NAME/path` ROS packages with strict root/package jail enforcement), `<joint>` types (`revolute`, `continuous`, `prismatic`, `fixed`, `floating`, `planar`) with `<origin>`, `<axis>`, `<limit>`, `<dynamics>`, and `<mimic>` linear couplings into neutral CADIR.

**Need.** External non-STL `<mesh filename="..."/>` formats (COLLADA, OBJ) and `<texture filename="..."/>` through caller-provided assets, xacro macro expansion, `<transmission>`/`<gazebo>` metadata mapping, and verification against the poses that urdfdom gives.
