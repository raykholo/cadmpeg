# Projection and planar offset evaluation

The model point evaluator computes closest points on planes, cylinders, spheres,
and the positive radial sheet of circular cones. It refuses the axis of a
cylinder, the center of a sphere, and cone points outside that sheet. Elliptical
cones remain unsupported. One support surface must be present in the projection
context.

A constant planar offset uses the unit vector in the direction of the plane
normal crossed with the source tangent. A zero tangent or a tangent parallel to
the normal has no offset value. Variable distance laws remain unsupported.

The shared writer approximator preserves projected B-spline knots and weights
on a plane. It emits constant line and circle offsets as analytic carriers.
Other projection and offset carriers remain refused by the writer. The existing
cubic fitter checks residual probes at one quarter of the model linear
tolerance. These probes do not establish a bound between probes. Exact
plane-projected conics and an interval error bound remain required before this
change meets the full projection evaluation contract.
