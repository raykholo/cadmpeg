// recipe N32c r1, CAD Fixture Recipes, CC0 1.0, purpose-made
$fn = 512;
points = [[0, 0], [-4.999999999999998, 8.660254037844387], [-4.999999999999998, 0]];
thickness = 2;

translate([0,0,0]) linear_extrude(thickness) polygon(points);
