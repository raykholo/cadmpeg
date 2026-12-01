// recipe N32c r1, CAD Fixture Recipes, CC0 1.0, purpose-made
$fn = 512;
points = [[0, 0], [-5, 8.660254038], [-5, 0]];
thickness = 2;

translate([0,0,0]) linear_extrude(thickness) polygon(points);
