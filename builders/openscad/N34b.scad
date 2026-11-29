// recipe N34b r1, CAD Fixture Recipes, CC0 1.0, purpose-made
$fn = 512;
points = [[-6, 1], [2, 1], [-2, 7]];
thickness = 2;

translate([0,0,0]) linear_extrude(thickness) polygon(points);
