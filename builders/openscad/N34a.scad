// recipe N34a r1, CAD Fixture Recipes, CC0 1.0, purpose-made
$fn = 512;
points = [[-2, 1], [6, 1], [2, 7]];
thickness = 2;

translate([0,0,0]) linear_extrude(thickness) polygon(points);
