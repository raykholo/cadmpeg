// recipe N11a r1, CAD Fixture Recipes, CC0 1.0, purpose-made
$fn = 512;
points = [[0, 0], [30, 0], [30, 20], [0, 20]];
thickness = 10;

translate([0,0,0]) linear_extrude(thickness) polygon(points);
