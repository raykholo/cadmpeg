// recipe N37b r1, CAD Fixture Recipes, CC0 1.0, purpose-made
$fn = 512;
points = [[0, 0], [-2.065591117977289, -8], [0, -8]];
thickness = 2;

translate([0,0,0]) linear_extrude(thickness) polygon(points);
