// recipe N31c r1, CAD Fixture Recipes, CC0 1.0, purpose-made
$fn = 512;
points = [[-5, 8], [1, 8], [1, 11], [-5, 11]];
thickness = 2;

translate([0,0,0]) linear_extrude(thickness) polygon(points);
