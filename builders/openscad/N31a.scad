// recipe N31a r1, CAD Fixture Recipes, CC0 1.0, purpose-made
$fn = 512;
points = [[-5, -4], [1, -4], [1, -1], [-5, -1]];
thickness = 2;

translate([0,0,0]) linear_extrude(thickness) polygon(points);
