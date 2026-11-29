// recipe N31b r1, CAD Fixture Recipes, CC0 1.0, purpose-made
$fn = 512;
points = [[11, -4], [17, -4], [17, -1], [11, -1]];
thickness = 2;

translate([0,0,0]) linear_extrude(thickness) polygon(points);
