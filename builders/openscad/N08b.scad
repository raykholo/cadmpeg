// recipe N08b r1, CAD Fixture Recipes, CC0 1.0, purpose-made
$fn = 512;
center = [0, 0];
radius = 12.0;
thickness = 5;

translate([0,0,0]) linear_extrude(thickness) translate(center) circle(r=radius);
