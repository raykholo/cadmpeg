// recipe F19b r1, CAD Fixture Recipes, CC0 1.0, purpose-made
$fn = 512;
width = 20;
height = 30;
thickness = 15;

translate([0,0,0]) linear_extrude(thickness) square([width,height]);
