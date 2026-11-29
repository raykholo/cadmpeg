// recipe F20a r1, CAD Fixture Recipes, CC0 1.0, purpose-made
$fn = 512;
width = 20;
height = 30;
thickness = 14;

translate([0,0,-4]) linear_extrude(thickness) square([width,height],center=true);
