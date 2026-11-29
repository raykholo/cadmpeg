// recipe E01c r1, CAD Fixture Recipes, CC0 1.0, purpose-made
$fn = 128;
width = 20;
height = 30;
thickness = 14;
z_min = -4;

translate([0,0,z_min]) {translate([-width/2,-height/2,0]) linear_extrude(thickness) square([width,height]);}
