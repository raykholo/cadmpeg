// recipe P02a r5, CAD Fixture Recipes, CC0 1.0, purpose-made
$fn = 128;
inner_radius = 20;
outer_radius = 30;
height = 40;
angle = 360;

rotate_extrude(angle=angle) translate([inner_radius,0]) square([outer_radius-inner_radius,height]);
