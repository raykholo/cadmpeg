// recipe X05b r1, CAD Fixture Recipes, CC0 1.0, purpose-made
$fn = 128;
width = 20;
height = 20;
left_depth = 5;
right_depth = 15;
spacing = 30;

cube([width,height,left_depth]);translate([spacing,0,0]) cube([width,height,right_depth]);
