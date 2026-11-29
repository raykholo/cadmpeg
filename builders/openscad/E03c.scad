// recipe E03c r1, CAD Fixture Recipes, CC0 1.0, purpose-made
$fn = 128;
split_x = 30;
width = 100;
height = 60;
thickness = 10;

translate([split_x,0,0]) cube([width-split_x,height,thickness]);
