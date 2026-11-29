// recipe F02b r2, CAD Fixture Recipes, CC0 1.0, purpose-made
$fn = 128;
height = 30;
plate_w = 25;
width = plate_w;
thickness = plate_w/2;

translate([-width/2,-height/2,0]) linear_extrude(thickness) square([width,height]);
