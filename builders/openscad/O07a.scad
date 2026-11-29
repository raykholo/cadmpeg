// recipe O07a r1, CAD Fixture Recipes, CC0 1.0, purpose-made
$fn = 128;
length = 80;
width = length;
height = length/2;
thickness = length/8;

translate([-width/2,-height/2,0]) linear_extrude(thickness) square([width,height]);
