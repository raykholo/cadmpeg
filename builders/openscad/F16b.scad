// recipe F16b r1, CAD Fixture Recipes, CC0 1.0, purpose-made
$fn = 128;
width = 20;
length = 30;
height = 10;
upper_height = 5;
offset = 20;

translate([-width/2,-length/2,0]) cube([width,length,height]);translate([-width/2,-length/2,offset]) cube([width,length,upper_height]);
