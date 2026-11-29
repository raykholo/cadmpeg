// recipe F22b r1, CAD Fixture Recipes, CC0 1.0, purpose-made
$fn = 128;
width = 20;
length = 30;
height = 10;
second_width = 10;
second_length = 10;
second_height = 10;
second_origin = [-5, -5, 10];

translate([-width/2,-length/2,0]) cube([width,length,height]);translate(second_origin) cube([second_width,second_length,second_height]);
