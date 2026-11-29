// recipe F21b r1, CAD Fixture Recipes, CC0 1.0, purpose-made
$fn = 128;
width = 20;
height = 30;
thickness = 10;
emboss_width = 10;
emboss_height = 10;
depth = 2;

difference(){translate([-width/2,-height/2,0]) cube([width,height,thickness]);translate([-emboss_width/2,-emboss_height/2,thickness-depth]) cube([emboss_width,emboss_height,depth]);}
