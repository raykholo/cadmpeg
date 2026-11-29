// recipe O03a r1, CAD Fixture Recipes, CC0 1.0, purpose-made
$fn = 128;
width = 40;
length = 40;
height = 20;
peg_width = 10;
peg_height = 10;
peg_length = 20;
hole_radius = 3;

difference(){union(){translate([-width/2,20,0]) cube([width,length,height]);translate([-peg_width/2,0,5]) cube([peg_width,peg_length,peg_height]);}translate([0,40,0]) cylinder(r=hole_radius,h=height);}
