// recipe O02a r1, CAD Fixture Recipes, CC0 1.0, purpose-made
$fn = 128;
width = 60;
height = 40;
thickness = 10;
blind_diameter = 10;
blind_depth = 5;
through_diameter = 6;

difference(){translate([-width/2,-height/2,0]) linear_extrude(thickness) square([width,height]);translate([15,10,thickness-blind_depth]) cylinder(d=blind_diameter,h=blind_depth+1);translate([-15,-10,-1]) cylinder(d=through_diameter,h=thickness+2);}
