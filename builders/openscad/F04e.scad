// recipe F04e r2, CAD Fixture Recipes, CC0 1.0, purpose-made
$fn = 128;
width = 20;
height = 30;
thickness = 10;
hole_diameter = 5;
hole_depth = 6;

difference(){translate([-width/2,-height/2,0]) linear_extrude(thickness) square([width,height]);translate([0,0,thickness-hole_depth]) cylinder(d=hole_diameter,h=hole_depth+1);translate([0,0,thickness-hole_depth]) rotate([180,0,0]) cylinder(d1=hole_diameter,d2=0,h=hole_diameter/2/tan(59));}
