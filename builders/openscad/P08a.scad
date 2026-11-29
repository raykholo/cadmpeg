// recipe P08a r1, CAD Fixture Recipes, CC0 1.0, purpose-made
$fn = 128;
radius = 30;
thickness = 5;
hole_diameter = 6;
pitch_radius = 20;
count = 6;

difference(){cylinder(r=radius,h=thickness); for(i=[0:count-1]) rotate([0,0,i*360/count]) translate([pitch_radius,0,-1]) cylinder(d=hole_diameter,h=thickness+2);}
