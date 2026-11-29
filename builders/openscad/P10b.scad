// recipe P10b r1, CAD Fixture Recipes, CC0 1.0, purpose-made
$fn = 256;
wire_radius = 2.5;
bend_radius = 10;
first_length = 30;
last_length = 20;

union(){rotate([0,90,0]) cylinder(r=wire_radius,h=first_length);translate([first_length,bend_radius,0]) rotate([0,0,-90]) rotate_extrude(angle=90) translate([bend_radius,0]) circle(r=wire_radius);translate([first_length+bend_radius,bend_radius,0]) rotate([-90,0,0]) cylinder(r=wire_radius,h=last_length);}
