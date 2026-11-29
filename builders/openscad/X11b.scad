// recipe X11b r2, CAD Fixture Recipes, CC0 1.0, purpose-made
$fn = 512;
radius = 10;
height = 30;
post_width = 6;
post_depth = 30;
post_height = 6;
post_z = 12;

union(){linear_extrude(height) intersection(){circle(r=radius);translate([-radius,0]) square([2*radius,radius]);}translate([-post_width/2,0,post_z]) cube([post_width,post_depth,post_height]);}
