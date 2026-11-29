// recipe X06b r1, CAD Fixture Recipes, CC0 1.0, purpose-made
$fn = 128;
radius = 10;
thickness = 5;

linear_extrude(thickness) intersection(){circle(r=radius);translate([-radius,0]) square([2*radius,radius]);}
