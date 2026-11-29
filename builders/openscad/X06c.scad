// recipe X06c r1, CAD Fixture Recipes, CC0 1.0, purpose-made
$fn = 128;
radius = 5;
thickness = 5;
half_spacing = 10;

linear_extrude(thickness) hull(){translate([-half_spacing,0]) circle(r=radius);translate([half_spacing,0]) circle(r=radius);}
