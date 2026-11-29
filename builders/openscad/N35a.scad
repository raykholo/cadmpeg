// recipe N35a r1, CAD Fixture Recipes, CC0 1.0, purpose-made
$fn = 512;
center = [-7, 0];
radius = 5;
inner_radius = 2;
thickness = 2;

translate([0,0,0]) linear_extrude(thickness) translate(center) difference(){circle(r=radius);circle(r=inner_radius);}
