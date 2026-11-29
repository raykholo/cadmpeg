// recipe E02d r1, CAD Fixture Recipes, CC0 1.0, purpose-made
$fn = 128;
width = 20;
height = 30;
thickness = 10;
radius = 8;
cylinder_height = 15;

intersection(){translate([-width/2,-height/2,0]) linear_extrude(thickness) square([width,height]);cylinder(r=radius,h=cylinder_height); }
