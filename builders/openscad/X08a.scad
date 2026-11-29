// recipe X08a r1, CAD Fixture Recipes, CC0 1.0, purpose-made
$fn = 512;
width = 20;
height = 30;
radius = 3;
thickness = 10;

translate([0,0,0]) linear_extrude(thickness) difference(){square([width,height],center=true);translate([width/2-radius,height/2-radius]) difference(){square([radius,radius]);circle(r=radius);}}
