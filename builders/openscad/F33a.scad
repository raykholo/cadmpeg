// recipe F33a r1, CAD Fixture Recipes, CC0 1.0, purpose-made
$fn = 128;
width = 40;
height = 40;
wall = 3;
plate_depth = 3;
wall_height = 15;
hole_radius = 7.5;

difference(){union(){translate([-width/2,-height/2,0]) cube([width,height,plate_depth]);for(s=[-1,1]) scale([s,1,1]) translate([width/2-wall,-height/2,0]) cube([wall,height,wall_height]);}cylinder(r=hole_radius,h=plate_depth);}
