// recipe F25d r1, CAD Fixture Recipes, CC0 1.0, purpose-made
$fn = 128;
width = 20;
height = 30;
thickness = 10;
distance = 2;
other_distance = distance*tan(30);

difference(){translate([-width/2,-height/2,0]) linear_extrude(thickness) square([width,height]);
translate([-width/2-1,height/2,thickness]) rotate([90,0,90]) linear_extrude(width+2) polygon([[0,0],[-other_distance,0],[0,-distance]]);}
