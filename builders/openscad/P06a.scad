// recipe P06a r1, CAD Fixture Recipes, CC0 1.0, purpose-made
$fn = 128;
width = 20;
height = 30;
thickness = 10;
wall = 1.5;

difference(){translate([-width/2,-height/2,0]) linear_extrude(thickness) square([width,height]);translate([-width/2+wall,-height/2+wall,wall]) cube([width-2*wall,height-2*wall,thickness]);}
