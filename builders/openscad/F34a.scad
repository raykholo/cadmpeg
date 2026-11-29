// recipe F34a r1, CAD Fixture Recipes, CC0 1.0, purpose-made
$fn = 512;
width = 60;
length = 40;
window_width = 40;
window_height = 24;
corner_radius = 4;
thickness = 10;

translate([0,0,-5]) linear_extrude(thickness) difference(){square([width,length],center=true);difference(){offset(r=corner_radius) square([window_width-2*corner_radius,window_height-2*corner_radius],center=true);polygon([[-11.5,-12],[-8.5,-12],[11.5,12],[8.5,12]]);polygon([[11.5,-12],[8.5,-12],[-11.5,12],[-8.5,12]]);}}
