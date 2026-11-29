// recipe E01f r1, CAD Fixture Recipes, CC0 1.0, purpose-made
$fn = 128;
width = 20;
height = 30;
thickness = 10;
taper_angle = 5;

linear_extrude(thickness,scale=[(width-2*thickness*tan(taper_angle))/width,(height-2*thickness*tan(taper_angle))/height]) square([width,height],center=true);
