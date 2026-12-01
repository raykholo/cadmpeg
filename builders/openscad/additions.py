"""CC0 purpose-made translations. Analytic references are independent of tessellation."""
import json
import math
from pathlib import Path
from math import pi, sin, cos, tan, sqrt, radians, log, sinh, cosh

ROOT=Path(__file__).resolve().parents[2]
NROWS={r['id']:r for r in json.loads((ROOT/'builders/spec/recipes/freecad-n.json').read_text())['recipes']}


def extrusion(profile, area, bounds, thickness=5, params=None, curved=False, z=0, reverse=False):
    p={'$fn':512,**(params or {}),'thickness':thickness}
    low,high=bounds
    def bbox(t):return [[*low,z-t if reverse else z],[*high,z if reverse else z+t]]
    code=f'translate([0,0,{z}'+('-thickness' if reverse else '')+']) linear_extrude(thickness) '+profile
    return p,code,curved,(area*thickness,bbox(thickness)),('thickness',thickness+1,area*(thickness+1),bbox(thickness+1))


def polygon(points,thickness=5):
    a=abs(sum(x[0]*y[1]-x[1]*y[0] for x,y in zip(points,points[1:]+points[:1])))/2
    b=[[min(v[i] for v in points) for i in range(2)],[max(v[i] for v in points) for i in range(2)]]
    return extrusion('polygon(points);',a,b,thickness,{'points':points})


def additional(did):
    rid,twin=did[:-1],did[-1]
    if rid in ('P15','F11') and twin=='a':
        data=extrusion('color("red") square([width,length],center=true);',600,[[-10,-15],[10,15]],10,{'width':20,'length':30})
        return data
    if rid in ('F16','F18') and twin=='a':
        return extrusion('square([width,length],center=true);',600,[[-10,-15],[10,15]],10,{'width':20,'length':30})
    if rid=='F16' and twin=='f':
        return extrusion('circle(r=radius);',100*pi,[[-10,-10],[10,10]],10,{'radius':10},True)
    if rid=='P10':
        r=2.5 if twin=='b' else 2
        p={'$fn':256,'wire_radius':r,'bend_radius':10,'first_length':30,'last_length':20}
        code='union(){rotate([0,90,0]) cylinder(r=wire_radius,h=first_length);translate([first_length,bend_radius,0]) rotate([0,0,-90]) rotate_extrude(angle=90) translate([bend_radius,0]) circle(r=wire_radius);translate([first_length+bend_radius,bend_radius,0]) rotate([-90,0,0]) cylinder(r=wire_radius,h=last_length);}'
        L=50+5*pi
        def bbox(r):return [[0,-r,-r],[40+r,30,r]]
        return p,code,True,(pi*r*r*L,bbox(r)),('wire_radius',r+1,pi*(r+1)**2*L,bbox(r+1))
    if rid=='F34':
        profile='difference(){square([width,length],center=true);difference(){offset(r=corner_radius) square([window_width-2*corner_radius,window_height-2*corner_radius],center=true);polygon([[-11.5,-12],[-8.5,-12],[11.5,12],[8.5,12]]);polygon([[11.5,-12],[8.5,-12],[-11.5,12],[-8.5,12]]);}}'
        return extrusion(profile,2400-(896+16*pi)+(144-5.4),[[-30,-20],[30,20]],10,{'width':60,'length':40,'window_width':40,'window_height':24,'corner_radius':4},True,z=-5)
    if rid=='X12':
        sx=-1 if twin=='b' else 1;sy=-1 if twin=='c' else 1
        return extrusion('difference(){square([width,height],center=true);for(i=[0:2],j=[0:1]) translate([i*spacing*x_direction,j*spacing*y_direction]) circle(d=hole_diameter);}',2400-6*pi*4,[[-30,-20],[30,20]],5,{'width':60,'height':40,'spacing':10,'x_direction':sx,'y_direction':sy,'hole_diameter':4},True)
    if rid=='X04':
        p={'$fn':128,'width':20,'height':30,'thickness':10,'boss_width':10,'boss_height':10,'boss_depth':5 if twin=='a' else 3}
        code=('union' if twin=='a' else 'difference')+'(){translate([-width/2,-height/2,0]) cube([width,height,thickness]);translate([-boss_width/2,5,'+('thickness' if twin=='a' else 'thickness-boss_depth')+']) cube([boss_width,boss_height,boss_depth]);}'
        def calc(d):return 6000+(1 if twin=='a' else -1)*100*d, [[-10,-15,0],[10,15,10+d if twin=='a' else 10]]
        v,b=calc(p['boss_depth']);v2,b2=calc(p['boss_depth']+1)
        return p,code,False,(v,b),('boss_depth',p['boss_depth']+1,v2,b2)
    if rid=='X08':
        r=5 if twin=='b' else 3
        return extrusion('difference(){square([width,height],center=true);translate([width/2-radius,height/2-radius]) difference(){square([radius,radius]);circle(r=radius);}}',600-r*r*(1-pi/4),[[-10,-15],[10,15]],10,{'width':20,'height':30,'radius':r},True)
    if rid=='F19':
        return extrusion('square([width,height]);',600,[[0,0],[20,30]],15 if twin=='b' else 10,{'width':20,'height':30})
    if rid=='F24':
        return extrusion('for(i=[0:count-1]) translate([i*spacing,0]) square([width,height],center=true);',1800,[[-10,-15],[70,15]],10,{'width':20,'height':30,'count':3,'spacing':30})
    if rid=='F21' and twin in 'ab':
        return emboss(twin)
    if rid=='F29':
        R,r,d=20,6,20
        lens=R*R*math.acos((d*d+R*R-r*r)/(2*d*R))+r*r*math.acos((d*d+r*r-R*R)/(2*d*r))-sqrt((-d+R+r)*(d+R-r)*(d-R+r)*(d+R+r))/2
        y=(r*r-R*R-d*d)/(2*d);x=sqrt(R*R-y*y)
        profiles={'a':'difference(){circle(r=radius);translate([0,-spacing]) circle(r=notch_radius);}','b':'intersection(){circle(r=radius);translate([0,-spacing]) circle(r=notch_radius);}','c':'difference(){translate([0,-spacing]) circle(r=notch_radius);circle(r=radius);}','d':'circle(r=radius);'}
        areas={'a':pi*R*R-lens,'b':lens,'c':pi*r*r-lens,'d':pi*R*R}
        bounds={'a':[[-R,y],[R,R]],'b':[[-x,-R],[x,-14]],'c':[[-r,-26],[r,y]],'d':[[-R,-R],[R,R]]}
        # A-only's lower extreme occurs at the circle intersections, but B-only
        # includes the side extrema of B and the intersection chord at its top.
        return extrusion(profiles[twin],areas[twin],bounds[twin],10,{'radius':R,'notch_radius':r,'spacing':d},True)
    if rid=='F33':
        p={'$fn':128,'width':40,'height':40,'wall':3,'plate_depth':3,'wall_height':15,'hole_radius':7.5}
        code='difference(){union(){translate([-width/2,-height/2,0]) cube([width,height,plate_depth]);for(s=[-1,1]) scale([s,1,1]) translate([width/2-wall,-height/2,0]) cube([wall,height,wall_height]);}cylinder(r=hole_radius,h=plate_depth);}'
        area=34*40-pi*7.5**2
        return p,code,True,(area*3+2*3*40*15,[[-20,-20,0],[20,20,15]]),('plate_depth',4,area*4+3600,[[-20,-20,0],[20,20,15]])
    if rid=='F32' and twin=='a':
        p={'$fn':128,'width':40,'length':40,'height':30,'flange_width':10,'flange_height':3}
        code='translate([-width/2,-length/2,0]) cube([width,length,height]);for(s=[-1,1]) scale([s,1,1]) translate([width/2,-length/2,0]) cube([flange_width,length,flange_height]);'
        return p,code,False,(50400,[[-30,-20,0],[30,20,30]]),('height',31,52000,[[-30,-20,0],[30,20,31]])
    if rid=='F20' and twin in 'ac':
        if twin=='a':return extrusion('square([width,height],center=true);',600,[[-10,-15],[10,15]],14,{'width':20,'height':30},z=-4)
        return taper()
    if rid=='E01' and twin=='f':return taper()
    if rid=='F20' and twin=='d':
        return extrusion('difference(){square([width+wall,height+wall],center=true);square([width-wall,height-wall],center=true);}',200,[[-11,-16],[11,16]],10,{'width':20,'height':30,'wall':2})
    if rid=='F20' and twin=='b':return extrusion('square([width,height],center=true);',600,[[-10,-15],[10,15]],12,{'width':20,'height':30})
    if rid=='O03':
        p={'$fn':128,'width':40,'length':40,'height':20,'peg_width':10,'peg_height':10,'peg_length':20,'hole_radius':3}
        code='difference(){union(){translate([-width/2,20,0]) cube([width,length,height]);translate([-peg_width/2,0,5]) cube([peg_width,peg_length,peg_height]);}translate([0,40,0]) cylinder(r=hole_radius,h=height);}'
        area=1600-9*pi
        return p,code,True,(area*20+2000,[[-20,0,0],[20,60,20]]),('height',21,area*21+2000,[[-20,0,0],[20,60,21]])
    if rid=='F15':return revolve(twin)
    if rid=='F14' and twin=='c':
        return xz_box()
    if rid=='F16' and twin in 'bc':
        z=20 if twin=='b' else 15
        p={'$fn':128,'width':20,'length':30,'height':10,'upper_height':5,'offset':z}
        code='translate([-width/2,-length/2,0]) cube([width,length,height]);translate([-width/2,-length/2,offset]) cube([width,length,upper_height]);'
        return p,code,False,(9000,[[-10,-15,0],[10,15,z+5]]),('upper_height',6,9600,[[-10,-15,0],[10,15,z+6]])
    if rid=='F22':
        o={'a':[30,0,0],'b':[-5,-5,10],'c':[30,20,0]}[twin]
        p={'$fn':128,'width':20,'length':30,'height':10,'second_width':10,'second_length':10,'second_height':10,'second_origin':o}
        code='translate([-width/2,-length/2,0]) cube([width,length,height]);translate(second_origin) cube([second_width,second_length,second_height]);'
        def bbox(t):return [[-10,min(-15,o[1]),0],[max(10,o[0]+10),max(15,o[1]+10),max(10,o[2]+t)]]
        return p,code,False,(7000,bbox(10)),('second_height',11,7100,bbox(11))
    if rid=='F35':return countersinks(twin)
    if rid=='O04':
        p={'$fn':512,'height':30,'foot_height':5,'inner_radius':10,'outer_radius':30,'wall_radius':15,'second_inner_radius':40,'second_outer_radius':50,'second_height':10,'angle':90}
        code='rotate_extrude() polygon([[inner_radius,0],[outer_radius,0],[outer_radius,foot_height],[wall_radius,foot_height],[wall_radius,height],[inner_radius,height]]);rotate_extrude(angle=angle) translate([second_inner_radius,0]) square([second_outer_radius-second_inner_radius,second_height]);'
        area=pi*(15**2-10**2)
        v=pi*((30**2-10**2)*5+(15**2-10**2)*25+(50**2-40**2)*10/4)
        return p,code,True,(v,[[-30,-30,0],[50,50,30]]),('height',31,v+area,[[-30,-30,0],[50,50,31]])
    if rid=='X11':
        integral=3*sqrt(100-9)+100*math.asin(0.3)
        p={'$fn':512,'radius':10,'height':30,'post_width':6,'post_depth':30,'post_height':6,'post_z':12}
        code='union(){linear_extrude(height) intersection(){circle(r=radius);translate([-radius,0]) square([2*radius,radius]);}translate([-post_width/2,0,post_z]) cube([post_width,post_depth,post_height]);}'
        a=pi*50;v=a*30+6*(180-integral)
        return p,code,True,(v,[[-10,0,0],[10,30,30]]),('height',31,v+a,[[-10,0,0],[10,30,31]])
    if rid=='N36' and twin=='c':return None
    if did in NROWS:return n_solid(did)
    return None


def emboss(twin):
    p={'$fn':128,'width':20,'height':30,'thickness':10,'emboss_width':10,'emboss_height':10,'depth':2}
    code=('union' if twin=='a' else 'difference')+'(){translate([-width/2,-height/2,0]) cube([width,height,thickness]);translate([-emboss_width/2,-emboss_height/2,'+('thickness' if twin=='a' else 'thickness-depth')+']) cube([emboss_width,emboss_height,depth]);}'
    sign=1 if twin=='a' else -1
    return p,code,False,(6000+sign*200,[[-10,-15,0],[10,15,12 if twin=='a' else 10]]),('depth',3,6000+sign*300,[[-10,-15,0],[10,15,13 if twin=='a' else 10]])


def taper():
    p={'$fn':128,'width':20,'height':30,'thickness':10,'taper_angle':5}
    code='linear_extrude(thickness,scale=[(width-2*thickness*tan(taper_angle))/width,(height-2*thickness*tan(taper_angle))/height]) square([width,height],center=true);'
    def vol(t):
        a=tan(radians(5));return 600*t-50*a*t*t+4*a*a*t**3/3
    return p,code,False,(vol(10),[[-10,-15,0],[10,15,10]]),('thickness',11,vol(11),[[-10,-15,0],[10,15,11]])


def revolve(twin):
    p={'$fn':512,'inner_radius':20,'outer_radius':30,'height':40,'angle':90}
    start=0
    if twin=='b':p['angle']=135;start=-45
    if twin=='c':p['angle']=180;start=-90
    if twin=='d':p['inner_radius']=10;p['outer_radius']=20;p['angle']=360
    if twin=='e':p['inner_radius']=0;p['outer_radius']=10;p['angle']=360
    a,b=p['inner_radius'],p['outer_radius']
    code=f'rotate([0,0,{start}]) rotate_extrude(angle=angle) translate([inner_radius,0]) square([outer_radius-inner_radius,height]);'
    if twin=='d':code='translate([40,0,0]) {'+code+'}'
    candidates=[radians(start),radians(start+p['angle'])]+[radians(k) for k in range(-360,721,90) if start<=k<=start+p['angle']]
    xy=[(r*cos(t),r*sin(t)) for r in (a,b) for t in candidates]
    offset=40 if twin=='d' else 0
    def box(h):return [[min(x[0] for x in xy)+offset,min(x[1] for x in xy),0],[max(x[0] for x in xy)+offset,max(x[1] for x in xy),h]]
    area=pi*(b*b-a*a)*p['angle']/360
    return p,code,True,(area*40,box(40)),('height',41,area*41,box(41))


def n_solid(did):
    row=NROWS[did]
    if not row['ops']:return None
    q=row['ops'][0]['params'];rid=did[:-1];twin=did[-1]
    if q.get('layout') in ('part_body','group_bodies','body_link','parts','boss','binder'):
        return n_layout(did,q)
    g=[v for v in q.get('geometry',[]) if not v.get('construction')]
    if not g:return None
    thickness=q.get('pad',{}).get('length',q.get('length',5))
    rev=q.get('pad',{}).get('reversed',False)
    bounds=[r[:2] for r in row['expect']['bbox']]
    params={};curved=False
    if all(v['t']=='line' for v in g):return polygon([v['a'] for v in g],thickness)
    if rid=='N33':
        r=2;distance=8;start=0 if twin=='a' else -16
        bounds=[[-2,-2],[10,2]] if twin=='a' else [[-18,-2],[-6,2]]
        return extrusion('translate([left_center,0]) hull(){circle(r=radius);translate([spacing,0]) circle(r=radius);}',32+4*pi,bounds,thickness,{'radius':r,'spacing':distance,'left_center':start},True)
    if all(v['t']=='circle' for v in g):
        params={'center':g[0]['c'],'radius':g[0]['r']};profile='translate(center) circle(r=radius);';area=pi*g[0]['r']**2
        if len(g)>1:
            params['inner_radius']=g[1]['r'];profile='translate(center) difference(){circle(r=radius);circle(r=inner_radius);}';area-=pi*g[1]['r']**2
        return extrusion(profile,area,bounds,thickness,params,True,reverse=rev)
    first=g[0];kind=first['t']
    if kind=='ellipse':
        params={'major_radius':first['a'],'minor_radius':first['b'],'center':first['c'],'angle':math.degrees(first['rot'])}
        profile='translate(center) rotate(angle) scale([major_radius,minor_radius]) circle(r=1);'
        return extrusion(profile,pi*first['a']*first['b'],bounds,thickness,params,True)
    if kind in ('ellipse_arc','arc'):
        a=first.get('a',first.get('r'));b=first.get('b',first.get('r'))
        t0=first.get('t0',first.get('a0'));t1=first.get('t1',first.get('a1'))
        params={'major_radius':a,'minor_radius':b,'start_angle':math.degrees(t0),'end_angle':math.degrees(t1)}
        # These arcs are origin centered and have zero major-axis rotation.
        profile='polygon(concat([for(i=[0:$fn]) [major_radius*cos(start_angle+(end_angle-start_angle)*i/$fn),minor_radius*sin(start_angle+(end_angle-start_angle)*i/$fn)]],'+json.dumps([v['b'] for v in g[1:]])+'));'
        # Green's theorem: arc integral ab*delta plus line cross products.
        area=abs(a*b*(t1-t0)+sum(v['a'][0]*v['b'][1]-v['a'][1]*v['b'][0] for v in g[1:]))/2
        return extrusion(profile,area,bounds,thickness,params,True)
    if rid=='N03':
        return extrusion('polygon([for(i=[0:$fn]) let(u=i/$fn) [width*u,2*control_height*u*(1-u)]]);',400/3,bounds,thickness,{'width':20,'control_height':20},True)
    if rid=='N04':
        # Quadratic uniform splines: piecewise polynomial evaluation in Python;
        # sampled points are public recipe coordinates, not a foreign CAD asset.
        poles=first['poles'];knots=[k for k,n in zip(first['knots'],first['mults']) for _ in range(n)]
        if first['periodic']:
            poles=poles+poles[:2];knots=list(range(-2,len(poles)+1));lo,hi=0,4
        else:lo,hi=knots[2],knots[-3]
        def basis(i,d,u):
            if d==0:return float(knots[i]<=u<knots[i+1])
            left=0 if knots[i+d]==knots[i] else (u-knots[i])/(knots[i+d]-knots[i])*basis(i,d-1,u)
            right=0 if knots[i+d+1]==knots[i+1] else (knots[i+d+1]-u)/(knots[i+d+1]-knots[i+1])*basis(i+1,d-1,u)
            return left+right
        pts=[]
        for j in range(1025):
            u=min(lo+(hi-lo)*j/1024,hi-1e-12)
            pts.append([sum(pt[k]*basis(i,2,u) for i,pt in enumerate(poles)) for k in range(2)])
        return extrusion('polygon(points);',950/3 if twin=='c' else 1000/3,bounds,thickness,{'points':pts},True)
    if rid=='N05':
        limit=log(3 if twin=='b' else 2)
        a,b=10,5;area=a*b*(sinh(2*limit)/2-limit)
        return extrusion('polygon([for(i=[0:$fn]) let(u=-limit+2*limit*i/$fn) [major_radius*(exp(u)+exp(-u))/2,minor_radius*(exp(u)-exp(-u))/2]]);',area,bounds,thickness,{'major_radius':a,'minor_radius':b,'limit':limit},True)
    if rid=='N06':
        f=4 if twin=='b' else 2
        return extrusion('polygon([for(i=[0:$fn]) let(y=-half_height+2*half_height*i/$fn) [y*y/(4*focal_length),y]]);',512/(3*f),bounds,thickness,{'focal_length':f,'half_height':8},True)
    if rid=='N38':
        return extrusion('polygon(concat([[0,0]],[for(i=[0:$fn]) [radius*cos(90*i/$fn),direction*radius*sin(90*i/$fn)]]));',4*pi,bounds,thickness,{'radius':4,'direction':-1 if twin=='b' else 1},True)
    return None


def n_layout(did,q):
    layout=q['layout'];params={'$fn':128};code='';boxes=[]
    def box(origin,size):
        boxes.append((origin,size));return 'translate('+json.dumps(origin)+') cube('+json.dumps(size)+');'
    if layout=='part_body':
        x,y,z=q['part'];code=box([x-23,y+2,z],[20,10,5])
    elif layout in ('group_bodies','body_link','parts'):
        origins=q.get('bodies',[q.get('body'),q.get('link')])
        if layout=='parts':origins=[[a+b for a,b in zip(x,y)] for x,y in zip(origins,q['parts'])]
        for origin in origins:code+=box(origin,[10,20,5])
    elif layout=='binder':
        code=box([0,0,0],[20,10,q['source_pad']])+box([0,0,q['source_pad']],[10,6,q['result_pad']])
    elif layout=='boss':
        x0,y0,x1,y1=q['plate'];code=box([x0,y0,0],[x1-x0,y1-y0,q['plate_pad']])
        x0,y0,x1,y1=q['boss'];n=(q.get('pattern') or {}).get('occurrences',1)
        for i in range(n):
            dy=i*10
            for reflected in (False,True):
                x,y=x0,y0+dy
                if reflected:
                    if q['mirror']=='YZ':x=-x1
                    else:y=-y1+dy
                code+=box([x,y,q['plate_pad']],[x1-x0,y1-y0,q['boss_pad']])
    # Use an actual vertical length parameter: all box heights scale with it.
    # Horizontal dimensions and the recipe's relative Z levels stay fixed.
    # Edit the topmost solid's pad only, so no union overlap is introduced.
    top=max(range(len(boxes)),key=lambda i:boxes[i][0][2]+boxes[i][1][2])
    old_o,old_s=boxes[top];params['pad_length']=old_s[2]
    code=''
    for i,(o,s) in enumerate(boxes):
        size=json.dumps(s) if i!=top else f'[{s[0]},{s[1]},pad_length]'
        code+='translate('+json.dumps(o)+') cube('+size+');'
    volume=sum(s[0]*s[1]*s[2] for o,s in boxes)
    def bbox(delta):
        return [[min(o[k] for o,s in boxes) for k in range(3)], [max(o[k]+s[k]+(delta if i==top and k==2 else 0) for i,(o,s) in enumerate(boxes)) for k in range(3)]]
    return params,code,False,(volume,bbox(0)),('pad_length',old_s[2]+1,volume+old_s[0]*old_s[1],bbox(1))


def xz_box():
    p={'$fn':128,'width':20,'length':30,'height':10}
    return p,'translate([0,-height,0]) cube([width,height,length]);',False,(6000,[[0,-10,0],[20,0,30]]),('length',31,6200,[[0,-10,0],[20,0,31]])


def countersinks(twin):
    count=1 if twin=='c' else 4
    p={'$fn':128,'width':40,'length':40,'height':10,'hole_diameter':5,'countersink_diameter':10,'depth':6,'tip_angle':118}
    points=[[10,10]] if count==1 else [[x,y] for x in (-10,10) for y in (-10,10)]
    p['hole_points']=points
    tip=0 if twin=='b' else 2.5/tan(radians(59))
    cut=pi*2.5**2*6+pi*2.5*(5**2+5*2.5-2*2.5**2)/3
    # Frustum replaces the top 2.5 mm of the straight bore.
    cut=pi*2.5**2*(6-2.5)+pi*2.5*(5**2+5*2.5+2.5**2)/3+pi*2.5**2*tip/3
    code='difference(){translate([-width/2,-length/2,0]) cube([width,length,height]);for(p=hole_points) translate([p[0],p[1],height-depth]) {cylinder(d=hole_diameter,h=depth+1);translate([0,0,depth-(countersink_diameter-hole_diameter)/2]) cylinder(d1=hole_diameter,d2=countersink_diameter,h=(countersink_diameter-hole_diameter)/2);'
    if twin!='b':code+='rotate([180,0,0]) cylinder(d1=hole_diameter,d2=0,h=hole_diameter/2/tan(tip_angle/2));'
    code+='}}'
    v=16000-count*cut
    return p,code,True,(v,[[-20,-20,0],[20,20,10]]),('width',41,v+400,[[-20.5,-20,0],[20.5,20,10]])
