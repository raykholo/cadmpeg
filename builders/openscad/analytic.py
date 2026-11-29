"""CC0 exact analytic geometry for the original solid recipes (not mesh estimates)."""
from math import pi, tan, radians


def evaluate(did, p):
    r, twin = did[:-1],did[-1]
    w,h,t = (p.get(k) for k in ('width','height','thickness'))
    box = [[-w/2,-h/2,0],[w/2,h/2,t]] if all(isinstance(v,(int,float)) for v in (w,h,t)) else None
    if r in ('P01','F01','X07','P12','F02'):
        if 'plate_w' in p: w=p['plate_w'];t=w/2;box=[[-w/2,-h/2,0],[w/2,h/2,t]]
        return w*h*t,box,'plate_w' if 'plate_w' in p else 'thickness'
    if r=='O07':
        a=p['length'];return a**3/16,[[-a/2,-a/4,0],[a/2,a/4,a/8]],'length'
    if r in ('P02','F06','X13'):
        a,b,H,angle=(p[k] for k in ('inner_radius','outer_radius','height','angle'))
        return pi*(b*b-a*a)*H*angle/360,[[-b,-b,0],[b,b,H]],'height'
    if r in ('P03','F04'):
        v=w*h*t-pi*p['hole_diameter']**2/4*p['hole_depth']
        if 'counterbore_depth' in p:v-=pi*(p['counterbore_diameter']**2-p['hole_diameter']**2)/4*p['counterbore_depth']
        if twin=='e':v-=pi*(p['hole_diameter']/2)**3/(3*tan(radians(59)))
        return v,box,'width'
    if r in ('P05','F25'):
        d=p['distance'];d2=p['other_distance']
        if isinstance(d2,str):d2=d*tan(radians(30)) if 'tan(' in d2 else d
        return w*h*t-w*d*d2/2,box,'width'
    if r=='P06':
        a=p['wall'];return w*h*t-(w-2*a)*(h-2*a)*(t-a),box,'width'
    if r in ('P07','F05','F23','X12'):
        v=(w*h-p['x_count']*p['y_count']*pi*p['hole_diameter']**2/4)*t
        return v,box if r=='X12' else [[0,0,0],[w,h,t]],'thickness'
    if r=='P08':
        R=p['radius'];return pi*(R*R-p['count']*p['hole_diameter']**2/4)*t,[[-R,-R,0],[R,R,t]],'thickness'
    if r=='P09':
        b=p['boss_depth'];return w*h*t+2*p['boss_width']*p['boss_height']*b,[[-w/2,-h/2-b,0],[w/2,h/2+b,t]],'width'
    if r in ('P13','P16'):
        a,H,z=(p[k] for k in ('radius','height','offset'));return pi*a*a*H,[[-a,-a,z],[a,a,z+H]],'height'
    if r=='E02':
        c=pi*p['radius']**2;H=p['cylinder_height']
        v=w*h*t+c*(H-t) if twin=='b' else c*t if twin=='d' else w*h*t-c*t
        return v,([[-p['radius'],-p['radius'],0],[p['radius'],p['radius'],t]] if twin=='d' else [box[0],[w/2,h/2,max(t,H) if twin=='b' else t]]),'cylinder_height'
    if r=='E01':
        z=p.get('z_min',0);return w*h*t,[[box[0][0],box[0][1],z],[box[1][0],box[1][1],z+t]],'thickness'
    if r=='E03':
        x=p['split_x'];return (x if twin=='b' else w-x)*h*t,[[0 if twin=='b' else x,0,0],[x if twin=='b' else w,h,t]],'thickness'
    if r=='F14':
        if twin=='d':
            d,H,x,y,z=(p[k] for k in ('diameter','height','x','y','z'));return pi*d*d*H/4,[[x-d/2,y-d/2,z],[x+d/2,y+d/2,z+H]],'height'
        x,y=p['x'],p['y'];return w*h*t,[[x,y,0],[x+w,y+h,t]],'thickness'
    if r=='X01':
        x=p['spacing'];n=1 if twin=='c' else 2;return n*w*h*t,[[x if twin=='c' else 0,0,0],[x+w,h,t]],'thickness'
    if r=='X02':
        a=pi*p['radius']**2
        if twin=='b':
            R=p['radius'];return a*t,[[-R,-R,0],[R,R,t]],'thickness'
        return (w*h-(a if twin=='a' else 0))*t,box,'thickness'
    if r=='X03':return {'a':100,'b':600,'c':1100}[twin]*t,[[20,10,0],[30,20,t]] if twin=='a' else [[0,0,0],[30 if twin=='b' else 50,20 if twin=='b' else 30,t]],'thickness'
    if r=='X05':
        L,R=p['left_depth'],p['right_depth'];return w*h*(L+R),[[0,0,0],[p['spacing']+w,h,max(L,R)]],'right_depth'
    if r=='X06':
        R=p['radius'];a=pi*R*R if twin=='c' else pi*R*R/2
        if twin=='c':a+=4*p['half_spacing']*R
        return a*t,[[-R-p.get('half_spacing',0),-R if twin=='c' else 0,0],[R+p.get('half_spacing',0),R,t]],'thickness'
    if r=='D06':return (2200-pi*p['hole_diameter']**2/4)*t,[[0,0,0],[60,40,t]],'thickness'
    if r=='D04':
        d,a=p['depth'],p['wall'];return (w*a+a*(h-a))*d-pi*p['hole_diameter']**2*a/4,[[0,0,0],[w,d,h]],'depth'
    if r=='O02':
        return w*h*t-pi*(p['blind_diameter']**2*p['blind_depth']+p['through_diameter']**2*t)/4,box,'width'
    raise ValueError('missing analytic formula '+did)
