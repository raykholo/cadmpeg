"""Ordered Solid Edge call plans; measured 2026 constants and runtime interop arrays."""
import json
import math
try:
    from .core import iter_recipes
except ImportError:
    from core import iter_recipes

SUPPORTED_OPS = frozenset(('sketch extrude revolve hole fillet fillet_variable chamfer pattern_rect pattern_circ shell sweep loft').split())


def array(kind, items):
    return {'array': kind, 'items': items}


def enum(name, group='FeaturePropertyConstants'):
    return {'enum': [group, name]}


def reason(design):
    # Eligibility comes from the actual operation semantics, not stale lane flags.
    for o in design['ops']:
        t = o['type']
        if t == 'assembly':
            if o.get('suppressed') is not None:return 'Assembly suppression mapping is not implemented (Occurrence.Status is not a suppression setter)'
            c=o.get('constraint',{})
            if c and c['type'] not in ('mate','flush','angle'):
                return 'Assembly '+c['type']+' relationship mapping is not implemented; requires curved geometry references and Relations3d solver options'
            continue
        if t == 'sheetmetal':
            if o['action'] not in ('base_flange','flange'):
                return 'Sheet-metal '+o['action']+' mapping is not implemented; native ordered API and saved-state validation required'
            a=o['app']
            if o['action']=='flange':
                if len(a['edges'])!=1:return 'Sheet-metal multi-edge flange requires corner-gap and corner-relief mapping'
                for k in ('height_datum','bend_position'):
                    if a.get(k,'default')!='default':return 'Sheet-metal flange '+k+' alternative mapping is not implemented'
                extra=set(a)-{'edges','height','angle','direction','height_datum','bend_position'}
                if extra:return 'Sheet-metal flange option mapping is not implemented: '+', '.join(sorted(extra))
            continue
        if t == 'app_specific':
            if o['op'] not in ('mirror', 'work_plane'):
                return 'Solid Edge mapping not implemented for '+o['op']+'; preserve requested '+('expression history' if o['op']=='parameter' else 'application semantics')
        elif t not in SUPPORTED_OPS:
            return 'Ordered operation not implemented: '+t
        if t == 'sketch':
            if any(e['type'] not in ('rect_center','rect_2pt','circle','arc','line','point') for e in o['entities']):
                return 'Sketch entity mapping not implemented'
        if t == 'fillet_variable' and o.get('intermediate_points'):
            return 'Rounds.AddVariable supports vertex radii; intermediate edge points require splitting the edge first'
        if t in ('extrude','revolve') and o.get('op') not in ('new','join','cut'):
            return 'Ordered '+t+' boolean operation not implemented: '+o.get('op','missing')
        if t=='extrude' and (o.get('extent')=='between' or o.get('direction')=='two_sides'):
            return 'Ordered extrusion between/two independent sides is not implemented'
        if t=='extrude' and o.get('op')=='new' and o.get('extent')!='distance':
            return 'A base Ordered extrusion requires a finite distance'
        if t=='hole' and not o.get('through_all') and 'depth' not in o:
            return 'Ordered hole to-face extent mapping is not implemented'
        if t == 'extrude' and o.get('distance_expression'):
            return 'Variable Table expression binding not implemented'
    feature_types={o['name']:o['type'] for o in design['ops'] if 'name' in o}
    for o in design['ops']:
        if o['type']=='app_specific' and o['op']=='mirror':
            kinds={feature_types.get(n) for n in o['params']['features']}
            if len(kinds)>1:
                return 'Mixed feature mirror needs a proven common installed interface array; Hole and Pattern arrays cannot be combined as Object()'
    return ''


def assembly_plan(design):
    commands=[];occurrences={};grounds={};serial=[0]
    def call(dest,receiver,member,*args,action='call'):
        commands.append([dest,receiver,member,list(args),action]);return '@'+dest
    def fresh(name):serial[0]+=1;return name+str(serial[0])
    def ground(key,value):
        if value:grounds[key]=call(fresh('ground'),'doc.Relations3d','AddGround',occurrences[key])
        elif key in grounds:call('',grounds.pop(key)[1:],'Delete')
    def face(s):
        f=s['face'];n=f['normal'];v=[0,0,0];v['XYZ'.index(n[-1])]=-1 if n.startswith('-') else 1
        occurrence=occurrences[s['component']]
        model=call(fresh('componentmodel'),occurrence[1:]+'.OccurrenceDocument.Models','Item',1)
        entity=call(fresh('face'),'helpers','FaceAt',model,*[x/1000 for x in f['contains']],*v)
        return call(fresh('reference'),'doc','CreateReference',occurrence,entity)
    for o in design['ops']:
        if 'insert' in o:
            i=o['insert'];key=i.get('name',i['recipe']);filename=call(fresh('filename'),'helpers','Dependency',i['recipe'])
            occurrence=call(fresh('occurrence'),'doc.Occurrences','AddByFilename',filename);occurrences[key]=occurrence
            call('', 'helpers','ClearInitialRelations',occurrence)
            at=i.get('at','default');at=[70,0,0] if at=='off_to_side_default' else [0,0,0] if isinstance(at,str) else at
            call('',occurrence[1:],'PutTransform',*[x/1000 for x in at],0,0,0)
            ground(key,i.get('grounded',False))
        elif 'component' in o:
            key=o['component']
            if 'grounded' in o:ground(key,o['grounded'])
            if 'visible' in o:call('',occurrences[key][1:],'Visible',o['visible'],action='set')
        elif 'constraint' in o:
            c=o['constraint'];a,b=face(c['a']),face(c['b'])
            if c['type'] in ('mate','flush'):
                relation=call(fresh('relation'),'doc.Relations3d','AddPlanar',a,b,c['type']=='flush',array('Double',[x/1000 for x in c['a']['face']['contains']]),array('Double',[x/1000 for x in c['b']['face']['contains']]))
                call('',relation[1:],'FixedOffset',True,action='set');call('',relation[1:],'Offset',c.get('offset',0)/1000,action='set')
            else:call(fresh('relation'),'doc.Relations3d','AddAngular',a,b,False,False,a,b,math.radians(c['angle']),True,True,True)
    return commands


def plan(design):
    """Calls emitted verbatim in VB and checked by the strict recording mock.

    @name references a local. Array/enum/coordinate descriptors retain COM types.
    helpers are small native geometry adapters, implemented in the emitted module.
    """
    if reason(design):
        return []
    if design['ops'] and design['ops'][0]['type']=='assembly':return assembly_plan(design)
    commands, names, features = [], {}, {}
    profile_planes, profile_axes, profile_origins = {}, {}, {}
    serial = [0]
    def call(dest, receiver, member, *args, action='call'):
        creates = member.startswith('Add') and (receiver == 'doc.Models' or receiver.startswith('model.'))
        if creates:
            label = receiver+'.'+member
            before = fresh('volume')
            commands.append([before, 'helpers', 'BodyVolume', ['@doc'], 'call'])
        commands.append([dest, receiver, member, list(args), action])
        if creates:
            effect = 'add' if receiver == 'doc.Models' or receiver.endswith(('Protrusions', 'Flanges')) else 'change'
            if receiver in ('model.Patterns','model.MirrorCopies'):
                source_array=args[1 if receiver=='model.Patterns' else 2]
                if source_array['array'] in ('ExtrudedProtrusion','RevolvedProtrusion','SweptProtrusion','LoftedProtrusion','Flange','Tab'):
                    effect='add'
            commands.append(['', 'helpers', 'CheckFeature', ['@doc', '@'+dest, '@'+before, effect, label, receiver == 'doc.Models'], 'call'])
        return '@'+dest
    def fresh(stem):
        serial[0] += 1
        return stem+str(serial[0])
    def helper(stem, member, *args):
        return call(fresh(stem), 'helpers', member, *args)
    def select(selector):
        if 'face' in selector:
            f=selector['face']; n=f['normal']; v=[0,0,0]; v['XYZ'.index(n[-1])]=-1 if n.startswith('-') else 1
            return helper('face','FaceAt','@model',*[p/1000 for p in f['contains']],*v)
        e=selector['edge']
        return helper('edge','EdgeAt','@model',*[p/1000 for p in e['through']], 'XYZ'.index(e['dir'][-1]))
    def plane(spec, on_face=None):
        if on_face:
            base=select(on_face)
            return call(fresh('plane'),'doc.RefPlanes','AddParallelByDistance',base,0,enum('igNormalSide','ReferenceElementConstants'))
        if isinstance(spec,str):
            return helper('plane','BasePlane','@doc',spec)
        base=plane(spec.get('base', {'X':'YZ','Y':'XZ','Z':'XY'}.get(spec.get('normal'),'XY')))
        offset=spec.get('offset',0)
        if 'origin' in spec: offset=spec['origin']['XYZ'.index(spec['normal'])]
        if offset:
            base=call(fresh('plane'),'doc.RefPlanes','AddParallelByDistance',base,abs(offset)/1000,{'side':[base,{'XY':2,'XZ':1,'YZ':0}[spec.get('base', {'X':'YZ','Y':'XZ','Z':'XY'}.get(spec.get('normal'),'XY'))],2 if offset>=0 else 1]})
        if 'angle' in spec:
            pivot=select(spec['pivot'])
            base=call(fresh('plane'),'doc.RefPlanes','AddAngularByAngle',base,math.radians(spec['angle']),enum('igNormalSide','ReferenceElementConstants'),pivot,enum('igPivotStart','ReferenceElementConstants'))
        return base
    def coord(profile, point, index):
        return {'coord':[profile,*[v/1000 for v in point],index]}
    def ptargs(profile, *points):
        return [coord(profile,p,i) for p in points for i in (0,1)]
    def sketch(o, hole=False):
        rp=plane(o.get('plane','XY'),o.get('on_face'))
        ps=call(fresh('ps'),'doc.ProfileSets','Add')
        p=call(fresh('profile'),ps[1:]+'.Profiles','Add',rp)
        for entity in o['entities']:
            kind=entity['type']; receiver=p[1:]
            if kind.startswith('rect_'):
                if kind=='rect_center':
                    c=entity['c']; dims=[i for i in range(3) if (isinstance(o.get('plane','XY'),str) and 'XYZ'[i] in o.get('plane','XY'))] or [0,1]
                    if o.get('on_face'):dims=[i for i in range(3) if 'XYZ'[i]!=o['on_face']['face']['normal'][-1]]
                    a=c.copy(); b=c.copy()
                    for i,v in zip(dims,(entity['w'],entity['h'])):a[i]-=v/2;b[i]+=v/2
                else:a,b=entity['p1'],entity['p2'];dims=[i for i in range(3) if a[i]!=b[i]]
                if len(dims)!=2:raise ValueError('rectangle needs two in-plane dimensions')
                pts=[a.copy(),a.copy(),b.copy(),b.copy()];pts[1][dims[0]]=b[dims[0]];pts[3][dims[0]]=a[dims[0]]
                lines=[]
                for i in range(4):lines.append(call(fresh('line'),receiver+'.Lines2d','AddBy2Points',*ptargs(p,pts[i],pts[(i+1)%4])))
                for i in range(4):call('',receiver+'.Relations2d','AddKeypoint',lines[i],1,lines[(i+1)%4],0)
                # Two opposite fixed edges plus four endpoint coincidences constrain
                # all 16 line DOFs without redundantly fixing the joined side edges.
                for line in lines[::2]:call('',receiver+'.Relations2d','AddFix',line)
                if o.get('dims'):
                    call('',receiver+'.Dimensions','Constraint',False,action='set')
                    for line in lines[:2]:call(fresh('dimension'),receiver+'.Dimensions','AddLength',line)
            elif kind=='circle':
                e=call(fresh('circle'),receiver+'.Circles2d','AddByCenterRadius',*ptargs(p,entity['c']),entity['r']/1000)
                call('',receiver+'.Relations2d','AddFix',e)
                if o.get('dims'):
                    call('',receiver+'.Dimensions','Constraint',False,action='set')
                    call(fresh('dimension'),receiver+'.Dimensions','AddCircularDiameter',e)
            elif kind=='line':
                e=call(fresh('line'),receiver+'.Lines2d','AddBy2Points',*ptargs(p,entity['a'],entity['b']))
                call('',receiver+'.Relations2d','AddFix',e)
                if o.get('dims'):
                    call('',receiver+'.Dimensions','Constraint',False,action='set')
                    call(fresh('dimension'),receiver+'.Dimensions','AddLength',e)
            elif kind=='arc':
                e=call(fresh('arc'),receiver+'.Arcs2d','AddByCenterStartEnd',*ptargs(p,entity['c'],entity['a'],entity['b']))
                call('',receiver+'.Relations2d','AddFix',e)
                if o.get('dims'):
                    call('',receiver+'.Dimensions','Constraint',False,action='set')
                    call(fresh('dimension'),receiver+'.Dimensions','AddCircularDiameter',e)
            elif kind=='point':
                call(fresh('point'),receiver+('.Holes2d' if hole else '.Points2d'),'Add',*ptargs(p,entity.get('p',entity.get('at'))))
        # Validate open paths for self intersection; closed solids require End(1).
        call(fresh('validation'),p[1:],'End',8 if o.get('open') else 1,action='validate')
        call('',p[1:],'Visible',False,action='set')
        profile_planes[p]=rp
        spec=o.get('plane','XY')
        normal=o['on_face']['face']['normal'][-1] if o.get('on_face') else {'XY':'Z','XZ':'Y','YZ':'X'}[spec] if isinstance(spec,str) else spec.get('normal',{'XY':'Z','XZ':'Y','YZ':'X'}[spec.get('base','XY')])
        profile_axes[p]='XYZ'.index(normal)
        # Periodic sections permit (0,0); polygon sections need a traverse point
        # on the boundary, expressed in that profile's own coordinates.
        first=o['entities'][0]
        origin=None
        if first['type']=='rect_center':
            origin=first['c'].copy()
            axes=[i for i in range(3) if i!=profile_axes[p]]
            for i,v in zip(axes,(first['w'],first['h'])):origin[i]-=v/2
        elif first['type']=='rect_2pt':origin=first['p1']
        elif first['type'] in ('line','arc'):origin=first['a']
        profile_origins[p]=array('Double',[coord(p,origin,i) for i in (0,1)] if origin is not None else [0,0])
        names[o.get('name','last')]=p;names['last']=p
        return p,rp
    for index,o in enumerate(design['ops']):
        t=o['type']; feature=None
        if t=='sketch':
            o=dict(o)
            if any(x.get('path')==o.get('name') for x in design['ops'][index+1:]):o['open']=True
            p,rp=sketch(o)
        elif t=='sheetmetal':
            a=o['app']
            if o['action']=='base_flange':
                sheet_settings=a
                for key,value in [('seSheetMetalGlobalMaterialThickness',a['thickness']/1000),('seSheetMetalGlobalBendRadius',a['bend_radius']/1000),('seSheetMetalGlobalNeutralFactor',a['k_factor'])]:
                    call('', 'doc','SetGlobalParameter',enum(key,'SheetMetalGlobalConstants'),value)
                call('model','doc.Models','AddBaseTab',names[a.get('profile','last')],{'side':[profile_planes[names[a.get('profile','last')]],profile_axes[names[a.get('profile','last')]],2]})
            else:
                edge=select(a['edges'][0]);missing={'missing':True}
                # Flange projection is relative to the selected sheet edge, not an
                # extrusion's profile-plane side. For the supported XY tab, the
                # upper X edge projects up with igLeft; reverse uses igRight.
                if a['direction'] not in ('+Z','-Z'):
                    raise ValueError('Unsupported flange direction '+a['direction'])
                flange_side=enum('igLeft' if a['direction']=='+Z' else 'igRight')
                helper('diagnostic','FlangeDiagnostic','@model',a['direction'],edge,flange_side,a['height']/1000,sheet_settings['bend_radius']/1000,sheet_settings['k_factor'],math.radians(a['angle']))
                feature=call(fresh('flange'),'model.Flanges','Add',edge,flange_side,a['height']/1000,missing,sheet_settings['bend_radius']/1000,missing,missing,missing,missing,missing,sheet_settings['k_factor'],missing,math.radians(a['angle']),enum('igFlangeFullEdge'),enum('igNone'),0.0)
        elif t=='extrude':
            p=names[o.get('profile','last')]; side=3 if o.get('direction') in ('sym','symmetric','both') or o.get('symmetric') else 1 if o.get('direction')=='-' else 2
            rp=profile_planes[p]
            side={'side':[rp,'XYZ'.index(o['axis']) if 'axis' in o else profile_axes[p],side]}
            op=o['op'];extent=o['extent'];collection='model.ExtrudedCutouts' if op=='cut' else 'model.ExtrudedProtrusions'
            if op=='new' and extent=='distance':
                call('model','doc.Models','AddFiniteExtrudedProtrusion',1,array('Profile',[p]),side,o['distance']/1000)
                feature=call(fresh('feature'),'model.ExtrudedProtrusions','Item',1)
            elif extent=='distance':feature=call(fresh('feature'),collection,'AddFinite',p,1,side,o['distance']/1000)
            elif extent=='through_all':feature=call(fresh('feature'),collection,'AddThroughAll',p,1,side)
            elif extent=='to_face':feature=call(fresh('feature'),collection,'AddFromTo',p,1,rp,select(o['to_face']))
            else:raise ValueError('extrusion extent '+extent)
        elif t=='revolve':
            p=names[o.get('profile','last')]
            # Axis belongs to this profile; SetAxisOfRevolution returns a RefAxis.
            axispoints={'X':([0,0,0],[100,0,0]),'Y':([0,0,0],[0,100,0]),'Z':([0,0,0],[0,0,100])}[o['axis']]
            line=call(fresh('axisline'),p[1:]+'.Lines2d','AddBy2Points',*ptargs(p,*axispoints))
            axis=call(fresh('axis'),p[1:],'SetAxisOfRevolution',line)
            if o['op']=='new':
                call('model','doc.Models','AddFiniteRevolvedProtrusion',1,array('Profile',[p]),axis,2,math.radians(o['angle']))
                feature=call(fresh('feature'),'model.RevolvedProtrusions','Item',1)
            else:feature=call(fresh('feature'),'model.'+('RevolvedCutouts' if o['op']=='cut' else 'RevolvedProtrusions'),'AddFinite',p,axis,1,2,math.radians(o['angle']))
        elif t=='hole':
            p,rp=sketch(dict(plane='XY',on_face=o['on_face'],entities=[dict(type='point',p=o['at'])]),hole=True)
            data=call(fresh('holedata'),'doc.HoleDataCollection','Add',enum({'simple':'igRegularHole','counterbore':'igCounterboreHole','countersink':'igCountersinkHole'}[o['hole_type']]),o['dia']/1000,o.get('cb_dia',0)/1000,o.get('cb_depth',0)/1000,o.get('cs_dia',0)/1000,math.radians(o.get('cs_angle',0)),0 if o.get('tip','flat')=='flat' else math.radians(o.get('tip_angle',118)))
            if o.get('through_all'):feature=call(fresh('hole'),'model.Holes','AddThroughAll',p,1,data)
            elif 'depth' in o:feature=call(fresh('hole'),'model.Holes','AddFinite',p,1,o['depth']/1000,data)
            else:raise ValueError('hole to-face requires Holes.AddFromTo mapping')
        elif t=='fillet':
            for g in o.get('groups',[o]):
                edges=[select(e) for e in g['edges']]
                feature=call(fresh('round'),'model.Rounds','Add',len(edges),array('Edge',edges),array('Double',[g['r']/1000]*len(edges)))
        elif t=='fillet_variable':
            edge=select(o['edge']);vertices=[]
            for end in ('r_start','r_end'):vertices.append(helper('vertex','VertexAt',edge,*[v/1000 for v in o[end]['at']]))
            feature=call(fresh('round'),'model.Rounds','AddVariable',1,array('Edge',[edge]),2,array('Vertex',vertices),array('Double',[o['r_start']['r']/1000,o['r_end']['r']/1000]))
        elif t=='chamfer':
            edges=[select(e) for e in o.get('edges',[o.get('edge')])];a=array('Edge',edges);n=len(edges);mode=o['mode']
            if mode=='distance':feature=call(fresh('chamfer'),'model.Chamfers','AddEqualSetback',n,a,o['d1']/1000)
            else:
                face=select(o['ref_face']) if o.get('ref_face') else helper('face','ChamferFace','@model',edges[0],bool(o.get('flip')))
                if o.get('ref_face') and o.get('flip'):face=helper('face','OtherFace','@model',edges[0],face)
                if mode=='two_distances':feature=call(fresh('chamfer'),'model.Chamfers','AddUnequalSetback',face,n,a,o['d1']/1000,o['d2']/1000)
                else:feature=call(fresh('chamfer'),'model.Chamfers','AddSetbackAngle',face,n,a,o['d1']/1000,math.radians(o['angle']))
        elif t=='shell':
            feature=call(fresh('thinwall'),'model.Thinwalls','Add',enum('igInside' if o.get('direction','inside')=='inside' else 'igOutside'),o['thickness']/1000,array('Face',[select(f) for f in o['remove_faces']]))
        elif t.startswith('pattern_'):
            source,kind=features[o['feature']];a=array(kind,[source]);base=plane('XY' if o.get('axis','Z')=='Z' else {'X':'YZ','Y':'XZ'}[o['axis']])
            if t=='pattern_rect':
                d1,d2=o['dir1'],o['dir2'];angle=0 if d1['axis']=='X' else math.pi/2
                feature=call(fresh('pattern'),'model.Patterns','AddByRectangular',1,a,base,d1['count'],d2['count'],d1['spacing']/1000,d2['spacing']/1000,angle,enum('sePatternFixedOffset','PatternOffsetTypeConstants'),0)
            else:
                full=abs(o['angle'])==360;spacing=math.radians(o['angle'])/(o['count'] if full else o['count']-1)
                feature=call(fresh('pattern'),'model.Patterns','AddByCircular',1,a,base,o['count'],spacing,array('Double',[0,0,0]),enum('sePatternFixedOffset','PatternOffsetTypeConstants'),enum('sePatternCurveLeftSide','PatternCurveAnchorSideConstants'),not full)
        elif t in ('sweep','loft'):
            ps=[names[n] for n in (o['profiles'] if t=='loft' else [o['profile']])];n=len(ps)
            if t=='loft':
                call('', 'helpers', 'ValidateLoftSections', array('Profile',ps), array('Object',[profile_planes[p] for p in ps]))
            tail=[n,array('Profile',ps),array('Int32',[enum('igProfileBasedCrossSection')]*n),array('Object',[profile_origins[p] if t=='loft' else array('Double',[0,0]) for p in ps]),None,enum('igLeft'),enum('igNone'),0,None,enum('igNone'),0,None]  # Origins: one (u, v) Double pair per section (Solid Edge 2026 interop: Object); SegmentMaps: none
            if t=='sweep':args=[1,array('Profile',[names[o['path']]]),array('Int32',[enum('igProfileBasedCrossSection')])]+tail
            else:args=tail+[enum('igNone'),0,enum('igNone'),0]
            call('model','doc.Models','AddSweptProtrusion' if t=='sweep' else 'AddLoftedProtrusion',*args)
            feature=call(fresh('feature'),'model.'+('SweptProtrusions' if t=='sweep' else 'LoftedProtrusions'),'Item',1)
        elif t=='app_specific':
            params=o['params']
            if o['op']=='mirror':
                fs=[features[n] for n in params['features']]
                if len({k for _,k in fs})!=1:raise ValueError('mirror needs homogeneous feature array')
                feature=call(fresh('mirror'),'model.MirrorCopies','Add',plane(params['plane']),len(fs),array(fs[0][1],[f for f,_ in fs]))
            elif o['op']=='work_plane':
                spec=params.get('plane',params.get('base','XY'))
                plane(dict(params,base=spec) if isinstance(spec,str) else dict(spec,**{k:v for k,v in params.items() if k!='plane'}))
        if feature:
            kinds={'extrude':'ExtrudedCutout' if o.get('op')=='cut' else 'ExtrudedProtrusion','revolve':'RevolvedCutout' if o.get('op')=='cut' else 'RevolvedProtrusion','hole':'Hole','fillet':'Round','fillet_variable':'Round','chamfer':'Chamfer','shell':'Thinwall','pattern_rect':'Pattern','pattern_circ':'Pattern','sweep':'SweptProtrusion','loft':'LoftedProtrusion','app_specific':'MirrorCopy','sheetmetal':'Flange'}
            features[o.get('name','last')]=(feature,kinds[t])
    return commands


def designs(spec):
    return [dict(d, why_not=reason(d), scripted=not bool(reason(d)), plan=plan(d),
                 progid='SolidEdge.AssemblyDocument' if any(o['type']=='assembly' for o in d['ops']) else 'SolidEdge.SheetMetalDocument' if any(o['type']=='sheetmetal' for o in d['ops']) else 'SolidEdge.PartDocument',
                 suffix='.asm' if any(o['type']=='assembly' for o in d['ops']) else '.psm' if any(o['type']=='sheetmetal' for o in d['ops']) else '.par') for d in iter_recipes(spec)]


def vb_literal(value):
    if value is None:return 'Nothing'
    if isinstance(value,dict):
        if 'missing' in value:return 'System.Reflection.Missing.Value'
        if 'enum' in value:return 'ApiConstant('+', '.join(map(vb_literal,value['enum']))+')'
        if 'side' in value:return 'PlaneSide('+', '.join(map(vb_literal,value['side']))+')'
        if 'coord' in value:return 'Coordinate('+', '.join(map(vb_literal,value['coord']))+')'
        if 'array' in value:return 'TypedArray('+vb_literal(value['array'])+', New Object() {'+', '.join(map(vb_literal,value['items']))+'})'
    if isinstance(value,str):return value[1:] if value.startswith('@') else '"'+value.replace('"','""')+'"'
    if isinstance(value,bool):return str(value)
    if isinstance(value,list):raise ValueError('untyped array forbidden')
    return repr(value)


def module_source(spec):
    cases=[];locals_=set();array_locals=set()
    for d in designs(spec):
        if not d['scripted']:continue
        lines=['            Case '+vb_literal(d['id'])]
        for dest,receiver,member,args,action in d['plan']:
            if dest:locals_.add(dest)
            lines.append('                stepName = '+vb_literal(receiver+'.'+member))
            def argument(value):
                if isinstance(value,dict) and 'array' in value:
                    local='array'+str(len(array_locals)+1);array_locals.add(local)
                    lines.append('                '+local+' = '+vb_literal(value))
                    return local
                return vb_literal(value)
            rendered=[argument(a) for a in args]
            target='' if receiver=='helpers' else receiver+'.'
            if action=='set':statement=target+member+' = '+vb_literal(args[0])
            elif member in ('AddSweptProtrusion','AddLoftedProtrusion'):
                statement=dest+' = TrySectionShapes('+receiver+', '+vb_literal(member)+', New Object() {'+', '.join(rendered)+'})'
            elif receiver=='model.Flanges' and member=='Add':
                statement=dest+' = InvokeFlange('+receiver+', New Object() {'+', '.join(rendered)+'})'
            else:statement=(dest+' = ' if dest else '')+target+('['+member+']' if member=='End' else member)+'('+', '.join(rendered)+')'
            lines.append('                '+statement)
            if action=='validate':lines.append('                If CInt('+dest+') <> 0 Then Throw New Exception("Profile.End returned " & CStr('+dest+'))')
        cases.extend(lines)
    raw=_VB.replace('__CASES__','\n'.join(cases)).replace('__LOCALS__',', '.join(sorted(locals_))).replace('__ARRAY_LOCALS__', ', '.join(sorted(array_locals)))
    # Every generated statement and host operation has a source label for Erl().
    numbered=[];in_cases=False
    for number,line in enumerate(raw.splitlines(),1):
        s=line.strip()
        if s.startswith('Select Case id'):in_cases=True
        if s=='End Select':in_cases=False
        if (in_cases and s and not s.startswith(('Select Case','Case ','Throw '))) or s.startswith(('stepName =','doc =','doc.ModelingMode','BlankProperties(','doc.SaveAs(','BuildDesign(','doc.Close(', 'Dim ', 'LoadTypeLibEx(', 'ImportLibrary(', 'GetWindowThreadProcessId(', 'candidate.', 'profile.Convert', 'plane.Get', 'face.Get', 'edge.Get', 'vertex.Get', 'occurrence.Relations3d.', 'result.SetValue(', 'If ', 'Return ', 'Throw New ')):
            line=str(number)+': '+line.lstrip()
        numbered.append(line)
    return '\n'.join(numbered)+'\n'


def emit(spec):
    ds=designs(spec)
    payload=json.dumps([{k:d[k] for k in ('id','scripted','why_not','progid','suffix')} for d in ds],separators=(',',':'))
    source=module_source(spec)
    diagnostic=_PS[:_PS.index('$designs =')].replace('__VB__',source)
    flange=diagnostic+'[SolidEdgeFixtureBuilder]::DiagnoseFlange($OutputFolder)\n'
    diagnostic+='[SolidEdgeFixtureBuilder]::DiagnoseLoft($OutputFolder)\n'
    return {'builders/dist/solidedge/build_solidedge.ps1':_PS.replace('__VB__',source).replace('__DESIGNS__',payload),
            'builders/dist/solidedge/diagnose_loft.ps1':diagnostic,
            'builders/dist/solidedge/diagnose_flange.ps1':flange}


_PS = r'''# Requires Windows PowerShell 5.1 (64 bit), .NET Framework 4.x, running Solid Edge.
param([string]$OutputFolder = (Join-Path ([Environment]::GetFolderPath('MyDocuments')) 'FixtureBuilder'))
$ErrorActionPreference = 'Stop'
if ($PSVersionTable.PSEdition -eq 'Core') { throw 'Use Windows PowerShell 5.1, not PowerShell Core.' }
if ([Threading.Thread]::CurrentThread.ApartmentState -ne 'STA') { throw 'Start powershell.exe -STA.' }
$source = @'
__VB__
'@
Add-Type -TypeDefinition $source -Language VisualBasic -ReferencedAssemblies 'System.dll','System.Core.dll','Microsoft.VisualBasic.dll','System.Web.Extensions.dll'
$designs = @'
__DESIGNS__
'@
[SolidEdgeFixtureBuilder]::Run($OutputFolder, $designs)
Add-Type -AssemblyName System.IO.Compression.FileSystem
$run = [SolidEdgeFixtureBuilder]::RunFolder
[IO.Compression.ZipFile]::CreateFromDirectory($run, ($run + '.zip'), [IO.Compression.CompressionLevel]::Optimal, $true)
Write-Output ($run + '.zip')
'''

_VB = r'''Option Explicit On
Option Strict Off
Imports System
Imports System.IO
Imports Microsoft.VisualBasic
Imports System.Collections.Generic
Imports System.Web.Script.Serialization

Public Module SolidEdgeFixtureBuilder
    Public RunFolder As String
    Private stepName As String
    <System.Runtime.InteropServices.DllImport("oleaut32.dll", CharSet:=System.Runtime.InteropServices.CharSet.Unicode, PreserveSig:=False)>
    Private Sub LoadTypeLibEx(ByVal filename As String, ByVal kind As Integer, ByRef library As System.Runtime.InteropServices.ComTypes.ITypeLib)
    End Sub
    Private programFolder As String
    Private apiTypes As New Dictionary(Of String, Type)()
    Private Sub ImportLibrary(ByVal filename As String)
        Try
        Dim library As System.Runtime.InteropServices.ComTypes.ITypeLib = Nothing
        LoadTypeLibEx(filename, 2, library)
        Dim assembly As System.Reflection.Assembly = InteropSink.ConvertLibrary(library)
        For Each loaded As System.Reflection.Assembly In InteropSink.Cache.Values
            For Each item As Type In loaded.GetTypes()
                If Not apiTypes.ContainsKey(item.Name) Then apiTypes.Add(item.Name, item)
            Next
        Next
        Catch ex As Exception
            If Not ex.Data.Contains("FixtureLine") Then ex.Data("FixtureLine") = Erl()
            Throw
        End Try
    End Sub
    Private Sub InitializeInterop(ByVal app As Object)
        Try
        If programFolder IsNot Nothing Then Return
        Dim processId As Integer = CInt(app.ProcessID)
        If processId = 0 Then Throw New Exception("Cannot find running Solid Edge process")
        Dim folder As String = Path.GetDirectoryName(System.Diagnostics.Process.GetProcessById(processId).MainModule.FileName)
        ImportLibrary(Path.Combine(folder, "Part.tlb"))
        ImportLibrary(Path.Combine(folder, "constant.tlb"))
        programFolder = folder
        Catch ex As Exception
            If Not ex.Data.Contains("FixtureLine") Then ex.Data("FixtureLine") = Erl()
            Throw
        End Try
    End Sub
    Private Function ApiType(ByVal name As String) As Type
        Try
        If apiTypes.ContainsKey(name) Then Return apiTypes(name)
        ' Additional Solid Edge libraries are discovered under this running install.
        For Each filename As String In Directory.GetFiles(programFolder, "*.tlb")
            ImportLibrary(filename)
            If apiTypes.ContainsKey(name) Then Return apiTypes(name)
        Next
        Throw New Exception("Installed type libraries have no type " & name)
        Catch ex As Exception
            If Not ex.Data.Contains("FixtureLine") Then ex.Data("FixtureLine") = Erl()
            Throw
        End Try
    End Function
    Private Function ApiConstant(ByVal group As String, ByVal name As String) As Object
        Try
        Return [Enum].Parse(ApiType(group), name, False)
        Catch ex As Exception
            If Not ex.Data.Contains("FixtureLine") Then ex.Data("FixtureLine") = Erl()
            Throw
        End Try
    End Function
    Private Function TypedArray(ByVal name As String, ByVal items As Object()) As Array
        Try
        Dim element As Type
        Select Case name
            Case "Double" : element = GetType(Double)
            Case "Int32" : element = GetType(Integer)
            Case "Object" : element = GetType(Object)
            Case Else : element = ApiType(name)
        End Select
        If element IsNot GetType(Object) AndAlso Not element.IsInterface AndAlso Not element.IsPrimitive AndAlso Not element.IsEnum Then Throw New Exception("Expected an interface, numeric or Object array: " & name)
        Dim result As Array = Array.CreateInstance(element, items.Length)
        For i As Integer = 0 To items.Length - 1
            result.SetValue(If(element Is GetType(Integer), CType(Convert.ToInt32(items(i)), Object), items(i)), i)
        Next
        Return result
        Catch ex As Exception
            If Not ex.Data.Contains("FixtureLine") Then ex.Data("FixtureLine") = Erl()
            Throw
        End Try
    End Function
    Private Sub LogMessage(ByVal message As String)
        Console.WriteLine(message)
        File.AppendAllText(Path.Combine(RunFolder, "FixtureBuilder.log"), message & Environment.NewLine)
    End Sub
    Private Function DispatchError(ByVal ex As Exception) As Boolean
        While ex.InnerException IsNot Nothing
            ex = ex.InnerException
        End While
        Return ex.HResult = -2147352571 OrElse ex.HResult = -2147024809
    End Function
    Private Sub LogDispatchFailure(ByVal ex As Exception, ByVal operation As String)
        If Not DispatchError(ex) Then Return
        Try
            Dim parts As String() = operation.Split("."c)
            Dim owner As Type = ApiType(parts(parts.Length - 2))
            For Each method As System.Reflection.MethodInfo In owner.GetMethods()
                If method.Name <> parts(parts.Length - 1) Then Continue For
                Dim parameters As New List(Of String)()
                For Each parameter As System.Reflection.ParameterInfo In method.GetParameters()
                    parameters.Add(parameter.Name & ":" & parameter.ParameterType.ToString() & If(parameter.IsOptional, " optional", ""))
                Next
                LogMessage(operation & " installed signature: (" & String.Join(", ", parameters.ToArray()) & ")")
            Next
        Catch diagnostic As Exception
            LogMessage(operation & " signature diagnostic failed: " & SafeError(diagnostic))
        End Try
    End Sub
    Private Function ArrayShape(ByVal source As Array, ByVal kind As Integer, ByVal values As Boolean) As Array
        Dim items(source.Length - 1) As Object
        source.CopyTo(items, 0)
        If values AndAlso kind = 2 Then
            For i As Integer = 0 To items.Length - 1
                items(i) = [Enum].ToObject(ApiType("FeaturePropertyConstants"), Convert.ToInt32(items(i)))
            Next
        End If
        Return TypedArray(If(values, If(kind = 0, "Int32", If(kind = 1, "Object", "FeaturePropertyConstants")), If(kind = 0, "Profile", "Object")), items)
    End Function
    Private Function InvokeModels(ByVal models As Object, ByVal member As String, ByVal args As Object()) As Object
        ' Invoke the imported signature directly so Object parameters retain their VARIANT shape.
        Dim method As System.Reflection.MethodInfo = ApiType("Models").GetMethod(member)
        Dim parameters As System.Reflection.ParameterInfo() = method.GetParameters()
        Dim actual(parameters.Length - 1) As Object
        For i As Integer = 0 To actual.Length - 1
            actual(i) = If(i < args.Length, args(Math.Min(i, args.Length - 1)), System.Reflection.Missing.Value)
        Next
        Return method.Invoke(models, actual)
    End Function
    Private Function TrySectionShapes(ByVal models As Object, ByVal member As String, ByVal original As Object()) As Object
        Dim section As Integer = If(member = "AddSweptProtrusion", 4, 1)
        Dim origin As Integer = section + 2
        Dim lastFailure As Exception = Nothing
        Dim signatureLogged As Boolean = False
        LogMessage(member & " shapes: profiles 0=Profile[] 1=Object[]; types 0=Int32[] 1=Object[] of Int32 2=FeaturePropertyConstants[]; origins 0=Object[] of Double[2] 1=Double[n,2] 2=Nothing; maps 0=Nothing 1=empty Object[]")
        For profileKind As Integer = 0 To 1
        For typeKind As Integer = 0 To 2
        For originKind As Integer = 0 To 2
        For mapKind As Integer = 0 To 1
        For traceProfileKind As Integer = 0 To If(section = 4, 1, 0)
        For traceTypeKind As Integer = 0 To If(section = 4, 2, 0)
            Dim args As Object() = DirectCast(original.Clone(), Object())
            args(section) = ArrayShape(DirectCast(original(section), Array), profileKind, False)
            args(section + 1) = ArrayShape(DirectCast(original(section + 1), Array), typeKind, True)
            If section = 4 Then
                args(1) = ArrayShape(DirectCast(original(1), Array), traceProfileKind, False)
                args(2) = ArrayShape(DirectCast(original(2), Array), traceTypeKind, True)
            End If
            If originKind = 1 Then
                Dim pairs As Array = DirectCast(original(origin), Array)
                Dim matrix(pairs.Length - 1, 1) As Double
                For i As Integer = 0 To pairs.Length - 1
                    Dim pair As Array = DirectCast(pairs.GetValue(i), Array)
                    matrix(i, 0) = CDbl(pair.GetValue(0))
                    matrix(i, 1) = CDbl(pair.GetValue(1))
                Next
                args(origin) = matrix
            ElseIf originKind = 2 Then
                args(origin) = Nothing
            End If
            args(origin + 1) = If(mapKind = 0, Nothing, New Object() {})
            Dim shape As String = "profiles=" & profileKind & " types=" & typeKind & " origins=" & originKind & " maps=" & mapKind & " traceProfiles=" & traceProfileKind & " traceTypes=" & traceTypeKind
            Try
                Dim result As Object = InvokeModels(models, member, args)
                If result Is Nothing Then Throw New Exception(member & " returned Nothing")
                LogMessage(stepName & " accepted " & shape)
                Return result
            Catch ex As Exception
                If Not DispatchError(ex) Then Throw
                If Not signatureLogged Then
                    LogDispatchFailure(ex, "Models." & member)
                    signatureLogged = True
                End If
                LogMessage(stepName & " rejected " & shape & ": " & SafeError(ex))
                lastFailure = ex
            End Try
        Next
        Next
        Next
        Next
        Next
        Next
        Throw New Exception(member & " exhausted argument shapes", lastFailure)
    End Function
    Public Sub DiagnoseLoft(ByVal output As String)
        Dim app As Object = System.Runtime.InteropServices.Marshal.GetActiveObject("SolidEdge.Application")
        Directory.CreateDirectory(output)
        RunFolder = output
        Dim doc As Object = Nothing
        Dim alerts As Boolean = CBool(app.DisplayAlerts)
        Try
            app.DisplayAlerts = False
            doc = app.Documents.Add("SolidEdge.PartDocument")
            doc.ModelingMode = 2
            InitializeInterop(app)
            Dim first As Object = BasePlane(doc, "XY")
            Dim second As Object = doc.RefPlanes.AddParallelByDistance(first, 0.02, ApiConstant("ReferenceElementConstants", "igNormalSide"))
            Dim profiles As New List(Of Object)()
            For Each plane As Object In New Object() {first, second}
                Dim profile As Object = doc.ProfileSets.Add().Profiles.Add(plane)
                profile.Circles2d.AddByCenterRadius(0.0, 0.0, 0.005)
                If CInt(profile.End(1)) <> 0 Then Throw New Exception("Diagnostic circle validation failed")
                profiles.Add(profile)
            Next
            stepName = "diagnose Models.AddLoftedProtrusion"
            Dim none As Object = ApiConstant("FeaturePropertyConstants", "igNone")
            Dim kinds As Array = TypedArray("Int32", New Object() {ApiConstant("FeaturePropertyConstants", "igProfileBasedCrossSection"), ApiConstant("FeaturePropertyConstants", "igProfileBasedCrossSection")})
            Dim origins As Object() = {New Double() {0, 0}, New Double() {0, 0}}
            Dim result As Object = TrySectionShapes(doc.Models, "AddLoftedProtrusion", New Object() {2, TypedArray("Profile", profiles.ToArray()), kinds, origins, Nothing, ApiConstant("FeaturePropertyConstants", "igLeft"), none, 0.0, Nothing, none, 0.0, Nothing, none, 0.0, none, 0.0})
            CheckFeature(doc, result, 0, "add", "diagnose Models.AddLoftedProtrusion", True)
            LogMessage("Diagnostic loft succeeded; volume=" & CStr(result.Body.Volume))
        Finally
            Try
                If doc IsNot Nothing Then doc.Close(False, System.Reflection.Missing.Value, False)
            Finally
                app.DisplayAlerts = alerts
            End Try
        End Try
    End Sub

    Private Function DiagnosticBaseTab(ByVal app As Object, ByRef doc As Object) As Object
        doc = app.Documents.Add("SolidEdge.SheetMetalDocument")
        doc.ModelingMode = 2
        doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
        doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
        doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
        Dim plane As Object = BasePlane(doc, "XY")
        Dim profile As Object = doc.ProfileSets.Add().Profiles.Add(plane)
        Dim points As Double(,) = {{0, 0}, {0.1, 0}, {0.1, 0.06}, {0, 0.06}}
        For i As Integer = 0 To 3
            Dim j As Integer = (i + 1) Mod 4
            profile.Lines2d.AddBy2Points(Coordinate(profile, points(i, 0), points(i, 1), 0, 0), Coordinate(profile, points(i, 0), points(i, 1), 0, 1), Coordinate(profile, points(j, 0), points(j, 1), 0, 0), Coordinate(profile, points(j, 0), points(j, 1), 0, 1))
        Next
        ' Join the corners like the builder's own profiles (line end = 1 to the next line's start = 0).
        For i As Integer = 1 To 4
            profile.Relations2d.AddKeypoint(profile.Lines2d.Item(i), 1, profile.Lines2d.Item((i Mod 4) + 1), 0)
        Next
        If CInt(profile.End(1)) <> 0 Then Throw New Exception("Diagnostic tab profile invalid")
        Dim model As Object = doc.Models.AddBaseTab(profile, PlaneSide(plane, 2, 2))
        CheckFeature(doc, model, 0, "add", "diagnostic base tab", True)
        Return model
    End Function
    Private Sub DiagnosticReadings(ByVal doc As Object, ByVal model As Object, ByVal flange As Object, ByVal phase As String)
        Try
            LogMessage(phase & " Models.Item(1).Body.Volume=" & CStr(doc.Models.Item(1).Body.Volume))
        Catch ex As Exception
            LogMessage(phase & " Models.Item(1).Body.Volume unavailable: " & SafeError(ex))
        End Try
        Try
            LogMessage(phase & " model.Body.Volume=" & CStr(model.Body.Volume))
        Catch ex As Exception
            LogMessage(phase & " model.Body.Volume unavailable: " & SafeError(ex))
        End Try
        Try
            LogMessage(phase & " returned.Body.Volume=" & CStr(flange.Body.Volume))
        Catch ex As Exception
            LogMessage(phase & " returned.Body.Volume unavailable: " & SafeError(ex))
        End Try
        Try
            Dim x1, y1, z1, x2, y2, z2 As Double
            flange.Range(x1, y1, z1, x2, y2, z2)
            LogMessage(phase & " returned.Range(m)=" & String.Join(",", New String() {CStr(x1), CStr(y1), CStr(z1), CStr(x2), CStr(y2), CStr(z2)}))
        Catch ex As Exception
            LogMessage(phase & " returned.Range unavailable: " & SafeError(ex))
        End Try
    End Sub
    Private Function DiagnosticArguments(ByVal method As System.Reflection.MethodInfo, ByVal edge As Object, ByVal face As Object, ByVal matchPlane As Object, ByVal side As String, ByVal thickness As String) As Object()
        Dim parameters As System.Reflection.ParameterInfo() = method.GetParameters()
        Dim args(parameters.Length - 1) As Object
        For i As Integer = 0 To parameters.Length - 1
            Dim p As System.Reflection.ParameterInfo = parameters(i)
            Dim key As String = p.Name.ToLowerInvariant()
            Dim v As Object = System.Reflection.Missing.Value
            Select Case key
                Case "plocatededge", "locatededge", "edge", "pedges", "edgearray" : v = edge
                Case "prefface", "referenceface", "matchface" : v = If(key = "matchface", matchPlane, face)
                Case "flangeside" : v = ApiConstant("FeaturePropertyConstants", side)
                Case "flangelength" : v = 0.02
                Case "thicknessside"
                    If thickness <> "missing" Then v = ApiConstant("FeaturePropertyConstants", thickness)
                Case "insideradius" : v = 0.001
                Case "neutralfactor" : v = 0.44
                Case "bendangle" : v = Math.PI / 2
                Case "flangetype" : v = ApiConstant("FeaturePropertyConstants", If(method.Name = "AddByMatchFace", "igFlangeMatchFace", "igFlangeFullEdge"))
                Case "offsettype", "matchfaceoffsettype" : v = ApiConstant("FeaturePropertyConstants", "igNone")
                Case "offsetvalue", "matchfaceoffsetvalue" : v = 0.0
                Case Else
                    If Not p.IsOptional Then
                        ' Deliberately log unmatched required inputs rather than inventing geometry.
                        LogMessage("UNBOUND required " & p.Name & ":" & p.ParameterType.ToString() & " supplied Nothing")
                        v = Nothing
                    End If
            End Select
            args(i) = v
            Dim rendered As String = If(v Is System.Reflection.Missing.Value, "Missing", If(v Is Nothing, "Nothing", If(System.Runtime.InteropServices.Marshal.IsComObject(v), "COM geometry", Convert.ToString(v, Globalization.CultureInfo.InvariantCulture))))
            LogMessage("  " & p.Name & "=" & rendered)
        Next
        Return BindFlangeArguments(method, args)
    End Function
    Private Function BindFlangeArguments(ByVal method As System.Reflection.MethodInfo, ByVal values As Object()) As Object()
        Dim parameters As System.Reflection.ParameterInfo() = method.GetParameters()
        If values.Length <> parameters.Length Then Throw New Exception("Flange argument count differs from installed signature")
        Dim args(parameters.Length - 1) As Object
        For i As Integer = 0 To parameters.Length - 1
            Dim p As System.Reflection.ParameterInfo = parameters(i)
            Dim v As Object = values(i)
            Dim target As Type = p.ParameterType
            If target.IsByRef Then target = target.GetElementType()
            If v IsNot Nothing AndAlso v IsNot System.Reflection.Missing.Value AndAlso target.IsEnum Then v = [Enum].ToObject(target, Convert.ToInt32(v))
            args(i) = v
        Next
        Return args
    End Function
    Private Function InvokeFlange(ByVal flanges As Object, ByVal values As Object()) As Object
        Dim method As System.Reflection.MethodInfo = ApiType("Flanges").GetMethod("Add")
        Return method.Invoke(flanges, BindFlangeArguments(method, values))
    End Function
    Public Sub DiagnoseFlange(ByVal output As String)
        Directory.CreateDirectory(output)
        RunFolder = output
        Dim app As Object = System.Runtime.InteropServices.Marshal.GetActiveObject("SolidEdge.Application")
        InitializeInterop(app)
        Dim alerts As Boolean = CBool(app.DisplayAlerts)
        Dim methods As New List(Of System.Reflection.MethodInfo)()
        Try
            app.DisplayAlerts = False
            LogMessage("BEGIN flange diagnostic; volumes m^3; endpoints and ranges m; fresh document per attempt")
            ' Inventory first, including all creation members on Flanges and any flange member on Models.
            For Each owner As String In New String() {"Flanges", "Models", "EdgebarFeatures"}
                Try
                    Dim found As Integer = 0
                    For Each method As System.Reflection.MethodInfo In ApiType(owner).GetMethods()
                        If method.Name.IndexOf("Flange", StringComparison.OrdinalIgnoreCase) < 0 AndAlso Not (owner = "Flanges" AndAlso method.Name.StartsWith("Add")) Then Continue For
                        found += 1
                        Dim parameters As New List(Of String)()
                        For Each p As System.Reflection.ParameterInfo In method.GetParameters()
                            parameters.Add(p.Name & ":" & p.ParameterType.ToString() & If(p.IsOptional, " optional", " required"))
                        Next
                        LogMessage("INSTALLED " & owner & "." & method.Name & "(" & String.Join(", ", parameters.ToArray()) & ") -> " & method.ReturnType.ToString())
                        If method.Name.StartsWith("Add") Then methods.Add(method)
                    Next
                    LogMessage(owner & " matching methods=" & CStr(found))
                Catch ex As Exception
                    LogMessage(owner & " inventory unavailable: " & SafeError(ex))
                End Try
            Next
            ' Eight straight perimeter edges: four at z=.002 and four at z=0.
            Dim corners As Double(,) = {{0, 0}, {0.1, 0}, {0.1, 0.06}, {0, 0.06}}
            Dim attempt As Integer = 0
            For Each method As System.Reflection.MethodInfo In methods
            For Each z As Double In New Double() {0.002, 0.0}
            For edgeIndex As Integer = 0 To 3
            For Each side As String In New String() {"igLeft", "igRight"}
            For Each thickness As String In New String() {"igLeft", "igRight", "missing"}
            For Each recompute As Boolean In New Boolean() {False, True}
                attempt += 1
                Dim doc As Object = Nothing, model As Object = Nothing, flange As Object = Nothing
                Dim label As String = "case=" & CStr(attempt) & " " & method.DeclaringType.Name & "." & method.Name & " edge=" & CStr(edgeIndex) & " z=" & CStr(z) & " side=" & side & " thickness=" & thickness & " recompute=" & CStr(recompute)
                LogMessage(label)
                Try
                    model = DiagnosticBaseTab(app, doc)
                    DiagnosticReadings(doc, model, Nothing, "before")
                    Dim j As Integer = (edgeIndex + 1) Mod 4
                    Dim x As Double = (corners(edgeIndex, 0) + corners(j, 0)) / 2
                    Dim y As Double = (corners(edgeIndex, 1) + corners(j, 1)) / 2
                    Dim edge As Object = EdgeAt(model, x, y, z, If(edgeIndex Mod 2 = 0, 0, 1))
                    Dim a(2), b(2) As Double
                    edge.StartVertex.GetPointData(a)
                    edge.EndVertex.GetPointData(b)
                    LogMessage("selected endpoints(m)=" & String.Join(",", Array.ConvertAll(a, Function(v) CStr(v))) & " -> " & String.Join(",", Array.ConvertAll(b, Function(v) CStr(v))))
                    Dim face As Object = FaceAt(model, x, y, z, 0, 0, If(z > 0, 1, -1))
                    Dim matchPlane As Object = Nothing
                    If method.Name = "AddByMatchFace" Then
                        Dim axis As Integer = If(edgeIndex Mod 2 = 0, 1, 0)
                        Dim base As Object = BasePlane(doc, If(axis = 1, "XZ", "YZ"))
                        Dim location As Double = If(axis = 1, y, x)
                        Dim sign As Integer = If(edgeIndex = 0 OrElse edgeIndex = 3, -1, 1)
                        Dim offset As Double = location + sign * 0.02
                        matchPlane = doc.RefPlanes.AddParallelByDistance(base, Math.Abs(offset), PlaneSide(base, axis, If(offset >= 0, 2, 1)))
                        LogMessage("MatchFace reference plane offset(m)=" & CStr(offset))
                    End If
                    Dim owner As Object = Nothing
                    Select Case method.DeclaringType.Name
                        Case "Flanges" : owner = model.Flanges
                        Case "Models" : owner = doc.Models
                        Case "EdgebarFeatures"
                            Try
                                owner = model.EdgebarFeatures
                            Catch ex As Exception
                                owner = doc.EdgebarFeatures
                            End Try
                        Case Else : Throw New Exception("Unsupported declaring interface " & method.DeclaringType.Name)
                    End Select
                    Dim args As Object() = DiagnosticArguments(method, edge, face, matchPlane, side, thickness)
                    Try
                        flange = method.Invoke(owner, args)
                        LogMessage("creation returned " & If(flange Is Nothing, "Nothing", "object"))
                    Catch ex As Exception
                        LogMessage("creation failed: " & SafeError(ex))
                    End Try
                    If recompute Then
                        Try
                            doc.Recompute()
                            LogMessage("Recompute completed")
                        Catch ex As Exception
                            LogMessage("Recompute unavailable: " & SafeError(ex))
                        End Try
                    End If
                    DiagnosticReadings(doc, model, flange, "after")
                Catch ex As Exception
                    LogMessage(label & " failed: " & SafeError(ex))
                Finally
                    If doc IsNot Nothing Then
                        Try
                            doc.Close(False, System.Reflection.Missing.Value, False)
                        Catch ex As Exception
                            LogMessage("close failed: " & SafeError(ex))
                        End Try
                    End If
                End Try
            Next
            Next
            Next
            Next
            Next
            Next
            LogMessage("END flange diagnostic; attempts=" & CStr(attempt))
        Finally
            app.DisplayAlerts = alerts
        End Try
    End Sub

    Private Sub ValidateLoftSections(ByVal profiles As Array, ByVal planes As Array)
        For i As Integer = 0 To planes.Length - 1
            Dim normal(2), root(2) As Double
            Dim plane As Object = planes.GetValue(i)
            plane.GetNormal(normal)
            plane.GetRootPoint(root)
            LogMessage("Loft section " & CStr(i) & " root(m)=" & String.Join(",", Array.ConvertAll(root, Function(v) CStr(v))) & " normal=" & String.Join(",", Array.ConvertAll(normal, Function(v) CStr(v))))
            For j As Integer = 0 To i - 1
                Dim otherNormal(2), otherRoot(2) As Double
                Dim other As Object = planes.GetValue(j)
                other.GetNormal(otherNormal)
                other.GetRootPoint(otherRoot)
                Dim dot As Double = 0, distance As Double = 0
                For k As Integer = 0 To 2
                    dot += normal(k) * otherNormal(k)
                    distance += normal(k) * (root(k) - otherRoot(k))
                Next
                If Math.Abs(dot) > 0.999999 AndAlso Math.Abs(distance) < 0.0000001 Then Throw New Exception("Coincident loft section planes")
            Next
        Next
    End Sub

    Private Function BodyVolume(ByVal doc As Object) As Double
        Dim total As Double = 0
        For i As Integer = 1 To doc.Models.Count
            Dim volume As Double = CDbl(doc.Models.Item(i).Body.Volume)
            If Double.IsNaN(volume) OrElse Double.IsInfinity(volume) OrElse volume <= 0 Then Throw New Exception("Invalid body volume")
            total += volume
        Next
        Return total
    End Function
    Private Sub CheckFeature(ByVal doc As Object, ByVal feature As Object, ByVal before As Double, ByVal effect As String, ByVal label As String, ByVal isModel As Boolean)
        ' Real Solid Edge 2026: reading Status (or a Model's Features) on a good feature can raise E_FAIL, and
        ' Status codes vary by feature type. The volume change is the dependable signal: a feature that leaves
        ' the body unchanged (or an additive one that does not add) is a silent failure.
        If feature Is Nothing Then Throw New Exception(label & ": returned no feature")
        Dim after As Double = BodyVolume(doc)
        Dim tolerance As Double = Math.Max(0.000000000000001, Math.Abs(before) * 0.000000001)
        If Math.Abs(after - before) <= tolerance OrElse (effect = "add" AndAlso after <= before + tolerance) Then Throw New Exception(label & ": feature changed nothing or did not add material; volume before=" & CStr(before) & " after=" & CStr(after) & " m^3")
        If label = "model.Flanges.Add" Then
            Dim low(2), high(2) As Double
            doc.Models.Item(1).Body.GetRange(low, high)
            If (flangeDirection = "+Z" AndAlso high(2) <= flangeBeforeHigh(2) + 0.0000001) OrElse (flangeDirection = "-Z" AndAlso low(2) >= flangeBeforeLow(2) - 0.0000001) Then Throw New Exception(label & ": flange did not grow in requested direction " & flangeDirection)
        End If
    End Sub
    Private flangeBeforeLow(2), flangeBeforeHigh(2) As Double
    Private flangeDirection As String
    Private Function FlangeDiagnostic(ByVal model As Object, ByVal direction As String, ByVal edge As Object, ByVal side As Object, ByVal height As Double, ByVal radius As Double, ByVal neutral As Double, ByVal angle As Double) As Object
        Dim start(2), finish(2) As Double
        flangeDirection = direction
        model.Body.GetRange(flangeBeforeLow, flangeBeforeHigh)
        edge.StartVertex.GetPointData(start)
        edge.EndVertex.GetPointData(finish)
        flangeDiagnosticText = "Flanges.Add endpoints(m)=(" & String.Join(",", Array.ConvertAll(Of Double, String)(start, Function(v As Double) v.ToString("R", Globalization.CultureInfo.InvariantCulture))) & ") -> (" & String.Join(",", Array.ConvertAll(Of Double, String)(finish, Function(v As Double) v.ToString("R", Globalization.CultureInfo.InvariantCulture))) & "); args=[pLocatedEdge=chosen edge, FlangeSide=" & CStr(side) & ", FlangeLength(m)=" & CStr(height) & ", ThicknessSide=Missing, InsideRadius(m)=" & CStr(radius) & ", DimSide=Missing, BRType=Missing, BRWidth=Missing, BRLength=Missing, CRType=Missing, NeutralFactor=" & CStr(neutral) & ", BnParamType=Missing, BendAngle(rad)=" & CStr(angle) & ", FlangeType=igFlangeFullEdge, OffsetType=igNone, OffsetValue=0]"
        Dim method As System.Reflection.MethodInfo = ApiType("Flanges").GetMethod("Add")
        If method Is Nothing Then Throw New Exception("Installed Flanges.Add signature missing")
        Dim parameters As System.Reflection.ParameterInfo() = method.GetParameters()
        Dim expected As String() = {"pLocatedEdge", "FlangeSide", "FlangeLength", "ThicknessSide", "InsideRadius", "DimSide", "BRType", "BRWidth", "BRLength", "CRType", "NeutralFactor", "BnParamType", "BendAngle", "FlangeType", "OffsetType", "OffsetValue"}
        If parameters.Length < expected.Length Then Throw New Exception("Installed Flanges.Add signature too short")
        For i As Integer = 0 To expected.Length - 1
            If parameters(i).Name <> expected(i) Then Throw New Exception("Installed Flanges.Add parameter " & CStr(i + 1) & " is " & parameters(i).Name & "; expected " & expected(i))
        Next
        If parameters(1).ParameterType.Name <> "FeaturePropertyConstants" OrElse parameters(2).ParameterType IsNot GetType(Double) Then Throw New Exception("Installed Flanges.Add side/length types differ from audited signature")
        If height <= 0 Then Throw New Exception("FlangeLength must be positive metres")
        Return Nothing
    End Function
    Private Function PlaneSide(ByVal plane As Object, ByVal axis As Integer, ByVal side As Integer) As Integer
        Try
        If side = 3 Then Return side
        Dim normal(2) As Double
        plane.GetNormal(normal)
        If Math.Abs(normal(axis)) < 0.999999 Then Throw New Exception("Extrusion/offset axis is not normal to sketch plane")
        Return If(normal(axis) < 0, 3-side, side)
        Catch ex As Exception
            If Not ex.Data.Contains("FixtureLine") Then ex.Data("FixtureLine") = Erl()
            Throw
        End Try
    End Function
    Private Function Coordinate(ByVal profile As Object, ByVal x As Double, ByVal y As Double, ByVal z As Double, ByVal index As Integer) As Double
        Try
        Dim u, v As Double
        profile.Convert3DCoordinate(x, y, z, u, v)
        Return If(index = 0, u, v)
        Catch ex As Exception
            If Not ex.Data.Contains("FixtureLine") Then ex.Data("FixtureLine") = Erl()
            Throw
        End Try
    End Function
    Private Function BasePlane(ByVal doc As Object, ByVal name As String) As Object
        Try
        ' Identify defaults by measured normals, independent of template plane order.
        Dim axis As Integer = If(name = "XY", 2, If(name = "XZ", 1, 0))
        Dim matches As New List(Of Object)()
        For i As Integer = 1 To doc.RefPlanes.Count
            Dim candidate As Object = doc.RefPlanes.Item(i)
            Dim normal(2), root(2) As Double
            candidate.GetNormal(normal)
            candidate.GetRootPoint(root)
            If Math.Abs(normal(axis)) > 0.999999 AndAlso Math.Abs(root(axis)) < 0.0000001 Then matches.Add(candidate)
        Next
        If matches.Count <> 1 Then Throw New Exception("Expected one origin reference plane " & name & "; found " & matches.Count)
        Return matches(0)
        Catch ex As Exception
            If Not ex.Data.Contains("FixtureLine") Then ex.Data("FixtureLine") = Erl()
            Throw
        End Try
    End Function
    Private Function Unique(ByVal matches As List(Of Object), ByVal label As String) As Object
        Try
        If matches.Count <> 1 Then Throw New Exception(label & " selector expected one match; found " & matches.Count)
        Return matches(0)
        Catch ex As Exception
            If Not ex.Data.Contains("FixtureLine") Then ex.Data("FixtureLine") = Erl()
            Throw
        End Try
    End Function
    Private Function FaceAt(ByVal model As Object, ByVal x As Double, ByVal y As Double, ByVal z As Double, ByVal nx As Double, ByVal ny As Double, ByVal nz As Double) As Object
        Try
        Dim matches As New List(Of Object)()
        Dim faces As Object = model.Body.Faces(ApiConstant("FeatureTopologyQueryTypeConstants", "igQueryAll"))
        For i As Integer = 1 To faces.Count
            Dim face As Object = faces.Item(i)
            Dim low(2), high(2) As Double
            Dim points() As Double = {x, y, z}
            face.GetRange(low, high)
            Dim inside As Boolean = True
            For k As Integer = 0 To 2
                If points(k) < low(k) - 0.0000001 OrElse points(k) > high(k) + 0.0000001 Then inside = False
            Next
            If inside Then
                Dim guess(1), deviations(0), parameters(1), normal(2), evaluated(2) As Double
                deviations(0) = 0.0000001
                Dim flags(0) As Integer
                Dim onFace(0) As Boolean
                face.GetParamAtPoint(1, points, guess, deviations, parameters, flags)
                face.GetNormal(1, parameters, normal)
                face.GetPointAtParam(1, parameters, evaluated)
                face.GetParamOnFace(1, parameters, onFace)
                Dim distance As Double = Math.Sqrt((evaluated(0)-x)^2 + (evaluated(1)-y)^2 + (evaluated(2)-z)^2)
                If onFace(0) AndAlso flags(0) = 0 AndAlso distance < 0.0000001 AndAlso normal(0) * nx + normal(1) * ny + normal(2) * nz > 0.999999 Then matches.Add(face)
            End If
        Next
        Return Unique(matches, "face")
        Catch ex As Exception
            If Not ex.Data.Contains("FixtureLine") Then ex.Data("FixtureLine") = Erl()
            Throw
        End Try
    End Function
    Private Function EdgeAt(ByVal model As Object, ByVal x As Double, ByVal y As Double, ByVal z As Double, ByVal axis As Integer) As Object
        Try
        Dim matches As New List(Of Object)()
        Dim edges As Object = model.Body.Edges(ApiConstant("FeatureTopologyQueryTypeConstants", "igQueryAll"))
        For i As Integer = 1 To edges.Count
            Dim edge As Object = edges.Item(i)
            Dim low(2), high(2) As Double
            Dim point() As Double = {x, y, z}
            edge.GetRange(low, high)
            Dim fits As Boolean = high(axis) - low(axis) > 0.0000001
            For k As Integer = 0 To 2
                If point(k) < low(k) - 0.0000001 OrElse point(k) > high(k) + 0.0000001 Then fits = False
                If k <> axis AndAlso high(k) - low(k) > 0.0000001 Then fits = False
            Next
            If fits Then matches.Add(edge)
        Next
        Return Unique(matches, "straight edge")
        Catch ex As Exception
            If Not ex.Data.Contains("FixtureLine") Then ex.Data("FixtureLine") = Erl()
            Throw
        End Try
    End Function
    Private Function VertexAt(ByVal edge As Object, ByVal x As Double, ByVal y As Double, ByVal z As Double) As Object
        Try
        Dim matches As New List(Of Object)()
        For Each vertex As Object In New Object() {edge.StartVertex, edge.EndVertex}
            Dim p(2) As Double
            vertex.GetPointData(p)
            If Math.Abs(p(0)-x) + Math.Abs(p(1)-y) + Math.Abs(p(2)-z) < 0.0000001 Then matches.Add(vertex)
        Next
        Return Unique(matches, "vertex")
        Catch ex As Exception
            If Not ex.Data.Contains("FixtureLine") Then ex.Data("FixtureLine") = Erl()
            Throw
        End Try
    End Function
    Private Function AdjacentFaces(ByVal model As Object, ByVal edge As Object) As List(Of Object)
        Dim matches As New List(Of Object)()
        Dim faces As Object = model.Body.Faces(ApiConstant("FeatureTopologyQueryTypeConstants", "igQueryAll"))
        For i As Integer = 1 To faces.Count
            Dim face As Object = faces.Item(i)
            Dim edges As Object = face.Edges
            For j As Integer = 1 To edges.Count
                If CStr(edges.Item(j).ID) = CStr(edge.ID) Then
                    matches.Add(face)
                    Exit For
                End If
            Next
        Next
        Return matches
    End Function

    Private Function ChamferFace(ByVal model As Object, ByVal edge As Object, ByVal flip As Boolean) As Object
        Try
        ' Canonical order by world-space bounds, rather than transient face indices.
        Dim faces As List(Of Object) = AdjacentFaces(model, edge)
        If faces.Count <> 2 Then Throw New Exception("Chamfer edge must have two adjacent faces")
        Dim a As Object = faces.Item(0), b As Object = faces.Item(1)
        Dim sa As String = FaceKey(a), sb As String = FaceKey(b)
        If sa = sb Then Throw New Exception("Cannot order adjacent chamfer faces")
        Return If((String.CompareOrdinal(sa, sb) < 0) Xor flip, a, b)
        Catch ex As Exception
            If Not ex.Data.Contains("FixtureLine") Then ex.Data("FixtureLine") = Erl()
            Throw
        End Try
    End Function
    Private Function FaceKey(ByVal face As Object) As String
        Try
        Dim low(2), high(2) As Double
        face.GetRange(low, high)
        Return String.Join(",", Array.ConvertAll(low, Function(v) v.ToString("R", Globalization.CultureInfo.InvariantCulture))) & ";" & String.Join(",", Array.ConvertAll(high, Function(v) v.ToString("R", Globalization.CultureInfo.InvariantCulture)))
        Catch ex As Exception
            If Not ex.Data.Contains("FixtureLine") Then ex.Data("FixtureLine") = Erl()
            Throw
        End Try
    End Function
    Private Function OtherFace(ByVal model As Object, ByVal edge As Object, ByVal face As Object) As Object
        Try
        Dim faces As List(Of Object) = AdjacentFaces(model, edge)
        If faces.Count <> 2 Then Throw New Exception("Chamfer edge must have two adjacent faces")
        If CStr(faces.Item(0).ID) <> CStr(face.ID) AndAlso CStr(faces.Item(1).ID) <> CStr(face.ID) Then Throw New Exception("Reference face is not adjacent to chamfer edge")
        For i As Integer = 0 To 1
            If CStr(faces.Item(i).ID) <> CStr(face.ID) Then Return faces.Item(i)
        Next
        Throw New Exception("No opposite chamfer face")
        Catch ex As Exception
            If Not ex.Data.Contains("FixtureLine") Then ex.Data("FixtureLine") = Erl()
            Throw
        End Try
    End Function

    Private Function Dependency(ByVal id As String) As String
        Try
        Dim filename As String = Path.Combine(RunFolder, id & ".par")
        If Not File.Exists(filename) Then Throw New Exception("Missing successful native dependency " & id)
        Return filename
        Catch ex As Exception
            If Not ex.Data.Contains("FixtureLine") Then ex.Data("FixtureLine") = Erl()
            Throw
        End Try
    End Function
    Private Sub ClearInitialRelations(ByVal occurrence As Object)
        Try
        ' Newly inserted occurrence has no user relations; remove automatic ground.
        For i As Integer = occurrence.Relations3d.Count To 1 Step -1
            occurrence.Relations3d.Item(i).Delete()
        Next
        Catch ex As Exception
            If Not ex.Data.Contains("FixtureLine") Then ex.Data("FixtureLine") = Erl()
            Throw
        End Try
    End Sub
    Private Function SafeError(ByVal ex As Exception) As String
        While ex.InnerException IsNot Nothing
            ex = ex.InnerException
        End While
        Dim message As String = ex.Message
        message = System.Text.RegularExpressions.Regex.Replace(message, "(?i)[A-Z]:\\[^\r\n""<>|]*|\\\\[^\r\n""<>|]+", "<path>")
        message = System.Text.RegularExpressions.Regex.Replace(message, "/(?:[^\s/]+/)+[^\s]*", "<path>")
        For Each value As String In New String() {Environment.UserName, Environment.MachineName}
            If value.Length > 0 Then message = System.Text.RegularExpressions.Regex.Replace(message, "(?i)\b" & System.Text.RegularExpressions.Regex.Escape(value) & "\b", "<private>")
        Next
        Return message
    End Function

    Private Sub BlankProperties(ByVal doc As Object)
        Dim sets As Object = doc.Properties
        Dim summary As Object = doc.SummaryInfo
        summary.Author = ""
        summary.Company = ""
        summary.Manager = ""
        ' LastSavedBy is read-only through SummaryInfo; use the property sets.
        sets.Item("SummaryInformation").Item("Author").Value = ""
        sets.Item("SummaryInformation").Item("Last Author").Value = ""
        sets.Item("DocumentSummaryInformation").Item("Manager").Value = ""
        sets.Item("DocumentSummaryInformation").Item("Company").Value = ""
        ' Also scrub personal fields supplied by templates in ProjectInfo and
        ' ExtendedSummaryInformation, without inventing absent properties.
        For Each group As Object In sets
            For Each prop As Object In group
                ' Solid Edge 2026 lists unnamed placeholder entries (enumerated as Nothing) in
                ' ExtendedSummaryInformation; skip them, and never let one property stop the scrub.
                If prop Is Nothing Then Continue For
                Try
                    Dim key As String = CStr(prop.Name).Replace(" ", "").Replace("-", "").ToLowerInvariant()
                    If New List(Of String)(New String() {"author", "company", "lastauthor", "lastsavedby", "manager", "username", "hardware"}).Contains(key) Then prop.Value = ""
                Catch ex As Exception
                    ' Read-only or unnamed entries are left as they are.
                End Try
            Next
        Next
    End Sub

    Public Sub Run(ByVal output As String, ByVal payload As String)
        Dim app As Object = System.Runtime.InteropServices.Marshal.GetActiveObject("SolidEdge.Application")
        Dim oldAlerts As Boolean = CBool(app.DisplayAlerts)
        Dim serializer As New JavaScriptSerializer()
        serializer.MaxJsonLength = Integer.MaxValue
        Dim rows As New List(Of Object)()
        Try
            app.DisplayAlerts = False
            Dim version As String = CStr(app.Version)
            Dim parts As String() = version.Split("."c)
            If parts.Length <> 4 Then Throw New Exception("Expected Solid Edge aa.bb.cc.dd version")
            Dim build As String = parts(2) & "." & parts(3)
            Dim label As String = "SolidEdge-" & version & "-Build-" & build
            label = System.Text.RegularExpressions.Regex.Replace(label, "[^A-Za-z0-9_.-]", "-")
            RunFolder = Path.Combine(output, label)
            If Directory.Exists(RunFolder) OrElse File.Exists(RunFolder & ".zip") Then Throw New Exception("Choose a fresh output folder")
            Directory.CreateDirectory(RunFolder)
            For Each design As Object In CType(serializer.DeserializeObject(payload), Object())
                Dim id As String = CStr(design("id"))
                Dim row As New Dictionary(Of String, Object) From {{"id", id}, {"app", "SolidEdge"}, {"version", version}, {"build", build}, {"status", "not_scripted"}, {"error", CStr(design("why_not"))}, {"files", New String() {}}, {"seconds", 0.0}}
                Dim nativeSuffix As String = CStr(design("suffix"))
                Dim clock As System.Diagnostics.Stopwatch = System.Diagnostics.Stopwatch.StartNew()
                Dim doc As Object = Nothing
                Try
                    If CBool(design("scripted")) Then
                        stepName = "Documents.Add"
                        doc = app.Documents.Add(CStr(design("progid")))
                        stepName = "ModelingMode"
                        If CStr(design("suffix")) <> ".asm" Then doc.ModelingMode = 2
                        stepName = "runtime interop"
                        InitializeInterop(app)
                        BuildDesign(doc, id)
                        stepName = "privacy/native"
                        BlankProperties(doc)
                        stepName = "SaveAs/native"
                        doc.SaveAs(Path.Combine(RunFolder, id & nativeSuffix))
                        stepName = "privacy/STEP"
                        BlankProperties(doc)
                        stepName = "SaveAs/STEP"
                        doc.SaveAs(Path.Combine(RunFolder, id & ".step"))
                        For Each suffix As String In New String() {nativeSuffix, ".step"}
                            Dim saved As New FileInfo(Path.Combine(RunFolder, id & suffix))
                            If Not saved.Exists OrElse saved.Length = 0 Then Throw New Exception("Save did not produce " & id & suffix)
                        Next
                        row("status") = "ok"
                        row("error") = ""
                        row("files") = New String() {id & nativeSuffix, id & ".step"}
                    End If
                Catch ex As Exception
                    LogDispatchFailure(ex, stepName)
                    Dim location As Integer = Erl()
                    If ex.Data.Contains("FixtureLine") Then location = CInt(ex.Data("FixtureLine"))
                    Dim errorText As String = id & ": " & stepName & ": line " & CStr(location) & ": " & SafeError(ex)
                    File.AppendAllText(Path.Combine(RunFolder, "FixtureBuilder.log"), errorText & Environment.NewLine)
                    row("status") = "failed"
                    row("error") = errorText
                Finally
                    If doc IsNot Nothing Then
                        Try
                            stepName = "Close"
                            doc.Close(False, System.Reflection.Missing.Value, False)
                        Catch ex As Exception
                            Dim errorText As String = id & ": Close: line " & CStr(Erl()) & ": " & SafeError(ex)
                            File.AppendAllText(Path.Combine(RunFolder, "FixtureBuilder.log"), errorText & Environment.NewLine)
                            row("status") = "failed"
                            row("error") = errorText
                        End Try
                    End If
                    If CStr(row("status")) = "failed" Then
                        ' Close first: Windows may lock a partially saved document.
                        For Each suffix As String In New String() {nativeSuffix, ".step"}
                            Try
                                File.Delete(Path.Combine(RunFolder, id & suffix))
                            Catch ex As Exception
                                Dim errorText As String = id & ": cleanup: line " & CStr(Erl()) & ": " & SafeError(ex)
                                File.AppendAllText(Path.Combine(RunFolder, "FixtureBuilder.log"), errorText & Environment.NewLine)
                                row("error") = CStr(row("error")) & "; " & errorText
                            End Try
                        Next
                        row("files") = New String() {}
                    End If
                    row("seconds") = clock.Elapsed.TotalSeconds
                    rows.Add(row)
                    File.WriteAllText(Path.Combine(RunFolder, "results.json"), serializer.Serialize(rows))
                End Try
            Next
        Finally
            app.DisplayAlerts = oldAlerts
        End Try
    End Sub

    Private flangeDiagnosticText As String = ""
    Private Sub BuildDesign(ByVal doc As Object, ByVal id As String)
        Dim __LOCALS__ As Object
        Dim __ARRAY_LOCALS__ As Array
        Try
        flangeDiagnosticText = ""
        Select Case id
__CASES__
            Case Else
                Throw New Exception("No emitted design: " & id)
        End Select
        Catch ex As Exception
            If flangeDiagnosticText <> "" Then LogMessage(id & ": " & flangeDiagnosticText)
            If Not ex.Data.Contains("FixtureLine") Then ex.Data("FixtureLine") = Erl()
            Throw
        End Try
    End Sub
End Module
Public Class InteropSink
    Implements System.Runtime.InteropServices.ITypeLibImporterNotifySink
    Public Shared Cache As New Dictionary(Of String, System.Reflection.Assembly)()
    Public Sub ReportEvent(ByVal kind As System.Runtime.InteropServices.ImporterEventKind, ByVal code As Integer, ByVal message As String) Implements System.Runtime.InteropServices.ITypeLibImporterNotifySink.ReportEvent
    End Sub
    Public Function ResolveRef(ByVal library As Object) As System.Reflection.Assembly Implements System.Runtime.InteropServices.ITypeLibImporterNotifySink.ResolveRef
        Return ConvertLibrary(DirectCast(library, System.Runtime.InteropServices.ComTypes.ITypeLib))
    End Function
    Public Shared Function ConvertLibrary(ByVal library As System.Runtime.InteropServices.ComTypes.ITypeLib) As System.Reflection.Assembly
        Dim name As String = System.Runtime.InteropServices.Marshal.GetTypeLibName(library)
        If Cache.ContainsKey(name) Then Return Cache(name)
        Dim converter As New System.Runtime.InteropServices.TypeLibConverter()
        Dim result As System.Reflection.Assembly = converter.ConvertTypeLibToAssembly(library, "Interop." & name & ".dll", System.Runtime.InteropServices.TypeLibImporterFlags.None, New InteropSink(), Nothing, Nothing, "Interop." & name, Nothing)
        Cache.Add(name, result)
        Return result
    End Function
End Class
'''
