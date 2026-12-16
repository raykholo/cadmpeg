"""Ordered Solid Edge call plans; measured 2026 constants and runtime interop arrays."""
import datetime
import json
import math
import re
from pathlib import Path
try:
    from .core import iter_recipes
except ImportError:
    from core import iter_recipes
try:
    from . import version_guard
except ImportError:
    import version_guard
try:
    from .se_regions import region_profiles
    from . import solidedge_draft
except ImportError:
    from se_regions import region_profiles
    import solidedge_draft

# Builder version YYYY.MM.DD.N (our rule, 2026-11-21): date = max(today UTC, last published date), never in the future,
# same date -> counter + 1, later date -> 1, never backwards (builders/gen/version_guard.py, shared by every builder).
# It is part of every run folder name (build_solidedge-SolidEdge-<version>[-n]). When a version is published, set
# LAST_PUBLISHED to it.
BUILDER_VERSION = '2026.12.15.5'
LAST_PUBLISHED='2026.12.04.1'


def next_version(last_published=None, today=None):
    return version_guard.next_version(last_published or LAST_PUBLISHED, today)


def check_version_date(version=None, today=None, last_published=None):
    return version_guard.check_version_date(version or BUILDER_VERSION, last_published or LAST_PUBLISHED, today)


# Common recipes (families S, X, E, D) are not in this app's spec file: they are shared with the other programs and
# live in those programs' spec files. This table is the Solid Edge selection, owned here so it does not depend on
# any program list in the specs: recipe id -> the spec that holds its definition. Every design of a listed recipe
# is emitted; a design Solid Edge cannot express exactly is listed in NOT_EXPRESSIBLE with a plain reason and is
# reported as not scripted. The answer keys come with the definition unchanged.
COMMON_RECIPES = dict([(r, 'inventor') for r in 'X01 X02 X03 X04 X05 X06 X07 X08 X09 X10 X11 X12 X13 X14 X15 E01 E02 E03 D04 D05 D06 D07'.split()] +
                      [(r, 'fusion') for r in 'F01 F04 F10 F42 D01 D02 D03 D08 D09 D10 D19 D20'.split()] +
                      [(r, 'inventor') for r in 'D11 D12 D13 D14 D15 D16 D17 D18'.split()] +
                      [(r, 'inventor') for r in 'S08 S09 S10 S11 S12 S14 S15'.split()])

_R_SPIRAL = ('Only the flat spiral about +Y with no taper is measured on Solid Edge 2026 (Solid Edge 2026, 2026-11-24: Constructions.HelicalCurves.'
             'AddSpiralCurve about the base coordinate system Y axis, then a sweep, of one circle on XY centered on +X, default rotation, wire radius under half the pitch); this one asks for something else')
_R_FLIP = 'The reference index that puts the original hole at the far end of a direction was measured on a 3 x 2 pattern with one direction flipped; other counts and both directions flipped are not mapped'
_R_SPLIT = 'This split is mapped only for a reference plane tool (split solid, trim, split face) and an extruded surface tool (split solid)'
# Drawings (Draft documents): the part or assembly a drawing shows is a model recipe of another program (Fusion F01a,
# F04a, F10a) or of the Inventor list (D04a, D06a), or is given inside the drawing recipe (D09). They are built first, beside the drawing.

_R_BEND2FACES = 'Solid Edge 2026: Bends.Add folded one sheet; Tabs.AddTab added a flat face. No measured API joins two separate faces with a bend. Unblock: verify a two-face bend join and saved readback.'
_R_TRANSITION = 'Solid Edge 2026: Flanges.Add and MultiEdgeFlanges.Add expose no bend-transition choice; the BendTransition setter was rejected. Unblock: verify an API that selects and retains the requested transition.'
_R_JOINT_ANGLE = 'Solid Edge 2026: Relations3d.AddAngular reported 30 but placed the pin at a multiple of 90 degrees; FixedRotate and rigid sets did not hold 30. Unblock: verify a saved rigid joint that retains the requested turn.'
_R_BREAK_LINK = 'Solid Edge 2026: Occurrences.AddByFilename retained an external file reference; Occurrence.Replace has no documented embedded local copy API. Unblock: verify embedding or breaking the pin link while the block stays linked.'
# Limits Solid Edge cannot store through its API (Solid Edge 2026, 2026-11-23): an angular relation with RangedAngle never solves,
# and there is no cone or in-plane box limit. The pose is still made, so the recipe is built with no limit stored.
_NOTE_FLEXIBLE = 'Solid Edge 2026: API moves did not solve flexible subassembly relations; only free moves are checked (the rigid copy refuses all moves). Unblock: verify relation solving and locked-motion readback after an API move.'
_NOTE_NO_LIMIT = 'Solid Edge 2026: RangedAngle never solved; no measured API stores cone or in-plane limits. The pose is built without a stored limit. Unblock: verify saved limit values and enforced motion bounds.'
NOT_EXPRESSIBLE = {}
for _id, _why in [('S10a', _R_BEND2FACES)]:
    NOT_EXPRESSIBLE[_id] = _why
# Picks that together take every region of the sketch are the same as extruding the profile.
WHOLE_PROFILE_PICKS = frozenset('X01a X01b X02a'.split())


SUPPORTED_OPS = frozenset(('sketch extrude revolve hole fillet fillet_variable chamfer pattern_rect pattern_circ shell sweep loft thread').split())


_MODEL_LOOKUP = {}


def model_lookup():
    """Every design of the Fusion and Inventor specs by id: the models the common drawing recipes show."""
    if not _MODEL_LOOKUP:
        try:
            from . import core as _core
        except ImportError:
            import core as _core
        for source in ('fusion', 'inventor'):
            for d in _core.iter_recipes(_core.load_spec(source)):
                _MODEL_LOOKUP.setdefault(d['id'], d)
    return _MODEL_LOOKUP


def draft_data(design):
    """The drawing data of a drawing design (see solidedge_draft.normalize)."""
    return solidedge_draft.normalize(design, model_lookup())


def draft_reason(design):
    try:
        data = draft_data(design)
    except ValueError as ex:
        return str(ex)
    for sheet in data['sheets']:
        why = solidedge_draft.supported(sheet, data['models'])
        if why:return why
    if design['id'] in DRAFT_NOT_SCRIPTED:return DRAFT_NOT_SCRIPTED[design['id']]
    for model in data['models']:
        for part in model['parts']:
            why = reason(dict(id=part['id'], ops=part['ops']))
            if why:return 'The part the drawing shows (' + part['id'] + ') cannot be built: ' + why
    return ''


def model_designs(ds):
    """The part designs the drawings show (not themselves recipes of this run), in first-use order."""
    seen = {d['id'] for d in ds};result = []
    for d in ds:
        # An assembly whose components are given inline (the Fusion F10 recipes) builds each component as its own part file.
        if d['scripted'] and 'draft' not in d and d['ops'] and d['ops'][0]['type']=='assembly':
            # A subassembly (A11 and up) is its own case <design>/<name>, built once per run as <name>.asm.
            for name,ops in subassemblies(d).items():
                result.append(dict(id=d['id']+'/'+name, ops=ops, scripted=True, why_not='', expect={}))
            for o in d['ops']:
                c=o.get('component')
                if isinstance(c,dict) and c.get('ops'):
                    part=d['id']+'-'+c['name']
                    if part not in seen:
                        seen.add(part)
                        result.append(dict(id=part, ops=c['ops'], scripted=True, why_not='', expect={}))
        if 'draft' not in d or not d['scripted']:continue
        for model in d['draft']['models']:
            for part in model['parts']:
                if part['id'] not in seen:
                    seen.add(part['id'])
                    result.append(dict(id=part['id'], ops=part['ops'], scripted=True, why_not='', expect={}))
    return result


# Drawing recipes this builder does not make, with the reason found on an installed Solid Edge 2026 (Solid Edge 2026, 2026-11-22/23).
# The calls for them are in solidedge_draft.vb; a recipe moves out of this table when a probe reads it back right.
_R_INK = 'Solid Edge 2026 raised "TabletPC inking error code. Initialization failure" (HRESULT 0x80040223) on the test machine'
DRAFT_NOT_SCRIPTED = {}


def array(kind, items):
    return {'array': kind, 'items': items}


def enum(name, group='FeaturePropertyConstants'):
    return {'enum': [group, name]}


def ops_of(design):
    """The recipe's operations with the closed interpolation spline written as a sketch of one spline entity."""
    result=[]
    for o in design['ops']:
        if o['type']=='app_specific' and o['op']=='interpolation_spline_sketch':
            q=o['params'];result.append(dict(type='sketch',plane=q['plane'],entities=[dict(type='spline',pts=q['points'],closed=q.get('closed',True))],dims=q.get('dims',False)))
        else:result.append(o)
    return result


_R_BODY_SCOPE = ("A cut that chooses its design bodies is mapped for a distance or through-all extrusion cut after two or more New Solid "
                 "bodies, aimed at all bodies, at one named body, or (with no scope given) at the bodies its sketch lies over; nothing else is mapped")
THREAD_KEYS = frozenset(('profile size designation pitch class modeled hand internal full_length length offset length_expression').split())
# The faces each body of a multi-body recipe ends with, in body order (from the recipe's own expected text: 9 plate faces and 6
# block faces; two blocks of 8 after a notch; an untouched block of 6 and a notched one of 8).
BODY_FACES = {'P18a':[9,6],'P20a':[8,8],'P20b':[6,8]}


def _suppressed_reason(ops):
    try:
        from . import core as _c
    except ImportError:
        import core as _c
    # P04f-h keep their Round in the tree and suppress it; a suppressed operation of any other kind is not mapped.
    return _c.SUPPRESSED_REASON if any(isinstance(o,dict) and o.get('suppressed_in_tree') and o['type']!='fillet' for o in ops or []) else ''


def multibody(ops):
    """True when the recipe keeps several design bodies and a cut has to choose among them (P18, P20)."""
    news=[i for i,o in enumerate(ops) if o['type']=='extrude' and o.get('op')=='new' and not o.get('surface')]
    return len(news)>1 and any(o['type']=='extrude' and o.get('op')=='cut' and (o.get('body_scope') or i>news[1]) for i,o in enumerate(ops))


def cut_targets(ops,index):
    """The 1-based design bodies the cut ops[index] is aimed at: all, the named one, or those its sketch lies over."""
    news=[(i,o) for i,o in enumerate(ops[:index]) if o['type']=='extrude' and o.get('op')=='new' and not o.get('surface')]
    scope=ops[index].get('body_scope')
    if scope=='all':return list(range(1,len(news)+1))
    if scope:
        names=[o.get('name') for _,o in news]
        if scope not in names:raise ValueError('body scope '+str(scope)+' names no body')
        return [names.index(scope)+1]
    sketch=next(o for o in reversed(ops[:index]) if o['type']=='sketch')
    boxes=[loop_box(e) for e in sketch['entities']];boxes=[b for b in boxes if b]
    hit=[]
    for number,(i,o) in enumerate(news,1):
        box=extrusion_box(ops,i)
        if box and any(b[0]<box[2] and box[0]<b[2] and b[1]<box[3] and box[1]<b[3] for b in boxes):hit.append(number)
    if not hit:raise ValueError('the cut lies over no body')
    return hit


def _thread_reason(design,ops):
    threads=[(i,o) for i,o in enumerate(ops) if o['type']=='thread']
    if not threads:return ''
    for i,o in threads:
        spec=o.get('spec') or {}
        if not spec or set(spec)-THREAD_KEYS or 'face' not in o or 'face' not in o['face']:return 'Thread options are mapped for a face, a standard-table designation, hand, modeled or cosmetic, length and offset only'
        if spec.get('hand','right') not in ('right','left'):return 'Thread hand must be right or left'
        if not spec.get('full_length',True) and 'length' not in spec:return 'A part-length thread needs its length'
        news=[x for x in ops[:i] if x['type']=='extrude' and x.get('op')=='new' and x.get('extent')=='distance']
        if len(news)!=1 or not any(x['type']=='sketch' for x in ops[:i]) or sum(1 for x in ops[:i] if x['type']=='extrude')!=1:return 'Threads are mapped on one extruded rod or one extruded plate with a through hole'
        sk=next((x for x in ops[:i] if x['type']=='sketch'),None)
        if sk is None or sk.get('plane','XY')!='XY' or news[0].get('direction')!='+':return 'Threads are mapped on a part extruded up from the XY plane'
        if spec.get('internal') and not any(x['type']=='hole' and x.get('through_all') for x in ops[:i]):return 'An internal thread is mapped on the wall of a through-all hole'
    return ''


OPERAND_GAPS = {key: 'Solid Edge 2026: the measured multi-point hole profile saved and reopened an unchanged block with no material removed. Unblock: verify one, two and three holes remove material and persist in one feature.' for key in ('P36a', 'P36b', 'P36c')}
# The shape is buildable, but no solved angle has been read back live, so a wrong angle could pass unseen.
OPERAND_GAPS.update({key: 'Solid Edge 2026: no solved angular value has been read back live. Unblock: verify the solved angle and face directions after save and reopen.' for key in ('A28a', 'A28b', 'A28c')})

def reason(design):
    if design.get("id") in OPERAND_GAPS:return OPERAND_GAPS[design["id"]]
    # Eligibility comes from the actual operation semantics, not stale lane flags.
    if design.get('id') in NOT_EXPRESSIBLE:return NOT_EXPRESSIBLE[design['id']]
    if _suppressed_reason(ops_of(design)):return _suppressed_reason(ops_of(design))
    ops = ops_of(design)
    if _thread_reason(design,ops):return _thread_reason(design,ops)
    # A cut that chooses which design bodies it changes (P18, P20): AddThroughAllMultiBody / AddFiniteMultiBody take the bodies.
    if multibody(ops):
        for index,op in enumerate(ops):
            if op['type']=='extrude' and op.get('op')=='cut':
                if op.get('extent') not in ('distance','through_all') or op.get('surface') or op.get('direction') not in ('+','-'):return _R_BODY_SCOPE
                try:cut_targets(ops,index)
                except ValueError as error:return _R_BODY_SCOPE+' ('+str(error)+')'
            if op['type']=='extrude' and op.get('op') not in ('new','cut'):return _R_BODY_SCOPE
    seen_extrude=False;seen_before=False
    if any(o['type']=='drawing' for o in design['ops']):return draft_reason(design)
    for index,o in enumerate(ops_of(design)):
        t = o['type']
        if t == 'assembly':
            if 'break_link' in o:return _R_BREAK_LINK
            # The routes below were measured for these exact shapes; anything else is refused rather than built wrong.
            q=o.get('family_part')
            if q and (q.get('base')!='P01a' or q.get('members')!=['Default','Tall'] or q.get('suppressed_in')!='Default'):
                return 'Family of Parts is mapped for a P01a block with members Default (step suppressed) and Tall only'
            q=o.get('pattern')
            if q and 'dir1' not in q and not ((q.get('kind')=='linear' and q.get('direction') in ('X','Y')) or (q.get('kind')=='circular' and q.get('axis')=='Z')):
                return 'Component patterns are mapped along +X or +Y, or circular about Z only'
            if 'dir1' in o.get('pattern',{}) and o['pattern'].get('dir2',{}).get('count',1)!=1:return 'Only a one-direction component pattern is mapped'
            c=o.get('constraint',{})
            if c and c['type'] not in ('mate','flush','angle','insert','tangent','axial','plane_align','ball'):
                return 'Assembly '+c['type']+' relationship mapping is not implemented; requires curved geometry references and Relations3d solver options'
            continue
        if t == 'sheetmetal':
            if o['action'] not in ('base_flange','flange','corner_round','flat_pattern','hem','contour_flange','unfold','refold','cut'):
                return 'Sheet-metal '+o['action']+' mapping is not implemented; native ordered API and saved-state validation required'
            a=o['app']
            if o['action']=='contour_flange':
                if 'edge' in a:
                    if a.get('extent')!='edge':return 'Contour flange extent '+str(a.get('extent'))+' is not mapped (only the whole edge)'
                elif a.get('axis')!='Y' or a.get('thickness_side','default')!='default':return 'Contour flange width axis or thickness side is not mapped'
            if o['action']=='unfold' and a.get('bend')!='flange_bend':return 'Only the unfold of the flange bend is mapped'
            if o['action']=='refold' and a.get('bend')!='flange_bend':return 'Only the refold of the flange bend is mapped'
            if o['action']=='cut' and a.get('extent')!='through_all':return 'Only a through-all sheet-metal cut is mapped'
            if o['action']=='flange':
                if len(a['edges'])==2 and a.get('bend_relief')=='round' and a.get('bend_relief_width')=='default' and a.get('corner_relief')=='round' and a.get('corner_relief_size')==4 and a.get('corner_gap')==0.5:
                    return 'Solid Edge 2026: MultiEdgeFlanges.Add with UseGlobalBendReliefWidth and circular corner relief matched S03a in volume, faces, bounds and vertices; differs_from failed. Unblock: verify distinct geometry while retaining default full-width relief.'
                if len(a['edges']) not in (1,2):return 'Only one edge or the specified adjacent X/Y edge pair is implemented'
                for k in ('height_datum','bend_position'):
                    if a.get(k,'default') not in ('default','alternative_default_record_option'):return 'Unknown sheet-metal flange '+k+' choice'
                if 'bend_transition' in a:return _R_TRANSITION
                extra=set(a)-{'edges','height','angle','direction','height_datum','bend_position','bend_relief','bend_relief_width','bend_relief_depth','width_type','from_corner','offset','width','offset1','offset2','bend_radius','corner_relief','corner_relief_size','corner_gap'}
                if extra:return 'Sheet-metal flange option mapping is not implemented: '+', '.join(sorted(extra))
            continue
        if t == 'app_specific' and o['op']=='joint':
            q=o['params']
            if q.get('type') not in ('rigid','revolute','slider') or q.get('axis')!='Z' or set(q)-{'type','a','b','axis','offset_z','angle'}:
                return 'Joint '+str(q.get('type'))+' about '+str(q.get('axis'))+' is not mapped (rigid, revolute and slider about Z are)'
            if q['a']!={'component':'pin','at':[0,0,0]} or q['b']!={'component':'block','at':[0,0,10]}:
                return 'Joints are mapped for the pin bottom center on the block top-face center only'
            if q.get('angle') and q['type']!='rigid':return _R_JOINT_ANGLE
            continue
        if t == 'app_specific' and o['op']=='drive_joint':
            continue
        if t == 'app_specific':
            if o['op']=='unmeasured_pattern':
                return design.get('why_not') or 'Unmeasured pattern route: DISP_E_TYPEMISMATCH; no successful suppression route'
            if o['op'] not in ('fill_pattern', 'mirror', 'work_plane','appearance','model_state','view_representation','parameter','sketch3d','split','coil'):
                return 'Solid Edge mapping not implemented for '+o['op']+'; preserve requested '+('expression history' if o['op']=='parameter' else 'application semantics')
            if o['op']=='fill_pattern' and o['params']!={'feature':'hole','region':'region'}:
                return 'Only the measured rectangular fill of the hole in the named region is mapped'
            if o['op']=='fill_pattern':
                prefix=ops_of(design)[:index]
                region=next((x for x in prefix if x.get('name')=='region'),{})
                hole=next((x for x in prefix if x.get('name')=='hole'),{})
                if (region.get('plane')!='XY' or region.get('entities')!=[{'type':'rect_center','c':[0,0,0],'w':40,'h':40}]
                        or hole.get('type')!='hole' or hole.get('at')!=[-15,-7.5,5] or hole.get('dia')!=4 or not hole.get('through_all')):
                    return 'Only the measured fill region and diameter 4 seed at (-15,-7.5,5) are mapped'
            if o['op']=='coil' and o['params']['size_type']=='spiral':
                q=o['params'];ops_list=ops_of(design)
                sk=next((x for x in reversed(ops_list[:index]) if x['type']=='sketch'),None)
                ents=(sk or {}).get('entities',[])
                circle=ents[0] if len(ents)==1 and ents[0]['type']=='circle' else None
                # Measured: one circle on XY at (r0, 0, 0), r0 > 0, swept about +Y, default rotation, no taper;
                # the quarter-turn check needs the wire radius under half the pitch.
                if (q.get('axis')!='Y' or q.get('direction','+')!='+' or q.get('taper',0) or q.get('ends','default')!='default'
                        or q.get('rotation','default')!='default' or not (q.get('pitch',0)>0 and q.get('revolutions',0)>0)
                        or sk is None or sk.get('plane','XY')!='XY' or circle is None
                        or not (circle['c'][0]>0 and circle['c'][1]==0 and (len(circle['c'])<3 or circle['c'][2]==0))
                        or not circle['r']<q['pitch']/2):return _R_SPIRAL
            if o['op']=='split':
                q=o['params']
                if not ((isinstance(q['tool'],dict) and (q['method'] in ('solid','face') or (q['method']=='trim' and q['remove'] in ('+X','-X')))) or (isinstance(q['tool'],str) and q['method']=='solid')):return _R_SPLIT
        elif t not in SUPPORTED_OPS:
            return 'Ordered operation not implemented: '+t
        if t == 'sketch':
            if any(e['type'] not in ('rect_center','rect_2pt','circle','arc','line','point','polygon','spline') for e in o['entities']):
                return 'Sketch entity mapping not implemented'
            if o.get('fillets') and not (len(o['entities'])==1 and o['entities'][0]['type']=='rect_center' and o.get('plane')=='XY'):return 'Sketch fillets are mapped for a single centered rectangle on XY only'
            for e in o['entities']:
                if e['type']=='arc' and 'through' in e and (o.get('plane','XY')!='XY' or o.get('on_face')):return 'Three-point arcs are mapped on the XY plane only'
        if t=='pattern_rect':
            dir2=o.get('dir2',{'count':1})
            flips=(bool(o['dir1'].get('flip')),bool(dir2.get('flip')))
            if flips==(True,True) or (any(flips) and (o['dir1']['count'],dir2['count'])!=(3,2)):return _R_FLIP
        if t == 'fillet_variable' and o.get('intermediate_points'):
            return 'Rounds.AddVariable supports vertex radii; intermediate edge points require splitting the edge first'
        if t=='extrude' and o.get('surface') and (o.get('extent')!='distance' or o.get('op')!='new'):return 'Surface extrusions are mapped by distance only'
        if t=='extrude' and o.get('taper') and (o.get('op')!='new' or o.get('extent')!='distance' or seen_extrude):return 'A tapered extent is mapped for the first extrusion of a part only'
        if t=='extrude' and isinstance(o.get('profile'),(dict,list)) and design.get('id') not in WHOLE_PROFILE_PICKS:
            try:groups=pick_groups(design['ops'],index)
            except ValueError as error:return str(error)
        if t=='extrude' and o.get('op')=='new':
            if seen_extrude and not separate_solid(design['ops'],index) and o.get('extent')!='distance':return 'A New Solid that overlaps the first solid is mapped by distance extents only'
        seen_before=seen_extrude
        if t=='extrude':seen_extrude=True
        if t=='extrude' and o.get('op')=='intersect' and (not seen_before or o.get('extent')!='distance'):return 'Intersect is mapped between the first solid and a second distance extrusion only'
        if t in ('extrude','revolve') and o.get('op') not in ('new','join','cut','intersect'):
            return 'Ordered '+t+' boolean operation not implemented: '+o.get('op','missing')
        if t=='extrude' and o.get('direction')=='two_sides' and (o.get('op')!='new' or o.get('extent')!='distance' or 'distance2' not in o or seen_before):return 'Two independent distances are mapped for the first extrusion of a part only'
        plane_extent=o.get('extent')=='between' or (o.get('extent')=='to_face' and 'to_face' not in o)
        if t=='extrude' and plane_extent and (o.get('op')!='new' or seen_before or not (('to_plane' in o))):return 'Between-plane and to-plane extents are mapped for the first extrusion of a part only'
        if t=='extrude' and o.get('op')=='new' and o.get('extent')!='distance' and not plane_extent and not seen_before:
            return 'The first feature of a part has to be a finite extrusion; between-plane and to-plane extents exist only for later features, so this base feature cannot be made'
        if t=='hole' and not o.get('through_all') and 'depth' not in o and not (o.get('extent')=='to_face' and 'to_face' in o):
            return 'Ordered hole to-face extent mapping is not implemented'
        if t == 'extrude' and o.get('distance_expression') and not any(x['type']=='app_specific' and x['op']=='parameter' for x in design['ops']):
            return 'Distance expression requires a declared native parameter'
    return ''


_ANSWER_KEYS = {}


def answer_key(design_id):
    """The booklet's assembly answer key (expect.json 'assemblies', A11 and up) for a design id, or None."""
    if not _ANSWER_KEYS:
        _ANSWER_KEYS.update(json.loads((Path(__file__).resolve().parents[2]/'expect.json').read_text())['assemblies'])
    return _ANSWER_KEYS.get(design_id)


def pattern_key(design):
    """Placements of a part pattern with no booklet answer key (A07): every placed part, then each copy along the pattern."""
    patterns=[o['pattern'] for o in design['ops'] if 'pattern' in o]
    if not patterns:return None
    placed={}
    for o in design['ops']:
        if 'insert' in o:
            at=o['insert'].get('at','default');placed[o['insert'].get('name',o['insert']['recipe'])]=[70,0,0] if at=='off_to_side_default' else [0,0,0] if isinstance(at,str) else list(at)
    instances=[dict(t=[float(v) for v in t],R=[[1.0,0,0],[0,1.0,0],[0,0,1.0]]) for t in placed.values()]
    for q in patterns:
        q=dict(kind='linear',count=q['dir1']['count'],spacing=q['dir1']['spacing'],direction=q['dir1']['axis'],component=q['component']) if 'dir1' in q else q
        if q['kind']!='linear':return None
        k='XYZ'.index(q['direction'])
        for n in range(1,q['count']):
            t=list(placed[q['component']]);t[k]+=n*q['spacing']
            instances.append(dict(t=[float(v) for v in t],R=[[1.0,0,0],[0,1.0,0],[0,0,1.0]]))
    return dict(instances=instances,free={},dof_scored=False)


def patterns_of(design):
    """The design's component patterns as {component, kind, count, ...} (A07's dir1/dir2 form converted)."""
    result=[]
    for o in design['ops']:
        q=o.get('pattern')
        if q:result.append(dict(component=q['component'],kind='linear',count=q['dir1']['count'],spacing=q['dir1']['spacing'],direction=q['dir1']['axis']) if 'dir1' in q else q)
    return result


def turn_matrix(turn):
    """The rotation of a recipe turn {axis, deg} (counter-clockwise about the world axis), row-major."""
    if not turn:return [[1,0,0],[0,1,0],[0,0,1]]
    c,s=math.cos(math.radians(turn['deg'])),math.sin(math.radians(turn['deg']))
    return {'X':[[1,0,0],[0,c,-s],[0,s,c]],'Y':[[c,0,s],[0,1,0],[-s,0,c]],'Z':[[c,-s,0],[s,c,0],[0,0,1]]}[turn['axis']]


def transform_args(at,turn):
    """PutTransform arguments (meters, radians about X, Y, Z) of a placement with at most one turn."""
    angles=[0,0,0]
    if turn:angles['XYZ'.index(turn['axis'])]=math.radians(turn['deg'])
    return [x/1000 for x in at]+angles


_PLANE_NORMAL = {'XY':2,'XZ':1,'YZ':0}


def sub_children(ops):
    """The occurrence names a subassembly places, in insert order (Solid Edge's SubOccurrences order)."""
    return [o['insert']['name'] for o in ops if 'insert' in o]


def subassemblies(design):
    """{name: ops} of the subassemblies a design defines, in definition order."""
    return {o['subassembly']:o['ops'] for o in design['ops'] if 'subassembly' in o}


class PlanCommand(list):
    """Keep recipe provenance without changing the dispatch tuple or JSON shape."""
    pass


class CommandPlan(list):
    operation = 'recipe setup'

    def append(self, command):
        command = PlanCommand(command)
        command.operation = self.operation
        super().append(command)


def operation_name(index, op):
    return 'operation '+str(index+1)+' ('+str(op.get('type', next(iter(op), 'unknown')))+ (': '+str(op['op']) if 'op' in op else '')+')'


def assembly_plan(design):
    commands=CommandPlan();occurrences={};grounds={};joints=[];suppressed=set();serial=[0]
    top_id=design['id'].split('/')[0];is_sub='/' in design['id']
    subfiles={};turns={};named={};kinds={};extra_components=[0];point_joints=[0];joint_parts={}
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
    def edge(s):
        e=s['edge'];occurrence=occurrences[s['component']]
        model=call(fresh('componentmodel'),occurrence[1:]+'.OccurrenceDocument.Models','Item',1)
        entity=call(fresh('edge'),'helpers','CurvedEdgeAt',model,*[x/1000 for x in e['through']],*e['tangent'])
        return call(fresh('reference'),'doc','CreateReference',occurrence,entity)
    def subfile(name):
        # A subassembly is built once per run, as <name>.asm beside the assembly (its own case <design>/<name>).
        if name not in subfiles:subfiles[name]=call(fresh('filename'),'helpers','SubAssemblyFile','@doc',top_id+'/'+name,name)
        return subfiles[name]
    fusion_relations=[0];joint_kind={}
    for op_index,o in enumerate(design['ops']):
        commands.operation = operation_name(op_index,o)
        c=o.get('component')
        if isinstance(c,dict):
            # Inline component (Fusion F10): its part is built beside the assembly as <recipe>-<component>.par.
            key=c['name'];filename=call(fresh('filename'),'helpers','ComponentFile','@doc',design['id']+'-'+key)
            occurrence=call(fresh('occurrence'),'doc.Occurrences','AddByFilename',filename);occurrences[key]=occurrence
            call('','helpers','ClearInitialRelations',occurrence)
            call('',occurrence[1:],'PutTransform',0,0,0,0,0,0)
            ground(key,c.get('grounded',False))
            continue
        if o.get('type')=='app_specific' and o['op']=='joint':
            q=o['params'];joint_kind['last']=q['type']
            if q.get('angle'):
                call('','helpers','LockedAngleJoint','@doc',occurrences[q['b']['component']],occurrences[q['a']['component']],q.get('offset_z',0)/1000,q['angle'])
                fusion_relations[0]+=1
            else:
                call('','helpers','FusionJoint','@doc',occurrences[q['b']['component']],occurrences[q['a']['component']],q['type'],q.get('offset_z',0)/1000)
                fusion_relations[0]+={'rigid':3,'revolute':2,'slider':2}[q['type']]
            continue
        if o.get('type')=='app_specific' and o['op']=='drive_joint':
            q=o['params']
            call('','helpers','DriveJoint',occurrences['pin'],joint_kind['last'],q.get('distance',0)/1000,q.get('angle',0))
            continue
        if 'subassembly' in o:
            subfile(o['subassembly'])
        elif 'family_part' in o:
            # Family of Parts (A26): a block whose top step is suppressed in "Default" and kept in "Tall".
            q=o['family_part']
            # P01a (checked in reason): a 20 x 30 x 10 block, origin at the bottom center.
            subfiles[q['name']]=call(fresh('filename'),'helpers','FamilyPartFile','@doc',q['name'],.02,.03,.01,q['extra_height']/1000)
        elif 'insert' in o:
            i=o['insert'];key=i.get('name',i['recipe']);kind=i.get('kind','part');kinds[key]=kind
            if kind=='sub':filename=subfile(i['recipe'])
            elif kind=='family':filename=subfiles[i['recipe']]
            elif kind=='copy':filename=call(fresh('filename'),'helpers','CopyPartFile',call(fresh('filename'),'helpers','Dependency',i['source']),i['recipe'])
            elif kind=='mirrored_part':filename=call(fresh('filename'),'helpers','MirroredPartFile','@doc',i['source'],i['recipe'],i['plane'])
            else:filename=call(fresh('filename'),'helpers','Dependency',i['recipe'])
            if kind=='family':occurrence=call(fresh('occurrence'),'helpers','PlaceFamilyMember','@doc',filename,i['member'])
            else:occurrence=call(fresh('occurrence'),'doc.Occurrences','AddByFilename',filename)
            occurrences[key]=occurrence;turns[key]=i.get('turn')
            call('', 'helpers','ClearInitialRelations',occurrence)
            at=i.get('at','default');at=[70,0,0] if at=='off_to_side_default' else [0,0,0] if isinstance(at,str) else at
            call('',occurrence[1:],'PutTransform',*transform_args(at,i.get('turn')))
            ground(key,i.get('grounded',False))
        elif 'component' in o:
            key=o['component']
            if 'grounded' in o:ground(key,o['grounded'])
            if 'visible' in o:call('',occurrences[key][1:],'Visible',o['visible'],action='set')
            if 'suppressed' in o:
                call('','helpers','SuppressOccurrence',occurrences[key],o['suppressed'])
                if o['suppressed']:suppressed.add(key)
                else:suppressed.discard(key)
        elif 'pose' in o:
            # Moved along the free motion after the relations solve; the placement check below proves it stayed.
            q=o['pose'];call('',occurrences[q['component']][1:],'PutTransform',*transform_args(q['at'],q.get('turn')))
            turns[q['component']]=q.get('turn')
        elif 'limit' in o:
            if not o['limit'].get('stored',True):call('','helpers','CardNote',_NOTE_NO_LIMIT)
        elif 'mirror' in o:
            # Occurrence.Mirror: a new instance of the same file, turned 180 degrees about an axis in the plane (det +1).
            q=o['mirror'];occurrence=call(fresh('occurrence'),'helpers','MirrorOccurrence','@doc',occurrences[q['component']],q['plane'],q['offset']/1000)
            occurrences[q['name']]=occurrence;kinds[q['name']]='mirror'
        elif 'pattern' in o:
            q=o['pattern']
            if 'dir1' in q:q=dict(component=q['component'],kind='linear',count=q['dir1']['count'],spacing=q['dir1']['spacing'],direction=q['dir1']['axis'])
            step=q['spacing']/1000 if q['kind']=='linear' else math.radians(q['angle_deg'])
            call('','helpers','PatternOccurrence','@doc',occurrences[q['component']],q['kind'],q['count'],step,q.get('direction',q.get('axis')))
            # Measured on Solid Edge 2026: Occurrences lists every pattern copy twice.
            extra_components[0]+=2*(q['count']-1)
        elif 'flexible' in o:
            call('','helpers','SetFlexible','@doc',occurrences[o['flexible']['component']])
        elif 'move_in' in o:
            q=o['move_in'];placed=[i['insert'] for i in design['ops'] if i.get('insert',{}).get('name')==q['component']][0]
            children=sub_children(subassemblies(design)[placed['recipe']])
            call('','helpers','MoveSubOccurrence',occurrences[q['component']],children.index(q['child'])+1,*[x/1000 for x in q['by']])
        elif 'edit_source' in o:
            q=o['edit_source'];call('','helpers','EditPartHeight','@doc',occurrences[q['component']],q['height']/1000)
        elif 'suppress_relation' in o:
            relation=named[o['suppress_relation']];call('','helpers','SuppressRelation',relation)
            joints[:]=[j for j in joints if j[0]!=relation]
        elif o.get('type')=='app_specific' and o['op']=='appearance':
            params=o['params']
            call('', 'helpers','ApplyAppearance','@doc',occurrences[params['target']['component']],params['color'],'occurrence')
        elif o.get('type')=='app_specific' and o['op'] in ('model_state','view_representation'):
            params=o['params']
            targets=[occurrences[n] for n in params.get('suppress',params.get('hide',[]))]
            call('','helpers','AssemblyState','@doc',array('Occurrence',targets),params['name'],params['active'],o['op']=='model_state')
            if o['op']=='model_state' and params['active']==params['name']:suppressed.update(params['suppress'])
        elif 'constraint' in o:
            c=o['constraint']
            if c['type']=='insert':
                a,b=edge(c['a']),edge(c['b'])
                axisfaces=[]
                for original,normal in [(c['a'],'+X'),(c['b'],'-X')]:
                    axisfaces.append(face({'component':original['component'],'face':{'contains':original['edge']['through'],'normal':normal}}))
                axial=call(fresh('axial'),'doc.Relations3d','AddAxial',*axisfaces,False)
                joints.append((axial,'axial',0.0,0.0,False))
                selectors=[]
                for original,normal in [(c['a'],'-Z'),(c['b'],'+Z')]:
                    selectors.append({'component':original['component'],'face':{'contains':original['edge']['through'],'normal':normal}})
                a,b=map(face,selectors)
                relation=call(fresh('relation'),'doc.Relations3d','AddPlanar',a,b,False,array('Double',[x/1000 for x in c['a']['edge']['through']]),array('Double',[x/1000 for x in c['b']['edge']['through']]))
                call('',relation[1:],'FixedOffset',True,action='set');call('',relation[1:],'Offset',c.get('offset',0)/1000,action='set');call('',relation[1:],'NormalsAligned',c['type']=='flush',action='set')
                joints.append((relation,'planar',c.get('offset',0)/1000,0.0,False))
                continue
            if c['type']=='axial':
                # Z axes of the two parts' base coordinate systems; FixedRotate False leaves the turn about it free.
                relation=call(fresh('axial'),'helpers','AxialZ','@doc',occurrences[c['a']['component']],occurrences[c['b']['component']],c['rotate']=='free')
                joints.append((relation,'axialz',0.0,0.0,c['rotate']=='free'));joint_parts[relation]={c['a']['component'],c['b']['component']}
                continue
            if c['type']=='plane_align':
                # Base reference planes of the two parts, flush (normals the same way in the world) or opposed.
                na=[row[_PLANE_NORMAL[c['a']['plane']]] for row in turn_matrix(turns.get(c['a']['component']))]
                nb=[row[_PLANE_NORMAL[c['b']['plane']]] for row in turn_matrix(turns.get(c['b']['component']))]
                aligned=sum(x*y for x,y in zip(na,nb))>0;limits=c.get('range')
                # Measured on Solid Edge 2026: a range 0..40 on aligned base planes lets the part travel -40..0, so the range is negated.
                low,high=-(limits or [0,0])[1]/1000,-(limits or [0,0])[0]/1000
                relation=call(fresh('relation'),'helpers','PlaneAlign','@doc',occurrences[c['a']['component']],c['a']['plane'],occurrences[c['b']['component']],c['b']['plane'],aligned,c.get('offset',0)/1000,
                              low,high,bool(limits))
                if limits and not aligned:raise ValueError('A travel range is measured on aligned base planes only')
                # A ranged relation is re-read after the poses: CheckJoint's offset/angle slots carry the range low/high.
                joints.append((relation,'ranged',low,high,aligned) if limits else (relation,'planar',c.get('offset',0)/1000,0.0,aligned));joint_parts[relation]={c['a']['component'],c['b']['component']}
                if c.get('name'):named[c['name']]=relation
                continue
            if c['type']=='ball':
                # Three point-on-plane connects of the pin's origin (its bottom circle center): block top face, block YZ, block XZ.
                call('','helpers','BallJoint','@doc',occurrences[c['a']['component']],occurrences[c['b']['component']],*[x/1000 for x in c['a']['edge']['through']],*[x/1000 for x in c['b']['point']])
                point_joints[0]+=3
                continue
            a,b=face(c['a']),face(c['b'])
            if c['type'] in ('mate','flush'):
                relation=call(fresh('relation'),'doc.Relations3d','AddPlanar',a,b,c['type']=='flush',array('Double',[x/1000 for x in c['a']['face']['contains']]),array('Double',[x/1000 for x in c['b']['face']['contains']]))
                call('',relation[1:],'FixedOffset',True,action='set');call('',relation[1:],'Offset',c.get('offset',0)/1000,action='set');call('',relation[1:],'NormalsAligned',c['type']=='flush',action='set')
            elif c['type']=='tangent':
                relation=call(fresh('relation'),'doc.Relations3d','AddTangent',a,b,array('Double',[x/1000 for x in c['a']['face']['contains']]),array('Double',[x/1000 for x in c['b']['face']['contains']]),0.0,c['solution']=='outside')
            else:relation=call(fresh('relation'),'doc.Relations3d','AddAngular',a,b,False,c.get('reverse2',False),occurrences[c['a']['component']],occurrences[c['b']['component']],math.radians(c['angle']),True,True,True)
            if c.get('angular_readback'):
                if (c['angle'],c.get('reverse2',False)) not in ((30,False),(30,True),(330,False)):
                    raise ValueError('Unmeasured Solid Edge angular angle/flip combination')
                call('','helpers','ReadAngular',relation,c.get('reverse2',False))
                call('','helpers','CardNote','Angular save/reopen is measured; solved angle and flip read-back are unverified. Runtime checks must pass; this is not a locked joint.')
            joints.append((relation,{'mate':'planar','flush':'planar','angle':'angular','tangent':'tangent'}[c['type']],c.get('offset',0)/1000,math.radians(c.get('angle',0)),c['type']=='flush'))
            joint_parts[relation]={c['a']['component'],c['b']['component']}
            if c.get('name'):named[c['name']]=relation
    # A relationship of a suppressed part stays in the file but has no geometry to read (GetElement1 raises E_FAIL on Solid Edge 2026).
    hidden=[j for j in joints if joint_parts.get(j[0],set())&suppressed]
    joints=[j for j in joints if j not in hidden]
    for relation,kind,offset,angle,aligned in joints:
        call('','helpers','CheckJoint',relation,kind,offset,angle,aligned)
    key=None if is_sub else answer_key(design['id']) or pattern_key(design)
    if key and key.get('external_refs'):
        files=[o['insert']['recipe']+'.par' for o in design['ops'] if 'insert' in o]
        call('','helpers','CardNote','every part is already its own file link: placed from '+' and '.join(files))
    if key:
        # The answer key's free motion, proved by moving each top-level occurrence (a locked coordinate snaps back).
        if key.get('dof_scored',True):
            for name,occurrence in occurrences.items():
                if name in grounds or name in suppressed or kinds.get(name)=='mirror':continue
                free=key['free'].get(name,{'rot':[],'trans':[]})
                call('','helpers','CheckFree',occurrence,name,''.join(free['rot']),''.join(free['trans']))
            # Parts inside the subassemblies of a design with a flexible one (A24): each part that is not grounded in its
            # sub, free as the key says (pair2/pin) or locked when its sub is rigid.
            if any('flexible' in o for o in design['ops']):
                subs=subassemblies(design);flexible={o['flexible']['component'] for o in design['ops'] if 'flexible' in o}
                call('','helpers','CardNote',_NOTE_FLEXIBLE)
                for o in design['ops']:
                    i=o.get('insert')
                    if not i or i.get('kind')!='sub':continue
                    for index,child in enumerate([c for c in subs[i['recipe']] if 'insert' in c],1):
                        if child['insert'].get('grounded'):continue
                        path=i['name']+'/'+child['insert']['name'];free=key['free'].get(path,{'rot':[],'trans':[]})
                        call('','helpers','CheckFreeInSub',occurrences[i['name']],index,path,''.join(free['rot']),''.join(free['trans']),i['name'] in flexible)
        # Every leaf part's placement in the top assembly (t in mm, R row-major), with the key's scoring flags.
        flat=[]
        for leaf in key['instances']:
            if leaf.get('suppressed'):continue
            check_t=key.get('score_t',True);check_r=key.get('score_R',True) and leaf.get('R_scored',True)
            flat+=list(leaf['t'])+[v for row in leaf['R'] for v in row]+[1.0 if check_t else 0.0,1.0 if check_r else 0.0]
        call('','helpers','CheckPlacements','@doc',array('Double',[float(v) for v in flat]))
        if key.get('probes'):
            call('','helpers','CheckProbes','@doc',array('Double',[float(v) for x,y,z,side in key['probes'] for v in (x,y,z,1.0 if side=='in' else 0.0)]))
    if extra_components[0]:
        # With a pattern, the distinct top-level occurrences: every placed one plus each copy.
        call('','helpers','CheckDistinctOccurrences','@doc',len(occurrences)+sum(q['count']-1 for q in patterns_of(design)))
    # Measured on Solid Edge 2026: Occurrences lists pattern copies once or twice (A07a 4, A07b 7, A21a 5), so with a pattern the
    # count is not checked (-1) and the placement check proves every copy.
    components=-1 if extra_components[0] else len(occurrences)+extra_components[0]-len(suppressed)
    call('','helpers','CheckAssembly','@doc',components,len(grounds)+len(joints)+len(hidden)+fusion_relations[0]+point_joints[0]+len([o for o in design['ops'] if 'suppress_relation' in o]),
         len(joints)+fusion_relations[0]+point_joints[0])
    return commands



def arc_points(entity):
    """(center, start, end) of an arc, counter-clockwise from start to end as the sketch call needs."""
    if 'through' not in entity:return entity['c'],entity['a'],entity['b']
    (ax,ay,z),(bx,by,_),(cx,cy,_)=entity['a'],entity['through'],entity['b']
    d=2*(ax*(by-cy)+bx*(cy-ay)+cx*(ay-by))
    if abs(d)<1e-12:raise ValueError('arc points are collinear')
    ux=((ax*ax+ay*ay)*(by-cy)+(bx*bx+by*by)*(cy-ay)+(cx*cx+cy*cy)*(ay-by))/d
    uy=((ax*ax+ay*ay)*(cx-bx)+(bx*bx+by*by)*(ax-cx)+(cx*cx+cy*cy)*(bx-ax))/d
    counter_clockwise=(bx-ax)*(cy-by)-(by-ay)*(cx-bx)>0
    centre=[round(ux,9),round(uy,9),z]
    return (centre,entity['a'],entity['b']) if counter_clockwise else (centre,entity['b'],entity['a'])


def filleted_rectangle(rect,fillets):
    """A centered rectangle with sketch fillets at named corners, as lines and tangent arcs."""
    cx,cy,z=rect['c'];w,h=rect['w']/2,rect['h']/2
    corners=[(cx-w,cy-h),(cx+w,cy-h),(cx+w,cy+h),(cx-w,cy+h)]
    radii=[0]*4
    for f in fillets:
        match=[i for i,c in enumerate(corners) if abs(c[0]-f['at'][0])<1e-9 and abs(c[1]-f['at'][1])<1e-9]
        if len(match)!=1:raise ValueError('sketch fillet does not name one rectangle corner')
        radii[match[0]]=f['r']
    def unit(a,b):
        n=math.hypot(b[0]-a[0],b[1]-a[1]);return ((b[0]-a[0])/n,(b[1]-a[1])/n)
    arrive,leave,arcs=[],[],[]
    for i,c in enumerate(corners):
        before,after=corners[i-1],corners[(i+1)%4];r=radii[i]
        ub,ua=unit(c,before),unit(c,after)
        arrive.append([c[0]+r*ub[0],c[1]+r*ub[1],z]);leave.append([c[0]+r*ua[0],c[1]+r*ua[1],z])
        arcs.append([c[0]+r*(ub[0]+ua[0]),c[1]+r*(ub[1]+ua[1]),z])
    result=[]
    for i in range(4):
        if radii[i]:result.append(dict(type='arc',c=arcs[i],a=arrive[i],b=leave[i]))
        result.append(dict(type='line',a=leave[i],b=arrive[(i+1)%4]))
    return result


def extrusion_box(ops,index):
    """(x1,y1,x2,y2,z1,z2) in mm of an extrusion on the XY plane without a face or offset, else None."""
    o=ops[index];profile=o.get('profile','last')
    if isinstance(profile,str):
        k=index-1
        while k>=0 and not (ops[k]['type']=='sketch' and (profile=='last' or ops[k].get('name')==profile)):k-=1
        if k<0:return None
        sketch_op=ops[k]
        if sketch_op.get('on_face') or sketch_op.get('plane','XY')!='XY':return None
        points=[]
        for e in sketch_op['entities']:
            if e['type'] in ('rect_2pt','rect_center'):
                if e['type']=='rect_2pt':points+=[e['p1'][:2],e['p2'][:2]]
                else:points+=[[e['c'][0]-e['w']/2,e['c'][1]-e['h']/2],[e['c'][0]+e['w']/2,e['c'][1]+e['h']/2]]
            elif e['type']=='circle':points+=[[e['c'][0]-e['r'],e['c'][1]-e['r']],[e['c'][0]+e['r'],e['c'][1]+e['r']]]
            else:return None
    else:
        try:groups=pick_groups(ops,index)
        except ValueError:return None
        points=[]
        for group in groups:
            for e in group:
                if e['type']=='polygon':points+=[q[:2] for q in e['pts']]
                else:points+=[[e['c'][0]-e['r'],e['c'][1]-e['r']],[e['c'][0]+e['r'],e['c'][1]+e['r']]]
    d=o.get('distance',0);direction=o.get('direction','+')
    z=(-d/2,d/2) if direction in ('sym','symmetric','both') else (-d,0) if direction=='-' else (0,d)
    return (min(q[0] for q in points),min(q[1] for q in points),max(q[0] for q in points),max(q[1] for q in points),z[0],z[1])


def separate_solid(ops,index):
    """True when a New Solid extrusion touches no earlier extrusion, so joining it makes the same part."""
    box=extrusion_box(ops,index)
    if box is None:return False
    for k in range(index):
        if ops[k]['type']=='extrude':
            other=extrusion_box(ops,k)
            if other is None:return False
            lows,highs=(0,1,4),(2,3,5)
            if all(box[l]<other[h] and other[l]<box[h] for l,h in zip(lows,highs)) or all(box[l]<=other[h] and other[l]<=box[h] for l,h in zip(lows,highs)):return False
    return True


def loop_box(entity):
    t=entity['type']
    if t in ('rect_2pt','rect_center'):
        if t=='rect_2pt':x1,y1,x2,y2=entity['p1'][0],entity['p1'][1],entity['p2'][0],entity['p2'][1]
        else:x1,y1,x2,y2=entity['c'][0]-entity['w']/2,entity['c'][1]-entity['h']/2,entity['c'][0]+entity['w']/2,entity['c'][1]+entity['h']/2
        return (min(x1,x2),min(y1,y2),max(x1,x2),max(y1,y2))
    if t=='circle':return (entity['c'][0]-entity['r'],entity['c'][1]-entity['r'],entity['c'][0]+entity['r'],entity['c'][1]+entity['r'])
    if t=='polygon':return (min(q[0] for q in entity['pts']),min(q[1] for q in entity['pts']),max(q[0] for q in entity['pts']),max(q[1] for q in entity['pts']))
    return None


def nested_loops(entities):
    boxes=[loop_box(e) for e in entities if not e.get('construction')]
    boxes=[b for b in boxes if b is not None]
    return any(a is not b and a[0]<=b[0] and a[1]<=b[1] and b[2]<=a[2] and b[3]<=a[3] and a!=b for a in boxes for b in boxes)


def pick_sketch_index(ops,index):
    """The sketch an extrusion's region pick refers to: the one it names, else the nearest one before it."""
    spec=ops[index]['profile']
    name=(spec[0] if isinstance(spec,list) else spec).get('sketch')
    for k in range(index-1,-1,-1):
        if ops[k]['type']=='sketch' and (name is None or ops[k].get('name')==name):return k
    raise ValueError('A region pick names a sketch that is not in the recipe')


def pick_groups(ops,index):
    """Profiles (each a list of loop entities) that are the regions picked by ops[index]."""
    sketch_op=ops[pick_sketch_index(ops,index)]
    if sketch_op.get('on_face') or sketch_op.get('plane','XY')!='XY':raise ValueError('Region picks are rebuilt for sketches on the XY plane only')
    return region_profiles(sketch_op['entities'],ops[index]['profile'])


def plan(design):
    """Calls emitted verbatim in VB and checked by the strict recording mock.

    @name references a local. Array/enum/coordinate descriptors retain COM types.
    helpers are small native geometry adapters, implemented in the emitted module.
    """
    if reason(design):
        return []
    if any(o['type']=='drawing' for o in design['ops']):return []
    if design['ops'] and design['ops'][0]['type']=='assembly':return assembly_plan(design)
    if any(o['type']=='app_specific' and o['op']=='parameter' for o in design['ops']) and not any(o['type']=='thread' for o in design['ops']):
        parameter,sketch_op,extrude_op=design['ops']
        entity=sketch_op['entities'][0]
        if sketch_op['plane']!='XY' or entity['type']!='rect_center' or extrude_op['op']!='new' or extrude_op['direction']!='+':raise ValueError('Unsupported parametric plate semantics')
        return [['model','helpers','ParametricPlate',['@doc',parameter['params']['name'],parameter['params']['value'],entity['h'],extrude_op['distance'],extrude_op['distance_expression']],'call'],
                ['','helpers','CheckFeature',['@doc','@model',0.0,'add','parametric plate',True],'call']]

    ops=ops_of(design)
    commands, names, features = CommandPlan(), {}, {}
    profile_planes, profile_axes, profile_origins = {}, {}, {}
    sketch_entities={}
    paths3d=set()
    serial = [0]
    model_slots={'model'}   # the slots that hold a Model (more are added for the design bodies a cut chooses)
    owner={}                # feature name -> the slot of the model it lives in
    def call(dest, receiver, member, *args, action='call'):
        # A thread is cosmetic or physical; the volume need not change, so it has its own read-back (CheckThread).
        creates = member.startswith('Add') and (receiver == 'doc.Models' or receiver.split('.')[0] in model_slots) and not receiver.endswith('.Threads')
        if creates:
            label = receiver+'.'+member
            before = fresh('volume')
            commands.append([before, 'helpers', 'BodyVolume', ['@doc'], 'call'])
        commands.append([dest, receiver, member, list(args), action])
        if creates:
            effect = 'add' if receiver == 'doc.Models' or receiver.endswith(('Protrusions', 'Flanges')) else 'change'
            if receiver.endswith(('.Patterns','.MirrorCopies')):
                source_array=args[1 if receiver.endswith('.Patterns') else 2]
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
    planes={}
    def plane(spec, on_face=None):
        if isinstance(spec,dict) and not on_face and 'angle' not in spec:
            key=json.dumps(spec,sort_keys=True)
            if key not in planes:planes[key]=plane_new(spec,on_face)
            return planes[key]
        return plane_new(spec,on_face)
    def plane_new(spec, on_face=None):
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
    construction_line=[]
    def sketch(o, hole=False):
        rp=plane(o.get('plane','XY'),o.get('on_face'))
        ps=call(fresh('ps'),'doc.ProfileSets','Add')
        p=call(fresh('profile'),ps[1:]+'.Profiles','Add',rp)
        chain=[]
        # Several closed loops in one profile (two rectangles, a hole circle in a rectangle) or construction lines
        # are not one chain: they take the plain closed-profile check and are never linked end to end.
        multi_loop=sum(e['type'] in ('rect_center','rect_2pt','circle','polygon') for e in o['entities'])>1 or any(e.get('construction') for e in o['entities'])
        entities=filleted_rectangle(o['entities'][0],o['fillets']) if o.get('fillets') else o['entities']
        for entity in entities:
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
            elif kind=='spline':
                # Measured on Solid Edge 2026: AddByPointsWithCloseOption(order 4, n points, ..., True) makes one smooth closed curve.
                pts=entity['pts']
                call(fresh('spline'),receiver+'.BSplineCurves2d','AddByPointsWithCloseOption',4,len(pts),array('Double',[coord(p,q,i) for q in pts for i in (0,1)]),True)
            elif kind=='polygon':
                pts=entity['pts'];n=len(pts)
                lines=[call(fresh('line'),receiver+'.Lines2d','AddBy2Points',*ptargs(p,pts[i],pts[(i+1)%n])) for i in range(n)]
                for i in range(n):call('',receiver+'.Relations2d','AddKeypoint',lines[i],1,lines[(i+1)%n],0)
                # Every other side fixed plus the corner joints fix all the sides of an even polygon exactly.
                for line in lines[0:n-(n%2):2]:call('',receiver+'.Relations2d','AddFix',line)
            elif kind=='circle':
                e=call(fresh('circle'),receiver+'.Circles2d','AddByCenterRadius',*ptargs(p,entity['c']),entity['r']/1000)
                call('',receiver+'.Relations2d','AddFix',e)
                if o.get('dims'):
                    call('',receiver+'.Dimensions','Constraint',False,action='set')
                    call(fresh('dimension'),receiver+'.Dimensions','AddCircularDiameter',e)
            elif kind=='line':
                e=call(fresh('line'),receiver+'.Lines2d','AddBy2Points',*ptargs(p,entity['a'],entity['b']))
                # Measured on Solid Edge 2026 (Solid Edge 2026): the 2D line has no Construction member; the profile's
                # ToggleConstruction command makes it a construction line (IsConstructionElement reads True).
                if entity.get('construction'):
                    call('',p[1:],'ToggleConstruction',e);construction_line.append(e)
                if (o.get('open') or o.get('project')) and not multi_loop:chain.append((e,kind))
                else:call('',receiver+'.Relations2d','AddFix',e)
                if o.get('dims') and not entity.get('construction'):
                    call('',receiver+'.Dimensions','Constraint',False,action='set')
                    call(fresh('dimension'),receiver+'.Dimensions','AddLength',e)
            elif kind=='arc':
                centre,start,end=arc_points(entity)
                e=call(fresh('arc'),receiver+'.Arcs2d','AddByCenterStartEnd',*ptargs(p,centre,start,end))
                if o.get('open'):chain.append((e,kind))
                else:call('',receiver+'.Relations2d','AddFix',e)
                if o.get('dims'):
                    call('',receiver+'.Dimensions','Constraint',False,action='set')
                    call(fresh('dimension'),receiver+'.Dimensions','AddCircularDiameter',e)
            elif kind=='point':
                call(fresh('point'),receiver+('.Holes2d' if hole else '.Points2d'),'Add',*ptargs(p,entity.get('p',entity.get('at'))))
        if chain:
            for (previous,pkind),(current,ckind) in zip(chain,chain[1:]):
                call('',p[1:]+'.Relations2d','AddKeypoint',previous,2 if pkind=='arc' else 1,current,1 if ckind=='arc' else 0)
            # Fix the first primitive; keypoints keep a single ordered trace.
            call('',p[1:]+'.Relations2d','AddFix',chain[0][0])
        # Single-chain validation is essential: End(8) alone sweeps only the
        # first disconnected segment on the installed 2026 kernel.
        # Loops inside loops (a hole circle in a rectangle) are valid for the closed check only when nesting is allowed
        # (measured on Solid Edge 2026: the closed check alone returns -113 for a ring, closed plus allow-nested returns 0).
        if o.get('coil') and o['coil'].get('size_type')!='spiral':
            axis=o['coil']['axis']
            if isinstance(axis,dict):axis_line=construction_line[0]
            else:
                points={'X':([0,0,0],[100,0,0]),'Y':([0,0,0],[0,100,0])}[axis]
                axis_line=call(fresh('axisline'),p[1:]+'.Lines2d','AddBy2Points',*ptargs(p,*points))
            names['coil axis']=call(fresh('axis'),p[1:],'SetAxisOfRevolution',axis_line)
        if o.get('project'):
            # Measured on Solid Edge 2026: ProjectEdge adds the model edge as a line of the sketch that closes the three drawn lines.
            # End reports the profile as open (-103) before the extrusion reads it, so it is only called, not enforced.
            call('',p[1:],'ProjectEdge',select(o['project'][0]))
            call(fresh('validation'),p[1:],'End',1)
        else:call(fresh('validation'),p[1:],'End',12 if o.get('open') and not multi_loop else 8193 if nested_loops(entities) else 1,action='validate')
        call('',p[1:],'Visible',False,action='set')
        profile_planes[p]=rp
        sketch_entities[p]=entities
        spec=o.get('plane','XY')
        normal=o['on_face']['face']['normal'][-1] if o.get('on_face') else {'XY':'Z','XZ':'Y','YZ':'X'}[spec] if isinstance(spec,str) else spec.get('normal',{'XY':'Z','XZ':'Y','YZ':'X'}[spec.get('base','XY')])
        profile_axes[p]='XYZ'.index(normal)
        # Periodic sections permit (0,0); polygon sections need a traverse point
        # on the boundary, expressed in that profile's own coordinates.
        first=entities[0]
        origin=None
        if first['type']=='rect_center':
            origin=first['c'].copy()
            axes=[i for i in range(3) if i!=profile_axes[p]]
            for i,v in zip(axes,(first['w'],first['h'])):origin[i]-=v/2
        elif first['type']=='rect_2pt':origin=first['p1']
        elif first['type']=='polygon':origin=first['pts'][0]
        elif first['type'] in ('line','arc'):origin=first['a']
        profile_origins[p]=array('Double',[coord(p,origin,i) for i in (0,1)] if origin is not None else [0,0])
        names[o.get('name','last')]=p;names['last']=p
        return p,rp
    # A sketch whose regions are only picked by later extrusions is never drawn: each picked region is drawn as a
    # profile of its own where it is extruded (Solid Edge extrudes every closed region of a profile).
    picked_sketches=set();extruded=False;multi=multibody(ops)
    for index,o in enumerate(ops):
        if o['type']=='extrude' and isinstance(o.get('profile'),(dict,list)) and design.get('id') not in WHOLE_PROFILE_PICKS:
            picked_sketches.add(pick_sketch_index(ops,index))
    for index,o in enumerate(ops):
        commands.operation = operation_name(index,o)
        t=o['type']; feature=None
        if t=='sketch' and index in picked_sketches:continue
        if t=='sketch':
            o=dict(o)
            if any(x.get('path')==o.get('name') for x in ops[index+1:]):o['open']=True
            if any(x['type']=='extrude' and x.get('surface') and x.get('profile','last') in ('last',o.get('name')) for x in ops[index+1:index+2]):o['open']=True
            following=[x for x in ops[index+1:] if x['type']=='app_specific' and x['op']=='coil']
            if following:o['coil']=following[0]['params']
            if index+1<len(design['ops']) and design['ops'][index+1]['type']=='sheetmetal' and design['ops'][index+1]['action']=='contour_flange':o['open']=True
            p,rp=sketch(o)
        elif t=='sheetmetal':
            a=o['app']
            if o['action']=='base_flange':
                sheet_settings=a
                for key,value in [('seSheetMetalGlobalMaterialThickness',a['thickness']/1000),('seSheetMetalGlobalBendRadius',a['bend_radius']/1000),('seSheetMetalGlobalNeutralFactor',a['k_factor'])]:
                    call('', 'doc','SetGlobalParameter',enum(key,'SheetMetalGlobalConstants'),value)
                call('model','doc.Models','AddBaseTab',names[a.get('profile','last')],{'side':[profile_planes[names[a.get('profile','last')]],profile_axes[names[a.get('profile','last')]],2]})
            elif o['action']=='contour_flange' and 'edge' not in a:
                # Contour Flange as the first feature: the open profile plus a finite width along the sketch plane's
                # normal. Measured on a real Solid Edge 2026 (Solid Edge 2026, 2026-11-22): the thickness side cannot be left out (the call
                # needs it); left puts the sheet inside the corner (x 0..50, z 0..30), and projection left runs the width along +Y. CheckContourBase checks the volume and the
                # bounds against the independent cross-section of an L with the requested radius.
                sheet_settings=a
                for key,value in [('seSheetMetalGlobalMaterialThickness',a['thickness']/1000),('seSheetMetalGlobalBendRadius',a['bend_radius']/1000),('seSheetMetalGlobalNeutralFactor',a['k_factor'])]:
                    call('', 'doc','SetGlobalParameter',enum(key,'SheetMetalGlobalConstants'),value)
                cp=names[a.get('profile','last')];missing={'missing':True}
                ents=sketch_entities[cp]
                legs=[math.dist(e['a'],e['b'])/1000 for e in ents]
                call('model','doc.Models','AddBaseContourFlange',cp,enum('igLeft'),enum('igFinite'),enum('igLeft'),a['width']/1000,a['bend_radius']/1000,a['k_factor'],*([missing]*11))
                call('model','doc.Models','Item',1)
                call('','helpers','CheckContourBase','@doc','@model',legs[0],legs[1],a['width']/1000,a['thickness']/1000,a['bend_radius']/1000)
            elif o['action']=='contour_flange':
                # Reflected ContourFlanges.AddEx: 28 arguments; positions 0..10 are required.
                # Both variants are ordered; their lip lengths differ, not their modeling mode.
                cp=names[a.get('profile','last')];edge=select(a['edge']);missing={'missing':True}
                feature=call(fresh('contour'),'model.ContourFlanges','AddEx',cp,
                             enum('igToEndOfEdge'),enum('igRight'),0.1,edge,0,
                             sheet_settings['bend_radius']/1000,enum('igRectangularBendRelief'),
                             .003,.004,enum('igBendOnlyCornerRelief'),sheet_settings['k_factor'],
                             enum('igNFType'),*([missing]*14),array('Edge',[edge]))
                call('','helpers','CardNote','Solid Edge 2026: the edge-attached contour flange has no finished live run yet. Unblock: inspect the wall and the lip by hand.')
            elif o['action']=='unfold':
                call(fresh('unbend'),'model.Unbends','Add',select(a['stationary_face']),helper('bend','BendFace','@model'))
            elif o['action']=='refold':
                # Measured on Solid Edge 2026 (Solid Edge 2026, 2026-11-23): Rebends.Add takes ONE face, the flat face of the unfolded bend
                # zone (a face of the Unbend feature or of the unbent sheet does nothing: Rebends.Count stays 0); the whole bend folds back
                # (S11a flat 15390.619 mm3, y to 76.953 -> 15428.319 mm3, z to 20).
                call(fresh('rebend'),'model.Rebends','Add',helper('bend','FlatBendFace','@model',sheet_settings['thickness']/1000))
            elif o['action']=='cut':
                cp=names[a.get('profile','last')]
                feature=call(fresh('feature'),'model.ExtrudedCutouts','AddThroughAll',cp,1,{'side':[profile_planes[cp],profile_axes[cp],1]})
            elif o['action']=='hem':
                before=helper('volume','BodyVolume','@doc')
                gap=a.get('gap','default');length=a.get('length','default')
                feature=helper('hem','MakeHem','@doc','@model',a['hem_type'],a['direction'],-1.0 if gap=='default' else gap/1000,-1.0 if length=='default' else length/1000,sheet_settings['thickness']/1000,sheet_settings['k_factor'])
                call('','helpers','CheckFeature','@doc',feature,before,'add','hem',False)
            elif o['action']=='flat_pattern':
                call('','helpers','MakeFlatPattern','@doc','@model')
            elif o['action']=='corner_round':
                edges=[select({'edge':{'through':[c[0],c[1],sheet_settings['thickness']/2],'dir':'Z'}}) for c in a['corners']]
                feature=call(fresh('round'),'model.Rounds','Add',len(edges),array('Edge',edges),array('Double',[a['r']/1000]*len(edges)))
            elif len(a.get('edges',[]))==2:
                before=helper('volume','BodyVolume','@doc')
                feature=helper('corner','MultiFlange','@doc','@model',json.dumps(a,separators=(',',':')),sheet_settings['thickness']/1000,sheet_settings['bend_radius']/1000,sheet_settings['k_factor'])
                call('','helpers','CheckFeature','@doc',feature,before,'add','multi-edge flange',False)
            else:
                edge=select(a['edges'][0]);missing={'missing':True}
                # Flange projection is relative to the selected sheet edge, not an
                # extrusion's profile-plane side. For the supported XY tab, the
                # upper X edge projects up with igLeft; reverse uses igRight.
                if a['direction'] not in ('+Z','-Z'):
                    raise ValueError('Unsupported flange direction '+a['direction'])
                # Real Solid Edge 2026 (Solid Edge 2026, 2026-11-22): a single-edge Flanges.Add in ordered mode makes a failed
                # feature with no geometry. MultiEdgeFlanges.Add works for one edge, partial width included; its
                # FlangeSide value 2 rises +Z (1 the other way). Radius and neutral factor come from the document
                # sheet rules set above. Arguments: count, edges, side, length, thickness side, radius, dimension
                # side, bend relief type, five unused, angle, extent, width, eight unused.
                flange_side=2 if a['direction']=='+Z' else 1
                relief_type=missing
                if a.get('bend_relief','default') in ('round','square'):
                    relief_type=enum('seFlangeBendReliefRound' if a['bend_relief']=='round' else 'seFlangeBendReliefSquare','FlangeFeatureConstants')
                # Real run on Solid Edge 2026 (2026-11-22): the height is measured to the flange top, so with the argument left
                # out a 20 flange on a 2 sheet rose to 22. DimSide = the outside-dimension value measures from the
                # outer face of the base (20 -> z 20, the recipes' numbers); the inside-dimension value is the
                # alternative datum (S02d: 20 from the inner face -> z 22). A side value in that argument fails.
                dim_side=enum('igOutsideDimension') if a.get('height_datum','default')=='default' else enum('igInsideDimension')
                # Partial width: the from-end extents count from the edge's own start/end vertex, so the helpers pick
                # the type and the two numbers from the edge orientation; PartialFlange then checks the extent on the
                # faces of the body. width: start-from-end or end-from-end (offset, width); offset: both ends.
                width_type=a.get('width_type')
                if width_type=='width':first,second=a['offset']/1000,a['width']/1000
                elif width_type=='offset':first,second=a['offset1']/1000,a['offset2']/1000
                if width_type in ('width','offset'):
                    extent=helper('extent','FlangeExtent',edge,width_type)
                    width_arg=helper('width1','FlangeWidth1',edge,width_type,first,second)
                    width2_arg=helper('width2','FlangeWidth2',edge,width_type,first,second)
                else:extent,width_arg,width2_arg=enum('igFlangeFullEdge'),missing,missing
                helper('diagnostic','FlangeDiagnostic','@model',a['direction'],edge,flange_side,a['height']/1000,sheet_settings['bend_radius']/1000,sheet_settings['k_factor'],math.radians(a['angle']))
                feature=call(fresh('flange'),'model.MultiEdgeFlanges','Add',1,array('Object',[edge]),flange_side,a['height']/1000,enum('igOutside') if a.get('bend_position','default')!='default' else missing,missing,dim_side,relief_type,*([missing]*7),math.radians(a['angle']),extent,width_arg,width2_arg,*([missing]*7))
                if a.get('width_type')=='width':
                    call('','helpers','PartialFlange','@doc','@model',a['offset']/1000,a['width']/1000,-1.0)
                elif a.get('width_type')=='offset':
                    call('','helpers','PartialFlange','@doc','@model',a['offset1']/1000,-1.0,a['offset2']/1000)
                if any(k in a for k in ('bend_relief','bend_relief_width','bend_relief_depth')):
                    width=a.get('bend_relief_width','default');depth=a.get('bend_relief_depth','default')
                    call('','helpers','FlangeRelief',feature,a.get('bend_relief','default'),-1.0 if width=='default' else width/1000,-1.0 if depth=='default' else depth/1000)
        elif t=='extrude':
            if isinstance(o.get('profile','last'),str):p=names[o['profile']]
            elif design.get('id') in WHOLE_PROFILE_PICKS:p=names['last']
            else:
                # Separate groups are loops of one profile: measured on Solid Edge 2026, several profiles from different profile sets
                # extrude only the first one, while several loops of one profile all extrude.
                p=sketch(dict(type='sketch',plane='XY',entities=[loop for group in pick_groups(ops,index) for loop in group]))[0]
            side=3 if o.get('direction') in ('sym','symmetric','both') or o.get('symmetric') else 1 if o.get('direction')=='-' else 2
            rp=profile_planes[p]
            side={'side':[rp,'XYZ'.index(o['axis']) if 'axis' in o else profile_axes[p],side]}
            if o.get('surface'):
                # Measured on Solid Edge 2026: an extruded construction surface is a valid split tool when its body is passed.
                names[o.get('name','surface')]=helper('surface','SurfaceBody','@doc',p,side,o['distance']/1000)
                continue
            op=o['op'];extent=o['extent'];collection='model.ExtrudedCutouts' if op=='cut' else 'model.ExtrudedProtrusions'
            if op in ('new','intersect') and extruded and extent=='distance' and (multi or not separate_solid(ops,index)):
                # An overlapping New Solid is a second separate body (measured on Solid Edge 2026: Models.AddBody first); Intersect
                # makes that second body and keeps only the overlap of the two.
                call('','helpers','NewBody','@doc','Body'+str(index))
                call('model','doc.Models','AddFiniteExtrudedProtrusion',1,array('Profile',[p]),side,o['distance']/1000)
                if op=='intersect':
                    before=helper('volume','BodyVolume','@doc')
                    call('','helpers','IntersectBodies','@doc',1,2)
                    call('','helpers','CheckFeature','@doc','@model',before,'change','intersect',True)
            elif op=='new' and not extruded and o.get('direction')=='two_sides':
                before=helper('volume','BodyVolume','@doc')
                call('model','helpers','ExtrudeTwoSided','@doc',p,o['distance']/1000,o['distance2']/1000)
                call('','helpers','CheckFeature','@doc','@model',before,'add','two-sided extrusion',True)
                feature=call(fresh('feature'),'model.ExtrudedProtrusions','Item',1)
            elif op=='new' and not extruded and extent in ('between','to_face'):
                # Measured on Solid Edge 2026: the finite extrusion takes the from and to planes after its distance.
                to_plane=plane(o['to_plane'])
                from_plane=plane(o['from_plane']) if 'from_plane' in o else rp
                call('model','doc.Models','AddFiniteExtrudedProtrusion',1,array('Profile',[p]),side,o.get('distance',0)/1000,{'missing':True},{'missing':True},from_plane,to_plane)
                feature=call(fresh('feature'),'model.ExtrudedProtrusions','Item',1)
            elif op=='new' and extent=='distance' and not extruded:
                call('model','doc.Models','AddFiniteExtrudedProtrusion',1,array('Profile',[p]),side,o['distance']/1000)
                feature=call(fresh('feature'),'model.ExtrudedProtrusions','Item',1)
                if o.get('taper'):
                    # Measured on Solid Edge 2026: a draft treatment on the first direction; the inside side narrows (E01f -5 gives 5572.76).
                    before=helper('volume','BodyVolume','@doc')
                    call('','helpers','TaperExtrusion','@doc',feature,math.radians(abs(o['taper'])),o['taper']<0)
                    call('','helpers','CheckFeature','@doc','@model',before,'change','taper',True)
            elif op=='cut' and multi:
                # A cut that chooses its design bodies (measured API: ExtrudedCutouts.AddThroughAllMultiBody / AddFiniteMultiBody take the body
                # array last). The cut lives in the first chosen body's model; CheckBodyScope reads the chosen bodies back from the feature.
                targets=cut_targets(ops,index)
                slot=call(fresh('bodymodel'),'doc.Models','Item',targets[0])[1:];model_slots.add(slot)
                chosen=array('Body',[helper('bodyof','BodyOf','@doc',k) for k in targets])
                if extent=='through_all':feature=call(fresh('feature'),slot+'.ExtrudedCutouts','AddThroughAllMultiBody',1,array('Profile',[p]),1,side,len(targets),chosen)
                else:feature=call(fresh('feature'),slot+'.ExtrudedCutouts','AddFiniteMultiBody',1,array('Profile',[p]),1,side,o['distance']/1000,len(targets),chosen)
                call('','helpers','CheckBodyScope','@doc',feature,len(targets))
                owner[o.get('name','last')]=slot
            elif extent=='distance':feature=call(fresh('feature'),collection,'AddFinite',p,1,side,o['distance']/1000)
            elif extent=='through_all':feature=call(fresh('feature'),collection,'AddThroughAll',p,1,side)
            # P19 requires the native terminal reference; never use the curved-face finite fallback.
            elif extent=='to_face' and design['id']=='P19a':feature=call(fresh('feature'),collection,'AddFromTo',p,1,rp,select(o['to_face']))
            elif extent=='to_face':feature=call(fresh('feature'),'helpers','FromToFace','@model','ExtrudedCutouts' if op=='cut' else 'ExtrudedProtrusions',p,rp,select(o['to_face']),side)
            else:raise ValueError('extrusion extent '+extent)
            extruded=True
        elif t=='revolve':
            p=names[o.get('profile','last')]
            # Axis belongs to this profile; SetAxisOfRevolution returns a RefAxis.
            axispoints={'X':([0,0,0],[100,0,0]),'Y':([0,0,0],[0,100,0]),'Z':([0,0,0],[0,0,100])}[o['axis']]
            line=call(fresh('axisline'),p[1:]+'.Lines2d','AddBy2Points',*ptargs(p,*axispoints))
            axis=call(fresh('axis'),p[1:],'SetAxisOfRevolution',line)
            if o['op']=='new':
                call('model','doc.Models','AddFiniteRevolvedProtrusion',1,array('Profile',[p]),axis,1 if o.get('direction')=='-' else 2,math.radians(o['angle']))
                feature=call(fresh('feature'),'model.RevolvedProtrusions','Item',1)
            else:feature=call(fresh('feature'),'model.'+('RevolvedCutouts' if o['op']=='cut' else 'RevolvedProtrusions'),'AddFinite',p,axis,1,1 if o.get('direction')=='-' else 2,math.radians(o['angle']))
        elif t=='hole':
            # Measured on Solid Edge 2026 (F04e): HoleDataCollection.Add takes the drill-point angle in DEGREES; 2.059 (118 degrees in radians)
            # made a 2-degree tip that ran through the bottom (5805.888 mm3 instead of 5872.36).
            # The countersink angle in the same call is not used by any recipe yet and has not been measured.
            p,rp=sketch(dict(plane='XY',on_face=o['on_face'],entities=[dict(type='point',p=o['at'])]),hole=True)
            data=call(fresh('holedata'),'doc.HoleDataCollection','Add',enum({'simple':'igRegularHole','counterbore':'igCounterboreHole','countersink':'igCountersinkHole'}[o['hole_type']]),o['dia']/1000,o.get('cb_dia',0)/1000,o.get('cb_depth',0)/1000,o.get('cs_dia',0)/1000,math.radians(o.get('cs_angle',0)),0 if o.get('tip','flat')=='flat' else o.get('tip_angle',118))
            if o.get('through_all'):feature=call(fresh('hole'),'model.Holes','AddThroughAll',p,1,data)
            elif 'depth' in o:feature=call(fresh('hole'),'model.Holes','AddFinite',p,1,o['depth']/1000,data)
            elif o.get('extent')=='to_face':
                # Holes.AddFromTo(profile, from face or plane, to face or plane, data): from the hole's own sketch plane to the picked face (F04d).
                feature=call(fresh('hole'),'model.Holes','AddFromTo',p,select(o['on_face']),select(o['to_face']),data)
            else:raise ValueError('hole extent '+str(o.get('extent')))
        elif t=='fillet':
            for g in o.get('groups',[o]):
                edges=[select(e) for e in g['edges']]
                feature=call(fresh('round'),'model.Rounds','Add',len(edges),array('Edge',edges),array('Double',[g['r']/1000]*len(edges)))
                # Round.Suppress (measured on Solid Edge 2026: get/set Boolean): the Round stays in the tree, switched off; SuppressRound
                # reads the state back, the Rounds count and the sharp edge (volume back up).
                if o.get('upstream_depth'):
                    call('', 'helpers', 'EditRoundBase', '@model', o['upstream_depth']/1000)
                if o.get('suppressed_in_tree'):call('','helpers','SuppressRound','@doc','@model',feature)
        elif t=='thread':
            spec=o['spec'];internal=bool(spec.get('internal'))
            first=next(x for x in ops if x['type']=='extrude');sketch_op=next(x for x in ops if x['type']=='sketch')
            hole=next((x for x in ops if x['type']=='hole'),None);top=first['distance']
            if internal:
                shape=sketch_op['entities'][0];diameter=hole['dia'];end_at=[shape['c'][0]+shape['w']/2-1,shape['c'][1]]
            else:
                shape=sketch_op['entities'][0];diameter=2*shape['r'];end_at=shape['c'][:2]
            nominal=spec['size']*(25.4 if spec['profile'].startswith('ANSI') else 1)/1000
            face=select(o['face']);end=helper('face','FaceAt','@model',end_at[0]/1000,end_at[1]/1000,top/1000,0,0,1)
            data=helper('threaddata','ThreadData','@doc',spec['designation'],spec['class'],nominal,diameter/1000,internal,-1.0 if spec.get('full_length',True) else spec['length']/1000,spec.get('offset',0)/1000,spec.get('hand','right')=='left')
            faces_before=helper('facecount','FaceCount','@doc');volume_before=helper('volume','BodyVolume','@doc')
            # Threads.AddEx(HoleData, NumberOfCylinders, CylinderArray, CylinderEndArray, bPhysicalThread, Reserved1, Reserved2): the cylinder
            # face and the end face the thread starts from.
            feature=call(fresh('thread'),'model.Threads','AddEx',data,1,array('Face',[face]),array('Face',[end]),bool(spec['modeled']),{'missing':True},{'missing':True})
            call('','helpers','CheckThread','@doc','@model',feature,data,spec['designation'],bool(spec['modeled']),faces_before,volume_before)
            if spec.get('length_expression'):
                call('','helpers','CardNote','Solid Edge 2026: thread length '+str(spec['length'])+' mm is set as a number; HoleData.set_ThreadDepth(Double) takes no formula, so '+spec['length_expression']+' is not bound by this builder. By hand: create/bind it, set it to 6 mm, verify the thread length changes, then restore 8 mm. Unblock: a measured thread-depth formula binding.')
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
            source,kind=features[o['feature']];a=array(kind,[source]);pattern_on=owner.get(o['feature'],'model')+'.Patterns';base=plane('XY' if o.get('axis','Z')=='Z' else {'X':'YZ','Y':'XZ'}[o['axis']])
            if t=='pattern_rect':
                d1,d2=o['dir1'],o.get('dir2',{'count':1,'spacing':o['dir1']['spacing']});angle=0 if d1['axis']=='X' else math.pi/2
                # Measured on Solid Edge 2026 (3 x 2 pattern): the reference index says which instance is the original hole. Index 5
                # puts the original at the +X end (X runs 0, -10, -20), index 2 at the +Y end (Y runs 0, -10).
                flips=(bool(d1.get('flip')),bool(d2.get('flip')))
                reference={(False,False):0,(True,False):5,(False,True):2}[flips]
                feature=call(fresh('pattern'),pattern_on,'AddByRectangular',1,a,base,d1['count'],d2['count'],d1['spacing']/1000,d2['spacing']/1000,angle,enum('sePatternFixedOffset','PatternOffsetTypeConstants'),reference)
                if any(flips):
                    hole=next(x for x in ops if x.get('name')==o['feature']);x0,y0=hole['at'][0]/1000,hole['at'][1]/1000
                    xs=[x0+(-1 if flips[0] else 1)*d1['spacing']/1000*i for i in range(d1['count'])];ys=[y0+(-1 if flips[1] else 1)*d2['spacing']/1000*i for i in range(d2['count'])]
                    call('','helpers','CheckHolePattern','@model',hole['dia']/1000,min(xs),max(xs),min(ys),max(ys))
            else:
                full=abs(o['angle'])==360;spacing=math.radians(o['angle'])/(o['count'] if full else o['count']-1)
                feature=call(fresh('pattern'),pattern_on,'AddByCircular',1,a,base,o['count'],spacing,array('Double',[0,0,0]),enum('sePatternFixedOffset','PatternOffsetTypeConstants'),enum('sePatternCurveLeftSide','PatternCurveAnchorSideConstants'),not full)
            call('','helpers','CheckPatternOccurrences',feature,d1['count']*d2['count'] if t=='pattern_rect' else o['count'])
        elif t=='sweep' and o['path'] in paths3d:
            # The path is a connected 3D polyline; the sweep follows the derived composite curve of its edges.
            before=fresh('volume')
            commands.append([before,'helpers','BodyVolume',['@doc'],'call'])
            commands.append(['model','helpers','Sweep3D',['@doc',names[o['path']],names[o['profile']]],'call'])
            commands.append(['','helpers','CheckFeature',['@doc','@model','@'+before,'add','doc.Models.AddSweptProtrusion',True],'call'])
            feature=call(fresh('feature'),'model.SweptProtrusions','Item',1)
        elif t in ('sweep','loft'):
            ps=[names[n] for n in (o['profiles'] if t=='loft' else [o['profile']])];n=len(ps)
            if t=='loft':
                call('', 'helpers', 'ValidateLoftSections', array('Profile',ps), array('Object',[profile_planes[p] for p in ps]))
            tail=[n,array('Profile',ps),array('Int32',[enum('igProfileBasedCrossSection')]*n),array('Object',[profile_origins[p] if t=='loft' else array('Double',[0,0]) for p in ps]),None,enum('igLeft'),enum('igNone'),0,None,enum('igNone'),0,None]  # Origins: one (u, v) Double pair per section (Solid Edge 2026 interop: Object); SegmentMaps: none
            if t=='sweep':args=[1,array('Profile',[names[o['path']]]),array('Int32',[enum('igProfileBasedCrossSection')])]+tail
            else:args=tail+[enum('igNone'),0,enum('igNone'),0]
            call('model','doc.Models','AddSweptProtrusion' if t=='sweep' else 'AddLoftedProtrusion',*args)
            feature=call(fresh('feature'),'model.'+('SweptProtrusions' if t=='sweep' else 'LoftedProtrusions'),'Item',1)
        elif t=='app_specific' and o['op']=='sketch3d':
            params=o['params'];points=[]
            for entity in params['entities']:
                if entity['type']!='line':raise ValueError('3D sketch supports connected lines only')
                if points and points[-3:]!=entity['a']:raise ValueError('3D sketch lines must form one connected chain')
                points.extend(entity['a'] if not points else [])
                points.extend(entity['b'])
            names[params['name']]=helper('path','Path3D','@doc',array('Double',[v/1000 for v in points]))
            paths3d.add(params['name'])
        elif t=='app_specific':
            params=o['params']
            if o['op']=='fill_pattern':
                source,kind=features[params['feature']]
                feature=call(fresh('pattern'),'model.Patterns','AddByFill',1,array(kind,[source]),1,array('Profile',[names[params['region']]]),enum('seRectangularFillMethod','FillPatternMethodConstants'),.01,.01,0.0,0.0,False,0.0,0.0)
                call('','helpers','CheckPatternOccurrences',feature,16)
            elif o['op']=='mirror':
                # A flange is mirrored through its multi-edge flange interface (real run on Solid Edge 2026: a plane at y 30 on the
                # reverse-normal side of the XZ plane, MultiEdgeFlange[] as the feature array: 15428.319 -> 18856.637 mm3).
                fs=[(features['last'][0],'MultiEdgeFlange') if n=='flange' and n not in features else features[n] for n in params['features']]
                rp=plane(params['plane'])
                kinds={k for _,k in fs}
                # The installed mixed-feature VARIANT path accepts Object[];
                # mirroring Pattern[] alone reports a failed/no-effect feature.
                feature=call(fresh('mirror'),'model.MirrorCopies','Add',rp,len(fs),array(fs[0][1] if len(kinds)==1 else 'Object',[f for f,_ in fs]))
            elif o['op']=='split':
                if params['method']=='solid':
                    call('','helpers','SplitBody','@doc','@model',plane(params['tool']) if isinstance(params['tool'],dict) else names[params['tool']])
                elif params['method']=='trim':
                    # Measured on Solid Edge 2026: a Boolean feature with the plane as tool and the subtract function removes one side
                    # of the plane (side 4 keeps x above the plane, side 5 keeps x below it).
                    before=helper('volume','BodyVolume','@doc')
                    call('','helpers','TrimBody','@model',plane(params['tool']),5 if params['remove'].startswith('+') else 4)
                    call('','helpers','CheckFeature','@doc','@model',before,'change','trim',True)
                elif params['method']=='face':
                    call('','helpers','SplitFaceBy','@model',select(params['faces'][0]),plane(params['tool']))
                else:raise ValueError('split method '+params['method'])
            elif o['op']=='coil':
                axis_name=names.get('coil axis')
                p=names['last'];sd=params['size_type']
                if sd=='spiral':
                    # Measured on Solid Edge 2026 (2026-11-24): the flat spiral is a spiral curve about the base coordinate system's
                    # axis, then the sketch swept along it (see SpiralCoil).
                    centre=next(e['c'] for e in sketch_entities[p] if e['type']=='circle')
                    before=fresh('volume')
                    commands.append([before,'helpers','BodyVolume',['@doc'],'call'])
                    commands.append(['model','helpers','SpiralCoil',['@doc',p,params['axis'],centre[0]/1000,centre[1]/1000,centre[2]/1000 if len(centre)>2 else 0.0,params['pitch']/1000,float(params['revolutions']),params.get('rotation','default')!='opposite_default'],'call'])
                    commands.append(['','helpers','CheckFeature',['@doc','@model','@'+before,'add','doc.Constructions.HelicalCurves.AddSpiralCurve',True],'call'])
                    continue
                turns=params['revolutions'];pitch=params['pitch']
                if sd=='pitch_revolution':height=pitch*turns
                elif sd=='revolution_height':height=params['height'];pitch=height/turns
                else:height=params['height'];turns=height/pitch
                # Measured on Solid Edge 2026 (Y axis, pitch 5, 4 turns, circle at x 10): the axis start enum picks the climbing
                # direction (start: y -1..21, end: y -21..1) and the helix direction value 2 is right-handed (the +Z
                # extreme of the solid lies at 3.75 turns), 1 left-handed.
                start=enum('igStart' if params['direction']=='+' else 'igEnd')
                hand=enum('igLeft' if params.get('rotation','default')=='opposite_default' else 'igRight')
                call('model','doc.Models','AddFiniteBaseHelix',axis_name,start,1,array('Profile',[p]),enum('igLeft'),height/1000,pitch/1000,turns,hand)
            elif o['op']=='appearance':
                target=params['target']
                if target=='part':call('','helpers','ApplyAppearance','@doc','@model',params['color'],'model')
                else:
                    call('','helpers','ApplyAppearance','@doc','@model','red','model')
                    call('','helpers','ApplyAppearance','@doc',select(target),params['color'],'face')
            elif o['op']=='work_plane':
                spec=params.get('plane',params.get('base','XY'))
                plane(dict(params,base=spec) if isinstance(spec,str) else dict(spec,**{k:v for k,v in params.items() if k!='plane'}))
        if feature:
            kinds={'extrude':'ExtrudedCutout' if o.get('op')=='cut' else 'ExtrudedProtrusion','revolve':'RevolvedCutout' if o.get('op')=='cut' else 'RevolvedProtrusion','hole':'Hole','fillet':'Round','fillet_variable':'Round','chamfer':'Chamfer','shell':'Thinwall','pattern_rect':'Pattern','pattern_circ':'Pattern','sweep':'SweptProtrusion','loft':'LoftedProtrusion','app_specific':'MirrorCopy','sheetmetal':'Flange','thread':'Thread'}
            features[o.get('name','last')]=(feature,kinds[t])
    if design.get('id') in BODY_FACES and multi:
        # The faces each design body ends with (the recipe's expected text), read back after the last feature.
        call('','helpers','CheckBodyFaces','@doc',array('Int32',BODY_FACES[design['id']]))
    return commands


def common_designs():
    """The designs of COMMON_RECIPES, in family order X, E, D, taken from the specs that define them."""
    try:
        from . import core as _core
    except ImportError:
        import core as _core
    found={}
    for source in sorted(set(COMMON_RECIPES.values())):
        found[source]={}
        for d in _core.iter_recipes(_core.load_spec(source)):
            found[source].setdefault(d['recipe_id'],[]).append(d)
    result=[]
    for family in 'SXEFD':
        for recipe in sorted(r for r in COMMON_RECIPES if r[0]==family):
            source=COMMON_RECIPES[recipe]
            for d in found[source].get(recipe,[]):
                # Common recipes can embed operations from another source app (F42).
                d=json.loads(json.dumps(d))
                for op in d['ops']:
                    if op.get('type') == 'app_specific' and op.get('app') in ('inventor', 'fusion'):
                        op['app'] = 'solidedge'
                d['app']='solidedge'
                result.append(d)
    return result


_R_VISIBLE = 'Solid Edge 2026: with Application.Visible = False, Configurations.Apply left every occurrence visible. Unblock: use a visible Solid Edge window (unattended: --visible-for-representations), where the hidden view applies and reads back.'


def visible_only(spec):
    """{design id: reason} of the scripted designs that build only with the Solid Edge window visible (A09: view representations)."""
    return {d['id']: _R_VISIBLE for d in designs(spec) if d['scripted'] and any(o.get('type')=='app_specific' and o.get('op')=='view_representation' for o in d['ops'])}


# Solid Edge answer keys for shared recipes; keep other applications' keys unchanged.
# Volumes are in mm³. Derivations also document the planar/cylindrical face counts.
ARITHMETIC_EXPECT = {
    **{i: dict(volume=1500*math.pi + 1080 - 6*(3*math.sqrt(91) + 100*math.asin(.3)), faces=9)
       for i in ('X11a', 'X11b')},  # half cylinder plus boss outside its circular boundary
    **{i: dict(volume=12000 - 120*math.pi, faces=12)
       for i in ('X12a', 'X12b', 'X12c')},  # six through holes, one cylindrical face each
    **{i: dict(volume=15000*math.pi, faces=6)
       for i in ('X13a', 'X13b')},  # 3/4 annulus: two cylinders, two ends, two radial faces
    'X14a': dict(volume=6250 - 10*(4-math.pi), faces=24),  # eight rounded boss corners
    'X14b': dict(volume=6250 - 5*(4-math.pi), faces=20),  # four rounded, four square corners
    'X15a': dict(volume=5946 + 32*math.pi/3 - 1.5*math.sqrt(3), faces=8),
    'X15b': dict(volume=5960 + 10*math.pi, faces=7),  # one R2 vertical edge, length 10
}


def designs(spec):
    result=[]
    for d in list(iter_recipes(spec))+common_designs():
        draft=draft_data(d) if any(o['type']=='drawing' for o in d['ops']) else None
        extra={'draft':draft} if draft else {}
        d = dict(d, expect={**d['expect'], **ARITHMETIC_EXPECT.get(d['id'], {})})
        result.append(dict(d, why_not=reason(d), scripted=not bool(reason(d)), plan=plan(d),
                 progid='SolidEdge.DraftDocument' if draft else 'SolidEdge.AssemblyDocument' if any(o['type']=='assembly' for o in d['ops']) else 'SolidEdge.SheetMetalDocument' if any(o['type']=='sheetmetal' for o in d['ops']) else 'SolidEdge.PartDocument',
                 suffix='.dft' if draft else '.asm' if any(o['type']=='assembly' for o in d['ops']) else '.psm' if any(o['type']=='sheetmetal' for o in d['ops']) else '.par',**extra))
    # A27b is the Pin helper consumed by A27a's subassembly.
    if {'A27a', 'A27b'} <= {d['id'] for d in result}:
        helper = next(d for d in result if d['id'] == 'A27b')
        result.remove(helper)
        result.insert(next(i for i, d in enumerate(result) if d['id'] == 'A27a'), helper)
    return result


# Calls made through the installed interface by reflection (optional arguments left out are passed as Missing; enum
# arguments are converted to the declared enum type): receiver, member -> the interface that declares the member.
TYPED_CALLS = {('doc.Models','AddBaseContourFlange'):'Models',('model.ContourFlanges','Add'):'ContourFlanges',('model.ContourFlanges','AddEx'):'ContourFlanges',
               ('model.Unbends','Add'):'Unbends',('model.Rebends','Add'):'Rebends'}


# Members whose ByRef Object[] arguments the installed interface takes by reflection (the body array of a multi-body cut).
TYPED_MEMBERS = {'AddThroughAllMultiBody':'ExtrudedCutouts','AddFiniteMultiBody':'ExtrudedCutouts'}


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
    ds=designs(spec)
    for d in ds+[dict(m,plan=plan(m)) for m in model_designs(ds)]:
        if not d['scripted']:continue
        lines=['            Case '+vb_literal(d['id'])]
        for command in d['plan']:
            dest,receiver,member,args,action = command
            lines.append('                recipeOperation = '+vb_literal(getattr(command,'operation','recipe setup')))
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
            elif receiver=='model.Threads' and member=='AddEx':
                statement=dest+' = AddThread('+receiver+', '+', '.join(rendered)+')'
            elif member in TYPED_MEMBERS:
                statement=dest+' = InvokeTyped('+receiver+', '+vb_literal(TYPED_MEMBERS[member])+', '+vb_literal(member)+', New Object() {'+', '.join(rendered)+'})'
            elif member in ('AddSweptProtrusion','AddLoftedProtrusion'):
                statement=dest+' = TrySectionShapes('+receiver+', '+vb_literal(member)+', New Object() {'+', '.join(rendered)+'})'
            elif receiver=='model.Flanges' and member=='Add':
                statement=dest+' = InvokeFlange('+receiver+', New Object() {'+', '.join(rendered)+'})'
            elif receiver=='model.MultiEdgeFlanges' and member=='Add':
                statement=dest+' = InvokeMultiEdgeFlange('+receiver+', New Object() {'+', '.join(rendered)+'})'
            elif (receiver,member) in TYPED_CALLS:
                statement=dest+' = InvokeTyped('+receiver+', '+vb_literal(TYPED_CALLS[(receiver,member)])+', '+vb_literal(member)+', New Object() {'+', '.join(rendered)+'})'
            else:statement=(dest+' = ' if dest else '')+target+('['+member+']' if member=='End' else member)+'('+', '.join(rendered)+')'
            lines.append('                '+statement)
            if action=='validate':lines.append('                If CInt('+dest+') <> 0 Then Throw New Exception("Profile.End returned " & CStr('+dest+'))')
        cases.extend(lines)
    raw=_VB.replace('__DRAFT_VB__',(Path(__file__).with_name('solidedge_draft.vb')).read_text(encoding='utf-8')).replace('__BUILDER_VERSION__',BUILDER_VERSION).replace('__CASES__','\n'.join(cases)).replace('__LOCALS__',', '.join(sorted(locals_))).replace('__ARRAY_LOCALS__', ', '.join(sorted(array_locals)))
    # Every generated statement and host operation has a source label for Erl().
    numbered=[];in_cases=False;line_steps=[];mapped_step="builder";method="builder";mapped_operation="recipe setup"
    for number,line in enumerate(raw.splitlines(),1):
        s=line.strip()
        match=re.match(r'(?:Public |Private )?(?:Shared )?(?:Sub|Function) (\w+)',s)
        if match:method=match.group(1)
        if s.startswith('recipeOperation = '):mapped_operation=s.split(' = ',1)[1].strip(chr(34))
        if s.startswith('stepName = '):mapped_step=s.split(' = ',1)[1].strip(chr(34)).replace(chr(34)*2,chr(34))
        if s.startswith('Select Case id'):in_cases=True
        if s=='End Select':in_cases=False
        if (in_cases and s and not s.startswith(('Select Case','Case ','Throw '))) or s.startswith(('stepName =','doc =','doc.ModelingMode','BlankProperties(','doc.SaveAs(','BuildDesign(','doc.Close(', 'Dim ', 'LoadTypeLibEx(', 'ImportLibrary(', 'GetWindowThreadProcessId(', 'candidate.', 'profile.Convert', 'plane.Get', 'face.Get', 'edge.Get', 'vertex.Get', 'occurrence.Relations3d.', 'result.SetValue(', 'If ', 'Return ', 'Throw New ')):
            line_steps.append(str(number)+'='+ (mapped_step+'; recipe '+mapped_operation if in_cases else method))
            line=str(number)+': '+line.lstrip()
        numbered.append(line)
    table = ['    Private Function MakeLineSteps() As Dictionary(Of Integer, String)',
             '        Dim result As New Dictionary(Of Integer, String)()']
    for start in range(0,len(line_steps),100):
        table.append('        For Each entry As String In '+vb_literal('|'.join(line_steps[start:start+100]))+'.Split("|"c)')
        table.extend(['            Dim pair As String() = entry.Split("="c)', '            result.Add(Integer.Parse(pair(0)), pair(1))', '        Next'])
    table.extend(['        Return result', '    End Function'])
    return '\n'.join(numbered).replace('__LINE_STEPS__','\n'.join(table))+'\n'


def emit(spec):
    check_version_date()
    ds=designs(spec)
    payload=json.dumps([{k:d[k] for k in ('id','scripted','why_not','progid','suffix','expect','draft') if k in d and (k!='draft' or d['scripted'])} for d in ds],separators=(',',':'))
    # The builder module, then the host module around it (build folder, preflight, parts, privacy sweep, zip, hand-over).
    source=module_source(spec)+Path(__file__).with_name('solidedge_host.vb').read_text(encoding='utf-8')
    # The diagnostics share the console script up to the design list (compile, privacy host), then call one diagnostic and
    # close the same scrubbed catch.
    head=_PS[:_PS.index('    $designs =')].replace('__VB__',source)
    def diagnose(kind):
        # each diagnostic writes into its own new folder under the neutral root, which is then swept like a run folder
        return (head+"    $work = Join-Path $publicRoot ('diagnose-"+kind.lower()+"-' + [DateTime]::Now.ToString('yyyyMMdd-HHmmss'))\n"
                "    [SolidEdgeFixtureBuilder]::Diagnose"+kind+"($work)\n"
                "    [SolidEdgeFixtureHost]::PrivacySweep($work)\n"
                "    foreach ($note in [SolidEdgeFixtureHost]::Notes) { Write-Output $note }\n"
                "    Write-Output ('Diagnostic written to ' + (Hide-PrivatePath $work))\n"
                "} catch {\n    Write-Output ('The builder stopped: ' + (Hide-PrivatePath ($_ | Out-String)))\n    exit 1\n}\n")
    flange=diagnose('Flange')
    diagnostic=diagnose('Loft')
    return {'builders/dist/solidedge/build_solidedge.ps1':_PS.replace('__VB__',source).replace('__DESIGNS__',payload),
            'builders/dist/solidedge/FixtureBuilder-SolidEdge.vb':program_source(source,payload),
            'builders/dist/solidedge/diagnose_loft.ps1':diagnostic,
            'builders/dist/solidedge/diagnose_flange.ps1':flange}


def payload_function(payload):
    """The design list as a VB function: a VB line holds at most 65535 characters, the list is longer, so it is appended in
    pieces of 2000 characters."""
    lines=['    Private Function DesignsPayload() As String','        Dim b As New System.Text.StringBuilder()']
    for i in range(0,len(payload),2000):
        lines.append('        b.Append("'+payload[i:i+2000].replace('"','""')+'")')
    lines+=['        Return b.ToString()','    End Function']
    return '\n'.join(lines)


def program_source(source,payload):
    """FixtureBuilder-SolidEdge.vb: the same modules as the console script plus the program entry, compiled on Windows into
    FixtureBuilder-SolidEdge.exe by builders/solidedge/compile_exe.ps1."""
    main=Path(__file__).with_name('solidedge_main.vb').read_text(encoding='utf-8').replace('__PAYLOAD__',payload_function(payload))
    return source+main


_PS = r'''# Requires Windows PowerShell 5.1 (64 bit), .NET Framework 4.x, running Solid Edge.
# The same builder runs inside Solid Edge as FixtureBuilder-SolidEdge.exe (Tools > Macros > Run Macro); this script is the
# console route. Everything around the recipes (build folder, preflight, parts, privacy sweep, zip, Desktop copy) is the
# VB host module SolidEdgeFixtureHost, shared by both.
# -Part k builds part k of N (about 20 recipes each, a family of variants never split); -Whole builds every recipe; with
# neither, a person is asked (the next part is remembered) and an unattended run builds every recipe.
param([string]$OutputFolder = '', [int]$Part = -1, [switch]$Whole, [int]$PartSize = 20, [switch]$RetrySkipped, [switch]$VisibleForRepresentations,
      [string]$PartTemplate = '', [string]$SheetMetalTemplate = '', [string]$AssemblyTemplate = '', [string]$DraftTemplate = '', [switch]$Unattended)
$ErrorActionPreference = 'Stop'
function Hide-PrivatePath([string]$text) {
    if ('SolidEdgeFixtureHost' -as [type]) { return [SolidEdgeFixtureHost]::HidePrivatePath($text, $false) }
    return '(the message is withheld: the privacy code did not load)'
}
function Get-Inner($err) {
    # PowerShell wraps a .NET call's exception ('Exception calling "Launch" with "3" argument(s)'); the person needs the inner one.
    $e = $err.Exception
    while ($e -is [Management.Automation.MethodInvocationException] -and $e.InnerException) { $e = $e.InnerException }
    return $e.Message
}
try {
    if ($PSVersionTable.PSEdition -eq 'Core') { throw 'Use Windows PowerShell 5.1, not PowerShell Core.' }
    if ([Threading.Thread]::CurrentThread.ApartmentState -ne 'STA') { throw 'Start powershell.exe -STA.' }
    $source = @'
__VB__
'@
    Add-Type -TypeDefinition $source -Language VisualBasic -ReferencedAssemblies 'System.dll','System.Core.dll','Microsoft.VisualBasic.dll','System.Web.Extensions.dll','System.IO.Compression.dll','System.IO.Compression.FileSystem.dll'
    $publicRoot = [SolidEdgeFixtureHost]::PublicRoot()
    $designs = @'
__DESIGNS__
'@
    # A redirected or scheduled run is unattended: no question, no Desktop copy, no Explorer window (the operator's runs on a shared PC).
    if ($Unattended -or [Console]::IsOutputRedirected -or [Console]::IsInputRedirected) { $env:FIXTURE_UNATTENDED = '1' }
    if ($PartSize -gt 0) { [SolidEdgeFixtureHost]::PartSize = $PartSize }
    [SolidEdgeFixtureBuilder]::RetrySkipped = [bool]$RetrySkipped
    [SolidEdgeFixtureBuilder]::VisibleForRepresentations = [bool]$VisibleForRepresentations
    $templates = @{ 'SolidEdge.PartDocument' = $PartTemplate; 'SolidEdge.SheetMetalDocument' = $SheetMetalTemplate; 'SolidEdge.AssemblyDocument' = $AssemblyTemplate; 'SolidEdge.DraftDocument' = $DraftTemplate }
    foreach ($kind in $templates.Keys) { if ($templates[$kind]) { [SolidEdgeFixtureBuilder]::TemplateOverrides[$kind] = $templates[$kind] } }
    $parts = [SolidEdgeFixtureHost]::PartCount($designs)
    if ($Whole) { $Part = 0 }
    if ($Part -lt 0) {
        $Part = 0
        if (-not [SolidEdgeFixtureHost]::Unattended() -and $parts -gt 1) {
            $next = [SolidEdgeFixtureHost]::RememberedNextPart($parts)
            $answer = Read-Host ('Build in ' + $parts + ' short parts of about ' + [SolidEdgeFixtureHost]::PartSize + ' recipes? Enter = yes, part ' + $next + ' of ' + $parts + ' next; N = every recipe in one run')
            if ($answer -notmatch '^\s*n') { $Part = $next }
        }
    }
    if ($Part -gt $parts) { throw ('-Part takes 1 to ' + $parts + ' (parts of about ' + [SolidEdgeFixtureHost]::PartSize + ' recipes), or -Whole for the whole run.') }
    try { [SolidEdgeFixtureHost]::Launch($OutputFolder, $designs, $Part) } catch { throw (Get-Inner $_) }
    [SolidEdgeFixtureHost]::RememberFinishedPart($Part, $parts)
    foreach ($line in [SolidEdgeFixtureHost]::Lines) { Write-Output $line }
    Write-Output 'Next: attach this zip in your Discord direct message to Dutchy:'
    Write-Output (Hide-PrivatePath ([SolidEdgeFixtureHost]::HandedOver))
    # A person at a console gets the zip selected in Explorer; FIXTURE_UNATTENDED=1, a redirected or a scheduled run never opens a window.
    # This script attaches to the Solid Edge you started; it never starts, shows or hides it.
    [SolidEdgeFixtureHost]::ShowZip()
} catch {
    # Volunteers screenshot the console: the error is shown with user folders and names hidden.
    if ('SolidEdgeFixtureHost' -as [type]) { foreach ($note in [SolidEdgeFixtureHost]::Notes) { Write-Output $note } }
    $text = if ($_.Exception -is [Management.Automation.MethodInvocationException]) { Get-Inner $_ } else { $_ | Out-String }
    Write-Output ((Hide-PrivatePath $text).Trim())
    exit 1
}
'''

_VB = r'''Option Explicit On
Option Strict Off
Imports System
Imports System.IO
Imports Microsoft.VisualBasic
Imports System.Collections.Generic
Imports System.Web.Script.Serialization

Public Module SolidEdgeFixtureBuilder
    Public VisibleForRepresentations As Boolean = False
    Public Const BuilderVersion As String = "__BUILDER_VERSION__"
    Public RunFolder As String
    ' "k/n" when this run is part k of n (the run folder and every results row say so); "" for a whole run.
    Public PartLabel As String = ""
    Private currentRecipe As String
    Private currentStep As String
    Private recipeOperation As String = "recipe setup"
    Private ReadOnly lineSteps As Dictionary(Of Integer, String) = MakeLineSteps()
__LINE_STEPS__
    Private Function ErrorContext(ByVal location As Integer) As String
        Dim emitterStep As String = "unknown"
        If Not lineSteps.TryGetValue(location, emitterStep) Then emitterStep = "unknown"
        If emitterStep.Contains("; recipe ") Then Return " [emitter step " & emitterStep & "]"
        Return " [emitter step " & emitterStep & "; recipe " & recipeOperation & "]"
    End Function
    ' Each recipe gets SolidEdgeFixtureHost.RecipeBudgetSeconds, checked between steps: a call that hangs inside Solid Edge
    ' cannot be cut short from here, but the next step stops the recipe, which is logged, skipped and remembered.
    Private budgetClock As System.Diagnostics.Stopwatch = Nothing
    Private Property stepName As String
        Get
            Return currentStep
        End Get
        Set(ByVal value As String)
            If budgetClock IsNot Nothing AndAlso budgetClock.Elapsed.TotalSeconds > SolidEdgeFixtureHost.RecipeBudgetSeconds Then
                ' Thrown at every later step too, so a handler that swallows one cannot carry the recipe on past its budget.
                Dim was As String = currentStep
                Dim over As New Exception("over the " & CStr(SolidEdgeFixtureHost.RecipeBudgetSeconds) & " s budget for one recipe (after step " & was & "); skipped")
                over.Data("Budget") = was
                Throw over
            End If
            currentStep=value
            If RunFolder IsNot Nothing AndAlso Directory.Exists(RunFolder) Then
                Dim serializer As New JavaScriptSerializer()
                File.WriteAllText(Path.Combine(RunFolder,"progress.log"),serializer.Serialize(New Dictionary(Of String,Object) From {{"id",currentRecipe},{"step",value}}))
            End If
        End Set
    End Property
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
    Private unusableLibraries As New HashSet(Of String)(StringComparer.OrdinalIgnoreCase)
    Private Function ApiType(ByVal name As String) As Type
        Try
        If apiTypes.ContainsKey(name) Then Return apiTypes(name)
        ' Additional Solid Edge libraries are discovered under this running install. Some cannot be imported (measured on Solid
        ' Edge 2026: DotNetEdge.tlb was exported from a .NET assembly, and it sorts before draft.tlb); they are skipped once and
        ' named only when no library has the type.
        Dim skipped As New List(Of String)()
        For Each filename As String In Directory.GetFiles(programFolder, "*.tlb")
            If unusableLibraries.Contains(filename) Then
                skipped.Add(Path.GetFileName(filename))
                Continue For
            End If
            Try
                ImportLibrary(filename)
            Catch ex As Exception
                unusableLibraries.Add(filename)
                skipped.Add(Path.GetFileName(filename))
                Continue For
            End Try
            If apiTypes.ContainsKey(name) Then Return apiTypes(name)
        Next
        Throw New Exception("Installed type libraries have no type " & name & If(skipped.Count > 0, " (not importable: " & String.Join(", ", skipped.ToArray()) & ")", ""))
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
            result.SetValue(If(element Is GetType(Integer), CType(Convert.ToInt32(items(i)), Object), If(element.IsEnum, [Enum].ToObject(element, Convert.ToInt32(items(i))), items(i))), i)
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
    Private Function ExtrudeTwoSided(ByVal doc As Object, ByVal profile As Object, ByVal up As Double, ByVal down As Double) As Object
        Try
        ' Measured on Solid Edge 2026 (Solid Edge 2026): the general extrusion call takes both directions' extents; 10 up and 4 down
        ' gave z -4 to 10 and volume 8400.
        Dim finite As Object = CInt(ApiConstant("FeaturePropertyConstants", "igFinite"))
        Dim none As Object = CInt(ApiConstant("TreatmentTypeConstants", "seTreatmentNone"))
        Dim noDraft As Object = CInt(ApiConstant("DraftSideConstants", "seDraftNone"))
        Dim method As System.Reflection.MethodInfo = ApiType("Models").GetMethod("AddExtrudedProtrusion")
        Dim values As Object() = New Object() {1, TypedArray("Profile", New Object() {profile}), 1, finite, 2, up, Nothing, 0, Nothing, 0, 0.0, none, noDraft, 0.0, 0, 0, 0, 0.0, 0.0, finite, 1, down, Nothing, 0, Nothing, 0, 0.0, none, noDraft, 0.0, 0, 0, 0, 0.0, 0.0}
        Return method.Invoke(doc.Models, BindFlangeArguments(method, values))
        Catch ex As Exception
            If Not ex.Data.Contains("FixtureLine") Then ex.Data("FixtureLine") = Erl()
            Throw
        End Try
    End Function
    Private Sub TaperExtrusion(ByVal doc As Object, ByVal feature As Object, ByVal angle As Double, ByVal inside As Boolean)
        Try
        ' Measured on Solid Edge 2026: a draft treatment applied to the first direction; the inside side narrows the block as it rises.
        Dim side As Object = CInt(ApiConstant("DraftSideConstants", If(inside, "seDraftInside", "seDraftOutside")))
        feature.ApplyDirection1Treatment(CInt(ApiConstant("TreatmentTypeConstants", "seTreatmentDraft")), side, angle, 0, 0, 0, 0.0, 0.0)
        Catch ex As Exception
            If Not ex.Data.Contains("FixtureLine") Then ex.Data("FixtureLine") = Erl()
            Throw
        End Try
    End Sub
    Private Sub NewBody(ByVal doc As Object, ByVal name As String)
        Try
        ' Measured on Solid Edge 2026: a protrusion after Models.AddBody is a second separate solid body (an ordinary one joins).
        doc.Models.AddBody(CInt(ApiConstant("AddBodyTypeConstants", "igPartType")), name)
        Catch ex As Exception
            If Not ex.Data.Contains("FixtureLine") Then ex.Data("FixtureLine") = Erl()
            Throw
        End Try
    End Sub
    Private Sub IntersectBodies(ByVal doc As Object, ByVal keep As Integer, ByVal tool As Integer)
        Try
        ' Measured on Solid Edge 2026: Intersects.Add (fail on non-manifold, one general body) keeps only the overlap of two bodies.
        Dim method As System.Reflection.MethodInfo = ApiType("Intersects").GetMethod("Add")
        Dim target As Object = doc.Models.Item(keep).Body
        Dim cutter As Object = doc.Models.Item(tool).Body
        Dim values As Object() = New Object() {1, TypedArray("Object", New Object() {target}), 1, TypedArray("Object", New Object() {cutter}), 1, 1}
        method.Invoke(doc.Models.Item(keep).Intersects, BindFlangeArguments(method, values))
        Catch ex As Exception
            If Not ex.Data.Contains("FixtureLine") Then ex.Data("FixtureLine") = Erl()
            Throw
        End Try
    End Sub
    Private Function SplitBody(ByVal doc As Object, ByVal model As Object, ByVal tool As Object) As Object
        Try
        ' Measured on Solid Edge 2026: Splits.Add with the body as target and a reference plane as tool makes two bodies.
        Dim method As System.Reflection.MethodInfo = ApiType("Splits").GetMethod("Add")
        Dim values As Object() = New Object() {1, TypedArray("Object", New Object() {model.Body}), 1, TypedArray("Object", New Object() {tool}), 0, 0}
        Dim before As Integer = CInt(doc.Models.Count)
        Dim made As Object = method.Invoke(model.Splits, BindFlangeArguments(method, values))
        If CInt(doc.Models.Count) <= before Then Throw New Exception("Split made no second body: " & CStr(before) & " bodies before, " & CStr(doc.Models.Count) & " after")
        Return made
        Catch ex As Exception
            If Not ex.Data.Contains("FixtureLine") Then ex.Data("FixtureLine") = Erl()
            Throw
        End Try
    End Function
    Private Function FromToFace(ByVal model As Object, ByVal kind As String, ByVal profile As Object, ByVal fromPlane As Object, ByVal face As Object, ByVal side As Integer) As Object
        Try
        Dim features As Object = CallByName(model, kind, CallType.Get)
        Try
            Return features.AddFromTo(profile, 1, fromPlane, face)
        Catch ex As System.Runtime.InteropServices.COMException
            ' Measured on Solid Edge 2026: the from-to call reports E_FAIL when the end face is the curved face of an arc profile.
            ' A finite extrusion that ends inside the body gives the same solid: it runs from the profile plane to the
            ' middle of the end face's range, which lies inside the material.
            LogMessage("AddFromTo to a curved face failed (" & SafeError(ex) & "); using a finite extrusion to the middle of the face")
            Dim root(2), normal(2), low(2), high(2) As Double
            fromPlane.GetRootPoint(root)
            fromPlane.GetNormal(normal)
            face.GetRange(low, high)
            Dim depth As Double = 0
            For k As Integer = 0 To 2
                depth += ((low(k) + high(k)) / 2 - root(k)) * normal(k)
            Next
            Return features.AddFinite(profile, 1, side, Math.Abs(depth))
        End Try
        Catch ex As Exception
            If Not ex.Data.Contains("FixtureLine") Then ex.Data("FixtureLine") = Erl()
            Throw
        End Try
    End Function
    Private Sub TrimBody(ByVal model As Object, ByVal tool As Object, ByVal side As Integer)
        Try
        Dim method As System.Reflection.MethodInfo = ApiType("BooleanFeatures").GetMethod("Add")
        method.Invoke(model.BooleanFeatures, BindFlangeArguments(method, New Object() {1, TypedArray("Object", New Object() {tool}), CInt(ApiConstant("BooleanFeatureConstants", "seBooleanSubtract")), side}))
        Catch ex As Exception
            If Not ex.Data.Contains("FixtureLine") Then ex.Data("FixtureLine") = Erl()
            Throw
        End Try
    End Sub
    Private Sub SplitFaceBy(ByVal model As Object, ByVal face As Object, ByVal tool As Object)
        Try
        Dim before As Integer = CInt(model.Body.Faces(ApiConstant("FeatureTopologyQueryTypeConstants", "igQueryAll")).Count)
        Dim method As System.Reflection.MethodInfo = ApiType("SplitFaces").GetMethod("Add")
        method.Invoke(model.SplitFaces, BindFlangeArguments(method, New Object() {1, TypedArray("Object", New Object() {face}), 1, TypedArray("Object", New Object() {tool})}))
        Dim after As Integer = CInt(model.Body.Faces(ApiConstant("FeatureTopologyQueryTypeConstants", "igQueryAll")).Count)
        If after <= before Then Throw New Exception("Split Face did not add a face: " & CStr(before) & " before, " & CStr(after) & " after")
        Catch ex As Exception
            If Not ex.Data.Contains("FixtureLine") Then ex.Data("FixtureLine") = Erl()
            Throw
        End Try
    End Sub
    Private Sub CheckPatternOccurrences(ByVal pattern As Object, ByVal expected As Integer)
        Dim actual As Integer = CInt(pattern.NumberOfOccurrences)
        If actual <> expected Then Throw New Exception("Pattern occurrences: " & actual & ", expected " & expected)
    End Sub
    Private Sub CheckHolePattern(ByVal model As Object, ByVal diameter As Double, ByVal minX As Double, ByVal maxX As Double, ByVal minY As Double, ByVal maxY As Double)
        Try
        ' The hole circles are the edges as wide as the hole in both directions and flat in z.
        Dim edges As Object = model.Body.Edges(ApiConstant("FeatureTopologyQueryTypeConstants", "igQueryAll"))
        Dim found As Integer = 0
        Dim lowX As Double = Double.PositiveInfinity, highX As Double = Double.NegativeInfinity, lowY As Double = Double.PositiveInfinity, highY As Double = Double.NegativeInfinity
        For i As Integer = 1 To CInt(edges.Count)
            Dim lo(2), hi(2) As Double
            edges.Item(i).GetRange(lo, hi)
            If Math.Abs(hi(2) - lo(2)) < 0.0000001 AndAlso Math.Abs((hi(0) - lo(0)) - diameter) < 0.000001 AndAlso Math.Abs((hi(1) - lo(1)) - diameter) < 0.000001 Then
                found += 1
                Dim cx As Double = (lo(0) + hi(0)) / 2, cy As Double = (lo(1) + hi(1)) / 2
                lowX = Math.Min(lowX, cx) : highX = Math.Max(highX, cx) : lowY = Math.Min(lowY, cy) : highY = Math.Max(highY, cy)
            End If
        Next
        If found = 0 Then Throw New Exception("pattern: no hole circles found")
        If Math.Abs(lowX - minX) > 0.000001 OrElse Math.Abs(highX - maxX) > 0.000001 OrElse Math.Abs(lowY - minY) > 0.000001 OrElse Math.Abs(highY - maxY) > 0.000001 Then
            Dim ex As New Exception("pattern holes span x " & CStr(Math.Round(lowX * 1000, 3)) & " to " & CStr(Math.Round(highX * 1000, 3)) & ", y " & CStr(Math.Round(lowY * 1000, 3)) & " to " & CStr(Math.Round(highY * 1000, 3)) & " mm; expected x " & CStr(Math.Round(minX * 1000, 3)) & " to " & CStr(Math.Round(maxX * 1000, 3)) & ", y " & CStr(Math.Round(minY * 1000, 3)) & " to " & CStr(Math.Round(maxY * 1000, 3)))
            ex.Data("ExpectationMismatch") = True
            Throw ex
        End If
        Catch ex As Exception
            If Not ex.Data.Contains("FixtureLine") Then ex.Data("FixtureLine") = Erl()
            Throw
        End Try
    End Sub
    Private Function BodyOf(ByVal doc As Object, ByVal index As Integer) As Object
        Try
        ' The design body of the index-th model (Models.Item order is creation order: measured with Models.AddBody / Intersects).
        If index < 1 OrElse index > CInt(doc.Models.Count) Then Throw New Exception("design body " & CStr(index) & " does not exist: the part has " & CStr(doc.Models.Count) & " models")
        Return doc.Models.Item(index).Body
        Catch ex As Exception
            If Not ex.Data.Contains("FixtureLine") Then ex.Data("FixtureLine") = Erl()
            Throw
        End Try
    End Function
    Private Sub CheckBodyScope(ByVal doc As Object, ByVal feature As Object, ByVal expected As Integer)
        Try
        ' ExtrudedCutout.GetBodyArray(ByRef MultiBodyCut, ByRef NumberOfBodies, ByRef BodyArray) reports the design bodies the cut was given.
        If feature Is Nothing Then Throw New Exception("multi-body cut: returned no feature")
        Dim chosen As Boolean = False, count As Integer = 0, bodies As Object = Nothing
        Try
            feature.GetBodyArray(chosen, count, bodies)
        Catch lateFailure As Exception
            Try
                Dim method As System.Reflection.MethodInfo = ApiType("_IExtrudedCutoutAuto").GetMethod("GetBodyArray")
                If method Is Nothing Then Throw New Exception("GetBodyArray signature missing")
                Dim args As Object() = {False, 0, Nothing}
                method.Invoke(feature, args)
                chosen = CBool(args(0)) : count = CInt(args(1)) : bodies = args(2)
            Catch reflectionFailure As Exception
                CardNote("GetBodyArray unavailable: " & lateFailure.Message & "; interface: " & reflectionFailure.ToString() & "; checking per-body faces and volumes")
                For i As Integer = 1 To CInt(doc.Models.Count)
                    Dim body As Object = doc.Models.Item(i).Body
                    Dim volume As Double = CDbl(body.Volume)
                    If volume <= 0 Then Throw Mismatch("body " & CStr(i) & " has no positive volume")
                    CardNote("body " & CStr(i) & ": faces=" & CStr(body.Faces(ApiConstant("FeatureTopologyQueryTypeConstants", "igQueryAll")).Count) & ", volume=" & CStr(volume))
                Next
                ' CheckBodyFaces at recipe completion checks the expected faces per body.
                Return
            End Try
        End Try
        ' A cut that takes every body may report itself as an ordinary cut; any other scope must be stored as a body list.
        Dim everything As Boolean = (expected = CInt(doc.Models.Count))
        If Not ((chosen AndAlso count = expected) OrElse (Not chosen AndAlso everything)) Then Throw Mismatch("cut body scope: reads back MultiBodyCut=" & CStr(chosen) & " with " & CStr(count) & " bodies; expected " & CStr(expected) & " of " & CStr(doc.Models.Count))
        Catch ex As Exception
            If Not ex.Data.Contains("FixtureLine") Then ex.Data("FixtureLine") = Erl()
            Throw
        End Try
    End Sub
    Private Function FaceCount(ByVal doc As Object) As Integer
        Dim total As Integer = 0
        For i As Integer = 1 To CInt(doc.Models.Count)
            Try
                total += CInt(doc.Models.Item(i).Body.Faces(ApiConstant("FeatureTopologyQueryTypeConstants", "igQueryAll")).Count)
            Catch readFailure As System.Runtime.InteropServices.COMException
                Continue For
            End Try
        Next
        Return total
    End Function
    Private Sub CheckBodyFaces(ByVal doc As Object, ByVal expected As Integer())
        Try
        ' Faces of each design body in body order, read from the bodies themselves (a cut that missed its body shows here).
        Dim found As New List(Of Integer)()
        For i As Integer = 1 To CInt(doc.Models.Count)
            Try
                found.Add(CInt(doc.Models.Item(i).Body.Faces(ApiConstant("FeatureTopologyQueryTypeConstants", "igQueryAll")).Count))
            Catch readFailure As System.Runtime.InteropServices.COMException
                Continue For
            End Try
        Next
        readbacks("body_faces") = found.ToArray()
        Dim wanted As New List(Of Integer)(expected)
        Dim same As Boolean = (found.Count = wanted.Count)
        For i As Integer = 0 To Math.Min(found.Count, wanted.Count) - 1
            If found(i) <> wanted(i) Then same = False
        Next
        If Not same Then Throw Mismatch("faces per design body: measured " & String.Join(", ", found.ConvertAll(Function(v As Integer) CStr(v)).ToArray()) & "; expected " & String.Join(", ", wanted.ConvertAll(Function(v As Integer) CStr(v)).ToArray()))
        Catch ex As Exception
            If Not ex.Data.Contains("FixtureLine") Then ex.Data("FixtureLine") = Erl()
            Throw
        End Try
    End Sub
    Private Sub EditRoundBase(ByVal model As Object, ByVal depth As Double)
        Dim base As Object = model.ExtrudedProtrusions.Item(1)
        base.Depth = depth
        model.Recompute()
        If Math.Abs(CDbl(base.Depth) - depth) > 0.00000001 OrElse CInt(model.Rounds.Count) <> 1 Then Throw New Exception("upstream edit lost round or depth")
        CardNote("Upstream depth read back; one Round retained")
    End Sub

    Private Sub SuppressRound(ByVal doc As Object, ByVal model As Object, ByVal feature As Object)
        Try
        ' Round.Suppress (Boolean get/set, measured by reflection on Solid Edge 2026): the Round stays in the feature tree, switched off.
        Dim before As Double = BodyVolume(doc)
        Dim rounds As Integer = CInt(model.Rounds.Count)
        If rounds < 1 Then Throw New Exception("suppress: the part has no Round")
        feature.Suppress = True
        readbacks("round_suppressed") = CBool(feature.Suppress)
        If Not CBool(feature.Suppress) Then Throw Mismatch("Round.Suppress reads back False after it was set True")
        If CInt(model.Rounds.Count) <> rounds Then Throw Mismatch("the suppressed Round left the tree: Rounds.Count " & CStr(rounds) & " before, " & CStr(model.Rounds.Count) & " after")
        Dim after As Double = BodyVolume(doc)
        If after <= before + Math.Abs(before) * 0.000000001 Then Throw Mismatch("the suppressed Round did not give the sharp edge back: volume before=" & CStr(before) & " after=" & CStr(after) & " m^3")
        CardNote("Round suppressed (Round.Suppress read back True, Rounds.Count " & CStr(rounds) & ", volume " & CStr(Math.Round(before * 1000000000.0, 3)) & " -> " & CStr(Math.Round(after * 1000000000.0, 3)) & " mm3)")
        Catch ex As Exception
            If Not ex.Data.Contains("FixtureLine") Then ex.Data("FixtureLine") = Erl()
            Throw
        End Try
    End Sub
    Private Function ThreadKey(ByVal text As String) As String
        Return System.Text.RegularExpressions.Regex.Replace(text.ToLowerInvariant(), "[^0-9a-z]", "")
    End Function
    Private Function ThreadData(ByVal doc As Object, ByVal designation As String, ByVal tolerance As String, ByVal nominal As Double, ByVal diameter As Double, ByVal internal As Boolean, ByVal depth As Double, ByVal offset As Double, ByVal leftHanded As Boolean) As Object
        Try
        ' HoleData of the thread: the standard-table row comes from HoleData.ThreadDataByDescription (set only); the description read back
        ' must hold the designation, so a row that was not found cannot pass as the requested thread.
        Dim data As Object = doc.HoleDataCollection.Add(ApiConstant("FeaturePropertyConstants", "igRegularHole"), diameter, 0, 0, 0, 0, 0)
        Dim candidates As New List(Of String) From {designation, designation.Replace(" ", ""), designation & " " & tolerance, designation & "-" & tolerance, designation.Replace("-", " "), designation.Replace("x", " x ")}
        Dim chosen As String = Nothing, tried As String = ""
        For Each candidate As String In candidates
            Try
                ApiType("HoleData").InvokeMember("ThreadDescription", System.Reflection.BindingFlags.SetProperty, Nothing, data, New Object() {candidate})
                Dim read As String = CStr(data.ThreadDescription)
                If ThreadKey(read).Contains(ThreadKey(designation)) Then
                    chosen = candidate
                    Exit For
                End If
                tried &= "'" & candidate & "' gave '" & read & "'; "
            Catch lookup As Exception
                tried &= "'" & candidate & "' refused (" & lookup.Message & "); "
            End Try
        Next
        If chosen Is Nothing Then Throw Mismatch("thread standard table: no row for designation " & designation & ": " & tried)
        data.ThreadDiameterOption = CInt(ApiConstant("ThreadDiameterOptionConstants", If(internal, "seInternalMinorDiameter", "seNominalDiameter")))
        data.IsThreadLeftHanded = If(leftHanded, 1, 0)
        data.ThreadOffset = offset
        If depth < 0 Then
            data.ThreadDepthMethod = ApiConstant("FeaturePropertyConstants", "igFull")
        Else
            data.ThreadDepthMethod = ApiConstant("FeaturePropertyConstants", "igFinite")
            data.ThreadDepth = depth
        End If
        If (CInt(data.IsThreadLeftHanded) <> 0) <> leftHanded Then Throw Mismatch("thread hand did not read back")
        If Math.Abs(CDbl(data.ThreadOffset) - offset) > 0.0000001 Then Throw Mismatch("thread offset reads back " & CStr(data.ThreadOffset) & " m; expected " & CStr(offset))
        If depth >= 0 AndAlso Math.Abs(CDbl(data.ThreadDepth) - depth) > 0.0000001 Then Throw Mismatch("thread length reads back " & CStr(data.ThreadDepth) & " m; expected " & CStr(depth))
        Dim got As Double = CDbl(data.ThreadNominalDiameter)
        If Math.Abs(got - nominal) > 0.000001 Then CardNote("standard table " & designation & ": nominal diameter " & CStr(Math.Round(got * 1000, 4)) & " mm, not the requested " & CStr(Math.Round(nominal * 1000, 4)) & " mm")
        Return data
        Catch ex As Exception
            If Not ex.Data.Contains("FixtureLine") Then ex.Data("FixtureLine") = Erl()
            Throw
        End Try
    End Function
    Private Function AddThread(ByVal threads As Object, ByVal data As Object, ByVal count As Integer, ByVal cylinders As Array, ByVal ends As Array, ByVal physical As Boolean, ByVal reserved1 As Object, ByVal reserved2 As Object) As Object
        Try
            Return threads.AddEx(data, count, cylinders, ends, physical, reserved1, reserved2)
        Catch faceFailure As Exception
            Throw Mismatch("Threads.AddEx Face arrays: " & faceFailure.Message)
        End Try
    End Function
    Private Sub CheckThread(ByVal doc As Object, ByVal model As Object, ByVal feature As Object, ByVal data As Object, ByVal designation As String, ByVal physical As Boolean, ByVal facesBefore As Integer, ByVal volumeBefore As Double)
        Try
        If feature Is Nothing Then Throw New Exception("Threads.AddEx: returned no feature")
        If CInt(model.Threads.Count) < 1 Then Throw Mismatch("Threads.Count is 0 after Threads.AddEx")
        If CBool(feature.Suppress) Then Throw Mismatch("the thread feature is suppressed")
        readbacks("thread") = New Dictionary(Of String,Object) From {{"description",CStr(data.ThreadDescription)},{"nominal_diameter",CDbl(data.ThreadNominalDiameter)*1000},{"internal",CInt(data.ThreadDiameterOption)=CInt(ApiConstant("ThreadDiameterOptionConstants","seInternalMinorDiameter"))},{"left_handed",CInt(data.IsThreadLeftHanded)<>0},{"offset",CDbl(data.ThreadOffset)*1000},{"depth",If(CInt(data.ThreadDepthMethod)=CInt(ApiConstant("FeaturePropertyConstants","igFull")),Nothing,CObj(CDbl(data.ThreadDepth)*1000))},{"modeled",physical},{"suppressed",CBool(feature.Suppress)}}
        Dim facesAfter As Integer = FaceCount(doc)
        Dim volumeAfter As Double = BodyVolume(doc)
        If physical Then
            ' A modeled thread cuts or adds helical faces: more faces and a changed volume.
            If facesAfter <= facesBefore Then Throw Mismatch("modeled thread added no helical faces: " & CStr(facesBefore) & " faces before, " & CStr(facesAfter) & " after")
            If Math.Abs(volumeAfter - volumeBefore) <= Math.Abs(volumeBefore) * 0.000000001 Then Throw Mismatch("modeled thread left the volume unchanged (" & CStr(volumeBefore) & " m^3)")
        ElseIf facesAfter <> facesBefore Then
            Throw Mismatch("cosmetic thread changed the face count: " & CStr(facesBefore) & " before, " & CStr(facesAfter) & " after")
        End If
        CardNote("thread " & designation & " (" & CStr(data.ThreadDescription) & "), nominal " & CStr(Math.Round(CDbl(data.ThreadNominalDiameter) * 1000, 4)) & " mm, " & If(physical, "modeled", "cosmetic") & ": faces " & CStr(facesBefore) & " -> " & CStr(facesAfter) & ", volume " & CStr(Math.Round(volumeBefore * 1000000000.0, 3)) & " -> " & CStr(Math.Round(volumeAfter * 1000000000.0, 3)) & " mm3")
        Catch ex As Exception
            If Not ex.Data.Contains("FixtureLine") Then ex.Data("FixtureLine") = Erl()
            Throw
        End Try
    End Sub
    Private Function SurfaceBody(ByVal doc As Object, ByVal profile As Object, ByVal side As Integer, ByVal depth As Double) As Object
        Try
        doc.Constructions.ExtrudedSurfaces.AddFinite(1, TypedArray("Profile", New Object() {profile}), side, depth, True)
        Return doc.Constructions.Item(CInt(doc.Constructions.Count)).Body
        Catch ex As Exception
            If Not ex.Data.Contains("FixtureLine") Then ex.Data("FixtureLine") = Erl()
            Throw
        End Try
    End Function
    Private Function ExactVolume(ByVal body As Object) As Double
        ' Body.Volume runs at a reduced default accuracy: on oblique curved geometry it is off by up to 0.2 percent
        ' (a 3D sweep read 300.25 against an exact 299.43). Full requested accuracy converges to the exact volume.
        Try
            Dim volume, area, mass, achieved As Double, status As Integer
            Dim cog(2), cov(2), moments(5), principal(2), axes(8), radii(2) As Double
            body.ComputePhysicalProperties(1.0, 1.0, volume, area, mass, cog, cov, moments, principal, axes, radii, achieved, status)
            If status = 1 AndAlso volume > 0 AndAlso Not Double.IsNaN(volume) AndAlso Not Double.IsInfinity(volume) Then Return volume
            LogMessage("Exact volume status=" & CStr(status) & "; using Body.Volume")
        Catch ex As Exception
            LogMessage("Exact volume unavailable: " & SafeError(ex) & "; using Body.Volume")
        End Try
        Return CDbl(body.Volume)
    End Function
    Private Function Path3D(ByVal doc As Object, ByVal points As Array) As Object
        Try
        ' One connected 3D polyline as locked lines; the sweep follows the composite curve derived from its edges.
        Dim count As Integer = points.Length \ 3 - 1
        If count < 1 Then Throw New Exception("A 3D path needs at least two points")
        Dim sketch As Object = doc.Sketches3D.Add()
        sketch.Active = True
        Dim lines(count - 1) As Object
        For i As Integer = 0 To count - 1
            lines(i) = sketch.Lines3D.Add(CDbl(points.GetValue(3 * i)), CDbl(points.GetValue(3 * i + 1)), CDbl(points.GetValue(3 * i + 2)), CDbl(points.GetValue(3 * i + 3)), CDbl(points.GetValue(3 * i + 4)), CDbl(points.GetValue(3 * i + 5)))
        Next
        For i As Integer = 0 To count - 1
            sketch.Sketch3DRelations.AddLock(lines(i))
        Next
        sketch.Active = False
        Dim found As Object = sketch.Sketch3DFeature.Edges(ApiConstant("FeatureTopologyQueryTypeConstants", "igQueryAll"))
        If CInt(found.Count) <> count Then Throw New Exception("3D path has " & CStr(found.Count) & " edges; expected " & CStr(count))
        Dim items(count - 1) As Object
        For i As Integer = 0 To count - 1
            items(i) = found.Item(i + 1)
        Next
        Dim derived As Object = doc.Constructions.DerivedCurves.Add(count, TypedArray("Edge", items), ApiConstant("DerivedCurveTypeConstants", "igDCComposite"))
        Return derived.Edges(ApiConstant("FeatureTopologyQueryTypeConstants", "igQueryAll"))
        Catch ex As Exception
            If Not ex.Data.Contains("FixtureLine") Then ex.Data("FixtureLine") = Erl()
            Throw
        End Try
    End Function
    Private Function Sweep3D(ByVal doc As Object, ByVal path As Object, ByVal section As Object) As Object
        Try
        ' Edge-based trace curve (49), one profile-based cross section (48), material side igLeft, no start/end extents.
        Dim args As Object() = {1, TypedArray("Object", New Object() {path}), TypedArray("Int32", New Object() {ApiConstant("FeaturePropertyConstants", "igEdgeBasedCrossSection")}), 1, TypedArray("Profile", New Object() {section}), TypedArray("Int32", New Object() {ApiConstant("FeaturePropertyConstants", "igProfileBasedCrossSection")}), TypedArray("Object", New Object() {New Double() {0, 0}}), Nothing, ApiConstant("FeaturePropertyConstants", "igLeft"), ApiConstant("FeaturePropertyConstants", "igNone"), 0.0, Nothing, ApiConstant("FeaturePropertyConstants", "igNone"), 0.0, Nothing}
        Return InvokeModels(doc.Models, "AddSweptProtrusion", args)
        Catch ex As Exception
            If Not ex.Data.Contains("FixtureLine") Then ex.Data("FixtureLine") = Erl()
            Throw
        End Try
    End Function
    ' The flat spiral coil (measured on Solid Edge 2026, 2026-11-24, Solid Edge 2026). Constructions.HelicalCurves.AddSpiralCurve builds
    ' only with the axis given as an edge of a design body or of the base coordinate system (a profile's axis of revolution,
    ' a 2D or 3D sketch line and a construction-surface edge all leave the curve failed), and only with a base plane that
    ' contains the axis (the plane square to it fails). The start is a space point at the circle center. With the Y axis,
    ' RightHanded False winds it right-handed about +Y (from +X toward -Z first); the curve itself sits at the far end of
    ' the coordinate-system axis, but the sweep of the sketch along it puts the solid through the sketch (y -1..1).
    Private Function SpiralCoil(ByVal doc As Object, ByVal section As Object, ByVal axisName As String, ByVal cx As Double, ByVal cy As Double, ByVal cz As Double, ByVal pitch As Double, ByVal turns As Double, ByVal rightHand As Boolean) As Object
        Try
        If axisName <> "Y" Then Throw New Exception("spiral coil: only the Y axis is measured")
        stepName = "spiral curve"
        Dim axis As Object = doc.CoordinateSystems.Item(1).Axis(2)
        Dim r0 As Double = Math.Sqrt(cx * cx + cz * cz)
        Dim args As Object() = {axis, 1, TypedArray("PointTypeConstants", New Object() {ApiConstant("PointTypeConstants", "igSpacePoint")}), TypedArray("Object", New Object() {Nothing}), New Double() {cx, cy, cz}, BasePlane(doc, "XY"), Not rightHand, ApiConstant("SpiralCurveMethodType", "igSpiralCurveMethodEndDiameterAndTurns"), True, True, 2 * r0, 2 * (r0 + pitch * turns), turns, pitch}
        Dim method As System.Reflection.MethodInfo = ApiType("HelicalCurves").GetMethod("AddSpiralCurve")
        Dim curve As Object = method.Invoke(doc.Constructions.HelicalCurves, BindEnums(method, args))
        ' Late-bound HelicalCurve.Edges raises a type mismatch on the installed 2026; the imported signature works.
        Dim getEdges As System.Reflection.MethodInfo = ApiType("HelicalCurve").GetMethod("get_Edges")
        Dim edges As Object = getEdges.Invoke(curve, BindEnums(getEdges, New Object() {ApiConstant("FeatureTopologyQueryTypeConstants", "igQueryAll")}))
        If CInt(edges.Count) <> 1 Then Throw New Exception("spiral curve failed (" & CStr(edges.Count) & " edges)")
        stepName = "spiral sweep"
        Dim model As Object = Sweep3D(doc, edges, section)
        ' The winding: a quarter turn from the start, the wire lies on the rotated side (right hand about +Y: u x ... = -Z for +X).
        Dim ux As Double = cx / r0, uz As Double = cz / r0
        Dim vx As Double = If(rightHand, uz, -uz), vz As Double = If(rightHand, -ux, ux)
        Dim rq As Double = r0 + pitch / 4
        Dim body As Object = doc.Models.Item(1).Body
        If Not BodyContains(body, New Double() {rq * vx, cy, rq * vz}) OrElse BodyContains(body, New Double() {-rq * vx, cy, -rq * vz}) Then Throw New Exception("spiral coil wound the wrong way (quarter-turn point not inside the wire)")
        Return model
        Catch ex As Exception
            If Not ex.Data.Contains("FixtureLine") Then ex.Data("FixtureLine") = Erl()
            Throw
        End Try
    End Function
    Private Function BindEnums(ByVal method As System.Reflection.MethodInfo, ByVal values As Object()) As Object()
        Dim parameters As System.Reflection.ParameterInfo() = method.GetParameters()
        Dim actual(parameters.Length - 1) As Object
        For i As Integer = 0 To parameters.Length - 1
            Dim target As Type = parameters(i).ParameterType
            If target.IsByRef Then target = target.GetElementType()
            Dim v As Object = If(i < values.Length, values(i), System.Reflection.Missing.Value)
            If v IsNot Nothing AndAlso v IsNot System.Reflection.Missing.Value AndAlso target.IsEnum Then v = [Enum].ToObject(target, Convert.ToInt32(v))
            actual(i) = v
        Next
        Return actual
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
            doc = NewDocument(app, "SolidEdge.PartDocument")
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
        doc = NewDocument(app, "SolidEdge.SheetMetalDocument")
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
    Private Function InvokeMultiEdgeFlange(ByVal flanges As Object, ByVal values As Object()) As Object
        Dim method As System.Reflection.MethodInfo = ApiType("MultiEdgeFlanges").GetMethod("Add")
        If method Is Nothing Then Throw New Exception("Installed MultiEdgeFlanges.Add signature missing")
        Return method.Invoke(flanges, BindFlangeArguments(method, values))
    End Function
    Private Function EdgeStartsLow(ByVal edge As Object) As Boolean
        Dim start(2), finish(2) As Double
        edge.StartVertex.GetPointData(start)
        edge.EndVertex.GetPointData(finish)
        Dim axis As Integer = 0
        For k As Integer = 1 To 2
            If Math.Abs(finish(k) - start(k)) > Math.Abs(finish(axis) - start(axis)) Then axis = k
        Next
        Return start(axis) < finish(axis)
    End Function
    ' Real run on Solid Edge 2026 (2026-11-22): the from-end flange extents count from the edge's own start vertex (type 138) or end
    ' vertex (139); the two-offset type (140) takes the start-vertex offset first. The recipes count from the low end.
    Private Function FlangeExtent(ByVal edge As Object, ByVal kind As String) As Integer
        If kind = "offset" Then Return CInt(ApiConstant("FeaturePropertyConstants", "igFlangeFromBothEndsOfEdge"))
        Return CInt(ApiConstant("FeaturePropertyConstants", If(EdgeStartsLow(edge), "igFlangeStartFromEndEdge", "igFlangeEndFromEndEdge")))
    End Function
    Private Function FlangeWidth1(ByVal edge As Object, ByVal kind As String, ByVal first As Double, ByVal second As Double) As Double
        If kind = "offset" AndAlso Not EdgeStartsLow(edge) Then Return second
        Return first
    End Function
    Private Function FlangeWidth2(ByVal edge As Object, ByVal kind As String, ByVal first As Double, ByVal second As Double) As Double
        If kind = "offset" AndAlso Not EdgeStartsLow(edge) Then Return first
        Return second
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
            Dim volume As Double
            Try
                volume = CDbl(doc.Models.Item(i).Body.Volume)
            Catch readFailure As System.Runtime.InteropServices.COMException
                ' Measured on Solid Edge 2026: after an intersect the consumed tool body stays in the model list but has no readable body.
                Continue For
            End Try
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
        If label = "model.MultiEdgeFlanges.Add" OrElse label = "model.Flanges.Add" Then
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
        flangeDiagnosticText = "MultiEdgeFlanges.Add endpoints(m)=(" & String.Join(",", Array.ConvertAll(Of Double, String)(start, Function(v As Double) v.ToString("R", Globalization.CultureInfo.InvariantCulture))) & ") -> (" & String.Join(",", Array.ConvertAll(Of Double, String)(finish, Function(v As Double) v.ToString("R", Globalization.CultureInfo.InvariantCulture))) & "); side=" & CStr(side) & ", length(m)=" & CStr(height) & ", radius and neutral factor taken from the document rules (" & CStr(radius) & ", " & CStr(neutral) & "), angle(rad)=" & CStr(angle) & ", one edge"
        Dim method As System.Reflection.MethodInfo = ApiType("MultiEdgeFlanges").GetMethod("Add")
        If method Is Nothing Then Throw New Exception("Installed MultiEdgeFlanges.Add signature missing")
        If method.GetParameters().Length <> 26 Then Throw New Exception("Installed MultiEdgeFlanges.Add has " & CStr(method.GetParameters().Length) & " parameters; expected 26")
        If height <= 0 Then Throw New Exception("FlangeLength must be positive meters")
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

    Private jointRecords As New List(Of Object)()
    ' Read only AngularRelation3d: GroundRelation3d.GetDefinition failed in the probe.
    Private Sub ReadAngular(ByVal relation As Object, ByVal reversed2 As Boolean)
        Dim toPositive As Boolean, fromPositive As Boolean, ccw As Boolean
        Dim vx As Double, vy As Double, vz As Double
        relation.GetDefinition(toPositive, fromPositive, ccw, vx, vy, vz)
        If Not toPositive OrElse Not fromPositive OrElse Not ccw Then Throw New Exception("Angular definition side flags differ from measured route")
        Dim record As New Dictionary(Of String,Object) From {{"angular_angle_deg",CDbl(relation.Angle)*180/Math.PI},{"requested_reverse2",reversed2},{"definition_vector",New Double(){vx,vy,vz}}}
        Dim poses As New List(Of Object)
        For Each occurrence As Object In New Object(){relation.Occurrence1,relation.Occurrence2}
            Dim x As Double,y As Double,z As Double,ax As Double,ay As Double,az As Double
            occurrence.GetTransform(x,y,z,ax,ay,az)
            poses.Add(New Double(){x,y,z,ax,ay,az})
        Next
        record("occurrence_transforms")=poses
        Dim serializer As New JavaScriptSerializer()
        CardNote("Angular read-back: " & serializer.Serialize(record))
    End Sub
    Private Sub CheckJoint(ByVal relation As Object, ByVal kind As String, ByVal offset As Double, ByVal angle As Double, ByVal aligned As Boolean)
        Dim status As Integer=CInt(relation.Status), detailed As Integer=CInt(relation.DetailedStatus)
        Dim record As New Dictionary(Of String,Object) From {{"kind",kind},{"status",status},{"detailed_status",detailed}}
        jointRecords.Add(record)
        Dim misses As New List(Of String)()
        CompareNumber(misses,"joint status",status,ApiConstant("Relation3dStatusConstants","igRelation3dStatusSolved"),0)
        CompareNumber(misses,"joint detailed status",detailed,ApiConstant("Relation3dDetailedStatusConstants","igRelation3dDetailedStatusSolved"),0)
        Dim topology1 As Boolean=False,topology2 As Boolean=False
        Dim element1 As Object=relation.GetElement1(topology1),element2 As Object=relation.GetElement2(topology2)
        record("references")=New Boolean(){element1 IsNot Nothing,element2 IsNot Nothing}
        If element1 Is Nothing OrElse element2 Is Nothing OrElse relation.Occurrence1 Is Nothing OrElse relation.Occurrence2 Is Nothing Then misses.Add("joint must retain two occurrence geometry references")
        If kind="planar" Then
            record("offset_mm")=CDbl(relation.Offset)*1000
            record("normals_aligned")=CBool(relation.NormalsAligned)
            CompareNumber(misses,"joint offset mm",record("offset_mm"),offset*1000,LengthTolerance)
            If CBool(record("normals_aligned"))<>aligned Then misses.Add("joint normal alignment: measured " & CStr(record("normals_aligned")) & ", expected " & CStr(aligned))
        ElseIf kind="ranged" Then
            ' offset = range low, angle = range high (meters), aligned = normals aligned; re-read after the poses.
            record("range_mm")=New Double(){CDbl(relation.RangeLow)*1000,CDbl(relation.RangeHigh)*1000}
            If Not CBool(relation.RangedOffset) Then misses.Add("joint travel range is no longer set")
            CompareNumber(misses,"joint range low mm",CDbl(relation.RangeLow)*1000,offset*1000,LengthTolerance)
            CompareNumber(misses,"joint range high mm",CDbl(relation.RangeHigh)*1000,angle*1000,LengthTolerance)
            If CBool(relation.NormalsAligned)<>aligned Then misses.Add("joint normal alignment: measured " & CStr(relation.NormalsAligned) & ", expected " & CStr(aligned))
        ElseIf kind="axialz" Then
            ' aligned = the turn about the axis is free
            record("fixed_rotate")=CBool(relation.FixedRotate)
            If CBool(relation.FixedRotate)=aligned Then misses.Add("axial FixedRotate is " & CStr(relation.FixedRotate) & ", expected " & CStr(Not aligned))
        ElseIf kind="angular" Then
            record("angle_deg")=CDbl(relation.Angle)*180/Math.PI
            CompareNumber(misses,"joint angle deg",record("angle_deg"),angle*180/Math.PI,0.01)
        End If
        If misses.Count>0 Then
            Dim ex As New Exception(String.Join("; ",misses.ToArray()))
            ex.Data("ExpectationMismatch")=True
            Throw ex
        End If
    End Sub
    ' Fusion joints of the F10 recipes: a pin (bottom center at its origin) on the top-face center of a block (z 0..10), axis Z.
    ' Measured on Solid Edge 2026 (2026-11-23, Solid Edge 2026): the block's own base coordinate system gives the axis the block has no
    ' feature for (CoordinateSystems.Item(1).Axis(3) is an edge AddAxial accepts), so the parts stay as the recipe makes them.
    '   rigid    = planar mate pin bottom / block top (offset) + pin YZ flush block YZ + pin XZ flush block XZ
    '   revolute = axial pin Z axis / block Z axis with FixedRotate False (it defaults to True, which locks the turn) + the mate
    '   slider   = the two flush plane pairs (Z stays free)
    ' Occurrence.Move and Rotate raise E_FAIL on every occurrence, so the freedom is proved with PutTransform: a locked
    ' coordinate snaps back to the solved pose, a free one keeps the new value.
    Private Function ComponentFile(ByVal doc As Object, ByVal partId As String) As String
        Dim keep As String = currentRecipe
        Try
            DBuildPart(doc.Application, partId)
        Finally
            currentRecipe = keep
        End Try
        Return Dependency(partId)
    End Function
    Private Function OccurrenceFaceZ(ByVal occurrence As Object, ByVal z As Double, ByVal halfWidth As Double) As Object
        Dim faces As Object = occurrence.OccurrenceDocument.Models.Item(1).Body.Faces(ApiConstant("FeatureTopologyQueryTypeConstants", "igQueryAll"))
        Dim found As New List(Of Object)()
        For i As Integer = 1 To CInt(faces.Count)
            Dim f As Object = faces.Item(i)
            Dim lo(2), hi(2) As Double
            f.GetRange(lo, hi)
            If Math.Abs(hi(2) - lo(2)) < 0.0000001 AndAlso Math.Abs(lo(2) - z) < 0.000001 AndAlso (halfWidth = 0 OrElse Math.Abs(hi(0) - halfWidth) < 0.000001) Then found.Add(f)
        Next
        Return Unique(found, "planar face at z " & CStr(z * 1000) & " mm")
    End Function
    Private Function JointPlanar(ByVal doc As Object, ByVal a As Object, ByVal b As Object, ByVal aligned As Boolean, ByVal offset As Double, ByVal pa As Double(), ByVal pb As Double()) As Object
        Dim relation As Object = doc.Relations3d.AddPlanar(a, b, aligned, pa, pb)
        relation.FixedOffset = True
        relation.Offset = offset
        relation.NormalsAligned = aligned
        Return relation
    End Function
    Private Function PoseOf(ByVal occurrence As Object) As Double()
        Dim x, y, z, ax, ay, az As Double
        occurrence.GetTransform(x, y, z, ax, ay, az)
        Return New Double() {x, y, z, ax, ay, az}
    End Function
    Private Sub LockedAngleJoint(ByVal doc As Object, ByVal block As Object, ByVal pin As Object, ByVal offset As Double, ByVal angleDeg As Double)
        CardNote("Rigid set at requested angle; pose and all six locked coordinates are read back")
        FusionJoint(doc, block, pin, "rigid", offset, angleDeg)
    End Sub
    Private Sub FusionJoint(ByVal doc As Object, ByVal block As Object, ByVal pin As Object, ByVal kind As String, ByVal offset As Double, Optional ByVal angleDeg As Double = 0)
        stepName = "joint " & kind
        Dim z0 As Double = 0.01 + offset
        If angleDeg <> 0 Then
            pin.PutTransform(0, 0, z0, 0, 0, angleDeg * Math.PI / 180)
            ' Reflected AddRigidSet(Int32, Object[]&); use the occurrence interface SAFEARRAY.
            Dim rigid As Object = doc.Relations3d.AddRigidSet(2, TypedArray("Occurrence", New Object() {block, pin}))
            Dim status As Integer = CInt(rigid.Status), detailed As Integer = CInt(rigid.DetailedStatus)
            jointRecords.Add(New Dictionary(Of String, Object) From {{"kind", "rigid"}, {"status", status}, {"detailed_status", detailed}})
            If status <> CInt(ApiConstant("Relation3dStatusConstants", "igRelation3dStatusSolved")) OrElse detailed <> CInt(ApiConstant("Relation3dDetailedStatusConstants", "igRelation3dDetailedStatusSolved")) Then Throw New Exception("Rigid set did not solve")
        Else
        ' Start the pin away from the joint so the solver has to pull it in (a slider keeps its height, so it starts at the joint height).
        pin.PutTransform(0.03, 0.02, If(kind = "slider", z0, 0.05), 0, 0, 0)
        Dim top As Object = doc.CreateReference(block, OccurrenceFaceZ(block, 0.01, 0))
        Dim bottom As Object = doc.CreateReference(pin, OccurrenceFaceZ(pin, 0, 0.0025))
        Dim mid As Double() = {0, 0, 0.005}
        If kind = "revolute" Then
            Dim axial As Object = doc.Relations3d.AddAxial(doc.CreateReference(pin, pin.OccurrenceDocument.CoordinateSystems.Item(1).Axis(3)), doc.CreateReference(block, block.OccurrenceDocument.CoordinateSystems.Item(1).Axis(3)), True)
            axial.FixedRotate = False
            CheckJoint(axial, "axial", 0, 0, False)
        Else
            For Each name As String In New String() {"YZ", "XZ"}
                CheckJoint(JointPlanar(doc, doc.CreateReference(pin, BasePlane(pin.OccurrenceDocument, name)), doc.CreateReference(block, BasePlane(block.OccurrenceDocument, name)), True, 0, mid, mid), "planar", 0, 0, True)
            Next
        End If
        If kind <> "slider" Then CheckJoint(JointPlanar(doc, bottom, top, False, offset, New Double() {0, 0, 0}, New Double() {0, 0, 0.01}), "planar", offset, 0, False)
        End If
        Dim pose As Double() = PoseOf(pin)
        Dim misses As New List(Of String)()
        CompareNumber(misses, "joint pin x mm", pose(0) * 1000, 0, LengthTolerance)
        CompareNumber(misses, "joint pin y mm", pose(1) * 1000, 0, LengthTolerance)
        CompareNumber(misses, "joint pin z mm", pose(2) * 1000, z0 * 1000, LengthTolerance)
        CompareNumber(misses, "joint turn z degrees", pose(5) * 180 / Math.PI, angleDeg, 0.01)
        CompareNumber(misses, "joint tilt x", pose(3), 0, 0.000001)
        CompareNumber(misses, "joint tilt y", pose(4), 0, 0.000001)
        ' name, coordinate index, delta, free for this joint
        Dim tests As Object()() = {New Object() {"z +7 mm", 2, 0.007, kind = "slider"}, New Object() {"x +3 mm", 0, 0.003, False}, New Object() {"y +3 mm", 1, 0.003, False},
                                   New Object() {"turn about z +40", 5, 40 * Math.PI / 180, kind = "revolute"}, New Object() {"tilt about x +10", 3, 10 * Math.PI / 180, False}, New Object() {"tilt about y +10", 4, 10 * Math.PI / 180, False}}
        Dim freedom As New List(Of String)()
        For Each t As Object() In tests
            Dim k As Integer = CInt(t(1)), target As Double() = CType(pose.Clone(), Double())
            target(k) += CDbl(t(2))
            pin.PutTransform(target(0), target(1), target(2), target(3), target(4), target(5))
            Dim got As Double() = PoseOf(pin)
            Dim kept As Boolean = Math.Abs(got(k) - target(k)) < 0.000001
            Dim back As Boolean = Math.Abs(got(k) - pose(k)) < 0.000001
            freedom.Add(CStr(t(0)) & If(kept, " free", If(back, " locked", " moved elsewhere")))
            If CBool(t(3)) AndAlso Not kept Then misses.Add("joint " & kind & ": " & CStr(t(0)) & " should stay free but went to " & CStr(got(k)))
            If Not CBool(t(3)) AndAlso Not back Then misses.Add("joint " & kind & ": " & CStr(t(0)) & " should be locked but read " & CStr(got(k)))
            pin.PutTransform(pose(0), pose(1), pose(2), pose(3), pose(4), pose(5))
        Next
        LogMessage("joint " & kind & ": " & String.Join(", ", freedom.ToArray()))
        If misses.Count > 0 Then
            Dim ex As New Exception(String.Join("; ", misses.ToArray()))
            ex.Data("ExpectationMismatch") = True
            Throw ex
        End If
    End Sub
    ' Drive a slider (distance up from the joint) or a revolute (angle about Z) without capturing the position: the pin is
    ' moved along its free direction and must stay there (measured on Solid Edge 2026: the relations stay solved and the pose persists).
    Private Sub DriveJoint(ByVal pin As Object, ByVal kind As String, ByVal distance As Double, ByVal angleDeg As Double)
        stepName = "drive joint " & kind
        Dim pose As Double() = PoseOf(pin)
        Dim k As Integer = If(kind = "slider", 2, 5)
        Dim target As Double = If(kind = "slider", 0.01 + distance, angleDeg * Math.PI / 180)
        pose(k) = target
        pin.PutTransform(pose(0), pose(1), pose(2), pose(3), pose(4), pose(5))
        Dim got As Double() = PoseOf(pin)
        If Math.Abs(got(k) - target) > 0.000001 Then
            Dim ex As New Exception("driven " & kind & " did not stay: expected " & CStr(target) & ", read " & CStr(got(k)))
            ex.Data("ExpectationMismatch") = True
            Throw ex
        End If
    End Sub
    Private Sub CheckAssembly(ByVal doc As Object, ByVal components As Integer, ByVal relations As Integer, ByVal joints As Integer)
        Dim misses As New List(Of String)()
        If components >= 0 Then CompareNumber(misses,"assembly components",doc.Occurrences.Count,components,0)
        CompareNumber(misses,"assembly relationships",doc.Relations3d.Count,relations,0)
        CompareNumber(misses,"assembly joints",jointRecords.Count,joints,0)
        If misses.Count>0 Then
            Dim ex As New Exception(String.Join("; ",misses.ToArray()))
            ex.Data("ExpectationMismatch")=True
            Throw ex
        End If
    End Sub

    Private Function CurvedEdgeAt(ByVal model As Object, ByVal x As Double, ByVal y As Double, ByVal z As Double, ByVal tx As Double, ByVal ty As Double, ByVal tz As Double) As Object
        Dim matches As New List(Of Object)()
        Dim edges As Object=model.Body.Edges(ApiConstant("FeatureTopologyQueryTypeConstants","igQueryAll"))
        For i As Integer=1 To CInt(edges.Count)
            Dim edge As Object=edges.Item(i)
            If Not CBool(edge.IsClosed) Then Continue For
            Dim points() As Double={x,y,z}, guess(0), deviations(0), parameters(0), evaluated(2), tangent(2) As Double
            Dim flags(0) As Integer
            deviations(0)=0.0000001
            edge.GetParamAtPoint(1,points,guess,deviations,parameters,flags)
            edge.GetPointAtParam(1,parameters,evaluated)
            edge.GetTangent(1,parameters,tangent)
            Dim distance As Double=Math.Sqrt((evaluated(0)-x)^2+(evaluated(1)-y)^2+(evaluated(2)-z)^2)
            Dim norm As Double=Math.Sqrt(tangent(0)^2+tangent(1)^2+tangent(2)^2)*Math.Sqrt(tx^2+ty^2+tz^2)
            If flags(0)=0 AndAlso distance<0.0000001 AndAlso norm>0 AndAlso Math.Abs(tangent(0)*tx+tangent(1)*ty+tangent(2)*tz)/norm>0.999999 Then matches.Add(edge)
        Next
        Return Unique(matches,"closed curved edge")
    End Function
    ' ---- Assemblies A11 and up (booklet v1.80). Every route below was measured on Solid Edge 2026 (Solid Edge 2026, 2026-11-23, own
    ' hidden instance, probe logs seb-a9feas2..8); see builders/docs/solidedge-api.md, "Assemblies A11 and up".
    Private readbacks As New Dictionary(Of String,Object)()
    Private cardNotes As New List(Of String)()
    Private Sub CardNote(ByVal text As String)
        If Not cardNotes.Contains(text) Then cardNotes.Add(text)
    End Sub
    Private Function Mismatch(ByVal text As String) As Exception
        Dim ex As New Exception(text)
        ex.Data("ExpectationMismatch") = True
        Return ex
    End Function
    Private Function InvokeByRef(ByVal iface As String, ByVal target As Object, ByVal member As String, ByVal args() As Object) As Object
        ' Members with ByRef or typed array arguments (SetSuppressComponent, AssemblyPatterns.Create, MirrorParts.AddByBodies)
        ' raise a type mismatch through late binding; the installed interface takes them.
        Return ApiType(iface).GetMethod(member).Invoke(target, args)
    End Function
    ' A failed build must not leave a half-built file that a later design would reuse, so closing and deleting never throw here.
    Private Sub CloseQuietly(ByVal document As Object)
        If document Is Nothing Then Return
        Try
            document.Close(False, System.Reflection.Missing.Value, False)
        Catch ex As Exception
            LogMessage(currentRecipe & " close after failure: " & SafeError(ex))
        End Try
    End Sub
    Private Sub DeleteQuietly(ByVal filename As String)
        Try
            If File.Exists(filename) Then File.Delete(filename)
        Catch ex As Exception
            LogMessage(currentRecipe & " cleanup " & Path.GetFileName(filename) & ": " & SafeError(ex))
        End Try
    End Sub
    ' A subassembly: its own case <design>/<name>, saved once per run as <name>.asm beside the assembly that places it.
    Private Function SubAssemblyFile(ByVal doc As Object, ByVal caseId As String, ByVal name As String) As String
        Dim target As String = Path.Combine(RunFolder, name & ".asm")
        If File.Exists(target) Then Return target
        Dim keepRecipe As String = currentRecipe
        Dim keepJoints As New List(Of Object)(jointRecords)
        Dim subDoc As Object = Nothing
        Dim done As Boolean = False
        Try
            stepName = "subassembly " & name
            subDoc = NewDocument(doc.Application, "SolidEdge.AssemblyDocument")
            BlankProperties(subDoc)
            subDoc.SaveAs(target)
            BuildDesign(subDoc, caseId)
            BlankProperties(subDoc)
            subDoc.Save()
            done = True
        Finally
            CloseQuietly(subDoc)
            If Not done Then DeleteQuietly(target)
            jointRecords.Clear()
            jointRecords.AddRange(keepJoints)
            currentRecipe = keepRecipe
        End Try
        Return target
    End Function
    ' Family of Parts (A26): a w x d x h block plus a top step of the extra height; "Default" suppresses the step, "Tall" keeps it.
    Private Function FamilyPartFile(ByVal doc As Object, ByVal name As String, ByVal w As Double, ByVal d As Double, ByVal h As Double, ByVal extra As Double) As String
        Dim target As String = Path.Combine(RunFolder, name & ".par")
        If File.Exists(target) Then Return target
        Dim part As Object = Nothing
        Dim done As Boolean = False
        Try
            stepName = "family part " & name
            part = NewDocument(doc.Application, "SolidEdge.PartDocument")
            part.ModelingMode = 2
            Dim xy As Object = BasePlane(part, "XY")
            Dim stepFeature As Object = Nothing
            For Each level As Integer In New Integer() {0, 1}
                Dim plane As Object = If(level = 0, xy, part.RefPlanes.AddParallelByDistance(xy, h, ApiConstant("ReferenceElementConstants", "igNormalSide"), False, False, True))
                Dim profile As Object = part.ProfileSets.Add().Profiles.Add(plane)
                Dim corners As Double()() = {New Double() {-w / 2, -d / 2}, New Double() {w / 2, -d / 2}, New Double() {w / 2, d / 2}, New Double() {-w / 2, d / 2}}
                Dim lines(3) As Object
                For i As Integer = 0 To 3
                    Dim a As Double() = corners(i), b As Double() = corners((i + 1) Mod 4)
                    lines(i) = profile.Lines2d.AddBy2Points(Coordinate(profile, a(0), a(1), 0, 0), Coordinate(profile, a(0), a(1), 0, 1), Coordinate(profile, b(0), b(1), 0, 0), Coordinate(profile, b(0), b(1), 0, 1))
                Next
                For i As Integer = 0 To 3
                    profile.Relations2d.AddKeypoint(lines(i), 1, lines((i + 1) Mod 4), 0)
                Next
                If CInt(profile.[End](1)) <> 0 Then Throw New Exception("family part profile did not close")
                profile.Visible = False
                If level = 0 Then
                    Dim profiles As Array = Array.CreateInstance(ApiType("Profile"), 1)
                    profiles.SetValue(profile, 0)
                    part.Models.AddFiniteExtrudedProtrusion(1, profiles, 2, h)
                Else
                    stepFeature = part.Models.Item(1).ExtrudedProtrusions.AddFinite(profile, 2, 2, extra)
                End If
            Next
            BlankProperties(part)
            part.SaveAs(target)
            Dim members As Object = part.FamilyMembers
            Dim tall As Object = members.Add("Tall")
            Dim normal As Object = members.Add("Default")
            normal.AddSuppressedFeature(stepFeature)
            Dim lo(2), hi(2) As Double
            normal.Apply()
            part.Models.Item(1).Body.GetExactRange(lo, hi)
            If Math.Abs(hi(2) - h) > 0.0000001 Then Throw New Exception("family member Default is " & CStr(hi(2) * 1000) & " mm high, expected " & CStr(h * 1000))
            ' Each member's own file (<name>_<member>.par), written by Populate: an assembly places the member file
            ' (measured on Solid Edge 2026: AddFamilyByFilename(master, member) places the master's active state, 12 high for Default).
            For Each member As Object In New Object() {normal, tall}
                member.DocumentName = Path.Combine(RunFolder, name & "_" & CStr(member.Name) & ".par")
                member.Populate()
                If Not File.Exists(CStr(member.DocumentName)) Then Throw New Exception("family member file " & CStr(member.DocumentName) & " was not written")
            Next
            tall.Apply()
            part.Models.Item(1).Body.GetExactRange(lo, hi)
            If Math.Abs(hi(2) - h - extra) > 0.0000001 Then Throw New Exception("family member Tall is " & CStr(hi(2) * 1000) & " mm high, expected " & CStr((h + extra) * 1000))
            BlankProperties(part)
            part.Save()
            done = True
        Finally
            CloseQuietly(part)
            If Not done Then
                DeleteQuietly(target)
                For Each member As String In New String() {"Default", "Tall"}
                    DeleteQuietly(Path.Combine(RunFolder, name & "_" & member & ".par"))
                Next
            End If
        End Try
        Return target
    End Function
    ' Occurrences.AddFamilyByFilename places the named member (switching an existing occurrence to the other member
    ' fails: SwapFamilyMember E_FAIL, Replace leaves it unchanged), so each twin places its member directly.
    Private Function PlaceFamilyMember(ByVal doc As Object, ByVal filename As String, ByVal member As String) As Object
        Dim memberFile As String = Path.Combine(Path.GetDirectoryName(filename), Path.GetFileNameWithoutExtension(filename) & "_" & member & ".par")
        Dim occurrence As Object = doc.Occurrences.AddByFilename(memberFile)
        If Not CBool(occurrence.IsFamilyOfParts) Then Throw Mismatch("placed member " & member & " is not a family member")
        Return occurrence
    End Function
    Private Function CopyPartFile(ByVal source As String, ByVal name As String) As String
        Dim target As String = Path.Combine(RunFolder, name & ".par")
        File.Copy(source, target, True)
        Return target
    End Function
    ' The source part edited in place after the assembly references it (A23c): its first extrusion set to the height,
    ' saved, and the assembly then shows the new height.
    Private Sub EditPartHeight(ByVal doc As Object, ByVal occurrence As Object, ByVal height As Double)
        stepName = "edit source part"
        doc.Save()
        Dim filename As String = CStr(occurrence.OccurrenceFileName)
        ' The assembly may already hold the part open; then the edit goes through that document and it is not closed here.
        Dim alreadyOpen As Boolean = False
        For i As Integer = 1 To CInt(doc.Application.Documents.Count)
            If String.Equals(CStr(doc.Application.Documents.Item(i).FullName), filename, StringComparison.OrdinalIgnoreCase) Then alreadyOpen = True
        Next
        Dim part As Object = doc.Application.Documents.Open(filename)
        Try
        Dim lo0(2), hi0(2) As Double
        part.Models.Item(1).Body.GetExactRange(lo0, hi0)
        Dim extrusion As Object = part.Models.Item(1).ExtrudedProtrusions.Item(1)
        ' Measured on Solid Edge 2026: ExtrudedProtrusion has no Get/SetDistanceExtent; its finite extent is the Depth property.
        extrusion.Depth = height
        part.Models.Item(1).Recompute()
        Dim lo1(2), hi1(2) As Double
        part.Models.Item(1).Body.GetExactRange(lo1, hi1)
        If Math.Abs(hi1(2) - lo1(2) - height) > 0.0000001 Then Throw Mismatch("edited source part is " & CStr((hi1(2) - lo1(2)) * 1000) & " mm high, expected " & CStr(height * 1000))
        BlankProperties(part)
        part.Save()
        Finally
            If Not alreadyOpen Then part.Close(False, System.Reflection.Missing.Value, False)
        End Try
        Dim lo(2), hi(2) As Double
        occurrence.OccurrenceDocument.Models.Item(1).Body.GetExactRange(lo, hi)
        If Math.Abs(hi(2) - lo(2) - height) > 0.0000001 Then Throw Mismatch("the assembly still shows the source part " & CStr((hi(2) - lo(2)) * 1000) & " mm high after the edit")
    End Sub
    ' A new mirrored part file (A20c): the source design rebuilt, then Mirror Part of its body about a base plane, the original removed.
    Private Function MirroredPartFile(ByVal doc As Object, ByVal sourceId As String, ByVal name As String, ByVal plane As String) As String
        Dim target As String = Path.Combine(RunFolder, name & ".par")
        If File.Exists(target) Then Return target
        Dim keepRecipe As String = currentRecipe
        Dim keepJoints As New List(Of Object)(jointRecords)
        Dim part As Object = Nothing
        Dim done As Boolean = False
        Try
            stepName = "mirrored part " & name
            part = NewDocument(doc.Application, "SolidEdge.PartDocument")
            part.ModelingMode = 2
            BuildDesign(part, sourceId)
            Dim model As Object = part.Models.Item(1)
            Dim before As Double = ExactVolume(model.Body)
            Dim lo(2), hi(2) As Double
            model.Body.GetExactRange(lo, hi)
            Dim owner As Object = Nothing
            Try
                owner = model.MirrorParts
            Catch
                owner = part.MirrorParts
            End Try
            ' Two points just inside the source's box corners at +Y (one is cut away by a rounded corner), tested before the mirror.
            Dim corners As Double()() = {New Double() {hi(0) - 0.0001, hi(1) - 0.0001, (lo(2) + hi(2)) / 2}, New Double() {lo(0) + 0.0001, hi(1) - 0.0001, (lo(2) + hi(2)) / 2}}
            Dim sourceIn(1) As Boolean
            For c As Integer = 0 To 1
                sourceIn(c) = BodyContains(model.Body, corners(c))
            Next
            Dim bodies() As Object = {model.Body}
            InvokeByRef("MirrorParts", owner, "AddByBodies", New Object() {BasePlane(part, plane), 1, bodies, True})
            model = part.Models.Item(1)
            Dim after As Double = ExactVolume(model.Body)
            Dim lo2(2), hi2(2) As Double
            model.Body.GetExactRange(lo2, hi2)
            Dim k As Integer = If(plane = "YZ", 0, If(plane = "XZ", 1, 2))
            ' The body must be the mirror image: a point inside the source near its box corner is outside the result
            ' when the corner is rounded, and its mirror point the other way round (checked on both sides).
            For c As Integer = 0 To 1
                Dim mirrored As Double() = CType(corners(c).Clone(), Double())
                mirrored(k) = -corners(c)(k)
                If sourceIn(c) <> BodyContains(model.Body, mirrored) Then Throw Mismatch("mirrored part is not the mirror image of " & sourceId & " (corner test at " & CStr(mirrored(0) * 1000) & ", " & CStr(mirrored(1) * 1000) & " mm)")
            Next
            If Math.Abs(after - before) > before * 0.000001 OrElse Math.Abs(lo2(k) + hi(k)) > 0.0000001 OrElse Math.Abs(hi2(k) + lo(k)) > 0.0000001 Then
                Throw Mismatch("mirrored part: volume " & CStr(after * 1.0E9) & " (was " & CStr(before * 1.0E9) & ") mm3, range on the mirror axis " & CStr(lo2(k) * 1000) & ".." & CStr(hi2(k) * 1000) & " mm")
            End If
            BlankProperties(part)
            part.SaveAs(target)
            BlankProperties(part)
            part.SaveAs(Path.ChangeExtension(target, ".step"))
            done = True
        Finally
            CloseQuietly(part)
            If Not done Then
                DeleteQuietly(target)
                DeleteQuietly(Path.ChangeExtension(target, ".step"))
            End If
            jointRecords.Clear()
            jointRecords.AddRange(keepJoints)
            currentRecipe = keepRecipe
        End Try
        Return target
    End Function
    ' The assembly's own base plane normal to an axis (X -> the YZ plane), found by its normal like BasePlane.
    Private Function AsmBasePlane(ByVal doc As Object, ByVal axisName As String) As Object
        Dim axis As Integer = "XYZ".IndexOf(axisName)
        Dim matches As New List(Of Object)()
        Try
            For i As Integer = 1 To 3
                Dim candidate As Object = doc.AsmRefPlanes.Item(i)
                Dim normal(2), root(2) As Double
                candidate.GetNormal(normal)
                candidate.GetRootPoint(root)
                If Math.Abs(normal(axis)) > 0.999999 AndAlso Math.Abs(root(axis)) < 0.0000001 Then matches.Add(candidate)
            Next
        Catch ex As Exception
            ' Measured order of a new assembly's base planes: 1 = XY (top), 2 = YZ (right), 3 = XZ (front).
            matches.Clear()
            matches.Add(doc.AsmRefPlanes.Item(If(axis = 2, 1, If(axis = 0, 2, 3))))
        End Try
        If matches.Count <> 1 Then Throw New Exception("Expected one assembly base plane normal to " & axisName & "; found " & matches.Count)
        Return matches(0)
    End Function
    ' Occurrence.Mirror makes a new instance of the same file, turned 180 degrees about an axis in the plane (no
    ' reflection: AssemblyMirrors has no Add). Its box must be the original's mirrored across the plane.
    Private Function MirrorOccurrence(ByVal doc As Object, ByVal occurrence As Object, ByVal axisName As String, ByVal offset As Double) As Object
        Dim count As Integer = CInt(doc.Occurrences.Count)
        Dim basePlane As Object = AsmBasePlane(doc, axisName)
        Dim normal(2) As Double
        Dim side As Double = 1
        Try
            basePlane.GetNormal(normal)
            side = Math.Sign(normal("XYZ".IndexOf(axisName)))
        Catch
        End Try
        ' Measured on Solid Edge 2026: the assembly XZ base plane's normal is -Y, so the offset is taken along the plane's own normal.
        Dim plane As Object = doc.AsmRefPlanes.AddParallelByDistance(basePlane, offset * side, ApiConstant("ReferenceElementConstants", "igNormalSide"), False, False)
        occurrence.Mirror(plane)
        If CInt(doc.Occurrences.Count) <> count + 1 Then Throw Mismatch("Mirror added " & CStr(CInt(doc.Occurrences.Count) - count) & " occurrences, expected 1")
        Dim made As Object = doc.Occurrences.Item(CInt(doc.Occurrences.Count))
        Dim lo(2), hi(2), lo2(2), hi2(2) As Double
        occurrence.GetRangeBox(lo, hi)
        made.GetRangeBox(lo2, hi2)
        Dim k As Integer = "XYZ".IndexOf(axisName)
        For i As Integer = 0 To 2
            Dim wantLo As Double = If(i = k, 2 * offset - hi(i), lo(i)), wantHi As Double = If(i = k, 2 * offset - lo(i), hi(i))
            If Math.Abs(lo2(i) - wantLo) > 0.000001 OrElse Math.Abs(hi2(i) - wantHi) > 0.000001 Then Throw Mismatch("mirrored occurrence box axis " & CStr(i) & ": " & CStr(lo2(i) * 1000) & ".." & CStr(hi2(i) * 1000) & " mm, expected " & CStr(wantLo * 1000) & ".." & CStr(wantHi * 1000))
        Next
        For i As Integer = CInt(made.Relations3d.Count) To 1 Step -1
            made.Relations3d.Item(i).Delete()
        Next
        Return made
    End Function
    ' Pattern Parts on an occurrence (a part or a subassembly): a Layout sketch on the assembly XY plane holds a circle at
    ' the occurrence and a rectangular or circular sketch pattern of it; AssemblyPatterns.Create copies the occurrence.
    Private Sub PatternOccurrence(ByVal doc As Object, ByVal occurrence As Object, ByVal kind As String, ByVal count As Integer, ByVal stepValue As Double, ByVal direction As String)
        stepName = "pattern " & kind
        Dim x, y, z, ax, ay, az As Double
        occurrence.GetTransform(x, y, z, ax, ay, az)
        Dim layout As Object = doc.Layouts.Add(AsmBasePlane(doc, "Z"))
        Dim profile As Object = layout.Profile
        Dim circle As Object
        Dim sketchPattern As Object
        Dim items(0) As Object
        If kind = "linear" Then
            Dim px As Double = Coordinate(profile, x, y, 0, 0), py As Double = Coordinate(profile, x, y, 0, 1)
            circle = profile.Circles2d.AddByCenterRadius(px, py, 0.002)
            items(0) = circle
            Dim span As Double = stepValue * (count - 1)
            ' Fixed offset: the spacing is used as given (fit spreads the count over the span, which lost a copy for 2 and off-origin masters).
            If direction = "X" Then
                sketchPattern = profile.RectangularPatterns2d.AddEx(items, 1, px, py, span, 0.01, 0, ApiConstant("PatternOffsetTypeConstants", "sePatternFixedOffset"), count, 1, stepValue, 0.01)
            Else
                sketchPattern = profile.RectangularPatterns2d.AddEx(items, 1, px, py, 0.01, span, 0, ApiConstant("PatternOffsetTypeConstants", "sePatternFixedOffset"), 1, count, 0.01, stepValue)
            End If
        Else
            Dim px As Double = Coordinate(profile, x, y, 0, 0), py As Double = Coordinate(profile, x, y, 0, 1)
            circle = profile.Circles2d.AddByCenterRadius(px, py, 0.002)
            items(0) = circle
            sketchPattern = profile.CircularPatterns2d.AddByCircleEx(items, 1, 0, 0, Math.Sqrt(x * x + y * y), Math.Atan2(py, px), ApiConstant("Geom2dOrientationConstants", "igGeom2dOrientCounterClockwise"), ApiConstant("PatternOffsetTypeConstants", "sePatternFixedOffset"), count, stepValue)
        End If
        Try
            profile.[End](1)
        Catch ex As Exception
            LogMessage(currentRecipe & " pattern layout End: " & SafeError(ex))
        End Try
        Dim masters(0) As Object
        masters(0) = occurrence
        Dim before As Integer = CInt(doc.AssemblyPatterns.Count)
        Dim occurrencesBefore As Integer = CInt(doc.Occurrences.Count)
        InvokeByRef("AssemblyPatterns", doc.AssemblyPatterns, "Create", New Object() {"Pattern" & CStr(before + 1), masters, sketchPattern, circle})
        Dim made As Object = doc.AssemblyPatterns.Item(before + 1)
        LogMessage(currentRecipe & " pattern " & kind & ": " & CStr(made.Count) & " pattern items, occurrences " & CStr(occurrencesBefore) & " -> " & CStr(doc.Occurrences.Count))
        ' AssemblyPattern.Count is not the copy count (measured on Solid Edge 2026: 1 for a two-instance pattern whose copy is placed);
        ' the placement check proves the copies.
    End Sub
    ' A flexible ("adjustable") subassembly: its parts move in this occurrence only. Reads False until the file is reopened.
    Private Sub SetFlexible(ByVal doc As Object, ByVal occurrence As Object)
        ' Measured on Solid Edge 2026: the parts of the occurrence move only after the assembly is saved with Adjustable set.
        occurrence.Adjustable = True
        For attempt As Integer = 1 To 3
            Try
                doc.Save()
                Exit For
            Catch ex As Exception
                LogMessage(currentRecipe & " flexible: save attempt " & CStr(attempt) & ": " & SafeError(ex))
                If attempt = 3 Then Throw
                System.Threading.Thread.Sleep(2000)
            End Try
        Next
    End Sub
    ' Move a part inside a flexible subassembly occurrence (SubOccurrence matrices are in the top assembly frame).
    Private Sub MoveSubOccurrence(ByVal occurrence As Object, ByVal index As Integer, ByVal dx As Double, ByVal dy As Double, ByVal dz As Double)
        stepName = "move in flexible subassembly"
        Dim child As Object = occurrence.SubOccurrences.Item(index)
        Dim m(15) As Double
        child.GetMatrix(m)
        Dim want As Double() = {m(12) + dx, m(13) + dy, m(14) + dz}
        m(12) = want(0) : m(13) = want(1) : m(14) = want(2)
        Dim got(15) As Double
        child.PutMatrix(m, True)
        occurrence.SubOccurrences.Item(index).GetMatrix(got)
        For i As Integer = 0 To 2
            If Math.Abs(got(12 + i) - want(i)) > 0.000001 Then Throw Mismatch("part in the flexible subassembly is at " & CStr(got(12) * 1000) & ", " & CStr(got(13) * 1000) & ", " & CStr(got(14) * 1000) & " mm after the move")
        Next
    End Sub
    Private Sub SuppressRelation(ByVal relation As Object)
        relation.Suppress = True
        If Not CBool(relation.Suppress) Then Throw Mismatch("relationship suppression did not stay")
    End Sub
    ' Axial align of the two parts' base coordinate-system Z axes; FixedRotate False leaves the turn about it free (it defaults to True).
    Private Function AxialZ(ByVal doc As Object, ByVal a As Object, ByVal b As Object, ByVal free As Boolean) As Object
        Dim relation As Object = doc.Relations3d.AddAxial(doc.CreateReference(a, a.OccurrenceDocument.CoordinateSystems.Item(1).Axis(3)), doc.CreateReference(b, b.OccurrenceDocument.CoordinateSystems.Item(1).Axis(3)), True)
        relation.FixedRotate = Not free
        If CBool(relation.FixedRotate) = free Then Throw Mismatch("axial FixedRotate did not stay " & CStr(Not free))
        Return relation
    End Function
    ' Planar align of two base reference planes, flush or opposed, at a fixed offset or with a travel range (RangedOffset,
    ' RangeLow/RangeHigh: measured to clamp the travel and to stay after reopening).
    Private Function PlaneAlign(ByVal doc As Object, ByVal a As Object, ByVal planeA As String, ByVal b As Object, ByVal planeB As String, ByVal aligned As Boolean, ByVal offset As Double, ByVal low As Double, ByVal high As Double, ByVal ranged As Boolean) As Object
        Dim origin As Double() = {0, 0, 0}
        Dim relation As Object = doc.Relations3d.AddPlanar(doc.CreateReference(a, BasePlane(a.OccurrenceDocument, planeA)), doc.CreateReference(b, BasePlane(b.OccurrenceDocument, planeB)), aligned, origin, origin)
        relation.NormalsAligned = aligned
        If ranged Then
            relation.FixedOffset = False
            relation.RangedOffset = True
            relation.RangeLow = low
            relation.RangeHigh = high
            If Not CBool(relation.RangedOffset) OrElse Math.Abs(CDbl(relation.RangeLow) - low) > 0.0000001 OrElse Math.Abs(CDbl(relation.RangeHigh) - high) > 0.0000001 Then Throw Mismatch("travel range did not stay")
        Else
            relation.FixedOffset = True
            relation.Offset = offset
        End If
        Return relation
    End Function
    ' Ball (A19): the pin's origin point (the center of its bottom circle edge) held on the block's top face and on its
    ' YZ and XZ base planes: three point-on-plane connects leave the three turns free and lock the translation.
    Private Sub BallJoint(ByVal doc As Object, ByVal pin As Object, ByVal block As Object, ByVal ex As Double, ByVal ey As Double, ByVal ez As Double, ByVal px As Double, ByVal py As Double, ByVal pz As Double)
        stepName = "ball joint"
        Dim circle As Object = CurvedEdgeAt(pin.OccurrenceDocument.Models.Item(1), ex, ey, ez, 0, 1, 0)
        Dim centre As Object = ApiConstant("Relation3dGeometryConstants", "igRelation3dCenterPoint")
        Dim onPlane As Object = ApiConstant("Relation3dGeometryConstants", "igRelation3dGeometryPlane")
        Dim top As Object = FaceAt(block.OccurrenceDocument.Models.Item(1), px, py, pz, 0, 0, 1)
        Dim names As String() = {"top face", "YZ", "XZ"}
        Dim targets As Object() = {top, BasePlane(block.OccurrenceDocument, "YZ"), BasePlane(block.OccurrenceDocument, "XZ")}
        Dim assemblyPlanes As Object() = {Nothing, AsmBasePlane(doc, "X"), AsmBasePlane(doc, "Y")}
        For i As Integer = 0 To 2
            Dim relation As Object = Nothing
            Dim tries As New List(Of String)()
            ' Measured on Solid Edge 2026 (seb-b3): AddPoint solves only with the connect key point left out (Missing); every typed
            ' value, as an enum or an integer, raises E_FAIL.
            Dim candidates As New List(Of Object()) From {New Object() {"part reference", doc.CreateReference(block, targets(i))}}
            If assemblyPlanes(i) IsNot Nothing Then candidates.Add(New Object() {"assembly plane", assemblyPlanes(i)})
            For Each candidate As Object In candidates
                Dim c As Object() = CType(candidate, Object())
                Try
                    relation = doc.Relations3d.AddPoint(doc.CreateReference(pin, circle), centre, c(1), System.Reflection.Missing.Value)
                    tries.Add(CStr(c(0)) & " ok")
                    Exit For
                Catch failure As Exception
                    tries.Add(CStr(c(0)) & " " & SafeError(failure))
                End Try
            Next
            LogMessage(currentRecipe & " ball " & names(i) & ": " & String.Join("; ", tries.ToArray()))
            If relation Is Nothing Then Throw New Exception("ball: no point-on-plane connect to the " & names(i))
            CheckJoint(relation, "point", 0, 0, False)
        Next
    End Sub
    ' Free motion, proved like the F10 joints: each coordinate of the pose is moved both ways with PutTransform; a free one
    ' keeps a new pose (a limited one at least one way), a locked one snaps back. rot/trans name the free world axes.
    Private Function SamePose(ByVal a As Double(), ByVal b As Double()) As Boolean
        For i As Integer = 0 To 5
            Dim d As Double = Math.Abs(a(i) - b(i))
            If i >= 3 Then d = Math.Min(d, Math.Abs(d - 2 * Math.PI))
            If d > If(i < 3, 0.000001, 0.00001) Then Return False
        Next
        Return True
    End Function
    Private Sub CheckFree(ByVal occurrence As Object, ByVal name As String, ByVal rot As String, ByVal trans As String)
        stepName = "free motion " & name
        Dim pose As Double() = PoseOf(occurrence)
        Dim original(15) As Double
        occurrence.GetMatrix(original)
        ' At a 90 degree turn about Y the X and Z turns are one Euler freedom: there a turn counts as free when the matrix changes.
        Dim gimbal As Boolean = Math.Abs(Math.Cos(pose(4))) < 0.000001
        Dim misses As New List(Of String)()
        Dim found As New List(Of String)()
        For k As Integer = 0 To 5
            Dim axisName As String = "XYZ".Substring(k Mod 3, 1)
            Dim free As Boolean = If(k < 3, trans, rot).Contains(axisName)
            Dim kept As Boolean = False
            Dim result As String = ""
            For Each sign As Double In New Double() {1, -1}
                Dim target As Double() = CType(pose.Clone(), Double())
                target(k) += sign * If(k < 3, 0.003, 10 * Math.PI / 180)
                occurrence.PutTransform(target(0), target(1), target(2), target(3), target(4), target(5))
                Dim got As Double() = PoseOf(occurrence)
                Dim now(15) As Double
                occurrence.GetMatrix(now)
                Dim changed As Boolean = False
                For i As Integer = 0 To 15
                    If Math.Abs(now(i) - original(i)) * If(i >= 12, 1000, 1) > 0.001 Then changed = True
                Next
                If SamePose(got, target) OrElse (gimbal AndAlso k <> 4 AndAlso k >= 3 AndAlso changed) Then kept = True
                result &= If(sign > 0, "+", "-") & If(SamePose(got, target), "kept", If(changed, "elsewhere", "back")) & " "
                occurrence.PutTransform(pose(0), pose(1), pose(2), pose(3), pose(4), pose(5))
            Next
            found.Add(If(k < 3, "move ", "turn ") & axisName & If(kept, " free", " locked") & " (" & result.Trim() & ")")
            If kept <> free Then misses.Add(name & ": " & If(k < 3, "move along ", "turn about ") & axisName & " should be " & If(free, "free", "locked") & " but is " & If(kept, "free", "locked"))
        Next
        If Not SamePose(PoseOf(occurrence), pose) Then misses.Add(name & ": did not return to its saved pose after the free-motion check")
        LogMessage(currentRecipe & " " & name & ": " & String.Join(", ", found.ToArray()))
        If misses.Count > 0 Then Throw Mismatch(String.Join("; ", misses.ToArray()))
    End Sub
    ' Inside test of a world point (meters) against a leaf part: the point moved into the part's frame (R^T (p - t)) and
    ' asked of each shell of its body (Shell.IsPointInside; Body has no point test, measured on Solid Edge 2026).
    Private Function LeafContains(ByVal document As Object, ByVal m As Double(), ByVal p As Double()) As Boolean
        Dim d As Double() = {p(0) - m(12), p(1) - m(13), p(2) - m(14)}
        Dim local As Double() = {m(0) * d(0) + m(1) * d(1) + m(2) * d(2), m(4) * d(0) + m(5) * d(1) + m(6) * d(2), m(8) * d(0) + m(9) * d(1) + m(10) * d(2)}
        Return BodyContains(document.Models.Item(1).Body, local)
    End Function
    Private Function BodyContains(ByVal body As Object, ByVal local As Double()) As Boolean
        Dim shells As Object = body.Shells
        For i As Integer = 1 To CInt(shells.Count)
            If CBool(shells.Item(i).IsPointInside(local)) Then Return True
        Next
        Return False
    End Function
    Private Function LeafDocument(ByVal occurrence As Object) As Object
        For Each member As String In New String() {"OccurrenceDocument", "SubOccurrenceDocument"}
            Try
                Return CallByName(occurrence, member, CallType.Get)
            Catch
            End Try
        Next
        Return occurrence.ThisAsOccurrence.OccurrenceDocument
    End Function
    ' The answer key's probe points (world mm, "in" = inside some part, "out" = in none): they see which side a mirror
    ' put the rounded corner on, and an edited source part's new height.
    Private Sub CheckProbes(ByVal doc As Object, ByVal probes As Array)
        stepName = "probe points"
        Dim leaves As New List(Of Object())()
        For i As Integer = 1 To CInt(doc.Occurrences.Count)
            CollectProbeLeaves(doc.Occurrences.Item(i), leaves)
        Next
        Dim misses As New List(Of String)()
        For k As Integer = 0 To probes.Length \ 4 - 1
            Dim p As Double() = {CDbl(probes.GetValue(k * 4)) / 1000, CDbl(probes.GetValue(k * 4 + 1)) / 1000, CDbl(probes.GetValue(k * 4 + 2)) / 1000}
            Dim want As Boolean = CDbl(probes.GetValue(k * 4 + 3)) <> 0
            Dim inside As Boolean = False
            For Each leaf As Object() In leaves
                If LeafContains(leaf(0), CType(leaf(1), Double()), p) Then inside = True
            Next
            If inside <> want Then misses.Add("point (" & CStr(p(0) * 1000) & ", " & CStr(p(1) * 1000) & ", " & CStr(p(2) * 1000) & ") is " & If(inside, "inside", "outside") & " the parts, expected " & If(want, "inside", "outside"))
        Next
        LogMessage(currentRecipe & " probes: " & CStr(probes.Length \ 4) & " checked, " & CStr(misses.Count) & " wrong")
        If misses.Count > 0 Then Throw Mismatch(String.Join("; ", misses.ToArray()))
    End Sub
    Private Sub CollectProbeLeaves(ByVal occurrence As Object, ByVal leaves As List(Of Object()))
        Dim children As Object = Nothing
        Try
            children = occurrence.SubOccurrences
        Catch
        End Try
        If children IsNot Nothing AndAlso CInt(children.Count) > 0 Then
            For i As Integer = 1 To CInt(children.Count)
                CollectProbeLeaves(children.Item(i), leaves)
            Next
            Return
        End If
        Dim m(15) As Double
        occurrence.GetMatrix(m)
        leaves.Add(New Object() {LeafDocument(occurrence), m})
    End Sub
    ' Free motion of a part inside a flexible (or rigid) subassembly occurrence: SubOccurrence.PutMatrix moved along
    ' each world axis and turned about each world axis through the part's origin; a free coordinate keeps the new
    ' matrix, a locked one does not (a rigid subassembly refuses every move).
    ' In a flexible occurrence Solid Edge does not solve the subassembly's relations for a part moved through the API
    ' (measured on Solid Edge 2026, seb-b5: a 3 mm lift off its mate stays after UpdateAll and after save and reopen), so there only
    ' the free moves are proved (they must be kept); a rigid occurrence must refuse every move.
    Private Sub CheckFreeInSub(ByVal occurrence As Object, ByVal index As Integer, ByVal name As String, ByVal rot As String, ByVal trans As String, ByVal flexible As Boolean)
        stepName = "free motion " & name
        Dim child As Object = occurrence.SubOccurrences.Item(index)
        Dim original(15) As Double
        child.GetMatrix(original)
        Dim misses As New List(Of String)()
        Dim found As New List(Of String)()
        For k As Integer = 0 To 5
            Dim axisName As String = "XYZ".Substring(k Mod 3, 1)
            Dim free As Boolean = If(k < 3, trans, rot).Contains(axisName)
            Dim kept As Boolean = False
            For Each sign As Double In New Double() {1, -1}
                Dim target As Double() = CType(original.Clone(), Double())
                If k < 3 Then
                    target(12 + k) += sign * 0.003
                Else
                    ' world turn about axis k-3: each column (local axis image) is rotated
                    Dim a As Double = sign * 10 * Math.PI / 180, c As Double = Math.Cos(a), s As Double = Math.Sin(a)
                    Dim i1 As Integer = (k - 3 + 1) Mod 3, i2 As Integer = (k - 3 + 2) Mod 3
                    For col As Integer = 0 To 2
                        Dim u As Double = original(col * 4 + i1), v As Double = original(col * 4 + i2)
                        target(col * 4 + i1) = c * u - s * v
                        target(col * 4 + i2) = s * u + c * v
                    Next
                End If
                child.PutMatrix(target, True)
                Dim now(15) As Double
                occurrence.SubOccurrences.Item(index).GetMatrix(now)
                Dim same As Boolean = True
                For i As Integer = 0 To 15
                    If Math.Abs(now(i) - target(i)) * If(i >= 12, 1000, 1) > 0.0001 Then same = False
                Next
                If same Then kept = True
                occurrence.SubOccurrences.Item(index).PutMatrix(original, True)
            Next
            found.Add(If(k < 3, "move ", "turn ") & axisName & If(kept, " free", " locked"))
            If kept <> free AndAlso (free OrElse Not flexible) Then misses.Add(name & ": " & If(k < 3, "move along ", "turn about ") & axisName & " should be " & If(free, "free", "locked") & " but is " & If(kept, "free", "locked"))
        Next
        Dim back(15) As Double
        occurrence.SubOccurrences.Item(index).GetMatrix(back)
        For i As Integer = 0 To 15
            If Math.Abs(back(i) - original(i)) * If(i >= 12, 1000, 1) > 0.0001 Then
                misses.Add(name & ": did not return to its saved pose after the free-motion check")
                Exit For
            End If
        Next
        LogMessage(currentRecipe & " " & name & ": " & String.Join(", ", found.ToArray()))
        If misses.Count > 0 Then Throw Mismatch(String.Join("; ", misses.ToArray()))
    End Sub
    ' Distinct top-level occurrences (part or subassembly name and placement): Occurrences lists pattern copies once or
    ' twice (measured), so a pattern design checks this count instead of Occurrences.Count.
    Private Sub CheckDistinctOccurrences(ByVal doc As Object, ByVal expected As Integer)
        Dim seen As New HashSet(Of String)()
        For i As Integer = 1 To CInt(doc.Occurrences.Count)
            Dim o As Object = doc.Occurrences.Item(i)
            Dim m(15) As Double
            o.GetMatrix(m)
            Dim key As String = System.Text.RegularExpressions.Regex.Replace(CStr(o.Name), ":\d+\z", "")
            For Each v As Double In m
                key &= ";" & Math.Round(v, 4).ToString("0.0000", System.Globalization.CultureInfo.InvariantCulture)
            Next
            seen.Add(key)
        Next
        If seen.Count <> expected Then Throw Mismatch("assembly has " & CStr(seen.Count) & " distinct occurrences, expected " & CStr(expected))
    End Sub
    Private Sub CollectLeaves(ByVal occurrence As Object, ByVal leaves As List(Of Double()), ByVal seen As HashSet(Of String))
        Dim children As Object = Nothing
        Try
            children = occurrence.SubOccurrences
        Catch
        End Try
        If children IsNot Nothing AndAlso CInt(children.Count) > 0 Then
            For i As Integer = 1 To CInt(children.Count)
                CollectLeaves(children.Item(i), leaves, seen)
            Next
            Return
        End If
        Dim m(15) As Double
        occurrence.GetMatrix(m)
        ' world point = R * local + t; m holds the columns of R (images of the local X, Y, Z axes), then t in meters
        Dim leaf As Double() = {m(12) * 1000, m(13) * 1000, m(14) * 1000, m(0), m(4), m(8), m(1), m(5), m(9), m(2), m(6), m(10)}
        Dim key As String = ""
        Try
            key = System.Text.RegularExpressions.Regex.Replace(CStr(occurrence.Name), ":\d+\z", "") & "|"
        Catch
            Try
                key = CStr(occurrence.OccurrenceFileName) & "|"
            Catch
            End Try
        End Try
        For Each v As Double In leaf
            key &= Math.Round(v, 4).ToString("0.0000", System.Globalization.CultureInfo.InvariantCulture) & ";"
        Next
        ' Measured on Solid Edge 2026: Occurrences lists every pattern copy twice; a placement is counted once.
        If seen.Add(key) Then leaves.Add(leaf)
    End Sub
    ' Every leaf part's placement in the top assembly against the answer key: per expected leaf t(3), R(9) row-major and
    ' two flags (check t, check R). Leaves are matched as a set (Solid Edge does not keep the recipe's names).
    Private Sub CheckPlacements(ByVal doc As Object, ByVal expected As Array)
        stepName = "placements"
        Dim leaves As New List(Of Double())()
        Dim seen As New HashSet(Of String)()
        For i As Integer = 1 To CInt(doc.Occurrences.Count)
            CollectLeaves(doc.Occurrences.Item(i), leaves, seen)
        Next
        Dim count As Integer = expected.Length \ 14
        Dim used(leaves.Count - 1) As Boolean
        Dim misses As New List(Of String)()
        ' Leaves with a scored rotation are matched first, so a leaf whose rotation is not scored (a ring or pin at the same
        ' place) cannot take the occurrence another leaf needs.
        Dim order As New List(Of Integer)()
        For pass As Integer = 0 To 1
            For e As Integer = 0 To count - 1
                If (CDbl(expected.GetValue(e * 14 + 13)) <> 0) = (pass = 0) Then order.Add(e)
            Next
        Next
        For Each e As Integer In order
            Dim checkT As Boolean = CDbl(expected.GetValue(e * 14 + 12)) <> 0, checkR As Boolean = CDbl(expected.GetValue(e * 14 + 13)) <> 0
            Dim hit As Integer = -1
            For l As Integer = 0 To leaves.Count - 1
                If used(l) Then Continue For
                Dim ok As Boolean = True
                For j As Integer = 0 To 11
                    If (j < 3 AndAlso checkT AndAlso Math.Abs(leaves(l)(j) - CDbl(expected.GetValue(e * 14 + j))) > 0.01) OrElse (j >= 3 AndAlso checkR AndAlso Math.Abs(leaves(l)(j) - CDbl(expected.GetValue(e * 14 + j))) > 0.00001) Then ok = False
                Next
                If ok Then
                    hit = l
                    Exit For
                End If
            Next
            If hit < 0 Then
                misses.Add("no part placed at t=(" & CStr(expected.GetValue(e * 14)) & ", " & CStr(expected.GetValue(e * 14 + 1)) & ", " & CStr(expected.GetValue(e * 14 + 2)) & ")" & If(checkR, " with the expected rotation", ""))
            Else
                used(hit) = True
            End If
        Next
        Dim text As New List(Of String)()
        For Each leaf As Double() In leaves
            Dim parts As New List(Of String)()
            For Each v As Double In leaf
                parts.Add(Math.Round(v, 4).ToString(System.Globalization.CultureInfo.InvariantCulture))
            Next
            text.Add("[" & String.Join(",", parts.ToArray()) & "]")
        Next
        LogMessage(currentRecipe & " placements: " & String.Join(" ", text.ToArray()))
        If leaves.Count <> count Then misses.Add(CStr(leaves.Count) & " part placements, expected " & CStr(count))
        If misses.Count > 0 Then Throw Mismatch(String.Join("; ", misses.ToArray()))
    End Sub
    Private Sub SuppressOccurrence(ByVal occurrence As Object, ByVal suppress As Boolean)
        Dim variable As Object=If(CBool(occurrence.HasSuppressionVariable()),occurrence.GetSuppressionVariable(),occurrence.AddSuppressionVariable())
        variable.Suppress=suppress
        If CBool(variable.Suppress)<>suppress Then Throw New Exception("Occurrence suppression did not persist")
    End Sub
    Private Sub AssemblyState(ByVal doc As Object, ByVal occurrences As Array, ByVal name As String, ByVal active As String, ByVal modelState As Boolean)
        BlankProperties(doc)
        doc.Save()
        If modelState Then
            stepName="CreateFamilyFile"
            doc.CreateFamilyFile("master",name,False)
            Dim members As Object=doc.AssemblyFamilyMembers
            stepName="Family.ActivateMember/second"
            members.ActivateMember(name)
            For Each occurrence As Object In occurrences
                stepName="Family.ExcludeObject"
                members.Item(name).ExcludeObject(occurrence)
            Next
            stepName="Family.ActivateMember/final"
            members.ActivateMember(active)
            If CStr(members.ActiveMember)<>active Then Throw New Exception("Assembly member activation did not persist")
        Else
            ' Measured on Solid Edge 2026 (Solid Edge 2026, 2026-11-23): Configurations.Apply changes the occurrences' display state only when Solid Edge
            ' has a visible window. Hidden (Application.Visible = False) every occurrence stays Visible = True after Apply, so the view
            ' representation cannot be applied and read back; the recipe is then reported as not scripted, never as built.
            If (SolidEdgeFixtureHost.Unattended() OrElse Not CBool(doc.Application.Visible)) AndAlso Not VisibleForRepresentations Then
                Dim hidden As New Exception("View representations need a visible Solid Edge window: with Application.Visible = False, Configurations.Apply leaves every occurrence Visible = True (measured on Solid Edge 2026), so the hidden view cannot be applied and read back. Use --visible-for-representations to show Solid Edge for this recipe")
                hidden.Data("NotScripted")=True
                Throw hidden
            End If
            Dim restoreHidden As Boolean = Not CBool(doc.Application.Visible)
            Try
                If restoreHidden Then doc.Application.Visible = True
            stepName="Configurations.Add/Default"
            doc.Configurations.Add("Default")
            For Each occurrence As Object In occurrences
                occurrence.Visible=False
            Next
            stepName="Configurations.Add/View1"
            doc.Configurations.Add(name)
            stepName="Configurations.Apply"
            doc.Configurations.Apply(active)
            stepName="Configurations.Save"
            doc.Configurations.Save()
            Dim visibility As New List(Of Boolean)()
            For Each occurrence As Object In occurrences
                visibility.Add(CBool(occurrence.Visible))
                If CBool(occurrence.Visible)<>(active="Default") Then Throw New Exception("View representation visibility did not persist")
            Next
            readbacks("occurrence_visible")=visibility.ToArray()
            Finally
                If restoreHidden Then doc.Application.Visible = False
            End Try
        End If
    End Sub

    Private Function MultiFlange(ByVal doc As Object, ByVal model As Object, ByVal payload As String, ByVal thickness As Double, ByVal radius As Double, ByVal neutral As Double) As Object
        Dim serializer As New JavaScriptSerializer(),settings As Object=serializer.DeserializeObject(payload)
        Dim originalLow(2),originalHigh(2) As Double:model.Body.GetExactRange(originalLow,originalHigh)
        If settings.ContainsKey("bend_radius") Then radius=CDbl(settings("bend_radius"))/1000
        For Each selector As Object In settings("edges")
            stepName="multi-edge MultiEdgeFlanges.Add"
            Dim geometry As Object=selector("edge"),point As Object=geometry("through")
            Dim edge As Object=EdgeAt(model,CDbl(point(0))/1000,CDbl(point(1))/1000,CDbl(point(2))/1000,"XYZ".IndexOf(CStr(geometry("dir"))))
            Dim before As Double=BodyVolume(doc),m As Object=System.Reflection.Missing.Value
            Dim feature As Object=InvokeMultiEdgeFlange(model.MultiEdgeFlanges,New Object(){1,New Object(){edge},If(CStr(settings("direction"))="+Z",2,1),CDbl(settings("height"))/1000,m,m,ApiConstant("FeaturePropertyConstants","igOutsideDimension"),m,m,m,m,m,m,m,m,CDbl(settings("angle"))*Math.PI/180,134,m,m,m,m,m,m,m,m,m})
            CheckFeature(doc,feature,before,"add","multi flange edge",False)
            Dim grownLow(2),grownHigh(2) As Double:model.Body.GetExactRange(grownLow,grownHigh)
            Dim z1 As Double=grownLow(2),z2 As Double=grownHigh(2)
            If CStr(settings("direction"))="+Z" AndAlso (z2<=originalHigh(2)+0.0000001 OrElse z1<originalLow(2)-0.0000001) Then Throw New Exception("Multi-edge flange direction differs from +Z")
            Dim relief As String=If(settings.ContainsKey("bend_relief"),CStr(settings("bend_relief")),"default")
            Dim width As Double=-1
            If settings.ContainsKey("bend_relief_width") AndAlso Not TypeOf settings("bend_relief_width") Is String Then width=CDbl(settings("bend_relief_width"))/1000
            If relief<>"default" OrElse width>=0 Then FlangeRelief(feature,relief,width,-1)
        Next
        stepName="CloseCorners.Add/base thickness edge"
        Dim input As Object=EdgeAt(model,originalHigh(0)-radius-thickness,originalHigh(1)-radius-thickness,(originalLow(2)+originalHigh(2))/2,2)
        Dim treatment As Integer
        Select Case CStr(settings("corner_relief"))
        Case "round":treatment=5
        Case "square":treatment=8
        Case "tear":treatment=4
        Case Else:Throw New Exception("Unknown corner relief shape")
        End Select
        Dim size As Double=CDbl(settings("corner_relief_size"))/1000,gap As Double=CDbl(settings("corner_gap"))/1000
        Dim previous As Double=BodyVolume(doc)
        Dim corner As Object=ApiType("CloseCorners").GetMethod("Add").Invoke(model.CloseCorners,New Object(){input,1,treatment,size,gap,0.5,0.0,size,Math.PI/4})
        If CInt(corner.Status)<>ApiConstant("FeatureStatusConstants","igFeatureOK") Then Throw New Exception("Corner relief Status=" & corner.Status)
        CheckFeature(doc,corner,previous,"change","corner relief",False)
        If CInt(corner.TreatmentType)<>treatment OrElse Math.Abs(CDbl(corner.CornerGap)-gap)>0.000000001 Then Throw New Exception("Corner relief type/gap differs from recipe")
        If treatment=5 AndAlso Math.Abs(CDbl(corner.TreatmentDiameter)-size)>0.000000001 Then Throw New Exception("Corner relief diameter differs from recipe")
        If treatment=8 AndAlso Math.Abs(CDbl(corner.SquareSize)-size)>0.000000001 Then Throw New Exception("Square corner relief size differs from recipe")
        Return corner
    End Function

    Private Function MakeHem(ByVal doc As Object, ByVal model As Object, ByVal kind As String, ByVal direction As String, ByVal gap As Double, ByVal length As Double, ByVal thickness As Double, ByVal neutral As Double) As Object
        stepName="Hems.Add"
        Dim low(2),high(2) As Double:model.Body.GetExactRange(low,high)
        Dim y As Double=If(direction="-Y",high(1)-thickness,high(1))
        Dim edge As Object=EdgeAt(model,(low(0)+high(0))/2,y,high(2),0)
        Dim radius As Double,straight As Double,hemType As Integer
        Select Case kind
        Case "single"
            hemType=2:radius=gap/2
            straight=length-radius-thickness
        Case "double"
            hemType=3:radius=thickness/2:straight=4*thickness
        Case "teardrop"
            hemType=6:radius=1.5*thickness:straight=4*thickness
        Case "rolled"
            hemType=4:radius=1.5*thickness:straight=4*thickness
        Case Else
            Throw New Exception("Unknown hem type " & kind)
        End Select
        If radius<=0 OrElse straight<=0 Then Throw New Exception("Invalid hem radius or straight length")
        Dim method As System.Reflection.MethodInfo=ApiType("Hems").GetMethod("Add")
        Dim args As Object()={edge,hemType,radius,straight,9,11,14,thickness/2,4*thickness,1.5*Math.PI,0.0,thickness,thickness,neutral}
        Dim feature As Object=method.Invoke(model.Hems,BindFlangeArguments(method,args))
        If CInt(feature.Status)<>ApiConstant("FeatureStatusConstants","igFeatureOK") Then Throw New Exception("Hem feature Status=" & feature.Status & "; type=" & hemType & ", radius=" & radius & ", straight=" & straight)
        Dim afterLow(2),afterHigh(2) As Double:model.Body.GetExactRange(afterLow,afterHigh)
        If direction="-Y" AndAlso afterHigh(1)>high(1)+0.0000001 Then Throw New Exception("Hem grew in +Y; expected -Y")
        If direction="+Y" AndAlso afterHigh(1)<=high(1)+0.0000001 Then Throw New Exception("Hem did not grow in +Y")
        Return feature
    End Function

    Private Function UpperFlangeBounds(ByVal model As Object) As Double()
        Dim bodyLow(2),bodyHigh(2) As Double
        model.Body.GetExactRange(bodyLow,bodyHigh)
        Dim matches As New List(Of Double())(),faces As Object=model.Body.Faces(ApiConstant("FeatureTopologyQueryTypeConstants","igQueryAll"))
        For i As Integer=1 To CInt(faces.Count)
            Dim low(2),high(2) As Double
            faces.Item(i).GetRange(low,high)
            If Math.Abs(low(1)-bodyHigh(1))<0.0000001 AndAlso Math.Abs(high(1)-bodyHigh(1))<0.0000001 AndAlso high(2)>0.01 AndAlso high(0)-low(0)>0.0000001 Then matches.Add(New Double(){low(0),high(0)})
        Next
        If matches.Count<>1 Then Throw New Exception("Partial flange outer face expected one match; measured " & matches.Count)
        Return matches(0)
    End Function
    Private Sub PartialFlange(ByVal doc As Object, ByVal model As Object, ByVal firstOffset As Double, ByVal width As Double, ByVal secondOffset As Double)
        stepName="partial flange extent"
        ' The extent was set in the MultiEdgeFlanges.Add call (this edge type has no editable width variables); read it
        ' back from the faces of the body: the flange's outer face must span the requested x range.
        Dim low(2),high(2) As Double:model.Body.GetExactRange(low,high)
        Dim span As Double=high(0)-low(0)
        Dim wantedHigh As Double=If(width>=0,firstOffset+width,span-secondOffset)
        Dim actual() As Double=UpperFlangeBounds(model)
        If Math.Abs(actual(0)-(low(0)+firstOffset))>0.0000001 OrElse Math.Abs(actual(1)-(low(0)+wantedHigh))>0.0000001 Then Throw New Exception("Partial flange X bounds: measured " & actual(0)*1000 & "," & actual(1)*1000 & "; expected " & (low(0)+firstOffset)*1000 & "," & (low(0)+wantedHigh)*1000 & " mm")
        ' CheckFeature already gated the Status and the volume. Installed 2026 CE sometimes raises E_FAIL when a feature's
        ' Status is read right after the add, so this second read is best effort: the face bounds above are the gate.
        Dim healthy As Integer = -1
        For attempt As Integer = 1 To 3
            Try
                healthy = CInt(model.MultiEdgeFlanges.Item(model.MultiEdgeFlanges.Count).Status)
                Exit For
            Catch ex As Exception
                LogMessage("Partial flange Status unreadable (attempt " & CStr(attempt) & "): " & SafeError(ex))
                System.Threading.Thread.Sleep(300)
            End Try
        Next
        If healthy <> -1 AndAlso healthy <> CInt(ApiConstant("FeatureStatusConstants","igFeatureOK")) Then Throw New Exception("Partial flange edit left an unhealthy feature")
    End Sub
    Private Sub MakeFlatPattern(ByVal doc As Object, ByVal model As Object)
        stepName="FlatPatternModels.Add"
        Dim flat As Object=doc.FlatPatternModels.Add(model)
        Dim edge As Object=EdgeAt(model,0.05,0,0,0)
        Dim face As Object=FaceAt(model,0.05,0.03,0.002,0,0,1)
        Dim method As System.Reflection.MethodInfo=ApiType("FlatPatterns").GetMethod("Add")
        stepName="FlatPatterns.Add"
        Dim feature As Object=method.Invoke(flat.FlatPatterns,New Object(){edge,face,edge.StartVertex,0})
        If CInt(feature.Status)<>ApiConstant("FeatureStatusConstants","igFeatureOK") Then Throw New Exception("Flat pattern feature Status=" & feature.Status)
        Dim low(2),high(2) As Double
        flat.Body.GetExactRange(low,high)
        If (high(0)-low(0))*(high(1)-low(1))*(high(2)-low(2))<=0 Then Throw New Exception("Flat pattern has no solid bounds")
        model.MakeActive()
        If Not CBool(model.IsModelActive) Then Throw New Exception("Folded model did not reactivate")
    End Sub

    Private contourNote As String = ""
    Private Function InvokeTyped(ByVal owner As Object, ByVal typeName As String, ByVal member As String, ByVal values As Object()) As Object
        Dim method As System.Reflection.MethodInfo = ApiType(typeName).GetMethod(member)
        If method Is Nothing Then Throw New Exception("Installed " & typeName & "." & member & " signature missing")
        If method.GetParameters().Length <> values.Length Then Throw New Exception(typeName & "." & member & " has " & CStr(method.GetParameters().Length) & " parameters; expected " & CStr(values.Length))
        Return method.Invoke(owner, BindFlangeArguments(method, values))
    End Function
    ' Contour flange as the first feature. The L profile is the outer face when the thickness goes to the inside of the
    ' corner and the inner face when it goes to the outside; both cross sections are computed here from the legs, the
    ' bend radius and the thickness, and the measured volume and bounds must equal one of them. Real run on Solid Edge 2026
    ' (2026-11-22): thickness inside gave 6171.327 mm3 and bounds x 0..50, z 0..30; outside 6491.327 and z -2..30, x to 52.
    Private Sub CheckContourBase(ByVal doc As Object, ByVal model As Object, ByVal legA As Double, ByVal legB As Double, ByVal width As Double, ByVal thickness As Double, ByVal radius As Double)
        stepName="contour flange geometry"
        Dim measured As Double=ExactVolume(model.Body)
        Dim bend As Double=(Math.PI/2)*(radius+thickness/2)
        Dim inside As Double=width*thickness*((legA-radius-thickness)+(legB-radius-thickness)+bend)
        Dim outside As Double=width*thickness*((legA-radius)+(legB-radius)+bend)
        Dim low(2),high(2) As Double:model.Body.GetExactRange(low,high)
        Dim insideBox As Boolean=Math.Abs(low(2))<0.0000001 AndAlso Math.Abs(high(0)-legA)<0.0000001
        Dim outsideBox As Boolean=Math.Abs(low(2)+thickness)<0.0000001 AndAlso Math.Abs(high(0)-legA-thickness)<0.0000001
        If insideBox AndAlso Math.Abs(measured-inside)<=inside*0.0001 Then
            contourNote="thickness inside the corner"
        ElseIf outsideBox AndAlso Math.Abs(measured-outside)<=outside*0.0001 Then
            contourNote="thickness outside the corner"
        Else
            Throw New Exception("Contour flange volume " & CStr(measured*1000000000.0) & " mm3 matches neither side of the L: inside " & CStr(inside*1000000000.0) & ", outside " & CStr(outside*1000000000.0))
        End If
        If Math.Abs(high(1)-low(1)-width)>0.0000001 Then Throw New Exception("Contour flange width " & CStr((high(1)-low(1))*1000) & " mm; expected " & CStr(width*1000))
        LogMessage("Contour flange: " & contourNote)
    End Sub
    ' The flange's bend: the first of its two cylindrical faces (inner and outer). Unbends.Add takes one bend face and
    ' unfolds the whole bend (real run: S11a volume 15390.619, flat y to 76.953).
    Private Function BendFace(ByVal model As Object) As Object
        stepName="bend face lookup"
        Dim found As New List(Of Object)()
        Dim faces As Object=model.Body.Faces(ApiConstant("FeatureTopologyQueryTypeConstants","igQueryAll"))
        For i As Integer=1 To CInt(faces.Count)
            Dim face As Object=faces.Item(i)
            If IsBendFace(face) Then found.Add(face)
        Next
        If found.Count<>2 Then Throw New Exception("Expected the inner and outer bend face of one bend; found " & CStr(found.Count))
        Return found(0)
    End Function
    ' The flat face of an unfolded bend zone: a planar face on the top plane (z = thickness) that is narrower than 10 mm along y.
    ' Rebends.Add takes this one face and folds the whole bend back (real run on Solid Edge 2026).
    Private Function FlatBendFace(ByVal model As Object, ByVal thickness As Double) As Object
        stepName="flat bend face lookup"
        Dim found As New List(Of Object)()
        Dim faces As Object=model.Body.Faces(ApiConstant("FeatureTopologyQueryTypeConstants","igQueryAll"))
        For i As Integer=1 To CInt(faces.Count)
            Dim face As Object=faces.Item(i)
            Dim low(2),high(2) As Double
            face.GetRange(low,high)
            If high(2)-low(2)<0.0000001 AndAlso Math.Abs(low(2)-thickness)<0.0000001 AndAlso high(1)-low(1)>0.0001 AndAlso high(1)-low(1)<0.01 Then found.Add(face)
        Next
        If found.Count=0 Then Throw New Exception("No flat bend face on the unfolded sheet")
        Return found(0)
    End Function
    Private Function IsBendFace(ByVal face As Object) As Boolean
        Dim low(2),high(2) As Double
        face.GetRange(low,high)
        Dim spans As Integer=0
        For k As Integer=0 To 2
            If high(k)-low(k)>0.0000001 Then spans+=1
        Next
        ' a planar face of this part is flat in one axis; a bend face is curved in two
        Dim a1 As Double=high(1)-low(1),a2 As Double=high(2)-low(2),a0 As Double=high(0)-low(0)
        Return spans=3 OrElse (spans=2 AndAlso a0>0.0000001 AndAlso a1>0.0000001 AndAlso a2>0.0000001)
    End Function

    Private Function ParametricPlate(ByVal doc As Object, ByVal name As String, ByVal width As Double, ByVal height As Double, ByVal distance As Double, ByVal expression As String) As Object
        stepName="Variables.Add/plate_w"
        Dim variable As Object=doc.Variables.Add(name,width.ToString("R",Globalization.CultureInfo.InvariantCulture) & " mm",1)
        Dim profile As Object=doc.ProfileSets.Add().Profiles.Add(BasePlane(doc,"XY"))
        Dim points As Double(,)={{-width/2000,-height/2000},{width/2000,-height/2000},{width/2000,height/2000},{-width/2000,height/2000}}
        Dim lines(3) As Object
        For i As Integer=0 To 3
            Dim j As Integer=(i+1) Mod 4
            lines(i)=profile.Lines2d.AddBy2Points(Coordinate(profile,points(i,0),points(i,1),0,0),Coordinate(profile,points(i,0),points(i,1),0,1),Coordinate(profile,points(j,0),points(j,1),0,0),Coordinate(profile,points(j,0),points(j,1),0,1))
        Next
        For i As Integer=0 To 3
            profile.Relations2d.AddKeypoint(lines(i),1,lines((i+1) Mod 4),0)
        Next
        profile.Relations2d.AddFix(lines(3))
        profile.Relations2d.AddHorizontal(lines(0))
        profile.Relations2d.AddVertical(lines(1))
        profile.Relations2d.AddHorizontal(lines(2))
        profile.Dimensions.Constraint=True
        stepName="width dimension formula"
        Dim dimension As Object=profile.Dimensions.AddLength(lines(0))
        dimension.Value=width/1000
        dimension.Formula=name
        If CInt(profile.End(1))<>0 Then Throw New Exception("Parametric rectangle invalid")
        Dim profiles As Array=TypedArray("Profile",New Object(){profile})
        Dim model As Object=doc.Models.AddFiniteExtrudedProtrusion(1,profiles,PlaneSide(profile.Plane,2,2),distance/1000)
        stepName="depth variable query"
        Dim variables As Object=doc.Variables.Query("*")
        Dim bound As Integer=0
        For i As Integer=1 To CInt(variables.Count)
            Dim candidate As Object=variables.Item(i)
            Try
                Dim variableName As String=CStr(doc.Variables.GetName(candidate))
                If variableName<>name AndAlso Math.Abs(CDbl(candidate.Value)-distance/1000)<0.000000001 Then
                    candidate.Formula=expression
                    If CStr(candidate.Formula).Replace(" ","").ToLowerInvariant()<>expression.Replace(" ","").ToLowerInvariant() Then Throw New Exception("Depth formula did not persist")
                    bound+=1
                End If
            Catch ex As System.MissingMemberException
                ' Query can include non-numeric table rows; those cannot be depth dimensions.
            End Try
        Next
        If bound<>1 Then Throw New Exception("Depth expression expected one dimension; bound " & bound)
        If Math.Abs(CDbl(variable.Value)-width/1000)>0.000000001 OrElse CStr(dimension.Formula).ToLowerInvariant()<>name.ToLowerInvariant() Then Throw New Exception("Native width parameter binding differs from recipe")
        Return model
    End Function

    Private Sub FlangeRelief(ByVal feature As Object, ByVal relief As String, ByVal width As Double, ByVal depth As Double)
        If relief<>"default" Then
            Dim value As Integer=ApiConstant("FlangeFeatureConstants",If(relief="round","seFlangeBendReliefRound","seFlangeBendReliefSquare"))
            stepName="FlangeRelief/Type"
            feature.BendReliefType=value
            If CInt(feature.BendReliefType)<>value Then Throw New Exception("Flange relief type did not persist")
        End If
        If width>=0 Then
            stepName="FlangeRelief/UseGlobalWidth"
            feature.UseGlobalBendReliefWidth=False
            stepName="FlangeRelief/Width"
            feature.BendReliefWidth=width
            If Math.Abs(CDbl(feature.BendReliefWidth)-width)>0.00000001 Then Throw New Exception("Flange relief width did not persist")
        End If
        If depth>=0 Then
            feature.UseGlobalBendReliefDepth=False
            stepName="FlangeRelief/Depth"
            feature.BendReliefDepth=depth
            If Math.Abs(CDbl(feature.BendReliefDepth)-depth)>0.00000001 Then Throw New Exception("Flange relief depth did not persist")
        End If
        If CInt(feature.Status)<>ApiConstant("FeatureStatusConstants","igFeatureOK") Then Throw New Exception("Flange relief edit left unhealthy feature Status=" & feature.Status)
    End Sub

    Private Sub ApplyAppearance(ByVal doc As Object, ByVal target As Object, ByVal color As String, ByVal kind As String)
        stepName="FaceStyles.Add"
        Dim parent As String = ""
        Dim style As Object=Nothing
        Try
            style=doc.FaceStyles.Item("FixtureBuilderSE_" & color)
        Catch ex As Exception
            style=doc.FaceStyles.Add("FixtureBuilderSE_" & color,parent)
        End Try
        Dim red As Single = If(color = "red", CSng(1), CSng(0)), blue As Single = If(color = "blue", CSng(1), CSng(0))
        Dim green As Single = If(color = "green", CSng(1), CSng(0))
        stepName="FaceStyle.SetDiffuse"
        style.SetDiffuse(red, green, blue)
        stepName="ApplyAppearance/" & kind
        If kind = "model" Then
            ApiType("Body").GetProperty("Style").SetValue(target.Body, style, Nothing)
        ElseIf kind = "occurrence" Then
            ApiType("Occurrence").GetProperty("FaceStyle").SetValue(target, style, Nothing)
        Else
            ApiType("Face").GetProperty("Style").SetValue(target, style, Nothing)
        End If
        Dim assigned As Object
        If kind="model" Then
            assigned=ApiType("Body").GetProperty("Style").GetValue(target.Body,Nothing)
        ElseIf kind="occurrence" Then
            assigned=ApiType("Occurrence").GetProperty("FaceStyle").GetValue(target,Nothing)
        Else
            assigned=ApiType("Face").GetProperty("Style").GetValue(target,Nothing)
        End If
        Dim r, g, b As Single
        assigned.GetDiffuse(r,g,b)
        If Math.Abs(r-red) > 0.00001 OrElse Math.Abs(g-green) > 0.00001 OrElse Math.Abs(b-blue) > 0.00001 Then Throw New Exception("Appearance did not retain requested RGB")
    End Sub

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
    ' Text files the host rewrites before zipping (the user folder replaced); every other file is checked as bytes.
    Public Function IsScrubbedText(ByVal file As String) As Boolean
        Dim ext As String = Path.GetExtension(file).ToLowerInvariant()
        Return ext = ".log" OrElse ext = ".json" OrElse ext = ".txt"
    End Function
    ' A Windows user folder in a file's bytes: [<drive>:]\Users\<anyone but Public, Default, Shared, All Users> (the profile, an
    ' 8.3 name, another account, a share), or the profile, OneDrive and Documents folders wherever they are relocated, with one to
    ' four slashes of either kind. The same pattern as Get-PrivatePattern in the host (PrivatePatternText is compared there).
    Private cachedPrivatePattern As System.Text.RegularExpressions.Regex = Nothing
    Public Function PrivatePatternText() As String
        Dim sep As String = "[\\/]{1,4}"
        Dim parts As New List(Of String)()
        parts.Add("(?:[a-z]:)?" & sep & "users" & sep & "(?!(?:public|default|all users|shared)(?=[\\/\s""'<>|;,\x00]|$))[^\\/:*?""<>|\r\n\x00]{1,80}")
        Dim homes As New List(Of String)()
        homes.Add(Environment.GetFolderPath(Environment.SpecialFolder.UserProfile))
        homes.Add(Environment.GetFolderPath(Environment.SpecialFolder.MyDocuments))
        homes.Add(Environment.GetFolderPath(Environment.SpecialFolder.Desktop))
        For Each v As String In New String() {"OneDrive", "OneDriveCommercial", "OneDriveConsumer"}
            homes.Add(Environment.GetEnvironmentVariable(v))
        Next
        For Each home As String In homes
            If home Is Nothing Then Continue For
            home = home.TrimEnd("\"c)
            If home.Length <= 3 OrElse System.Text.RegularExpressions.Regex.IsMatch(home, "(?i)^[a-z]:" & sep & "users" & sep) Then Continue For
            For Each form As String In New String() {home, home.Replace("\", "\\"), home.Replace("\", "/")}
                Dim escaped As String = System.Text.RegularExpressions.Regex.Escape(form)
                If Not parts.Contains(escaped) Then parts.Add(escaped)
            Next
        Next
        Return "(?i)(?:" & String.Join("|", parts.ToArray()) & ")"
    End Function
    Private Function PrivatePattern() As System.Text.RegularExpressions.Regex
        If cachedPrivatePattern Is Nothing Then cachedPrivatePattern = New System.Text.RegularExpressions.Regex(PrivatePatternText(), System.Text.RegularExpressions.RegexOptions.Compiled)
        Return cachedPrivatePattern
    End Function
    ' Which reading of the bytes holds a user folder ("" when none). The bytes are read as Latin-1, UTF-8, ANSI and UTF-16 at
    ' both alignments, and so is every compressed stream in them: zlib (OLE streams, PDF FlateDecode), gzip, and the deflate
    ' entries of a zip, two levels deep. A limit reached (too many candidates, too much inflated data) counts as a hit.
    Private Const MaxInflateCandidates As Integer = 200000
    Private Const MaxInflatedBytes As Long = 256L * 1024 * 1024
    Private Const MaxStreamBytes As Long = 64L * 1024 * 1024
    Public Function UserPathIn(ByVal file As String) As String
        If Not System.IO.File.Exists(file) Then Return ""
        Dim budget() As Long = {MaxInflatedBytes}
        Return ScanPrivate(System.IO.File.ReadAllBytes(file), 0, budget, Nothing)
    End Function
    Public Function UserPathInBytes(ByVal bytes As Byte()) As String
        Dim budget() As Long = {MaxInflatedBytes}
        Return ScanPrivate(bytes, 0, budget, Nothing)
    End Function
    ' The same scan with a second pattern (the host passes the user, profile, computer and domain names as whole words).
    Public Function PrivateInBytes(ByVal bytes As Byte(), ByVal words As String) As String
        Dim budget() As Long = {MaxInflatedBytes}
        Dim extra As System.Text.RegularExpressions.Regex = Nothing
        If words <> "" Then extra = New System.Text.RegularExpressions.Regex(words, System.Text.RegularExpressions.RegexOptions.IgnoreCase)
        Return ScanPrivate(bytes, 0, budget, extra)
    End Function
    Private Function ScanPrivate(ByVal bytes As Byte(), ByVal depth As Integer, ByVal budget() As Long, ByVal extra As System.Text.RegularExpressions.Regex) As String
        Dim pattern As System.Text.RegularExpressions.Regex = PrivatePattern()
        Dim where As String = If(depth = 0, "", " in a compressed stream")
        Dim readings As New List(Of KeyValuePair(Of String, String))()
        readings.Add(New KeyValuePair(Of String, String)("text", System.Text.Encoding.GetEncoding(28591).GetString(bytes)))
        readings.Add(New KeyValuePair(Of String, String)("UTF-8 text", System.Text.Encoding.UTF8.GetString(bytes)))
        readings.Add(New KeyValuePair(Of String, String)("ANSI text", System.Text.Encoding.Default.GetString(bytes)))
        readings.Add(New KeyValuePair(Of String, String)("UTF-16 text", System.Text.Encoding.Unicode.GetString(bytes)))
        If bytes.Length > 1 Then readings.Add(New KeyValuePair(Of String, String)("UTF-16 text", System.Text.Encoding.Unicode.GetString(bytes, 1, bytes.Length - 1)))
        For Each r As KeyValuePair(Of String, String) In readings
            If pattern.IsMatch(r.Value) Then Return "a user folder path, as " & r.Key & where
            If extra IsNot Nothing AndAlso extra.IsMatch(r.Value) Then Return "a user, computer or domain name, as " & r.Key & where
        Next
        If depth >= 2 Then Return ""
        Dim candidates As Integer = 0
        For i As Integer = 0 To bytes.Length - 3
            Dim start As Integer = -1
            Dim gzip As Boolean = False
            Dim b0 As Integer = bytes(i), b1 As Integer = bytes(i + 1)
            If (b0 And &HF) = 8 AndAlso (b0 >> 4) <= 7 AndAlso ((b0 << 8) Or b1) Mod 31 = 0 Then
                start = i + 2                                   ' zlib header, then raw deflate
            ElseIf b0 = &H1F AndAlso b1 = &H8B AndAlso bytes(i + 2) = 8 Then
                start = i : gzip = True                         ' gzip member
            ElseIf b0 = &H50 AndAlso b1 = &H4B AndAlso i + 30 <= bytes.Length AndAlso bytes(i + 2) = 3 AndAlso bytes(i + 3) = 4 AndAlso bytes(i + 8) = 8 AndAlso bytes(i + 9) = 0 Then
                start = i + 30 + (bytes(i + 26) Or (CInt(bytes(i + 27)) << 8)) + (bytes(i + 28) Or (CInt(bytes(i + 29)) << 8))   ' zip entry, deflate
            End If
            If start < 0 OrElse start >= bytes.Length Then Continue For
            candidates += 1
            If candidates > MaxInflateCandidates Then Return "unchecked: too many compressed-stream candidates"
            Dim inflated As Byte() = Nothing
            Try
                Using source As New MemoryStream(bytes, start, bytes.Length - start, False)
                    Using z As Stream = If(gzip, CType(New System.IO.Compression.GZipStream(source, System.IO.Compression.CompressionMode.Decompress), Stream), CType(New System.IO.Compression.DeflateStream(source, System.IO.Compression.CompressionMode.Decompress), Stream))
                        Using sink As New MemoryStream()
                            Dim buffer(65535) As Byte
                            Do
                                Dim n As Integer = z.Read(buffer, 0, buffer.Length)
                                If n <= 0 Then Exit Do
                                sink.Write(buffer, 0, n)
                                If sink.Length > MaxStreamBytes Then Return "unchecked: a compressed stream larger than the check allows"
                            Loop
                            inflated = sink.ToArray()
                        End Using
                    End Using
                End Using
            Catch ex As Exception
                inflated = Nothing                              ' not a real stream at this offset
            End Try
            If inflated IsNot Nothing AndAlso inflated.Length > 0 Then
                budget(0) -= inflated.Length                    ' only streams that decoded to their end count
                If budget(0) < 0 Then Return "unchecked: more compressed data than the check allows"
                Dim hit As String = ScanPrivate(inflated, depth + 1, budget, extra)
                If hit <> "" Then Return hit
            End If
        Next
        Return ""
    End Function
    Private Function MissingMemberReason(ByVal ex As Exception, ByVal member As String, ByVal version As String) As String
        While ex.InnerException IsNot Nothing
            ex = ex.InnerException
        End While
        If TypeOf ex Is MissingMemberException OrElse ex.HResult = &H80020003 OrElse ex.HResult = &H80020006 Then
            Return "Solid Edge " & version & " does not provide member " & member & ". This recipe was not built; the builder is measured only on Solid Edge 2026."
        End If
        Return ""
    End Function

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

    ' Same acceptance tolerances as generated/freecad/gen.py; never adapted to results.
    Private Const LengthTolerance As Double = 0.01
    Private Const VolumeTolerance As Double = 0.0001
    Private Function MeasurePart(ByVal doc As Object) As Dictionary(Of String, Object)
        Dim low() As Double = {Double.PositiveInfinity, Double.PositiveInfinity, Double.PositiveInfinity}
        Dim high() As Double = {Double.NegativeInfinity, Double.NegativeInfinity, Double.NegativeInfinity}
        Dim volume As Double = 0, bodies As Integer = 0, faces As Integer = 0, edges As Integer = 0
        Dim vertices As New SortedSet(Of String)()
        Dim readable As New List(Of Object)()
        For i As Integer = 1 To CInt(doc.Models.Count)
            Try
                Dim candidate As Object = doc.Models.Item(i).Body
                Dim probe(2), probe2(2) As Double
                candidate.GetExactRange(probe, probe2)
                readable.Add(candidate)
            Catch readFailure As System.Runtime.InteropServices.COMException
                LogMessage("model " & CStr(i) & " has no readable body; skipped in the measurement")
            End Try
        Next
        For Each body As Object In readable
            Dim a(2), b(2) As Double
            body.GetExactRange(a, b)
            ' Measured on Solid Edge 2026: with several bodies the exact physical-properties call reports the whole part for each body,
            ' so each body is read with its own Body.Volume (exact for planar and cylindrical solids) instead.
            volume += If(readable.Count > 1, CDbl(body.Volume), ExactVolume(body)) * 1000000000.0
            bodies += 1
            faces += CInt(body.Faces(ApiConstant("FeatureTopologyQueryTypeConstants", "igQueryAll")).Count)
            edges += CInt(body.Edges(ApiConstant("FeatureTopologyQueryTypeConstants", "igQueryAll")).Count)
            For j As Integer=1 To CInt(body.Vertices.Count)
                Dim point(2) As Double
                body.Vertices.Item(j).GetPointData(point)
                vertices.Add(String.Join(",",Array.ConvertAll(point,Function(v) Math.Round(v*1000,6).ToString("F6",Globalization.CultureInfo.InvariantCulture))))
            Next
            For k As Integer = 0 To 2
                low(k) = Math.Min(low(k), a(k) * 1000.0)
                high(k) = Math.Max(high(k), b(k) * 1000.0)
            Next
        Next
        If bodies = 0 OrElse Double.IsNaN(volume) OrElse Double.IsInfinity(volume) OrElse volume <= 0 Then Throw New Exception("Invalid measured solid volume")
        For k As Integer = 0 To 2
            If Double.IsNaN(low(k)) OrElse Double.IsInfinity(low(k)) OrElse Double.IsNaN(high(k)) OrElse Double.IsInfinity(high(k)) OrElse low(k) > high(k) Then Throw New Exception("Invalid measured bounds")
        Next
        Dim fingerprint As String
        Using hash As System.Security.Cryptography.SHA256=System.Security.Cryptography.SHA256.Create()
            fingerprint=Convert.ToBase64String(hash.ComputeHash(System.Text.Encoding.UTF8.GetBytes(String.Join(";",vertices))))
        End Using
        Return New Dictionary(Of String, Object) From {{"vertex_fingerprint",fingerprint},{"volume", volume}, {"bbox", New Object() {low, high}}, {"size", New Double() {high(0)-low(0), high(1)-low(1), high(2)-low(2)}}, {"bodies", bodies}, {"faces", faces}, {"edges", edges}}
    End Function
    Private acceptedMeasurements As New Dictionary(Of String,Dictionary(Of String,Object))()
    Private Sub MeasureSheet(ByVal doc As Object, ByVal measured As Dictionary(Of String,Object))
        Dim settings As New Dictionary(Of String,Object)()
        For Each entry As String() In New String()(){New String(){"thickness","seSheetMetalGlobalMaterialThickness"},New String(){"bend_radius","seSheetMetalGlobalBendRadius"},New String(){"k_factor","seSheetMetalGlobalNeutralFactor"}}
            Dim value As Object=Nothing
            doc.GetGlobalParameter(ApiConstant("SheetMetalGlobalConstants",entry(1)),value)
            settings(entry(0))=CDbl(value)*If(entry(0)="k_factor",1,1000)
        Next
        measured("solidworks_sheet")=settings
        If CInt(doc.FlatPatternModels.Count)>0 Then
            Dim low(2),high(2) As Double
            doc.FlatPatternModels.Item(1).Body.GetExactRange(low,high)
            Dim sizes() As Double={(high(0)-low(0))*1000,(high(1)-low(1))*1000,(high(2)-low(2))*1000}
            Array.Sort(sizes)
            measured("flat")=New Double(){sizes(2),sizes(1)}
        End If
    End Sub
    Private Sub CompareTwin(ByVal id As String, ByVal measured As Dictionary(Of String,Object), ByVal expected As Object, ByVal misses As List(Of String))
        Dim baseId As String=Nothing
        If expected.ContainsKey("differs_from") Then baseId=id.Substring(0,id.Length-1) & CStr(expected("differs_from"))
        If expected.ContainsKey("manual") AndAlso (id="P05d" OrElse id="P05f") Then baseId=If(id="P05d","P05c","P05e")
        If baseId Is Nothing Then Return
        If Not acceptedMeasurements.ContainsKey(baseId) Then
            misses.Add("differs_from: measured missing successful " & baseId & ", expected own base measurement")
            Return
        End If
        Dim previous As Dictionary(Of String,Object)=acceptedMeasurements(baseId)
        Dim same As Boolean=CDbl(previous("faces"))=CDbl(measured("faces")) AndAlso Math.Abs(CDbl(previous("volume"))-CDbl(measured("volume")))<=Math.Abs(CDbl(previous("volume")))*VolumeTolerance
        For i As Integer=0 To 1
            For k As Integer=0 To 2
                If Math.Abs(CDbl(previous("bbox")(i)(k))-CDbl(measured("bbox")(i)(k)))>LengthTolerance Then same=False
            Next
        Next
        If CStr(previous("vertex_fingerprint"))<>CStr(measured("vertex_fingerprint")) Then same=False
        If same Then misses.Add("differs_from " & baseId & ": measured identical volume=" & measured("volume") & ", faces=" & measured("faces") & " and bounds/vertices; expected changed geometry")
    End Sub

    Private Sub CompareNumber(ByVal misses As List(Of String), ByVal label As String, ByVal actual As Object, ByVal expected As Object, ByVal tolerance As Double)
        If expected Is Nothing Then Return
        Dim a As Double = CDbl(actual), b As Double = CDbl(expected)
        If Double.IsNaN(a) OrElse Double.IsInfinity(a) OrElse Math.Abs(a-b) > tolerance Then misses.Add(label & ": measured " & a.ToString("R", Globalization.CultureInfo.InvariantCulture) & ", expected " & b.ToString("R", Globalization.CultureInfo.InvariantCulture))
    End Sub
    Private Function ImportTemplate(ByVal pattern As String) As String
        ' STEP import needs a template; any installed metric template of the right kind works, ANSI Metric preferred.
        Dim root As String = Path.Combine(Path.GetDirectoryName(programFolder), "Template")
        If Not Directory.Exists(root) Then Return Nothing
        Dim found As New List(Of String)(Directory.GetFiles(root, pattern, SearchOption.AllDirectories))
        found.Sort(StringComparer.OrdinalIgnoreCase)
        For Each candidate As String In found
            If candidate.IndexOf("ANSI Metric", StringComparison.OrdinalIgnoreCase) >= 0 Then Return candidate
        Next
        Return If(found.Count > 0, found(0), Nothing)
    End Function
    Private Function BytesContain(ByVal data As Byte(), ByVal needle As Byte()) As Boolean
        For i As Integer = 0 To data.Length - needle.Length
            If data(i) = needle(0) Then
                Dim j As Integer = 1
                While j < needle.Length AndAlso data(i + j) = needle(j)
                    j += 1
                End While
                If j = needle.Length Then Return True
            End If
        Next
        Return False
    End Function
    Private Function StepSolidCount(ByVal stepPath As String) As Integer
        Return System.Text.RegularExpressions.Regex.Matches(File.ReadAllText(stepPath), "=\s*MANIFOLD_SOLID_BREP\s*\(").Count
    End Function
    ' Measured on Solid Edge 2026 (Solid Edge 2026): the STEP export of a part split into two bodies writes only one of them (E03a holds
    ' 42000 + 18000 mm3; its STEP held one 18000 solid; the Parasolid export holds both; hiding, activating, renaming or
    ' recomputing a body changes nothing). When the STEP holds fewer solids than the part has bodies, every body is exported
    ' on its own (Model.SaveBody to Parasolid, re-entered through the metric part template, saved as STEP by Solid Edge) and
    ' those solids are joined into one shape representation of one STEP file.
    Private Sub CompleteStepBodies(ByVal app As Object, ByVal doc As Object, ByVal id As String, ByVal row As Dictionary(Of String, Object))
        ' The bodies are the models MeasurePart counts: a model whose body has no readable range (the tool body an
        ' intersect consumed, E02d) is not a body of the part.
        Dim models As New List(Of Object)()
        For i As Integer = 1 To CInt(doc.Models.Count)
            Try
                Dim probe(2), probe2(2) As Double
                doc.Models.Item(i).Body.GetExactRange(probe, probe2)
                models.Add(doc.Models.Item(i))
            Catch unreadable As System.Runtime.InteropServices.COMException
            End Try
        Next
        Dim bodies As Integer = models.Count
        Dim stepPath As String = Path.Combine(RunFolder, id & ".step")
        If bodies <= 1 OrElse StepSolidCount(stepPath) >= bodies Then Return
        stepName = "STEP/each body"
        Dim written As Integer = StepSolidCount(stepPath)
        Dim template As String = ImportTemplate("*metric part.par")
        If template Is Nothing Then Throw New Exception("the STEP holds " & CStr(written) & " of " & CStr(bodies) & " bodies, and no installed metric part template can re-enter one body")
        Dim pieces As New List(Of String)()
        Dim scratch As New List(Of String)()
        Try
            For i As Integer = 1 To bodies
                Dim stem As String = Path.Combine(RunFolder, id & "-body" & CStr(i))
                models(i - 1).SaveBody(stem, System.Reflection.Missing.Value, System.Reflection.Missing.Value)
                Dim xt As String = stem & ".x_t"
                If Not File.Exists(xt) Then xt = stem
                If Not File.Exists(xt) Then Throw New Exception("Model.SaveBody wrote no Parasolid file for body " & CStr(i))
                scratch.Add(xt)
                scratch.Add(stem & ".log")
                scratch.Add(stem & ".step")
                Dim one As Object = app.Documents.OpenWithTemplate(xt, template, False)
                Try
                    BlankProperties(one)
                    one.SaveAs(stem & ".step")
                Finally
                    one.Close(False, System.Reflection.Missing.Value, False)
                End Try
                If StepSolidCount(stem & ".step") <> 1 Then Throw New Exception("the STEP of body " & CStr(i) & " alone holds " & CStr(StepSolidCount(stem & ".step")) & " solids")
                pieces.Add(File.ReadAllText(stem & ".step"))
            Next
            File.WriteAllText(stepPath, MergeStepSolids(pieces), New System.Text.UTF8Encoding(False))
        Finally
            For Each f As String In scratch
                Try
                    If File.Exists(f) Then File.Delete(f)
                Catch
                End Try
            Next
        End Try
        If StepSolidCount(stepPath) <> bodies Then Throw New Exception("the joined STEP holds " & CStr(StepSolidCount(stepPath)) & " solids, expected " & CStr(bodies))
        row("step_note") = "Solid Edge's STEP export wrote " & CStr(written) & " of the " & CStr(bodies) & " bodies; the STEP joins each body's own Solid Edge STEP"
        LogMessage(id & ": " & CStr(row("step_note")))
    End Sub
    ' Joins the solids of several STEP files written by Solid Edge into the first file: every entity reachable from each
    ' further MANIFOLD_SOLID_BREP is renumbered past the first file's numbers and appended, and the solids are added to the
    ' first file's ADVANCED_BREP_SHAPE_REPRESENTATION. Units and context are the first file's (every piece is a metric part).
    Private Function MergeStepSolids(ByVal texts As List(Of String)) As String
        Dim entityPattern As New System.Text.RegularExpressions.Regex("#(\d+)\s*=\s*(.*?);\s*(?=#\d+\s*=|ENDSEC\s*;)", System.Text.RegularExpressions.RegexOptions.Singleline)
        Dim refPattern As New System.Text.RegularExpressions.Regex("#(\d+)")
        Dim baseText As String = texts(0)
        Dim maxId As Integer = 0
        For Each m As System.Text.RegularExpressions.Match In entityPattern.Matches(baseText)
            maxId = Math.Max(maxId, CInt(m.Groups(1).Value))
        Next
        Dim added As New System.Text.StringBuilder()
        Dim newSolids As New List(Of String)()
        For t As Integer = 1 To texts.Count - 1
            Dim entities As New Dictionary(Of Integer, String)()
            For Each m As System.Text.RegularExpressions.Match In entityPattern.Matches(texts(t))
                entities(CInt(m.Groups(1).Value)) = m.Groups(2).Value
            Next
            Dim keep As New SortedSet(Of Integer)()
            Dim todo As New Stack(Of Integer)()
            For Each kv As KeyValuePair(Of Integer, String) In entities
                If System.Text.RegularExpressions.Regex.IsMatch(kv.Value, "^MANIFOLD_SOLID_BREP\s*\(") Then
                    todo.Push(kv.Key)
                    newSolids.Add("#" & CStr(kv.Key + maxId))
                End If
            Next
            If todo.Count = 0 Then Throw New Exception("a body's STEP holds no MANIFOLD_SOLID_BREP")
            While todo.Count > 0
                Dim n As Integer = todo.Pop()
                If keep.Contains(n) Then Continue While
                If Not entities.ContainsKey(n) Then Throw New Exception("a body's STEP refers to #" & CStr(n) & ", which it does not define")
                keep.Add(n)
                For Each r As System.Text.RegularExpressions.Match In refPattern.Matches(entities(n))
                    todo.Push(CInt(r.Groups(1).Value))
                Next
            End While
            Dim offset As Integer = maxId
            For Each n As Integer In keep
                Dim body As String = refPattern.Replace(entities(n), Function(r As System.Text.RegularExpressions.Match) "#" & CStr(CInt(r.Groups(1).Value) + offset))
                added.Append("#" & CStr(n + offset) & "=" & body & ";" & vbLf)
            Next
            For Each kv As KeyValuePair(Of Integer, String) In entities
                maxId = Math.Max(maxId, offset + kv.Key)
            Next
        Next
        Dim shape As New System.Text.RegularExpressions.Regex("(=\s*ADVANCED_BREP_SHAPE_REPRESENTATION\s*\(\s*'[^']*'\s*,\s*\()([^)]*)(\))")
        If shape.Matches(baseText).Count <> 1 Then Throw New Exception("the first body's STEP has " & CStr(shape.Matches(baseText).Count) & " ADVANCED_BREP_SHAPE_REPRESENTATION entities, expected 1")
        Dim merged As String = shape.Replace(baseText, Function(m As System.Text.RegularExpressions.Match) m.Groups(1).Value & m.Groups(2).Value & "," & String.Join(",", newSolids.ToArray()) & m.Groups(3).Value)
        Dim dataEnd As Integer = merged.LastIndexOf("ENDSEC;")
        If dataEnd < 0 Then Throw New Exception("the first body's STEP has no ENDSEC")
        Return merged.Substring(0, dataEnd) & added.ToString() & merged.Substring(dataEnd)
    End Function
    Private Sub Readback(ByVal app As Object, ByVal id As String, ByVal nativeSuffix As String, ByVal row As Dictionary(Of String, Object))
        ' Reopen what was just saved (native, then the STEP translated back in) and compare with the pre-save measurement.
        Dim measured As Dictionary(Of String, Object) = CType(row("measured"), Dictionary(Of String, Object))
        Dim report As New Dictionary(Of String, Object)()
        For Each suffix As String In New String() {nativeSuffix, ".step"}
            Dim doc As Object = Nothing
            Dim misses As New List(Of String)()
            Dim kind As String = If(suffix = ".step", "STEP", "native")
            Try
                stepName = "readback/open " & kind
                Dim target As String = Path.Combine(RunFolder, id & suffix)
                If suffix <> ".step" AndAlso nativeSuffix <> ".asm" Then
                    ' A saved part or sheet metal file always carries its solid in the PARASOLID storage (stream STREAM0.P_B, stored as UTF-16 names in the
                    ' directory). A file without it opens as an empty part (a loft once saved that way), so it never counts as built.
                    If Not BytesContain(File.ReadAllBytes(target), System.Text.Encoding.Unicode.GetBytes("STREAM0.P_B")) Then Throw New Exception(id & " saved native file has no solid body stream (PARASOLID/STREAM0.P_B)")
                End If
                If suffix = ".step" Then
                    Dim template As String = ImportTemplate(If(nativeSuffix = ".asm", "*metric assembly.asm", "*metric part.par"))
                    If template Is Nothing Then
                        report(kind) = "skipped: no installed metric template for STEP import"
                        Continue For
                    End If
                    doc = app.Documents.OpenWithTemplate(target, template, False)
                Else
                    doc = app.Documents.Open(target)
                End If
                stepName = "readback/measure " & kind
                If nativeSuffix = ".asm" Then
                    ' A suppressed or excluded occurrence is not counted by the live session but is stored in the file, so a
                    ' reopened assembly may hold more occurrences, never fewer.
                    If CInt(doc.Occurrences.Count) < CInt(measured("components")) Then misses.Add(id & " " & kind & " components: measured " & CStr(doc.Occurrences.Count) & ", expected at least " & CStr(measured("components")))
                    If suffix <> ".step" Then CompareNumber(misses, id & " native relationships", doc.Relations3d.Count, measured("relationships"), 0)
                    report(kind) = New Dictionary(Of String, Object) From {{"components", CInt(doc.Occurrences.Count)}}
                Else
                    Dim got As Dictionary(Of String, Object) = MeasurePart(doc)
                    If suffix = ".step" AndAlso CInt(measured("bodies")) > 1 Then
                        ' Measured on Solid Edge 2026: Solid Edge re-enters a STEP of several bodies as one body (Import Boolean Solids joins them), so the
                        ' reopened STEP only has to be a solid no bigger than the part; the file itself must hold one solid per body.
                        Dim solids As Integer = StepSolidCount(target)
                        If solids <> CInt(measured("bodies")) Then misses.Add(id & " STEP solids: " & CStr(solids) & " in the file, expected " & CStr(measured("bodies")))
                        If CDbl(got("volume")) <= 0 OrElse CDbl(got("volume")) > CDbl(measured("volume")) * 1.0001 Then misses.Add(id & " STEP volume: measured " & CStr(got("volume")) & ", expected a solid of at most " & CStr(measured("volume")))
                        report(kind) = New Dictionary(Of String, Object) From {{"volume", got("volume")}, {"bbox", got("bbox")}, {"faces", got("faces")}, {"solids", solids}, {"note", "several-body part: the file holds one solid per body; Solid Edge re-enters it as one body, so only a size bound is checked on the reopened STEP"}}
                        If misses.Count > 0 Then Throw New Exception("saved " & kind & " readback differs: " & String.Join("; ", misses.ToArray()))
                        Continue For
                    End If
                    CompareNumber(misses, id & " " & kind & " volume", got("volume"), measured("volume"), Math.Abs(CDbl(measured("volume"))) * 0.0001)
                    Dim lowGot As Double() = DirectCast(DirectCast(got("bbox"), Object())(0), Double()), highGot As Double() = DirectCast(DirectCast(got("bbox"), Object())(1), Double())
                    Dim lowWant As Double() = DirectCast(DirectCast(measured("bbox"), Object())(0), Double()), highWant As Double() = DirectCast(DirectCast(measured("bbox"), Object())(1), Double())
                    For k As Integer = 0 To 2
                        CompareNumber(misses, id & " " & kind & " bbox low[" & CStr(k) & "]", lowGot(k), lowWant(k), 0.01)
                        CompareNumber(misses, id & " " & kind & " bbox high[" & CStr(k) & "]", highGot(k), highWant(k), 0.01)
                    Next
                    If suffix <> ".step" Then CompareNumber(misses, id & " native faces", got("faces"), measured("faces"), 0)
                    report(kind) = New Dictionary(Of String, Object) From {{"volume", got("volume")}, {"bbox", got("bbox")}, {"faces", got("faces")}}
                End If
            Finally
                If doc IsNot Nothing Then doc.Close(False, System.Reflection.Missing.Value, False)
            End Try
            If misses.Count > 0 Then Throw New Exception("saved " & kind & " readback differs: " & String.Join("; ", misses.ToArray()))
        Next
        row("readback") = report
    End Sub
    Private Function CompareExpected(ByVal measured As Dictionary(Of String, Object), ByVal expected As Object) As List(Of String)
        Dim misses As New List(Of String)()
        If expected.ContainsKey("volume") AndAlso expected("volume") IsNot Nothing Then CompareNumber(misses, "volume", measured("volume"), expected("volume"), Math.Abs(CDbl(expected("volume"))) * VolumeTolerance)
        If expected.ContainsKey("bbox") AndAlso expected("bbox") IsNot Nothing Then
            For i As Integer = 0 To 1
                For k As Integer = 0 To 2
                    CompareNumber(misses, "bbox[" & i & "][" & k & "]", measured("bbox")(i)(k), expected("bbox")(i)(k), LengthTolerance)
                Next
            Next
        End If
        If expected.ContainsKey("size") AndAlso expected("size") IsNot Nothing Then
            For k As Integer = 0 To 2
                CompareNumber(misses, "size[" & k & "]", measured("size")(k), expected("size")(k), LengthTolerance)
            Next
        End If
        For Each key As String In New String() {"bodies", "faces", "edges"}
            If expected.ContainsKey(key) Then CompareNumber(misses, key, measured(key), expected(key), 0)
        Next
        If expected.ContainsKey("solids") Then CompareNumber(misses, "solids", measured("bodies"), expected("solids"), 0)
        If expected.ContainsKey("solidworks_sheet") Then
            If Not measured.ContainsKey("solidworks_sheet") Then
                misses.Add("sheet settings: measured missing, expected native sheet settings")
            Else
                For Each key As String In New String(){"thickness","bend_radius","k_factor"}
                    If expected("solidworks_sheet").ContainsKey(key) Then CompareNumber(misses,"sheet." & key,measured("solidworks_sheet")(key),expected("solidworks_sheet")(key),If(key="k_factor",0.00000001,LengthTolerance))
                Next
            End If
        End If
        If expected.ContainsKey("flat") AndAlso expected("flat") IsNot Nothing Then
            If Not measured.ContainsKey("flat") Then
                misses.Add("flat: measured missing, expected flat dimensions")
            Else
                For k As Integer=0 To 1
                    CompareNumber(misses,"flat[" & k & "]",measured("flat")(k),expected("flat")(k),LengthTolerance)
                Next
            End If
        End If
        Return misses
    End Function

__DRAFT_VB__
    ' ---- documents and templates ----
    ' A new document of each kind comes from the template the preflight chose for it: Solid Edge's own default (Documents.Add
    ' with no template), else a remembered choice, else an installed template found on disk, else one the person picks. A fresh
    ' install can have no template at all; the preflight then stops the run with what to do, before recipe 1.
    Private templateChoice As New Dictionary(Of String, String)(StringComparer.OrdinalIgnoreCase)
    ' Set by the program Solid Edge starts (a file picker); Nothing in the console script and in unattended runs.
    Public TemplatePicker As Func(Of String, String, String) = Nothing
    ' Templates named by the person (-PartTemplate, --part-template, ...), keyed by document ProgID: first in the chain.
    Public TemplateOverrides As New Dictionary(Of String, String)(StringComparer.OrdinalIgnoreCase)
    ' -RetrySkipped / --retry-skipped: build the recipes an earlier run of this version skipped for the time budget.
    Public RetrySkipped As Boolean = False
    Private Function NewDocument(ByVal app As Object, ByVal progid As String) As Object
        Dim t As String = ""
        If templateChoice.ContainsKey(progid) Then t = templateChoice(progid)
        If t = "" Then Return app.Documents.Add(progid)
        Return app.Documents.Add(progid, t)
    End Function
    Private Function KindName(ByVal progid As String) As String
        Select Case progid
            Case "SolidEdge.PartDocument" : Return "part"
            Case "SolidEdge.SheetMetalDocument" : Return "sheet metal"
            Case "SolidEdge.AssemblyDocument" : Return "assembly"
            Case "SolidEdge.DraftDocument" : Return "draft"
        End Select
        Return progid
    End Function
    Private Function KindSuffix(ByVal progid As String) As String
        Select Case progid
            Case "SolidEdge.PartDocument" : Return ".par"
            Case "SolidEdge.SheetMetalDocument" : Return ".psm"
            Case "SolidEdge.AssemblyDocument" : Return ".asm"
            Case "SolidEdge.DraftDocument" : Return ".dft"
        End Select
        Return ""
    End Function
    ' Make one document from the template ("" = Solid Edge's default) and close it: "" when that works, else why not.
    Private Function TryTemplate(ByVal app As Object, ByVal progid As String, ByVal template As String) As String
        Dim doc As Object = Nothing
        Try
            If template = "" Then doc = app.Documents.Add(progid) Else doc = app.Documents.Add(progid, template)
            If doc Is Nothing Then Return "no document came back"
            If progid = "SolidEdge.PartDocument" OrElse progid = "SolidEdge.SheetMetalDocument" Then doc.ModelingMode = 2
            Return ""
        Catch ex As Exception
            Return SafeError(ex)
        Finally
            If doc IsNot Nothing Then
                Try
                    doc.Close(False, System.Reflection.Missing.Value, False)
                Catch
                End Try
            End If
        End Try
    End Function
    ' Folders where Solid Edge templates live: its File Locations (every ApplicationGlobalConstants entry whose name holds
    ' "Template", read with GetGlobalParameter), the install's Template folder and the install, ProgramData\Siemens* and
    ' ProgramData\Solid Edge*, the Siemens folder in the programs folder, and C:\Users\Public (never the builder's own output).
    Private Function TemplateFolders(ByVal app As Object) As List(Of String)
        Dim folders As New List(Of String)()
        Try
            Dim constants As Type = ApiType("ApplicationGlobalConstants")
            For Each name As String In [Enum].GetNames(constants)
                If name.IndexOf("Template", StringComparison.OrdinalIgnoreCase) < 0 Then Continue For
                Try
                    Dim value As Object = Nothing
                    app.GetGlobalParameter([Enum].Parse(constants, name), value)
                    If TypeOf value Is String Then
                        For Each one As String In CStr(value).Split(";"c)
                            If one.Trim() <> "" AndAlso Not folders.Contains(one.Trim()) Then folders.Add(one.Trim())
                        Next
                    End If
                Catch
                End Try
            Next
        Catch ex As Exception
            LogMessage("templates: File Locations not read: " & SafeError(ex))
        End Try
        If programFolder IsNot Nothing Then
            Dim install As String = Path.GetDirectoryName(programFolder)
            folders.Add(Path.Combine(install, "Template"))
            folders.Add(install)
        End If
        Try
            For Each d As String In Directory.GetDirectories(Environment.GetFolderPath(Environment.SpecialFolder.CommonApplicationData))
                Dim leaf As String = Path.GetFileName(d)
                If leaf.StartsWith("Siemens", StringComparison.OrdinalIgnoreCase) OrElse leaf.StartsWith("Solid Edge", StringComparison.OrdinalIgnoreCase) Then folders.Add(d)
            Next
        Catch
        End Try
        Dim programs As String = Environment.GetFolderPath(Environment.SpecialFolder.ProgramFiles)
        If programs <> "" Then folders.Add(Path.Combine(programs, "Siemens"))
        folders.Add(Path.GetDirectoryName(SolidEdgeFixtureHost.PublicRoot()))
        Return folders
    End Function
    ' Lower is better: a file in a folder named Template first, then a metric one (ISO Metric first for drafts: the builder's
    ' sheet sizes and first-angle views; then ANSI Metric), then one named Normal.
    Public Function TemplateRank(ByVal file As String, ByVal progid As String) As Integer
        Dim lower As String = file.ToLowerInvariant().Replace("/", "\")
        Dim name As String = Path.GetFileName(lower)
        Dim rank As Integer = 0
        If lower.IndexOf("\template\") < 0 Then rank += 100
        If progid = "SolidEdge.DraftDocument" AndAlso name.StartsWith("iso metric") Then Return rank
        If name.IndexOf("iso metric") >= 0 Then Return rank + 1
        If name.IndexOf("ansi metric") >= 0 Then Return rank + 2
        If name.IndexOf("metric") >= 0 Then Return rank + 3
        If name.StartsWith("normal") Then Return rank + 4
        Return rank + 10
    End Function
    ' Installed templates of one kind, best first (TemplateRank). Bounded: 8 levels, 20000 entries in all.
    Private Function TemplateCandidates(ByVal app As Object, ByVal progid As String) As List(Of String)
        Dim found As New List(Of String)()
        Dim budget() As Integer = {20000}
        For Each folder As String In TemplateFolders(app)
            CollectTemplates(folder, KindSuffix(progid), 0, budget, found)
        Next
        found.Sort(Function(x As String, y As String) If(TemplateRank(x, progid) <> TemplateRank(y, progid), TemplateRank(x, progid).CompareTo(TemplateRank(y, progid)), String.Compare(x, y, StringComparison.OrdinalIgnoreCase)))
        Return found
    End Function
    Private Sub CollectTemplates(ByVal folder As String, ByVal suffix As String, ByVal depth As Integer, ByVal budget() As Integer, ByVal found As List(Of String))
        If depth > 8 OrElse budget(0) <= 0 OrElse Not Directory.Exists(folder) Then Return
        If folder.StartsWith(SolidEdgeFixtureHost.PublicRoot(), StringComparison.OrdinalIgnoreCase) Then Return
        Try
            For Each f As String In Directory.GetFiles(folder)
                budget(0) -= 1
                If String.Equals(Path.GetExtension(f), suffix, StringComparison.OrdinalIgnoreCase) AndAlso Not found.Contains(f) Then found.Add(f)
            Next
            For Each d As String In Directory.GetDirectories(folder)
                budget(0) -= 1
                If budget(0) <= 0 Then Return
                CollectTemplates(d, suffix, depth + 1, budget, found)
            Next
        Catch
        End Try
    End Sub
    ' A template under a user folder would put that folder into every document made from it: it is copied into
    ' C:\Users\Public\FixtureOut\templates first, and the copy is used and remembered.
    Public Function NeutralTemplate(ByVal template As String) As String
        If template = "" OrElse Not PrivatePattern().IsMatch(template) Then Return template
        Dim folder As String = Path.Combine(SolidEdgeFixtureHost.PublicRoot(), "templates")
        Directory.CreateDirectory(folder)
        Dim copy As String = Path.Combine(folder, Path.GetFileName(template))
        If Not File.Exists(copy) Then File.Copy(template, copy)
        Return copy
    End Function
    Private Function RememberedTemplates() As Dictionary(Of String, String)
        Dim saved As New Dictionary(Of String, String)(StringComparer.OrdinalIgnoreCase)
        Try
            Dim f As String = Path.Combine(SolidEdgeFixtureHost.PublicRoot(), ".templates.txt")
            If File.Exists(f) Then
                For Each line As String In File.ReadAllLines(f)
                    Dim tab As Integer = line.IndexOf(ControlChars.Tab)
                    If tab > 0 Then saved(line.Substring(0, tab)) = line.Substring(tab + 1)
                Next
            End If
        Catch
        End Try
        Return saved
    End Function
    Private Sub RememberTemplate(ByVal progid As String, ByVal template As String)
        Try
            Directory.CreateDirectory(SolidEdgeFixtureHost.PublicRoot())
            File.AppendAllText(Path.Combine(SolidEdgeFixtureHost.PublicRoot(), ".templates.txt"), progid & ControlChars.Tab & template & Environment.NewLine)
        Catch
        End Try
    End Sub
    ' "" when a document of this kind can be made (the choice is kept for the run), else the one thing to do about it.
    ' The chain: (a) -PartTemplate and the like, then the installed ISO Metric draft for drafts, then Solid Edge's own default
    ' (also its built-in blank document); (c) the template chosen in an earlier run; (b) the bounded search; (c) one file
    ' picker, only with a person at the screen; otherwise (f) stop with the fix. Each is proved by one test document.
    Private Function ResolveTemplate(ByVal app As Object, ByVal progid As String) As String
        Dim kind As String = KindName(progid)
        Dim tried As New List(Of String)()
        Dim why As String
        If TemplateOverrides.ContainsKey(progid) AndAlso TemplateOverrides(progid) <> "" Then
            Dim given As String = TemplateOverrides(progid)
            If Not File.Exists(given) Then
                tried.Add("the " & kind & " template you named: no such file")
            Else
                given = NeutralTemplate(given)
                why = TryTemplate(app, progid, given)
                If why = "" Then
                    templateChoice(progid) = given
                    LogMessage("template for " & kind & ": the one named on the command line")
                    Return ""
                End If
                tried.Add("the " & kind & " template you named: " & why)
            End If
        End If
        Dim preferred As String = ""
        ' Drawings are checked against the ISO Metric draft template (first-angle views): it comes first when installed.
        If progid = "SolidEdge.DraftDocument" AndAlso programFolder IsNot Nothing Then
            Dim iso As String = Path.Combine(Path.GetDirectoryName(programFolder), "Template", "ISO Metric", "iso metric draft.dft")
            If File.Exists(iso) Then preferred = iso
        End If
        Dim firstError As String = TryTemplate(app, progid, preferred)
        If firstError <> "" AndAlso preferred <> "" Then
            tried.Add(Path.GetFileName(preferred) & ": " & firstError)
            preferred = ""
            firstError = TryTemplate(app, progid, preferred)
        End If
        If firstError = "" Then
            templateChoice(progid) = preferred
            Return ""
        End If
        tried.Add("Solid Edge's default: " & firstError)
        Dim remembered As Dictionary(Of String, String) = RememberedTemplates()
        If remembered.ContainsKey(progid) AndAlso File.Exists(remembered(progid)) AndAlso TryTemplate(app, progid, remembered(progid)) = "" Then
            templateChoice(progid) = remembered(progid)
            LogMessage("template for " & kind & ": the one chosen before")
            Return ""
        End If
        Dim tests As Integer = 0
        For Each candidate As String In TemplateCandidates(app, progid)
            ' At most five test documents from the search: the best-ranked ones.
            tests += 1
            If tests > 5 Then Exit For
            Dim usable As String = NeutralTemplate(candidate)
            If TryTemplate(app, progid, usable) = "" Then
                templateChoice(progid) = usable
                RememberTemplate(progid, usable)
                LogMessage("template for " & kind & ": " & Path.GetFileName(candidate) & " (found by search; Solid Edge's default could not be used: " & firstError & ")")
                Return ""
            End If
            tried.Add(Path.GetFileName(candidate))
        Next
        If TemplatePicker IsNot Nothing Then
            Dim picked As String = TemplatePicker(kind, KindSuffix(progid))
            If Not String.IsNullOrEmpty(picked) Then
                picked = NeutralTemplate(picked)
                If TryTemplate(app, progid, picked) = "" Then
                    templateChoice(progid) = picked
                    RememberTemplate(progid, picked)
                    LogMessage("template for " & kind & ": picked")
                    Return ""
                End If
                tried.Add("the file you picked")
            End If
        End If
        Return "Solid Edge has no " & kind & " template it can use (tried " & String.Join("; ", tried.ToArray()) & "). Fix: run the Solid Edge installer > Modify and add the templates" & If(progid = "SolidEdge.SheetMetalDocument", ", and check that your Solid Edge licence includes sheet metal", If(progid = "SolidEdge.AssemblyDocument", ", and check that your Solid Edge licence includes assemblies", "")) & ". Or name one with " & KindSwitch(progid) & " <a " & KindSuffix(progid) & " file>."
    End Function
    Private Function KindSwitch(ByVal progid As String) As String
        Select Case progid
            Case "SolidEdge.PartDocument" : Return "-PartTemplate"
            Case "SolidEdge.SheetMetalDocument" : Return "-SheetMetalTemplate"
            Case "SolidEdge.AssemblyDocument" : Return "-AssemblyTemplate"
        End Select
        Return "-DraftTemplate"
    End Function
    ' Once, before recipe 1: Solid Edge's type libraries, the run folder, and a template for every kind of document the
    ' selected recipes make. Every problem found goes into one message and nothing is built.
    Public Sub Preflight(ByVal app As Object, ByVal designs As Object())
        Dim problems As New List(Of String)()
        Try
            InitializeInterop(app)
        Catch ex As Exception
            problems.Add("Solid Edge's type libraries (Part.tlb, constant.tlb) could not be read: " & SafeError(ex) & ". Fix: repair Solid Edge (installer > Repair).")
        End Try
        Try
            Dim probe As String = Path.Combine(RunFolder, ".write-test")
            File.WriteAllText(probe, "ok")
            File.Delete(probe)
        Catch ex As Exception
            problems.Add("The output folder cannot be written: " & SafeError(ex) & ".")
        End Try
        Dim kinds As New List(Of String)()
        For Each design As Object In designs
            If Not CBool(design("scripted")) Then Continue For
            Dim needed As New List(Of String)()
            If design.ContainsKey("draft") Then
                needed.AddRange(New String() {"SolidEdge.DraftDocument", "SolidEdge.PartDocument"})
            Else
                needed.Add(CStr(design("progid")))
                If CStr(design("progid")) = "SolidEdge.AssemblyDocument" Then needed.Add("SolidEdge.PartDocument")
            End If
            For Each k As String In needed
                If Not kinds.Contains(k) Then kinds.Add(k)
            Next
        Next
        If programFolder IsNot Nothing Then
            For Each k As String In kinds
                Dim why As String = ResolveTemplate(app, k)
                If why <> "" Then problems.Add(why)
            Next
        End If
        If problems.Count > 0 Then
            For Each p As String In problems
                LogMessage("preflight: " & p)
            Next
            Dim halt As New Exception("Nothing was built. " & String.Join(" ", problems.ToArray()))
            halt.Data("Preflight") = True
            Throw halt
        End If
        LogMessage("preflight: ok (" & String.Join(", ", kinds.ConvertAll(Function(k) KindName(k)).ToArray()) & ")")
    End Sub
    ' What a person is shown when the run stops: the preflight's own words, else the error.
    Public Function PersonMessage(ByVal ex As Exception) As String
        If ex.Data.Contains("Preflight") Then Return ex.Message
        If TypeOf ex Is System.Runtime.InteropServices.COMException AndAlso ex.Message.IndexOf("MK_E_UNAVAILABLE", StringComparison.OrdinalIgnoreCase) >= 0 Then Return "Solid Edge is not running. Start Solid Edge 2026 first, then run the builder again (in Solid Edge: Tools > Macros > Run Macro)."
        Return "The builder stopped: " & SafeError(ex)
    End Function

    Public Function ConnectionLost(ByVal ex As Exception) As Boolean
        While ex IsNot Nothing
            If TypeOf ex Is System.Runtime.InteropServices.COMException Then
                Select Case CType(ex, System.Runtime.InteropServices.COMException).ErrorCode
                    Case &H800706BA, &H800706BE, &H80010108, &H80010007, &H80010012
                        Return True
                End Select
            End If
            ex = ex.InnerException
        End While
        Return False
    End Function

    Public Sub Run(ByVal output As String, ByVal payload As String)
        Dim app As Object = System.Runtime.InteropServices.Marshal.GetActiveObject("SolidEdge.Application")
        Dim oldAlerts As Boolean = CBool(app.DisplayAlerts)
        ' Measured on Solid Edge 2026 (test machine): the first drawing of a run failed its readback with RPC_E_CALL_REJECTED (Solid
        ' Edge still busy); the same recipe passed in other runs. A message filter retries a call Solid Edge rejects as busy.
        Dim oldFilter As IOleMessageFilter = Nothing
        Dim filtered As Boolean = (BusyRetryFilter.Register(oldFilter) = 0)
        Dim serializer As New JavaScriptSerializer()
        serializer.MaxJsonLength = Integer.MaxValue
        Dim rows As New List(Of Object)()
        acceptedMeasurements.Clear()
        Try
            app.DisplayAlerts = False
            Dim version As String = CStr(app.Version)
            Dim parts As String() = version.Split("."c)
            If parts.Length <> 4 Then Throw New Exception("Expected Solid Edge aa.bb.cc.dd version")
            Dim build As String = parts(2) & "." & parts(3)
            Dim versionWarning As String = If(parts(0) = "226", "", "Solid Edge " & version & " is unmeasured; this builder is measured only on Solid Edge 2026.")
            ' Never reuse, empty or overwrite an existing folder: take the first free build_solidedge-<version>[-n].
            Dim stem As String = "build_solidedge-SolidEdge-" & BuilderVersion & If(PartLabel = "", "", "-part" & PartLabel.Replace("/", "of"))
            Dim attempt As Integer = 1
            Do
                RunFolder = Path.Combine(output, If(attempt = 1, stem, stem & "-" & CStr(attempt)))
                If Not Directory.Exists(RunFolder) AndAlso Not File.Exists(RunFolder) AndAlso Not File.Exists(RunFolder & ".zip") Then Exit Do
                attempt += 1
            Loop
            Directory.CreateDirectory(RunFolder)
            RunFolder = Path.GetFullPath(RunFolder)
            LogMessage("Output folder: " & RunFolder)
            If versionWarning <> "" Then LogMessage(versionWarning)
            Dim designs As Object() = CType(serializer.DeserializeObject(payload), Object())
            ' The first failure decides the whole run: what every recipe needs is checked once, before recipe 1.
            Preflight(app, designs)
            Dim skipFile As String = Path.Combine(output, ".skipped-" & BuilderVersion & ".txt")
            Dim skippedBefore As New Dictionary(Of String, String)(StringComparer.OrdinalIgnoreCase)
            Try
                If File.Exists(skipFile) AndAlso Not RetrySkipped Then
                    For Each line As String In File.ReadAllLines(skipFile)
                        Dim tab As Integer = line.IndexOf(ControlChars.Tab)
                        If tab > 0 Then skippedBefore(line.Substring(0, tab)) = line.Substring(tab + 1)
                    Next
                End If
            Catch ex As Exception
            End Try
            Dim interrupted As Exception = Nothing
            For Each design As Object In designs
                If interrupted IsNot Nothing Then
                    File.AppendAllText(Path.Combine(RunFolder, "FixtureBuilder.log"), CStr(design("id")) & ": not run: Solid Edge connection lost" & Environment.NewLine)
                    Continue For
                End If
                Dim id As String = CStr(design("id"))
                currentRecipe=id
                recipeOperation="recipe setup"
                cardNotes.Clear()
                readbacks.Clear()
                Dim row As New Dictionary(Of String, Object) From {{"id", id}, {"app", "SolidEdge"}, {"version", version}, {"build", build}, {"output", System.IO.Path.GetFileName(RunFolder)}, {"status", "not_scripted"}, {"error", CStr(design("why_not"))}, {"files", New String() {}}, {"seconds", 0.0}}
                If versionWarning <> "" Then
                    cardNotes.Add(versionWarning)
                    row("notes") = cardNotes.ToArray()
                    row("limits") = versionWarning
                End If
                If PartLabel <> "" Then row("part") = PartLabel
                Dim nativeSuffix As String = CStr(design("suffix"))
                Dim clock As System.Diagnostics.Stopwatch = System.Diagnostics.Stopwatch.StartNew()
                Dim rowStart As DateTime = DateTime.UtcNow.AddSeconds(-2)
                Dim doc As Object = Nothing
                Try
                    If CBool(design("scripted")) AndAlso skippedBefore.ContainsKey(id) Then
                        ' An earlier run of this builder version went over the budget on this recipe: it is not tried again.
                        Dim again As New Exception("skipped: an earlier run of this builder version went over the " & CStr(SolidEdgeFixtureHost.RecipeBudgetSeconds) & " s budget on it (" & skippedBefore(id) & "); -RetrySkipped tries it again")
                        again.Data("Budget") = skippedBefore(id)
                        Throw again
                    End If
                    budgetClock = clock
                    If CBool(design("scripted")) AndAlso design.ContainsKey("draft") Then
                        DDraftRun(app, id, CType(design("draft"), Dictionary(Of String, Object)), row)
                        row("status") = "ok"
                        row("error") = ""
                    ElseIf CBool(design("scripted")) Then
                        stepName = "Documents.Add"
                        doc = NewDocument(app, CStr(design("progid")))
                        stepName = "ModelingMode"
                        If CStr(design("suffix")) <> ".asm" Then doc.ModelingMode = 2
                        stepName = "runtime interop"
                        InitializeInterop(app)
                        If nativeSuffix=".asm" Then
                            stepName="privacy/initial assembly save"
                            BlankProperties(doc)
                            ' Measured on Solid Edge 2026 (2026-12-07, A08a/A08b): an assembly saved again in place keeps a stale
                            ' record in its slack after a family of assemblies is made: a cut-off path (drive, Users, one letter, then binary), which
                            ' the privacy scan rightly cannot tell from a user folder; every in-place Save keeps it, and a SaveAs to a new
                            ' file writes the assembly without it (3 of 3 probe saves each way). So the first
                            ' save goes to a scratch name and the final SaveAs below makes the real file; the scratch file is removed.
                            doc.SaveAs(Path.Combine(RunFolder,id & ".initial" & nativeSuffix))
                        End If
                        BuildDesign(doc, id)
                        If nativeSuffix=".asm" Then row("measured")=New Dictionary(Of String,Object) From {{"components",CInt(doc.Occurrences.Count)},{"relationships",CInt(doc.Relations3d.Count)},{"joints",jointRecords.ToArray()}}
                        If design("expect").ContainsKey("manual") Then CardNote("By hand: " & CStr(design("expect")("manual")))
                        If nativeSuffix=".asm" Then
                            For Each entry As KeyValuePair(Of String,Object) In readbacks
                                row("measured")(entry.Key)=entry.Value
                            Next
                        End If
                        If cardNotes.Count>0 Then row("notes")=cardNotes.ToArray()
                        stepName = "measure/expect"
                        If nativeSuffix <> ".asm" Then
                            Dim measured As Dictionary(Of String, Object) = MeasurePart(doc)
                            If nativeSuffix=".psm" Then MeasureSheet(doc,measured)
                            For Each entry As KeyValuePair(Of String,Object) In readbacks
                                measured(entry.Key)=entry.Value
                            Next
                            row("measured") = measured
                            Dim misses As List(Of String) = CompareExpected(measured, design("expect"))
                            CompareTwin(id,measured,design("expect"),misses)
                            row("mismatches") = misses
                            If misses.Count > 0 Then
                                row("status") = "fail"
                                Throw New Exception(String.Join("; ", misses.ToArray()))
                            End If
                        End If
                        stepName = "privacy/native"
                        BlankProperties(doc)
                        stepName = "SaveAs/native"
                        doc.SaveAs(Path.Combine(RunFolder, id & nativeSuffix))
                        If nativeSuffix=".asm" Then File.Delete(Path.Combine(RunFolder,id & ".initial" & nativeSuffix))
                        stepName = "privacy/STEP"
                        BlankProperties(doc)
                        stepName = "SaveAs/STEP"
                        doc.SaveAs(Path.Combine(RunFolder, id & ".step"))
                        If nativeSuffix <> ".asm" Then CompleteStepBodies(app, doc, id, row)
                        If nativeSuffix=".asm" AndAlso design("expect").Count > 0 Then
                            stepName = "measure/expect/assembly STEP"
                            Dim template As String = ImportTemplate("*metric part.par")
                            If template Is Nothing Then Throw Mismatch("assembly expectations need an installed metric part template for STEP read-back")
                            Dim imported As Object = Nothing
                            Try
                                imported = app.Documents.OpenWithTemplate(Path.Combine(RunFolder, id & ".step"), template, False)
                                Dim got As Dictionary(Of String,Object) = MeasurePart(imported)
                                ' Import can join bodies; count solids in the exported file itself.
                                got("bodies") = StepSolidCount(Path.Combine(RunFolder, id & ".step"))
                                row("measured")("geometry") = got
                                Dim misses As List(Of String) = CompareExpected(got, design("expect"))
                                row("mismatches") = misses
                                If misses.Count > 0 Then Throw Mismatch(String.Join("; ", misses.ToArray()))
                            Finally
                                If imported IsNot Nothing Then imported.Close(False, System.Reflection.Missing.Value, False)
                            End Try
                        End If
                        For Each suffix As String In New String() {nativeSuffix, ".step"}
                            Dim saved As New FileInfo(Path.Combine(RunFolder, id & suffix))
                            If Not saved.Exists OrElse saved.Length = 0 Then Throw New Exception("Save did not produce " & id & suffix)
                        Next
                        row("status") = "ok"
                        row("error") = ""
                        row("files") = New String() {id & nativeSuffix, id & ".step"}
                        If nativeSuffix<>".asm" Then acceptedMeasurements(id)=CType(row("measured"),Dictionary(Of String,Object))
                    End If
                Catch ex As Exception
                    If ConnectionLost(ex) Then interrupted = ex
                    LogDispatchFailure(ex, stepName)
                    Dim location As Integer = Erl()
                    If ex.Data.Contains("FixtureLine") Then location = CInt(ex.Data("FixtureLine"))
                    Dim errorText As String = id & ": " & stepName & ": line " & CStr(location) & ": " & SafeError(ex) & ErrorContext(location)
                    Dim missing As String = MissingMemberReason(ex, stepName, version)
                    If missing <> "" Then errorText = id & ": " & missing & ErrorContext(location)
                    File.AppendAllText(Path.Combine(RunFolder, "FixtureBuilder.log"), errorText & Environment.NewLine)
                    If CStr(row("status")) <> "fail" Then row("status") = If(ex.Data.Contains("ExpectationMismatch"),"fail",If(ex.Data.Contains("NotScripted"),"not_scripted","failed"))
                    If nativeSuffix=".asm" Then row("joints")=jointRecords.ToArray()
                    row("error") = If(ex.Data.Contains("NotScripted"), SafeError(ex), errorText)
                    If ex.Data.Contains("Budget") Then row("skipped") = If(skippedBefore.ContainsKey(id), "time budget, earlier run", "time budget")
                    If ex.Data.Contains("Budget") AndAlso Not skippedBefore.ContainsKey(id) Then
                        Try
                            File.AppendAllText(skipFile, id & ControlChars.Tab & "after step " & CStr(ex.Data("Budget")) & Environment.NewLine)
                        Catch ignored As Exception
                        End Try
                    End If
                Finally
                    budgetClock = Nothing
                    If doc IsNot Nothing Then
                        Try
                            stepName = "Close"
                            doc.Close(False, System.Reflection.Missing.Value, False)
                        Catch ex As Exception
                            If ConnectionLost(ex) Then interrupted = ex
                            Dim errorText As String = id & ": Close: line " & CStr(Erl()) & ": " & SafeError(ex)
                            File.AppendAllText(Path.Combine(RunFolder, "FixtureBuilder.log"), errorText & Environment.NewLine)
                            row("status") = "failed"
                            row("error") = If(CStr(row("error")) = "", errorText, CStr(row("error")) & "; " & errorText)
                        End Try
                    End If
                    If CStr(row("status")) = "ok" AndAlso nativeSuffix <> ".dft" Then
                        Try
                            Readback(app, id, nativeSuffix, row)
                        Catch ex As Exception
                            If ConnectionLost(ex) Then interrupted = ex
                            Dim location As Integer = Erl()
                            If ex.Data.Contains("FixtureLine") Then location = CInt(ex.Data("FixtureLine"))
                            Dim errorText As String = id & ": " & stepName & ": line " & CStr(location) & ": " & SafeError(ex) & ErrorContext(location)
                            File.AppendAllText(Path.Combine(RunFolder, "FixtureBuilder.log"), errorText & Environment.NewLine)
                            row("status") = "failed"
                            row("error") = errorText
                        End Try
                    End If
                    If CStr(row("status")) = "ok" Then
                        ' Linked documents (assembly occurrences and subassemblies, a drawing's model, family members, inter-part copies)
                        ' store the absolute path of what they link to. No file this recipe wrote (its listed files and every other
                        ' non-text file written since it started) is kept with a user folder in it. Every file is checked; one that
                        ' cannot be checked fails the recipe like a hit (fail closed) and is removed too.
                        Dim leaks As New List(Of String)()
                        Dim unchecked As New List(Of String)()
                        Dim written As New List(Of String)()
                        Dim seen As New HashSet(Of String)(StringComparer.OrdinalIgnoreCase)
                        For Each f As String In CType(row("files"), String())
                            Dim full As String = Path.Combine(RunFolder, f)
                            If seen.Add(full) Then written.Add(full)
                        Next
                        Try
                            For Each f As String In Directory.GetFiles(RunFolder, "*", SearchOption.AllDirectories)
                                Try
                                    If Not IsScrubbedText(f) AndAlso System.IO.File.GetLastWriteTimeUtc(f) >= rowStart AndAlso seen.Add(f) Then written.Add(f)
                                Catch ex As Exception
                                    If seen.Add(f) Then written.Add(f)
                                End Try
                            Next
                        Catch ex As Exception
                            unchecked.Add("(the run folder listing: " & SafeError(ex) & ")")
                        End Try
                        For Each f As String In written
                            Try
                                Dim hit As String = UserPathIn(f)
                                If hit.StartsWith("unchecked") Then
                                    unchecked.Add(f)
                                ElseIf hit <> "" Then
                                    leaks.Add(f)
                                End If
                            Catch ex As Exception
                                unchecked.Add(f)
                            End Try
                        Next
                        If leaks.Count > 0 OrElse unchecked.Count > 0 Then
                            Dim names As New List(Of String)()
                            For Each f As String In leaks
                                names.Add(If(f.StartsWith(RunFolder, StringComparison.OrdinalIgnoreCase), f.Substring(RunFolder.Length).TrimStart("\"c), f))
                            Next
                            Dim notChecked As New List(Of String)()
                            For Each f As String In unchecked
                                notChecked.Add(If(f.StartsWith(RunFolder, StringComparison.OrdinalIgnoreCase), f.Substring(RunFolder.Length).TrimStart("\"c), f))
                            Next
                            Dim errorText As String = id & ": privacy: "
                            If names.Count > 0 Then errorText &= String.Join(", ", names.ToArray()) & " held the path of a Windows user folder"
                            If notChecked.Count > 0 Then errorText &= If(names.Count > 0, "; ", "") & String.Join(", ", notChecked.ToArray()) & " could not be checked"
                            errorText &= "; removed. Run with an -OutputFolder outside your user folder, such as the default C:\Users\Public\FixtureOut"
                            File.AppendAllText(Path.Combine(RunFolder, "FixtureBuilder.log"), errorText & Environment.NewLine)
                            row("status") = "failed"
                            row("error") = errorText
                            Dim doomed As New List(Of String)(leaks)
                            doomed.AddRange(unchecked)
                            doomed.AddRange(written)
                            For Each f As String In doomed
                                If Not f.StartsWith(RunFolder, StringComparison.OrdinalIgnoreCase) Then Continue For
                                Try
                                    File.Delete(f)
                                Catch ex As Exception
                                End Try
                            Next
                        End If
                    End If
                    row("started_utc") = rowStart.AddSeconds(2).ToString("o")
                    If CStr(row("status")) = "failed" OrElse CStr(row("status")) = "fail" OrElse (CStr(row("status")) = "not_scripted" AndAlso CBool(design("scripted"))) Then
                        ' Close first: Windows may lock a partially saved document.
                        For Each suffix As String In New String() {nativeSuffix, ".step", ".pdf", ".dxf", ".zip"}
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
                    doc=Nothing
                    GC.Collect()
                    GC.WaitForPendingFinalizers()
                    row("seconds") = clock.Elapsed.TotalSeconds
                    rows.Add(row)
                    File.WriteAllText(Path.Combine(RunFolder, "results.json"), serializer.Serialize(rows))
                End Try
            Next
            If interrupted IsNot Nothing Then Throw interrupted
        Finally
            Try
                app.DisplayAlerts = oldAlerts
            Catch ex As Exception
                LogMessage("Restore alerts: " & SafeError(ex))
            End Try
            If filtered Then BusyRetryFilter.Restore(oldFilter)
        End Try
    End Sub

    Private flangeDiagnosticText As String = ""
    Private Sub BuildDesign(ByVal doc As Object, ByVal id As String)
        Dim __LOCALS__ As Object
        Dim __ARRAY_LOCALS__ As Array
        Try
        flangeDiagnosticText = ""
        jointRecords.Clear()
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
' COM's IMessageFilter: on a single-threaded apartment (the console host and the exe both run STA) a call the server rejects
' as busy (SERVERCALL_RETRYLATER) is retried every 100 ms for up to 60 s instead of failing at once with RPC_E_CALL_REJECTED.
<System.Runtime.InteropServices.ComImport(), System.Runtime.InteropServices.Guid("00000016-0000-0000-C000-000000000046"), System.Runtime.InteropServices.InterfaceType(System.Runtime.InteropServices.ComInterfaceType.InterfaceIsIUnknown)>
Public Interface IOleMessageFilter
    <System.Runtime.InteropServices.PreserveSig()> Function HandleInComingCall(ByVal dwCallType As Integer, ByVal hTaskCaller As IntPtr, ByVal dwTickCount As Integer, ByVal lpInterfaceInfo As IntPtr) As Integer
    <System.Runtime.InteropServices.PreserveSig()> Function RetryRejectedCall(ByVal hTaskCallee As IntPtr, ByVal dwTickCount As Integer, ByVal dwRejectType As Integer) As Integer
    <System.Runtime.InteropServices.PreserveSig()> Function MessagePending(ByVal hTaskCallee As IntPtr, ByVal dwTickCount As Integer, ByVal dwPendingType As Integer) As Integer
End Interface
Public Class BusyRetryFilter
    Implements IOleMessageFilter
    <System.Runtime.InteropServices.DllImport("ole32.dll")>
    Private Shared Function CoRegisterMessageFilter(ByVal newFilter As IOleMessageFilter, ByRef oldFilter As IOleMessageFilter) As Integer
    End Function
    ' 0 when the filter is in place (an STA thread); the caller keeps the previous filter and gives it to Restore.
    Public Shared Function Register(ByRef oldFilter As IOleMessageFilter) As Integer
        Return CoRegisterMessageFilter(New BusyRetryFilter(), oldFilter)
    End Function
    Public Shared Sub Restore(ByVal oldFilter As IOleMessageFilter)
        Dim ignored As IOleMessageFilter = Nothing
        CoRegisterMessageFilter(oldFilter, ignored)
    End Sub
    Public Function HandleInComingCall(ByVal dwCallType As Integer, ByVal hTaskCaller As IntPtr, ByVal dwTickCount As Integer, ByVal lpInterfaceInfo As IntPtr) As Integer Implements IOleMessageFilter.HandleInComingCall
        Return 0                                                ' SERVERCALL_ISHANDLED
    End Function
    Public Function RetryRejectedCall(ByVal hTaskCallee As IntPtr, ByVal dwTickCount As Integer, ByVal dwRejectType As Integer) As Integer Implements IOleMessageFilter.RetryRejectedCall
        If dwRejectType = 2 AndAlso dwTickCount < 60000 Then Return 100   ' SERVERCALL_RETRYLATER: try again in 100 ms
        Return -1                                               ' give up: the call fails as before
    End Function
    Public Function MessagePending(ByVal hTaskCallee As IntPtr, ByVal dwTickCount As Integer, ByVal dwPendingType As Integer) As Integer Implements IOleMessageFilter.MessagePending
        Return 2                                                ' PENDINGMSG_WAITDEFPROCESS
    End Function
End Class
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

if __name__ == '__main__':
    import sys
    if sys.argv[1:] == ['--next-version']:
        print(next_version())
