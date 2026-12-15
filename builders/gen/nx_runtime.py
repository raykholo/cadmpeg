# NX runtime: never log exception strings (NX errors can contain local paths).
# Run in parts: 'all' runs every design in one go. Put a part number here (or in part.txt beside this journal, or set
# FIXTURE_PART) to run only that part: about 20 scripted designs, its own folder and zip, "part k of N" in results.json.
# Each design has a 120 s time budget, checked between steps. The finished zip is copied to the Desktop and shown.
RUN_PART = 'all'
LAST_RUN = {}   # what the last run made, for the finish step: the zip (or None) and the part numbers


BY_ID = {d['id']: d for d in DESIGNS}


def new_output_folder(parent, suffix=''):
    stem = Path(__file__).stem + '-NX-' + BUILDER_VERSION + suffix
    for index in range(1, 100000):
        path = Path(parent) / (stem if index == 1 else stem + '-' + str(index))
        try:
            path.mkdir(parents=False)
            return path
        except FileExistsError:
            continue
    raise RuntimeError('No unused run folder')


PLANE_NORMAL = {'XY': 'Z', 'XZ': 'Y', 'YZ': 'X'}
IN_PLANE = {'Z': (0, 1), 'Y': (0, 2), 'X': (1, 2)}   # world coordinate indexes of a sketch plane's two axes
UNIT = {'X': (1, 0, 0), 'Y': (0, 1, 0), 'Z': (0, 0, 1)}
MEASURED = {}   # saved part or assembly id -> (volume, bbox) as measured in this run


SAVED = set()  # native paths written this run, including parts whose read-back failed
APPROXIMATE = set()
UF_DIAGNOSTIC = []


def uf_readback(uf, name, tag):
    for owner in ('Modl', 'ModlGeneral'):
        try:
            return getattr(getattr(uf, owner), name)(tag)
        except AttributeError:
            if not UF_DIAGNOSTIC:
                UF_DIAGNOSTIC.append('; '.join(owner_name + ': ' + ', '.join(
                    n for n in dir(getattr(uf, owner_name, None))
                    if any(word in n for word in ('Bound', 'Box', 'Face')))
                    for owner_name in ('Modl', 'ModlGeneral')))
    return None


def read_bounding_box(uf, body):
    box = uf_readback(uf, 'AskBoundingBox', body.Tag)
    if box is not None:
        return box, False
    points = [(p.X, p.Y, p.Z) for edge in body.GetEdges() for p in edge.GetVertices()]
    if not points:
        raise RuntimeError('bounding box read-back unavailable')
    return ([min(p[i] for p in points) for i in range(3)] +
            [max(p[i] for p in points) for i in range(3)]), True


def read_face_data(uf, face, body=None):
    data = uf_readback(uf, 'AskFaceData', face.Tag)
    if data is not None:
        return data
    diagnostics = 'uf: ' + ', '.join(n for n in dir(uf) if any(w in n for w in ('Eval', 'Modl', 'Face')))
    diagnostics += '; Eval: ' + ', '.join(n for n in dir(getattr(uf, 'Eval', None)) if any(w in n for w in ('Plane', 'Init', 'Free')))
    if diagnostics not in UF_DIAGNOSTIC:
        UF_DIAGNOSTIC.append(diagnostics)
    tried = 'NXOpen.UF.Eval.Initialize2(face.Tag)'
    try:
        evaluator = uf.Eval
        # Resolve Free before allocating, so an unavailable cleanup cannot leak a handle.
        free = evaluator.Free
        ev = evaluator.Initialize2(face.Tag)
        try:
            tried = 'NXOpen.UF.Eval.IsPlane(ev)'
            if evaluator.IsPlane(ev):
                tried = 'NXOpen.UF.Eval.AskPlane(ev)'
                plane = evaluator.AskPlane(ev)
                if isinstance(plane, tuple) and len(plane) == 1:
                    plane = plane[0]
                origin, normal = (plane.origin, plane.normal) if hasattr(plane, 'origin') else plane
                # Same UF tuple as AskFaceData: planar type, point, normal, box,
                # radii, outward flag. Eval supplies the surface normal.
                return (22, origin, normal, None, 0, 0, 1)
        finally:
            free(ev)
    except Exception as exc:
        if not isinstance(exc, AttributeError) and type(exc).__name__ != 'NXException':
            raise
        tried += ' unavailable (' + type(exc).__name__ + ')'
    try:
        points = [(p.X, p.Y, p.Z) for edge in face.GetEdges() for p in edge.GetVertices()]
    except AttributeError:
        raise RuntimeError('face read-back unavailable: ' + tried + '; face.GetEdges()/edge.GetVertices() unavailable')
    normal = None
    for b in points[1:]:
        for c in points[2:]:
            u = [b[i] - points[0][i] for i in range(3)]
            v = [c[i] - points[0][i] for i in range(3)]
            cross = [u[1]*v[2]-u[2]*v[1], u[2]*v[0]-u[0]*v[2], u[0]*v[1]-u[1]*v[0]]
            length = math.sqrt(sum(n*n for n in cross))
            if length > 1e-12:
                normal = [n/length for n in cross]
                break
        if normal is not None:
            break
    if normal is None or any(abs(sum((p[i]-points[0][i])*normal[i] for i in range(3))) > 1e-6 for p in points):
        raise RuntimeError('face read-back unavailable: ' + tried + '; vertices do not establish a plane')
    if body is not None:
        box, _ = read_bounding_box(uf, body)
        for axis in range(3):
            if abs(abs(normal[axis])-1) > 1e-6:
                continue
            for side, value in ((-1, box[axis]), (1, box[axis+3])):
                if all(abs(p[axis]-value) <= 1e-6 for p in points):
                    outward = [0, 0, 0]; outward[axis] = side
                    # Additional field marks exact-vertex inference as approximate.
                    return (22, points[0], outward, box, 0, 0, 1, True)
    raise RuntimeError('face orientation unknown: ' + tried + '; vertex plane is not a body bounding-box extreme')


def p3(nx, xyz):
    """An NX Point3d. NX 2512's Python binding refuses int coordinates ("Expecting double type, found int"),
    so every coordinate goes in as a float."""
    return nx.Point3d(*[float(c) for c in xyz])


def v3(nx, xyz):
    """An NX Vector3d, from floats for the same reason as p3."""
    return nx.Vector3d(*[float(c) for c in xyz])


def plane_of(plane):
    """(origin, normal letter) of a sketch plane given as in the spec."""
    if isinstance(plane, str):
        return [0, 0, 0], PLANE_NORMAL[plane]
    if 'base' in plane:
        letter = PLANE_NORMAL[plane['base']]
        origin = [0, 0, 0]
        origin['XYZ'.index(letter)] = plane['offset']
        return origin, letter
    return list(plane['origin']), plane['normal']


def make_curves(part, nx, normal, entity, origin=(0, 0, 0)):
    # Recipe coordinates use world in-plane axes; discard the perpendicular coordinate.
    entity = dict(entity)
    axis = 'XYZ'.index(normal)
    for key in ('a', 'b', 'c', 'p1', 'p2'):
        if key in entity:
            point = list(entity[key]); point[axis] = origin[axis]
            entity[key] = point
    iu, iv = IN_PLANE[normal]
    u, v = UNIT['XYZ'[iu]], UNIT['XYZ'[iv]]
    kind = entity['type']
    def at(base, du, dv):
        p = list(base); p[iu] += du; p[iv] += dv
        return p
    if kind in ('rect_center', 'rect_2pt'):
        if kind == 'rect_center':
            c, w, h = entity['c'], entity['w'] / 2, entity['h'] / 2
            lo, hi = at(c, -w, -h), at(c, w, h)
        else:
            lo, hi = entity['p1'], entity['p2']
        corners = [at(lo, 0, 0), at(lo, hi[iu] - lo[iu], 0), at(lo, hi[iu] - lo[iu], hi[iv] - lo[iv]), at(lo, 0, hi[iv] - lo[iv])]
        return [part.Curves.CreateLine(p3(nx, a), p3(nx, b)) for a, b in zip(corners, corners[1:] + corners[:1])]
    if kind == 'line':
        return [part.Curves.CreateLine(p3(nx, entity['a']), p3(nx, entity['b']))]
    centre = entity['c']
    if kind == 'circle':
        start, end = 0, 2 * math.pi
    else:
        def angle(p):
            return math.atan2(p[iv] - centre[iv], p[iu] - centre[iu])
        start, end = angle(entity['a']), angle(entity['b'])
        if (end - start) % (2 * math.pi) > math.pi:
            start, end = end, start
        end = start + (end - start) % (2 * math.pi)
    return [part.Curves.CreateArc(p3(nx, centre), v3(nx, u), v3(nx, v), float(entity['r']), float(start), float(end))]


def guarded_call(name, action):
    """Name a failed public API call without exposing its exception text."""
    try:
        return action()
    except Exception:
        raise RuntimeError('NX call failed: ' + name) from None



def make_sketch(part, nx, op):
    origin, normal = plane_of(op['plane'])
    plane = part.Planes.CreatePlane(p3(nx, origin), v3(nx, UNIT[normal]), nx.SmartObject.UpdateOption.WithinModeling)
    sb = part.Sketches.CreateSketchInPlaceBuilder2(None)
    try:
        sb.PlaneOption = nx.Sketch.PlaneOption.ExistingPlane
        sb.PlaneReference = plane
        sketch = sb.Commit()
    finally:
        sb.Destroy()
    try:
        matrix, actual_origin = sketch.Orientation, sketch.Origin
        actual_normal = [matrix.Zx, matrix.Zy, matrix.Zz]
        actual_point = [actual_origin.X, actual_origin.Y, actual_origin.Z]
    except AttributeError:
        pass
    else:
        requested = UNIT[normal]
        dot = sum(actual_normal[i]*requested[i] for i in range(3))
        length = math.sqrt(sum(n*n for n in actual_normal))
        offset = sum((actual_point[i]-origin[i])*requested[i] for i in range(3))
        if length == 0 or abs(abs(dot)/length-1) > 1e-6 or abs(offset) > 1e-6:
            raise RuntimeError('sketch plane mismatch: requested normal %s offset %s; actual normal %s offset %s' %
                               (requested, origin['XYZ'.index(normal)], actual_normal, actual_point['XYZ'.index(normal)]))
    curves = []
    # NX 2512 (12-09 volunteer run): geometry goes only into the ACTIVE sketch; a sketch fresh from Commit() answers
    # "NXException 910013: Sketch is not initialized" until it is activated. Deactivate updates the model.
    sketch.Activate(nx.Sketch.ViewReorient.FalseValue)
    try:
        for entity in op['entities']:
            curves += make_curves(part, nx, normal, entity, origin)
        # No constraints: the curves are added where they were made and nothing is solved, so they stay put.
        # (NX 2512, 12-09 volunteer run: CreateFixedConstraint takes a Sketch.ConstraintGeometry, not a curve.)
        for curve in curves:
            sketch.AddGeometry(curve, nx.Sketch.InferConstraintsOption.InferNoConstraints)
        if 'width_expression' in op:
            first = guarded_call('NXOpen.Sketch.DimensionGeometry', lambda: nx.Sketch.DimensionGeometry())
            second = guarded_call('NXOpen.Sketch.DimensionGeometry', lambda: nx.Sketch.DimensionGeometry())
            def associate():
                first.Geometry = curves[0]
                first.PointType = nx.Sketch.AssocType.StartPoint
                first.AssocValue = 0
                second.Geometry = curves[0]
                second.PointType = nx.Sketch.AssocType.EndPoint
                second.AssocValue = 0
            guarded_call('Sketch.DimensionGeometry association', associate)
            dimension = guarded_call('Sketch.CreateDimension', lambda: sketch.CreateDimension(
                nx.Sketch.ConstraintType.HorizontalDim, first, second, p3(nx, origin),
                nx.Sketch.DimensionOption.CreateAsDriving))
            guarded_call('SketchDimensionalConstraint.Expression.RightHandSide',
                         lambda: setattr(dimension.Expression, 'RightHandSide', op['width_expression']))
        sketch.Update()
    finally:
        sketch.Deactivate(nx.Sketch.ViewReorient.FalseValue, nx.Sketch.UpdateLevel.Model)
    return dict(curves=curves, origin=origin, normal=normal)


def make_section(part, nx, sketch):
    section = part.Sections.CreateSection(0.001, 0.001, 0.05)
    rule = part.ScRuleFactory.CreateRuleCurveDumb(sketch['curves'])
    section.AddToSection([rule], sketch['curves'][0], None, None, p3(nx, sketch['origin']), nx.Section.Mode.Create, False)
    return section


def make_direction(part, nx, vector, origin=(0, 0, 0)):
    return part.Directions.CreateDirection(p3(nx, origin), v3(nx, vector), nx.SmartObject.UpdateOption.WithinModeling)


def find_edge(part, nx, body, selector):
    """The one straight edge of `body` through selector['through'] along selector['dir']; zero or several is an error."""
    if 'tangent' in selector:
        from NXOpen import UF
        evaluator = UF.UFSession.GetUFSession().Eval
        found = []
        free = nx_member(evaluator, 'Free', 'UF.Eval.Free')
        for edge in body.GetEdges():
            handle = nx_member(evaluator, 'Initialize2', 'UF.Eval.Initialize2')(edge.Tag)
            try:
                if not nx_member(evaluator, 'IsArc', 'UF.Eval.IsArc')(handle):
                    continue
                arc = nx_member(evaluator, 'AskArc', 'UF.Eval.AskArc')(handle)
                radial = [selector['through'][i]-arc.center[i] for i in range(3)]
                tangent = selector['tangent']
                normal = [arc.x_axis[1]*arc.y_axis[2]-arc.x_axis[2]*arc.y_axis[1], arc.x_axis[2]*arc.y_axis[0]-arc.x_axis[0]*arc.y_axis[2], arc.x_axis[0]*arc.y_axis[1]-arc.x_axis[1]*arc.y_axis[0]]
                if abs(sum(v*v for v in radial)-arc.radius**2) < 1e-4 and abs(sum(radial[i]*normal[i] for i in range(3))) < 1e-4 and abs(sum(radial[i]*tangent[i] for i in range(3))) < 1e-4 and abs(sum(normal[i]*tangent[i] for i in range(3))) < 1e-4:
                    found.append(edge)
            finally:
                free(handle)
        if len(found) != 1:
            raise RuntimeError('circular edge selection')
        return found[0]
    through, axis = selector['through'], 'XYZ'.index(selector['dir'])
    found = []
    for edge in body.GetEdges():
        a, b = edge.GetVertices()
        pa, pb = (a.X, a.Y, a.Z), (b.X, b.Y, b.Z)
        if all(abs(pa[i] - pb[i]) < 1e-4 for i in range(3) if i != axis) and \
           all(abs(pa[i] - through[i]) < 1e-4 for i in range(3) if i != axis) and \
           min(pa[axis], pb[axis]) - 1e-4 <= through[axis] <= max(pa[axis], pb[axis]) + 1e-4:
            found.append(edge)
    if len(found) != 1:
        raise RuntimeError('edge selection')
    return found[0]


def find_face(uf, body, selector):
    """The one planar face of `body` containing selector['contains'] with outward normal selector['normal'] (+X..-Z)."""
    point, sign, axis = selector['contains'], -1 if selector['normal'][0] == '-' else 1, 'XYZ'.index(selector['normal'][1])
    found = []
    for face in body.GetFaces():
        data = read_face_data(uf, face, body)
        if len(data) > 7 and data[7]:
            APPROXIMATE.add('face-vertex-fallback')
        if data[0] == 16:  # cylindrical face: radial outward normal at the selector point
            centre, direction, radius, flag = data[1], data[2], data[4], data[6]
            delta = [point[i]-centre[i] for i in range(3)]
            axial = sum(delta[i]*direction[i] for i in range(3))
            radial = [delta[i]-axial*direction[i] for i in range(3)]
            if abs(sum(v*v for v in radial)-radius*radius) < 1e-4 and abs(radial[axis]*flag-radius*sign) < 1e-4:
                found.append(face)
            continue
        if data[0] != 22:
            continue
        # (type, point on the plane, plane normal, box, radius, radius data, normal flag: 1 same as the plane normal, -1 opposite)
        origin, normal, flag = data[1], data[2], data[6]
        out = [n * flag for n in normal]
        if abs(out[axis] * sign - 1) < 1e-6 and abs(origin[axis] - point[axis]) < 1e-4:
            found.append(face)
    if len(found) != 1:
        raise RuntimeError('face selection')
    return found[0]


def rule_collector(part, rule):
    collector = part.ScCollectors.CreateCollector()
    collector.ReplaceRules([rule], False)
    return collector


def nx_member(owner, name, call):
    """Resolve a required member without exposing NX's path-bearing exception text."""
    try:
        return getattr(owner, name)
    except AttributeError:
        raise RuntimeError('Required NX Open call unavailable: ' + call) from None


def nx_set(owner, name, value, call):
    nx_member(owner, name, call)
    try:
        setattr(owner, name, value)
    except AttributeError:
        raise RuntimeError('Required NX Open call unavailable: ' + call) from None


def hole_feature(part, nx, uf, op):
    find_face(uf, list(part.Bodies)[0], op['on_face']['face'])
    hp = nx_member(nx.Features, 'HolePackage', 'NXOpen.Features.HolePackage')
    enums = nx_member(nx.Features, 'HolePackageBuilder', 'NXOpen.Features.HolePackageBuilder')
    builder = nx_member(part.Features, 'CreateHolePackageBuilder', 'Features.CreateHolePackageBuilder')(
        nx_member(hp, 'Null', 'HolePackage.Null'))
    destroy = nx_member(builder, 'Destroy', 'HolePackageBuilder.Destroy')
    def enum(group, name):
        return nx_member(nx_member(enums, group, 'HolePackageBuilder.' + group), name, 'HolePackageBuilder.' + group + '.' + name)
    def formula(name, value):
        expression = nx_member(builder, name, 'HolePackageBuilder.' + name)
        nx_member(expression, 'SetFormula', name + '.SetFormula')(str(value))
    try:
        nx_set(builder, 'Type', enum('Types', 'GeneralHole'), 'HolePackageBuilder.Type')
        formula('GeneralSimpleHoleDiameter', op['dia'])
        nx_set(builder, 'HoleDepthLimitOption', enum('HoleDepthLimitOptions', 'ThroughBody' if op.get('through_all') else 'Value'), 'HolePackageBuilder.HoleDepthLimitOption')
        if not op.get('through_all'):
            formula('GeneralSimpleHoleDepth', op['depth'])
        form = op.get('hole_type', 'simple')
        if form != 'simple':
            nx_set(builder, 'GeneralHoleForm', enum('HoleForms', {'counterbore': 'Counterbored', 'countersink': 'Countersunk'}[form]), 'HolePackageBuilder.GeneralHoleForm')
            for name, key in ((('GeneralCounterboreDiameter', 'cb_dia'), ('GeneralCounterboreDepth', 'cb_depth')) if form == 'counterbore' else (('GeneralCountersinkDiameter', 'cs_dia'), ('GeneralCountersinkAngle', 'cs_angle'))):
                formula(name, op[key])
        point = nx_member(part.Points, 'CreatePoint', 'Points.CreatePoint')(p3(nx, op['at']))
        rule = nx_member(part.ScRuleFactory, 'CreateRuleCurveDumbFromPoints', 'ScRuleFactory.CreateRuleCurveDumbFromPoints')([point])
        section = nx_member(builder, 'HolePosition', 'HolePackageBuilder.HolePosition')
        nx_member(section, 'AddToSection', 'HolePosition.AddToSection')([rule], point, None, None, p3(nx, op['at']), nx.Section.Mode.Create, False)
        return nx_member(builder, 'Commit', 'HolePackageBuilder.Commit')()
    finally:
        destroy()


def assembly_constraint(part, nx, uf, components, spec):
    positioner = nx_member(part.ComponentAssembly, 'Positioner', 'ComponentAssembly.Positioner')
    nx_member(positioner, 'BeginAssemblyConstraints', 'Positioner.BeginAssemblyConstraints')()
    end = nx_member(positioner, 'EndAssemblyConstraints', 'Positioner.EndAssemblyConstraints')
    try:
        try:
            establish = nx_member(positioner, 'EstablishNetwork', 'Positioner.EstablishNetwork')
        except RuntimeError:
            establish = nx_member(positioner, 'CreateNetwork', 'Positioner.CreateNetwork')
        network = establish()
        positioning = nx_member(nx, 'Positioning', 'NXOpen.Positioning')
        enums = nx_member(positioning, 'Constraint', 'Positioning.Constraint')
        kind = spec['type']
        def reference(side, edge=False):
            component, base, grounded, at = components[side['component']]
            body = list(base.Bodies)[0]
            selector = dict(side.get('edge', side.get('face')))
            # Select in prototype coordinates, then map to the occurrence.
            # Selectors describe prototype geometry, independent of placement.
            geometry = find_edge(base, nx, body, selector) if edge else find_face(uf, body, selector)
            geometry = nx_member(component, 'FindOccurrence', 'Component.FindOccurrence')(geometry)
            return component, geometry, grounded
        types = {'mate':'Touch', 'flush':'Touch', 'angle':'Angle', 'insert':'Concentric', 'tangent':'Tangent', 'concentric':'Concentric', 'distance':'Distance', 'parallel':'Parallel', 'perpendicular':'Perpendicular', 'fix':'Fix'}
        def add(ctype, refs):
            constraint = nx_member(positioner, 'CreateConstraint', 'Positioner.CreateConstraint')(True)
            align = 'ContraAlign' if kind in ('mate','insert') or spec.get('solution') == 'inside' else 'CoAlign'
            nx_set(constraint, 'ConstraintAlignment', nx_member(nx_member(enums, 'Alignment', 'Constraint.Alignment'), align, 'Constraint.Alignment.'+align), 'ComponentConstraint.ConstraintAlignment')
            nx_set(constraint, 'ConstraintType', nx_member(nx_member(enums, 'Type', 'Constraint.Type'), ctype, 'Constraint.Type.'+ctype), 'ComponentConstraint.ConstraintType')
            for component, geometry, grounded in refs:
                ref = nx_member(constraint, 'CreateConstraintReference', 'ComponentConstraint.CreateConstraintReference')(component, geometry, False, False, False)
                if grounded:
                    nx_member(ref, 'SetFixHint', 'ConstraintReference.SetFixHint')(True)
            if ctype in ('Distance', 'Angle'):
                nx_member(constraint, 'SetExpression', 'ComponentConstraint.SetExpression')(str(spec.get('angle', spec.get('distance', spec.get('offset', 0)))))
            nx_member(network, 'AddConstraint', 'Network.AddConstraint')(constraint)
        refs = [reference(spec[k], kind in ('insert','concentric')) for k in ('a','b')]
        add('Distance' if kind in ('mate','flush') and spec.get('offset') else types[kind], refs)
        if kind == 'insert':
            faces = []
            for k in ('a','b'):
                side = spec[k]
                component, base, grounded, at = components[side['component']]
                edge = find_edge(base, nx, list(base.Bodies)[0], side['edge'])
                # The seating face is the planar face adjacent to the selected circular edge.
                adjacent = nx_member(edge, 'GetFaces', 'Edge.GetFaces')()
                candidates = [f for f in adjacent if read_face_data(uf, f)[0] == 22]
                if len(candidates) != 1:
                    raise RuntimeError('insert seating face selection')
                face = nx_member(component, 'FindOccurrence', 'Component.FindOccurrence')(candidates[0])
                faces.append((component, face, grounded))
            add('Distance' if spec.get('offset') else 'Touch', faces)
        nx_member(network, 'Solve', 'Network.Solve')()
    finally:
        end()
def nx_guard(label, action):
    """Keep the exact public member name without leaking an NX exception path."""
    try:
        return action()
    except Exception:
        raise RuntimeError('NX call failed: ' + label) from None


def sheetmetal_builder(part, factory, configure):
    """Shared lifecycle for confirmed factories; configuration must be verified separately.

    Deliberately not dispatched by apply_op until the feature-specific setters
    are confirmed. Each configure callback must guard its own NX calls.
    """
    prefix = 'workPart.Features.SheetmetalManager'
    manager = nx_guard(prefix, lambda: part.Features.SheetmetalManager)
    builder = nx_guard(prefix + '.' + factory + '(None)', lambda: getattr(manager, factory)(None))
    try:
        configure(builder)
        return nx_guard(factory + '.Commit()', lambda: builder.Commit())
    finally:
        nx_guard(factory + '.Destroy()', lambda: builder.Destroy())
def nx_call(name, call):
    """Name the precise public API call when a binding is unavailable."""
    try:
        return call()
    except Exception as exc:
        raise RuntimeError(name + ' failed: ' + type(exc).__name__) from None


def measured_volume(part):
    bodies = nx_call('part.Bodies', lambda: list(part.Bodies))
    units = [nx_call('part.UnitCollection.FindObject(' + n + ')',
                     lambda: part.UnitCollection.FindObject(n))
             for n in ('SquareMilliMeter', 'CubicMilliMeter', 'Kilogram', 'MilliMeter')]
    measure = nx_call('part.MeasureManager.NewMassProperties',
                      lambda: part.MeasureManager.NewMassProperties(units, 0.99, bodies))
    try:
        return nx_call('measure.Volume', lambda: measure.Volume)
    finally:
        nx_call('measure.Dispose', lambda: measure.Dispose())


def subtract_builder(part, nx, builder):
    # NXOpen.GeometricUtilities.BooleanOperation is shared by ExtrudeBuilder and RevolveBuilder.
    operation = nx_call('builder.BooleanOperation', lambda: builder.BooleanOperation)
    nx_call('builder.BooleanOperation.Type = Subtract',
            lambda: setattr(operation, 'Type', nx.GeometricUtilities.BooleanOperation.BooleanType.Subtract))
    nx_call('builder.BooleanOperation.SetTargetBodies', lambda: operation.SetTargetBodies(list(part.Bodies)))


def apply_op(part, nx, uf, op, state):
    kind = op['type']
    if kind == 'sketch':
        sketch = make_sketch(part, nx, op)
        state['sketches'][op.get('name', 'last')] = state['sketches']['last'] = sketch
    elif kind == 'app_specific' and op['op'] == 'parameter':
        params = op['params']
        guarded_call('Expressions.CreateExpression', lambda: part.Expressions.CreateExpression(
            'Number', params['name'] + '=' + str(params['value'])))
    elif kind == 'app_specific' and op['op'] == 'sketch3d':
        # NX spatial wire paths are model curves, collected into the sweep guide section.
        params = op['params']
        curves = [part.Curves.CreateLine(p3(nx, e['a']), p3(nx, e['b']))
                  for e in params['entities']]
        state['sketches'][params['name']] = dict(curves=curves, origin=params['entities'][0]['a'])
    elif kind == 'app_specific' and op['op'] == 'appearance':
        # Guarded by run(): display members and palette indices need a real NX run.
        params = op['params']
        bodies = list(part.Bodies)
        targets = bodies if params['target'] == 'part' else [find_face(uf, bodies[0], params['target']['face'])]
        colour = {'red': 186, 'blue': 211}[params['color']]
        modification = nx.Session.GetSession().DisplayManager.NewDisplayModification()
        try:
            modification.ApplyToAllFaces = params['target'] == 'part'
            modification.NewColor = colour
            modification.Apply(targets)
        finally:
            modification.Dispose()
        if not targets or any(target.Color != colour for target in targets):
            raise RuntimeError('appearance verification failed')
    elif kind == 'extrude':
        sketch = state['sketches']['last']
        builder = part.Features.CreateExtrudeBuilder(None)
        try:
            builder.Section = make_section(part, nx, sketch)
            builder.Direction = make_direction(part, nx, [v * (-1 if op.get('direction') == '-' else 1) for v in UNIT[sketch['normal']]], sketch['origin'])
            builder.Limits.StartExtend.Value.RightHandSide = '0'
            guarded_call('ExtrudeBuilder.Limits.EndExtend.Value.RightHandSide', lambda: setattr(
                builder.Limits.EndExtend.Value, 'RightHandSide', str(op.get('distance_expression', op['distance']))))
            if op['op'] == 'cut':
                subtract_builder(part, nx, builder)
            builder.CommitFeature()
        finally:
            builder.Destroy()
    elif kind == 'revolve':
        sketch = state['sketches']['last']
        builder = part.Features.CreateRevolveBuilder(None)
        try:
            builder.Section = make_section(part, nx, sketch)
            origin = p3(nx, (0, 0, 0))
            builder.Axis = part.Axes.CreateAxis(part.Points.CreatePoint(origin), make_direction(part, nx, UNIT['Z']),
                                                nx.SmartObject.UpdateOption.WithinModeling)
            builder.Limits.StartExtend.Value.RightHandSide = '0'
            builder.Limits.EndExtend.Value.RightHandSide = str(op['angle'])
            if op['op'] == 'cut':
                subtract_builder(part, nx, builder)
            builder.CommitFeature()
        finally:
            builder.Destroy()
    elif kind == 'sweep':
        builder = part.Features.CreateSweepAlongGuideBuilder(None)
        try:
            builder.Section = make_section(part, nx, state['sketches'][op['profile']])
            builder.Guide = make_section(part, nx, state['sketches'][op['path']])
            builder.CommitFeature()
        finally:
            builder.Destroy()
    elif kind == 'loft':
        builder = part.Features.CreateThroughCurvesBuilder(None)
        try:
            for name in op['profiles']:
                builder.SectionsList.Append(make_section(part, nx, state['sketches'][name]))
            builder.CommitFeature()
        finally:
            builder.Destroy()
    elif kind in ('fillet', 'chamfer'):
        if kind == 'chamfer' and op['mode'] == 'two_distances':
            raise RuntimeError('two-distance chamfer unavailable: unconfirmed NXOpen.Features.ChamferBuilder.ChamferOption.AsymmetricOffsets')
        body = list(part.Bodies)[0]
        selectors = op['edges'] if kind == 'fillet' else [op['edge']]
        edges = [find_edge(part, nx, body, s['edge']) for s in selectors]
        collector = rule_collector(part, part.ScRuleFactory.CreateRuleEdgeDumb(edges))
        if kind == 'fillet':
            builder = nx_call('FeatureCollection.CreateEdgeBlendBuilder', lambda: part.Features.CreateEdgeBlendBuilder(None))
            try:
                nx_call('EdgeBlendBuilder.AddChainset', lambda: builder.AddChainset(collector, str(op['r'])))
                feature = nx_call('EdgeBlendBuilder.CommitFeature', builder.CommitFeature)
                if op.get('suppressed_in_tree'):
                    guarded_call('NXOpen.Features.Feature.Suppress()', lambda: feature.Suppress())
            finally:
                nx_call('EdgeBlendBuilder.Destroy', builder.Destroy)
        else:
            builder = part.Features.CreateChamferBuilder(None)
            try:
                options = nx.Features.ChamferBuilder.ChamferOption
                builder.Option = options.SymmetricOffsets
                builder.FirstOffset = str(op['d1'])
                if op['mode'] == 'two_distances':
                    builder.SecondOffset = str(op['d2'])
                builder.SmartCollector = collector
                feature = builder.CommitFeature()
                if op.get('suppressed_in_tree'):
                    guarded_call('NXOpen.Features.Feature.Suppress()', lambda: feature.Suppress())
            finally:
                builder.Destroy()
    elif kind == 'hole':
        hole_feature(part, nx, uf, op)
    elif kind == 'shell':
        body = list(part.Bodies)[0]
        faces = [find_face(uf, body, s['face']) for s in op['remove_faces']]
        builder = part.Features.CreateShellBuilder(None)
        try:
            builder.RemovedFacesCollector = rule_collector(part, part.ScRuleFactory.CreateRuleFaceDumb(faces))
            builder.DefaultThickness.RightHandSide = str(op['thickness'])
            builder.CommitFeature()
        finally:
            builder.Destroy()
    else:
        raise RuntimeError('unsupported operation')


def save_and_export(session, nx, out, part, ident):
    # Only neutral attributes are set. NX's internal saved-by history cannot
    # reliably be reset through NX Open: the byte scan is authoritative.
    part.SetUserAttribute('Author', -1, '', nx.Update.Option.Now)
    part.SetUserAttribute('Company', -1, '', nx.Update.Option.Now)
    native = out / (ident + '.prt')
    if str(native) in SAVED or native.exists():
        raise RuntimeError(native.name + ' was already saved in this run; not saved again')
    status = part.SaveAs(str(native))
    SAVED.add(str(native))
    status.Dispose()
    step = session.DexManager.CreateStepCreator()
    try:
        step.ExportAs = nx.StepCreator.ExportAsOption.Ap214
        step.InputFile = str(native)
        step.OutputFile = str(out / (ident + '.stp'))
        step.FileSaveFlag = False
        step.Commit()
    finally:
        step.Destroy()


def verify_part(row, volume, bbox, body_count):
    """Fail closed on measured geometry; expectations are never measurement substitutes."""
    expect = row['expect']
    def check(actual, wanted, label):
        if wanted is not None and (not math.isfinite(actual) or abs(actual - wanted) > 1e-4 * max(1, abs(wanted))):
            raise RuntimeError('read-back mismatch: ' + label)
    # Part recipes here describe one solid unless explicitly specified otherwise.
    check(body_count, expect.get('bodies', 1), 'body count')
    if expect.get('volume') is not None:
        check(volume, expect['volume'], 'volume')
    if len(bbox) != 6 or any(not math.isfinite(v) for v in bbox) or any(bbox[i] >= bbox[i+3] for i in range(3)):
        raise RuntimeError('read-back mismatch: bounding box')
    if expect.get('bbox'):
        for actual, wanted in zip(bbox, expect['bbox'][0] + expect['bbox'][1]):
            check(actual, wanted, 'bounding box')
    if expect.get('size'):
        for i, wanted in enumerate(expect['size']):
            check(bbox[i+3] - bbox[i], wanted, 'size')


def build_part(session, nx, out, row):
    from NXOpen import UF
    uf = UF.UFSession.GetUFSession()
    part = session.Parts.NewDisplay(row['id'], nx.Part.Units.Millimeters)
    try:
        APPROXIMATE.discard('face-vertex-fallback')
        state = dict(sketches={})
        for op in row['ops']:
            budget_step('feature ' + str(op['type']))
            cutting = op['type'] == 'hole' or op['type'] in ('extrude', 'revolve') and op.get('op') == 'cut'
            before = measured_volume(part) if cutting else None
            apply_op(part, nx, uf, op, state)
            if cutting:
                after = measured_volume(part)
                if not (math.isfinite(before) and math.isfinite(after) and after < before):
                    raise RuntimeError('step ' + op.get('name', op['type']) + ': cut removed no material')
        budget_step('before the save')
        save_and_export(session, nx, out, part, row['id'])
        budget_step('after the save and STEP export')
        # Measure actual solid bodies, never substitute recipe expectations.
        bodies = list(part.Bodies)
        volume = measured_volume(part)
        readings = [read_bounding_box(uf, body) for body in bodies]
        boxes = [box for box, approximate in readings]
        if any(approximate for box, approximate in readings) or 'face-vertex-fallback' in APPROXIMATE:
            APPROXIMATE.add(row['id'])
        bbox = [min(b[i] for b in boxes) for i in range(3)] + [max(b[i] for b in boxes) for i in range(3, 6)]
        verify_part(row, volume, bbox, len(bodies))
        MEASURED[row['id']] = (volume, bbox)
        return volume, bbox
    finally:
        part.Close(nx.BasePart.CloseWholeTree.FalseValue, nx.BasePart.CloseModified.CloseModified, None)


def rotation(rotate):
    """3x3 rotation matrix (rows), counter-clockwise by deg about the world axis, Rodrigues."""
    if not rotate:
        return [[1.0, 0.0, 0.0], [0.0, 1.0, 0.0], [0.0, 0.0, 1.0]]
    x, y, z = rotate['axis']
    n = math.sqrt(x*x + y*y + z*z)
    x, y, z = x/n, y/n, z/n
    c, s = math.cos(math.radians(rotate['deg'])), math.sin(math.radians(rotate['deg']))
    t = 1 - c
    m = [[t*x*x + c, t*x*y - s*z, t*x*z + s*y],
         [t*x*y + s*z, t*y*y + c, t*y*z - s*x],
         [t*x*z - s*y, t*y*z + s*x, t*z*z + c]]
    return [[round(v, 12) + 0.0 for v in r] for r in m]


def build_assembly(session, nx, out, row):
    names = {}
    opened = []
    def make(ident, ops):
        for op in ops:
            budget_step('component ' + str(sorted(set(op) - {'type'})[:1]))
            if 'subassembly' in op:
                sub = op['subassembly']
                names[sub['file']] = row['id'] + '-' + sub['file']
                MEASURED[names[sub['file']]] = make(names[sub['file']], sub['ops'])
        part = session.Parts.NewDisplay(ident, nx.Part.Units.Millimeters)
        try:
            volume, lows, highs = 0.0, [], []
            components = {}
            for op in ops:
                if 'component' in op:
                    component = components[op['component']][0]
                    if 'visible' in op:
                        if op['visible']:
                            guarded_call('NXOpen.DisplayableObject.Unblank()', lambda: component.Unblank())
                        else:
                            guarded_call('NXOpen.DisplayableObject.Blank()', lambda: component.Blank())
                    continue
                ins = op.get('insert')
                if not ins:
                    continue
                at = [70, 0, 0] if ins['at'] == 'off_to_side_default' else [0, 0, 0] if ins['at'] == 'default' else ins['at']
                recipe = ins['recipe']
                key = names.get(recipe, row['id'] + '-component-' + recipe)
                if key not in MEASURED:
                    # Run in parts: the part this assembly places was built in another part. Build it here too, so this part's
                    # zip is complete on its own. (It has no row of its own here; its files ride in the zip.)
                    if str(out / (key + '.prt')) in SAVED:
                        # Built and saved earlier in this run, but its own check failed (so it was never measured): building it
                        # again would only save over its file. The assembly fails with the component's failure instead.
                        raise RuntimeError('component ' + key + ' failed earlier in this run; not built again')
                    needed = BY_ID.get(recipe)
                    if needed is None:
                        raise RuntimeError('component missing')
                    needed = dict(needed, id=key)
                    (build_assembly if recipe[0] == 'A' else build_part)(session, nx, out, needed)
                target = os.path.normcase(os.path.abspath(str(out / (key + '.prt'))))
                base = next((loaded for loaded in session.Parts
                             if os.path.normcase(os.path.abspath(loaded.FullPath)) == target), None)
                if base is None:
                    base, load = session.Parts.OpenBase(str(out / (key + '.prt')))
                    load.Dispose()
                if base not in opened:
                    opened.append(base)
                r = rotation(ins.get('rotate'))
                matrix = nx.Matrix3x3()
                # Orientation rows are the component's own X, Y, Z axes written in world coordinates (columns of r).
                matrix.Xx, matrix.Xy, matrix.Xz = r[0][0], r[1][0], r[2][0]
                matrix.Yx, matrix.Yy, matrix.Yz = r[0][1], r[1][1], r[2][1]
                matrix.Zx, matrix.Zy, matrix.Zz = r[0][2], r[1][2], r[2][2]
                component, load = part.ComponentAssembly.AddComponent(base, 'Entire Part', ins.get('name', key), p3(nx, at), matrix, -1)
                load.Dispose()
                components[ins.get('name', recipe)] = (component, base, ins.get('grounded', False), at)
                if key in APPROXIMATE:
                    APPROXIMATE.add(ident)
                vol, box = MEASURED[key]
                volume += vol
                corners = [[box[0 if i == 0 else 3], box[1 if j == 0 else 4], box[2 if k == 0 else 5]] for i in (0, 1) for j in (0, 1) for k in (0, 1)]
                world = [[sum(r[a][b] * c[b] for b in range(3)) + at[a] for a in range(3)] for c in corners]
                lows.append([min(w[a] for w in world) for a in range(3)])
                highs.append([max(w[a] for w in world) for a in range(3)])
            from NXOpen import UF
            for op in ops:
                if 'constraint' in op:
                    assembly_constraint(part, nx, UF.UFSession.GetUFSession(), components, op['constraint'])
            if any('constraint' in op for op in ops):
                lows, highs = [], []
                for component, base, grounded, at in components.values():
                    origin, matrix = nx_member(component, 'GetPosition', 'Component.GetPosition')()
                    r = [[matrix.Xx, matrix.Yx, matrix.Zx], [matrix.Xy, matrix.Yy, matrix.Zy], [matrix.Xz, matrix.Yz, matrix.Zz]]
                    at = [origin.X, origin.Y, origin.Z]
                    boxes = [read_bounding_box(UF.UFSession.GetUFSession(), body)[0] for body in base.Bodies]
                    for box in boxes:
                        corners = [[box[i],box[j],box[k]] for i in (0,3) for j in (1,4) for k in (2,5)]
                        world = [[sum(r[a][b]*c[b] for b in range(3))+at[a] for a in range(3)] for c in corners]
                        lows.append([min(w[a] for w in world) for a in range(3)])
                        highs.append([max(w[a] for w in world) for a in range(3)])
            save_and_export(session, nx, out, part, ident)
            # Volume is the sum of the measured component volumes; the box is the corners of each measured component box,
            # moved by its placement (exact for the 90-degree turns the recipes use).
            return volume, [min(l[i] for l in lows) for i in range(3)] + [max(h[i] for h in highs) for i in range(3)]
        finally:
            part.Close(nx.BasePart.CloseWholeTree.FalseValue, nx.BasePart.CloseModified.CloseModified, None)
    result = make(row['id'], row['ops'])
    MEASURED[row['id']] = result
    for base in opened:
        base.Close(nx.BasePart.CloseWholeTree.FalseValue, nx.BasePart.CloseModified.UseResponses, None)
    return result


def sweep(out, ident, held):
    """Preserve leaking originals outside the shareable folder. Never delete."""
    kinds_seen = set()
    for path in list(out.iterdir()):
        if not path.is_file():
            continue
        try:
            kinds, unread = privacy_scan_file(path, ident)
            if unread:
                kinds.add('unread')
        except Exception:
            kinds = {'unread'}
        if kinds:
            private = out.with_name(out.name + '-private')
            private.mkdir(exist_ok=True)
            # No overwrite even if an exporter rewrites a previously held file.
            target = private / path.name
            while target.exists():
                target = target.with_name(target.name + '-held')
            path.rename(target)
            held.add(path.name)
            kinds_seen.update(kinds)
    return kinds_seen


def preflight_nx(session, nx):
    """One check before design 1: NX can make a part. NX Open's Parts.NewDisplay makes a part without any template file, so there
    is no template to look for; what can be missing is a licence for the Modeling application. The message carries no detail
    from NX (it can hold a path)."""
    try:
        probe = session.Parts.NewDisplay('FixtureBuilderProbe', nx.Part.Units.Millimeters)
    except Exception:
        return ('NX could not make a new part, so no design can be built. Check that this NX has a licence for the Modeling '
                'application (Help > Licensing in NX shows the licences in use; ask whoever installed NX if Modeling is not '
                'listed), then run the journal again. Nothing was started.')
    try:
        probe.Close(nx.BasePart.CloseWholeTree.FalseValue, nx.BasePart.CloseModified.CloseModified, None)
    except Exception:
        pass
    return ''


def failure_detail(exc, ident):
    """What a volunteer's run needs to tell us: NX's exception type and message, and the builder step it came from
    (function name and that line of this journal). No file paths: frames name functions, the message is scrubbed."""
    import traceback
    own = failure_detail.__code__.co_filename   # only this journal's own lines are quoted, never NX's or anyone else's
    frames = [f for f in traceback.extract_tb(exc.__traceback__) if f.filename == own]
    where = ''
    if frames:
        last = frames[-1]
        where = ' (at %s: %s)' % (last.name, (last.line or '').strip()[:160])
    text = re.sub(r'\S*[\\/]\S*', '<path>', str(exc))   # any path, and the file name in it, goes
    code = getattr(exc, 'ErrorCode', None)
    message = privacy_scrub_text('%s%s: %s' % (type(exc).__name__, ' %s' % code if code is not None else '', text), ident)
    return (message[:300] + where)[:480]


def run(session=None, parent=None, ident=None):
    import NXOpen as nx
    import NXOpen.GeometricUtilities
    import NXOpen.Features
    import NXOpen.Positioning
    import NXOpen.UF
    session = session or nx.Session.GetSession()
    ident = ident or privacy_identity()
    designs = DESIGNS
    request = ho_part_request(globals().get('__file__'), injected=globals().get('PART'), constant=RUN_PART)
    designs, part_no, part_count = ho_select_part(designs, request, ho_part_size(injected=globals().get('PART_SIZE')),
                                                  lambda d: not d.get('not_scripted'))
    LAST_RUN.clear()
    LAST_RUN.update(archive=None, part=part_no, count=part_count)
    parent = Path(parent or os.environ.get('FIXTURE_OUTPUT') or privacy_default_parent(ident, Path('/var/tmp/FixtureOut')))
    if ident.get('home') and (parent.resolve() == Path(ident['home']).resolve() or Path(ident['home']).resolve() in parent.resolve().parents):
        raise PrivacyRefusal('Choose an output parent outside your home folder')
    privacy_check_output(parent, ident, Path('/var/tmp/FixtureOut'))
    ho_preflight([lambda: preflight_nx(session, nx)])
    parent.mkdir(parents=True, exist_ok=True)
    out = new_output_folder(parent, ho_part_suffix(part_no, part_count))
    ho_preflight([lambda: ho_output_probe(out, 'Set FIXTURE_OUTPUT to another folder.')])
    rows, held = [], set()
    MEASURED.clear()
    SAVED.clear()
    APPROXIMATE.clear()
    UF_DIAGNOSTIC.clear()
    release = 'unknown'
    for name in ('UGII_VERSION', 'UGII_FULL_VERSION'):
        try:
            value = str(session.GetEnvironmentVariableValue(name) or '').strip()
        except Exception:
            value = ''
        # Release is data, never a release gate; no paths or personal strings retained. NX writes it as "2506", "NX 2506" or "v2506".
        value = privacy_scrub_text(value, ident)
        if re.fullmatch(r'(?:NX\s*|[vV])?\d[\d. -]*', value):
            release = value.lstrip('vV')
            break
    try:
        for design in designs:
            row = dict(id=design['id'], status='not_scripted', volume=None, bbox=None, error=design.get('not_scripted', ''))
            ho_stamp_row(row, part_no, part_count)
            rows.append(row)
            if row['error']:
                continue
            budget_start()
            try:
                if design['id'] in MEASURED:   # already built as a component of an assembly in this part
                    row['volume'], row['bbox'] = MEASURED[design['id']]
                else:
                    row['volume'], row['bbox'] = (build_assembly if design['id'][0] == 'A' else build_part)(session, nx, out, design)
                row['status'] = 'ok'
                if design['id'] in APPROXIMATE:
                    row.update(status='approximate', error='bounding box approximate: edge vertices only')
            except BudgetExceeded as exc:
                budget_row(row, exc)
            except Exception as exc:
                row.update(status='failed', error='NX operation failed: ' + failure_detail(exc, ident))
            finally:
                if design['id'] in APPROXIMATE and row['status'] != 'approximate':
                    row['error'] += '; bounding box approximate: edge vertices only'
                budget_stop()
    finally:
        kinds = sweep(out, ident, held)
        for row in rows:
            if any(name.startswith(row['id'] + '.') for name in held):
                row.update(status='failed', error='privacy hold')
        (out/'results.json').write_text(json.dumps(rows, indent=2)+'\n', encoding='utf-8')
        (out/'FixtureBuilder.log').write_text('NX release: '+release+'\nPrivacy fields: '+', '.join(sorted(kinds))+'\n'
                                              + ('UF read-back members: ' + UF_DIAGNOSTIC[0] + '\n' if UF_DIAGNOSTIC else '')
                                              + (ho_part_label(part_no, part_count) + '\n' if part_no else ''), encoding='utf-8')
        sweep(out, ident, held)
    # Only scanned files enter the archive; archive lives beside the run folder.
    archive = out.with_name(out.name + '-NX-' + release.replace(' ', '-') + '.zip')
    with zipfile.ZipFile(archive, 'x', zipfile.ZIP_DEFLATED) as z:
        for path in sorted(out.iterdir()):
            if path.is_file():
                z.write(path, path.name)
    LAST_RUN['archive'] = archive
    try:
        kinds, unread = privacy_scan_file(archive, ident)
    except Exception:
        kinds, unread = {'unread'}, 1
    if kinds or unread:
        private = out.with_name(out.name+'-private')
        private.mkdir(exist_ok=True)
        archive.rename(private/archive.name)
        LAST_RUN['archive'] = None
    return out, rows


def finish(session, nx, rows):
    """A person is running the journal: copy the checked zip to the Desktop, show it, and end with the attach line. The text goes
    to NX's Information window (and a message box); the log files never get the Desktop path."""
    attach, note = None, 'a privacy check held it back, so there is no zip to send; the run folder stays private'
    if LAST_RUN.get('archive'):
        attach, note = ho_hand_off(LAST_RUN['archive'])
    if attach is None:
        text = ho_finish_message(rows, 'nothing to attach: ' + note, LAST_RUN.get('part', 0), LAST_RUN.get('count', 1), '', 'FixtureBuilder.log')
    else:
        text = ho_finish_message(rows, attach, LAST_RUN.get('part', 0), LAST_RUN.get('count', 1), note, 'FixtureBuilder.log')
    try:
        window = session.ListingWindow
        window.Open()
        for line in text.splitlines():
            window.WriteLine(line)
    except Exception:
        pass
    try:
        nx.UI.GetUI().NXMessageBox.Show('Fixture Builder', nx.NXMessageBox.DialogType.Information, text)
    except Exception:
        pass
    return text


def main():
    # Journals execute inside NX; NX has no additional start/finish dialogs here.
    # FIXTURE_UNATTENDED=1 is accepted for the same unattended workflow as peers.
    try:
        import NXOpen as nx
        result = run()
        if os.environ.get('FIXTURE_UNATTENDED', '').strip() != '1':
            finish(nx.Session.GetSession(), nx, result[1])
        return result
    except PreflightStop as exc:
        # One clear message, once: what to change. Nothing else was started.
        try:
            import NXOpen as nx
            nx.UI.GetUI().NXMessageBox.Show('Fixture Builder', nx.NXMessageBox.DialogType.Error, str(exc))
        except Exception:
            pass
        raise PreflightStop(str(exc)) from None
    except BaseException:
        raise RuntimeError('NX journal stopped; keep the run folder private') from None


if __name__ == '__main__':
    main()
