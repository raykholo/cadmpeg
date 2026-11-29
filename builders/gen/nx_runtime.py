# NX runtime: never log exception strings (NX errors can contain local paths).
def new_output_folder(parent):
    stem = Path(__file__).stem + '-NX-' + BUILDER_VERSION
    for index in range(1, 100000):
        path = Path(parent) / (stem if index == 1 else stem + '-' + str(index))
        try:
            path.mkdir(parents=False)
            return path
        except FileExistsError:
            continue
    raise RuntimeError('No unused run folder')


def build_part(session, nx, out, row):
    part = session.Parts.NewDisplay(row['id'], nx.Part.Units.Millimeters)
    try:
        sketch_op, extrude = row['ops']
        entity = sketch_op['entities'][0]
        z = entity.get('c', [0, 0, 0])[2]
        plane = part.Planes.CreatePlane(nx.Point3d(0, 0, z), nx.Vector3d(0, 0, 1), nx.SmartObject.UpdateOption.WithinModeling)
        sb = part.Sketches.CreateSketchInPlaceBuilder2(None)
        try:
            sb.PlaneReference = plane
            sketch = sb.Commit()
        finally:
            sb.Destroy()
        curves = []
        if entity['type'] == 'rect_center':
            x, y, z = entity['c']
            w, h = entity['w']/2, entity['h']/2
            points = [(x-w,y-h,z), (x+w,y-h,z), (x+w,y+h,z), (x-w,y+h,z)]
            for a, b in zip(points, points[1:] + points[:1]):
                curves.append(part.Curves.CreateLine(nx.Point3d(*a), nx.Point3d(*b)))
        else:
            curves.append(part.Curves.CreateArc(nx.Point3d(*entity['c']), nx.Vector3d(1,0,0), nx.Vector3d(0,1,0), entity['r'], 0, 2*math.pi))
        for curve in curves:
            sketch.AddGeometry(curve, nx.Sketch.InferConstraintsOption.InferNoConstraints)
            sketch.CreateFixedConstraint(curve)
        sketch.Update()
        builder = part.Features.CreateExtrudeBuilder(None)
        try:
            section = part.Sections.CreateSection(0.001, 0.001, 0.05)
            rule = part.ScRuleFactory.CreateRuleCurveDumb(curves)
            section.AddToSection([rule], curves[0], None, None, nx.Point3d(0,0,z), nx.Section.Mode.Create, False)
            builder.Section = section
            builder.Direction = part.Directions.CreateDirection(nx.Point3d(0,0,z), nx.Vector3d(0,0,1), nx.SmartObject.UpdateOption.WithinModeling)
            builder.Limits.StartExtend.Value.RightHandSide = '0'
            builder.Limits.EndExtend.Value.RightHandSide = str(extrude['distance'])
            builder.CommitFeature()
        finally:
            builder.Destroy()
        # Only neutral attributes are set. NX's internal saved-by history cannot
        # reliably be reset through NX Open: the byte scan is authoritative.
        part.SetUserAttribute('Author', -1, '', nx.Update.Option.Now)
        part.SetUserAttribute('Company', -1, '', nx.Update.Option.Now)
        native = out / (row['id'] + '.prt')
        status = part.SaveAs(str(native))
        status.Dispose()
        step = session.DexManager.CreateStepCreator()
        try:
            step.ExportAs = nx.StepCreator.ExportAsOption.Ap214
            step.InputFile = str(native)
            step.OutputFile = str(out / (row['id'] + '.stp'))
            step.FileSaveFlag = False
            step.Commit()
        finally:
            step.Destroy()
        # Measure actual solid bodies, never substitute recipe expectations.
        bodies = list(part.Bodies)
        units = [part.UnitCollection.FindObject(n) for n in ('SquareMilliMeter', 'CubicMilliMeter', 'Kilogram', 'MilliMeter')]
        measure = part.MeasureManager.NewMassProperties(units, 0.99, bodies)
        try:
            volume = measure.Volume
        finally:
            measure.Dispose()
        from NXOpen import UF
        uf = UF.UFSession.GetUFSession()
        boxes = [uf.Modl.AskBoundingBox(body.Tag) for body in bodies]
        bbox = [min(b[i] for b in boxes) for i in range(3)] + [max(b[i] for b in boxes) for i in range(3,6)]
        return volume, bbox
    finally:
        part.Close(nx.BasePart.CloseWholeTree.FalseValue, nx.BasePart.CloseModified.CloseModified, None)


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


def run(session=None, parent=None, ident=None):
    import NXOpen as nx
    session = session or nx.Session.GetSession()
    ident = ident or privacy_identity()
    parent = Path(parent or os.environ.get('FIXTURE_OUTPUT') or privacy_default_parent(ident, Path('/var/tmp/FixtureOut')))
    if ident.get('home') and (parent.resolve() == Path(ident['home']).resolve() or Path(ident['home']).resolve() in parent.resolve().parents):
        raise PrivacyRefusal('Choose an output parent outside your home folder')
    privacy_check_output(parent, ident, Path('/var/tmp/FixtureOut'))
    parent.mkdir(parents=True, exist_ok=True)
    out = new_output_folder(parent)
    rows, held = [], set()
    release = 'unknown'
    try:
        release = session.GetEnvironmentVariableValue('UGII_VERSION') or 'unknown'
    except Exception:
        pass
    # Release is data, never a release gate; no paths or personal strings retained.
    release = privacy_scrub_text(str(release), ident)
    release = release if re.fullmatch(r'(?:NX\s*)?\d[\d. -]*', release) else 'unknown'
    try:
        for design in DESIGNS:
            row = dict(id=design['id'], status='not_scripted', volume=None, bbox=None, error=design.get('not_scripted', ''))
            rows.append(row)
            if row['error']:
                continue
            try:
                row['volume'], row['bbox'] = build_part(session, nx, out, design)
                row['status'] = 'ok'
            except Exception:
                row.update(status='failed', error='NX operation failed')
    finally:
        kinds = sweep(out, ident, held)
        for row in rows:
            if any(name.startswith(row['id'] + '.') for name in held):
                row.update(status='failed', error='privacy hold')
        (out/'results.json').write_text(json.dumps(rows, indent=2)+'\n', encoding='utf-8')
        (out/'FixtureBuilder.log').write_text('NX release: '+release+'\nPrivacy fields: '+', '.join(sorted(kinds))+'\n', encoding='utf-8')
        sweep(out, ident, held)
    # Only scanned files enter the archive; archive lives beside the run folder.
    archive = out.with_name(out.name + '-NX-' + release.replace(' ', '-') + '.zip')
    with zipfile.ZipFile(archive, 'x', zipfile.ZIP_DEFLATED) as z:
        for path in sorted(out.iterdir()):
            if path.is_file():
                z.write(path, path.name)
    try:
        kinds, unread = privacy_scan_file(archive, ident)
    except Exception:
        kinds, unread = {'unread'}, 1
    if kinds or unread:
        private = out.with_name(out.name+'-private')
        private.mkdir(exist_ok=True)
        archive.rename(private/archive.name)
    return out, rows


def main():
    # Journals execute inside NX; NX has no additional start/finish dialogs here.
    # FIXTURE_UNATTENDED=1 is accepted for the same unattended workflow as peers.
    try:
        return run()
    except BaseException:
        raise RuntimeError('NX journal stopped; keep the run folder private') from None


if __name__ == '__main__':
    main()
