"""CC0. Render and measure ASCII or binary STL using only the standard library."""
import json
import math
import os
from pathlib import Path
import shlex
import struct
import subprocess
import tempfile

HERE = Path(__file__).resolve().parent


def measure(path):
    data = Path(path).read_bytes()
    if len(data) >= 84 and 84 + 50 * struct.unpack_from('<I', data, 80)[0] == len(data):
        triangles = [struct.unpack_from('<9f', data, i + 12) for i in range(84, len(data), 50)]
    else:
        vertices = []
        for line in data.decode('ascii').splitlines():
            fields = line.split()
            if fields and fields[0] == 'vertex':
                vertices.extend(map(float, fields[1:]))
        if len(vertices) % 9:
            raise ValueError('incomplete STL triangles')
        triangles = [vertices[i:i+9] for i in range(0, len(vertices), 9)]
    if not triangles:
        raise ValueError('empty STL')
    low, high = [math.inf]*3, [-math.inf]*3
    terms = []
    for tri in triangles:
        if not all(math.isfinite(v) for v in tri):
            raise ValueError('nonfinite STL coordinate')
        a,b,c = tri[:3],tri[3:6],tri[6:]
        terms.append((a[0]*(b[1]*c[2]-b[2]*c[1])+a[1]*(b[2]*c[0]-b[0]*c[2])+a[2]*(b[0]*c[1]-b[1]*c[0]))/6)
        for point in (a,b,c):
            for axis in range(3):
                low[axis]=min(low[axis],point[axis]);high[axis]=max(high[axis],point[axis])
    return abs(math.fsum(terms)), [low,high]


def main():
    manifest=json.loads((HERE/'expected.json').read_text())
    if manifest['schema']!=1 or manifest['units']!={'length':'mm','volume':'mm3','angle':'deg'}:
        raise ValueError('unsupported expectation schema or units')
    expected=manifest['files']
    command=shlex.split(os.environ.get('OPENSCAD','openscad'))
    report=[]
    print('id | expected volume | stl volume | rel err | bbox ok | pass')
    files={p.stem:p for p in HERE.glob('*.scad')}
    for did in sorted(set(expected)|set(files)):
        entry=expected.get(did,{})
        cases=[('base',entry)]
        if 'edit' in entry:cases.append(('edit',entry['edit']))
        for case,reference in cases:
            label=did if case=='base' else did+' (edit)'
            row={'id':did,'case':case,'pass':False}
            try:
                if entry['scad']!=files[did].name:
                    raise ValueError('manifest filename differs from source')
                options=[] if case=='base' else ['-D',reference['param']+'='+json.dumps(reference['value'])]
                with tempfile.TemporaryDirectory(prefix='fixture-openscad-') as tmp:
                    target=Path(tmp)/'part.stl'
                    subprocess.run(command+options+['-o',str(target),str(files[did])],check=True,capture_output=True,text=True)
                    volume,bbox=measure(target)
                wanted=reference['volume_mm3']
                err=abs(volume-wanted)/wanted
                refbox=[reference['bbox_mm']['min'],reference['bbox_mm']['max']]
                bbox_ok=all(abs(bbox[i][j]-refbox[i][j])<=1e-3 for i in range(2) for j in range(3))
                tolerance=0.005 if entry['curved'] else 1e-5   # straight-sided: STL coordinate precision (~6 significant digits) on small parts
                row.update(expected_volume=wanted,stl_volume=volume,relative_error=err,bbox=bbox,bbox_ok=bbox_ok,tolerance=tolerance)
                row['pass']=bbox_ok and err<=tolerance
                print(f"{label} | {wanted:.6f} | {volume:.6f} | {err:.6g} | {bbox_ok} | {row['pass']}")
            except (OSError,ValueError,KeyError,subprocess.SubprocessError) as exc:
                row['error']=str(exc)
                if isinstance(exc,subprocess.CalledProcessError):row['stderr']=exc.stderr
                print(f'{label} | error | {exc} | - | False | False')
            report.append(row)
    (HERE/'verify-report.json').write_text(json.dumps(report,indent=2)+'\n')
    return 1 if not report or any(not r['pass'] for r in report) else 0

if __name__=='__main__':
    raise SystemExit(main())
