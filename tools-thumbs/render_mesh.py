# CC0-1.0. Flat-shaded isometric render of OUTDIR/<id>.mesh.json to OUTDIR/<id>.png (1200x750, light grey background, blue body).
# Pure Python + Pillow, so it runs anywhere. Usage: render_mesh.py DIR [ID ...]
import json, math, os, sys
from PIL import Image, ImageDraw
W, H, SS = 1200, 750, 3
BG, BASE = (244, 246, 248), (110, 143, 194)
CAM = (1.0, -1.0, 1.0)
def norm(v):
    l = math.sqrt(sum(a * a for a in v)); return tuple(a / l for a in v)
def cross(a, b): return (a[1]*b[2]-a[2]*b[1], a[2]*b[0]-a[0]*b[2], a[0]*b[1]-a[1]*b[0])
def dot(a, b): return sum(x * y for x, y in zip(a, b))
TOV = norm(CAM); RIGHT = norm(cross((0, 0, 1), TOV)); UP = cross(TOV, RIGHT)
# Intensity per world axis fitted to the existing recipe renders: top 1.0, -Y side 0.755, +X side 0.59.
C0, WX, WY, WZ = 0.45, 0.14, -0.305, 0.55
def shade(n):
    return max(0.2, min(1.0, C0 + WX * n[0] + WY * n[1] + WZ * n[2]))
def render(tris, dst):
    proj = [[(dot(p, RIGHT), dot(p, UP), dot(p, TOV)) for p in t] for t in tris]
    xs = [p[0] for t in proj for p in t]; ys = [p[1] for t in proj for p in t]
    cx, cy = (min(xs) + max(xs)) / 2, (min(ys) + max(ys)) / 2
    s = min(0.8 * H / max(max(ys) - min(ys), 1e-9), 0.8 * W / max(max(xs) - min(xs), 1e-9)) * SS
    items = []
    for t, q in zip(tris, proj):
        n = norm(cross(tuple(t[1][i] - t[0][i] for i in range(3)), tuple(t[2][i] - t[0][i] for i in range(3))))
        if dot(n, TOV) < 0: n = tuple(-a for a in n)   # two-sided: a flipped triangle is shaded as the face we see
        items.append((sum(p[2] for p in q) / 3, n, q))
    items.sort(key=lambda it: it[0])
    im = Image.new('RGB', (W * SS, H * SS), BG); d = ImageDraw.Draw(im)
    for _, n, q in items:
        k = shade(n)
        col = tuple(int(c * k) for c in BASE)
        pts = [((p[0] - cx) * s + W * SS / 2, H * SS / 2 - (p[1] - cy) * s) for p in q]
        d.polygon(pts, fill=col, outline=col)
    im.resize((W, H), Image.LANCZOS).save(dst, optimize=True)
if __name__ == '__main__':
    out = sys.argv[1]; want = set(sys.argv[2:]); n = 0
    for f in sorted(os.listdir(out)):
        if not f.endswith('.mesh.json'): continue
        i = f[:-10]
        if want and i not in want: continue
        tris = json.load(open(os.path.join(out, f)))['tris']
        tris = [t for t in tris if len(set(map(tuple, t))) == 3]
        if tris: render(tris, os.path.join(out, i + '.png')); n += 1
    print('rendered', n)
