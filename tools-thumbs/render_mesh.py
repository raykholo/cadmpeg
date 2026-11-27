# CC0-1.0. Flat-shaded isometric render of OUTDIR/<id>.mesh.json to OUTDIR/<id>.png (1200x750, light grey background, blue body).
# Needs numpy and Pillow. Usage: render_mesh.py DIR [ID ...]
import json, math, os, sys
from PIL import Image
W, H, SS = 1200, 750, 2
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
    """Per-pixel z-buffer: numpy barycentric fill per triangle, flat shading by face normal, 2x supersampled."""
    import numpy as np
    proj = [[(dot(p, RIGHT), dot(p, UP), dot(p, TOV)) for p in t] for t in tris]
    xs = [p[0] for t in proj for p in t]; ys = [p[1] for t in proj for p in t]
    cx, cy = (min(xs) + max(xs)) / 2, (min(ys) + max(ys)) / 2
    s = min(0.8 * H / max(max(ys) - min(ys), 1e-9), 0.8 * W / max(max(xs) - min(xs), 1e-9)) * SS
    w, h = W * SS, H * SS
    img = np.empty((h, w, 3), np.float32); img[:] = BG
    zb = np.full((h, w), -np.inf, np.float32)
    for t, q in zip(tris, proj):
        n = norm(cross(tuple(t[1][i] - t[0][i] for i in range(3)), tuple(t[2][i] - t[0][i] for i in range(3))))
        if dot(n, TOV) < 0: n = tuple(-a for a in n)   # two-sided: a flipped triangle is shaded as the face we see
        col = np.array([c * shade(n) for c in BASE], np.float32)
        px = [((p[0] - cx) * s + w / 2, h / 2 - (p[1] - cy) * s, p[2]) for p in q]
        x0, x1 = int(max(0, math.floor(min(p[0] for p in px) - 0.5))), int(min(w - 1, math.ceil(max(p[0] for p in px) + 0.5)))
        y0, y1 = int(max(0, math.floor(min(p[1] for p in px) - 0.5))), int(min(h - 1, math.ceil(max(p[1] for p in px) + 0.5)))
        if x1 < x0 or y1 < y0: continue
        (ax, ay, az), (bx, by, bz), (cx2, cy2, cz) = px
        den = (by - cy2) * (ax - cx2) + (cx2 - bx) * (ay - cy2)
        if abs(den) < 1e-12: continue
        gx, gy = np.meshgrid(np.arange(x0, x1 + 1) + 0.5, np.arange(y0, y1 + 1) + 0.5)
        l1 = ((by - cy2) * (gx - cx2) + (cx2 - bx) * (gy - cy2)) / den
        l2 = ((cy2 - ay) * (gx - cx2) + (ax - cx2) * (gy - cy2)) / den
        l3 = 1 - l1 - l2
        eps = -1e-4
        inside = (l1 >= eps) & (l2 >= eps) & (l3 >= eps)
        if not inside.any(): continue
        z = l1 * az + l2 * bz + l3 * cz
        sub = zb[y0:y1 + 1, x0:x1 + 1]
        m = inside & (z > sub)
        sub[m] = z[m]
        img[y0:y1 + 1, x0:x1 + 1][m] = col
    out = Image.fromarray(np.clip(img + 0.5, 0, 255).astype('uint8'), 'RGB')
    out.resize((W, H), Image.LANCZOS).save(dst, optimize=True)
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
