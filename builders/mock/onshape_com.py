"""Recording stand-in for the Onshape REST API used by the Onshape Fixture Builder.

It answers document, Part Studio, feature and FeatureScript calls with the shapes the runtime reads. Selector
evaluations return one match per selector, and a face's plane from the selector itself. Measurements return
the design's answer key: coverage certifies dispatch, not geometry.
"""
import math
import re


def fs(value):
    if isinstance(value, dict):
        return {"btType": "com.belmonttech.serialize.fsvalue.BTFSValueMap", "value": [
            {"btType": "BTFSValueMapEntry-2077", "key": fs(k), "value": fs(v)} for k, v in value.items()]}
    if isinstance(value, (list, tuple)):
        return {"btType": "com.belmonttech.serialize.fsvalue.BTFSValueArray", "value": [fs(v) for v in value]}
    if isinstance(value, str):
        return {"btType": "com.belmonttech.serialize.fsvalue.BTFSValueString", "value": value}
    if isinstance(value, bool):
        return {"btType": "com.belmonttech.serialize.fsvalue.BTFSValueBoolean", "value": value}
    if value is None:
        return {"btType": "com.belmonttech.serialize.fsvalue.BTFSValueUndefined"}
    return {"btType": "com.belmonttech.serialize.fsvalue.BTFSValueNumber", "value": value}


VEC = r"vector\(([-0-9.e+]+), ([-0-9.e+]+), ([-0-9.e+]+)\)"


def perpendicular(n):
    a = (1.0, 0.0, 0.0) if abs(n[0]) < 0.9 else (0.0, 1.0, 0.0)
    x = (n[1] * a[2] - n[2] * a[1], n[2] * a[0] - n[0] * a[2], n[0] * a[1] - n[1] * a[0])
    length = sum(c * c for c in x) ** 0.5
    return [c / length for c in x]


class Application:
    def __init__(self, design=None):
        self.design = design or {}
        self.calls = 0
        self.log = []
        self.ids = 0
        self.holes = [op for op in self.design.get("ops", []) if op.get("type") == "hole"]
        # Normals of the planes a selector or feature named: the Top and Front ids the runtime hard-codes, then
        # whatever a plane selector or a construction plane returned.
        self.plane_normals = {"JDC": (0.0, 0.0, 1.0), "JCC": (0.0, -1.0, 0.0)}
        self.plane_names = {"Top": (0.0, 0.0, 1.0), "Front": (0.0, -1.0, 0.0), "Right": (1.0, 0.0, 0.0)}
        self.cplanes = {}
        self.probes = 0
        self.thicken = None  # a posted Sheet metal model THICKEN: {"id", "down", "t"}; the default side is below the sketch
        self.feature_types = {}  # feature id -> feature type
        self.bodies = 1  # solid bodies in the Part Studio; a Split Solid adds one
        self.id_planes = {}  # id of a face or construction plane -> its plane, as evPlane reports it
        self.sketches = {}  # feature id of a sketch -> {"plane": plane or None, "entities": [...]}

    def next_id(self, prefix):
        self.ids += 1
        return "%s%d" % (prefix, self.ids)

    def call(self, method, path, query=None, body=None):
        self.calls += 1
        self.log.append((method, path))
        if path.startswith("/documents/") and method == "GET":
            return 200, {"id": path.rsplit("/", 1)[1], "public": False, "defaultWorkspace": {"id": "w" * 24}}
        if path == "/documents" and method == "POST":
            return 200, {"id": "d" * 24, "public": False, "defaultWorkspace": {"id": "w" * 24}, "defaultElementId": "e" * 24}
        if re.fullmatch(r"/partstudios/d/\w+/w/\w+", path):
            return 200, {"id": self.next_id("E")}
        if "/features/featureid/" in path and method == "DELETE":
            if self.thicken and path.endswith("/" + self.thicken["id"]):
                self.thicken = None
            return 200, {"featureState": {"featureStatus": "OK"}}
        if path.endswith("/features") and method == "POST":
            feat = dict(body["feature"], featureId=self.next_id("F"))
            if feat.get("featureType") == "cPlane":
                self.record_cplane(feat)
            if feat.get("featureType") == "newSketch":
                ids = feat["parameters"][0]["queries"][0].get("deterministicIds") or [None]
                self.sketches[feat["featureId"]] = {"plane": self.id_planes.get(ids[0]), "entities": feat["entities"]}
            if feat.get("featureType") == "sheetMetalStart":
                q = {x["parameterId"]: x for x in feat["parameters"]}
                if q["process"]["value"] == "THICKEN":
                    self.thicken = {"id": feat["featureId"], "down": not q["oppositeDirection"]["value"],
                                    "t": float(q["thickness"]["expression"].split()[0])}
            self.feature_types[feat["featureId"]] = feat.get("featureType")
            if feat.get("featureType") == "splitPart":
                p = {x["parameterId"]: x for x in feat["parameters"]}
                if p["splitType"]["value"] == "PART" and "keepBothSides" not in p:
                    self.bodies += 1
            return 200, {"feature": feat, "featureState": {"featureStatus": self.status(feat)}}
        if path.endswith("/featurescript"):
            return 200, {"result": fs(self.evaluate(body["script"])), "notices": [], "libraryVersion": 0}
        raise AssertionError("unexpected Onshape call %s %s" % (method, path))

    def status(self, feat):
        """The regeneration status of a posted feature; a test overrides it to send INFO, WARNING or ERROR. CONVERT of a
        solid fails: every face of the slab becomes a wall and the walls collide."""
        if feat.get("featureType") == "circularPattern":
            q = {x["parameterId"]: x for x in feat["parameters"]}
            ids = q["instanceFunction"]["featureIds"]
            if any(self.feature_types.get(i) == "hole" for i in ids) and not q.get("fullFeaturePattern", {}).get("value"):
                return "ERROR"  # a hole is made again at each instance ("Reapply features")
        if feat.get("featureType") == "sheetMetalStart":
            if next(x for x in feat["parameters"] if x["parameterId"] == "process")["value"] == "CONVERT":
                return "ERROR"
        return "OK"

    def sketch_point(self, fid, name):
        """World position, in mm, of a sketch point or circle centre, where Onshape puts it: a sketch's origin is the world
        origin projected onto its plane, and the plane's x axis is the sketch x axis. None for a sketch on a default plane."""
        sketch = self.sketches.get(fid)
        if not sketch or not sketch["plane"]:
            return None
        plane = sketch["plane"]
        n = plane["normal"]
        origin = [c * sum(a * b for a, b in zip(plane["origin"], n)) for c in n]
        x = plane["x"]
        y = [n[1] * x[2] - n[2] * x[1], n[2] * x[0] - n[0] * x[2], n[0] * x[1] - n[1] * x[0]]
        entity = next(e for e in sketch["entities"] if e["entityId"] == name)
        g = entity.get("geometry") or {}
        lx, ly = (entity["x"], entity["y"]) if "x" in entity else (g["xCenter"], g["yCenter"])
        return [origin[i] + 1000.0 * (lx * x[i] + ly * y[i]) for i in range(3)]

    def record_cplane(self, feat):
        """The plane a posted offset construction plane makes: its base normal, moved by the offset (flipped when opposite)."""
        p = {x["parameterId"]: x for x in feat["parameters"]}
        base = self.plane_normals[p["entities"]["queries"][0]["deterministicIds"][0]]
        offset = float(p["offset"]["expression"].split()[0]) * (-1 if p["oppositeDirection"]["value"] else 1)
        self.cplanes[feat["featureId"]] = {"origin": [c * offset for c in base], "x": perpendicular(base), "normal": list(base)}

    def evaluate(self, script):
        if "evVolume" in script:
            expect = self.design.get("expect") or {}
            lo, hi = expect.get("bbox") or [[0, 0, 0], [1000, 1000, 1000]]
            free = lambda row: [0.0 if v is None else v for v in row]
            lo, hi = free(lo), free(hi)
            if self.thicken and self.thicken["down"]:
                lo, hi = [lo[0], lo[1], -self.thicken["t"]], [hi[0], hi[1], 0.0]
            return {"volume": expect.get("volume") or 0, "min": lo, "max": hi}
        rows = []
        for block in script.split("\n  ")[1:]:
            if not block.startswith(("{ var ids", "{ const v", "{ const f", "out = append(out, {'ids'")):
                continue
            row = {"ids": [self.next_id("J")]}
            named = re.search(r'makeId\("(\w+)"\)', block)
            if block.startswith("{ const f"):
                row["plane"] = self.cplanes[named[1]]
                self.id_planes[row["ids"][0]] = row["plane"]
            if "qAllModifiableSolidBodies()))" in block:
                row["ids"] = [self.next_id("B") for _ in range(self.bodies)]
            elif named and named[1] in self.plane_names:
                self.plane_normals[row["ids"][0]] = self.plane_names[named[1]]
            sketched = None
            if block.startswith("{ const v"):
                sketched = self.sketch_point(named[1], re.search(r'VERTEX, "(\w+)"', block)[1])
            if sketched is not None:
                row["at"] = sketched
            elif block.startswith("{ const v") and not self.holes:
                # a coil's start point: the centre of the sketch circle
                circle = next(e for o in self.design["ops"] if o["type"] == "sketch" for e in o["entities"] if e["type"] == "circle")
                row["at"] = circle["c"]
            elif block.startswith("{ const v"):
                hole = self.holes[0]
                points = hole["at"] if isinstance(hole["at"][0], list) else [hole["at"]]
                row["at"] = points[len([b for b in rows if "at" in b])]
                if len([b for b in rows if "at" in b]) + 1 == len(points):
                    self.holes.pop(0)
            if "EntityType.FACE), vector" in block and "var area" not in block:
                origin = [float(v) for v in re.search(VEC, block).groups()]
                normal = [float(v) for v in re.findall(r"dot\(n, " + VEC, script[script.index(block):])[0]]
                # A planar face reports an origin on the face away from the world origin, as evPlane does.
                x = perpendicular(normal)
                row["plane"] = {"origin": [origin[i] + 17.0 * x[i] for i in range(3)], "x": x, "normal": normal}
                self.id_planes[row["ids"][0]] = row["plane"]
            if "var area" in block:
                # The reference face of an offset-and-angle chamfer: the mock answers as Onshape would for the recipe's own side.
                self.probes += 1
                row.update(area=1000.0, length=20.0, edges=[self.next_id("J")])
                if self.probes % 2 == 0:
                    op = next(o for o in self.design["ops"] if o.get("mode") == "distance_angle")
                    along = op["d1"] if not op.get("flip") else op["d1"] * math.tan(math.radians(op["angle"]))
                    row["area"] = 1000.0 - 20.0 * along
            rows.append(row)
        return rows


def prepare_design(application, design, directory, module=None):
    """No seeded state: every Onshape design starts from an empty Part Studio."""
    return None
