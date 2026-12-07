"""Recording stand-in for the Onshape REST API used by the Onshape Fixture Builder.

It answers document, Part Studio, feature and bodydetails requests with the shapes the runtime reads. Measurements return
the design's answer key: coverage certifies dispatch, not geometry.
"""
import re


class Application:
    def __init__(self, design=None):
        self.design = design or {}
        self.calls = 0
        self.log = []
        self.ids = 0
        self.assembly_definitions = {}
        self.holes = [op for op in self.design.get("ops", []) if op.get("type") == "hole"]

    def next_id(self, prefix):
        self.ids += 1
        return "%s%d" % (prefix, self.ids)

    def call(self, method, path, query=None, body=None):
        self.calls += 1
        self.log.append((method, path))
        if method == "GET" and path.startswith("/assemblies/"):
            eid = path.split("/e/")[1].split("/")[0]
            definition = self.assembly_definitions[eid]
            if path.endswith("/features"):
                return 200, {"features": definition["rootAssembly"].get("features", [])}
            return 200, definition
        if method == "POST" and path.endswith("/versions"):
            return 200, {"id": self.next_id("V")}
        if path.startswith("/documents/") and method == "DELETE":
            return 200, {}
        if path.startswith("/documents/") and method == "GET":
            return 200, {"id": path.rsplit("/", 1)[1], "public": False, "defaultWorkspace": {"id": "w" * 24}}
        if path == "/documents" and method == "POST":
            assert body.get("ownerType", 0) == 0
            self.document_count = getattr(self, "document_count", 0) + 1
            did = "d" * 24 if self.document_count == 1 else self.next_id("D")
            return 200, {"id": did, "public": False, "defaultWorkspace": {"id": "w" * 24}, "defaultElementId": "e" * 24}
        if re.fullmatch(r"/partstudios/d/\w+/w/\w+", path):
            return 200, {"id": self.next_id("E")}
        if path.endswith("/features") and method == "POST":
            assert "BTCurveGeometryInterpolatedSpline'" not in repr(body)
            feat = dict(body["feature"], featureId=self.next_id("F"))
            return 200, {"feature": feat, "featureState": {"featureStatus": "OK"}}
        if method == "GET" and path.endswith("/boundingboxes"):
            measured = self.measure()
            return 200, {prefix + axis: measured[key][i] / 1000.0
                         for prefix, key in (("low", "min"), ("high", "max"))
                         for i, axis in enumerate("XYZ")}
        if method == "GET" and path.endswith("/massproperties"):
            measured = self.measure()
            volume = measured["volume"] / 1e9
            centroid = [(a + b) / 2000 for a, b in zip(measured["min"], measured["max"])]
            return 200, {"bodies": {"-all-": {"volume": [volume, volume, volume], "centroid": centroid}}}
        if method == "GET" and path.endswith("/bodydetails"):
            return 200, {"bodies": [{"id": "solid", "type": "SOLID", "faces": [], "edges": []}]}
        raise AssertionError("unexpected Onshape call %s %s" % (method, path))

    def measure(self):
        expect = self.design.get("expect") or {}
        lo, hi = expect.get("bbox") or [[0, 0, 0], [0, 0, 0]]
        return {"volume": expect.get("volume", 0), "min": lo, "max": hi}


def prepare_design(application, design, directory, module=None):
    """No seeded state: every Onshape design starts from an empty Part Studio."""
    return None
