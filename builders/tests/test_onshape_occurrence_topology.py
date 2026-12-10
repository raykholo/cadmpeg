"""Assembly selectors use source topology, with strict ambiguity and caching."""
from types import SimpleNamespace
from unittest.mock import Mock

from test_onshape_assemblies import runtime


def test_source_geometry_and_cache():
    topology = {'bodies': [{'faces': [
        {'id': 'plane', 'surface': {'type': 'PLANE', 'origin': [0, 0, .01], 'normal': [0, 0, 1]}},
        {'id': 'cylinder', 'surface': {'type': 'CYLINDER', 'origin': [0, 0, 0], 'axis': [0, 0, 1], 'radius': .005}}],
        'edges': [{'id': 'circle', 'curve': {'type': 'CIRCLE', 'origin': [0, 0, .01], 'axis': [0, 0, 1], 'radius': .005}}],
        'vertices': [{'id': 'vertex', 'point': [.005, 0, .01]}]}]}
    builder = SimpleNamespace(did='doc', eid='studio', rest=Mock(return_value=topology))
    run = runtime.AssemblyRun.__new__(runtime.AssemblyRun)
    run.assembly_topology = {}
    for kind, pick, expected in [
        ('face', {'contains': [0, 0, 10], 'normal': '+Z'}, 'plane'),
        ('face', {'contains': [5, 0, 0], 'normal': '+X'}, 'cylinder'),
        ('edge', {'through': [5, 0, 10], 'tangent': 'Y'}, 'circle'),
        ('vertex', [5, 0, 10], 'vertex')]:
        assert run.assembly_resolve(builder, [(kind, pick)]) == [{'ids': [expected]}]
    builder.rest.assert_called_once_with('bodydetails', {'includeGeometricData': True})


def test_query_strings_cannot_enter_occurrence_payloads():
    import pytest
    for kind in ('face', 'edge', 'vertex', 'origin'):
        with pytest.raises(RuntimeError, match='deterministicIds'):
            runtime.connector_feature('pick', kind, ['instance'],
                                      [runtime.query_string('qEverything()')], [0, 0, 0], 0, False)
    with pytest.raises(RuntimeError, match='deterministicIds'):
        runtime.occurrence_parameter('direction', ['instance'], [runtime.query_string('qEverything()')])
