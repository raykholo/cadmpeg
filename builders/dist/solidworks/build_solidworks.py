# Generated from the shared SolidWorks recipe spec. Python 3 + pywin32.
# Full template paths; empty means automatic discovery.
TEMPLATE_PART = ""
TEMPLATE_ASSEMBLY = ""
TEMPLATE_DRAWING = ""

swInputDimValOnCreate = 10
swShowErrorsEveryRebuild = 77
swRebuildActiveDoc = 2
swWarnSaveUpdateErrors = 329
swRebuildErrorAction = 306
swContinueResponse_Stop = 1
swDefaultTemplatePart = 8
swDefaultTemplateAssembly = 9
swDefaultTemplateDrawing = 10
swFileLocationsDocumentTemplates = 6
SUPPORTED_NAMES = ['app_specific', 'assembly', 'chamfer', 'extrude', 'fillet', 'fillet_variable', 'hole', 'loft', 'pattern_circ', 'pattern_rect', 'revolve', 'shell', 'sketch', 'sweep']
DESIGNS = [{'id': 'P01a', 'scripted': True, 'why_not': '', 'ops': [{'type': 'sketch', 'plane': 'XY', 'entities': [{'type': 'rect_center', 'c': [0, 0, 0], 'w': 20, 'h': 30}], 'dims': True, 'kind': 'sketch'}, {'type': 'extrude', 'profile': 'last', 'distance': 10, 'direction': '+', 'op': 'new', 'extent': 'distance', 'kind': 'extrude'}]}, {'id': 'P01b', 'scripted': True, 'why_not': '', 'ops': [{'type': 'sketch', 'plane': 'XY', 'entities': [{'type': 'rect_center', 'c': [0, 0, 0], 'w': 20, 'h': 30}], 'dims': True, 'kind': 'sketch'}, {'type': 'extrude', 'profile': 'last', 'distance': 12, 'direction': '+', 'op': 'new', 'extent': 'distance', 'kind': 'extrude'}]}, {'id': 'P02a', 'scripted': True, 'why_not': '', 'ops': [{'type': 'sketch', 'plane': 'XZ', 'entities': [{'type': 'rect_2pt', 'p1': [20, 0, 0], 'p2': [30, 0, 40]}], 'dims': True, 'kind': 'sketch'}, {'type': 'revolve', 'profile': 'last', 'axis': 'Z', 'angle': 360, 'op': 'new', 'kind': 'revolve'}]}, {'id': 'P02b', 'scripted': True, 'why_not': '', 'ops': [{'type': 'sketch', 'plane': 'XZ', 'entities': [{'type': 'rect_2pt', 'p1': [20, 0, 0], 'p2': [30, 0, 40]}], 'dims': True, 'kind': 'sketch'}, {'type': 'revolve', 'profile': 'last', 'axis': 'Z', 'angle': 270, 'op': 'new', 'kind': 'revolve'}]}, {'id': 'P03a', 'scripted': True, 'why_not': '', 'ops': [{'type': 'sketch', 'plane': 'XY', 'entities': [{'type': 'rect_center', 'c': [0, 0, 0], 'w': 20, 'h': 30}], 'dims': True, 'kind': 'sketch'}, {'type': 'extrude', 'profile': 'last', 'distance': 10, 'direction': '+', 'op': 'new', 'extent': 'distance', 'kind': 'extrude'}, {'type': 'hole', 'at': [0, 0, 10], 'on_face': {'face': {'contains': [0, 0, 10], 'normal': '+Z'}}, 'hole_type': 'simple', 'dia': 5, 'through_all': True, 'kind': 'hole'}]}, {'id': 'P03b', 'scripted': True, 'why_not': '', 'ops': [{'type': 'sketch', 'plane': 'XY', 'entities': [{'type': 'rect_center', 'c': [0, 0, 0], 'w': 20, 'h': 30}], 'dims': True, 'kind': 'sketch'}, {'type': 'extrude', 'profile': 'last', 'distance': 10, 'direction': '+', 'op': 'new', 'extent': 'distance', 'kind': 'extrude'}, {'type': 'hole', 'at': [0, 0, 10], 'on_face': {'face': {'contains': [0, 0, 10], 'normal': '+Z'}}, 'hole_type': 'counterbore', 'dia': 5, 'through_all': True, 'cb_dia': 9, 'cb_depth': 3, 'kind': 'hole'}]}, {'id': 'P04a', 'scripted': True, 'why_not': '', 'ops': [{'type': 'sketch', 'plane': 'XY', 'entities': [{'type': 'rect_center', 'c': [0, 0, 0], 'w': 20, 'h': 30}], 'dims': True, 'kind': 'sketch'}, {'type': 'extrude', 'profile': 'last', 'distance': 10, 'direction': '+', 'op': 'new', 'extent': 'distance', 'kind': 'extrude'}, {'type': 'fillet', 'edges': [{'edge': {'through': [10, 15, 5], 'dir': 'Z'}}], 'r': 2, 'kind': 'fillet'}]}, {'id': 'P04b', 'scripted': True, 'why_not': '', 'ops': [{'type': 'sketch', 'plane': 'XY', 'entities': [{'type': 'rect_center', 'c': [0, 0, 0], 'w': 20, 'h': 30}], 'dims': True, 'kind': 'sketch'}, {'type': 'extrude', 'profile': 'last', 'distance': 10, 'direction': '+', 'op': 'new', 'extent': 'distance', 'kind': 'extrude'}, {'type': 'fillet', 'edges': [{'edge': {'through': [10, 15, 5], 'dir': 'Z'}}], 'r': 3, 'kind': 'fillet'}]}, {'id': 'P04c', 'scripted': True, 'why_not': '', 'ops': [{'type': 'sketch', 'plane': 'XY', 'entities': [{'type': 'rect_center', 'c': [0, 0, 0], 'w': 20, 'h': 30}], 'dims': True, 'kind': 'sketch'}, {'type': 'extrude', 'profile': 'last', 'distance': 10, 'direction': '+', 'op': 'new', 'extent': 'distance', 'kind': 'extrude'}, {'type': 'fillet', 'edges': [{'edge': {'through': [10, 15, 5], 'dir': 'Z'}}, {'edge': {'through': [-10, 15, 5], 'dir': 'Z'}}], 'r': 2, 'kind': 'fillet'}]}, {'id': 'P04d', 'scripted': True, 'why_not': '', 'ops': [{'type': 'sketch', 'plane': 'XY', 'entities': [{'type': 'rect_center', 'c': [0, 0, 0], 'w': 20, 'h': 30}], 'dims': True, 'kind': 'sketch'}, {'type': 'extrude', 'profile': 'last', 'distance': 10, 'direction': '+', 'op': 'new', 'extent': 'distance', 'kind': 'extrude'}, {'type': 'fillet_variable', 'edge': {'edge': {'through': [10, 15, 5], 'dir': 'Z'}}, 'r_start': {'at': [10, 15, 0], 'r': 1}, 'r_end': {'at': [10, 15, 10], 'r': 3}, 'intermediate_points': [], 'transition': 'default', 'kind': 'fillet_variable'}]}, {'id': 'P04e', 'scripted': True, 'why_not': '', 'ops': [{'type': 'sketch', 'plane': 'XY', 'entities': [{'type': 'rect_center', 'c': [0, 0, 0], 'w': 20, 'h': 30}], 'dims': True, 'kind': 'sketch'}, {'type': 'extrude', 'profile': 'last', 'distance': 10, 'direction': '+', 'op': 'new', 'extent': 'distance', 'kind': 'extrude'}, {'type': 'fillet_variable', 'edge': {'edge': {'through': [10, 15, 5], 'dir': 'Z'}}, 'r_start': {'at': [10, 15, 0], 'r': 3}, 'r_end': {'at': [10, 15, 10], 'r': 1}, 'intermediate_points': [], 'transition': 'default', 'kind': 'fillet_variable'}]}, {'id': 'P05a', 'scripted': True, 'why_not': '', 'ops': [{'type': 'sketch', 'plane': 'XY', 'entities': [{'type': 'rect_center', 'c': [0, 0, 0], 'w': 20, 'h': 30}], 'dims': True, 'kind': 'sketch'}, {'type': 'extrude', 'profile': 'last', 'distance': 10, 'direction': '+', 'op': 'new', 'extent': 'distance', 'kind': 'extrude'}, {'type': 'chamfer', 'edge': {'edge': {'through': [0, 15, 10], 'dir': 'X'}}, 'mode': 'distance', 'd1': 1, 'flip': False, 'kind': 'chamfer'}]}, {'id': 'P05b', 'scripted': True, 'why_not': '', 'ops': [{'type': 'sketch', 'plane': 'XY', 'entities': [{'type': 'rect_center', 'c': [0, 0, 0], 'w': 20, 'h': 30}], 'dims': True, 'kind': 'sketch'}, {'type': 'extrude', 'profile': 'last', 'distance': 10, 'direction': '+', 'op': 'new', 'extent': 'distance', 'kind': 'extrude'}, {'type': 'chamfer', 'edge': {'edge': {'through': [0, 15, 10], 'dir': 'X'}}, 'mode': 'distance', 'd1': 1.5, 'flip': False, 'kind': 'chamfer'}]}, {'id': 'P05c', 'scripted': True, 'why_not': '', 'ops': [{'type': 'sketch', 'plane': 'XY', 'entities': [{'type': 'rect_center', 'c': [0, 0, 0], 'w': 20, 'h': 30}], 'dims': True, 'kind': 'sketch'}, {'type': 'extrude', 'profile': 'last', 'distance': 10, 'direction': '+', 'op': 'new', 'extent': 'distance', 'kind': 'extrude'}, {'type': 'chamfer', 'edge': {'edge': {'through': [0, 15, 10], 'dir': 'X'}}, 'mode': 'two_distances', 'd1': 1, 'flip': False, 'd2': 2, 'kind': 'chamfer'}]}, {'id': 'P05d', 'scripted': True, 'why_not': '', 'ops': [{'type': 'sketch', 'plane': 'XY', 'entities': [{'type': 'rect_center', 'c': [0, 0, 0], 'w': 20, 'h': 30}], 'dims': True, 'kind': 'sketch'}, {'type': 'extrude', 'profile': 'last', 'distance': 10, 'direction': '+', 'op': 'new', 'extent': 'distance', 'kind': 'extrude'}, {'type': 'chamfer', 'edge': {'edge': {'through': [0, 15, 10], 'dir': 'X'}}, 'mode': 'two_distances', 'd1': 2, 'flip': False, 'd2': 1, 'kind': 'chamfer'}]}, {'id': 'P05e', 'scripted': False, 'why_not': 'chamfer reference-face orientation is not implemented', 'ops': [{'type': 'sketch', 'plane': 'XY', 'entities': [{'type': 'rect_center', 'c': [0, 0, 0], 'w': 20, 'h': 30}], 'dims': True, 'kind': 'sketch'}, {'type': 'extrude', 'profile': 'last', 'distance': 10, 'direction': '+', 'op': 'new', 'extent': 'distance', 'kind': 'extrude'}, {'type': 'chamfer', 'edge': {'edge': {'through': [0, 15, 10], 'dir': 'X'}}, 'mode': 'distance_angle', 'd1': 2, 'flip': False, 'angle': 30, 'ref_face': {'face': {'contains': [0, 0, 10], 'normal': '+Z'}}, 'kind': 'chamfer'}]}, {'id': 'P05f', 'scripted': False, 'why_not': 'chamfer reference-face orientation is not implemented', 'ops': [{'type': 'sketch', 'plane': 'XY', 'entities': [{'type': 'rect_center', 'c': [0, 0, 0], 'w': 20, 'h': 30}], 'dims': True, 'kind': 'sketch'}, {'type': 'extrude', 'profile': 'last', 'distance': 10, 'direction': '+', 'op': 'new', 'extent': 'distance', 'kind': 'extrude'}, {'type': 'chamfer', 'edge': {'edge': {'through': [0, 15, 10], 'dir': 'X'}}, 'mode': 'distance_angle', 'd1': 2, 'flip': True, 'angle': 30, 'ref_face': {'face': {'contains': [0, 0, 10], 'normal': '+Z'}}, 'kind': 'chamfer'}]}, {'id': 'P06a', 'scripted': True, 'why_not': '', 'ops': [{'type': 'sketch', 'plane': 'XY', 'entities': [{'type': 'rect_center', 'c': [0, 0, 0], 'w': 20, 'h': 30}], 'dims': True, 'kind': 'sketch'}, {'type': 'extrude', 'profile': 'last', 'distance': 10, 'direction': '+', 'op': 'new', 'extent': 'distance', 'kind': 'extrude'}, {'type': 'shell', 'remove_faces': [{'face': {'contains': [0, 0, 10], 'normal': '+Z'}}], 'thickness': 1.5, 'direction': 'inside', 'kind': 'shell'}]}, {'id': 'P06b', 'scripted': True, 'why_not': '', 'ops': [{'type': 'sketch', 'plane': 'XY', 'entities': [{'type': 'rect_center', 'c': [0, 0, 0], 'w': 20, 'h': 30}], 'dims': True, 'kind': 'sketch'}, {'type': 'extrude', 'profile': 'last', 'distance': 10, 'direction': '+', 'op': 'new', 'extent': 'distance', 'kind': 'extrude'}, {'type': 'shell', 'remove_faces': [{'face': {'contains': [0, 0, 10], 'normal': '+Z'}}], 'thickness': 2, 'direction': 'inside', 'kind': 'shell'}]}, {'id': 'P07a', 'scripted': True, 'why_not': '', 'ops': [{'type': 'sketch', 'plane': 'XY', 'entities': [{'type': 'rect_2pt', 'p1': [0, 0, 0], 'p2': [60, 40, 0]}], 'dims': True, 'kind': 'sketch'}, {'type': 'extrude', 'profile': 'last', 'distance': 5, 'direction': '+', 'op': 'new', 'extent': 'distance', 'kind': 'extrude'}, {'type': 'hole', 'at': [5, 5, 5], 'on_face': {'face': {'contains': [5, 5, 5], 'normal': '+Z'}}, 'hole_type': 'simple', 'dia': 4, 'through_all': True, 'name': 'hole', 'kind': 'hole'}, {'type': 'pattern_rect', 'feature': 'hole', 'dir1': {'axis': 'X', 'count': 3, 'spacing': 10}, 'dir2': {'axis': 'Y', 'count': 2, 'spacing': 10}, 'kind': 'pattern_rect'}]}, {'id': 'P07b', 'scripted': True, 'why_not': '', 'ops': [{'type': 'sketch', 'plane': 'XY', 'entities': [{'type': 'rect_2pt', 'p1': [0, 0, 0], 'p2': [60, 40, 0]}], 'dims': True, 'kind': 'sketch'}, {'type': 'extrude', 'profile': 'last', 'distance': 5, 'direction': '+', 'op': 'new', 'extent': 'distance', 'kind': 'extrude'}, {'type': 'hole', 'at': [5, 5, 5], 'on_face': {'face': {'contains': [5, 5, 5], 'normal': '+Z'}}, 'hole_type': 'simple', 'dia': 4, 'through_all': True, 'name': 'hole', 'kind': 'hole'}, {'type': 'pattern_rect', 'feature': 'hole', 'dir1': {'axis': 'X', 'count': 4, 'spacing': 10}, 'dir2': {'axis': 'Y', 'count': 2, 'spacing': 10}, 'kind': 'pattern_rect'}]}, {'id': 'P08a', 'scripted': True, 'why_not': '', 'ops': [{'type': 'sketch', 'plane': 'XY', 'entities': [{'type': 'circle', 'c': [0, 0, 0], 'r': 30}], 'dims': True, 'kind': 'sketch'}, {'type': 'extrude', 'profile': 'last', 'distance': 5, 'direction': '+', 'op': 'new', 'extent': 'distance', 'kind': 'extrude'}, {'type': 'hole', 'at': [20, 0, 5], 'on_face': {'face': {'contains': [20, 0, 5], 'normal': '+Z'}}, 'hole_type': 'simple', 'dia': 6, 'through_all': True, 'name': 'hole', 'kind': 'hole'}, {'type': 'pattern_circ', 'feature': 'hole', 'axis': 'Z', 'count': 6, 'angle': 360, 'kind': 'pattern_circ'}]}, {'id': 'P08b', 'scripted': True, 'why_not': '', 'ops': [{'type': 'sketch', 'plane': 'XY', 'entities': [{'type': 'circle', 'c': [0, 0, 0], 'r': 30}], 'dims': True, 'kind': 'sketch'}, {'type': 'extrude', 'profile': 'last', 'distance': 5, 'direction': '+', 'op': 'new', 'extent': 'distance', 'kind': 'extrude'}, {'type': 'hole', 'at': [20, 0, 5], 'on_face': {'face': {'contains': [20, 0, 5], 'normal': '+Z'}}, 'hole_type': 'simple', 'dia': 6, 'through_all': True, 'name': 'hole', 'kind': 'hole'}, {'type': 'pattern_circ', 'feature': 'hole', 'axis': 'Z', 'count': 8, 'angle': 360, 'kind': 'pattern_circ'}]}, {'id': 'P09a', 'scripted': True, 'why_not': '', 'ops': [{'type': 'sketch', 'plane': 'XY', 'entities': [{'type': 'rect_center', 'c': [0, 0, 0], 'w': 20, 'h': 30}], 'dims': True, 'kind': 'sketch'}, {'type': 'extrude', 'profile': 'last', 'distance': 10, 'direction': '+', 'op': 'new', 'extent': 'distance', 'kind': 'extrude'}, {'type': 'sketch', 'plane': 'XY', 'entities': [{'type': 'rect_center', 'c': [0, 15, 5], 'w': 5, 'h': 5}], 'dims': True, 'name': 'boss_profile', 'on_face': {'face': {'contains': [0, 15, 5], 'normal': '+Y'}}, 'kind': 'sketch'}, {'type': 'extrude', 'profile': 'last', 'distance': 5, 'direction': '+', 'op': 'join', 'extent': 'distance', 'axis': 'Y', 'name': 'boss', 'kind': 'extrude'}, {'type': 'app_specific', 'app': 'solidworks', 'op': 'mirror', 'params': {'features': ['boss'], 'plane': 'XZ'}, 'kind': 'app_specific'}]}, {'id': 'P09b', 'scripted': True, 'why_not': '', 'ops': [{'type': 'sketch', 'plane': 'XY', 'entities': [{'type': 'rect_center', 'c': [0, 0, 0], 'w': 20, 'h': 30}], 'dims': True, 'kind': 'sketch'}, {'type': 'extrude', 'profile': 'last', 'distance': 10, 'direction': '+', 'op': 'new', 'extent': 'distance', 'kind': 'extrude'}, {'type': 'sketch', 'plane': 'XY', 'entities': [{'type': 'rect_center', 'c': [0, 15, 5], 'w': 6, 'h': 5}], 'dims': True, 'name': 'boss_profile', 'on_face': {'face': {'contains': [0, 15, 5], 'normal': '+Y'}}, 'kind': 'sketch'}, {'type': 'extrude', 'profile': 'last', 'distance': 5, 'direction': '+', 'op': 'join', 'extent': 'distance', 'axis': 'Y', 'name': 'boss', 'kind': 'extrude'}, {'type': 'app_specific', 'app': 'solidworks', 'op': 'mirror', 'params': {'features': ['boss'], 'plane': 'XZ'}, 'kind': 'app_specific'}]}, {'id': 'P10a', 'scripted': True, 'why_not': '', 'ops': [{'type': 'sketch', 'plane': 'XY', 'entities': [{'type': 'line', 'a': [0, 0, 0], 'b': [30, 0, 0]}, {'type': 'arc', 'a': [30, 0, 0], 'b': [40, 10, 0], 'c': [30, 10, 0], 'r': 10}, {'type': 'line', 'a': [40, 10, 0], 'b': [40, 30, 0]}], 'dims': True, 'name': 'path', 'kind': 'sketch'}, {'type': 'sketch', 'plane': {'normal': 'X', 'origin': [0, 0, 0]}, 'entities': [{'type': 'circle', 'c': [0, 0, 0], 'r': 2}], 'dims': True, 'name': 'profile', 'kind': 'sketch'}, {'type': 'sweep', 'profile': 'profile', 'path': 'path', 'kind': 'sweep'}]}, {'id': 'P10b', 'scripted': True, 'why_not': '', 'ops': [{'type': 'sketch', 'plane': 'XY', 'entities': [{'type': 'line', 'a': [0, 0, 0], 'b': [30, 0, 0]}, {'type': 'arc', 'a': [30, 0, 0], 'b': [40, 10, 0], 'c': [30, 10, 0], 'r': 10}, {'type': 'line', 'a': [40, 10, 0], 'b': [40, 30, 0]}], 'dims': True, 'name': 'path', 'kind': 'sketch'}, {'type': 'sketch', 'plane': {'normal': 'X', 'origin': [0, 0, 0]}, 'entities': [{'type': 'circle', 'c': [0, 0, 0], 'r': 2.5}], 'dims': True, 'name': 'profile', 'kind': 'sketch'}, {'type': 'sweep', 'profile': 'profile', 'path': 'path', 'kind': 'sweep'}]}, {'id': 'P11a', 'scripted': True, 'why_not': '', 'ops': [{'type': 'sketch', 'plane': 'XY', 'entities': [{'type': 'rect_center', 'c': [0, 0, 0], 'w': 20, 'h': 20}], 'dims': True, 'name': 'bottom', 'kind': 'sketch'}, {'type': 'sketch', 'plane': {'base': 'XY', 'offset': 30}, 'entities': [{'type': 'circle', 'c': [0, 0, 30], 'r': 5}], 'dims': True, 'name': 'top', 'kind': 'sketch'}, {'type': 'loft', 'profiles': ['bottom', 'top'], 'kind': 'loft'}]}, {'id': 'P11b', 'scripted': True, 'why_not': '', 'ops': [{'type': 'sketch', 'plane': 'XY', 'entities': [{'type': 'rect_center', 'c': [0, 0, 0], 'w': 20, 'h': 20}], 'dims': True, 'name': 'bottom', 'kind': 'sketch'}, {'type': 'sketch', 'plane': {'base': 'XY', 'offset': 40}, 'entities': [{'type': 'circle', 'c': [0, 0, 40], 'r': 5}], 'dims': True, 'name': 'top', 'kind': 'sketch'}, {'type': 'loft', 'profiles': ['bottom', 'top'], 'kind': 'loft'}]}, {'id': 'P12a', 'scripted': False, 'why_not': 'app_specific parameter: native feature/state adapter is not implemented', 'ops': [{'type': 'app_specific', 'app': 'solidworks', 'op': 'parameter', 'params': {'name': 'plate_w', 'value': 20, 'units': 'mm'}, 'kind': 'app_specific'}, {'type': 'sketch', 'plane': 'XY', 'entities': [{'type': 'rect_center', 'c': [0, 0, 0], 'w': 20, 'h': 30}], 'dims': True, 'width_expression': 'plate_w', 'kind': 'sketch'}, {'type': 'extrude', 'profile': 'last', 'distance': 10, 'direction': '+', 'op': 'new', 'extent': 'distance', 'distance_expression': 'plate_w/2', 'kind': 'extrude'}]}, {'id': 'P12b', 'scripted': False, 'why_not': 'app_specific parameter: native feature/state adapter is not implemented', 'ops': [{'type': 'app_specific', 'app': 'solidworks', 'op': 'parameter', 'params': {'name': 'plate_w', 'value': 25, 'units': 'mm'}, 'kind': 'app_specific'}, {'type': 'sketch', 'plane': 'XY', 'entities': [{'type': 'rect_center', 'c': [0, 0, 0], 'w': 25, 'h': 30}], 'dims': True, 'width_expression': 'plate_w', 'kind': 'sketch'}, {'type': 'extrude', 'profile': 'last', 'distance': 12.5, 'direction': '+', 'op': 'new', 'extent': 'distance', 'distance_expression': 'plate_w/2', 'kind': 'extrude'}]}, {'id': 'P13a', 'scripted': True, 'why_not': '', 'ops': [{'type': 'sketch', 'plane': {'base': 'XY', 'offset': 15}, 'entities': [{'type': 'circle', 'c': [0, 0, 15], 'r': 5}], 'dims': True, 'kind': 'sketch'}, {'type': 'extrude', 'profile': 'last', 'distance': 5, 'direction': '+', 'op': 'new', 'extent': 'distance', 'kind': 'extrude'}]}, {'id': 'P13b', 'scripted': True, 'why_not': '', 'ops': [{'type': 'sketch', 'plane': {'base': 'XY', 'offset': 20}, 'entities': [{'type': 'circle', 'c': [0, 0, 20], 'r': 5}], 'dims': True, 'kind': 'sketch'}, {'type': 'extrude', 'profile': 'last', 'distance': 5, 'direction': '+', 'op': 'new', 'extent': 'distance', 'kind': 'extrude'}]}, {'id': 'P14a', 'scripted': True, 'why_not': '', 'ops': [{'type': 'app_specific', 'app': 'solidworks', 'op': 'sketch3d', 'params': {'name': 'path', 'entities': [{'type': 'line', 'a': [0, 0, 0], 'b': [20, 0, 0]}, {'type': 'line', 'a': [20, 0, 0], 'b': [20, 20, 10]}], 'dims': True}, 'kind': 'app_specific'}, {'type': 'sketch', 'plane': {'normal': 'X', 'origin': [0, 0, 0]}, 'entities': [{'type': 'circle', 'c': [0, 0, 0], 'r': 1.5}], 'dims': True, 'name': 'profile', 'kind': 'sketch'}, {'type': 'sweep', 'profile': 'profile', 'path': 'path', 'kind': 'sweep'}]}, {'id': 'P14b', 'scripted': True, 'why_not': '', 'ops': [{'type': 'app_specific', 'app': 'solidworks', 'op': 'sketch3d', 'params': {'name': 'path', 'entities': [{'type': 'line', 'a': [0, 0, 0], 'b': [20, 0, 0]}, {'type': 'line', 'a': [20, 0, 0], 'b': [20, 20, 15]}], 'dims': True}, 'kind': 'app_specific'}, {'type': 'sketch', 'plane': {'normal': 'X', 'origin': [0, 0, 0]}, 'entities': [{'type': 'circle', 'c': [0, 0, 0], 'r': 1.5}], 'dims': True, 'name': 'profile', 'kind': 'sketch'}, {'type': 'sweep', 'profile': 'profile', 'path': 'path', 'kind': 'sweep'}]}, {'id': 'P15a', 'scripted': True, 'why_not': '', 'ops': [{'type': 'sketch', 'plane': 'XY', 'entities': [{'type': 'rect_center', 'c': [0, 0, 0], 'w': 20, 'h': 30}], 'dims': True, 'kind': 'sketch'}, {'type': 'extrude', 'profile': 'last', 'distance': 10, 'direction': '+', 'op': 'new', 'extent': 'distance', 'kind': 'extrude'}, {'type': 'app_specific', 'app': 'solidworks', 'op': 'appearance', 'params': {'target': 'part', 'color': 'red'}, 'kind': 'app_specific'}]}, {'id': 'P15b', 'scripted': True, 'why_not': '', 'ops': [{'type': 'sketch', 'plane': 'XY', 'entities': [{'type': 'rect_center', 'c': [0, 0, 0], 'w': 20, 'h': 30}], 'dims': True, 'kind': 'sketch'}, {'type': 'extrude', 'profile': 'last', 'distance': 10, 'direction': '+', 'op': 'new', 'extent': 'distance', 'kind': 'extrude'}, {'type': 'app_specific', 'app': 'solidworks', 'op': 'appearance', 'params': {'target': 'part', 'color': 'red'}, 'kind': 'app_specific'}, {'type': 'app_specific', 'app': 'solidworks', 'op': 'appearance', 'params': {'target': {'face': {'contains': [0, 0, 10], 'normal': '+Z'}}, 'color': 'blue'}, 'kind': 'app_specific'}]}, {'id': 'P16a', 'scripted': True, 'why_not': '', 'ops': [{'type': 'sketch', 'plane': 'XY', 'entities': [{'type': 'circle', 'c': [0, 0, 0], 'r': 2.5}], 'dims': True, 'kind': 'sketch'}, {'type': 'extrude', 'profile': 'last', 'distance': 20, 'direction': '+', 'op': 'new', 'extent': 'distance', 'kind': 'extrude'}]}, {'id': 'S01a', 'scripted': False, 'why_not': 'sheetmetal base_flange: bend, relief and corner-rule feature data are not implemented', 'ops': [{'type': 'sketch', 'plane': 'XY', 'entities': [{'type': 'rect_2pt', 'p1': [0, 0, 0], 'p2': [100, 60, 0]}], 'dims': True, 'kind': 'sketch'}, {'type': 'sheetmetal', 'action': 'base_flange', 'app': {'thickness': 2, 'bend_radius': 1, 'k_factor': 0.44, 'corner_relief': 'round', 'corner_relief_size': 4, 'corner_gap': 0.5, 'bend_relief': 'default', 'direction': '+Z', 'profile': 'last'}, 'kind': 'sheetmetal'}]}, {'id': 'S01b', 'scripted': False, 'why_not': 'sheetmetal base_flange: bend, relief and corner-rule feature data are not implemented', 'ops': [{'type': 'sketch', 'plane': 'XY', 'entities': [{'type': 'rect_2pt', 'p1': [0, 0, 0], 'p2': [100, 60, 0]}], 'dims': True, 'kind': 'sketch'}, {'type': 'sheetmetal', 'action': 'base_flange', 'app': {'thickness': 2.5, 'bend_radius': 1, 'k_factor': 0.44, 'corner_relief': 'round', 'corner_relief_size': 4, 'corner_gap': 0.5, 'bend_relief': 'default', 'direction': '+Z', 'profile': 'last'}, 'kind': 'sheetmetal'}]}, {'id': 'S02a', 'scripted': False, 'why_not': 'sheetmetal base_flange: bend, relief and corner-rule feature data are not implemented', 'ops': [{'type': 'sketch', 'plane': 'XY', 'entities': [{'type': 'rect_2pt', 'p1': [0, 0, 0], 'p2': [100, 60, 0]}], 'dims': True, 'kind': 'sketch'}, {'type': 'sheetmetal', 'action': 'base_flange', 'app': {'thickness': 2, 'bend_radius': 1, 'k_factor': 0.44, 'corner_relief': 'round', 'corner_relief_size': 4, 'corner_gap': 0.5, 'bend_relief': 'default', 'direction': '+Z', 'profile': 'last'}, 'kind': 'sheetmetal'}, {'type': 'sheetmetal', 'action': 'flange', 'app': {'edges': [{'edge': {'through': [50, 60, 2], 'dir': 'X'}}], 'height': 20, 'angle': 90, 'direction': '+Z', 'height_datum': 'default', 'bend_position': 'default'}, 'kind': 'sheetmetal'}]}, {'id': 'S02b', 'scripted': False, 'why_not': 'sheetmetal base_flange: bend, relief and corner-rule feature data are not implemented', 'ops': [{'type': 'sketch', 'plane': 'XY', 'entities': [{'type': 'rect_2pt', 'p1': [0, 0, 0], 'p2': [100, 60, 0]}], 'dims': True, 'kind': 'sketch'}, {'type': 'sheetmetal', 'action': 'base_flange', 'app': {'thickness': 2, 'bend_radius': 1, 'k_factor': 0.44, 'corner_relief': 'round', 'corner_relief_size': 4, 'corner_gap': 0.5, 'bend_relief': 'default', 'direction': '+Z', 'profile': 'last'}, 'kind': 'sheetmetal'}, {'type': 'sheetmetal', 'action': 'flange', 'app': {'edges': [{'edge': {'through': [50, 60, 2], 'dir': 'X'}}], 'height': 25, 'angle': 90, 'direction': '+Z', 'height_datum': 'default', 'bend_position': 'default'}, 'kind': 'sheetmetal'}]}, {'id': 'S02c', 'scripted': False, 'why_not': 'sheetmetal base_flange: bend, relief and corner-rule feature data are not implemented', 'ops': [{'type': 'sketch', 'plane': 'XY', 'entities': [{'type': 'rect_2pt', 'p1': [0, 0, 0], 'p2': [100, 60, 0]}], 'dims': True, 'kind': 'sketch'}, {'type': 'sheetmetal', 'action': 'base_flange', 'app': {'thickness': 2, 'bend_radius': 1, 'k_factor': 0.44, 'corner_relief': 'round', 'corner_relief_size': 4, 'corner_gap': 0.5, 'bend_relief': 'default', 'direction': '+Z', 'profile': 'last'}, 'kind': 'sheetmetal'}, {'type': 'sheetmetal', 'action': 'flange', 'app': {'edges': [{'edge': {'through': [50, 60, 2], 'dir': 'X'}}], 'height': 20, 'angle': 60, 'direction': '+Z', 'height_datum': 'default', 'bend_position': 'default'}, 'kind': 'sheetmetal'}]}, {'id': 'S02d', 'scripted': False, 'why_not': 'sheetmetal base_flange: bend, relief and corner-rule feature data are not implemented', 'ops': [{'type': 'sketch', 'plane': 'XY', 'entities': [{'type': 'rect_2pt', 'p1': [0, 0, 0], 'p2': [100, 60, 0]}], 'dims': True, 'kind': 'sketch'}, {'type': 'sheetmetal', 'action': 'base_flange', 'app': {'thickness': 2, 'bend_radius': 1, 'k_factor': 0.44, 'corner_relief': 'round', 'corner_relief_size': 4, 'corner_gap': 0.5, 'bend_relief': 'default', 'direction': '+Z', 'profile': 'last'}, 'kind': 'sheetmetal'}, {'type': 'sheetmetal', 'action': 'flange', 'app': {'edges': [{'edge': {'through': [50, 60, 2], 'dir': 'X'}}], 'height': 20, 'angle': 90, 'direction': '+Z', 'height_datum': 'alternative_default_record_option', 'bend_position': 'default'}, 'kind': 'sheetmetal'}]}, {'id': 'S02e', 'scripted': False, 'why_not': 'sheetmetal base_flange: bend, relief and corner-rule feature data are not implemented', 'ops': [{'type': 'sketch', 'plane': 'XY', 'entities': [{'type': 'rect_2pt', 'p1': [0, 0, 0], 'p2': [100, 60, 0]}], 'dims': True, 'kind': 'sketch'}, {'type': 'sheetmetal', 'action': 'base_flange', 'app': {'thickness': 2, 'bend_radius': 1, 'k_factor': 0.44, 'corner_relief': 'round', 'corner_relief_size': 4, 'corner_gap': 0.5, 'bend_relief': 'default', 'direction': '+Z', 'profile': 'last'}, 'kind': 'sheetmetal'}, {'type': 'sheetmetal', 'action': 'flange', 'app': {'edges': [{'edge': {'through': [50, 60, 2], 'dir': 'X'}}], 'height': 20, 'angle': 90, 'direction': '+Z', 'height_datum': 'default', 'bend_position': 'alternative_default_record_option'}, 'kind': 'sheetmetal'}]}, {'id': 'S02f', 'scripted': False, 'why_not': 'sheetmetal base_flange: bend, relief and corner-rule feature data are not implemented', 'ops': [{'type': 'sketch', 'plane': 'XY', 'entities': [{'type': 'rect_2pt', 'p1': [0, 0, 0], 'p2': [100, 60, 0]}], 'dims': True, 'kind': 'sketch'}, {'type': 'sheetmetal', 'action': 'base_flange', 'app': {'thickness': 2, 'bend_radius': 1, 'k_factor': 0.44, 'corner_relief': 'round', 'corner_relief_size': 4, 'corner_gap': 0.5, 'bend_relief': 'default', 'direction': '+Z', 'profile': 'last'}, 'kind': 'sheetmetal'}, {'type': 'sheetmetal', 'action': 'flange', 'app': {'edges': [{'edge': {'through': [50, 60, 2], 'dir': 'X'}}], 'height': 20, 'angle': 90, 'direction': '+Z', 'height_datum': 'default', 'bend_position': 'default', 'width_type': 'width', 'offset': 20, 'width': 50, 'from_corner': [0, 60, 2]}, 'kind': 'sheetmetal'}]}, {'id': 'S02g', 'scripted': False, 'why_not': 'sheetmetal base_flange: bend, relief and corner-rule feature data are not implemented', 'ops': [{'type': 'sketch', 'plane': 'XY', 'entities': [{'type': 'rect_2pt', 'p1': [0, 0, 0], 'p2': [100, 60, 0]}], 'dims': True, 'kind': 'sketch'}, {'type': 'sheetmetal', 'action': 'base_flange', 'app': {'thickness': 2, 'bend_radius': 1, 'k_factor': 0.44, 'corner_relief': 'round', 'corner_relief_size': 4, 'corner_gap': 0.5, 'bend_relief': 'default', 'direction': '+Z', 'profile': 'last'}, 'kind': 'sheetmetal'}, {'type': 'sheetmetal', 'action': 'flange', 'app': {'edges': [{'edge': {'through': [50, 60, 2], 'dir': 'X'}}], 'height': 20, 'angle': 90, 'direction': '+Z', 'height_datum': 'default', 'bend_position': 'default', 'width_type': 'offset', 'offset1': 10, 'offset2': 30}, 'kind': 'sheetmetal'}]}, {'id': 'S02h', 'scripted': False, 'why_not': 'sheetmetal base_flange: bend, relief and corner-rule feature data are not implemented', 'ops': [{'type': 'sketch', 'plane': 'XY', 'entities': [{'type': 'rect_2pt', 'p1': [0, 0, 0], 'p2': [100, 60, 0]}], 'dims': True, 'kind': 'sketch'}, {'type': 'sheetmetal', 'action': 'base_flange', 'app': {'thickness': 2, 'bend_radius': 1, 'k_factor': 0.44, 'corner_relief': 'round', 'corner_relief_size': 4, 'corner_gap': 0.5, 'bend_relief': 'default', 'direction': '+Z', 'profile': 'last'}, 'kind': 'sheetmetal'}, {'type': 'sheetmetal', 'action': 'flange', 'app': {'edges': [{'edge': {'through': [50, 60, 2], 'dir': 'X'}}], 'height': 20, 'angle': 90, 'direction': '+Z', 'height_datum': 'default', 'bend_position': 'default', 'bend_relief_depth': 1}, 'kind': 'sheetmetal'}]}, {'id': 'S02i', 'scripted': False, 'why_not': 'sheetmetal base_flange: bend, relief and corner-rule feature data are not implemented', 'ops': [{'type': 'sketch', 'plane': 'XY', 'entities': [{'type': 'rect_2pt', 'p1': [0, 0, 0], 'p2': [100, 60, 0]}], 'dims': True, 'kind': 'sketch'}, {'type': 'sheetmetal', 'action': 'base_flange', 'app': {'thickness': 2, 'bend_radius': 1, 'k_factor': 0.44, 'corner_relief': 'round', 'corner_relief_size': 4, 'corner_gap': 0.5, 'bend_relief': 'default', 'direction': '+Z', 'profile': 'last'}, 'kind': 'sheetmetal'}, {'type': 'sheetmetal', 'action': 'flange', 'app': {'edges': [{'edge': {'through': [50, 60, 2], 'dir': 'X'}}], 'height': 20, 'angle': 90, 'direction': '+Z', 'height_datum': 'default', 'bend_position': 'default', 'bend_transition': 'arc_unless_default_then_straight_line'}, 'kind': 'sheetmetal'}]}, {'id': 'S03a', 'scripted': False, 'why_not': 'sheetmetal base_flange: bend, relief and corner-rule feature data are not implemented', 'ops': [{'type': 'sketch', 'plane': 'XY', 'entities': [{'type': 'rect_2pt', 'p1': [0, 0, 0], 'p2': [100, 60, 0]}], 'dims': True, 'kind': 'sketch'}, {'type': 'sheetmetal', 'action': 'base_flange', 'app': {'thickness': 2, 'bend_radius': 1, 'k_factor': 0.44, 'corner_relief': 'round', 'corner_relief_size': 4, 'corner_gap': 0.5, 'bend_relief': 'default', 'direction': '+Z', 'profile': 'last'}, 'kind': 'sheetmetal'}, {'type': 'sheetmetal', 'action': 'flange', 'app': {'edges': [{'edge': {'through': [50, 60, 2], 'dir': 'X'}}, {'edge': {'through': [100, 30, 2], 'dir': 'Y'}}], 'height': 20, 'angle': 90, 'direction': '+Z', 'height_datum': 'default', 'bend_position': 'default', 'bend_radius': 1, 'corner_relief': 'round', 'corner_relief_size': 4, 'corner_gap': 0.5}, 'kind': 'sheetmetal'}]}, {'id': 'S03b', 'scripted': False, 'why_not': 'sheetmetal base_flange: bend, relief and corner-rule feature data are not implemented', 'ops': [{'type': 'sketch', 'plane': 'XY', 'entities': [{'type': 'rect_2pt', 'p1': [0, 0, 0], 'p2': [100, 60, 0]}], 'dims': True, 'kind': 'sketch'}, {'type': 'sheetmetal', 'action': 'base_flange', 'app': {'thickness': 2, 'bend_radius': 1, 'k_factor': 0.44, 'corner_relief': 'round', 'corner_relief_size': 4, 'corner_gap': 0.5, 'bend_relief': 'default', 'direction': '+Z', 'profile': 'last'}, 'kind': 'sheetmetal'}, {'type': 'sheetmetal', 'action': 'flange', 'app': {'edges': [{'edge': {'through': [50, 60, 2], 'dir': 'X'}}, {'edge': {'through': [100, 30, 2], 'dir': 'Y'}}], 'height': 20, 'angle': 90, 'direction': '+Z', 'height_datum': 'default', 'bend_position': 'default', 'bend_radius': 1, 'corner_relief': 'square', 'corner_relief_size': 4, 'corner_gap': 0.5}, 'kind': 'sheetmetal'}]}, {'id': 'S03c', 'scripted': False, 'why_not': 'sheetmetal base_flange: bend, relief and corner-rule feature data are not implemented', 'ops': [{'type': 'sketch', 'plane': 'XY', 'entities': [{'type': 'rect_2pt', 'p1': [0, 0, 0], 'p2': [100, 60, 0]}], 'dims': True, 'kind': 'sketch'}, {'type': 'sheetmetal', 'action': 'base_flange', 'app': {'thickness': 2, 'bend_radius': 1, 'k_factor': 0.44, 'corner_relief': 'round', 'corner_relief_size': 4, 'corner_gap': 0.5, 'bend_relief': 'default', 'direction': '+Z', 'profile': 'last'}, 'kind': 'sheetmetal'}, {'type': 'sheetmetal', 'action': 'flange', 'app': {'edges': [{'edge': {'through': [50, 60, 2], 'dir': 'X'}}, {'edge': {'through': [100, 30, 2], 'dir': 'Y'}}], 'height': 20, 'angle': 90, 'direction': '+Z', 'height_datum': 'default', 'bend_position': 'default', 'bend_radius': 1, 'corner_relief': 'tear', 'corner_relief_size': 4, 'corner_gap': 0.5}, 'kind': 'sheetmetal'}]}, {'id': 'S03d', 'scripted': False, 'why_not': 'sheetmetal base_flange: bend, relief and corner-rule feature data are not implemented', 'ops': [{'type': 'sketch', 'plane': 'XY', 'entities': [{'type': 'rect_2pt', 'p1': [0, 0, 0], 'p2': [100, 60, 0]}], 'dims': True, 'kind': 'sketch'}, {'type': 'sheetmetal', 'action': 'base_flange', 'app': {'thickness': 2, 'bend_radius': 1, 'k_factor': 0.44, 'corner_relief': 'round', 'corner_relief_size': 4, 'corner_gap': 0.5, 'bend_relief': 'default', 'direction': '+Z', 'profile': 'last'}, 'kind': 'sheetmetal'}, {'type': 'sheetmetal', 'action': 'flange', 'app': {'edges': [{'edge': {'through': [50, 60, 2], 'dir': 'X'}}, {'edge': {'through': [100, 30, 2], 'dir': 'Y'}}], 'height': 20, 'angle': 90, 'direction': '+Z', 'height_datum': 'default', 'bend_position': 'default', 'bend_radius': 1, 'corner_relief': 'round', 'corner_relief_size': 5, 'corner_gap': 0.5}, 'kind': 'sheetmetal'}]}, {'id': 'S03e', 'scripted': False, 'why_not': 'sheetmetal base_flange: bend, relief and corner-rule feature data are not implemented', 'ops': [{'type': 'sketch', 'plane': 'XY', 'entities': [{'type': 'rect_2pt', 'p1': [0, 0, 0], 'p2': [100, 60, 0]}], 'dims': True, 'kind': 'sketch'}, {'type': 'sheetmetal', 'action': 'base_flange', 'app': {'thickness': 2, 'bend_radius': 1, 'k_factor': 0.44, 'corner_relief': 'round', 'corner_relief_size': 4, 'corner_gap': 0.5, 'bend_relief': 'default', 'direction': '+Z', 'profile': 'last'}, 'kind': 'sheetmetal'}, {'type': 'sheetmetal', 'action': 'flange', 'app': {'edges': [{'edge': {'through': [50, 60, 2], 'dir': 'X'}}, {'edge': {'through': [100, 30, 2], 'dir': 'Y'}}], 'height': 20, 'angle': 90, 'direction': '+Z', 'height_datum': 'default', 'bend_position': 'default', 'bend_radius': 1, 'corner_relief': 'round', 'corner_relief_size': 4, 'corner_gap': 0.8}, 'kind': 'sheetmetal'}]}, {'id': 'S03f', 'scripted': False, 'why_not': 'sheetmetal base_flange: bend, relief and corner-rule feature data are not implemented', 'ops': [{'type': 'sketch', 'plane': 'XY', 'entities': [{'type': 'rect_2pt', 'p1': [0, 0, 0], 'p2': [100, 60, 0]}], 'dims': True, 'kind': 'sketch'}, {'type': 'sheetmetal', 'action': 'base_flange', 'app': {'thickness': 2, 'bend_radius': 1, 'k_factor': 0.44, 'corner_relief': 'round', 'corner_relief_size': 4, 'corner_gap': 0.5, 'bend_relief': 'default', 'direction': '+Z', 'profile': 'last'}, 'kind': 'sheetmetal'}, {'type': 'sheetmetal', 'action': 'flange', 'app': {'edges': [{'edge': {'through': [50, 60, 2], 'dir': 'X'}}, {'edge': {'through': [100, 30, 2], 'dir': 'Y'}}], 'height': 20, 'angle': 90, 'direction': '+Z', 'height_datum': 'default', 'bend_position': 'default', 'bend_radius': 1, 'corner_relief': 'round', 'corner_relief_size': 4, 'corner_gap': 0.5, 'bend_relief': 'round', 'bend_relief_width': 'default'}, 'kind': 'sheetmetal'}]}, {'id': 'S04a', 'scripted': False, 'why_not': 'sheetmetal base_flange: bend, relief and corner-rule feature data are not implemented', 'ops': [{'type': 'sketch', 'plane': 'XY', 'entities': [{'type': 'rect_2pt', 'p1': [0, 0, 0], 'p2': [100, 60, 0]}], 'dims': True, 'kind': 'sketch'}, {'type': 'sheetmetal', 'action': 'base_flange', 'app': {'thickness': 2, 'bend_radius': 1, 'k_factor': 0.44, 'corner_relief': 'round', 'corner_relief_size': 4, 'corner_gap': 0.5, 'bend_relief': 'default', 'direction': '+Z', 'profile': 'last'}, 'kind': 'sheetmetal'}, {'type': 'sheetmetal', 'action': 'flange', 'app': {'edges': [{'edge': {'through': [50, 60, 2], 'dir': 'X'}}], 'height': 20, 'angle': 90, 'direction': '+Z', 'height_datum': 'default', 'bend_position': 'default'}, 'kind': 'sheetmetal'}, {'type': 'sheetmetal', 'action': 'hem', 'app': {'edge': {'edge': {'through': [50, 60, 22], 'dir': 'X'}, 'feature': 'flange_free_edge'}, 'hem_type': 'single', 'direction': '-Y', 'gap': 1, 'length': 8}, 'kind': 'sheetmetal'}]}, {'id': 'S04b', 'scripted': False, 'why_not': 'sheetmetal base_flange: bend, relief and corner-rule feature data are not implemented', 'ops': [{'type': 'sketch', 'plane': 'XY', 'entities': [{'type': 'rect_2pt', 'p1': [0, 0, 0], 'p2': [100, 60, 0]}], 'dims': True, 'kind': 'sketch'}, {'type': 'sheetmetal', 'action': 'base_flange', 'app': {'thickness': 2, 'bend_radius': 1, 'k_factor': 0.44, 'corner_relief': 'round', 'corner_relief_size': 4, 'corner_gap': 0.5, 'bend_relief': 'default', 'direction': '+Z', 'profile': 'last'}, 'kind': 'sheetmetal'}, {'type': 'sheetmetal', 'action': 'flange', 'app': {'edges': [{'edge': {'through': [50, 60, 2], 'dir': 'X'}}], 'height': 20, 'angle': 90, 'direction': '+Z', 'height_datum': 'default', 'bend_position': 'default'}, 'kind': 'sheetmetal'}, {'type': 'sheetmetal', 'action': 'hem', 'app': {'edge': {'edge': {'through': [50, 60, 22], 'dir': 'X'}, 'feature': 'flange_free_edge'}, 'hem_type': 'single', 'direction': '-Y', 'gap': 1.5, 'length': 8}, 'kind': 'sheetmetal'}]}, {'id': 'S04c', 'scripted': False, 'why_not': 'sheetmetal base_flange: bend, relief and corner-rule feature data are not implemented', 'ops': [{'type': 'sketch', 'plane': 'XY', 'entities': [{'type': 'rect_2pt', 'p1': [0, 0, 0], 'p2': [100, 60, 0]}], 'dims': True, 'kind': 'sketch'}, {'type': 'sheetmetal', 'action': 'base_flange', 'app': {'thickness': 2, 'bend_radius': 1, 'k_factor': 0.44, 'corner_relief': 'round', 'corner_relief_size': 4, 'corner_gap': 0.5, 'bend_relief': 'default', 'direction': '+Z', 'profile': 'last'}, 'kind': 'sheetmetal'}, {'type': 'sheetmetal', 'action': 'flange', 'app': {'edges': [{'edge': {'through': [50, 60, 2], 'dir': 'X'}}], 'height': 20, 'angle': 90, 'direction': '+Z', 'height_datum': 'default', 'bend_position': 'default'}, 'kind': 'sheetmetal'}, {'type': 'sheetmetal', 'action': 'hem', 'app': {'edge': {'edge': {'through': [50, 60, 22], 'dir': 'X'}, 'feature': 'flange_free_edge'}, 'hem_type': 'double', 'direction': '-Y', 'gap': 'default', 'length': 'default'}, 'kind': 'sheetmetal'}]}, {'id': 'S04d', 'scripted': False, 'why_not': 'sheetmetal base_flange: bend, relief and corner-rule feature data are not implemented', 'ops': [{'type': 'sketch', 'plane': 'XY', 'entities': [{'type': 'rect_2pt', 'p1': [0, 0, 0], 'p2': [100, 60, 0]}], 'dims': True, 'kind': 'sketch'}, {'type': 'sheetmetal', 'action': 'base_flange', 'app': {'thickness': 2, 'bend_radius': 1, 'k_factor': 0.44, 'corner_relief': 'round', 'corner_relief_size': 4, 'corner_gap': 0.5, 'bend_relief': 'default', 'direction': '+Z', 'profile': 'last'}, 'kind': 'sheetmetal'}, {'type': 'sheetmetal', 'action': 'flange', 'app': {'edges': [{'edge': {'through': [50, 60, 2], 'dir': 'X'}}], 'height': 20, 'angle': 90, 'direction': '+Z', 'height_datum': 'default', 'bend_position': 'default'}, 'kind': 'sheetmetal'}, {'type': 'sheetmetal', 'action': 'hem', 'app': {'edge': {'edge': {'through': [50, 60, 22], 'dir': 'X'}, 'feature': 'flange_free_edge'}, 'hem_type': 'teardrop', 'direction': '-Y', 'gap': 'default', 'length': 'default'}, 'kind': 'sheetmetal'}]}, {'id': 'S04e', 'scripted': False, 'why_not': 'sheetmetal base_flange: bend, relief and corner-rule feature data are not implemented', 'ops': [{'type': 'sketch', 'plane': 'XY', 'entities': [{'type': 'rect_2pt', 'p1': [0, 0, 0], 'p2': [100, 60, 0]}], 'dims': True, 'kind': 'sketch'}, {'type': 'sheetmetal', 'action': 'base_flange', 'app': {'thickness': 2, 'bend_radius': 1, 'k_factor': 0.44, 'corner_relief': 'round', 'corner_relief_size': 4, 'corner_gap': 0.5, 'bend_relief': 'default', 'direction': '+Z', 'profile': 'last'}, 'kind': 'sheetmetal'}, {'type': 'sheetmetal', 'action': 'flange', 'app': {'edges': [{'edge': {'through': [50, 60, 2], 'dir': 'X'}}], 'height': 20, 'angle': 90, 'direction': '+Z', 'height_datum': 'default', 'bend_position': 'default'}, 'kind': 'sheetmetal'}, {'type': 'sheetmetal', 'action': 'hem', 'app': {'edge': {'edge': {'through': [50, 60, 22], 'dir': 'X'}, 'feature': 'flange_free_edge'}, 'hem_type': 'rolled', 'direction': '-Y', 'gap': 'default', 'length': 'default'}, 'kind': 'sheetmetal'}]}, {'id': 'S04f', 'scripted': False, 'why_not': 'sheetmetal base_flange: bend, relief and corner-rule feature data are not implemented', 'ops': [{'type': 'sketch', 'plane': 'XY', 'entities': [{'type': 'rect_2pt', 'p1': [0, 0, 0], 'p2': [100, 60, 0]}], 'dims': True, 'kind': 'sketch'}, {'type': 'sheetmetal', 'action': 'base_flange', 'app': {'thickness': 2, 'bend_radius': 1, 'k_factor': 0.44, 'corner_relief': 'round', 'corner_relief_size': 4, 'corner_gap': 0.5, 'bend_relief': 'default', 'direction': '+Z', 'profile': 'last'}, 'kind': 'sheetmetal'}, {'type': 'sheetmetal', 'action': 'flange', 'app': {'edges': [{'edge': {'through': [50, 60, 2], 'dir': 'X'}}], 'height': 20, 'angle': 90, 'direction': '+Z', 'height_datum': 'default', 'bend_position': 'default'}, 'kind': 'sheetmetal'}, {'type': 'sheetmetal', 'action': 'hem', 'app': {'edge': {'edge': {'through': [50, 60, 22], 'dir': 'X'}, 'feature': 'flange_free_edge'}, 'hem_type': 'single', 'direction': '+Y', 'gap': 1, 'length': 8}, 'kind': 'sheetmetal'}]}, {'id': 'S04g', 'scripted': False, 'why_not': 'sheetmetal base_flange: bend, relief and corner-rule feature data are not implemented', 'ops': [{'type': 'sketch', 'plane': 'XY', 'entities': [{'type': 'rect_2pt', 'p1': [0, 0, 0], 'p2': [100, 60, 0]}], 'dims': True, 'kind': 'sketch'}, {'type': 'sheetmetal', 'action': 'base_flange', 'app': {'thickness': 2, 'bend_radius': 1, 'k_factor': 0.44, 'corner_relief': 'round', 'corner_relief_size': 4, 'corner_gap': 0.5, 'bend_relief': 'default', 'direction': '+Z', 'profile': 'last'}, 'kind': 'sheetmetal'}, {'type': 'sheetmetal', 'action': 'flange', 'app': {'edges': [{'edge': {'through': [50, 60, 2], 'dir': 'X'}}], 'height': 20, 'angle': 90, 'direction': '+Z', 'height_datum': 'default', 'bend_position': 'default'}, 'kind': 'sheetmetal'}, {'type': 'sheetmetal', 'action': 'hem', 'app': {'edge': {'edge': {'through': [50, 60, 22], 'dir': 'X'}, 'feature': 'flange_free_edge'}, 'hem_type': 'single', 'direction': '-Y', 'gap': 1, 'length': 12}, 'kind': 'sheetmetal'}]}, {'id': 'S05a', 'scripted': False, 'why_not': 'sheetmetal base_flange: bend, relief and corner-rule feature data are not implemented', 'ops': [{'type': 'sketch', 'plane': 'XY', 'entities': [{'type': 'rect_2pt', 'p1': [0, 0, 0], 'p2': [100, 60, 0]}], 'dims': True, 'kind': 'sketch'}, {'type': 'sheetmetal', 'action': 'base_flange', 'app': {'thickness': 2, 'bend_radius': 1, 'k_factor': 0.44, 'corner_relief': 'round', 'corner_relief_size': 4, 'corner_gap': 0.5, 'bend_relief': 'default', 'direction': '+Z', 'profile': 'last'}, 'kind': 'sheetmetal'}, {'type': 'sheetmetal', 'action': 'flange', 'app': {'edges': [{'edge': {'through': [50, 60, 2], 'dir': 'X'}}, {'edge': {'through': [100, 30, 2], 'dir': 'Y'}}], 'height': 20, 'angle': 90, 'direction': '+Z', 'height_datum': 'default', 'bend_position': 'default', 'bend_radius': 1, 'corner_relief': 'round', 'corner_relief_size': 4, 'corner_gap': 0.5}, 'kind': 'sheetmetal'}, {'type': 'sheetmetal', 'action': 'flat_pattern', 'app': {'save_state': 'folded'}, 'kind': 'sheetmetal'}]}, {'id': 'S06a', 'scripted': False, 'why_not': 'sheetmetal base_flange: bend, relief and corner-rule feature data are not implemented', 'ops': [{'type': 'sketch', 'plane': 'XY', 'entities': [{'type': 'rect_2pt', 'p1': [0, 0, 0], 'p2': [100, 60, 0]}], 'dims': True, 'kind': 'sketch'}, {'type': 'sheetmetal', 'action': 'base_flange', 'app': {'thickness': 2, 'bend_radius': 1, 'k_factor': 0.44, 'corner_relief': 'round', 'corner_relief_size': 4, 'corner_gap': 0.5, 'bend_relief': 'default', 'direction': '+Z', 'profile': 'last'}, 'kind': 'sheetmetal'}, {'type': 'sheetmetal', 'action': 'flange', 'app': {'edges': [{'edge': {'through': [50, 60, 2], 'dir': 'X'}}], 'height': 20, 'angle': 90, 'direction': '+Z', 'height_datum': 'default', 'bend_position': 'default', 'bend_relief': 'round', 'bend_relief_width': 3}, 'kind': 'sheetmetal'}]}, {'id': 'S06b', 'scripted': False, 'why_not': 'sheetmetal base_flange: bend, relief and corner-rule feature data are not implemented', 'ops': [{'type': 'sketch', 'plane': 'XY', 'entities': [{'type': 'rect_2pt', 'p1': [0, 0, 0], 'p2': [100, 60, 0]}], 'dims': True, 'kind': 'sketch'}, {'type': 'sheetmetal', 'action': 'base_flange', 'app': {'thickness': 2, 'bend_radius': 1, 'k_factor': 0.44, 'corner_relief': 'round', 'corner_relief_size': 4, 'corner_gap': 0.5, 'bend_relief': 'default', 'direction': '+Z', 'profile': 'last'}, 'kind': 'sheetmetal'}, {'type': 'sheetmetal', 'action': 'flange', 'app': {'edges': [{'edge': {'through': [50, 60, 2], 'dir': 'X'}}], 'height': 20, 'angle': 90, 'direction': '+Z', 'height_datum': 'default', 'bend_position': 'default', 'bend_relief': 'straight', 'bend_relief_width': 3}, 'kind': 'sheetmetal'}]}, {'id': 'S06c', 'scripted': False, 'why_not': 'sheetmetal base_flange: bend, relief and corner-rule feature data are not implemented', 'ops': [{'type': 'sketch', 'plane': 'XY', 'entities': [{'type': 'rect_2pt', 'p1': [0, 0, 0], 'p2': [100, 60, 0]}], 'dims': True, 'kind': 'sketch'}, {'type': 'sheetmetal', 'action': 'base_flange', 'app': {'thickness': 2, 'bend_radius': 1, 'k_factor': 0.44, 'corner_relief': 'round', 'corner_relief_size': 4, 'corner_gap': 0.5, 'bend_relief': 'default', 'direction': '+Z', 'profile': 'last'}, 'kind': 'sheetmetal'}, {'type': 'sheetmetal', 'action': 'flange', 'app': {'edges': [{'edge': {'through': [50, 60, 2], 'dir': 'X'}}], 'height': 20, 'angle': 90, 'direction': '+Z', 'height_datum': 'default', 'bend_position': 'default', 'bend_relief': 'default', 'bend_relief_width': 3}, 'kind': 'sheetmetal'}]}, {'id': 'S06d', 'scripted': False, 'why_not': 'sheetmetal base_flange: bend, relief and corner-rule feature data are not implemented', 'ops': [{'type': 'sketch', 'plane': 'XY', 'entities': [{'type': 'rect_2pt', 'p1': [0, 0, 0], 'p2': [100, 60, 0]}], 'dims': True, 'kind': 'sketch'}, {'type': 'sheetmetal', 'action': 'base_flange', 'app': {'thickness': 2, 'bend_radius': 1, 'k_factor': 0.44, 'corner_relief': 'round', 'corner_relief_size': 4, 'corner_gap': 0.5, 'bend_relief': 'default', 'direction': '+Z', 'profile': 'last'}, 'kind': 'sheetmetal'}, {'type': 'sheetmetal', 'action': 'flange', 'app': {'edges': [{'edge': {'through': [50, 60, 2], 'dir': 'X'}}], 'height': 20, 'angle': 90, 'direction': '+Z', 'height_datum': 'default', 'bend_position': 'default', 'bend_relief': 'round', 'bend_relief_width': 'default'}, 'kind': 'sheetmetal'}]}, {'id': 'S07a', 'scripted': False, 'why_not': 'sheetmetal base_flange: bend, relief and corner-rule feature data are not implemented', 'ops': [{'type': 'sketch', 'plane': 'XY', 'entities': [{'type': 'rect_2pt', 'p1': [0, 0, 0], 'p2': [100, 60, 0]}], 'dims': True, 'kind': 'sketch'}, {'type': 'sheetmetal', 'action': 'base_flange', 'app': {'thickness': 2, 'bend_radius': 1, 'k_factor': 0.44, 'corner_relief': 'round', 'corner_relief_size': 4, 'corner_gap': 0.5, 'bend_relief': 'default', 'direction': '+Z', 'profile': 'last'}, 'kind': 'sheetmetal'}, {'type': 'sheetmetal', 'action': 'corner_round', 'app': {'corners': [[100, 60, 2]], 'r': 3}, 'kind': 'sheetmetal'}]}, {'id': 'S07b', 'scripted': False, 'why_not': 'sheetmetal base_flange: bend, relief and corner-rule feature data are not implemented', 'ops': [{'type': 'sketch', 'plane': 'XY', 'entities': [{'type': 'rect_2pt', 'p1': [0, 0, 0], 'p2': [100, 60, 0]}], 'dims': True, 'kind': 'sketch'}, {'type': 'sheetmetal', 'action': 'base_flange', 'app': {'thickness': 2, 'bend_radius': 1, 'k_factor': 0.44, 'corner_relief': 'round', 'corner_relief_size': 4, 'corner_gap': 0.5, 'bend_relief': 'default', 'direction': '+Z', 'profile': 'last'}, 'kind': 'sheetmetal'}, {'type': 'sheetmetal', 'action': 'corner_round', 'app': {'corners': [[100, 60, 2]], 'r': 5}, 'kind': 'sheetmetal'}]}, {'id': 'S07c', 'scripted': False, 'why_not': 'sheetmetal base_flange: bend, relief and corner-rule feature data are not implemented', 'ops': [{'type': 'sketch', 'plane': 'XY', 'entities': [{'type': 'rect_2pt', 'p1': [0, 0, 0], 'p2': [100, 60, 0]}], 'dims': True, 'kind': 'sketch'}, {'type': 'sheetmetal', 'action': 'base_flange', 'app': {'thickness': 2, 'bend_radius': 1, 'k_factor': 0.44, 'corner_relief': 'round', 'corner_relief_size': 4, 'corner_gap': 0.5, 'bend_relief': 'default', 'direction': '+Z', 'profile': 'last'}, 'kind': 'sheetmetal'}, {'type': 'sheetmetal', 'action': 'corner_round', 'app': {'corners': [[0, 0, 2], [100, 0, 2], [100, 60, 2], [0, 60, 2]], 'r': 3}, 'kind': 'sheetmetal'}]}, {'id': 'S13a', 'scripted': False, 'why_not': 'sheetmetal base_flange: bend, relief and corner-rule feature data are not implemented', 'ops': [{'type': 'sketch', 'plane': 'XY', 'entities': [{'type': 'rect_2pt', 'p1': [0, 0, 0], 'p2': [100, 60, 0]}], 'dims': True, 'kind': 'sketch'}, {'type': 'sheetmetal', 'action': 'base_flange', 'app': {'thickness': 2, 'bend_radius': 1, 'k_factor': 0.44, 'corner_relief': 'round', 'corner_relief_size': 4, 'corner_gap': 0.5, 'bend_relief': 'default', 'direction': '+Z', 'profile': 'last'}, 'kind': 'sheetmetal'}, {'type': 'hole', 'at': [10, 10, 2], 'on_face': {'face': {'contains': [10, 10, 2], 'normal': '+Z'}}, 'hole_type': 'simple', 'dia': 6, 'through_all': True, 'name': 'hole', 'kind': 'hole'}]}, {'id': 'S13b', 'scripted': False, 'why_not': 'sheetmetal base_flange: bend, relief and corner-rule feature data are not implemented', 'ops': [{'type': 'sketch', 'plane': 'XY', 'entities': [{'type': 'rect_2pt', 'p1': [0, 0, 0], 'p2': [100, 60, 0]}], 'dims': True, 'kind': 'sketch'}, {'type': 'sheetmetal', 'action': 'base_flange', 'app': {'thickness': 2, 'bend_radius': 1, 'k_factor': 0.44, 'corner_relief': 'round', 'corner_relief_size': 4, 'corner_gap': 0.5, 'bend_relief': 'default', 'direction': '+Z', 'profile': 'last'}, 'kind': 'sheetmetal'}, {'type': 'hole', 'at': [10, 10, 2], 'on_face': {'face': {'contains': [10, 10, 2], 'normal': '+Z'}}, 'hole_type': 'simple', 'dia': 6, 'through_all': True, 'name': 'hole', 'kind': 'hole'}, {'type': 'pattern_rect', 'feature': 'hole', 'dir1': {'axis': 'X', 'count': 3, 'spacing': 15}, 'dir2': {'axis': 'Y', 'count': 1, 'spacing': 15}, 'name': 'pattern', 'kind': 'pattern_rect'}]}, {'id': 'S13c', 'scripted': False, 'why_not': 'sheetmetal base_flange: bend, relief and corner-rule feature data are not implemented', 'ops': [{'type': 'sketch', 'plane': 'XY', 'entities': [{'type': 'rect_2pt', 'p1': [0, 0, 0], 'p2': [100, 60, 0]}], 'dims': True, 'kind': 'sketch'}, {'type': 'sheetmetal', 'action': 'base_flange', 'app': {'thickness': 2, 'bend_radius': 1, 'k_factor': 0.44, 'corner_relief': 'round', 'corner_relief_size': 4, 'corner_gap': 0.5, 'bend_relief': 'default', 'direction': '+Z', 'profile': 'last'}, 'kind': 'sheetmetal'}, {'type': 'hole', 'at': [10, 10, 2], 'on_face': {'face': {'contains': [10, 10, 2], 'normal': '+Z'}}, 'hole_type': 'simple', 'dia': 6, 'through_all': True, 'name': 'hole', 'kind': 'hole'}, {'type': 'pattern_rect', 'feature': 'hole', 'dir1': {'axis': 'X', 'count': 3, 'spacing': 15}, 'dir2': {'axis': 'Y', 'count': 1, 'spacing': 15}, 'name': 'pattern', 'kind': 'pattern_rect'}, {'type': 'app_specific', 'app': 'solidworks', 'op': 'work_plane', 'params': {'plane': 'YZ', 'offset': 50}, 'kind': 'app_specific'}, {'type': 'app_specific', 'app': 'solidworks', 'op': 'mirror', 'params': {'features': ['hole', 'pattern'], 'plane': {'base': 'YZ', 'offset': 50}}, 'kind': 'app_specific'}]}, {'id': 'S13d', 'scripted': False, 'why_not': 'sheetmetal base_flange: bend, relief and corner-rule feature data are not implemented', 'ops': [{'type': 'sketch', 'plane': 'XY', 'entities': [{'type': 'rect_2pt', 'p1': [0, 0, 0], 'p2': [100, 60, 0]}], 'dims': True, 'kind': 'sketch'}, {'type': 'sheetmetal', 'action': 'base_flange', 'app': {'thickness': 2, 'bend_radius': 1, 'k_factor': 0.44, 'corner_relief': 'round', 'corner_relief_size': 4, 'corner_gap': 0.5, 'bend_relief': 'default', 'direction': '+Z', 'profile': 'last'}, 'kind': 'sheetmetal'}, {'type': 'hole', 'at': [10, 10, 2], 'on_face': {'face': {'contains': [10, 10, 2], 'normal': '+Z'}}, 'hole_type': 'simple', 'dia': 6, 'through_all': True, 'name': 'hole', 'kind': 'hole'}, {'type': 'pattern_rect', 'feature': 'hole', 'dir1': {'axis': 'X', 'count': 3, 'spacing': 15}, 'dir2': {'axis': 'Y', 'count': 1, 'spacing': 15}, 'name': 'pattern', 'kind': 'pattern_rect'}, {'type': 'app_specific', 'app': 'solidworks', 'op': 'work_plane', 'params': {'plane': 'YZ', 'offset': 50}, 'kind': 'app_specific'}, {'type': 'app_specific', 'app': 'solidworks', 'op': 'mirror', 'params': {'features': ['hole', 'pattern'], 'plane': {'base': 'YZ', 'offset': 50}}, 'kind': 'app_specific'}, {'type': 'sheetmetal', 'action': 'flat_pattern', 'app': {'save_state': 'folded'}, 'kind': 'sheetmetal'}]}, {'id': 'A01a', 'scripted': True, 'why_not': '', 'ops': [{'type': 'assembly', 'insert': {'recipe': 'P01a', 'at': [0, 0, 0], 'grounded': True, 'name': 'block'}, 'kind': 'assembly'}, {'type': 'assembly', 'insert': {'recipe': 'P02a', 'at': 'off_to_side_default', 'grounded': False, 'name': 'ring'}, 'kind': 'assembly'}]}, {'id': 'A01b', 'scripted': True, 'why_not': '', 'ops': [{'type': 'assembly', 'insert': {'recipe': 'P01a', 'at': [0, 0, 0], 'grounded': True, 'name': 'block'}, 'kind': 'assembly'}, {'type': 'assembly', 'insert': {'recipe': 'P02a', 'at': 'off_to_side_default', 'grounded': False, 'name': 'ring'}, 'kind': 'assembly'}, {'type': 'assembly', 'component': 'block', 'grounded': False, 'kind': 'assembly'}]}, {'id': 'A01c', 'scripted': True, 'why_not': '', 'ops': [{'type': 'assembly', 'insert': {'recipe': 'P01a', 'at': [0, 0, 0], 'grounded': True, 'name': 'block'}, 'kind': 'assembly'}, {'type': 'assembly', 'insert': {'recipe': 'P02a', 'at': 'off_to_side_default', 'grounded': False, 'name': 'ring'}, 'kind': 'assembly'}, {'type': 'assembly', 'component': 'ring', 'grounded': True, 'kind': 'assembly'}]}, {'id': 'A01d', 'scripted': True, 'why_not': '', 'ops': [{'type': 'assembly', 'insert': {'recipe': 'P01a', 'at': [0, 0, 0], 'grounded': True, 'name': 'block'}, 'kind': 'assembly'}, {'type': 'assembly', 'insert': {'recipe': 'P02a', 'at': 'off_to_side_default', 'grounded': False, 'name': 'ring'}, 'kind': 'assembly'}, {'type': 'assembly', 'component': 'ring', 'visible': False, 'kind': 'assembly'}]}, {'id': 'A01e', 'scripted': True, 'why_not': '', 'ops': [{'type': 'assembly', 'insert': {'recipe': 'P01a', 'at': [0, 0, 0], 'grounded': True, 'name': 'block'}, 'kind': 'assembly'}, {'type': 'assembly', 'insert': {'recipe': 'P02a', 'at': 'off_to_side_default', 'grounded': False, 'name': 'ring'}, 'kind': 'assembly'}, {'type': 'assembly', 'component': 'ring', 'suppressed': True, 'kind': 'assembly'}]}, {'id': 'A02a', 'scripted': True, 'why_not': '', 'ops': [{'type': 'assembly', 'insert': {'recipe': 'P01a', 'at': [0, 0, 0], 'grounded': True, 'name': 'block'}, 'kind': 'assembly'}, {'type': 'assembly', 'insert': {'recipe': 'P02a', 'at': 'off_to_side_default', 'grounded': False, 'name': 'ring'}, 'kind': 'assembly'}, {'type': 'assembly', 'constraint': {'type': 'mate', 'a': {'face': {'contains': [25, 0, 0], 'normal': '-Z'}, 'component': 'ring'}, 'b': {'face': {'contains': [0, 0, 10], 'normal': '+Z'}, 'component': 'block'}, 'offset': 0}, 'kind': 'assembly'}]}, {'id': 'A02b', 'scripted': True, 'why_not': '', 'ops': [{'type': 'assembly', 'insert': {'recipe': 'P01a', 'at': [0, 0, 0], 'grounded': True, 'name': 'block'}, 'kind': 'assembly'}, {'type': 'assembly', 'insert': {'recipe': 'P02a', 'at': 'off_to_side_default', 'grounded': False, 'name': 'ring'}, 'kind': 'assembly'}, {'type': 'assembly', 'constraint': {'type': 'mate', 'a': {'face': {'contains': [25, 0, 0], 'normal': '-Z'}, 'component': 'ring'}, 'b': {'face': {'contains': [0, 0, 10], 'normal': '+Z'}, 'component': 'block'}, 'offset': 5}, 'kind': 'assembly'}]}, {'id': 'A03a', 'scripted': True, 'why_not': '', 'ops': [{'type': 'assembly', 'insert': {'recipe': 'P01a', 'at': [0, 0, 0], 'grounded': True, 'name': 'block'}, 'kind': 'assembly'}, {'type': 'assembly', 'insert': {'recipe': 'P02a', 'at': 'off_to_side_default', 'grounded': False, 'name': 'ring'}, 'kind': 'assembly'}, {'type': 'assembly', 'constraint': {'type': 'flush', 'a': {'face': {'contains': [25, 0, 0], 'normal': '-Z'}, 'component': 'ring'}, 'b': {'face': {'contains': [0, 0, 0], 'normal': '-Z'}, 'component': 'block'}, 'offset': 0}, 'kind': 'assembly'}]}, {'id': 'A03b', 'scripted': True, 'why_not': '', 'ops': [{'type': 'assembly', 'insert': {'recipe': 'P01a', 'at': [0, 0, 0], 'grounded': True, 'name': 'block'}, 'kind': 'assembly'}, {'type': 'assembly', 'insert': {'recipe': 'P02a', 'at': 'off_to_side_default', 'grounded': False, 'name': 'ring'}, 'kind': 'assembly'}, {'type': 'assembly', 'constraint': {'type': 'flush', 'a': {'face': {'contains': [25, 0, 0], 'normal': '-Z'}, 'component': 'ring'}, 'b': {'face': {'contains': [0, 0, 0], 'normal': '-Z'}, 'component': 'block'}, 'offset': 5}, 'kind': 'assembly'}]}, {'id': 'A04a', 'scripted': True, 'why_not': '', 'ops': [{'type': 'assembly', 'insert': {'recipe': 'P01a', 'at': [0, 0, 0], 'grounded': True, 'name': 'block'}, 'kind': 'assembly'}, {'type': 'assembly', 'insert': {'recipe': 'P02a', 'at': 'off_to_side_default', 'grounded': False, 'name': 'ring'}, 'kind': 'assembly'}, {'type': 'assembly', 'constraint': {'type': 'angle', 'a': {'face': {'contains': [0, 0, 10], 'normal': '+Z'}, 'component': 'block'}, 'b': {'face': {'contains': [25, 0, 40], 'normal': '+Z'}, 'component': 'ring'}, 'angle': 30}, 'kind': 'assembly'}]}, {'id': 'A04b', 'scripted': True, 'why_not': '', 'ops': [{'type': 'assembly', 'insert': {'recipe': 'P01a', 'at': [0, 0, 0], 'grounded': True, 'name': 'block'}, 'kind': 'assembly'}, {'type': 'assembly', 'insert': {'recipe': 'P02a', 'at': 'off_to_side_default', 'grounded': False, 'name': 'ring'}, 'kind': 'assembly'}, {'type': 'assembly', 'constraint': {'type': 'angle', 'a': {'face': {'contains': [0, 0, 10], 'normal': '+Z'}, 'component': 'block'}, 'b': {'face': {'contains': [25, 0, 40], 'normal': '+Z'}, 'component': 'ring'}, 'angle': 45}, 'kind': 'assembly'}]}, {'id': 'A05a', 'scripted': True, 'why_not': '', 'ops': [{'type': 'assembly', 'insert': {'recipe': 'P03a', 'at': [0, 0, 0], 'grounded': True}, 'kind': 'assembly'}, {'type': 'assembly', 'insert': {'recipe': 'P16a', 'at': 'default'}, 'kind': 'assembly'}, {'type': 'assembly', 'constraint': {'type': 'insert', 'a': {'edge': {'through': [2.5, 0, 0], 'tangent': [0, 1, 0]}, 'component': 'P16a'}, 'b': {'edge': {'through': [2.5, 0, 10], 'tangent': [0, 1, 0]}, 'component': 'P03a'}, 'offset': 0}, 'kind': 'assembly'}]}, {'id': 'A05b', 'scripted': True, 'why_not': '', 'ops': [{'type': 'assembly', 'insert': {'recipe': 'P03a', 'at': [0, 0, 0], 'grounded': True}, 'kind': 'assembly'}, {'type': 'assembly', 'insert': {'recipe': 'P16a', 'at': 'default'}, 'kind': 'assembly'}, {'type': 'assembly', 'constraint': {'type': 'insert', 'a': {'edge': {'through': [2.5, 0, 0], 'tangent': [0, 1, 0]}, 'component': 'P16a'}, 'b': {'edge': {'through': [2.5, 0, 10], 'tangent': [0, 1, 0]}, 'component': 'P03a'}, 'offset': 2}, 'kind': 'assembly'}]}, {'id': 'A06a', 'scripted': False, 'why_not': 'assembly constraint: tangent solution-side selection is not implemented', 'ops': [{'type': 'assembly', 'insert': {'recipe': 'P01a', 'at': [0, 0, 0], 'grounded': True}, 'kind': 'assembly'}, {'type': 'assembly', 'insert': {'recipe': 'P16a', 'at': 'default'}, 'kind': 'assembly'}, {'type': 'assembly', 'constraint': {'type': 'tangent', 'a': {'face': {'contains': [2.5, 0, 10], 'normal': '+X'}, 'component': 'P16a'}, 'b': {'face': {'contains': [0, 0, 10], 'normal': '+Z'}, 'component': 'P01a'}, 'solution': 'outside'}, 'kind': 'assembly'}]}, {'id': 'A06b', 'scripted': False, 'why_not': 'assembly constraint: tangent solution-side selection is not implemented', 'ops': [{'type': 'assembly', 'insert': {'recipe': 'P01a', 'at': [0, 0, 0], 'grounded': True}, 'kind': 'assembly'}, {'type': 'assembly', 'insert': {'recipe': 'P16a', 'at': 'default'}, 'kind': 'assembly'}, {'type': 'assembly', 'constraint': {'type': 'tangent', 'a': {'face': {'contains': [2.5, 0, 10], 'normal': '+X'}, 'component': 'P16a'}, 'b': {'face': {'contains': [0, 0, 10], 'normal': '+Z'}, 'component': 'P01a'}, 'solution': 'inside'}, 'kind': 'assembly'}]}, {'id': 'A07a', 'scripted': True, 'why_not': '', 'ops': [{'type': 'assembly', 'insert': {'recipe': 'P01a', 'at': [0, 0, 0], 'grounded': True, 'name': 'block'}, 'kind': 'assembly'}, {'type': 'assembly', 'insert': {'recipe': 'P02a', 'at': 'off_to_side_default', 'grounded': False, 'name': 'ring'}, 'kind': 'assembly'}, {'type': 'assembly', 'pattern': {'component': 'ring', 'dir1': {'axis': 'X', 'count': 3, 'spacing': 70}, 'dir2': {'axis': 'Y', 'count': 1, 'spacing': 70}}, 'kind': 'assembly'}]}, {'id': 'A07b', 'scripted': True, 'why_not': '', 'ops': [{'type': 'assembly', 'insert': {'recipe': 'P01a', 'at': [0, 0, 0], 'grounded': True, 'name': 'block'}, 'kind': 'assembly'}, {'type': 'assembly', 'insert': {'recipe': 'P02a', 'at': 'off_to_side_default', 'grounded': False, 'name': 'ring'}, 'kind': 'assembly'}, {'type': 'assembly', 'pattern': {'component': 'ring', 'dir1': {'axis': 'X', 'count': 4, 'spacing': 70}, 'dir2': {'axis': 'Y', 'count': 1, 'spacing': 70}}, 'kind': 'assembly'}]}, {'id': 'A08a', 'scripted': False, 'why_not': 'app_specific configuration: native feature/state adapter is not implemented', 'ops': [{'type': 'assembly', 'insert': {'recipe': 'P01a', 'at': [0, 0, 0], 'grounded': True, 'name': 'block'}, 'kind': 'assembly'}, {'type': 'assembly', 'insert': {'recipe': 'P02a', 'at': 'off_to_side_default', 'grounded': False, 'name': 'ring'}, 'kind': 'assembly'}, {'type': 'app_specific', 'app': 'solidworks', 'op': 'configuration', 'params': {'name': 'second', 'suppress': ['ring'], 'active': 'master'}, 'kind': 'app_specific'}]}, {'id': 'A08b', 'scripted': False, 'why_not': 'app_specific configuration: native feature/state adapter is not implemented', 'ops': [{'type': 'assembly', 'insert': {'recipe': 'P01a', 'at': [0, 0, 0], 'grounded': True, 'name': 'block'}, 'kind': 'assembly'}, {'type': 'assembly', 'insert': {'recipe': 'P02a', 'at': 'off_to_side_default', 'grounded': False, 'name': 'ring'}, 'kind': 'assembly'}, {'type': 'app_specific', 'app': 'solidworks', 'op': 'configuration', 'params': {'name': 'second', 'suppress': ['ring'], 'active': 'second'}, 'kind': 'app_specific'}]}, {'id': 'A09a', 'scripted': False, 'why_not': 'app_specific display_state: native feature/state adapter is not implemented', 'ops': [{'type': 'assembly', 'insert': {'recipe': 'P01a', 'at': [0, 0, 0], 'grounded': True, 'name': 'block'}, 'kind': 'assembly'}, {'type': 'assembly', 'insert': {'recipe': 'P02a', 'at': 'off_to_side_default', 'grounded': False, 'name': 'ring'}, 'kind': 'assembly'}, {'type': 'app_specific', 'app': 'solidworks', 'op': 'display_state', 'params': {'name': 'View1', 'hide': ['ring'], 'active': 'Default'}, 'kind': 'app_specific'}]}, {'id': 'A09b', 'scripted': False, 'why_not': 'app_specific display_state: native feature/state adapter is not implemented', 'ops': [{'type': 'assembly', 'insert': {'recipe': 'P01a', 'at': [0, 0, 0], 'grounded': True, 'name': 'block'}, 'kind': 'assembly'}, {'type': 'assembly', 'insert': {'recipe': 'P02a', 'at': 'off_to_side_default', 'grounded': False, 'name': 'ring'}, 'kind': 'assembly'}, {'type': 'app_specific', 'app': 'solidworks', 'op': 'display_state', 'params': {'name': 'View1', 'hide': ['ring'], 'active': 'View1'}, 'kind': 'app_specific'}]}, {'id': 'A10a', 'scripted': True, 'why_not': '', 'ops': [{'type': 'assembly', 'insert': {'recipe': 'P01a', 'at': [0, 0, 0], 'grounded': True, 'name': 'block'}, 'kind': 'assembly'}, {'type': 'assembly', 'insert': {'recipe': 'P02a', 'at': 'off_to_side_default', 'grounded': False, 'name': 'ring'}, 'kind': 'assembly'}, {'type': 'app_specific', 'app': 'solidworks', 'op': 'appearance', 'params': {'target': {'component': 'block'}, 'color': 'blue'}, 'kind': 'app_specific'}]}, {'id': 'A10b', 'scripted': True, 'why_not': '', 'ops': [{'type': 'assembly', 'insert': {'recipe': 'P01a', 'at': [0, 0, 0], 'grounded': True, 'name': 'block'}, 'kind': 'assembly'}, {'type': 'assembly', 'insert': {'recipe': 'P02a', 'at': 'off_to_side_default', 'grounded': False, 'name': 'ring'}, 'kind': 'assembly'}, {'type': 'app_specific', 'app': 'solidworks', 'op': 'appearance', 'params': {'target': {'component': 'block'}, 'color': 'green'}, 'kind': 'app_specific'}]}, {'id': 'D04a', 'scripted': True, 'why_not': '', 'ops': [{'type': 'sketch', 'plane': 'XZ', 'entities': [{'type': 'line', 'a': [0, 0, 0], 'b': [40, 0, 0]}, {'type': 'line', 'a': [40, 0, 0], 'b': [40, 0, 5]}, {'type': 'line', 'a': [40, 0, 5], 'b': [5, 0, 5]}, {'type': 'line', 'a': [5, 0, 5], 'b': [5, 0, 30]}, {'type': 'line', 'a': [5, 0, 30], 'b': [0, 0, 30]}, {'type': 'line', 'a': [0, 0, 30], 'b': [0, 0, 0]}], 'dims': True, 'kind': 'sketch'}, {'type': 'extrude', 'profile': 'last', 'distance': 30, 'direction': '+', 'op': 'new', 'extent': 'distance', 'axis': 'Y', 'kind': 'extrude'}, {'type': 'hole', 'at': [25, 15, 5], 'on_face': {'face': {'contains': [25, 15, 5], 'normal': '+Z'}}, 'hole_type': 'simple', 'dia': 6, 'through_all': True, 'kind': 'hole'}]}, {'id': 'D05a', 'scripted': False, 'why_not': 'drawing: sheet templates, projected views, model dimensions and DXF export adapter are not implemented', 'ops': [{'type': 'drawing', 'model': 'D04a', 'template': 'default_metric', 'title_block': 'default', 'views': [{'type': 'base', 'orientation': 'show_L', 'scale': '1:1'}, {'type': 'projected', 'direction': 'vertical'}, {'type': 'projected', 'direction': 'beside'}], 'dims': True, 'dimensions': [{'type': 'linear', 'value': 40, 'between': [[0, 0, 0], [40, 0, 0]]}, {'type': 'linear', 'value': 30, 'between': [[0, 0, 0], [0, 0, 30]]}, {'type': 'linear', 'value': 5, 'between': [[40, 0, 0], [40, 0, 5]]}, {'type': 'linear', 'value': 25, 'between': [[0, 15, 5], [25, 15, 5]]}], 'export': {'format': 'DXF', 'version': [2018, 2000], 'scale': '1:1', 'text': 'not_exploded'}, 'kind': 'drawing'}]}]
import json
import math
import pathlib
import re
import sys
import time
import zipfile
MM = 0.001
TOL = 1e-07
SUPPORTED = set(SUPPORTED_NAMES)
step = 'setup'
current_identity = 'setup'
BUILDER_VERSION = '2026.11.21.3'
sw_major = 26
api_inputs = ''
call_inputs = ''
mitigations = {}

def record_mitigation(name, primary_failed=False):
    if sw_major < 34:
        return
    counts = mitigations.setdefault(name, dict(count=0))
    counts['count'] += 1
    if primary_failed:
        counts['primary_failed'] = counts.get('primary_failed', 0) + 1
        counts.setdefault('fallback_ok', 0)

def mitigation_text():
    entries = []
    for name, counts in mitigations.items():
        entry = name + '=' + str(counts['count'])
        for key in ('primary_failed', 'fallback_ok'):
            if key in counts:
                entry += ',' + key.replace('_', '-') + '=' + str(counts[key])
        entries.append(entry)
    return 'mitigations: ' + (' '.join(entries) or 'none')

def log_mitigations(folder):
    entry = dict(time=time.strftime('%Y-%m-%dT%H:%M:%S%z'), builder=BUILDER_VERSION, recipe=current_identity, step='recipe complete', Erl=0, **{'Err.Number': 0, 'Err.Description': mitigation_text()})
    with (folder / 'FixtureBuilder.log').open('a', encoding='utf-8') as stream:
        stream.write(json.dumps(entry) + '\n')

def set_step(label):
    global step
    step = current_identity + ': ' + label
    geometric_call = label.startswith(('Create', 'Select', 'MultiSelect', 'InsertSketch', 'Insert3DSketch')) or label in ('ActiveSketch', 'MultiplyTransform')
    if api_inputs and geometric_call:
        step += ' inputs(mm)=' + api_inputs
    if call_inputs and geometric_call:
        step += ' call(m)=' + call_inputs

def create_entity(sm, method, *args):
    global call_inputs, step
    call_inputs = repr(args)
    set_step(method)
    if sw_major < 34:
        return getattr(sm, method)(*args)
    set_step('AddToDB')
    previous = sm.AddToDB
    try:
        set_step('AddToDB')
        sm.AddToDB = True
        record_mitigation('addtodb-always')
        call_inputs += ' AddToDB=True previous=' + str(previous)
        set_step(method)
        return getattr(sm, method)(*args)
    finally:
        saved_step = step
        set_step('AddToDB')
        sm.AddToDB = previous
        step = saved_step

def diagnostic_error(exc):
    return step + ': ' + safe_error(exc)

class NotScripted(Exception):
    pass

class TemplateError(RuntimeError):
    pass

def resolve_template(app, kind):
    override, preference, filename = {'part': (TEMPLATE_PART, swDefaultTemplatePart, 'part.prtdot'), 'assembly': (TEMPLATE_ASSEMBLY, swDefaultTemplateAssembly, 'assem.asmdot'), 'drawing': (TEMPLATE_DRAWING, swDefaultTemplateDrawing, 'drawing.drwdot')}[kind]
    tried = []

    def existing(path):
        tried.append(str(path))
        return pathlib.Path(path).is_file()
    if override:
        if existing(override):
            return override
    set_step('GetUserPreferenceStringValue')
    default = app.GetUserPreferenceStringValue(preference)
    if default and existing(default):
        return default
    set_step('GetUserPreferenceStringValue')
    folders = [p.strip() for p in app.GetUserPreferenceStringValue(swFileLocationsDocumentTemplates).split(';') if p.strip()]
    install = pathlib.Path(app.GetExecutablePath())
    if install.suffix.lower() == '.exe':
        install = install.parent
    set_step('GetCurrentLanguage')
    language = install / 'lang' / app.GetCurrentLanguage()
    folders += [language, language / 'Tutorial']
    for folder in folders:
        folder = pathlib.Path(folder)
        canonical = folder / filename
        if existing(canonical):
            return str(canonical)
        pattern = '*' + pathlib.Path(filename).suffix
        tried.append(str(folder / pattern))
        for path in sorted(folder.glob(pattern)):
            if path != canonical and existing(path):
                return str(path)
    raise TemplateError(kind.capitalize() + ' template unavailable. Paths tried: ' + '; '.join(tried))

def xyz(p):
    return tuple((float(x) * MM for x in (list(p) + [0, 0, 0])[:3]))

def check(value, message):
    if value is None or value is False:
        raise RuntimeError(message)
    return value

def axis(value):
    sign = -1 if value.startswith('-') else 1
    return tuple((sign if c == value[-1] else 0 for c in 'XYZ'))

def plane_parameters(plane):
    if isinstance(plane, str):
        return (plane, 0)
    if 'base' in plane:
        return (plane['base'], plane.get('offset', 0))
    normal = plane.get('normal')
    if normal not in ('X', 'Y', 'Z'):
        raise NotScripted('only axis-aligned reference planes are implemented')
    origin = plane.get('origin', [0, 0, 0])
    return ({'X': 'YZ', 'Y': 'XZ', 'Z': 'XY'}[normal], origin['XYZ'.index(normal)])
PLANE_MAP = {'XY': ((0, 1), (1, 1)), 'XZ': ((0, 1), (2, -1)), 'YZ': ((2, -1), (1, 1))}

def plane_map(plane, model):
    return tuple((model[index] * sign + 0.0 for index, sign in PLANE_MAP[plane])) + (0.0,)

def matrix_usable(m):
    """IMathTransform.ArrayData: rotation 0-8, translation 9-11, scale 12."""
    if m is None or len(m) < 13 or (not all((math.isfinite(v) for v in m[:13]))):
        return False
    rows = [m[0:3], m[3:6], m[6:9]]
    for i in range(3):
        for j in range(3):
            dot = sum((a * b for a, b in zip(rows[i], rows[j])))
            if abs(dot - (1 if i == j else 0)) > 1e-06:
                return False
    return abs(m[12]) > 1e-09

def matrix_point(m, p):
    """Row-vector convention: local = (p x R) * scale + translation."""
    return tuple(((p[0] * m[j] + p[1] * m[3 + j] + p[2] * m[6 + j]) * m[12] + m[9 + j] for j in range(3)))

def arc_middle(ent):
    if 'through' in ent:
        return ent['through']
    if not all((k in ent for k in ('a', 'b', 'c', 'r'))):
        raise NotScripted('arc needs endpoints and through-point or centre/radius')
    a, b, c = (ent['a'], ent['b'], ent['c'])
    u = [a[i] - c[i] for i in range(3)]
    v = [b[i] - c[i] for i in range(3)]
    mid = [u[i] + v[i] for i in range(3)]
    length = math.sqrt(sum((x * x for x in mid)))
    if length < TOL:
        raise NotScripted('semicircular arc requires a through-point')
    return [c[i] + mid[i] * ent['r'] / length for i in range(3)]

def api_interface(obj, name):
    """Query the documented COM interface using the installed type library's IID."""
    import pythoncom
    from win32com.client import dynamic
    set_step('GetContainingTypeLib')
    library, _ = obj._oleobj_.GetTypeInfo().GetContainingTypeLib()
    for candidate in ('I' + name, name):
        set_step('GetTypeInfoCount')
        for index in range(library.GetTypeInfoCount()):
            set_step('GetDocumentation')
            if library.GetDocumentation(index)[0] != candidate:
                continue
            set_step('GetTypeAttr')
            attributes = library.GetTypeInfo(index).GetTypeAttr()
            if attributes.typekind == 4:
                set_step('Dispatch')
                return dynamic.Dispatch(obj._oleobj_.QueryInterface(attributes[0], pythoncom.IID_IDispatch))
    raise RuntimeError('SolidWorks interface unavailable: ' + name)

def resolve(doc, selector):
    """Search actual body topology; names, selection IDs and traversal order are irrelevant."""
    hits = []
    part = api_interface(doc, 'PartDoc')
    set_step('GetBodies2')
    for body in part.GetBodies2(0, False) or ():
        if 'face' in selector:
            query = selector['face']
            point = xyz(query['contains'])
            desired = axis(query['normal'])
            set_step('GetFaces')
            for entity in body.GetFaces() or ():
                set_step('GetClosestPointOn')
                close = entity.GetClosestPointOn(*point)
                set_step('Normal')
                normal = entity.Normal
                if close and normal and (math.dist(close[:3], point) <= TOL) and (math.dist(normal, desired) <= 1e-06):
                    hits.append(entity)
        elif 'edge' in selector:
            query = selector['edge']
            point = xyz(query['through'])
            desired = query.get('tangent') or axis(query['dir'])
            set_step('GetEdges')
            for entity in body.GetEdges() or ():
                set_step('GetClosestPointOn')
                close = entity.GetClosestPointOn(*point)
                if not close or math.dist(close[:3], point) > TOL:
                    continue
                set_step('GetCurve')
                curve = entity.GetCurve()
                set_step('Evaluate2')
                tangent = curve.Evaluate2(close[3], 1)[3:6]
                length = math.sqrt(sum((t * t for t in tangent)))
                if length and abs(sum((a * b for a, b in zip(tangent, desired))) / length) >= 1 - 1e-06:
                    hits.append(entity)
        elif 'vertex' in selector:
            point = xyz(selector['vertex'])
            seen = set()
            set_step('GetEdges')
            for edge in body.GetEdges() or ():
                set_step('GetStartVertex')
                for entity in (edge.GetStartVertex(), edge.GetEndVertex()):
                    set_step('GetPoint')
                    if entity is not None and tuple(entity.GetPoint()) not in seen:
                        set_step('GetPoint')
                        seen.add(tuple(entity.GetPoint()))
                        set_step('GetPoint')
                        if math.dist(entity.GetPoint(), point) <= TOL:
                            hits.append(entity)
    if len(hits) != 1:
        raise RuntimeError('geometric selector matched %d entities' % len(hits))
    return hits[0]

def select(doc, entity, append=False, mark=0, topology=True):
    if topology:
        entity = api_interface(entity, 'Entity')
    set_step('CreateSelectData')
    data = doc.SelectionManager.CreateSelectData()
    set_step('Mark')
    data.Mark = mark
    try:
        set_step('Select4')
        selected = entity.Select4(append, data)
    except Exception:
        if not (topology and sw_major >= 34):
            raise
        selected = False
    if not selected and topology and (sw_major >= 34):
        import pythoncom
        from win32com.client import VARIANT
        record_mitigation('select4->multiselect2', primary_failed=True)
        set_step('GetSelectedObjectCount2')
        before = doc.SelectionManager.GetSelectedObjectCount2(-1) if append else 0
        set_step('MultiSelect2')
        selected = doc.Extension.MultiSelect2(VARIANT(pythoncom.VT_ARRAY | pythoncom.VT_DISPATCH, (entity,)), append, data) == 1
        if not selected and append:
            selected = append_count_confirms(doc, before)
        if selected:
            mitigations['select4->multiselect2']['fallback_ok'] += 1
    check(selected, 'entity selection failed: append=%s mark=%s' % (append, mark))

def append_count_confirms(doc, before):
    """An appending MultiSelect2 may report the whole selection count, not 1.

    Field evidence (revision 34.4.0): the first entity (append=False) returned 1,
    every appended second entity failed the "== 1" test. Accept it when the
    selection grew by exactly the one entity."""
    global call_inputs
    record_mitigation('multiselect2-append-count', primary_failed=True)
    set_step('GetSelectedObjectCount2')
    after = doc.SelectionManager.GetSelectedObjectCount2(-1)
    call_inputs += ' selected-before=%d after=%d' % (before, after)
    set_step('MultiSelect2')
    if after != before + 1:
        return False
    if sw_major >= 34:
        mitigations['multiselect2-append-count']['fallback_ok'] += 1
    return True

def selection_summary(doc):
    """What the feature call saw, for a feature API that returns nothing."""
    global step
    saved = step
    set_step('SelectionManager')
    manager = doc.SelectionManager
    set_step('GetSelectedObjectCount2')
    summary = ' (selected=%d mark0=%d mark1=%d)' % tuple((manager.GetSelectedObjectCount2(m) for m in (-1, 0, 1)))
    step = saved
    return summary

def operation(op):
    return op.get('operation', op.get('op_type', op.get('boolean', op.get('op', 'new'))))

def preflight(design):
    if not design['scripted']:
        raise NotScripted(design['why_not'] or 'recipe marked not scripted')
    for op in design['ops']:
        kind = op['kind']
        if kind not in SUPPORTED:
            reason = {'thread': 'thread: thread-profile library and cosmetic thread callout adapter are not implemented', 'sheetmetal': 'sheetmetal ' + op.get('action', 'unknown') + ': bend, relief and corner-rule feature data are not implemented', 'assembly': 'assembly: component document loading, scoped topology and mate solver adapter are not implemented', 'drawing': 'drawing: sheet templates, projected views, model dimensions and DXF export adapter are not implemented'}
            raise NotScripted(reason.get(kind, kind + ': SolidWorks 2018 adapter is not implemented'))

        def inspect(value):
            if isinstance(value, dict):
                if ('edge' in value or 'face' in value) and ('body' in value or ('component' in value and kind != 'assembly')):
                    raise NotScripted('scoped geometric selectors are not implemented')
                if 'edge' in value and 'tangent' in value['edge'] and (kind != 'assembly'):
                    raise NotScripted('nonaxial edge tangent selectors are not implemented')
                for item in value.values():
                    inspect(item)
            elif isinstance(value, list):
                for item in value:
                    inspect(item)
        inspect(op)
        if kind == 'assembly':
            if 'insert' in op:
                insertion = op['insert']
                if 'recipe' not in insertion:
                    raise NotScripted('assembly insert: only packaged recipe components are implemented')
                position = insertion.get('at', 'default')
                if isinstance(position, str) and position not in ('default', 'off_to_side_default'):
                    raise NotScripted('assembly insert: unsupported component placement')
            elif 'constraint' in op:
                if op['constraint']['type'] not in ('mate', 'flush', 'angle', 'insert'):
                    raise NotScripted('assembly constraint: tangent solution-side selection is not implemented')
                if any(('component' not in op['constraint'][k] for k in ('a', 'b'))):
                    raise NotScripted('assembly constraint: requires two component-scoped selectors')
            elif 'pattern' in op:
                pattern = op['pattern']
                if 'dir1' not in pattern or any((pattern[k].get('axis') not in ('X', 'Y', 'Z', '-X', '-Y', '-Z') for k in ('dir1', 'dir2') if k in pattern)):
                    raise NotScripted('assembly pattern: only rectangular world-axis patterns are implemented')
            elif not ('component' in op and any((k in op for k in ('grounded', 'visible', 'suppressed')))):
                raise NotScripted('assembly: unsupported component state action')
        if kind == 'app_specific':
            if op.get('app') != 'solidworks' or op.get('op') not in ('sketch3d', 'work_plane', 'mirror', 'appearance'):
                raise NotScripted('app_specific ' + op.get('op', 'unknown') + ': native feature/state adapter is not implemented')
            if op['op'] == 'appearance':
                if op['params'].get('color') not in ('red', 'green', 'blue'):
                    raise NotScripted('appearance: only explicit red, green and blue colors are implemented')
            if op['op'] == 'sketch3d':
                if any((e.get('type') not in ('line', 'point') for e in op['params']['entities'])):
                    raise NotScripted('sketch3d: only line and point entities are implemented')
            if op['op'] in ('work_plane', 'mirror'):
                plane_parameters(op['params'].get('plane', 'XY'))
        if kind == 'hole':
            if not all((k in op for k in ('at', 'on_face', 'hole_type', 'dia'))):
                raise NotScripted('hole: requires explicit positions, planar support face, type and diameter')
            if op['hole_type'] not in ('simple', 'counterbore', 'countersink'):
                raise NotScripted('hole: unsupported Hole Wizard subtype ' + op['hole_type'])
            if op.get('to_face') or not (op.get('through_all') or 'depth' in op):
                raise NotScripted('hole: only blind and through-all end conditions are implemented')
            if op.get('tip', 'flat') not in ('flat', 'angle'):
                raise NotScripted('hole: unsupported drill tip')
        if kind == 'fillet_variable':
            if not all((k in op for k in ('edge', 'r_start', 'r_end'))):
                raise NotScripted('fillet_variable: requires an edge and two endpoint radii')
            if op.get('intermediate_points'):
                raise NotScripted('fillet_variable: intermediate control-point references are not implemented')
            if op.get('transition', 'default') not in ('default', 'smooth', 'straight'):
                raise NotScripted('fillet_variable: unsupported transition type')
        if kind in ('pattern_rect', 'pattern_circ'):
            if 'feature' not in op:
                raise NotScripted(kind + ': requires a named seed feature')
            directions = [op[k] for k in ('dir1', 'dir2') if k in op] if kind == 'pattern_rect' else [op]
            if not directions or any((d.get('axis') not in ('X', 'Y', 'Z', '-X', '-Y', '-Z') for d in directions)):
                raise NotScripted(kind + ': only world-axis directions are implemented')
        if any((key.endswith('_expression') for key in op)):
            raise NotScripted('driving parameter expressions are not implemented')
        if kind in ('extrude', 'revolve') and operation(op) == 'intersect':
            raise NotScripted('intersection feature operation is not implemented')
        if kind == 'extrude' and op.get('direction') == 'two_sides':
            raise NotScripted('independent two-sided extrusion distances are not implemented')
        if kind == 'fillet' and 'groups' in op:
            raise NotScripted('multiple fillet radius groups are not implemented')
        if kind == 'sketch':
            plane_parameters(op.get('plane', 'XY'))
            for ent in op.get('entities', []):
                typ = ent.get('type', ent.get('kind', next(iter(ent), '')))
                if typ not in ('rect_center', 'rect_2pt', 'circle', 'line', 'point', 'arc'):
                    raise NotScripted('unsupported sketch entity: ' + typ)
                if typ == 'arc':
                    arc_middle(ent.get(typ, ent))
        if kind == 'extrude' and op.get('extent', 'distance') not in ('distance', 'through_all'):
            raise NotScripted('extrude to_face requires an end-condition reference adapter')
        if kind == 'chamfer' and op.get('ref_face'):
            raise NotScripted('chamfer reference-face orientation is not implemented')
        if kind == 'revolve' and op.get('axis', 'Z') not in ('X', 'Y', 'Z'):
            raise NotScripted('revolve reference axis must be a world axis')
        if kind in ('extrude', 'revolve', 'sweep', 'loft'):
            refs = op.get('profiles', [op.get('profile', 'last'), op.get('path', 'last')])
            if any((isinstance(r, (dict, list)) for r in refs)):
                raise NotScripted('explicit sketch-region references require a contour adapter')

def placement(value):
    if value == 'off_to_side_default':
        value = [100, 0, 0]
    elif value == 'default':
        value = [0, 0, 0]
    return (1, 0, 0, 0, 1, 0, 0, 0, 1, *xyz(value), 1, 0, 0, 0)

def mate_arguments(constraint, concentric=False):
    typ = constraint['type']
    offset = constraint.get('offset', 0) * MM
    kind = 1 if concentric else 6 if typ == 'angle' else 5 if offset else 0
    align = 0 if typ == 'flush' else 1
    if concentric or typ == 'angle':
        align = 2
    angle = math.radians(constraint.get('angle', 0))
    return (kind, align, False, offset, offset, offset, 1, 1, angle, angle, angle, False, False, 0)

def hole_arguments(op):
    typ = op['hole_type']
    values = [-1.0] * 12
    tip = math.radians(op.get('tip_angle', 118) if op.get('tip', 'flat') == 'angle' else 180)
    if typ == 'simple':
        generic, fastener = (2, 144)
        values[:6] = [0, tip, 0, 0, 0, 0]
    elif typ == 'counterbore':
        generic, fastener = (0, 139)
        values[:11] = [op['cb_dia'] * MM, op['cb_depth'] * MM, 0, 0, tip, 0, 0, 0, 0, 0, 0]
    else:
        generic, fastener = (1, 140)
        values[:9] = [op['cs_dia'] * MM, math.radians(op['cs_angle']), 0, 0, tip, 0, 0, -1, 0]
    return (generic, 8, fastener, 'M5', 1 if op.get('through_all') else 0, op['dia'] * MM, op.get('depth', 0) * MM, -1, *values, '', False, False, True, False, False, False)

def chamfer_arguments(op, major=26):
    mode = op.get('mode', 'distance')
    options = 4 | (1 if op.get('flip') else 0)
    if mode == 'two_distances':
        if major >= 34:
            return (options, 2, op['d1'] * MM, 0, op['d2'] * MM, op['d1'] * MM, op['d2'] * MM, 0)
        return (options, 2, 0, 0, 0, op['d1'] * MM, op['d2'] * MM, 0)
    return (options, 1, op['d1'] * MM, math.radians(op.get('angle', 45)), 0, 0, 0, 0)

def double_array(values):
    import pythoncom
    from win32com.client import VARIANT
    return VARIANT(pythoncom.VT_ARRAY | pythoncom.VT_R8, tuple(values))

def endpoint_radii(edge, op):
    set_step('GetStartVertex')
    vertices = [edge.GetStartVertex(), edge.GetEndVertex()]
    if any((v is None for v in vertices)):
        raise RuntimeError('variable fillet requires two edge vertices')
    parameters = [op['r_start'], op['r_end']]
    radii = []
    for vertex in vertices:
        set_step('GetPoint')
        matches = [p for p in parameters if math.dist(vertex.GetPoint(), xyz(p['at'])) <= TOL]
        if len(matches) != 1:
            raise RuntimeError('variable fillet radius position must match one edge endpoint')
        radii.append(matches[0]['r'] * MM)
    set_step('GetPoint')
    if math.dist(vertices[0].GetPoint(), vertices[1].GetPoint()) <= TOL:
        raise RuntimeError('variable fillet needs distinct endpoints')
    return double_array(radii)

class Builder:

    def __init__(self, app, doc, folder=None):
        self.app, self.doc = (app, doc)
        self.folder = folder
        self.loaded = []
        self.components = {}
        self.refs = {}
        self.last = None
        self.index = 0
        self.three_d = False
        self.sketch_plane = ''
        self.matrix_logged = False

    def reference(self, name):
        return self.last if name in (None, 'last') else self.refs[name]

    def dimension(self, segment, value, position):
        set_step('ClearSelection2')
        self.doc.ClearSelection2(True)
        set_step('Select4')
        check(segment.Select4(False, None), 'dimension segment selection failed')
        set_step('AddDimension2')
        dim = check(self.doc.AddDimension2(*position), 'dimension creation failed')
        set_step('SystemValue')
        check(dim.GetDimension2(0), 'dimension value unavailable').SystemValue = value

    def point(self, point):
        if self.three_d:
            return xyz(point)
        set_step('ModelToSketchTransform')
        transform = self.doc.SketchManager.ActiveSketch.ModelToSketchTransform
        set_step('GetMathUtility')
        utility = self.app.GetMathUtility()
        set_step('CreatePoint')
        math_point = check(utility.CreatePoint(double_array(xyz(point))), 'math point creation failed')
        set_step('MultiplyTransform')
        transformed = check(math_point.MultiplyTransform(transform), 'math point transform failed')
        set_step('ArrayData')
        values = transformed.ArrayData
        if sw_major >= 34:
            record_mitigation('arraydata-copy-always')
            values = tuple((float(v) for v in values))[:3]
            model = xyz(point)
            if values == (0.0, 0.0, 0.0) and any(model):
                return self.recover_point(model, transform)
        return tuple(values)

    def recover_point(self, model, transform):
        """Revision 34.4.0 returned (0,0,0) for every transformed sketch point.

        A non-zero model point that maps to exactly zero is only genuine at the
        sketch origin. Otherwise use the transform's own matrix, then the exact
        default-plane mapping; never draw a face sketch at its origin."""
        planar = self.sketch_plane in PLANE_MAP
        mapped = plane_map(self.sketch_plane, model) if planar else None
        if planar and math.hypot(mapped[0], mapped[1]) <= 1e-12:
            return mapped
        record_mitigation('localpoint-zero-detected')
        matrix = None
        try:
            set_step('ArrayData')
            matrix = tuple((float(v) for v in transform.ArrayData))
        except Exception:
            matrix = None
        note = 'model(m)=%s plane=%s' % (','.join(('%.9g' % v for v in model)), self.sketch_plane)
        if not self.matrix_logged:
            note += ' matrix=' + (','.join(('%.9g' % v for v in matrix)) if matrix else 'unavailable')
            self.matrix_logged = True
        local = matrix_point(matrix, model) if matrix_usable(matrix) else None
        if local is not None and planar and (math.dist(local[:2], mapped[:2]) > 1e-09):
            record_mitigation('localpoint-matrix-mismatch')
            note += ' matrix-result=%s planemap=%s' % (','.join(('%.9g' % v for v in local)), ','.join(('%.9g' % v for v in mapped)))
            local = None
        if local is not None:
            record_mitigation('localpoint-matrix')
            self.note('localpoint-matrix ' + note)
            return local
        if planar:
            record_mitigation('localpoint-planemap')
            self.note('localpoint-planemap ' + note)
            return mapped
        self.note('localpoint-refused ' + note)
        raise RuntimeError('sketch on a model face: SolidWorks returned (0,0,0) sketch coordinates for model point ' + ','.join(('%.9g' % v for v in model)) + ' m and its ModelToSketchTransform matrix is unusable; refusing to draw at the sketch origin')

    def note(self, text):
        if sw_major >= 34 and self.folder is not None:
            entry = dict(time=time.strftime('%Y-%m-%dT%H:%M:%S%z'), builder=BUILDER_VERSION, recipe=current_identity, step='LocalPoint', Erl=0, **{'Err.Number': 0, 'Err.Description': text})
            with (self.folder / 'FixtureBuilder.log').open('a', encoding='utf-8') as stream:
                stream.write(json.dumps(entry) + '\n')

    def sketch(self, op):
        doc = self.doc
        self.three_d = op.get('three_d', False)
        set_step('ClearSelection2')
        doc.ClearSelection2(True)
        self.sketch_plane = ''
        if op.get('three_d'):
            set_step('Insert3DSketch')
            doc.SketchManager.Insert3DSketch(True)
        elif op.get('on_face'):
            self.sketch_plane = 'face'
            select(doc, resolve(doc, op['on_face']))
        else:
            planes = []
            set_step('FirstFeature')
            feature = doc.FirstFeature()
            while feature is not None:
                set_step('GetTypeName2')
                if feature.GetTypeName2() == 'RefPlane':
                    planes.append(feature)
                set_step('GetNextFeature')
                feature = feature.GetNextFeature()
            plane_name, offset = plane_parameters(op.get('plane', 'XY'))
            self.sketch_plane = plane_name
            plane = planes[{'XY': 0, 'XZ': 1, 'YZ': 2}[plane_name]]
            set_step('Select2')
            check(plane.Select2(False, 0), 'plane selection failed')
            if offset:
                set_step('InsertRefPlane')
                check(doc.FeatureManager.InsertRefPlane(8, offset * MM, 0, 0, 0, 0), 'reference plane creation failed')
                set_step('ClearSelection2')
                doc.ClearSelection2(True)
                set_step('Select2')
                check(doc.FeatureByPositionReverse(0).Select2(False, 0), 'offset plane selection failed')
        set_step('SketchManager')
        sm = doc.SketchManager
        if not op.get('three_d'):
            set_step('InsertSketch')
            sm.InsertSketch(True)
        set_step('ActiveSketch')
        active = check(sm.ActiveSketch, 'sketch creation failed')
        for ent in op.get('entities', []):
            kind = ent.get('type', ent.get('kind', next(iter(ent))))
            ent = ent.get(kind, ent)
            if kind in ('rect_center', 'rect_2pt'):
                if kind == 'rect_center':
                    c = self.point(ent['c'])
                    w = ent['w'] * MM
                    h = ent['h'] * MM
                    p, q = ((c[0] - w / 2, c[1] - h / 2, 0), (c[0] + w / 2, c[1] + h / 2, 0))
                else:
                    p, q = (self.point(ent['p1']), self.point(ent['p2']))
                segments = check(create_entity(sm, 'CreateCornerRectangle', *p, *q), 'rectangle creation failed')
                if op.get('dims', True):
                    self.dimension(segments[0], abs(q[0] - p[0]), (q[0], p[1] - 0.005, 0))
                    self.dimension(segments[1], abs(q[1] - p[1]), (q[0] + 0.005, q[1], 0))
            elif kind == 'circle':
                c = self.point(ent['c'])
                r = ent['r'] * MM
                segment = check(create_entity(sm, 'CreateCircleByRadius', *c, r), 'circle creation failed')
                if op.get('dims', True):
                    self.dimension(segment, 2 * r, (c[0] + r, c[1] + r, c[2]))
            elif kind == 'line':
                p, q = (self.point(ent['a']), self.point(ent['b']))
                segment = check(create_entity(sm, 'CreateLine', *p, *q), 'line creation failed')
                set_step('ConstructionGeometry')
                segment.ConstructionGeometry = ent.get('construction', False)
                if op.get('dims', True):
                    self.dimension(segment, math.dist(p, q), q)
            elif kind == 'point':
                p = self.point(ent['p'])
                check(create_entity(sm, 'CreatePoint', *p), 'point creation failed')
            elif kind == 'arc':
                a, b, middle = (self.point(ent['a']), self.point(ent['b']), self.point(arc_middle(ent)))
                segment = check(create_entity(sm, 'Create3PointArc', *a, *b, *middle), 'arc creation failed')
                if op.get('dims', True) and 'r' in ent:
                    self.dimension(segment, ent['r'] * MM, middle)
        set_step('ClearSelection2')
        doc.ClearSelection2(True)
        if op.get('three_d'):
            set_step('Insert3DSketch')
            sm.Insert3DSketch(True)
        else:
            set_step('InsertSketch')
            sm.InsertSketch(True)
        set_step('FeatureByPositionReverse')
        return check(doc.FeatureByPositionReverse(0), 'closed sketch feature missing')

    def world_axis(self, direction):
        doc = self.doc
        set_step('ClearSelection2')
        doc.ClearSelection2(True)
        set_step('SketchManager')
        sm = doc.SketchManager
        set_step('Insert3DSketch')
        sm.Insert3DSketch(True)
        set_step('CreateLine')
        segment = check(sm.CreateLine(0, 0, 0, *[v * 0.01 for v in axis(direction)]), 'axis line failed')
        set_step('ConstructionGeometry')
        segment.ConstructionGeometry = True
        set_step('Insert3DSketch')
        sm.Insert3DSketch(True)
        set_step('ClearSelection2')
        doc.ClearSelection2(True)
        select(doc, segment, topology=False)
        set_step('InsertAxis2')
        check(doc.InsertAxis2(True), 'reference axis creation failed')
        set_step('FeatureByPositionReverse')
        return check(doc.FeatureByPositionReverse(0), 'reference axis missing')

    def reference_plane(self, value):
        plane, offset = plane_parameters(value)
        planes = []
        set_step('FirstFeature')
        feature = self.doc.FirstFeature()
        while feature is not None:
            set_step('GetTypeName2')
            if feature.GetTypeName2() == 'RefPlane':
                planes.append(feature)
            set_step('GetNextFeature')
            feature = feature.GetNextFeature()
        feature = planes[{'XY': 0, 'XZ': 1, 'YZ': 2}[plane]]
        set_step('ClearSelection2')
        self.doc.ClearSelection2(True)
        set_step('Select2')
        check(feature.Select2(False, 0), 'plane selection failed')
        if offset:
            set_step('InsertRefPlane')
            check(self.doc.FeatureManager.InsertRefPlane(8, offset * MM, 0, 0, 0, 0), 'reference plane creation failed')
            set_step('FeatureByPositionReverse')
            feature = check(self.doc.FeatureByPositionReverse(0), 'reference plane feature missing')
        return feature

    def component_entity(self, query):
        component = self.components[query['component']]
        set_step('GetModelDoc2')
        model = check(component.GetModelDoc2(), 'component model is not loaded')
        entity = resolve(model, {k: v for k, v in query.items() if k != 'component'})
        set_step('GetCorrespondingEntity')
        return check(component.GetCorrespondingEntity(entity), 'component entity mapping failed')

    def add_mate(self, constraint):
        import pythoncom
        from win32com.client import VARIANT
        assembly = api_interface(self.doc, 'AssemblyDoc')
        feature = None
        for concentric in [True, False] if constraint['type'] == 'insert' else [False]:
            set_step('ClearSelection2')
            self.doc.ClearSelection2(True)
            for i, key in enumerate(('a', 'b')):
                select(self.doc, self.component_entity(constraint[key]), i > 0, 1)
            errors = VARIANT(pythoncom.VT_BYREF | pythoncom.VT_I4, 0)
            set_step('AddMate5')
            feature = assembly.AddMate5(*mate_arguments(constraint, concentric), errors)
            if errors.value:
                raise RuntimeError('SolidWorks AddMate5 error %s' % errors.value)
            check(feature, 'mate API returned no mate')
        return feature

    def assembly(self, op):
        doc = self.doc
        assembly = api_interface(doc, 'AssemblyDoc')
        if 'insert' in op:
            import pythoncom
            from win32com.client import VARIANT
            insertion = op['insert']
            name = insertion.get('name', insertion['recipe'])
            path = self.folder / (insertion['recipe'] + '.sldprt')
            errors = VARIANT(pythoncom.VT_BYREF | pythoncom.VT_I4, 0)
            warnings = VARIANT(pythoncom.VT_BYREF | pythoncom.VT_I4, 0)
            set_step('OpenDoc6')
            model = self.app.OpenDoc6(str(path), 1, 1, '', errors, warnings)
            if errors.value:
                raise RuntimeError('SolidWorks component OpenDoc6 error %s' % errors.value)
            model = check(model, 'component document unavailable')
            set_step('GetTitle')
            self.loaded.append(model.GetTitle())
            errors.value = 0
            set_step('ActivateDoc3')
            check(self.app.ActivateDoc3(doc.GetTitle(), False, swRebuildActiveDoc, errors), 'assembly activation failed')
            if errors.value:
                raise RuntimeError('SolidWorks ActivateDoc3 error %s' % errors.value)
            set_step('AddComponent5')
            component = check(assembly.AddComponent5(str(path), 0, '', False, '', 0, 0, 0), 'component insertion failed')
            set_step('CreateTransform')
            transform = self.app.GetMathUtility().CreateTransform(double_array(placement(insertion.get('at', 'default'))))
            set_step('Transform2')
            component.Transform2 = check(transform, 'component transform creation failed')
            self.components[name] = component
            self.component_state(component, {'grounded': insertion.get('grounded', False)})
            return component
        if 'constraint' in op:
            return self.add_mate(op['constraint'])
        if 'pattern' in op:
            pattern = op['pattern']
            directions = [pattern[k] for k in ('dir1', 'dir2') if k in pattern]
            axes = [self.world_axis(d['axis']) for d in directions]
            set_step('ClearSelection2')
            doc.ClearSelection2(True)
            component = self.components[pattern['component']]
            set_step('CreateSelectData')
            data = doc.SelectionManager.CreateSelectData()
            set_step('Mark')
            data.Mark = 1
            set_step('Select4')
            check(component.Select4(False, data, False), 'component pattern selection failed')
            for i, a in enumerate(axes):
                set_step('Select2')
                check(a.Select2(True, 2 if i == 0 else 4), 'component pattern axis selection failed')
            a = pattern['dir1']
            b = pattern.get('dir2', {'count': 1, 'spacing': 0})
            set_step('FeatureLinearPattern3')
            return doc.FeatureManager.FeatureLinearPattern3(a['count'], a['spacing'] * MM, b['count'], b['spacing'] * MM, False, False, '', '', False, False)
        component = self.components[op['component']]
        self.component_state(component, op)
        return component

    def component_state(self, component, state):
        set_step('ClearSelection2')
        self.doc.ClearSelection2(True)
        if 'grounded' in state:
            assembly = api_interface(self.doc, 'AssemblyDoc')
            set_step('Select4')
            check(component.Select4(False, None, False), 'component selection failed')
            if state['grounded']:
                set_step('FixComponent')
                assembly.FixComponent()
            else:
                set_step('UnfixComponent')
                assembly.UnfixComponent()
        if 'visible' in state:
            set_step('Visible')
            component.Visible = 1 if state['visible'] else 0
        if 'suppressed' in state:
            set_step('SetSuppression2')
            if component.SetSuppression2(0 if state['suppressed'] else 2) != 0:
                raise RuntimeError('component suppression failed')

    def apply(self, op):
        global api_inputs, call_inputs
        api_inputs = json.dumps(op, sort_keys=True)
        call_inputs = ''
        set_step('FeatureManager')
        doc, fm = (self.doc, self.doc.FeatureManager)
        kind = op['kind']
        if kind == 'assembly':
            feature = self.assembly(op)
        elif kind == 'sketch':
            feature = self.sketch(op)
        else:
            set_step('ClearSelection2')
            doc.ClearSelection2(True)
            if kind in ('extrude', 'revolve'):
                profile = self.reference(op.get('profile', 'last'))
                set_step('Select2')
                check(profile.Select2(False, 0), 'profile selection failed')
            if kind == 'extrude':
                depth = float(op.get('distance', 1)) * MM
                end = 1 if op.get('extent') == 'through_all' else 6 if op.get('direction') == 'sym' else 0
                reverse = op.get('direction') == '-'
                if operation(op) == 'cut':
                    set_step('FeatureCut4')
                    feature = fm.FeatureCut4(True, False, reverse, end, 0, depth, depth, False, False, False, False, 0.0, 0.0, False, False, False, False, False, True, True, True, True, False, 0, 0.0, False, False)
                else:
                    set_step('FeatureExtrusion3')
                    feature = fm.FeatureExtrusion3(True, False, reverse, end, 0, depth, depth, False, False, False, False, 0.0, 0.0, False, False, False, False, operation(op) != 'new', True, True, 0, 0.0, False)
            elif kind == 'revolve':
                revolution_axis = self.world_axis(op.get('axis', 'Z'))
                set_step('ClearSelection2')
                doc.ClearSelection2(True)
                set_step('Select2')
                check(profile.Select2(False, 0), 'revolve profile selection failed')
                set_step('Select2')
                check(revolution_axis.Select2(True, 16), 'revolve axis selection failed')
                set_step('FeatureRevolve2')
                feature = fm.FeatureRevolve2(True, True, False, operation(op) == 'cut', False, False, 0, 0, math.radians(op.get('angle', 360)), 0.0, False, False, 0.0, 0.0, 0, 0.0, 0.0, operation(op) != 'new', True, True)
            elif kind == 'hole':
                face = resolve(doc, op['on_face'])
                normal = axis(op['on_face']['face']['normal'])
                points = op['at'] if isinstance(op['at'][0], (list, tuple)) else [op['at']]
                for i, point in enumerate(points):
                    p = xyz(point)
                    set_step('GetClosestPointOn')
                    if math.dist(face.GetClosestPointOn(*p)[:3], p) > TOL:
                        raise RuntimeError('hole position is not on selected support face')
                    origin = [p[j] + normal[j] * 1e-06 for j in range(3)]
                    set_step('SelectByRay')
                    check(doc.Extension.SelectByRay(*origin, *[-v for v in normal], TOL, 2, i > 0, 0, 0), 'hole position selection failed')
                set_step('HoleWizard5')
                feature = fm.HoleWizard5(*hole_arguments(op))
            elif kind in ('pattern_rect', 'pattern_circ'):
                seed = self.reference(op['feature'])
                directions = [op[k] for k in ('dir1', 'dir2') if k in op] if kind == 'pattern_rect' else [op]
                axes = [self.world_axis(d['axis']) for d in directions]
                set_step('ClearSelection2')
                doc.ClearSelection2(True)
                for i, a in enumerate(axes):
                    set_step('Select2')
                    check(a.Select2(i > 0, i + 1), 'pattern axis selection failed')
                set_step('Select2')
                check(seed.Select2(True, 4), 'pattern seed selection failed')
                if kind == 'pattern_rect':
                    a = op['dir1']
                    b = op.get('dir2', {'count': 1, 'spacing': 0})
                    set_step('FeatureLinearPattern3')
                    feature = fm.FeatureLinearPattern3(a['count'], a['spacing'] * MM, b['count'], b['spacing'] * MM, False, False, '', '', False, False)
                else:
                    set_step('FeatureCircularPattern4')
                    feature = fm.FeatureCircularPattern4(op['count'], math.radians(op.get('angle', 360)), False, '', False, True, False)
            elif kind == 'fillet_variable':
                edge = resolve(doc, op['edge'])
                radii = endpoint_radii(edge, op)
                select(doc, edge, False, 1)
                options = 1 | 32 | (4 if op.get('transition') == 'straight' else 0)
                set_step('FeatureFillet3')
                feature = fm.FeatureFillet3(options, 0, 0, 0, 1, 0, 0, radii, None, None, None, None, None, None)
            elif kind == 'app_specific':
                params = op['params']
                if op['op'] == 'sketch3d':
                    feature = self.sketch(dict(params, three_d=True))
                    self.refs[params['name']] = feature
                elif op['op'] == 'work_plane':
                    feature = self.reference_plane(dict(base=params['plane'], offset=params.get('offset', 0)))
                elif op['op'] == 'appearance':
                    target = params.get('target', 'part')
                    if target == 'part':
                        target = api_interface(doc, 'PartDoc')
                    elif 'component' in target:
                        target = self.components[target['component']]
                    else:
                        target = resolve(doc, target)
                    rgb = {'red': (1, 0, 0), 'green': (0, 1, 0), 'blue': (0, 0, 1)}[params['color']]
                    set_step('MaterialPropertyValues')
                    target.MaterialPropertyValues = double_array((*rgb, 0.3, 0.8, 0.3, 0.3, 0, 0))
                    set_step('GraphicsRedraw2')
                    doc.GraphicsRedraw2()
                    feature = self.last or doc
                elif op['op'] == 'mirror':
                    plane = self.reference_plane(params['plane'])
                    set_step('ClearSelection2')
                    doc.ClearSelection2(True)
                    set_step('Select2')
                    check(plane.Select2(False, 2), 'mirror plane selection failed')
                    for name in params['features']:
                        set_step('Select2')
                        check(self.reference(name).Select2(True, 1), 'mirror seed selection failed')
                    set_step('InsertMirrorFeature')
                    feature = fm.InsertMirrorFeature(False, False, False, False)
            elif kind == 'fillet':
                for i, edge in enumerate(op['edges']):
                    select(doc, resolve(doc, edge), i > 0, 1)
                set_step('FeatureFillet3')
                feature = fm.FeatureFillet3(195, op['r'] * MM, 0, 0, 0, 0, 0, None, None, None, None, None, None, None)
            elif kind == 'chamfer':
                select(doc, resolve(doc, op['edge']))
                if op.get('mode') == 'two_distances' and sw_major >= 34:
                    record_mitigation('chamfer-dd-both-slots')
                set_step('InsertFeatureChamfer')
                feature = fm.InsertFeatureChamfer(*chamfer_arguments(op, sw_major))
            elif kind == 'shell':
                for i, face in enumerate(op.get('remove_faces', [])):
                    select(doc, resolve(doc, face), i > 0, 1)
                set_step('InsertFeatureShell')
                doc.InsertFeatureShell(op['thickness'] * MM, op.get('direction') == 'outside')
                set_step('FeatureByPositionReverse')
                feature = doc.FeatureByPositionReverse(0)
                set_step('GetTypeName2')
                if feature is None or feature.GetTypeName2() != 'Shell':
                    raise RuntimeError('shell API created no shell feature')
            elif kind == 'loft':
                for i, name in enumerate(op['profiles']):
                    set_step('Select2')
                    check(self.reference(name).Select2(i > 0, 1), 'loft profile selection failed')
                set_step('InsertProtrusionBlend2')
                feature = fm.InsertProtrusionBlend2(False, True, False, 1, 0, 0, 1, 1, True, True, False, 0, 0, 0, True, True, True, 0)
            elif kind == 'sweep':
                set_step('Select2')
                check(self.reference(op['profile']).Select2(False, 1), 'sweep profile selection failed')
                set_step('Select2')
                check(self.reference(op['path']).Select2(True, 4), 'sweep path selection failed')
                set_step('InsertProtrusionSwept3')
                feature = fm.InsertProtrusionSwept3(False, False, 0, False, False, 0, 0, False, 0.0, 0.0, 0, 0, True, True, True, 0.0, True)
            else:
                raise NotScripted(kind)
            if feature is None and kind in ('fillet', 'fillet_variable', 'chamfer') and (sw_major >= 34):
                raise RuntimeError(kind + ' API returned no feature' + selection_summary(doc))
        check(feature, kind + ' API returned no feature')
        self.last = feature
        self.refs[op.get('name', op.get('id', str(self.index)))] = feature
        self.index += 1
        set_step('ClearSelection2')
        doc.ClearSelection2(True)
        return feature

def property_manager(doc, config):
    from win32com.client import Dispatch
    set_step('Extension')
    extension = doc.Extension
    set_step('GetIDsOfNames')
    dispatch = extension._oleobj_.GetIDsOfNames('CustomPropertyManager')
    set_step('Invoke')
    return Dispatch(extension._oleobj_.Invoke(dispatch, 0, 2, True, config))

def privacy(doc):
    for field in (2, 4, 5):
        set_step('Invoke')
        doc._oleobj_.Invoke(doc._oleobj_.GetIDsOfNames('SummaryInfo'), 0, 4, 0, field, '')
    set_step('GetConfigurationNames')
    for config in [''] + list(doc.GetConfigurationNames() or ()):
        manager = property_manager(doc, config)
        for name in ('Author', 'Company', 'DrawnBy', 'CheckedBy'):
            set_step('Delete2')
            manager.Delete2(name)
            set_step('Add3')
            if manager.Add3(name, 30, '', 2) != 0:
                raise RuntimeError('custom property blanking failed: ' + name)

def save(doc, path):
    import pythoncom
    from win32com.client import VARIANT
    errors = VARIANT(pythoncom.VT_BYREF | pythoncom.VT_I4, 0)
    warnings = VARIANT(pythoncom.VT_BYREF | pythoncom.VT_I4, 0)
    set_step('SaveAs')
    success = doc.Extension.SaveAs(str(path), 0, 1, None, errors, warnings)
    if errors.value:
        raise RuntimeError('SolidWorks SaveAs error %s' % errors.value)
    check(success, 'SaveAs returned false')

def safe_error(exc):
    if isinstance(exc, TemplateError):
        return str(exc)
    text = str(exc)
    text = re.sub('(?:[A-Za-z]:[\\\\/]|/)[^\\s\\"\\\']+', '<path>', text)
    return text

def write_results(folder, results):
    pending = folder / 'results.json.tmp'
    pending.write_text(json.dumps(results, indent=2), encoding='utf-8')
    pending.replace(folder / 'results.json')

def log_error(folder, exc):
    number = getattr(exc, 'hresult', getattr(exc, 'errno', 0)) or 0
    frames = []
    trace = exc.__traceback__
    while trace is not None:
        frames.append(trace.tb_lineno)
        trace = trace.tb_next
    entry = dict(time=time.strftime('%Y-%m-%dT%H:%M:%S%z'), builder=BUILDER_VERSION, recipe=current_identity, step=step, Erl=frames[-1] if frames else 0, **{'Err.Number': number, 'Err.Description': safe_error(exc)})
    with (folder / 'FixtureBuilder.log').open('a', encoding='utf-8') as stream:
        stream.write(json.dumps(entry) + '\n')

def run(app, output):
    set_step('GetUserPreferenceToggle')
    old_input = app.GetUserPreferenceToggle(swInputDimValOnCreate)
    try:
        set_step('SetUserPreferenceToggle')
        app.SetUserPreferenceToggle(swInputDimValOnCreate, False)
        set_step('GetUserPreferenceToggle')
        old_rebuild = app.GetUserPreferenceToggle(swShowErrorsEveryRebuild)
        try:
            set_step('SetUserPreferenceToggle')
            app.SetUserPreferenceToggle(swShowErrorsEveryRebuild, False)
            set_step('GetUserPreferenceToggle')
            old_warn = app.GetUserPreferenceToggle(swWarnSaveUpdateErrors)
            try:
                set_step('SetUserPreferenceToggle')
                app.SetUserPreferenceToggle(swWarnSaveUpdateErrors, False)
                set_step('GetUserPreferenceIntegerValue')
                old_action = app.GetUserPreferenceIntegerValue(swRebuildErrorAction)
                try:
                    set_step('SetUserPreferenceIntegerValue')
                    check(app.SetUserPreferenceIntegerValue(swRebuildErrorAction, swContinueResponse_Stop), 'cannot disable rebuild prompt')
                    return run_quiet(app, output)
                finally:
                    set_step('SetUserPreferenceIntegerValue')
                    app.SetUserPreferenceIntegerValue(swRebuildErrorAction, old_action)
            finally:
                set_step('SetUserPreferenceToggle')
                app.SetUserPreferenceToggle(swWarnSaveUpdateErrors, old_warn)
        finally:
            set_step('SetUserPreferenceToggle')
            app.SetUserPreferenceToggle(swShowErrorsEveryRebuild, old_rebuild)
    finally:
        set_step('SetUserPreferenceToggle')
        app.SetUserPreferenceToggle(swInputDimValOnCreate, old_input)

def run_quiet(app, output):
    global current_identity, sw_major, api_inputs, call_inputs, mitigations
    api_inputs = call_inputs = ''
    set_step('RevisionNumber')
    revision = str(app.RevisionNumber())
    parts = revision.split('.')
    major = int(parts[0])
    sw_major = major
    version = str(major + 1992)
    build = '-'.join((re.sub('[^0-9A-Za-z_-]', '_', p) for p in parts[1:])) or '0'
    folder = pathlib.Path(output) / ('SolidWorks-%s-%s' % (version, build))
    folder.mkdir(parents=True, exist_ok=False)
    results = []
    write_results(folder, results)
    set_step('GetUserPreferenceIntegerValue')
    old_step = app.GetUserPreferenceIntegerValue(78)
    try:
        set_step('SetUserPreferenceIntegerValue')
        check(app.SetUserPreferenceIntegerValue(78, 214), 'cannot set STEP AP214')
        for design in DESIGNS:
            api_inputs = call_inputs = ''
            mitigations = {}
            current_identity = design['id']
            set_step('preflight')
            start = time.perf_counter()
            row = dict(id=design['id'], status='failed', error='', files=[], app='SolidWorks', version=version, build=build, seconds=0, mitigations=mitigations)
            doc = None
            builder = None
            old_feature_errors = None
            try:
                if major < 26:
                    raise NotScripted('needs SolidWorks 2018+')
                preflight(design)
                is_assembly = any((o['kind'] == 'assembly' for o in design['ops']))
                for op in design['ops']:
                    if op['kind'] == 'assembly' and 'insert' in op:
                        dependency = op['insert']['recipe']
                        if not any((r['id'] == dependency and r['status'] == 'ok' for r in results)):
                            raise NotScripted('assembly insert: component ' + dependency + ' was not built successfully')
                template = resolve_template(app, 'assembly' if is_assembly else 'part')
                set_step('NewDocument')
                doc = app.NewDocument(template, 0, 0.0, 0.0)
                if doc is None:
                    raise TemplateError('Template could not be opened. Paths tried: ' + template)
                set_step('ShowFeatureErrorDialog')
                old_feature_errors = doc.ShowFeatureErrorDialog
                set_step('ShowFeatureErrorDialog')
                doc.ShowFeatureErrorDialog = False
                builder = Builder(app, doc, folder)
                for op in design['ops']:
                    builder.apply(op)
                set_step('EditRebuild3')
                check(doc.EditRebuild3(), 'rebuild failed')
                native = design['id'] + ('.sldasm' if is_assembly else '.sldprt')
                step_file = design['id'] + '.step'
                privacy(doc)
                save(doc, folder / native)
                privacy(doc)
                save(doc, folder / step_file)
                row.update(status='ok', files=[native, step_file])
            except NotScripted as exc:
                row.update(status='not_scripted', error=safe_error(exc))
            except Exception as exc:
                log_error(folder, exc)
                row.update(status='failed', error=diagnostic_error(exc))
            finally:
                row['seconds'] = round(time.perf_counter() - start, 4)
                results.append(row)
                write_results(folder, results)
                if doc is not None:
                    try:
                        try:
                            if old_feature_errors is not None:
                                set_step('ShowFeatureErrorDialog')
                                doc.ShowFeatureErrorDialog = old_feature_errors
                        finally:
                            set_step('CloseDoc')
                            app.CloseDoc(doc.GetTitle())
                    except Exception as exc:
                        log_error(folder, exc)
                        row.update(status='failed', error=diagnostic_error(exc), files=[])
                        write_results(folder, results)
                if builder is not None:
                    for title in builder.loaded:
                        try:
                            set_step('CloseDoc')
                            app.CloseDoc(title)
                        except Exception as exc:
                            log_error(folder, exc)
                            row.update(status='failed', error=diagnostic_error(exc), files=[])
                            write_results(folder, results)
                if row['status'] != 'ok':
                    for extension in ('.sldprt', '.sldasm', '.step'):
                        try:
                            (folder / (design['id'] + extension)).unlink(missing_ok=True)
                        except Exception as exc:
                            log_error(folder, exc)
                            row.update(status='failed', error=diagnostic_error(exc), files=[])
                            write_results(folder, results)
                row['seconds'] = round(time.perf_counter() - start, 4)
                write_results(folder, results)
                log_mitigations(folder)
        archive = folder.with_suffix('.zip')
        with zipfile.ZipFile(archive, 'w', zipfile.ZIP_DEFLATED) as bundle:
            names = ['results.json'] + [n for r in results for n in r['files']]
            if (folder / 'FixtureBuilder.log').exists():
                names.append('FixtureBuilder.log')
            for name in names:
                bundle.write(folder / name, folder.name + '/' + name)
    except Exception as exc:
        log_error(folder, exc)
        raise
    finally:
        set_step('SetUserPreferenceIntegerValue')
        app.SetUserPreferenceIntegerValue(78, old_step)
    return results
if __name__ == '__main__':
    import win32com.client
    set_step('Dispatch')
    application = win32com.client.Dispatch('SldWorks.Application')
    set_step('Visible')
    application.Visible = True
    run(application, sys.argv[1] if len(sys.argv) > 1 else '.')
