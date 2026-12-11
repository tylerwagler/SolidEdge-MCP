# 实时扫描

**已完成** 2026-09-18 14:42，在 Solid Edge 226.00.01.04 上完成。
由 `scripts/live_sweep.py` 生成；请重新生成，不要手动编辑。

共测试 134 个用例，覆盖全部 119 个工具。 **FAIL** 2, **OK** 116, **UNSUP** 16.

| 结果 | 含义 |
|---|---|
| OK | 报告成功 |
| UNSUP | 如实拒绝，并返回 `unsupported: True` |
| NOOP | 声称成功；但验证装饰器未发现任何变化 |
| FAIL | 返回错误 |
| SETUP | 无法构建所需上下文 |
| EXC | 在客户端引发异常或超时 |

| 工具 | 参数 | 上下文 | 结果 | 详情 |
|---|---|---|---|---|
| `manage_connection` | `{"action": "connect", "start_if_needed": false}` | none | **OK** | {"status": "connected", "version": "226.00.01.04", "visible": true, "caption": "Solid Edge 2026"} |
| `get_active_command` | `{}` | none | **OK** | {"status": "success", "has_active_command": true} |
| `arrange_windows` | `{}` | part | **OK** | {"status": "arranged", "style": 1, "style_name": "Tiled"} |
| `app_config` | `{"property": "get_visible"}` | none | **OK** | {"status": "success", "visible": true} |
| `app_command` | `{"action": "idle"}` | none | **OK** | {"status": "success"} |
| `convert_by_file_path` | `{"input_path": "C:\\Users\\TYLERW~1\\AppData\\Local\\Temp\\se_sweep__smlulbo\\box.par", "output_path": "C:\\Us` | none | **UNSUP** | Application.ConvertByFilePath 在 Solid Edge 2026 上不会写入任何内容（已尝试九种输出格式；SaveCopyAs 可以写入这些格式）。请打开文件并使用 export_file |
| `run_macro` | `{"filename": "C:\\Users\\TYLERW~1\\AppData\\Local\\Temp\\se_sweep__smlulbo\\nowhere.bas"}` | none | **FAIL** | 路径不存在：C:\Users\TYLERW~1\AppData\Local\Temp\se_sweep__smlulbo\nowhere.bas *(宏文件不存在)* |
| `create_document` | `{"type": "part"}` | none | **OK** | {"status": "created", "type": "Part", "name": "Part1079", "path": "Part1079"} |
| `create_document` | `{"type": "weldment"}` | none | **UNSUP** | 在此 Solid Edge 版本中，create_weldment 需要模板路径。若未提供，Documents.Add("SolidEdge.WeldmentDocument") 会查找默认焊件模板 *(缺少模板时拒绝)* |
| `activate_document` | `{"name_or_index": 0}` | part | **OK** | {"status": "activated", "name": "Part1080", "path": "Part1080", "type": "Part"} |
| `close_document` | `{"scope": "active", "save": false}` | part | **OK** | {"status": "closed", "document": "Part1081", "saved": false} |
| `open_document` | `{"method": "foreground", "file_path": "C:\\Users\\TYLERW~1\\AppData\\Local\\Temp\\se_sweep__smlulbo\\box.par"}` | none | **OK** | {"status": "opened", "path": "C:\\Users\\TYLERW~1\\AppData\\Local\\Temp\\se_sweep__smlulbo\\box.par", "name": "box.par", "type": "Part"} |
| `save_document` | `{"method": "copy_as", "file_path": "C:\\Users\\TYLERW~1\\AppData\\Local\\Temp\\se_sweep__smlulbo\\copy.par"}` | box | **OK** | {"status": "copy_saved", "path": "C:\\Users\\TYLERW~1\\AppData\\Local\\Temp\\se_sweep__smlulbo\\copy.par", "active_document": "Part1082"} |
| `import_file` | `{"file_path": "C:\\Users\\TYLERW~1\\AppData\\Local\\Temp\\se_sweep__smlulbo\\box.par"}` | none | **OK** | {"status": "imported", "path": "C:\\Users\\TYLERW~1\\AppData\\Local\\Temp\\se_sweep__smlulbo\\box.par", "name": "box.par", "type": "Part"} |
| `undo_redo` | `{"action": "undo"}` | box | **OK** | {"status": "undone"} |
| `diagnose_api` | `{}` | part | **OK** | {"document_type": "PartDocument", "available_collections": ["Models", "ProfileSets", "Constructions", "RefPlanes", "Sketches"], "models_methods": ["Ad |
| `diagnose_feature_tool` | `{"feature_index": 0}` | box | **OK** | {"model_type": "Model", "properties": {"Name": "Design Model"}, "all_attributes": ["ActivateAssemblyBody", "ActivateBody", "Application", "AssemblyTri |
| `manage_sketch` | `{"action": "create", "plane": "Top"}` | part | **OK** | {"status": "created", "plane": "Top", "sketch_id": "ProfileSet_1"} |
| `draw` | `{"shape": "circle", "center_x": 0.02, "center_y": 0.02, "radius": 0.005}` | part_sketch | **OK** | {"status": "created", "type": "circle", "center": [0.02, 0.02], "radius": 0.005} |
| `sketch_modify` | `{"action": "fillet", "radius": 0.002}` | part_sketch_rect | **OK** | {"status": "created", "type": "sketch_fillet", "radius": 0.002, "fillet_count": 3} |
| `draw_3d_line` | `{"x1": 0.0, "y1": 0.0, "z1": 0.0, "x2": 0.1, "y2": 0.0, "z2": 0.05}` | part | **OK** | {"status": "created", "type": "line_3d", "index": 0, "start": [0.0, 0.0, 0.0], "end": [0.1, 0.0, 0.05], "length": 0.1118033988749895, "sketch_lines":  |
| `sketch_constraint` | `{"type": "geometric", "constraint_type": "Horizontal", "elements": [["line", 1]]}` | part_sketch_rect | **OK** | {"status": "constraint_added", "type": "Horizontal", "elements": [["line", 1]]} |
| `sketch_advanced_modify` | `{"action": "offset_2d", "offset_distance": 0.002, "offset_side_x": 0.1, "offset_side_y": 0.1}` | part_sketch_rect | **OK** | {"status": "offset", "offset_side_x": 0.1, "offset_side_y": 0.1, "offset_distance": 0.002} |
| `sketch_project` | `{"source": "ref_plane", "plane_index": 2}` | part_sketch | **OK** | {"status": "projected", "plane_index": 2, "projected_geometry": "CDispatch"} |
| `create_extrude` | `{"method": "finite", "distance": 0.03}` | part_rect_closed | **OK** | {"status": "created", "type": "extrude", "distance": 0.03, "operation": "Add", "direction": "Normal"} |
| `create_extruded_cutout` | `{"method": "finite", "distance": 0.01}` | box_circle_closed | **OK** | {"status": "created", "type": "extruded_cutout", "distance": 0.01, "direction": "Normal"} |
| `create_normal_cutout` | `{"method": "finite", "distance": 0.01}` | box_circle_closed | **UNSUP** | 有限深度的法向切除是钣金特征，不会从普通零件中移除材料。请使用 create_extrude(operation='Cut')，或创建 *(在零件文档中拒绝)* |
| `create_normal_cutout` | `{"method": "finite", "distance": 0.01}` | sheet_circle_closed | **OK** | {"status": "created", "type": "normal_cutout", "distance": 0.01, "direction": "Normal"} |
| `create_revolve` | `{"method": "finite", "angle": 90.0}` | part_rev_closed | **OK** | {"status": "created", "type": "revolve_finite", "angle": 90.0} |
| `create_revolved_cutout` | `{"method": "finite", "angle": 360.0}` | box_rev_closed | **OK** | {"status": "created", "type": "revolved_cutout", "angle": 360.0} |
| `create_hole` | `{"method": "through_all", "x": 0.02, "y": 0.02, "diameter": 0.006}` | box | **OK** | {"status": "created", "type": "hole_through_all", "position": [0.02, 0.02], "diameter": 0.006, "plane_index": 1, "direction": "Normal"} |
| `create_round` | `{"method": "all_edges", "radius": 0.002}` | box | **OK** | {"status": "created", "type": "round", "radius": 0.002, "edge_count": 24} |
| `create_chamfer` | `{"method": "equal", "distance": 0.002}` | box | **OK** | {"status": "created", "type": "chamfer", "distance": 0.002, "edge_count": 24} |
| `create_draft_angle` | `{"face_index": 0, "angle": 5.0}` | box | **OK** | {"status": "created", "type": "draft_angle", "face_index": 0, "angle_degrees": 5.0, "plane_index": 1, "side": "inside"} |
| `create_ref_plane` | `{"method": "offset", "parent_plane_index": 1, "distance": 0.02}` | part | **OK** | {"status": "created", "type": "reference_plane", "method": "parallel_by_distance", "parent_plane": 1, "distance": 0.02, "normal_side": "Normal", "new_ |
| `create_ref_plane_on_curve` | `{"method": "normal_to_curve", "curve_end": "End", "pivot_plane_index": 2}` | part_line_closed | **OK** | {"status": "created", "type": "ref_plane_normal_to_curve", "curve_end": "End", "pivot_plane_index": 2, "new_plane_index": 4} |
| `create_ref_plane_tangent` | `{"method": "tangent_cylinder_angle", "face_index": 0, "angle": 0.0}` | box | **OK** | {"status": "created", "type": "ref_plane_tangent_cylinder_angle", "face_index": 0, "angle_degrees": 0.0, "parent_plane_index": 1, "new_plane_index": 4 *(长方体没有圆柱面)* |
| `create_primitive` | `{"shape": "box_two_points", "x1": 0, "y1": 0, "z1": 0, "x2": 0.05, "y2": 0.04, "z2": 0.03}` | part | **OK** | {"status": "created", "type": "box", "method": "by_two_points", "corner1": [0.0, 0.0, 0.0], "corner2": [0.05, 0.04, 0.03]} |
| `create_primitive_cutout` | `{"shape": "cylinder", "x1": 0.02, "y1": 0.02, "z1": 0.0, "radius": 0.005, "height": 0.03}` | box | **UNSUP** | 此特征仅支持同步模式，而该零件处于有序模式且已有特征。切换模式会改变这些特征的重建方式，因此不会自动为你切换 |
| `create_primitive_cutout` | `{"shape": "cylinder", "x1": 0.02, "y1": 0.02, "z1": 0.0, "radius": 0.005, "height": 0.03}` | box_sync | **OK** | {"status": "created", "type": "cylinder_cutout", "center": [0.02, 0.02, 0.0], "radius": 0.005, "height": 0.03} |
| `create_loft` | `{"method": "solid"}` | part_loft | **OK** | {"status": "created", "type": "loft", "num_profiles": 2, "method": "models.AddLoftedProtrusion"} |
| `create_lofted_cutout` | `{"method": "basic"}` | box_loft | **OK** | {"status": "created", "type": "lofted_cutout", "num_profiles": 2, "method": "LoftedCutouts.AddSimple"} |
| `create_sweep` | `{"method": "solid", "path_profile_index": 0}` | part_sweep | **OK** | {"status": "created", "type": "sweep", "num_cross_sections": 1, "method": "models.AddSweptProtrusion"} |
| `create_swept_cutout` | `{"method": "basic", "path_profile_index": 0}` | box_sweep | **OK** | {"status": "created", "type": "swept_cutout", "num_cross_sections": 1, "method": "model.SweptCutouts.Add"} |
| `create_helix` | `{"method": "finite", "pitch": 0.005, "height": 0.02}` | part_rev_closed | **OK** | {"status": "created", "type": "helix", "pitch": 0.005, "height": 0.02, "revolutions": 4.0, "direction": "Right"} |
| `create_helix_cutout` | `{"method": "finite", "pitch": 0.005, "height": 0.02}` | box_rev_closed | **OK** | {"status": "created", "type": "helix_cutout", "pitch": 0.005, "height": 0.02, "revolutions": 4.0, "direction": "Right", "method": "model.HelixCutouts. |
| `create_extruded_surface` | `{"method": "finite", "distance": 0.02}` | part_rect_closed | **OK** | {"status": "created", "type": "extruded_surface", "distance": 0.02, "direction": "Normal", "end_caps": true} |
| `create_revolved_surface` | `{"method": "finite", "angle": 90.0}` | part_rev_closed | **OK** | {"status": "created", "type": "revolved_surface", "angle_degrees": 90.0, "want_end_caps": false} |
| `create_lofted_surface` | `{"method": "basic"}` | part_loft | **UNSUP** | LoftedSurfaces.Add 对 Solid Edge 2026 中实体放样可接受的所有参数形式均返回拒绝（E_INVALIDARG）。创建实体请使用 create_loft，或者使用 Solid Edge |
| `create_swept_surface` | `{"method": "basic", "path_profile_index": 0}` | part_sweep | **UNSUP** | SweptSurfaces.Add 在同一会话中执行过其他操作后会导致 Solid Edge 2026 崩溃（5 次调用中有 3 次）。创建实体请使用 create_sweep，或者在 Solid Edge UI 中处理 |
| `create_bounded_surface` | `{}` | part_loft | **UNSUP** | BlueSurfs.Add 在 Solid Edge 2026 上拒绝所有尝试过的参数形式（E_INVALIDARG）。创建实体请使用 create_loft；创建有界曲面请使用 Solid Edge UI |
| `create_mirror` | `{"method": "basic", "feature_name": "ExtrudedProtrusion_1", "mirror_plane_index": 2}` | box | **UNSUP** | 此特征仅支持同步模式，而该零件处于有序模式且已有特征。切换模式会改变这些特征的重建方式，因此不会自动为你切换 |
| `create_mirror` | `{"method": "basic", "feature_name": "ExtrudedProtrusion_1", "mirror_plane_index": 2}` | box_sync | **OK** | {"status": "created", "type": "mirror_copy", "feature": "ExtrudedProtrusion_1", "mirror_plane": 2, "name": "MirrorCopy_1", "note": "Mirror feature cre |
| `create_pattern` | `{"method": "rectangular_ex", "feature_name": "ExtrudedProtrusion_1", "x_count": 2, "y_count": 1, "x_spacing": ` | box | **OK** | {"status": "created", "type": "pattern_rectangular_ex", "feature": "ExtrudedProtrusion_1", "x_count": 2, "y_count": 1, "x_spacing": 0.1, "y_spacing":  |
| `create_thread` | `{"method": "basic", "face_index": 0, "thread_diameter": 0.006, "thread_depth": 0.01}` | cylinder | **UNSUP** | Threads.Add 无法在 Solid Edge 2026 中为现有圆柱面添加螺纹：对凸台以及使用所有已尝试 HoleData 的孔均返回 E_INVALIDARG，包括 |
| `create_blend` | `{"method": "basic", "radius": 0.002, "face_index": 0}` | box | **UNSUP** | Blends.Add 接受 SelectSetArray；在 Solid Edge 2026 上，所有尝试过的形式均返回 E_FAIL（嵌套边数组、普通数组或 VARIANT 包装数组、单条边或面数组） |
| `create_split` | `{"plane_index": 4}` | box_plane | **OK** | {"status": "created", "type": "split", "plane_index": 4, "splits": 1, "models": 2} |
| `thicken` | `{"method": "basic", "thickness": 0.002}` | part_surface | **OK** | {"status": "created", "type": "thicken", "thickness": 0.002, "direction": "Both", "surface_index": 0, "faces_thickened": 6} |
| `thicken` | `{"method": "sync", "thickness": 0.002}` | part_surface | **OK** | {"status": "created", "type": "thicken_sync", "thickness": 0.002, "direction": "Both", "surface_index": 0, "faces_thickened": 6} |
| `create_web_network` | `{"thickness": 0.002, "depth": 0.01}` | box_circle_closed | **OK** | {"status": "created", "type": "web_network", "profile_count": 1, "thickness": 0.002, "depth": 0.01, "direction": "Normal"} |
| `create_reinforcement` | `{"type": "rib", "thickness": 0.002}` | box_circle_closed | **OK** | {"status": "created", "type": "rib", "thickness": 0.002, "direction": "Normal"} |
| `add_body` | `{"method": "basic", "body_type": "Solid", "body_name": "B2"}` | box | **OK** | {"status": "created", "type": "body", "body_type": "Solid", "body_name": "B2"} |
| `delete_topology` | `{"type": "blend", "face_index": 6}` | box_round | **OK** | {"status": "created", "type": "delete_blend", "face_index": 6} |
| `face_operation` | `{"type": "rotate_by_edge", "face_index": 0, "edge_index": 0, "angle": 5.0}` | box | **OK** | {"status": "created", "type": "face_rotate", "method": "by_edge", "face_index": 0, "edge_index": 0, "angle_degrees": 5.0} |
| `manage_feature` | `{"action": "rename", "index": 0, "new_name": "Base"}` | box | **OK** | {"status": "renamed", "old_name": "ExtrudedProtrusion_1", "new_name": "Base", "index": 0} |
| `simplify` | `{"method": "auto"}` | box | **UNSUP** | 此服务器不支持自动简化：Models.AddAutoSimplify(numInputs, Occurrences, vbRemoveInternals, BodyName) 需要 Occurrence 数组 |
| `edit_feature_extent` | `{"property": "get_direction1", "feature_name": "ExtrudedProtrusion_1"}` | box | **OK** | {"feature_name": "ExtrudedProtrusion_1", "extent_type": 13, "extent_side": 2, "distance": 0.03} |
| `create_sheet_metal_base` | `{"type": "tab", "thickness": 0.002}` | sheet_rect_closed | **OK** | {"status": "created", "type": "base_tab", "thickness": 0.002, "width": null} |
| `create_flange` | `{"method": "basic", "face_index": 0, "edge_index": 0, "flange_length": 0.02}` | sheet | **UNSUP** | create_flange：有序模式下的 Flanges.Add* 调用会记录一个 Solid Edge 2026 始终无法求解的法兰（Recompute 后没有几何），或引发异常。Flanges 确实可以 |
| `create_flange` | `{"method": "sync", "face_index": 1, "edge_index": 0, "flange_length": 0.02}` | sheet_sync | **OK** | {"status": "created", "type": "flange_sync", "face_index": 1, "edge_index": 0, "flange_length": 0.02, "inside_radius": 0.001, "bend_angle": null} |
| `create_flange` | `{"method": "sync_with_bend_calc", "face_index": 1, "edge_index": 0, "flange_length": 0.02, "bend_deduction": 0` | sheet_sync | **OK** | {"status": "created", "type": "flange_sync_with_bend_calc", "face_index": 1, "edge_index": 0, "flange_length": 0.02, "bend_deduction": 0.001} |
| `create_bend` | `{"method": "basic", "bend_angle": 90.0}` | sheet_line_closed | **OK** | {"status": "created", "type": "bend", "bend_angle": 90.0, "direction": "Normal", "moving_side": "Right", "bend_radius": 0.001} |
| `create_contour_flange` | `{"method": "ex", "thickness": 0.002, "bend_radius": 0.002, "face_index": 0, "edge_index": 0}` | sheet | **UNSUP** | ContourFlanges.AddEx 和 Add 会拒绝此服务器能够绘制的所有开放轮廓（在 Solid Edge 2026 上返回 E_FAIL）：在底面和垂直面上尝试了 52 个位置 |
| `create_dimple` | `{"method": "basic", "depth": 0.005}` | sheet_circle_closed | **OK** | {"status": "created", "type": "dimple", "depth": 0.005, "direction": "Normal"} |
| `create_drawn_cutout` | `{"method": "basic", "depth": 0.005}` | sheet_circle_closed | **OK** | {"status": "created", "type": "drawn_cutout", "depth": 0.005, "direction": "Normal"} |
| `create_louver` | `{"method": "basic", "depth": 0.003, "height": 0.005}` | sheet_line_closed | **UNSUP** | Louvers.Add 会记录一个 Solid Edge 2026 始终无法求解的百叶特征——即使使用 UI 创建的百叶特征所具有的参数值，并将其置于穿过钣金面的平面上，也不会生成几何 |
| `create_lofted_flange` | `{"method": "basic", "thickness": 0.002, "bend_radius": 0.002}` | sheet_loft_lines | **OK** | {"status": "created", "type": "lofted_flange", "num_profiles": 2, "bend_radius": 0.001, "thickness": 0.002} |
| `create_lofted_flange` | `{"method": "advanced", "thickness": 0.002, "bend_radius": 0.002}` | sheet_loft_lines | **OK** | {"status": "created", "type": "lofted_flange_advanced", "num_profiles": 2, "bend_radius": 0.002, "thickness": 0.002} |
| `create_slot` | `{"method": "basic", "width": 0.004, "depth": 0.01}` | sheet_line_closed | **OK** | {"status": "created", "type": "slot", "width": 0.004, "depth": 0.01, "direction": "Normal", "extent": "finite"} |
| `create_stamped` | `{"type": "bead", "depth": 0.002}` | sheet_line_closed | **OK** | {"status": "created", "type": "bead", "depth": 0.002, "width": 0.003, "direction": "Normal"} |
| `create_surface_mark` | `{"type": "etch", "face_indices": [0]}` | sheet_circle_closed | **OK** | {"status": "created", "type": "etch"} |
| `sheet_metal_misc` | `{"action": "hem", "face_index": 0, "edge_index": 0, "hem_width": 0.005}` | sheet | **OK** | {"status": "created", "type": "hem", "face_index": 0, "edge_index": 0, "hem_width": 0.005, "bend_radius": 0.001, "hem_type": "Closed"} |
| `query_body` | `{"property": "faces"}` | box | **OK** | {"total": 6, "offset": 0, "limit": 200, "items": [{"index": 0, "area": 0.0014399999999999999, "edge_count": 4, "geometry": "plane"}, {"index": 1, "are |
| `query_face` | `{"property": "normal", "face_index": 0}` | box | **OK** | {"normal": [-1.0, -0.0, 0.0], "params": [0.5, 0.5], "face_index": 0} |
| `query_edge` | `{"property": "length", "face_index": 0, "edge_index": 0}` | box | **OK** | {"length": 0.048, "length_mm": 48.0, "face_index": 0, "edge_index": 0} |
| `query_bspline` | `{"type": "surface", "face_index": 0}` | box | **FAIL** | 此面是平面而非 B-spline，因此没有 NURBS 数据。请阅读 solidedge://geometry/face/N，了解各个面的类型。*(平面不是 B-spline)* |
| `measure` | `{"type": "distance", "x1": 0, "y1": 0, "z1": 0, "x2": 0.08, "y2": 0.048, "z2": 0.03}` | box | **OK** | {"distance": 0.098, "delta": {"x": 0.08, "y": 0.048, "z": 0.03}, "point1": [0.0, 0.0, 0.0], "point2": [0.08, 0.048, 0.03], "units": "meters"} |
| `manage_variable` | `{"action": "add", "name": "W", "formula": "20 mm"}` | box | **OK** | {"status": "created", "name": "W", "formula": "20 mm", "value": 0.02, "display_name": "W"} |
| `manage_property` | `{"action": "set_custom", "name": "Batch", "value": "X-1"}` | box | **OK** | {"status": "created", "name": "Batch", "value": "X-1"} |
| `manage_material` | `{"action": "set_density", "density": 2700.0}` | box | **OK** | {"status": "computed", "density": 2700.0, "mass": 0.31104000000000004, "volume": 0.00011520000000000001, "units": {"density": "kg/m\u00b3", "mass": "k |
| `manage_layer` | `{"action": "add", "name_or_index": "L1"}` | box | **OK** | {"status": "added", "name": "L1", "total_layers": 2} |
| `set_appearance` | `{"target": "body_color", "red": 200, "green": 30, "blue": 30}` | box | **OK** | {"status": "set", "color": {"red": 200, "green": 30, "blue": 30}, "hex": "#c81e1e", "style": "MCP Design Body_1"} |
| `select_set` | `{"action": "all"}` | box | **UNSUP** | SelectSet.AddAll 用于选择二维图纸实体，在 Solid Edge 2026 的零件或装配中会返回 E_FAIL。请打开工程图，或逐个添加对象 *(在零件文档中拒绝)* |
| `select_set` | `{"action": "all"}` | draft_line | **OK** | {"status": "selected", "count": 1} |
| `recompute` | `{"scope": "model"}` | box | **OK** | {"status": "recomputed"} |
| `manage_feature_tree` | `{"action": "rename", "feature_name": "ExtrudedProtrusion_1", "new_name": "B"}` | box | **OK** | {"status": "renamed", "old_name": "ExtrudedProtrusion_1", "new_name": "B"} |
| `camera_control` | `{"action": "zoom_fit"}` | box | **OK** | {"status": "zoomed_fit"} |
| `set_camera` | `{"eye_x": 1, "eye_y": -1, "eye_z": 1, "target_x": 0, "target_y": 0, "target_z": 0}` | box | **OK** | {"status": "camera_set", "eye": [1.0, -1.0, 1.0], "target": [0.0, 0.0, 0.0], "up": [0.0, 1.0, 0.0], "perspective": false, "scale_or_angle": 1.0} |
| `display_control` | `{"action": "set_mode", "mode": "Shaded"}` | box | **OK** | {"status": "display_mode_set", "mode": "Shaded"} |
| `export_file` | `{"format": "step", "file_path": "C:\\Users\\TYLERW~1\\AppData\\Local\\Temp\\se_sweep__smlulbo\\out.step", "ove` | box | **OK** | {"status": "exported", "format": "STEP", "path": "C:\\Users\\TYLERW~1\\AppData\\Local\\Temp\\se_sweep__smlulbo\\out.step", "size_bytes": 8152} **模态提示：** Solid Edge |
| `add_assembly_component` | `{"method": "basic", "file_path": "C:\\Users\\TYLERW~1\\AppData\\Local\\Temp\\se_sweep__smlulbo\\box.par", "x":` | asm | **OK** | {"status": "added", "file_path": "C:\\Users\\TYLERW~1\\AppData\\Local\\Temp\\se_sweep__smlulbo\\box.par", "name": "box.par:2", "position": [0.2, 0.0,  |
| `query_component` | `{"property": "list"}` | asm | **OK** | {"components": [{"index": 0, "name": "box.par:1", "file_path": "C:\\Users\\TylerWagler\\AppData\\Local\\Temp\\se_sweep__smlulbo\\box.par", "position": |
| `query_component` | `{"property": "info", "component_index": 0}` | asm | **OK** | {"index": 0, "name": "box.par:1", "file_path": "C:\\Users\\TylerWagler\\AppData\\Local\\Temp\\se_sweep__smlulbo\\box.par", "position": [0.0, 0.0, 0.0] |
| `transform_component` | `{"method": "move", "component_index": 0, "dx": 0.01, "dy": 0, "dz": 0}` | asm | **OK** | {"status": "moved", "component_index": 0, "delta": [0.01, 0.0, 0.0]} |
| `rotate_component` | `{"component_index": 0, "axis_x1": 0, "axis_y1": 0, "axis_z1": 0, "axis_x2": 0, "axis_y2": 0, "axis_z2": 1, "an` | asm | **OK** | {"status": "rotated", "component_index": 0, "axis": [[0.0, 0.0, 0.0], [0.0, 0.0, 1.0]], "angle_degrees": 30.0} |
| `set_component_orientation` | `{"method": "put_euler", "component_index": 0, "angle_z": 30.0}` | asm | **OK** | {"status": "updated", "component_index": 0, "position": [0, 0, 0], "angles_degrees": [0, 0, 30.0]} |
| `set_component_appearance` | `{"property": "color", "component_index": 0, "red": 200, "green": 0, "blue": 0}` | asm | **OK** | {"status": "updated", "component_index": 0, "color": [200, 0, 0], "hex": "#c80000", "style": "MCP C80000"} |
| `manage_component` | `{"action": "ground", "component_index": 0, "ground": true}` | asm | **OK** | {"status": "grounded", "component_index": 0} |
| `manage_relation` | `{"action": "list"}` | asm | **OK** | {"relations": [{"index": 0, "type": 1959028688, "type_name": "Unknown(1959028688)", "status": 1}], "count": 1} |
| `add_assembly_relation` | `{"type": "planar", "occurrence1_index": 0, "occurrence2_index": 1}` | asm2 | **OK** | {"status": "created", "relation_type": "Planar", "orientation": "Align", "mated": false, "occurrence1_index": 0, "occurrence2_index": 1, "face1_index" |
| `add_assembly_constraint` | `{"type": "mate", "component1_index": 0, "component2_index": 1}` | asm2 | **OK** | {"status": "created", "relation_type": "Planar", "orientation": "Antialign", "mated": true, "occurrence1_index": 0, "occurrence2_index": 1, "face1_ind |
| `assembly_feature` | `{"type": "extruded_cutout", "scope_parts": [0], "extent_type": "ThroughAll", "distance": 0.02}` | asm_circle_closed | **OK** | {"status": "created", "type": "assembly_extruded_cutout", "extent_type": "ThroughAll", "distance": 0.02} |
| `virtual_component` | `{"method": "new", "name": "VC1", "component_type": "Part"}` | asm | **OK** | {"status": "created", "name": "VC1", "component_type": "Part"} |
| `structural_frame` | `{"method": "basic", "part_filename": "C:\\Users\\TYLERW~1\\AppData\\Local\\Temp\\se_sweep__smlulbo\\box.par", ` | asm_lines | **OK** | {"status": "created", "type": "structural_frame", "part_filename": "C:\\Users\\TYLERW~1\\AppData\\Local\\Temp\\se_sweep__smlulbo\\box.par", "path_indi **模态提示：** Solid Edge |
| `structural_frame` | `{"method": "by_orientation", "part_filename": "C:\\Users\\TYLERW~1\\AppData\\Local\\Temp\\se_sweep__smlulbo\\b` | asm_lines | **OK** | {"status": "created", "type": "structural_frame_by_orientation", "part_filename": "C:\\Users\\TYLERW~1\\AppData\\Local\\Temp\\se_sweep__smlulbo\\box.p **模态提示：** Solid Edge |
| `wiring` | `{"type": "wire", "path_indices": [0], "path_directions": [true]}` | asm | **UNSUP** | Wires.Add 在 Solid Edge 2026 中以组件实例或 draw_3d_line 绘制的 3D 草图直线作为输入时会返回 E_FAIL。请在 Solid Edge 中布线 |
| `manage_sheet` | `{"action": "add"}` | draft | **OK** | {"status": "added", "sheet_number": 7, "total_sheets": 7, "name": "Sheet2"} |
| `query_sheet` | `{"type": "dimensions"}` | draft | **OK** | {"count": 0, "dimensions": []} |
| `draw_sheet_geometry` | `{"shape": "line", "x1": 0.02, "y1": 0.02, "x2": 0.12, "y2": 0.02}` | draft | **OK** | {"status": "created", "shape": "line", "elements_created": 1, "collection_count": 1} |
| `add_annotation` | `{"type": "text_box", "x": 0.05, "y": 0.05, "text": "Hello"}` | draft | **OK** | {"status": "added", "type": "text_box", "text": "Hello", "position": [0.05, 0.05], "height": 0.005316289069767442} |
| `add_2d_dimension` | `{"type": "distance", "x1": 0.02, "y1": 0.02, "x2": 0.12, "y2": 0.02, "x3": 0.07, "y3": 0.04}` | draft_line | **OK** | {"status": "created", "type": "distance_dimension", "point1": [0.02, 0.02], "point2": [0.12, 0.02], "value": 0.09999999999999999, "attached_to": [{"ki |
| `add_dimension_annotation` | `{"type": "dimension", "x1": 0.02, "y1": 0.02, "x2": 0.12, "y2": 0.02, "dim_x": 0.07, "dim_y": 0.04}` | draft_line | **OK** | {"status": "created", "type": "distance_dimension", "point1": [0.02, 0.02], "point2": [0.12, 0.02], "value": 0.09999999999999999, "attached_to": [{"ki |
| `add_symbol_annotation` | `{"type": "center_mark", "x": 0.05, "y": 0.05}` | draft | **OK** | {"status": "added", "type": "center_mark", "position": [0.05, 0.05]} |
| `add_smart_frame` | `{"method": "two_point", "style_name": "A4", "x1": 0.01, "y1": 0.01, "x2": 0.2, "y2": 0.15}` | draft | **OK** | {"status": "added", "type": "smart_frame", "style": "A4", "corner1": [0.01, 0.01], "corner2": [0.2, 0.15]} |
| `manage_annotation_data` | `{"action": "get_symbols"}` | draft | **OK** | {"count": 0, "symbols": []} |
| `print_control` | `{"action": "get_printer"}` | draft | **OK** | {"printer": "Solid Edge PS Printer 3.0"} |
| `draft_config` | `{"action": "set_origin", "x": 0.1, "y": 0.2}` | draft | **OK** | {"status": "set", "x": 0.1, "y": 0.2} |
| `draft_config` | `{"action": "get_origin"}` | draft_origin | **OK** | {"status": "success", "x": 0.1, "y": 0.2} |
| `manage_sheet` | `{"action": "create_drawing", "views": ["Front", "Top"]}` | draft_link | **OK** | {"status": "created", "type": "drawing", "draft_name": "Draft1198", "model_link": "Draft1197", "views_requested": ["Front", "Top"], "views_added": ["F *(上下文中已存在一个)* |
| `add_drawing_view` | `{"type": "part", "orientation": "Isometric", "x": 0.15, "y": 0.1}` | draft_link | **OK** | {"status": "added", "model": "part", "orientation": "Isometric", "scale": 1.0, "position": [0.15, 0.1]} |
| `manage_drawing_view` | `{"action": "set_scale", "view_index": 0, "scale": 0.5}` | draft_link | **OK** | {"status": "set", "view_index": 0, "scale": 0.5, "reads_back": 0.5} |
| `create_table` | `{"type": "parts_list"}` | draft_link | **OK** | {"status": "created", "auto_balloon": true, "position": [0.15, 0.25], "positioned": true, "total_parts_lists": 1} |
| `create_table` | `{"type": "bend"}` | draft_link | **OK** | {"status": "created", "type": "bend_table", "view_index": 0, "count": 1} |
| `export_file` | `{"format": "pdf", "file_path": "C:\\Users\\TYLERW~1\\AppData\\Local\\Temp\\se_sweep__smlulbo\\out.pdf", "overw` | draft_link | **OK** | {"status": "exported", "format": "PDF", "path": "C:\\Users\\TYLERW~1\\AppData\\Local\\Temp\\se_sweep__smlulbo\\out.pdf"} |

运行期间关闭的模态对话框：3。
