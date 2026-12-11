# Solid Edge 类型库实现映射

生成日期：2026-02-18，计数于 2026-09-18 核对 | 来源：40 个类型库、2,240 个接口、21,237 个方法
当前：119 个复合 MCP 工具 + 53 个 MCP 资源 + 2 个指南资源 = 174 个端点

本文档将 Solid Edge 类型库中所有可操作的 COM API 范围与当前 MCP 工具覆盖情况逐项对应，
用于识别缺口并确定后续实现的优先级。

> 此处勾选仅表示调用已**接入**，不代表其确实可用。接入的调用是否能按所述构建、
> 是否有证据表明其拒绝执行，或是否从未实际运行过，由
> `VERIFICATION_STATUS.md` 说明；请先阅读该文件，再相信下方的勾选。

## 覆盖情况摘要

| 类别                    | 章节         | 完成         | 部分完成     | 尚未开始    | 方法（已实现/总数）       |
| ----------------------- | ------------ | ------------ | ------------ | ----------- | ------------------------- |
| **零件特征**      | 52           | 38           | 11           | 3           | 197 / 201                 |
| **装配**          | 11           | 9            | 1            | 1           | 66 /  73                  |
| **工程图/绘图**   | 5            | 3            | 2            | 0           | 57 /  58                  |
| **框架/应用程序** | 7            | 7            | 0            | 0           | 62 /  62                  |
| **几何/拓扑**     | 2            | 0            | 2            | 0           | 15 /  19                  |
| **总计**          | **77** | **57** | **16** | **4** | **397 / 413 (96%)** |

已注册 **119 个复合 MCP 工具 + 53 个 MCP 资源 + 2 个指南资源**。工具通过 match/case 分派，
将相关方法整合为单个复合工具（例如，`create_extrude(method=...)` 覆盖 11 种拉伸方法）。
53 个只读端点使用带有 `solidedge://` URI 的 MCP 资源。

## 按类别统计工具数量（119 个工具 + 53 个资源 + 2 个指南）

| 类别                    | 工具数 | 说明                                                                                                                                                                                                                                                                                                                   |
| :---------------------- | :----: | :--------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------- |
| **连接/应用程序** |   7   | manage_connection, app_command, app_config, convert_by_file_path, arrange_windows, get_active_command, run_macro                                                                                                                                                                                                       |
| **文档**          |   7   | create_document, open_document, close_document, save_document, undo_redo, activate_document, import_file                                                                                                                                                                                                               |
| **草图**          |   7   | manage_sketch, draw, sketch_modify, sketch_advanced_modify, sketch_constraint, sketch_project, draw_3d_line                                                                                                                                                                                                            |
| **特征（零件）**  |   50   | extrude, revolve, cutouts, loft, sweep, helix, primitives, rounds, chamfers, blends, holes, threads, ref planes, patterns, mirror, split, face operations, surfaces, thicken, sheet metal (base, flanges, lofted flange, bend, slot, drawn cutout, dimple, louver, stamped, misc), simplify, manage_feature            |
| **查询/分析**     |   14   | measure, manage_variable/property/material, set_appearance, manage_layer, select_set, edit_feature_extent, manage_feature_tree, query_edge/face/body/bspline, recompute                                                                                                                                                |
| **导出/工程图**   |   18   | export_file, add_drawing_view, manage_drawing_view, add_annotation, add_dimension_annotation, add_symbol_annotation, add_2d_dimension, camera_control, set_camera, display_control, manage_sheet, print_control, query_sheet, draw_sheet_geometry, manage_annotation_data, add_smart_frame, draft_config, create_table |
| **装配**          |   14   | add_assembly_component, manage_component, query_component, set_component_appearance, transform_component, set_component_orientation, rotate_component, add_assembly_constraint, add_assembly_relation, manage_relation, assembly_feature, virtual_component, structural_frame, wiring                                  |
| **诊断**          |   2   | diagnose_api, diagnose_feature                                                                                                                                                                                                                                                                                         |

## 第 1 部分：零件特征集合（Part.tlb）

### 图例

- [X] = 已实现为 MCP 工具
- [ ] = 尚未实现（COM API 中可用）

- ~~ = 已知无法通过 COM 使用或不可行

### 1.1 凸起特征

#### ExtrudedProtrusions 集合（13 个 Add 方法）

- [X] `AddFinite` / `AddFiniteMulti` - 通过 `create_extrude`
- [X] `AddThroughAll` - 通过 `create_extrude_infinite`
- [X] `AddWithThinWall` - 通过 `create_extrude_thin_wall`
- [X] `AddFromTo` - 通过 `create_extrude_from_to_single`
- [X] `AddThroughNext` - 通过 `create_extrude_through_next_single`
- [X] `AddFiniteByKeyPoint` - 通过 `create_extrude_by_keypoint`
- [X] `AddFromToMulti` - 通过 `create_extrude_from_to_v2`
- [X] `AddThroughNextMulti` - 通过 `create_extrude_through_next_v2`

#### RevolvedProtrusions 集合（12 个 Add 方法）

- [X] `AddFinite` / `AddFiniteMulti` - 通过 `create_revolve`, `create_revolve_finite`
- [X] `AddFiniteSync` - 通过 `create_revolve_sync`, `create_revolve_finite_sync`
- [X] `AddWithThinWall` - 通过 `create_revolve_thin_wall`
- [X] `AddFiniteByKeyPoint` - 通过 `create_revolve_by_keypoint`
- [X] `AddFiniteByKeyPointSync` - 通过 `create_revolve_by_keypoint_sync`
- [X] `Add`（完整参数和处理方式）- 通过 `create_revolve_full`

#### LoftedProtrusions 集合（4 个 Add 方法）

- [X] `AddSimple` / Models.`AddLoftedProtrusion` - 通过 `create_loft`
- [X] `AddWithThinWall` - 通过 `create_loft_thin_wall`
- [X] `Add`（完整参数和引导曲线）- 通过 `create_loft_with_guides`

#### SweptProtrusions 集合（3 个 Add 方法）

- [X] `Add` / Models.`AddSweptProtrusion` - 通过 `create_sweep`
- [X] `AddWithThinWall` - 通过 `create_sweep_thin_wall`

#### HelixProtrusions 集合（9 个 Add 方法）

- [X] `AddFinite` - 通过 `create_helix`
- [X] `AddFiniteSync` - 通过 `create_helix_sync`
- [X] `AddFiniteWithThinWall` - 通过 `create_helix_thin_wall`
- [X] `AddFiniteSyncWithThinWall` - 通过 `create_helix_sync_thin_wall`
- [X] `AddFromTo` - 通过 `create_helix_from_to`
- [X] `AddFromToWithThinWall` - 通过 `create_helix_from_to_thin_wall`
- [X] `AddFromToSync` - 通过 `create_helix_from_to_sync`
- [X] `AddFromToSyncWithThinWall` - 通过 `create_helix_from_to_sync_thin_wall`

### 1.2 切除特征

#### ExtrudedCutouts 集合（17 个 Add 方法）

- [X] `AddFiniteMulti` - 通过 `create_extruded_cutout`
- [X] `AddThroughAllMulti` - 通过 `create_extruded_cutout_through_all`
- [X] `AddFromToMulti` - 通过 `create_extruded_cutout_from_to_v2`
- [X] `AddThroughNextMulti` - 通过 `create_extruded_cutout_through_next`
- [X] `AddThroughNext` - 通过 `create_extruded_cutout_through_next_single`
- [X] `AddFiniteByKeyPointMulti` - 通过 `create_extruded_cutout_by_keypoint`
- [X] `AddFiniteMultiBody` - 通过 `create_extruded_cutout_multi_body`
- [X] `AddFromToMultiBody` - 通过 `create_extruded_cutout_from_to_multi_body`
- [X] `AddThroughAllMultiBody` - 通过 `create_extruded_cutout_through_all_multi_body`

#### RevolvedCutouts 集合（17 个 Add 方法）

- [X] `AddFiniteMulti` - 通过 `create_revolved_cutout`
- [X] `AddFiniteMultiSync` - 通过 `create_revolved_cutout_sync`
- [X] `AddFiniteByKeyPointMulti` - 通过 `create_revolved_cutout_by_keypoint`
- [X] `AddFiniteMultiBody` - 通过 `create_revolved_cutout_multi_body`
- [X] `Add` / `AddSync`（完整参数）- 通过 `create_revolved_cutout_full`, `create_revolved_cutout_full_sync`

#### NormalCutouts 集合（6 个 Add 方法）

- [X] `AddFiniteMulti` - 通过 `create_normal_cutout`
- [X] `AddFromToMulti` - 通过 `create_normal_cutout_from_to`
- [X] `AddThroughNextMulti` - 通过 `create_normal_cutout_through_next`
- [X] `AddThroughAllMulti` - 通过 `create_normal_cutout_through_all`
- [X] `AddFiniteByKeyPointMulti` - 通过 `create_normal_cutout_by_keypoint`

#### LoftedCutouts 集合（3 个 Add 方法）

- [X] `AddSimple` - 通过 `create_lofted_cutout`
- [X] `Add`（完整参数）- 通过 `create_lofted_cutout_full`

#### SweptCutouts 集合（3 个 Add 方法）

- [X] `Add` - 通过 `create_swept_cutout`
- [X] `AddMultiBody` - 通过 `create_swept_cutout_multi_body`

#### HelixCutouts 集合（5 个 Add 方法）

- [X] `AddFinite` - 通过 `create_helix_cutout`
- [X] `AddFiniteSync` - 通过 `create_helix_cutout_sync`
- [X] `AddFromTo` - 通过 `create_helix_cutout_from_to`
- [X] `AddFromToSync` - 通过 `create_helix_cutout_from_to_sync`

### 1.3 圆角、倒角、孔

#### Rounds 集合（5 个 Add 方法）

- [X] `Add`（恒定半径）- 通过 `create_round`, `create_round_on_face`
- [X] `AddVariable` - 通过 `create_variable_round`
- [X] `AddBlend` - 通过 `create_round_blend`
- [X] `AddSurfaceBlend` - 通过 `create_round_surface_blend`

#### Chamfers 集合（5 个 Add 方法）

- [X] `AddEqualSetback` - 通过 `create_chamfer`, `create_chamfer_on_face`
- [X] `AddUnequalSetback` - 通过 `create_chamfer_unequal`, `create_chamfer_unequal_on_face`
- [X] `AddSetbackAngle` - 通过 `create_chamfer_angle`

#### Holes 集合（14 个 Add 方法）

- [X] `AddFinite`（通过圆形切除变通实现）- 通过 `create_hole`
- [X] `AddFromTo` - 通过 `create_hole_from_to`
- [X] `AddThroughNext` - 通过 `create_hole_through_next`
- [X] `AddThroughAll` - 通过 `create_hole_through_all`（圆形切除贯穿全部）
- [X] `AddSync` - 通过 `create_hole_sync`
- [X] `AddMultiBody` - 通过 `create_hole_multi_body`
- [X] `AddFiniteEx` - 通过 `create_hole_finite_ex`
- [X] `AddFromToEx` - 通过 `create_hole_from_to_ex`
- [X] `AddThroughNextEx` - 通过 `create_hole_through_next_ex`
- [X] `AddThroughAllEx` - 通过 `create_hole_through_all_ex`
- [X] `AddSyncEx` - 通过 `create_hole_sync_ex`
- [X] `AddSyncMultiBody` - 通过 `create_hole_sync_multi_body`

### 1.4 阵列

#### Patterns 集合（18 个 Add 方法）

- ~~`Add` / `AddSync` - 特征阵列（SAFEARRAY 编组异常）~~
- ~~`AddByRectangular` / `AddByCircular` - 矩形/圆形阵列（异常）~~
- ~~`AddByCurve` / `AddByCurveSync` - 沿曲线阵列（SAFEARRAY(VT_DISPATCH) — 与非 Ex 变体存在相同的编组问题）~~

- [X] `AddByFill` - 通过 `create_pattern_by_fill`
- [X] `AddPatternByTable` - 通过 `create_pattern_by_table`
- [X] `AddPatternByTableSync` - 通过 `create_pattern_by_table_sync`
- [X] `AddDuplicate` - 通过 `create_pattern_duplicate`

- ~~`RecognizeAndCreatePatterns` - 自动识别阵列（SAFEARRAY(Hole*) + 输入/输出数组 — 后期绑定下不可行）~~

- [X] `AddByRectangularEx` - 通过 `create_pattern_rectangular_ex`
- [X] `AddByCircularEx` - 通过 `create_pattern_circular_ex`
- [X] `AddByFillEx` / `AddByCurveEx` - 通过 `create_pattern_by_fill_ex`, `create_pattern_by_curve_ex`

#### UserDefinedPatterns 集合

- [X] `Add` - 通过 `create_user_defined_pattern`（基于累积的轮廓创建阵列）

**注意**：非 Ex 特征阵列方法（`AddByRectangular`、`AddByCircular`、`AddByCurve`）
已知会因后期绑定中的 SAFEARRAY(VT_DISPATCH) 编组问题而异常。`Ex` 变体
（`AddByRectangularEx`、`AddByCircularEx`、`AddByCurveEx`）工作正常。
`RecognizeAndCreatePatterns` 不可行（SAFEARRAY(Hole*) + 输入/输出参数）。

### 1.5 参考平面

#### RefPlanes 集合（14 个 Add 方法）

- [X] `AddParallelByDistance` - 通过 `create_ref_plane_by_offset`
- [X] `AddNormalToCurve` - 通过 `create_ref_plane_normal_to_curve`
- [X] `AddAngularByAngle` - 通过 `create_ref_plane_by_angle`
- [X] `AddBy3Points` - 通过 `create_ref_plane_by_3_points`
- [X] `AddNormalToCurveAtDistance` - 通过 `create_ref_plane_normal_at_distance_v2`
- [X] `AddNormalToCurveAtArcLengthRatio` - 通过 `create_ref_plane_normal_at_arc_ratio_v2`
- [X] `AddNormalToCurveAtDistanceAlongCurve` - 通过 `create_ref_plane_normal_at_distance_along_v2`
- [X] `AddNormalToCurveAtKeyPoint` - 通过 `create_ref_plane_normal_at_keypoint`
- [X] `AddParallelByTangent` - 通过 `create_ref_plane_tangent_parallel`
- [X] `AddTangentToCylinderOrConeAtAngle` - 通过 `create_ref_plane_tangent_cylinder_angle`
- [X] `AddTangentToCylinderOrConeAtKeyPoint` - 通过 `create_ref_plane_tangent_cylinder_keypoint`
- [X] `AddTangentToCurvedSurfaceAtKeyPoint` - 通过 `create_ref_plane_tangent_surface_keypoint`
- [X] `AddMidPlane` - 通过 `create_ref_plane_midplane`

### 1.6 曲面特征

#### ExtrudedSurfaces 集合（6 个 Add 方法）

- [X] `AddFinite` - 通过 `create_extruded_surface`
- [X] `AddFromTo` - 通过 `create_extruded_surface_from_to`
- [X] `AddFiniteByKeyPoint` - 通过 `create_extruded_surface_by_keypoint`
- [X] `Add`（完整参数和处理方式）- 通过 `create_extruded_surface_full`
- [X] `AddByCurves` - 通过 `create_extruded_surface_by_curves`

#### RevolvedSurfaces 集合（7 个 Add 方法）

- [X] `AddFinite` - 通过 `create_revolved_surface`
- [X] `AddFiniteSync` - 通过 `create_revolved_surface_sync`
- [X] `AddFiniteByKeyPoint` - 通过 `create_revolved_surface_by_keypoint`
- [X] `Add` / `AddSync`（完整参数）- 通过 `create_revolved_surface_full`, `create_revolved_surface_full_sync`

#### LoftedSurfaces 集合（3 个 Add 方法）

- [X] `Add` - 通过 `create_lofted_surface`
- [X] `Add2` - 通过 `create_lofted_surface_v2`

#### SweptSurfaces 集合（3 个 Add 方法）

- [X] `Add` - 通过 `create_swept_surface`
- [X] `AddEx` - 通过 `create_swept_surface_ex`

#### BlueSurfs 集合（21 个方法）

- [X] `Add` - 通过 `create_bounded_surface`（带端盖/周期性的基本边界曲面）
- [ ] 完整 BlueSurf 编辑（21 个方法）- 引导曲线参数使用 SAFEARRAY(VT_DISPATCH)

### 1.7 其他零件特征

#### Threads 集合（3 个方法）

- [X] `Add` - 通过 `create_thread`
- [X] `AddEx` - 通过 `create_thread_ex`

#### Ribs 集合（2 个方法）

- [X] `Add` - 通过 `create_rib`

#### Slots 集合（6 个方法）

- [X] `Add` - 通过 `create_slot`
- [X] `AddEx` - 通过 `create_slot_ex`
- [X] `AddSync` - 通过 `create_slot_sync`
- [X] `AddMultiBody` / `AddSyncMultiBody` - 通过 `create_slot_multi_body`, `create_slot_sync_multi_body`

#### Blends 集合（4 个方法）

- [X] `Add` - 通过 `create_blend`
- [X] `AddVariable` - 通过 `create_blend_variable`
- [X] `AddSurfaceBlend` - 通过 `create_blend_surface`

#### Beads 集合（2 个方法）

- [X] `Add` - 通过 `create_bead`

#### DeleteFaces 集合（4 个方法）

- [X] `Add` - 通过 `delete_faces`
- [X] `AddNoHeal` - 通过 `delete_faces_no_heal`

#### DeleteHoles 集合（3 个方法）

- [X] `Add` - 通过 `create_delete_hole`
- [X] `AddByFace` - 通过 `delete_hole_by_face`

#### DeleteBlends 集合（2 个方法）

- [X] `Add` - 通过 `create_delete_blend`

#### Dimples 集合（3 个方法）

- [X] `Add` - 通过 `create_dimple`
- [X] `AddEx` - 通过 `create_dimple_ex`

#### DrawnCutouts 集合（3 个方法）

- [X] `Add` - 通过 `create_drawn_cutout`
- [X] `AddEx` - 通过 `create_drawn_cutout_ex`

#### EmbossFeatures 集合（2 个方法）

- [X] `Add` - 通过 `create_emboss`

#### Lips 集合（2 个方法）

- [X] `Add` - 通过 `create_lip`

#### Louvers 集合（3 个方法）

- [X] `Add` - 通过 `create_louver`
- [X] `AddSync` - 通过 `create_louver_sync`

#### Gussets 集合（3 个方法）

- [X] `AddByProfile` / `AddByBend` - 通过 `create_gusset`

#### Thickens 集合（3 个方法）

- [X] `Add` - 通过 `thicken_surface`
- [X] `AddSync` - 通过 `create_thicken_sync`

#### MirrorCopies 集合（4 个方法）

- [X] `AddSync` - 通过 `create_mirror`，仅适用于同步文档；被镜像的特征本身也必须以同步方式构建（已实时验证并检查体积）。有序模式的 `Add` 只会记录特征，不会构建任何内容。

- ~~`AddSyncEx`~~ - `create_mirror_sync_ex` 会拒绝执行：该签名无法通过后期绑定使用

#### Etches 集合

- [X] `Add` - 通过 `create_etch`

#### Splits 集合

- [X] `Add` - 通过 `create_split`

#### BoxFeatures 集合（7 个方法）

- [X] `AddByCenter` / `AddByTwoPoints` / `AddByThreePoints` - 通过箱体工具
- [X] `AddCutoutByCenter` - 通过 `create_box_cutout_by_center`
- [X] `AddCutoutByTwoPoints` - 通过 `create_box_cutout`
- [X] `AddCutoutByThreePoints` - 通过 `create_box_cutout_by_three_points`

#### CylinderFeatures 集合（3 个方法）

- [X] `AddByCenterAndRadius` - 通过 `create_cylinder`
- [X] `AddCutoutByCenterAndRadius` - 通过 `create_cylinder_cutout`

#### SphereFeatures 集合（3 个方法）

- [X] `AddByCenterAndRadius` - 通过 `create_sphere`
- [X] `AddCutoutByCenterAndRadius` - 通过 `create_sphere_cutout`

### 1.8 钣金特征

#### Flanges 集合（9 个 Add 方法）

- [X] `Add` - 通过 `create_flange`
- [X] `AddByMatchFace` - 通过 `create_flange_by_match_face`
- [X] `AddSync` - 通过 `create_flange_sync`
- [X] `AddFlangeByFace` - 通过 `create_flange_by_face`
- [X] `AddByBendDeductionOrBendAllowance` - 通过 `create_flange_with_bend_calc`
- [X] `AddByMatchFaceAndBendDeductionOrBendAllowance` - 通过 `create_flange_match_face_with_bend`
- [X] `AddFlangeByFaceAndBendDeductionOrBendAllowance` - 通过 `create_flange_by_face_with_bend`
- [X] `AddSyncByBendDeductionOrBendAllowance` - 通过 `create_flange_sync_with_bend_calc`

#### ContourFlanges 集合（8 个 Add 方法）

- [X] `Add`（通过 Models.AddBaseContourFlange）- 通过 `create_base_flange`
- [X] `AddByBendDeductionOrBendAllowance` - 通过 `create_base_contour_flange_advanced`
- [X] `AddEx` - 通过 `create_contour_flange_ex`
- [X] `AddSync` - 通过 `create_contour_flange_sync`
- [X] `Add3` - 通过 `create_contour_flange_v3`
- [X] `AddSyncEx` - 通过 `create_contour_flange_sync_ex`
- [X] `AddSyncByBendDeductionOrBendAllowance` - 通过 `create_contour_flange_sync_with_bend`

#### Bends 集合（3 个方法）

- [X] `Add` - 通过 `create_bend`
- [X] `AddByBendDeductionOrBendAllowance` - 通过 `create_bend_with_calc`

#### MultiEdgeFlanges（不是集合，而是一种特征类型）

- [X] **多边折边** - 通过 `create_multi_edge_flange`

#### Jogs 集合

- [X] **错位折弯特征** - 通过 `create_jog`

#### Hems 集合

- [X] **卷边特征** - 通过 `create_hem`

#### CloseCorners 集合

- [X] **闭合角** - 通过 `create_close_corner`

#### ConvertPartToSM

- [X] **将实体零件转换为钣金** - 通过 `convert_part_to_sheet_metal`

### 1.9 Profile/Sketch 接口（26 个方法）

- [X] `End`（关闭草图）- 通过 `close_sketch`
- [X] `SetAxisOfRevolution` - 通过 `set_axis_of_revolution`
- [X] `ToggleConstruction` - 通过 `draw_construction_line`（内部使用）
- [X] `IsConstructionElement` - 内部使用
- [X] `ProjectEdge` - 通过 `project_edge`
- [X] `IncludeEdge` - 通过 `include_edge`
- [X] `ProjectSilhouetteEdges` - 通过 `project_silhouette_edges`
- [X] `ProjectRefPlane` - 通过 `project_ref_plane`
- [X] `IncludeRegionFaces` - 通过 `include_region_faces`
- [X] `Offset2d` - 通过 `offset_sketch_2d`
- [X] `ChainLocate` - 通过 `chain_locate`
- [X] `ConvertToCurve` - 通过 `convert_to_curve`
- [X] `CleanGeometry2d` - 通过 `clean_sketch_geometry`
- [X] `Paste` - 通过 `sketch_paste`
- [X] `OrderedGeometry` - 通过 `get_ordered_geometry`
- [X] `GetMatrix` - 通过 `get_sketch_matrix`

### 1.10 特征编辑（特征对象的通用方法）

这些方法几乎存在于所有单独的特征对象（ExtrudedProtrusion、
RevolvedCutout、Round、Chamfer、Hole 等）上，可在创建后编辑特征：

- [X] `GetDimensions` - 通过 `get_feature_dimensions`
- [X] `GetProfiles` - 通过 `get_feature_profiles`；`SetProfiles` 尚未实现
- [X] `GetDirection1Extent` / `ApplyDirection1Extent` - 通过 `get_direction1_extent`, `set_direction1_extent`
- [X] `GetDirection2Extent` / `ApplyDirection2Extent` - 通过 `get_direction2_extent`, `set_direction2_extent`
- [X] `GetFromFaceOffsetData` / `SetFromFaceOffsetData` - 通过 `get_from_face_offset`, `set_from_face_offset`
- [X] `GetThinWallOptions` / `SetThinWallOptions` - 通过 `get_thin_wall_options`, `set_thin_wall_options`
- [X] `GetBodyArray` / `SetBodyArray` - 通过 `get_body_array`, `set_body_array`
- [X] `GetToFaceOffsetData` / `SetToFaceOffsetData` - 通过 `get_to_face_offset`, `set_to_face_offset`
- [X] `GetDirection1Treatment` / `ApplyDirection1Treatment` - 通过 `get_direction1_treatment`, `apply_direction1_treatment`
- [X] `ConvertToCutout` / `ConvertToProtrusion` - 通过 `convert_feature_type`
- [X] `GetStatusEx` - 通过 `get_feature_status`
- [X] `GetTopologyParents` - 通过 `get_feature_parents`

### 1.11 零件文档方法

- [X] `Recompute`（文档级）- 通过 `recompute(scope="document")`
- [X] `UserPhysicalProperties`（获取）- 通过 `query_body(property="user_physical_properties")`

**影响**：特征编辑方法使现有特征可进行参数化编辑，而不仅仅是创建。

---

## 第 2 部分：装配（assembly.tlb）

### 2.1 Occurrences 集合（13 个 Add 方法）

- [X] `AddByFilename` - 通过 `place_component`
- [X] `AddWithMatrix` - 通过 `place_component`（带位置）
- [X] `AddWithTransform` - 通过 `assembly_add_component_with_transform`
- [X] `AddFamilyByFilename` - 通过 `assembly_add_family_member`
- [X] `AddFamilyWithTransform` - 通过 `assembly_add_family_with_transform`
- [X] `AddFamilyWithMatrix` - 通过 `assembly_add_family_with_matrix`
- [X] `AddByTemplate` - 通过 `assembly_add_by_template`
- [X] `AddAsAdjustablePart` - 通过 `assembly_add_adjustable_part`
- [X] `AddTube` - 通过 `add_tube`
- [X] `ReorderOccurrence` - 通过 `assembly_reorder_occurrence`
- [X] `GetOccurrence` - 通过 `assembly_get_occurrence`

### 2.2 Occurrence 接口（66 个方法、73 个属性）

- [X] `Delete` - 通过 `delete_component`
- [X] `GetTransform` / `GetMatrix` - 通过 `get_component_transform`
- [X] `PutMatrix` - 通过 `update_component_position`
- [X] `Replace` - 通过 `replace_component`
- [X] `Select`（隐式）- 通过选择工具
- [X] `PutTransform` - 通过 `assembly_put_transform_euler`
- [X] `PutOrigin` - 通过 `assembly_put_origin`
- [X] `Move` - 通过 `occurrence_move`
- [X] `Rotate` - 通过 `occurrence_rotate`
- [X] `Mirror` - 通过 `mirror_component`
- [X] `MakeWritable` - 通过 `assembly_make_writable`
- [X] `IsTube` - 通过 `assembly_is_tube`
- [X] `GetTube` - 通过 `get_tube`
- [X] `SwapFamilyMember` - 通过 `assembly_swap_family_member`
- [X] `GetAdjustablePart` - 通过 `assembly_get_adjustable_part`
- [X] `GetFaceStyle2` - 通过 `assembly_get_face_style`

尚未公开的关键属性：

- [X] `Visible` (get/put) - 通过 `set_component_visibility`
- [X] `Subassembly` (get) - 通过 `is_subassembly`
- [X] `SubOccurrences` (get) - 通过 `get_sub_occurrences`
- [X] `Bodies` (get) - 通过 `assembly_get_occurrence_bodies`
- [X] `OccurrenceDocument` (get) - 通过 `get_occurrence_document`
- [X] `DisplayName` (get) - 通过 `get_component_display_name`
- [X] `Style` (get) - 通过 `assembly_get_occurrence_style`

### 2.3 装配关系（6 种关系类型）

**Relations3d 集合**：

- [X] 遍历并读取关系 - 通过 `get_assembly_relations`
- [X] `AddPlanar` - 通过 `assembly_add_planar_relation`
- [X] `AddAxial` - 通过 `assembly_add_axial_relation`
- [X] `AddAngular` - 通过 `assembly_add_angular_relation`
- [X] `AddPoint` - 通过 `assembly_add_point_relation`
- [X] `AddTangent` - 通过 `assembly_add_tangent_relation`
- [X] `AddGear` - 通过 `assembly_add_gear_relation`

**单个关系的编辑**（PlanarRelation3d、AxialRelation3d 等）：

- [X] `Offset` (get/put) - 通过 `assembly_get_relation_offset`, `assembly_set_relation_offset`
- [X] `Angle` (get/put) - 通过 `assembly_get_relation_angle`, `assembly_set_relation_angle`
- [X] `NormalsAligned` (get/put) - 通过 `assembly_get_normals_aligned`, `assembly_set_normals_aligned`
- [X] `Suppress` (put True/False) - 通过 `assembly_suppress_relation`, `assembly_unsuppress_relation`
- [X] `Delete` - 通过 `assembly_delete_relation`
- [X] `GetGeometry1` / `GetGeometry2` - 通过 `assembly_get_relation_geometry`
- [X] `RatioValue1` / `RatioValue2` - 通过 `assembly_get_gear_ratio`

### 2.4 装配特征

#### AssemblyFeaturesExtrudedCutout（23 个方法）

- [X] `Add` - 通过 `assembly_create_extruded_cutout`

#### AssemblyFeaturesHole（23 个方法）

- [X] `Add` - 通过 `assembly_create_hole`

#### AssemblyFeaturesRevolvedCutout（21 个方法）

- [X] `Add` - 通过 `assembly_create_revolved_cutout`

#### AssemblyFeaturesExtrudedProtrusion（21 个方法）

- [X] `Add` - 通过 `assembly_create_extruded_protrusion`

#### AssemblyFeaturesRevolvedProtrusion（19 个方法）

- [X] `Add` - 通过 `assembly_create_revolved_protrusion`

#### AssemblyFeaturesMirror（13 个方法）

- [X] `Add` - 通过 `assembly_create_mirror`

#### AssemblyFeaturesPattern（13 个方法）

- [X] `Add` - 通过 `assembly_create_pattern`

#### AssemblyFeaturesSweptProtrusion

- [X] `Add` - 通过 `assembly_create_swept_protrusion`

#### AssemblyFeatures 重算

- [X] `Recompute` - 通过 `assembly_recompute_features`

### 2.5 专用装配功能

- [X] `StructuralFrames.Add` / `AddByOrientation` - 通过 `structural_frame`
- [X] `Cables.Add` / `Wires.Add` / `Bundles.Add` - 通过 `wiring`（SAFEARRAY - 可能需要运行时验证）
- [X] `Occurrences.AddTube` / `Occurrence.GetTube` - 通过 `add_assembly_component(method="tube")`, `query_component(property="tube")`
- [X] `VirtualComponentOccurrences.Add` / `AddAsPreDefined` / `AddBIDM` - 通过 `virtual_component`
- [X] `Splices.Add` - 通过 `wiring(type="splice")`
- [ ] `InternalComponent` - 类型库中未找到 Add 方法

---

## 第 3 部分：工程图/绘图（draft.tlb）

### 3.1 DrawingViews 集合（11 个 Add 方法）

- [X] `Add`（通过 AddPartView 变通实现）- 通过 `create_drawing`, `add_assembly_drawing_view`
- [X] `AddWithConfiguration` - 通过 `add_drawing_view_with_config`
- [X] `AddByFold` - 通过 `add_projected_view`
- [X] `AddByAuxiliaryFold` - 通过 `add_auxiliary_view`
- [X] `AddByDetailEnvelope` - 通过 `add_detail_view`
- [X] `AddDraftView` - 通过 `add_draft_view`
- [X] `AddByDraftView` - 通过 `add_by_draft_view`
- [X] `AddAssemblyView` - 通过 `add_assembly_drawing_view_ex`
- [X] `Align` / `Unalign` - 通过 `align_drawing_views`

### 3.2 DrawingView 接口（59 个方法、155 个属性）

关键方法：

- [X] `GetSectionCuts` / `AddSectionCut` - 通过 `get_section_cuts`, `add_section_cut`
- [X] `Update` - 通过 `update_drawing_view`
- [X] `Activate` - 通过 `activate_drawing_view`
- [X] `Deactivate` - 通过 `deactivate_drawing_view`
- [X] `Delete` - 通过 `delete_drawing_view`
- [X] `Move` - 通过 `move_drawing_view`
- [X] `SetOrientation` - 通过 `set_drawing_view_orientation`
- [X] `Count` - 通过 `get_drawing_view_count`（在集合上调用）

关键属性：

- [X] `Scale` (get/put) - 通过 `get_drawing_view_scale` / `set_drawing_view_scale`
- [X] `ShowHiddenEdges` (get/put) - 通过 `show_hidden_edges`, `get_drawing_view_info`
- [X] `ShowTangentEdges` (get/put) - 通过 `show_tangent_edges`
- [X] `DisplayMode` (get/put) - 通过 `set_drawing_view_display_mode`, `get_drawing_view_info`
- [X] `ModelLink` (get) - 通过 `get_drawing_view_model_link`
- [X] `Dimensions` (get) - 通过 `get_drawing_view_dimensions`

### 3.3 Sheet 接口（23 个方法、63 个属性）

- [X] `AddDrawingView`（通过 DrawingViews）- 通过绘图工具
- [X] Activate - 通过 `activate_sheet`
- [X] Delete - 通过 `delete_sheet`
- [X] Rename - 通过 `rename_sheet`
- [X] `Sections` (get) - 通过 `get_sheet_sections`
- [X] `Dimensions` (get) - 通过 `get_sheet_dimensions`
- [X] `Balloons` (get) - 通过 `get_sheet_balloons`
- [X] `TextBoxes` (get) - 通过 `get_sheet_text_boxes`
- [X] `DrawingObjects` (get) - 通过 `get_sheet_drawing_objects`

### 3.4 注释与尺寸

- [X] `add_dimension` - 基本线性尺寸
- [X] `add_angular_dimension` - 角度尺寸
- [X] `add_radial_dimension` - 半径尺寸
- [X] `add_diameter_dimension` - 直径尺寸
- [X] `add_ordinate_dimension` - 纵坐标尺寸标注
- [X] `add_balloon` - 气泡注释
- [X] `add_note` - 独立文本
- [X] `add_leader` - 引线注释
- [X] `add_text_box` - 文本框
- [X] `add_center_mark` - 圆形特征的中心标记
- [X] `add_centerline` - 中心线注释
- [X] `add_surface_finish_symbol` - 表面粗糙度（GD&T）
- [X] `add_weld_symbol` - 焊接注释
- [X] `add_geometric_tolerance` - 几何公差（FCF）
- [X] **零件明细表** - 通过 `create_parts_list`（工程图上的 BOM 表格）

- ~~**孔表**（HoleTable2 接口，86 个成员）- 集合中没有 Add 方法 — 无法通过 COM 编程创建~~

- [X] **折弯表** - 通过 `create_bend_table`（DraftBendTables.Add）

### 3.5 DraftPrintUtility（10 个方法）

- [X] `PrintOut` - 通过 `print_drawing`
- [X] `PrintDocument`（完整参数）- 通过 `print_control(action="print_full")`
- [X] `SetPrinter` - 通过 `set_printer`
- [X] `GetPrinter` - 通过 `get_printer`
- [X] 纸张尺寸控制 - 通过 `set_paper_size`

### 3.6 工程图文档方法

- [X] `GetGlobalParameter` / `SetGlobalParameter` - 通过 `draft_config(action="get_global"/"set_global")`
- [X] `UpdateAllViews` - 通过 `manage_drawing_view(action="update_all")`
- [X] `GetSymbolFileOrigin` / `SetSymbolFileOrigin` - 通过 `draft_config(action="get_origin"/"set_origin")`

---

## 第 4 部分：框架（framewrk.tlb）

### 4.1 Application 接口（81 个方法）

- [X] 连接 / GetActiveObject - 通过 `connect_to_solidedge`
- [X] Quit - 通过 `quit_application`
- [X] `DoIdle` - 通过 `do_idle`
- [X] `StartCommand` - 通过 `start_command`
- [X] `AbortCommand` - 通过 `abort_command`
- [X] `GetGlobalParameter` / `SetGlobalParameter` - 通过 `get_global_parameter`, `set_global_parameter`

- ~~`GetModelessTaskEventSource` - 事件处理（不可行：需要事件接收器）~~

- [X] `Activate` - 通过 `activate_application`
- [X] `RunMacro` - 通过 `run_macro`
- [X] `ConvertByFilePath` - 通过 `convert_by_file_path`
- [X] `ArrangeWindows` - 通过 `arrange_windows`
- [X] `ActiveCommand` (get) - 通过 `get_active_command`
- [X] `GetDefaultTemplatePath` / `SetDefaultTemplatePath` - 通过 `app_config(property="get_template"/"set_template")`

关键属性：

- [X] `ActiveDocument` - 通过文档工具
- [X] `ActiveEnvironment` - 通过 `get_active_environment`
- [X] `StatusBar` (get/put) - 通过 `get_status_bar`, `set_status_bar`
- [X] `DisplayAlerts` (get/put) - 已通过 `set_performance_mode(display_alerts=...)` 覆盖
- [X] `Visible` (get/put) - 通过 `get_visible`, `set_visible`

- ~~`SensorEvents` - 传感器监控（不可行：需要事件接收器）~~

### 4.2 Documents 集合

- [X] `Add` - 通过 `create_document`
- [X] `Open` - 通过 `open_document(method="foreground")`
- [X] `OpenInBackground` - 通过 `open_document(method="background")`
- [X] `OpenWithTemplate` - 通过 `open_document(method="with_template")`
- [X] `OpenWithFileOpenDialog` - 通过 `open_document(method="dialog")`

### 4.3 View 接口（60 个方法）

- [X] `Fit` - 通过 `zoom_fit`
- [X] `SetRenderMode` - 通过 `set_display_mode`
- [X] `ApplyNamedView` - 通过 `set_view`
- [X] `SaveAsImage` - 通过 `capture_screenshot`
- [X] `GetCamera` / `SetCamera` - 通过 `get_camera`, `set_camera`
- [X] `RotateCamera` - 通过 `rotate_view`
- [X] `PanCamera` - 通过 `pan_view`
- [X] `ZoomCamera` - 通过 `zoom_view`
- [X] `TransformModelToDC` / `TransformDCToModel` - 通过 `transform_model_to_screen`, `transform_screen_to_model`
- [X] `Update` - 通过 `refresh_view`
- [X] `BeginCameraDynamics` / `EndCameraDynamics` - 通过 `begin_camera_dynamics`, `end_camera_dynamics`

### 4.4 Variables 接口（13 个方法）

- [X] `Item` / 遍历 - 通过 `get_variables`, `get_variable`
- [X] `Edit` / 设置值 - 通过 `set_variable`
- [X] `Add` - 通过 `add_variable`
- [X] `AddFromClipboard` - 通过 `add_variable_from_clipboard`
- [X] `PutName` / `GetName` - 通过 `rename_variable`
- [X] `Translate` - 通过 `translate_variable`
- [X] `Query` - 通过 `query_variables`
- [X] `GetFormula` / `Formula` (put) - 通过 `get_variable_formula`, `set_variable_formula`
- [X] `GetDisplayName` / `GetSystemName` - 通过 `get_variable_names`
- [X] `CopyToClipboard` - 通过 `copy_variable_to_clipboard`

### 4.5 SelectSet 接口（13 个方法）

- [X] `RemoveAll` - 通过 `clear_select_set`
- [X] `Item` / `Count` - 通过 `get_select_set`
- [X] `Add` - 通过 `select_add`
- [X] `Remove` - 通过 `select_remove`
- [X] `AddAll` - 通过 `select_all`
- [X] `Copy` / `Cut` / `Delete` - 通过 `select_copy`, `select_cut`, `select_delete`
- [X] `SuspendDisplay` / `ResumeDisplay` / `RefreshDisplay` - 通过 `select_suspend_display`, `select_resume_display`, `select_refresh_display`

### 4.6 其他框架接口

#### MatTable（59 个方法）

- [X] 密度设置 - 通过 `set_material_density`
- [X] `ApplyMaterial` - 通过 `set_material`
- [X] `GetMaterialList` - 通过 `get_material_list`
- [X] `GetMatPropValue` - 通过 `get_material_property`
- [X] 材料库访问 - 通过 `get_material_library`
- [X] 按名称设置材料 - 通过 `set_material_by_name`

#### Layer 接口（15 个方法）

- [X] `Add` / `SetActive` - 通过 `add_layer`, `activate_layer`
- [X] `Visible` / `Selectable` - 通过 `set_layer_properties`, `get_layers`
- [X] `Delete` - 通过 `delete_layer`

#### FaceStyle 接口（49 个方法、69 个属性）

- [X] 基本实体颜色 - 通过 `set_body_color`, `set_face_color`
- [X] `Texture` - 通过 `set_face_texture`
- [X] `Transparency` - 通过 `set_body_opacity`
- [X] `Reflectivity` - 通过 `set_body_reflectivity`

---

## 第 5 部分：其他类型库

### 5.1 几何类型库（geometry.tlb）- 68 个接口

用于精确几何查询的关键接口：

- [X] `Body` - 通过 `get_body_extreme_point`, `get_body_shells`, `get_body_vertices`, `get_faces_by_ray`, `is_point_inside_body`
- [X] `Face` - 通过 `get_face_normal`, `get_face_geometry`, `get_face_loops`, `get_face_curvature`
- [X] `Edge` - 通过 `get_edge_endpoints`, `get_edge_length`, `get_edge_tangent`, `get_edge_geometry`, `get_edge_curvature`
- [X] `Vertex` - 通过 `get_vertex_point`

- ~~`Curve2d` / `Curve3d` - 参数曲线访问（底层接口，已由边/面几何工具覆盖）~~

- [X] `BSplineCurve` / `BSplineSurface` - 通过 `get_bspline_curve_info`, `get_bspline_surface_info`
- [X] `Loop` - 通过 `get_face_loops`
- [X] `Shell` - 通过 `get_shell_info`, `get_body_shells`, `is_point_inside_body`

### 5.2 FrameworkSupport（fwksupp.tlb）- 228 个接口

二维几何与注释图元：

- [X] `Lines2d` / `Circles2d` / `Arcs2d` - 通过 `get_lines2d`, `get_circles2d`, `get_arcs2d`
- [X] `Dimensions` - 通过 `add_distance_dimension`, `add_length_dimension`, `add_radius_dimension_2d`, `add_angle_dimension_2d`
- [X] `SmartFrames2d` - 通过 `add_smart_frame`, `add_smart_frame_by_origin`
- [X] `Symbols` - 通过 `add_symbol`, `get_symbols`

- ~~`BalloonTypes` / `BalloonNotes` - 气泡注释（已由 `add_balloon` 覆盖）~~

- [X] `PMI` - 通过 `get_pmi_info`, `set_pmi_visibility`

---

## 已知限制

有关哪些调用会拒绝执行及其原因（并附有相应证据）的权威列表见 `VERIFICATION_STATUS.md`。本文档展示的是接入层面的情况。

1. **装配关系**接收的是 `Reference` 对象，而不是面：`AssemblyDocument.CreateReference(occurrence, face)`。平面和轴向关系以及配合/对齐约束均可通过此方式构建；角度约束仍会拒绝执行（无法选择其元素）。
2. **特征阵列**（非 Ex 变体）：`AddByRectangular`、`AddByCircular`、`AddByCurve` 需要 SAFEARRAY(IDispatch)，但在后期绑定中会失败。请改用 `Ex` 变体。
3. **RecognizeAndCreatePatterns**：SAFEARRAY(Hole*) + 输入/输出数组参数 — 后期绑定下不可行
4. **Shell/Thinwalls** 需要选择开放面的面，无法通过 COM 自动化
5. **通过 models.Add*Cutout 执行切除**不起作用 - 必须使用集合级方法（ExtrudedCutouts.AddFiniteMulti）
6. **镜像副本**：有序模式的 `Add` 只会记录特征，不会构建任何内容；当零件和被镜像特征均为同步模式时，`AddSync` 才会构建，且 `create_mirror` 已通过体积验证。`AddSyncEx` 会拒绝执行。
7. 通过 models.AddExtrudedProtrusionWithThinWall 执行**薄壁/贯通拉伸**时，存在未知的额外参数
8. **事件接收器**（GetModelessTaskEventSource、SensorEvents）：需要设置 COM 事件接收器，在 MCP 工具模型中不可行
9. **BlueSurf 完整编辑**（21 个方法）：引导曲线使用多个 SAFEARRAY(VT_DISPATCH) 参数 — 基本创建可用，但完整编辑接口不可行

---

## 第 6 部分：关键常量参考

`constant.tlb` 中有 745 个枚举。以下枚举对新实现最为重要：

| 枚举                            | 成员数 | 用途                             |
| ------------------------------- | ------ | -------------------------------- |
| FeaturePropertyConstants        | 258    | 所有特征操作（方向、范围、类型） |
| FeatureTypeConstants            | 129    | 特征类型识别                     |
| ObjectType                      | 130    | COM 对象类型识别                 |
| ApplicationGlobalConstants      | 497    | 应用程序设置和命令 ID            |
| RefPlaneCreationMethodConstants | 39     | 参考平面创建方式                 |
| DimConstraintTypeConstants      | 71     | 尺寸类型                         |
| KeyPointType                    | 54     | 关键点选择类型                   |
| seLocateFilterConstants         | 77     | 选择筛选器                       |
| DrawingViewTypeConstants        | 44     | 工程图视图类型                   |
| ImportOptionConstants           | 53     | 文件导入选项                     |

**全部 14,575 个枚举值均可在 `reference/typelib_dump.json` 中查询**。

---

### 结构

```
src/solidedge_mcp/
├── server.py              <-- 精简入口（少于 100 行）
├── tools/                 <-- 模块化工具定义
│   ├── __init__.py        <-- register_tools(mcp) 函数
│   ├── connection.py
│   ├── documents.py
│   ├── sketching.py
│   ├── features.py
│   ├── assembly.py
│   ├── query.py
│   ├── export.py
│   └── diagnostics.py
└── backends/              <-- 现有：核心逻辑（未更改）
```
