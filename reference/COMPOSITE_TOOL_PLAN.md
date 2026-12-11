# 复合工具整合计划（修订版）

> **历史记录。** 此计划于 2026 年 2 月执行。下方计数描述的是当时计划中的状态，并非当前服务器的状态；`VERIFICATION_STATUS.md` 记录了实测数字。

## 目标

通过将相关工具合并为使用 `method` 或 `type` 判别参数的**复合工具**，将工具数量从 **514 → ~130**。不会损失任何功能——后端调用保持不变。

> [!NOTE]
> [资源迁移](file:///c:/Users/tyler/Dev/repos/SolidEdge_MCP/reference/RESOURCE_MIGRATION_PLAN.md) 已经将 52 个只读工具转换为 MCP Resources。
> 此计划面向剩余的 **514 个操作工具**。此外，~30 个剩余的
> query.py 和 export.py 中的只读 `get_*` 工具可在后续的第 2 阶段迁移为资源，
> （见附录 A），最终总数可降至约 100 个工具 + 约 82 个资源。

---

## 复合工具模式

每个复合工具根据 `method` 或 `type` 字符串参数分派到相应的后端方法：

```python
@mcp.tool()
def create_extrude(
    method: str = "finite",
    distance: float = 0.01,
    direction: str = "Normal",
    wall_thickness: float | None = None,
    from_plane_index: int | None = None,
    to_plane_index: int | None = None,
    keypoint_or_body: int | None = None,
) -> dict:
    """Create an extruded protrusion.

    method: 'finite' | 'infinite' | 'through_next' | 'from_to' | 'thin_wall'
            | 'symmetric' | 'through_next_v2' | 'from_to_v2' | 'by_keypoint'
            | 'from_to_single' | 'through_next_single'
    """
    match method:
        case "finite":
            return feature_manager.create_extrude(distance, direction)
        case "infinite":
            return feature_manager.create_extrude_infinite(direction)
        # ... etc
```

---

## 第 1 部分：特征工具 (features.py) — 210 → 55

### 分组 1: `create_extrude` — 11 → 1

| 当前工具                               | 方法值                  |
| -------------------------------------- | ----------------------- |
| `create_extrude`                     | `finite` (默认)       |
| `create_extrude_infinite`            | `infinite`            |
| `create_extrude_through_next`        | `through_next`        |
| `create_extrude_from_to`             | `from_to`             |
| `create_extrude_thin_wall`           | `thin_wall`           |
| `create_extrude_symmetric`           | `symmetric`           |
| `create_extrude_through_next_v2`     | `through_next_v2`     |
| `create_extrude_from_to_v2`          | `from_to_v2`          |
| `create_extrude_by_keypoint`         | `by_keypoint`         |
| `create_extrude_from_to_single`      | `from_to_single`      |
| `create_extrude_through_next_single` | `through_next_single` |

**节省: 10**

### 分组 2: `create_revolve` — 8 → 1

| 当前工具                            | 方法值               |
| ----------------------------------- | -------------------- |
| `create_revolve`                  | `full` (默认)      |
| `create_revolve_finite`           | `finite`           |
| `create_revolve_sync`             | `sync`             |
| `create_revolve_finite_sync`      | `finite_sync`      |
| `create_revolve_thin_wall`        | `thin_wall`        |
| `create_revolve_by_keypoint`      | `by_keypoint`      |
| `create_revolve_full`             | `full_360`         |
| `create_revolve_by_keypoint_sync` | `by_keypoint_sync` |

**节省: 7**

### 分组 3: `create_extruded_cutout` — 10 → 1

| 当前工具                                          | 方法值                     |
| ------------------------------------------------- | -------------------------- |
| `create_extruded_cutout`                        | `finite` (默认)          |
| `create_extruded_cutout_through_all`            | `through_all`            |
| `create_extruded_cutout_through_next`           | `through_next`           |
| `create_extruded_cutout_from_to`                | `from_to`                |
| `create_extruded_cutout_from_to_v2`             | `from_to_v2`             |
| `create_extruded_cutout_by_keypoint`            | `by_keypoint`            |
| `create_extruded_cutout_through_next_single`    | `through_next_single`    |
| `create_extruded_cutout_multi_body`             | `multi_body`             |
| `create_extruded_cutout_from_to_multi_body`     | `from_to_multi_body`     |
| `create_extruded_cutout_through_all_multi_body` | `through_all_multi_body` |

**节省: 9**

### 分组 4: `create_revolved_cutout` — 6 → 1

| 当前工具                               | 方法值            |
| -------------------------------------- | ----------------- |
| `create_revolved_cutout`             | `finite` (默认) |
| `create_revolved_cutout_sync`        | `sync`          |
| `create_revolved_cutout_by_keypoint` | `by_keypoint`   |
| `create_revolved_cutout_multi_body`  | `multi_body`    |
| `create_revolved_cutout_full`        | `full`          |
| `create_revolved_cutout_full_sync`   | `full_sync`     |

**节省: 5**

### 分组 5: `create_normal_cutout` — 5 → 1

| 当前工具                              | 方法值            |
| ------------------------------------- | ----------------- |
| `create_normal_cutout`              | `finite` (默认) |
| `create_normal_cutout_through_all`  | `through_all`   |
| `create_normal_cutout_from_to`      | `from_to`       |
| `create_normal_cutout_through_next` | `through_next`  |
| `create_normal_cutout_by_keypoint`  | `by_keypoint`   |

**节省: 4**

### 分组 6: `create_lofted_cutout` — 2 → 1

| 当前工具                      | 方法值           |
| ----------------------------- | ---------------- |
| `create_lofted_cutout`      | `basic` (默认) |
| `create_lofted_cutout_full` | `full`         |

**节省: 1**

### 分组 7: `create_swept_cutout` — 2 → 1

| 当前工具                           | 方法值           |
| ---------------------------------- | ---------------- |
| `create_swept_cutout`            | `basic` (默认) |
| `create_swept_cutout_multi_body` | `multi_body`   |

**节省: 1**

### 分组 8: `create_helix` — 8 → 1

| 当前工具                                | 方法值                     |
| --------------------------------------- | -------------------------- |
| `create_helix`                        | `finite` (默认)          |
| `create_helix_sync`                   | `sync`                   |
| `create_helix_thin_wall`              | `thin_wall`              |
| `create_helix_sync_thin_wall`         | `sync_thin_wall`         |
| `create_helix_from_to`                | `from_to`                |
| `create_helix_from_to_thin_wall`      | `from_to_thin_wall`      |
| `create_helix_from_to_sync`           | `from_to_sync`           |
| `create_helix_from_to_sync_thin_wall` | `from_to_sync_thin_wall` |

**节省: 7**

### 分组 9: `create_helix_cutout` — 4 → 1

| 当前工具                             | 方法值            |
| ------------------------------------ | ----------------- |
| `create_helix_cutout`              | `finite` (默认) |
| `create_helix_cutout_sync`         | `sync`          |
| `create_helix_cutout_from_to`      | `from_to`       |
| `create_helix_cutout_from_to_sync` | `from_to_sync`  |

**节省: 3**

### 分组 10: `create_loft` — 2 → 1

| 当前工具                  | 方法值           |
| ------------------------- | ---------------- |
| `create_loft`           | `solid` (默认) |
| `create_loft_thin_wall` | `thin_wall`    |

**节省: 1**

### 分组 11: `create_sweep` — 2 → 1

| 当前工具                   | 方法值           |
| -------------------------- | ---------------- |
| `create_sweep`           | `solid` (默认) |
| `create_sweep_thin_wall` | `thin_wall`    |

**节省: 1**

### 分组 12: `create_extruded_surface` — 5 → 1

| 当前工具                                | 方法值            |
| --------------------------------------- | ----------------- |
| `create_extruded_surface`             | `finite` (默认) |
| `create_extruded_surface_from_to`     | `from_to`       |
| `create_extruded_surface_by_keypoint` | `by_keypoint`   |
| `create_extruded_surface_by_curves`   | `by_curves`     |
| `create_extruded_surface_full`        | `full`          |

**节省: 4**

### 分组 13: `create_revolved_surface` — 5 → 1

| 当前工具                                | 方法值            |
| --------------------------------------- | ----------------- |
| `create_revolved_surface`             | `finite` (默认) |
| `create_revolved_surface_sync`        | `sync`          |
| `create_revolved_surface_by_keypoint` | `by_keypoint`   |
| `create_revolved_surface_full`        | `full`          |
| `create_revolved_surface_full_sync`   | `full_sync`     |

**节省: 4**

### 分组 14: `create_lofted_surface` — 2 → 1

| 当前工具                     | 方法值           |
| ---------------------------- | ---------------- |
| `create_lofted_surface`    | `basic` (默认) |
| `create_lofted_surface_v2` | `v2`           |

**节省: 1**

### 分组 15: `create_swept_surface` — 2 → 1

| 当前工具                    | 方法值           |
| --------------------------- | ---------------- |
| `create_swept_surface`    | `basic` (默认) |
| `create_swept_surface_ex` | `ex`           |

**节省: 1**

### 分组 16: `thicken` — 2 → 1

| 当前工具                | 方法值           |
| ----------------------- | ---------------- |
| `thicken_surface`     | `basic` (默认) |
| `create_thicken_sync` | `sync`         |

**节省: 1**

### 分组 17: `create_primitive` — 5 → 1

| 当前工具                       | 形状值                    |
| ------------------------------ | ------------------------- |
| `create_box_by_center`       | `box_center`            |
| `create_box_by_two_points`   | `box_two_points` (默认) |
| `create_box_by_three_points` | `box_three_points`      |
| `create_cylinder`            | `cylinder`              |
| `create_sphere`              | `sphere`                |

**节省: 4**

### 分组 18: `create_primitive_cutout` — 3 → 1

| 当前工具                   | 形状值         |
| -------------------------- | -------------- |
| `create_box_cutout`      | `box` (默认) |
| `create_cylinder_cutout` | `cylinder`   |
| `create_sphere_cutout`   | `sphere`     |

**节省: 2**

### 分组 19: `create_hole` — 12 → 1

| 当前工具                        | 方法值              |
| ------------------------------- | ------------------- |
| `create_hole`                 | `finite` (默认)   |
| `create_hole_through_all`     | `through_all`     |
| `create_hole_from_to`         | `from_to`         |
| `create_hole_through_next`    | `through_next`    |
| `create_hole_sync`            | `sync`            |
| `create_hole_finite_ex`       | `finite_ex`       |
| `create_hole_from_to_ex`      | `from_to_ex`      |
| `create_hole_through_next_ex` | `through_next_ex` |
| `create_hole_through_all_ex`  | `through_all_ex`  |
| `create_hole_sync_ex`         | `sync_ex`         |
| `create_hole_multi_body`      | `multi_body`      |
| `create_hole_sync_multi_body` | `sync_multi_body` |

**节省: 11**

### 分组 20: `create_round` — 5 → 1

| 当前工具                       | 方法值               |
| ------------------------------ | -------------------- |
| `create_round`               | `all_edges` (默认) |
| `create_round_on_face`       | `on_face`          |
| `create_variable_round`      | `variable`         |
| `create_round_blend`         | `blend`            |
| `create_round_surface_blend` | `surface_blend`    |

**节省: 4**

### 分组 21: `create_chamfer` — 5 → 1

| 当前工具                           | 方法值              |
| ---------------------------------- | ------------------- |
| `create_chamfer`                 | `equal` (默认)    |
| `create_chamfer_on_face`         | `on_face`         |
| `create_chamfer_unequal`         | `unequal`         |
| `create_chamfer_unequal_on_face` | `unequal_on_face` |
| `create_chamfer_angle`           | `angle`           |

**节省: 4**

### 分组 22: `create_blend` — 3 → 1

| 当前工具                  | 方法值           |
| ------------------------- | ---------------- |
| `create_blend`          | `basic` (默认) |
| `create_blend_variable` | `variable`     |
| `create_blend_surface`  | `surface`      |

**节省: 2**

### 分组 23: `delete_topology` — 4 → 1

| 当前工具                       | 类型值           |
| ------------------------------ | ---------------- |
| `create_delete_hole`         | `hole` (默认)  |
| `create_delete_hole_by_face` | `hole_by_face` |
| `create_delete_blend`        | `blend`        |
| `delete_faces`               | `faces`        |

**节省: 3**

### 分组 24: `create_ref_plane` — 17 → 1

| 当前工具                                         | 方法值                          |
| ------------------------------------------------ | ------------------------------- |
| `create_ref_plane_by_offset`                   | `offset` (默认)               |
| `create_ref_plane_by_angle`                    | `angle`                       |
| `create_ref_plane_by_3_points`                 | `three_points`                |
| `create_ref_plane_midplane`                    | `midplane`                    |
| `create_ref_plane_normal_to_curve`             | `normal_to_curve`             |
| `create_ref_plane_normal_at_distance`          | `normal_at_distance`          |
| `create_ref_plane_normal_at_arc_ratio`         | `normal_at_arc_ratio`         |
| `create_ref_plane_normal_at_distance_along`    | `normal_at_distance_along`    |
| `create_ref_plane_parallel_by_tangent`         | `parallel_by_tangent`         |
| `create_ref_plane_normal_at_keypoint`          | `normal_at_keypoint`          |
| `create_ref_plane_tangent_cylinder_angle`      | `tangent_cylinder_angle`      |
| `create_ref_plane_tangent_cylinder_keypoint`   | `tangent_cylinder_keypoint`   |
| `create_ref_plane_tangent_surface_keypoint`    | `tangent_surface_keypoint`    |
| `create_ref_plane_normal_at_distance_v2`       | `normal_at_distance_v2`       |
| `create_ref_plane_normal_at_arc_ratio_v2`      | `normal_at_arc_ratio_v2`      |
| `create_ref_plane_normal_at_distance_along_v2` | `normal_at_distance_along_v2` |
| `create_ref_plane_tangent_parallel`            | `tangent_parallel`            |

**节省: 16**

### 分组 25: `create_flange` — 8 → 1

| 当前工具                               | 方法值                   |
| -------------------------------------- | ------------------------ |
| `create_flange`                      | `basic` (默认)         |
| `create_flange_by_match_face`        | `by_match_face`        |
| `create_flange_sync`                 | `sync`                 |
| `create_flange_by_face`              | `by_face`              |
| `create_flange_with_bend_calc`       | `with_bend_calc`       |
| `create_flange_sync_with_bend_calc`  | `sync_with_bend_calc`  |
| `create_flange_match_face_with_bend` | `match_face_with_bend` |
| `create_flange_by_face_with_bend`    | `by_face_with_bend`    |

**节省: 7**

### 分组 26: `create_contour_flange` — 5 → 1

| 当前工具                                 | 方法值             |
| ---------------------------------------- | ------------------ |
| `create_contour_flange_ex`             | `ex` (默认)      |
| `create_contour_flange_sync`           | `sync`           |
| `create_contour_flange_sync_with_bend` | `sync_with_bend` |
| `create_contour_flange_v3`             | `v3`             |
| `create_contour_flange_sync_ex`        | `sync_ex`        |

**节省: 4**

### 分组 27: `create_sheet_metal_base` — 4 → 1

| 当前工具                                | 类型值                |
| --------------------------------------- | --------------------- |
| `create_base_flange`                  | `flange` (默认)     |
| `create_base_tab`                     | `tab`               |
| `create_base_contour_flange_advanced` | `contour_advanced`  |
| `create_base_tab_multi_profile`       | `tab_multi_profile` |

**节省: 3**

### 分组 28: `create_lofted_flange` — 3 → 1

| 当前工具                          | 方法值           |
| --------------------------------- | ---------------- |
| `create_lofted_flange`          | `basic` (默认) |
| `create_lofted_flange_advanced` | `advanced`     |
| `create_lofted_flange_ex`       | `ex`           |

**节省: 2**

### 分组 29: `create_bend` — 2 → 1

| 当前工具                  | 方法值           |
| ------------------------- | ---------------- |
| `create_bend`           | `basic` (默认) |
| `create_bend_with_calc` | `with_calc`    |

**节省: 1**

### 分组 30: `create_slot` — 5 → 1

| 当前工具                        | 方法值              |
| ------------------------------- | ------------------- |
| `create_slot`                 | `basic` (默认)    |
| `create_slot_ex`              | `ex`              |
| `create_slot_sync`            | `sync`            |
| `create_slot_multi_body`      | `multi_body`      |
| `create_slot_sync_multi_body` | `sync_multi_body` |

**节省: 4**

### 分组 31: `create_thread` — 2 → 1

| 当前工具             | 方法值           |
| -------------------- | ---------------- |
| `create_thread`    | `basic` (默认) |
| `create_thread_ex` | `ex`           |

**节省: 1**

### 分组 32: `create_drawn_cutout` — 2 → 1

| 当前工具                   | 方法值           |
| -------------------------- | ---------------- |
| `create_drawn_cutout`    | `basic` (默认) |
| `create_drawn_cutout_ex` | `ex`           |

**节省: 1**

### 分组 33: `create_dimple` — 2 → 1

| 当前工具             | 方法值           |
| -------------------- | ---------------- |
| `create_dimple`    | `basic` (默认) |
| `create_dimple_ex` | `ex`           |

**节省: 1**

### 分组 34: `create_louver` — 2 → 1

| 当前工具               | 方法值           |
| ---------------------- | ---------------- |
| `create_louver`      | `basic` (默认) |
| `create_louver_sync` | `sync`         |

**节省: 1**

### 分组 35: `create_pattern` — 10 → 1

| 当前工具                          | 方法值                    |
| --------------------------------- | ------------------------- |
| `create_pattern_rectangular`    | `rectangular`           |
| `create_pattern_circular`       | `circular`              |
| `create_pattern_rectangular_ex` | `rectangular_ex` (默认) |
| `create_pattern_circular_ex`    | `circular_ex`           |
| `create_pattern_duplicate`      | `duplicate`             |
| `create_pattern_by_fill`        | `by_fill`               |
| `create_pattern_by_table`       | `by_table`              |
| `create_pattern_by_table_sync`  | `by_table_sync`         |
| `create_pattern_by_fill_ex`     | `by_fill_ex`            |
| `create_pattern_by_curve_ex`    | `by_curve_ex`           |

**节省: 9**

### 分组 36: `create_mirror` — 2 → 1

| 当前工具                  | 方法值           |
| ------------------------- | ---------------- |
| `create_mirror`         | `basic` (默认) |
| `create_mirror_sync_ex` | `sync_ex`      |

**节省: 1**

### 分组 37: `create_thin_wall` — 2 → 1

| 当前工具                             | 方法值              |
| ------------------------------------ | ------------------- |
| `create_thin_wall`                 | `basic` (默认)    |
| `create_thin_wall_with_open_faces` | `with_open_faces` |

**节省: 1**

### 分组 38: `face_operation` — 2 → 1

| 当前工具                         | 类型值               |
| -------------------------------- | -------------------- |
| `create_face_rotate_by_points` | `rotate_by_points` |
| `create_face_rotate_by_edge`   | `rotate_by_edge`   |

**节省: 1**

### 分组 39: `add_body` — 5 → 1

| 当前工具                | 方法值           |
| ----------------------- | ---------------- |
| `add_body`            | `basic` (默认) |
| `add_body_by_mesh`    | `by_mesh`      |
| `add_body_feature`    | `feature`      |
| `add_by_construction` | `construction` |
| `add_body_by_tag`     | `by_tag`       |

**节省: 4**

### 分组 40: `simplify` — 4 → 1

| 当前工具                     | 方法值              |
| ---------------------------- | ------------------- |
| `auto_simplify`            | `auto` (默认)     |
| `simplify_enclosure`       | `enclosure`       |
| `simplify_duplicate`       | `duplicate`       |
| `local_simplify_enclosure` | `local_enclosure` |

**节省: 3**

### 分组 41: `manage_feature` — 6 → 1

| 当前工具                 | 操作值         |
| ------------------------ | -------------- |
| `delete_feature`       | `delete`     |
| `feature_suppress`     | `suppress`   |
| `feature_unsuppress`   | `unsuppress` |
| `feature_reorder`      | `reorder`    |
| `feature_rename`       | `rename`     |
| `convert_feature_type` | `convert`    |

**节省: 5**

### 独立特征（14 个工具，不合并）

这些工具具有唯一的参数签名，没有可合并的近亲工具：

| 工具                            | 独立原因         |
| ------------------------------- | ---------------- |
| `create_web_network`          | 唯一的钣金特征   |
| `create_hem`                  | 唯一的边缘处理   |
| `create_jog`                  | 唯一的折弯操作   |
| `create_close_corner`         | 唯一的角部处理   |
| `create_multi_edge_flange`    | 唯一的多边缘特征 |
| `convert_part_to_sheet_metal` | 唯一的转换操作   |
| `create_bead`                 | 唯一的钣金成形   |
| `create_gusset`               | 唯一的加强件     |
| `create_emboss`               | 凸起表面压印     |
| `create_etch`                 | 凹陷表面压印     |
| `create_rib`                  | 唯一的加强件     |
| `create_lip`                  | 唯一的边缘特征   |
| `create_split`                | 唯一的分割操作   |
| `create_draft_angle`          | 唯一的模具拔模   |

**features.py 总计： 41 个复合工具 + 14 个独立工具 = 55 个工具（合并前 210）。节省 155.**

---

## 第 2 部分：草图工具 (sketching.py) — 37 → 8

### 分组 42: `manage_sketch` — 3 → 1

| 当前工具                   | 操作值              |
| -------------------------- | ------------------- |
| `create_sketch`          | `create` (默认)   |
| `close_sketch`           | `close`           |
| `create_sketch_on_plane` | `create_on_plane` |

**节省: 2**

### 分组 43: `draw` — 12 → 1

| 当前工具                    | 形状值                |
| --------------------------- | --------------------- |
| `draw_line`               | `line` (默认)       |
| `draw_circle`             | `circle`            |
| `draw_rectangle`          | `rectangle`         |
| `draw_arc`                | `arc`               |
| `draw_polygon`            | `polygon`           |
| `draw_ellipse`            | `ellipse`           |
| `draw_spline`             | `spline`            |
| `draw_arc_by_3_points`    | `arc_3pt`           |
| `draw_circle_by_2_points` | `circle_2pt`        |
| `draw_circle_by_3_points` | `circle_3pt`        |
| `draw_point`              | `point`             |
| `draw_construction_line`  | `construction_line` |

**节省: 11**

### 分组 44: `sketch_modify` — 9 → 1

| 当前工具             | 操作值            |
| -------------------- | ----------------- |
| `sketch_fillet`    | `fillet`        |
| `sketch_chamfer`   | `chamfer`       |
| `sketch_offset`    | `offset`        |
| `sketch_rotate`    | `rotate`        |
| `sketch_scale`     | `scale`         |
| `sketch_mirror`    | `mirror`        |
| `sketch_paste`     | `paste`         |
| `mirror_spline`    | `mirror_spline` |
| `offset_sketch_2d` | `offset_2d`     |

**节省: 8**

### 分组 45: `sketch_constraint` — 2 → 1

| 当前工具                    | 类型值               |
| --------------------------- | -------------------- |
| `add_constraint`          | `geometric` (默认) |
| `add_keypoint_constraint` | `keypoint`         |

**节省: 1**

### 分组 46: `sketch_project` — 7 → 1

| 当前工具                     | 源值             |
| ---------------------------- | ---------------- |
| `project_edge`             | `edge`         |
| `include_edge`             | `include_edge` |
| `project_ref_plane`        | `ref_plane`    |
| `project_silhouette_edges` | `silhouette`   |
| `include_region_faces`     | `region_faces` |
| `chain_locate`             | `chain`        |
| `convert_to_curve`         | `to_curve`     |

**节省: 6**

### 独立草图工具（4 个工具，不合并）

| 工具                       | 独立原因         |
| -------------------------- | ---------------- |
| `set_axis_of_revolution` | 唯一的旋转轴设置 |
| `set_profile_visibility` | 唯一的可见性切换 |
| `clean_sketch_geometry`  | 唯一的实用工具   |
| `get_ordered_geometry`   | 唯一的查询       |

**sketching.py 总计： 5 个复合工具 + 4 个独立工具 = 9 个工具（合并前 37）。节省 28.**

---

## 第 3 部分：导出与工程图工具 (export.py) — 90 → 20

### 分组 47: `export_file` — 8 → 1

| 当前工具             | 格式值          |
| -------------------- | --------------- |
| `export_step`      | `step` (默认) |
| `export_stl`       | `stl`         |
| `export_iges`      | `iges`        |
| `export_pdf`       | `pdf`         |
| `export_dxf`       | `dxf`         |
| `export_parasolid` | `parasolid`   |
| `export_jt`        | `jt`          |
| `export_flat_dxf`  | `flat_dxf`    |

**节省: 7**

### 分组 48: `add_drawing_view` — 8 → 1

| 当前工具                         | 类型值            |
| -------------------------------- | ----------------- |
| `add_assembly_drawing_view`    | `assembly`      |
| `add_assembly_drawing_view_ex` | `assembly_ex`   |
| `add_drawing_view_with_config` | `with_config`   |
| `add_projected_view`           | `projected`     |
| `add_detail_view`              | `detail`        |
| `add_auxiliary_view`           | `auxiliary`     |
| `add_draft_view`               | `draft`         |
| `add_by_draft_view`            | `by_draft_view` |

**节省: 7**

### 分组 49: `manage_drawing_view` — 12 → 1

| 当前工具                          | 操作值                 |
| --------------------------------- | ---------------------- |
| `get_drawing_view_model_link`   | `get_model_link`     |
| `show_tangent_edges`            | `show_tangent_edges` |
| `set_drawing_view_scale`        | `set_scale`          |
| `delete_drawing_view`           | `delete`             |
| `update_drawing_view`           | `update`             |
| `move_drawing_view`             | `move`               |
| `show_hidden_edges`             | `show_hidden_edges`  |
| `set_drawing_view_display_mode` | `set_display_mode`   |
| `set_drawing_view_orientation`  | `set_orientation`    |
| `activate_drawing_view`         | `activate`           |
| `deactivate_drawing_view`       | `deactivate`         |
| `get_drawing_view_dimensions`   | `get_dimensions`     |

**节省: 11**

### 分组 50: `add_annotation` — 14 → 1

| 当前工具                      | 类型值                  |
| ----------------------------- | ----------------------- |
| `add_text_box`              | `text_box`            |
| `add_leader`                | `leader`              |
| `add_dimension`             | `dimension`           |
| `add_balloon`               | `balloon`             |
| `add_note`                  | `note`                |
| `add_angular_dimension`     | `angular_dimension`   |
| `add_radial_dimension`      | `radial_dimension`    |
| `add_diameter_dimension`    | `diameter_dimension`  |
| `add_ordinate_dimension`    | `ordinate_dimension`  |
| `add_center_mark`           | `center_mark`         |
| `add_centerline`            | `centerline`          |
| `add_surface_finish_symbol` | `surface_finish`      |
| `add_weld_symbol`           | `weld_symbol`         |
| `add_geometric_tolerance`   | `geometric_tolerance` |

**节省: 13**

### 分组 51: `add_2d_dimension` — 4 → 1

| 当前工具                    | 类型值       |
| --------------------------- | ------------ |
| `add_distance_dimension`  | `distance` |
| `add_length_dimension`    | `length`   |
| `add_radius_dimension_2d` | `radius`   |
| `add_angle_dimension_2d`  | `angle`    |

**节省: 3**

### 分组 52: `camera_control` — 10 → 1

| 当前工具                  | 操作值                |
| ------------------------- | --------------------- |
| `set_view_orientation`  | `set_orientation`   |
| `zoom_fit`              | `zoom_fit`          |
| `zoom_to_selection`     | `zoom_to_selection` |
| `rotate_view`           | `rotate`            |
| `pan_view`              | `pan`               |
| `zoom_view`             | `zoom`              |
| `refresh_view`          | `refresh`           |
| `set_camera`            | `set_camera`        |
| `begin_camera_dynamics` | `begin_dynamics`    |
| `end_camera_dynamics`   | `end_dynamics`      |

**节省: 9**

### 分组 53: `display_control` — 4 → 1

| 当前工具                      | 操作值              |
| ----------------------------- | ------------------- |
| `set_display_mode`          | `set_mode`        |
| `set_view_background`       | `set_background`  |
| `transform_model_to_screen` | `model_to_screen` |
| `transform_screen_to_model` | `screen_to_model` |

**节省: 3**

### 分组 54: `manage_sheet` — 3 → 1

| 当前工具           | 操作值       |
| ------------------ | ------------ |
| `activate_sheet` | `activate` |
| `rename_sheet`   | `rename`   |
| `delete_sheet`   | `delete`   |

**节省: 2**

### 分组 55: `print_control` — 4 → 1

| 当前工具           | 操作值             |
| ------------------ | ------------------ |
| `print_drawing`  | `print`          |
| `set_printer`    | `set_printer`    |
| `get_printer`    | `get_printer`    |
| `set_paper_size` | `set_paper_size` |

**节省: 3**

### 分组 56: `query_sheet` — 9 → 1

| 当前工具                      | 类型值              |
| ----------------------------- | ------------------- |
| `get_sheet_dimensions`      | `dimensions`      |
| `get_sheet_balloons`        | `balloons`        |
| `get_sheet_text_boxes`      | `text_boxes`      |
| `get_sheet_drawing_objects` | `drawing_objects` |
| `get_sheet_sections`        | `sections`        |
| `get_lines2d`               | `lines2d`         |
| `get_circles2d`             | `circles2d`       |
| `get_arcs2d`                | `arcs2d`          |
| `get_section_cuts`          | `section_cuts`    |

**节省: 8**

### 分组 57: `manage_annotation_data` — 4 → 1

| 当前工具               | 操作值                 |
| ---------------------- | ---------------------- |
| `add_symbol`         | `add_symbol`         |
| `get_symbols`        | `get_symbols`        |
| `get_pmi_info`       | `get_pmi`            |
| `set_pmi_visibility` | `set_pmi_visibility` |

**节省: 3**

### 分组 58: `add_smart_frame` — 2 → 1

| 当前工具                      | 方法值               |
| ----------------------------- | -------------------- |
| `add_smart_frame`           | `two_point` (默认) |
| `add_smart_frame_by_origin` | `by_origin`        |

**节省: 1**

### 独立导出/工程图工具（8 个工具，不合并）

| 工具                    | 独立原因           |
| ----------------------- | ------------------ |
| `create_drawing`      | 唯一的工程图创建   |
| `add_draft_sheet`     | 唯一的工作表创建   |
| `capture_screenshot`  | 唯一的图像捕获     |
| `create_parts_list`   | 唯一的零件清单创建 |
| `set_face_texture`    | 唯一的外观         |
| `create_bend_table`   | 唯一的表格创建     |
| `align_drawing_views` | 唯一的对齐         |
| `add_section_cut`     | 唯一的剖面创建     |

**export.py 总计： 12 个复合工具 + 8 个独立工具 = 20 个工具（合并前 90）。节省 70.**

---

## 第 4 部分：查询与编辑工具 (query.py) — 69 → 17

### 分组 59: `measure` — 2 → 1

| 当前工具             | 类型值              |
| -------------------- | ------------------- |
| `measure_distance` | `distance` (默认) |
| `measure_angle`    | `angle`           |

**节省: 1**

### 分组 60: `manage_variable` — 8 → 1

| 当前工具                        | 操作值                 |
| ------------------------------- | ---------------------- |
| `set_variable`                | `set` (默认)         |
| `add_variable`                | `add`                |
| `query_variables`             | `query`              |
| `rename_variable`             | `rename`             |
| `translate_variable`          | `translate`          |
| `copy_variable_to_clipboard`  | `copy_clipboard`     |
| `add_variable_from_clipboard` | `add_from_clipboard` |
| `set_variable_formula`        | `set_formula`        |

**节省: 7**

### 分组 61: `manage_property` — 3 → 1

| 当前工具                   | 操作值            |
| -------------------------- | ----------------- |
| `set_document_property`  | `set_document`  |
| `set_custom_property`    | `set_custom`    |
| `delete_custom_property` | `delete_custom` |

**节省: 2**

### 分组 62: `manage_material` — 4 → 1

| 当前工具                 | 操作值          |
| ------------------------ | --------------- |
| `set_material_density` | `set_density` |
| `set_material`         | `set` (默认)  |
| `set_material_by_name` | `set_by_name` |
| `get_material_library` | `get_library` |

**节省: 3**

### 分组 63: `set_appearance` — 4 → 1

| 当前工具                  | 目标值           |
| ------------------------- | ---------------- |
| `set_body_color`        | `body_color`   |
| `set_face_color`        | `face_color`   |
| `set_body_opacity`      | `opacity`      |
| `set_body_reflectivity` | `reflectivity` |

**节省: 3**

### 分组 64: `manage_layer` — 4 → 1

| 当前工具                 | 操作值             |
| ------------------------ | ------------------ |
| `add_layer`            | `add`            |
| `activate_layer`       | `activate`       |
| `set_layer_properties` | `set_properties` |
| `delete_layer`         | `delete`         |

**节省: 3**

### 分组 65: `select_set` — 10 → 1

| 当前工具                   | 操作值              |
| -------------------------- | ------------------- |
| `clear_select_set`       | `clear`           |
| `select_add`             | `add`             |
| `select_remove`          | `remove`          |
| `select_all`             | `all`             |
| `select_copy`            | `copy`            |
| `select_cut`             | `cut`             |
| `select_delete`          | `delete`          |
| `select_suspend_display` | `suspend_display` |
| `select_resume_display`  | `resume_display`  |
| `select_refresh_display` | `refresh_display` |

**节省: 9**

### 分组 66: `edit_feature_extent` — 10 → 1

| 当前工具                  | 属性值             |
| ------------------------- | ------------------ |
| `get_direction1_extent` | `get_direction1` |
| `set_direction1_extent` | `set_direction1` |
| `get_direction2_extent` | `get_direction2` |
| `set_direction2_extent` | `set_direction2` |
| `get_thin_wall_options` | `get_thin_wall`  |
| `set_thin_wall_options` | `set_thin_wall`  |
| `get_from_face_offset`  | `get_from_face`  |
| `set_from_face_offset`  | `set_from_face`  |
| `get_body_array`        | `get_body_array` |
| `set_body_array`        | `set_body_array` |

**节省: 9**

### 分组 67: `manage_feature_tree` — 3 → 1

| 当前工具               | 操作值         |
| ---------------------- | -------------- |
| `rename_feature`     | `rename`     |
| `suppress_feature`   | `suppress`   |
| `unsuppress_feature` | `unsuppress` |

**节省: 2**

### 分组 68: `query_edge` — 5 → 1

| 当前工具               | 属性值        |
| ---------------------- | ------------- |
| `get_edge_endpoints` | `endpoints` |
| `get_edge_length`    | `length`    |
| `get_edge_tangent`   | `tangent`   |
| `get_edge_geometry`  | `geometry`  |
| `get_edge_curvature` | `curvature` |

**节省: 4**

### 分组 69: `query_face` — 4 → 1

| 当前工具               | 属性值        |
| ---------------------- | ------------- |
| `get_face_normal`    | `normal`    |
| `get_face_geometry`  | `geometry`  |
| `get_face_loops`     | `loops`     |
| `get_face_curvature` | `curvature` |

**节省: 3**

### 分组 70: `query_body` — 6 → 1

| 当前工具                   | 属性值            |
| -------------------------- | ----------------- |
| `get_body_extreme_point` | `extreme_point` |
| `get_faces_by_ray`       | `faces_by_ray`  |
| `get_body_shells`        | `shells`        |
| `get_body_vertices`      | `vertices`      |
| `get_shell_info`         | `shell_info`    |
| `is_point_inside_body`   | `point_inside`  |

**节省: 5**

### 分组 71: `query_bspline` — 2 → 1

| 当前工具                     | 类型值      |
| ---------------------------- | ----------- |
| `get_bspline_curve_info`   | `curve`   |
| `get_bspline_surface_info` | `surface` |

**节省: 1**

### 独立查询工具（5 个工具，不合并）

| 工具                    | 独立原因       |
| ----------------------- | -------------- |
| `get_vertex_point`    | 单顶点查询     |
| `set_modeling_mode`   | 唯一的模式切换 |
| `recompute`           | 唯一的重算     |
| `get_body_facet_data` | 唯一的镶嵌查询 |

**query.py 总计： 13 个复合工具 + 4 个独立工具 = 17 个工具（合并前 69）。节省 52.**

---

## 第 5 部分：装配工具 (assembly.py) — 77 → 14

### 分组 72: `add_assembly_component` — 7 → 1

| 当前工具                                  | 方法值                    |
| ----------------------------------------- | ------------------------- |
| `assembly_add_component`                | `basic` (默认)          |
| `assembly_add_component_with_transform` | `with_transform`        |
| `assembly_add_family_member`            | `family`                |
| `assembly_add_family_with_transform`    | `family_with_transform` |
| `assembly_add_family_with_matrix`       | `family_with_matrix`    |
| `assembly_add_by_template`              | `by_template`           |
| `assembly_add_adjustable_part`          | `adjustable`            |

**节省: 6**

### 分组 73: `manage_component` — 6 → 1

| 当前工具                        | 操作值            |
| ------------------------------- | ----------------- |
| `assembly_delete_component`   | `delete`        |
| `assembly_replace_component`  | `replace`       |
| `assembly_suppress_component` | `suppress`      |
| `assembly_reorder_occurrence` | `reorder`       |
| `assembly_make_writable`      | `make_writable` |
| `assembly_swap_family_member` | `swap_family`   |

**节省: 5**

### 分组 74: `query_component` — 18 → 1

| 当前工具                                | 属性值              |
| --------------------------------------- | ------------------- |
| `assembly_list_components`            | `list` (默认)     |
| `assembly_get_component_info`         | `info`            |
| `assembly_get_bounding_box`           | `bounding_box`    |
| `assembly_get_bom`                    | `bom`             |
| `assembly_get_structured_bom`         | `structured_bom`  |
| `assembly_get_tree`                   | `tree`            |
| `assembly_get_component_transform`    | `transform`       |
| `assembly_get_occurrence_count`       | `count`           |
| `assembly_is_subassembly`             | `is_subassembly`  |
| `assembly_get_component_display_name` | `display_name`    |
| `assembly_get_occurrence_document`    | `document`        |
| `assembly_get_sub_occurrences`        | `sub_occurrences` |
| `assembly_get_occurrence_bodies`      | `bodies`          |
| `assembly_get_occurrence_style`       | `style`           |
| `assembly_is_tube`                    | `is_tube`         |
| `assembly_get_adjustable_part`        | `adjustable_part` |
| `assembly_get_face_style`             | `face_style`      |
| `assembly_get_occurrence`             | `occurrence`      |

**节省: 17**

### 分组 75: `set_component_appearance` — 2 → 1

| 当前工具                              | 属性值         |
| ------------------------------------- | -------------- |
| `assembly_set_component_visibility` | `visibility` |
| `assembly_set_component_color`      | `color`      |

**节省: 1**

### 分组 76: `transform_component` — 7 → 1

| 当前工具                               | 方法值              |
| -------------------------------------- | ------------------- |
| `assembly_update_component_position` | `update_position` |
| `assembly_set_component_transform`   | `set_transform`   |
| `assembly_set_component_origin`      | `set_origin`      |
| `assembly_occurrence_move`           | `move`            |
| `assembly_occurrence_rotate`         | `rotate`          |
| `assembly_put_transform_euler`       | `put_euler`       |
| `assembly_put_origin`                | `put_origin`      |

**节省: 6**

### 分组 77: `add_assembly_constraint` — 5 → 1

| 当前工具                      | 类型值           |
| ----------------------------- | ---------------- |
| `assembly_create_mate`      | `mate`         |
| `assembly_add_align`        | `align`        |
| `assembly_add_planar_align` | `planar_align` |
| `assembly_add_axial_align`  | `axial_align`  |
| `assembly_add_angle`        | `angle`        |

**节省: 4**

### 分组 78: `add_assembly_relation` — 6 → 1

| 当前工具                          | 类型值      |
| --------------------------------- | ----------- |
| `assembly_add_planar_relation`  | `planar`  |
| `assembly_add_axial_relation`   | `axial`   |
| `assembly_add_angular_relation` | `angular` |
| `assembly_add_point_relation`   | `point`   |
| `assembly_add_tangent_relation` | `tangent` |
| `assembly_add_gear_relation`    | `gear`    |

**节省: 5**

### 分组 79: `manage_relation` — 13 → 1

| 当前工具                           | 操作值             |
| ---------------------------------- | ------------------ |
| `assembly_get_relations`         | `list`           |
| `assembly_get_relation_info`     | `info`           |
| `assembly_delete_relation`       | `delete`         |
| `assembly_get_relation_offset`   | `get_offset`     |
| `assembly_set_relation_offset`   | `set_offset`     |
| `assembly_get_relation_angle`    | `get_angle`      |
| `assembly_set_relation_angle`    | `set_angle`      |
| `assembly_get_normals_aligned`   | `get_normals`    |
| `assembly_set_normals_aligned`   | `set_normals`    |
| `assembly_suppress_relation`     | `suppress`       |
| `assembly_unsuppress_relation`   | `unsuppress`     |
| `assembly_get_relation_geometry` | `get_geometry`   |
| `assembly_get_gear_ratio`        | `get_gear_ratio` |

**节省: 12**

### 分组 80: `assembly_feature` — 9 → 1

| 当前工具                                | 类型值                  |
| --------------------------------------- | ----------------------- |
| `assembly_create_extruded_cutout`     | `extruded_cutout`     |
| `assembly_create_revolved_cutout`     | `revolved_cutout`     |
| `assembly_create_hole`                | `hole`                |
| `assembly_create_extruded_protrusion` | `extruded_protrusion` |
| `assembly_create_revolved_protrusion` | `revolved_protrusion` |
| `assembly_create_mirror`              | `mirror`              |
| `assembly_create_pattern`             | `pattern`             |
| `assembly_create_swept_protrusion`    | `swept_protrusion`    |
| `assembly_recompute_features`         | `recompute`           |

**节省: 8**

### 独立装配工具（4 个工具，不合并）

| 工具                            | 独立原因       |
| ------------------------------- | -------------- |
| `assembly_pattern_component`  | 唯一的阵列放置 |
| `assembly_mirror_component`   | 唯一的镜像放置 |
| `assembly_ground_component`   | 唯一的固定约束 |
| `assembly_check_interference` | 唯一的分析     |

**assembly.py 总计： 9 个复合工具 + 4 个独立工具 = 13 个工具（合并前 77）。节省 64.**

---

## 第 6 部分：文档与连接工具 — 29 → 14

### 分组 81: `create_document` — 5 → 1

| 当前工具                        | 类型值          |
| ------------------------------- | --------------- |
| `create_part_document`        | `part` (默认) |
| `create_assembly_document`    | `assembly`    |
| `create_sheet_metal_document` | `sheet_metal` |
| `create_draft_document`       | `draft`       |
| `create_weldment_document`    | `weldment`    |

**节省: 4**

### 分组 82: `open_document` — 2 → 1

| 当前工具               | 方法值                |
| ---------------------- | --------------------- |
| `open_document`      | `foreground` (默认) |
| `open_in_background` | `background`        |

**节省: 1**

### 分组 83: `close_document` — 2 → 1

| 当前工具                | 作用范围值        |
| ----------------------- | ----------------- |
| `close_document`      | `active` (默认) |
| `close_all_documents` | `all`           |

**节省: 1**

### 分组 84: `app_command` — 3 → 1

| 当前工具          | 操作值    |
| ----------------- | --------- |
| `start_command` | `start` |
| `abort_command` | `abort` |
| `do_idle`       | `idle`  |

**节省: 2**

### 分组 85: `app_config` — 8 → 1

| 当前工具                   | 属性值              |
| -------------------------- | ------------------- |
| `set_performance_mode`   | `set_performance` |
| `get_active_environment` | `get_environment` |
| `get_status_bar`         | `get_status_bar`  |
| `set_status_bar`         | `set_status_bar`  |
| `get_visible`            | `get_visible`     |
| `set_visible`            | `set_visible`     |
| `get_global_parameter`   | `get_global`      |
| `set_global_parameter`   | `set_global`      |

**节省: 7**

### 独立工具（9 个工具）

| 工具                          | 独立原因   |
| ----------------------------- | ---------- |
| `connect_to_solidedge`      | 入口点     |
| `quit_application`          | 退出点     |
| `disconnect_from_solidedge` | 会话清理   |
| `activate_application`      | 窗口激活   |
| `save_document`             | 文档持久化 |
| `activate_document`         | 文档切换   |
| `undo`                      | 撤消操作   |
| `redo`                      | 恢复操作   |
| `import_file`               | 文件导入   |

**documents.py + connection.py 总计： 5 个复合工具 + 9 个独立工具 = 14 个工具（合并前 29）。节省 15.**

---

## 第 7 部分：诊断工具 (diagnostics.py) — 2 → 2

不合并。两个工具具有不同的用途。

| 工具                      |
| ------------------------- |
| `diagnose_api`          |
| `diagnose_feature_tool` |

---

## 摘要

| 模块                         | 合并前        | 合并后        | 节省          |
| ---------------------------- | ------------- | ------------- | ------------- |
| features.py                  | 210           | 55            | 155           |
| sketching.py                 | 37            | 9             | 28            |
| export.py                    | 90            | 20            | 70            |
| query.py                     | 69            | 17            | 52            |
| assembly.py                  | 77            | 13            | 64            |
| documents.py + connection.py | 29            | 14            | 15            |
| diagnostics.py               | 2             | 2             | 0             |
| **合计**               | **514** | **130** | **384** |

**此计划：514 → 130 个工具（减少 75%）。**

与现有的 52 个 MCP Resources 合并后：**130 个工具 + 52 个资源 = 182 个端点**。

如果执行可选的第 2 阶段资源迁移（再迁移约 30 个只读工具）：**约 100 个工具 + 约 82 个资源 = 182 个端点**。

---

## 实施顺序

### 阶段 1：高影响、低风险（节省约 120 个工具）

1. **`export_file`** (分组 47) — 最简单、最隔离，是良好的概念验证
2. **`draw`** (分组 43) — 高影响且自成体系
3. **`create_document`** (分组 81) — 简单合并
4. **`select_set`** (分组 65) — 自成体系
5. **`create_ref_plane`** (分组 24) — 最大的单一分组（17→1）
6. **`create_hole`** (分组 19) — 12→1
7. **`add_annotation`** (分组 50) — 14→1
8. **`query_component`** (分组 74) — 18→1
9. **`manage_relation`** (分组 79) — 13→1
10. **`manage_drawing_view`** (分组 49) — 12→1

### 阶段 2：特征组（节省约 150 个工具）

11. 拉伸/旋转组（分组 1-2）
12. 切口组（分组 3-9）
13. 曲面组（分组 12-16）
14. 钣金组（分组 25-34）
15. 其余特征组（分组 17-23、35-41）

### 阶段 3：剩余合并（节省约 110 个工具）

16. 草图组（分组 42-46）
17. 装配组（分组 72-80）
18. 查询组（分组 59-71）
19. 视图/相机组（分组 52-53）
20. 连接/文档组（分组 82-85）

---

## 修改的文件

| 文件                    | 分组  |
| ----------------------- | ----- |
| `tools/features.py`   | 1-41  |
| `tools/sketching.py`  | 42-46 |
| `tools/export.py`     | 47-58 |
| `tools/query.py`      | 59-71 |
| `tools/assembly.py`   | 72-80 |
| `tools/documents.py`  | 81-83 |
| `tools/connection.py` | 84-85 |

---

## 验证

1. **黄金主样本**：开始前将当前工具名称导出到 `baseline_tools.txt`
2. **功能检查**：对每个复合工具，验证所有 `method` 值均能正确分派
3. **工具数量**：`grep -c "mcp.tool()" src/solidedge_mcp/tools/*.py` 应等于约 130
4. **单元测试**：`uv run pytest tests/unit` 必须保持通过——更新测试调用以使用新的复合工具签名
5. **集成冒烟测试**：连接 Solid Edge 并运行基本工作流（创建文档 → 草图 → 拉伸 → 导出）

---

## 附录 A：第 2 阶段资源迁移候选项

query.py 和 export.py 中约 30 个只读 `get_*` 工具可迁移为 MCP Resources：

**来自 query.py：**

- `get_direction1_extent`, `get_direction2_extent`, `get_thin_wall_options`, `get_from_face_offset`, `get_body_array`
- `get_material_library`
- `get_edge_endpoints`, `get_edge_length`, `get_edge_tangent`, `get_edge_geometry`, `get_edge_curvature`
- `get_face_normal`, `get_face_geometry`, `get_face_loops`, `get_face_curvature`
- `get_vertex_point`, `get_body_extreme_point`, `get_body_shells`, `get_body_vertices`
- `get_shell_info`, `get_bspline_curve_info`, `get_bspline_surface_info`
- `get_body_facet_data`

**来自 export.py：**

- `get_drawing_view_model_link`, `get_drawing_view_dimensions`
- `get_sheet_dimensions`, `get_sheet_balloons`, `get_sheet_text_boxes`, `get_sheet_drawing_objects`, `get_sheet_sections`
- `get_lines2d`, `get_circles2d`, `get_arcs2d`, `get_section_cuts`
- `get_symbols`, `get_pmi_info`, `get_printer`
