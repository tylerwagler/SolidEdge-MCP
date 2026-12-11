# 为只读数据添加 MCP 资源

> **历史记录。** 此计划已于 2026 年 2 月实施。下方计数描述的是该计划所规划的状态，并非当前服务器状态；`VERIFICATION_STATUS.md` 中记录了实测数量。

## 目标
将纯只读工具转换为 **MCP 资源**（`@mcp.resource`），以减少工具噪声、支持客户端缓存，并使 LLM 的决策空间更加清晰。除非主动退出，否则现有工具仍会保留注册以实现向后兼容（双重注册）。

## 背景

FastMCP 支持两种资源类型：
- **资源**（`solidedge://app/info`）：无参数，返回固定端点的数据
- **资源模板**（`solidedge://feature/{index}/info`）：URI 包含 `{param}` 占位符，在读取时解析

资源使用 `mcp.resource(uri)(func)` 进行编程式注册（与工具采用相同模式）。

## 需要用户审查

> [!NOTE]
> **策略：完全替换。** 由于这是没有现有用户的 v1，我们将**移除**只读工具，并用资源**替换**它们。这样工具数量会减少约 52 个，使 LLM 的操作空间更加清晰。
>
> 如果客户端不支持 `resources/read`，这些数据端点将不会对其可见。

---

## 建议的更改

### URI 方案
所有资源均使用带逻辑路径层次结构的 `solidedge://` 方案：

| 类别 | URI 模式 | 示例 |
|----------|-------------|---------|
| 应用程序 | `solidedge://app/{topic}` | `solidedge://app/info` |
| 文档 | `solidedge://document/{topic}` | `solidedge://document/list` |
| 模型 | `solidedge://model/{topic}` | `solidedge://model/features` |
| 几何 | `solidedge://geometry/{topic}` | `solidedge://geometry/bodies` |
| 材料 | `solidedge://material/{topic}` | `solidedge://material/list` |
| 草图 | `solidedge://sketch/{topic}` | `solidedge://sketch/info` |
| 工程图 | `solidedge://drawing/{topic}` | `solidedge://drawing/sheets` |

---

### 第 1 层：静态资源（无参数）

这些资源无需输入即可返回当前状态的数据：

| 当前工具 | 资源 URI | 模块 |
|---|---|---|
| `get_application_info` | `solidedge://app/info` | connection |
| `get_install_info` | `solidedge://app/install` | connection |
| `get_process_info` | `solidedge://app/process` | connection |
| `is_connected` | `solidedge://app/connection-status` | connection |
| `list_documents` | `solidedge://document/list` | documents |
| `get_active_document_type` | `solidedge://document/active-type` | documents |
| `get_document_count` | `solidedge://document/count` | documents |
| `list_features` | `solidedge://model/features` | features |
| `get_ref_planes` | `solidedge://model/ref-planes` | query |
| `get_variables` | `solidedge://model/variables` | query |
| `get_custom_properties` | `solidedge://model/custom-properties` | query |
| `get_document_properties` | `solidedge://model/document-properties` | query |
| `get_solid_bodies` | `solidedge://geometry/bodies` | query |
| `get_bounding_box` | `solidedge://geometry/bounding-box` | query |
| `get_face_count` | `solidedge://geometry/face-count` | query |
| `get_edge_count` | `solidedge://geometry/edge-count` | query |
| `get_vertex_count` | `solidedge://geometry/vertex-count` | query |
| `get_body_faces` | `solidedge://geometry/faces` | query |
| `get_body_edges` | `solidedge://geometry/edges` | query |
| `get_body_color` | `solidedge://geometry/body-color` | query |
| `get_surface_area` | `solidedge://geometry/surface-area` | query |
| `get_volume` | `solidedge://geometry/volume` | query |
| `get_center_of_gravity` | `solidedge://geometry/center-of-gravity` | query |
| `get_moments_of_inertia` | `solidedge://geometry/moments-of-inertia` | query |
| `get_material_list` | `solidedge://material/list` | query |
| `get_material_table` | `solidedge://material/table` | query |
| `get_layers` | `solidedge://model/layers` | query |
| `get_modeling_mode` | `solidedge://model/mode` | query |
| `get_select_set` | `solidedge://model/select-set` | query |
| `get_design_edgebar_features` | `solidedge://model/edgebar-features` | query |
| `get_sketch_info` | `solidedge://sketch/info` | sketching |
| `get_sketch_matrix` | `solidedge://sketch/matrix` | sketching |
| `get_sketch_constraints` | `solidedge://sketch/constraints` | sketching |
| `get_sheet_info` | `solidedge://drawing/sheets` | export |
| `get_drawing_view_count` | `solidedge://drawing/view-count` | export |
| `get_camera` | `solidedge://model/camera` | export |
| `get_feature_count` | `solidedge://model/feature-count` | query |

**合计：37 个静态资源**

### 第 2 层：资源模板（参数化）

这些资源需要一个或多个参数：

| 当前工具 | 资源 URI 模板 | 参数 |
|---|---|---|
| `get_feature_info` | `solidedge://model/feature/{index}` | `index: int` |
| `get_feature_dimensions` | `solidedge://model/feature/{name}/dimensions` | `name: str` |
| `get_feature_status` | `solidedge://model/feature/{name}/status` | `name: str` |
| `get_feature_profiles` | `solidedge://model/feature/{name}/profiles` | `name: str` |
| `get_feature_parents` | `solidedge://model/feature/{name}/parents` | `name: str` |
| `get_face_info` | `solidedge://geometry/face/{index}` | `index: int` |
| `get_face_area` | `solidedge://geometry/face/{index}/area` | `index: int` |
| `get_edge_info` | `solidedge://geometry/face/{face}/edge/{edge}` | `face: int, edge: int` |
| `get_variable` | `solidedge://model/variable/{name}` | `name: str` |
| `get_variable_formula` | `solidedge://model/variable/{name}/formula` | `name: str` |
| `get_variable_names` | `solidedge://model/variable/{name}/names` | `name: str` |
| `get_drawing_view_scale` | `solidedge://drawing/view/{index}/scale` | `index: int` |
| `get_drawing_view_info` | `solidedge://drawing/view/{index}` | `index: int` |
| `get_material_property` | `solidedge://material/{name}/property/{index}` | `name: str, index: int` |
| `get_mass_properties` | `solidedge://geometry/mass-properties/{density}` | `density: float` |

**合计：15 个资源模板**

### 第 3 层：仅保留为工具

这些工具具有计算性质或副作用，尽管名称带有 `get_` 前缀：

| 工具 | 原因 |
|---|---|
| `get_body_facet_data` | 计算成本高（曲面细分），公差可配置 |
| `measure_distance` | 并非“读取”，而是对任意坐标进行计算 |
| `measure_angle` | 与上述相同 |
| `diagnose_feature` | 诊断操作，而非数据读取 |
| `query_list_features` / `query_variables` | 与上述资源重复 |

---

### 实施

#### [NEW] [resources.py](file:///c:/Users/tyler/Dev/repos/SolidEdge_MCP/src/solidedge_mcp/tools/resources.py)

一个用于注册所有资源的新模块。示例结构：

```python
"""MCP Resources — read-only data endpoints for Solid Edge."""

import json
from solidedge_mcp.managers import (
    connect, doc_manager, feature_manager,
    query_manager, sketch_manager, view_manager,
    export_manager,
)


def register(mcp):
    """Register read-only MCP resources."""

    # --- Static Resources ---

    @mcp.resource("solidedge://app/info")
    def app_info() -> str:
        return json.dumps(connect.get_application_info())

    @mcp.resource("solidedge://document/list")
    def document_list() -> str:
        return json.dumps(doc_manager.list_documents())

    # ... (remaining static resources)

    # --- Resource Templates ---

    @mcp.resource("solidedge://model/feature/{index}")
    def feature_info(index: int) -> str:
        return json.dumps(feature_manager.get_feature_info(index))

    @mcp.resource("solidedge://model/variable/{name}")
    def variable_value(name: str) -> str:
        return json.dumps(query_manager.get_variable(name))

    # ... (remaining templates)
```

#### [MODIFY] [\_\_init\_\_.py](file:///c:/Users/tyler/Dev/repos/SolidEdge_MCP/src/solidedge_mcp/tools/__init__.py)

将 `resources` 添加到导入列表，并调用 `resources.register(mcp)`。

#### [MODIFY] 现有工具模块

**移除** `connection.py`、`documents.py`、`sketching.py`、`features.py`、`query.py` 和 `export.py` 中的 52 个只读函数及其 `mcp.tool()` 注册。这样工具总数会减少约 52 个。

---

## 验证计划

### 自动化
1. 运行 `verify_tools_list.py`——工具数量不得减少
2. 添加 `verify_resources_list.py` 脚本，该脚本列出 `mcp._resource_manager._resources` 并断言数量 ≥ 52
3. 运行 `pytest tests/unit`——所有现有测试均应通过

### 手动
1. 启动服务器，并使用 MCP Inspector 进行连接
2. 验证资源是否显示在“Resources”选项卡下
3. 读取 `solidedge://app/info`，并确认其返回有效的 JSON
4. 读取 `solidedge://model/feature/0`，以测试资源模板
