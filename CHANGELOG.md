# 更新日志

重要更改按时间倒序排列。日期为条目合并到分支的日期。

## Unreleased

### 更改

- 依赖从 FastMCP 2.x 升级到 4.x（`fastmcp>=4,<5`）。工具/资源/提示词枚举改用
  `list_tools()`/`list_resources()`/`list_resource_templates()`/`list_prompts()` 协程接口。
- MCP 工具注解键名跟随 MCP SDK v2 重命名为 snake_case（`read_only_hint`、
  `destructive_hint`、`idempotent_hint`、`open_world_hint`），消除
  `FastMCPDeprecationWarning`。

### 修复

以 Siemens SDK 文档（sesdk.chm 转换的 23,158 个 API 页面）交叉校验全部 COM 调用，
修复 21 项类型库中不存在的假 API（2026-12-11）：

- 薄壁系列 6 处：`Models.Add*WithThinWall` 均不存在。统一改为真实
  `Models.Add*Protrusion` / `Add*Helix*` 主方法拿到返回 Model 后，再调用
  `Model.Thinwalls.Add(ThicknessSideConstants.igInside, wall_thickness)` 后置补薄壁
  （拉伸、旋转、放样、扫描、有限螺旋、FromTo 螺旋）。
- `Models.AddBodyFeature` 不存在：导入外部文件成体改用 `Models.AddCopiedPart(FileName)`；
  tools 层新增 `validate_path` 前置校验。
- `RefPlanes.AddMidPlane` 不存在：中平面改为 `AddParallelByDistance` 取两平面半距实现
  （NormalSide 用 `ReferenceElementConstants.igNormalSide=2 / igReverseNormalSide=1`）。
- `DrawingViews.AddPartViewByConfiguration` 不存在：改为先 `AddPartView(...)` 拿回
  DrawingView，再设置 `DrawingView.Configuration`（read-write String 属性）；
  配置失败仅告警降级。
- `Occurrence.IsSuppressed` 不存在（`Occurrence.Status` 亦不含抑制态）：structured BOM
  与文档树两处改由 `AssemblyDocument.GetSuppressedComponents(seAssemblyComponentTypeAll=0)`
  返回的 `OccurrenceID` 集合判定。
- `feature.Get/SetThinWallOptions` 不存在：thin-wall 选项读写改走 `Model.Thinwalls`
  集合——get 遍历回读每个 Thinwall 的 Thickness/ThicknessSide；set 用
  `Thinwalls.Add(thickness_side, thickness)` 或倒序 `Item(i).Delete()`。
- `AssemblyFeaturePropertyConstants` 中 7 个 `igAssemblyFeatureExtrudedCutout..Pattern`
  特征类型枚举 SDK 零命中且无使用，已删除；5 个 side 常量值真实
  （= FeaturePropertyConstants igLeft=1 / igRight=2 / igSymmetric=3），保留。
- `ProfileValidationConstants.igProfileDefault=0 / igProfileForRevolve=17` 为代码合成的
  位组合值（17 = igProfileClosed | igProfileRefAxisRequired），值合法，已补注
  「NOT type-library members」。
- 顺带修正 `AxisStart` 误用 `DirectionCons` 两处。

单元测试由 2,969 增至 2,974，断言与真实调用路径同步改写；严格模式回归
（`-W "error:::fastmcp"`）2,899 passed / 75 skipped / 0 failed。全仓扫描确认假 API 名
仅存在于「there is no …」说明注释中，无真实调用残留。

## 0.1.0rc1 - 2026-09-18

首个候选发布版。`modernize` 分支（2026 年 9 月）将仅接入 COM 调用的服务器升级为会根据
Solid Edge 2026 验证返回结果的服务器；下列每个数字均可通过
`reference/VERIFICATION_STATUS.md` 中的命令重新测量。

### 更改

- FastMCP 2.x 服务器支持 `instructions`，并为每个工具提供 MCP 注解（`readOnlyHint`、
  `destructiveHint`）和标签。每个工具和资源都在同一个 STA COM 工作线程上运行；
  检测到失效的 Solid Edge 时会重新附加。
- 接口包含 119 个复合工具、53 个数据资源、2 个指南资源和 4 个提示词。相关调用通过
  `method`/`type`/`action` 判别器分派。
- 工具边界统一使用米和度；圆锥半角、特征范围、相机角度和角度变量不再泄漏弧度值。
- 错误会解码 COM HRESULT，并说明当前操作。回溯信息仅在
  `SOLIDEDGE_MCP_DEBUG=1` 时显示。
- 特征状态、特征类型和文档类型按名称报告，不再使用整数。

### 修复

- 修复了 140 多个原本无法工作的 COM 调用：不存在于任何接口的成员、从错误接口读取的成员、
  错误参数数量、Solid Edge 拒绝的 SAFEARRAY 包装、来自错误枚举的常量、只读属性写入，
  以及已声明却从未读取的参数。
- 修复了报告 `status: "created"` 却未创建任何几何的创建方法。每个改变实体的创建方法现在都会
  快照实体的面数和体积；每个基于集合的创建方法（参考平面、曲面、草图、文档、蚀刻、螺纹、
  工程图、面旋转、零件清单和折弯表）都会检查集合是否增长。
- 装配级切除、带 `HoleData` 的孔和凸台；通过 `AssemblyDocument.CreateReference`
  实现装配关系及配合/对齐约束；支持装配中的草图（`AsmRefPlanes`）。
- 钣金：同步法兰（含折弯补偿）、分割、加厚、槽、凸起和放样法兰。零件：面旋转、
  删除圆角平面保护、镜像（带体积验证）、使用真实 `Origins` 的放样和扫描、螺旋切除及基元。
- 工程图：按点下元素标注尺寸、工程图视图、图层、文本框高度、气球位置、
  毫米纸张尺寸、符号文件原点回读和全选。
- 变量：单位和角度处理、重命名、搜索，以及按显示名称查找尺寸。
- 修复了会挂起服务器的模态对话框：覆盖提示（所有写入均经过 `guard_overwrite`）、
  缺失的焊件模板，以及结构框架触发的三维绘图通知。
- 新增工具 `draw_3d_line`；结构框架现在可沿三维草图直线创建。

### 有依据的拒绝

- 49 个 `create_*` 方法会在访问 COM 前返回 `unsupported: True`，并说明
  背后的 Solid Edge 缺陷、崩溃或仅 UI 可执行的选择：扫描曲面和自动简化（导致进程崩溃）、
  放样曲面和有界曲面、现有圆柱上的螺纹、顺序法兰和百叶窗、轮廓法兰、圆角、导线、
  装配阵列和镜像。详见 `reference/VERIFICATION_STATUS.md`。

### 工具

- 结构审计分为六项（针对抓取的类型库）和四项（仅针对源代码树）：COM 成员名、
  接收器、签名、枚举参数、拒绝写入、`hasattr` 探测、被吞掉却报告为已应用的写入、
  无效参数、重复 mixin 方法，以及发布数量漂移时失败的计数检查。
- `scripts/live_sweep.py` 在运行中的 Solid Edge 上执行全部 119 个工具，并将结果记录到
  `reference/LIVE_SWEEP.md`：134 个案例中，116 个成功、16 个诚实拒绝、2 个故意错误探测。
- 80 个集成测试（编写时均进行了变异测试），包含零件、钣金、装配和工程图夹具；
  另有 2,969 个单元测试。
