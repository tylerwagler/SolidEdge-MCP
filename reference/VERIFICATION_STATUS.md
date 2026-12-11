# 验证状态

**最后测量时间：2026-09-18**，使用 Solid Edge 2026 (226.00.01.04)，分支为 `modernize`；单元测试数量与假 API 修复于 2026-12-11 更新（见下文 SDK 文档交叉校验轮）。

请使用[如何重新测量](#如何重新测量)中的命令重新生成此处的每一个数字。
本文档中的所有内容均非估算值。

## 本文档存在的原因

`TYPELIB_IMPLEMENTATION_MAP.md` 跟踪的是另一个问题——*此 COM API 是否已接入？*——并给出 96% 的答案。该指标多次被错误地朝同一方向高估：只要调用存在，就会把工具计为完成；而本服务器最典型的缺陷正是**调用存在、返回 `status: "created"`，却没有产生任何变化**。

曾经有六个装配级创建器被计为已实现，但从未真正能够运行：它们依赖草图轮廓，而装配中根本无法创建草图。没有任何调用失败，只是报告了“No profiles available”，这容易被误读为调用方的错误。

因此，本文档跟踪另一个问题：**它是否确实完成了其声称的功能？**

## 当前状态

| | 数量 | 含义 |
|---|---|---|
| 工具 | 119 | MCP 操作界面 |
| 资源 | 53 + 2 篇指南 | 只读 `solidedge://` 端点 |
| 单元测试 | 2,974（75 项跳过） | 模拟 COM；捕获形状，而非真实行为 |
| 集成测试 | 80 | 驱动真实 Solid Edge；其中 19 项将精确值固定为已知盒体的值，7 项固定错误成员和丢失值修复，11 项固定同步法兰、分割、加厚、槽口、滚花、放样法兰以及只能通过体积发现的镜像，5 项固定 3D 草图直线、沿这些直线的结构框架（两种方法）以及通过 References 实现的平面关系；另有装配、工程图和钣金夹具 |
| 结构审计 | 7 | 除一项已记录发现外，其余均为零 |

### 创建器验证

有两类装饰器会快照创建器运行前后的文档，并将虚假的成功降级为明确错误。`@verifies_geometry`（以及 `@verifies_assembly_geometry`）监视实体的面数量；自 2026-09-17 起，还会监视实体总体积——盒体相对于自身的一个面进行镜像时，会得到一个更宽的盒体，面数仍为六个；在快照中加入体积之前，它会被误判为无操作。对于不构建实体的创建器——例如平面、曲面、草图或文档——该面数量始终不会变化，因此改由 `@verifies_collection_growth(...)`监视其 `Add` 所操作的 COM 集合。这是唯一能捕获“调用成功但没有构建任何内容”的检查类型。

| | 数量 | |
|---|---|---|
| 已实时验证 | **164** | 实体或目标集合必须发生变化，否则结果变为错误 |
| 诚实拒绝 | 49 | 返回 `unsupported: True`——其中 46 个完全拒绝，另有 3 个拒绝某一个参数值，但其他情况下仍可工作（`create_extrude`/`create_revolve` 的 `operation="Intersect"`，以及 `create_revolve_full` 的 treatment） |
| 未归类 | **0** | |
| **全部 `create_*`** | **213** | |

在这 164 个中，117 个使用面数量检查，47 个使用集合增长检查：
15 个基准平面（`RefPlanes`），11 个曲面（合计五个 `Constructions.*Surfaces`），1 个分割（`Models.*.Splits`，因为第一个模型保留其面），9 个重塑或标注（`Models.*.Etches`、`.Threads`、`.Drafts`、`.FaceRotates`；`PartsLists`、`DraftBendTables`），3 个曲面混合（`Models.*.Rounds` + `.Blends`），2 个草图（`ProfileSets`），以及 6 个文档创建器（`Application.Documents`）。每组都已实时驱动：快照会读取正确文档类型上的真实整数，已知正常工作的创建器会使该整数变化并通过；声称成功却未进行添加的创建器，会在实时路径上降级为错误——不仅仅是在模拟对象上如此。

### 结构审计

全部七项都是渐进约束：出现任何新增违规都会使测试套件失败。

| 审计 | 捕获内容 | 状态 |
|---|---|---|
| `audit_com_signatures` | 参数数量错误 | 0 |
| `audit_com_receivers` | 从错误接口读取了真实成员 | 1 个已知问题（`SaveAsPLMXML`） |
| `audit_com_writes` | 向方法或只读属性赋值 | 0 |
| `audit_com_hasattr` | 对 COM 成员进行 `hasattr` 探测 | 0 |
| `audit_reported_writes` | 已吞掉的写入被报告为已应用 | 0 |
| `audit_com_enum_args` | 参数声明的枚举之外的值 | 0 |
| `audit_dead_params` | 已声明但从未读取的参数 | 0 |

## 2026-12-11 SDK 文档交叉校验轮（假 API 修复）

以 Siemens 官方 SDK 文档（sesdk.chm 转换的 23,158 个 API 页面，`类型库~类型~成员.md`）为基准，对全部后端 COM 调用做了成员级审计，21 项疑点全部定论并处置完毕（完整清单见 `CHANGELOG.md` Unreleased「修复」节）：

| 假 API | 真实实现路径 |
|---|---|
| `Models.Add*WithThinWall` ×6 | 真实 `Add*Protrusion`/`Add*Helix*` + `Model.Thinwalls.Add(igInside, thickness)` 后置 |
| `Models.AddBodyFeature` | `Models.AddCopiedPart(FileName)`（`AddBody` 是建空体，语义不同） |
| `RefPlanes.AddMidPlane` | `AddParallelByDistance` 取两平面半距 |
| `DrawingViews.AddPartViewByConfiguration` | `AddPartView` + 设置 `DrawingView.Configuration`（read-write String） |
| `Occurrence.IsSuppressed` | `AssemblyDocument.GetSuppressedComponents(0)` 返回的 `OccurrenceID` 集合判定 |
| `feature.Get/SetThinWallOptions` | `Model.Thinwalls` 集合遍历回读 / `Add` / 倒序 `Item(i).Delete()` |
| `igAssemblyFeatureExtrudedCutout..Pattern` ×7 | SDK 零命中且无使用，删除（5 个 side 常量值真实，保留） |
| `igProfileDefault` / `igProfileForRevolve` | 代码合成位组合值（17=igClosed\|igRefAxisRequired），值合法，补注非类型库成员 |

附带教训：**MCP 源码注释不可信**——`_extrude.py` 注释声称薄壁拉伸有 40 个必需参数，SDK 证实真实 `AddExtrudedProtrusion` 只有 34 参数且无薄壁参数块。凡代码/注释与 SDK 冲突，以 SDK 为准。顺带修正 `AxisStart` 误用 `DirectionCons` 两处。

本轮为纯 mock 层修复：断言随真实调用路径同步改写，单元测试 2,969 → 2,974，严格模式回归 2,899 passed / 75 skipped / 0 failed。全仓扫描确认假 API 名仅存在于「there is no …」说明注释中。实时验证（`scripts/live_sweep.py` 重跑）留待下一次连接真实 Solid Edge 时进行。

## 剩余问题

按所能消除的风险排序，而非按工作量排序。

### 1. 已修复内容可以重现实时验证，但并非所有内容都能

**10 个文件共 80 个集成测试。** 它们固定已知答案盒体、报告值及单位、文档创建器和夹具、工程图视图、一级特征，以及——在 2026-09-17 的实时修复轮次中新增——`tests/integration/test_wrong_members_and_lost_values.py`：面旋转、`delete_blend` 对平面面的拒绝、通过查找和设置实现的角度（以度为单位）、符号文件原点往返，以及扫掠曲面拒绝；`test_synchronous_flange_split_thicken.py`：同步文档中的法兰（以及在不留失效特征情况下的有序拒绝）、由基准平面进行的分割，以及三个方向的加厚。编写时每项都进行了变异测试。大多数工具仍没有自己的集成测试；`scripts/live_sweep.py` 会运行全部 119 个工具一次，其记录（如下）是其余工具现有的覆盖范围。

### 2. 数值正确性——已检查，最后一项已关闭

`tests/integration/test_known_answer_box.py` 构建一个 0.08 x 0.048 x 0.03 m 的盒体，并在浮点噪声容差范围内断言所有可手工计算的数字：体积、表面积、每个面的面积、数量、边界框、重心、两种密度下的质量、实体对角线、直角，以及基于模型原点的坐标系和符号（乘积项为正）的六个全局惯性矩——另加五个不需要参考值的交叉路径不变量。实时测试 19 项全部通过。

编写该测试时发现并修复了：顶点被报告为单元素点（扁平 `(x, y, z)` 的 `result[0]`）；短物理属性元组用零填充后被报告为已计算；部分表面积之和被报告为总面积；惯性矩静默假定为钢材；`GetDirection{1,2}Extent` 的槽位读取位置发生偏移，导致边常量被报告为距离，而真实值被转换为字符串并写入不存在的 `face_ref`；圆锥的 `half_angle` 和相机的透视视野以弧度报告。

**已关闭（2026-09-17）：**角度变量保存弧度。旋转操作自身的角度尺寸（`RevolvedProtrusion_1_FiniteAngle`，系统名称 `Dimension 346`）读取到的 90 度值为 1.5707963，`UnitsType` 报告为 `igUnitAngle`。此前无法发现它，是因为调用 `Variables.Query` 时使用了 `NamedBy=seVariableNameByUser`，该选项只能看到用户命名变量；而 `Variables.Item(i)` 将尺寸枚举为无名称条目。`ByBoth` 和 `Item("<display name>")` 可以找到它。`Variable.Units` 不属于任何接口——对每个变量的读取都被抑制，因此从未报告单位。变量现在包含 `units`、`units_type`，以及角度变量的 `value_degrees`；对于角度变量，`set_variable` 接收度数。

### 3. 已知缺陷及证据

未使用 SDK 找到参数形状的方法：安装目录的 Training 文件夹中包含本服务器无法构建的所有特征，而在 UI 中创建的特征会报告其参数。`Training/JigSaw/JS-0005.PSM` 提供了滚花的边常量；`sesscfl.psm`、`Pin1.par` 和过渡零件为百叶窗、螺纹、轮廓法兰和放样法兰提供了后续所尝试的值——仍然被拒绝，正因如此，这些拒绝在此安装中可视为最终结论。

`scripts/live_sweep.py` 通过真实服务器运行全部 119 个工具，并将每个结果记录到 `reference/LIVE_SWEEP.md`。最近一次运行是在 2026-09-18，针对 `0.1.0rc1` 候选版本，包含自 17 日和 18 日以来的全部修复（带弯曲余量的同步法兰、分割、加厚、槽口、滚花、放样法兰、3D 草图直线、结构框架、通过 References 的装配关系以及工程图全选）：在 134 个案例中，**116 个 OK，16 个诚实拒绝，2 个 FAIL，0 个 NOOP**（2026-09-16 为 93 / 15 / 14 / 2）。剩余 FAIL 是扫描器自己的故意探测——缺少宏、查询平面的 NURBS 数据——每个都附有说明。此前的七个 FAIL 行是扫描器的输入，而不是工具（例如用于 `delete_blend` 的平面面、百叶窗需要直线的位置却传入圆、缺少元素的约束等）；这些输入已被修正，使记录能够区分两者。扫描器及其探测留下的已知缺陷如下，每项都包含能在此安装中关闭问题的证据：

| 工具 / 方法 | 证据 |
|---|---|
| `simplify(method="auto")` | `Models.AddAutoSimplify(1, [model.Body], True, "")` 导致 Solid Edge 2026 进程崩溃（`RPC_S_CALL_FAILED`，随后服务器消失）；该参数需要 occurrences。会在 COM 前拒绝。 |
| `create_blend` | `Blends.Add(1, SelectSetArray, RadiusArray, ...)` 对普通嵌套边数组或 VARIANT 包装数组、单条边或一个面的四条边均返回 `E_FAIL`（Solid Edge 2026）。`create_round` 使用 `Rounds.Add` 接受相同的边。会在 COM 前拒绝。 |
| `create_thread`（basic、physical） | `Threads.Add(HoleData, 1, [cylinder], [end face])` 对拉伸凸台和切削孔都返回 `E_INVALIDARG`，包括此服务器能构建的所有 `HoleData`——其中还包括在线参考流程填入的一个（`Standard = "ISO Metric"`、`Size`、`ThreadDataByDescription`、深度方法和深度）以及每个相邻端面。Siemens 开发者社区报告自 2016 年以来一直如此（VB.NET 和 C++ 数组形状均为“NOTHING WORKED”；建议：提交事故报告）——[Threads.Add 方法的参数](https://community.sw.siemens.com/s/question/0D54O000061xqWfSAI/parameters-for-threadsadd-method)。螺纹必须与孔一起创建：`create_hole(method='threaded')`。会在 COM 前拒绝。 |
| `create_contour_flange`（sync、sync_with_bend、sync_ex） | `ContourFlanges.AddSync`、`AddSyncByBendDeductionOrBendAllowance` 和 `AddSyncEx` 在同步文档中，针对垂直基准平面上从钣金边提取的开放直线，全部返回 `E_INVALIDARG`。会在 COM 前拒绝。 |
| `create_flange`，六个有序方法 | `Flanges.Add`、`AddByMatchFace` 和 `AddByBendDeductionOrBendAllowance` 会记录一个弯曲角度为 90 度且始终无法求解的半径：`Recompute` 后范围、体积和面数量不变，读取 `Flange.Status` 会抛出异常，UI 只绘制轮廓（12 个钣金边中有 8 个接受调用，每次都在新文档中尝试；可选参数和每个 `*Side*` 常量只会改变记录的特征，其他方面无变化）；`AddFlangeByFace` 抛出 `E_POINTER`。会在 COM 前拒绝。**两个 `sync` 方法可构建**，前提是文档在其基准板之前已设为同步模式；同步文档中的 `basic` / `with_bend_calc` 会路由到这两个方法；`bend_deduction` 会以 `BendCalculationMethod` 1 加上对应值传入，并可从法兰中读回（对每条水平边调用 `AddSync`，面数从 6 变为 14，且遵循 `InsideRadius` 和 `BendAngle`）；在有序文档中会抛出 0x80004021，而在有序选项卡之后切换仍会返回 `E_FAIL`，因此服务器拒绝切换。 |
| `create_louver`（basic、sync） | `Louvers.Add` 会记录一个永远无法求解的 `Louver_1`，直线位于基准平面或穿过顶面的平面上，双向深度分别为 1 和 3 mm，并尝试了每一种 `Type`/`RoundType`/`DieRadius`/`DimensionType` 组合（九个位置）；在同步选项卡的顶面调用 `Louvers.AddSync` 会返回 0x807B0086。会在 COM 前拒绝。 |
| `create_contour_flange`（ex） | `ContourFlanges.AddEx` 和 `Add` 对 52 个开放轮廓位置返回 `E_FAIL`：包括钣金角和边内部、基准平面和垂直于边的平面，以及两个投影方向。会在 COM 前拒绝。 |
| `create_lofted_surface`、`_v2`、`create_bounded_surface` | `LoftedSurfaces.Add` 对 13 种参数形状返回 `E_INVALIDARG`，包括可由相同两个轮廓构建 `Models.AddLoftedProtrusion` 的形状，以及[在线参考](https://support.industrysoftware.automation.siemens.com/trainings/se/106/api/SolidEdgePart~LoftedSurfaces~Add.html)所记录的形状（每个圆形截面的 `Origins = 0`，所有范围和相切参数为 `igNone`）；基于 `Sketches` 的轮廓同样如此。`Add2` 对相同轮廓返回该错误，而 `BlueSurfs.Add` 无论 `Origins` 保存为何种值（截面圆的声明派发数组、轮廓或 `None`）都会返回该错误。三者均在 COM 前拒绝。 |
| `create_swept_surface` | 在全新实例上，一旦 `Origins=[element]` 且 `OriginRefs=keypoint` 就能构建（`comutil.profile_origin_element` 记录该形状；二者均为 `None` 时曾返回 `E_FAIL`）——但会话遍历若干文档后，5 次调用中有 3 次会导致 Solid Edge 进程崩溃。崩溃比拒绝更严重；会在 COM 前拒绝。 |
| `wiring(type="wire")` | 无论传入 occurrences，还是传入由 `draw_3d_line` 绘制的 3D 草图直线，`Wires.Add` 都返回 `E_FAIL`（Solid Edge 2026）。会在 COM 前拒绝。 |
| `convert_by_file_path` | 对九种输出格式（stp、step、x_t、igs、jt、pdf、dxf、stl、par），`Application.ConvertByFilePath`约 1.6 秒后返回且没有报告任何错误，但不写出文件；已打开文档上的 `SaveCopyAs` 会立即写出 STEP。该方法会拒绝并指向 `export_file`。 |
| `create_assembly_swept_protrusion` | 当 `Origins` 为内部 VARIANT（零件级扫描所需形状）时返回 `E_INVALIDARG`，当为普通元组或列表时返回 `E_FAIL`；参数形状并不是原因。 |
| `create_weldment`（不带模板） | 曾弹出模态框并挂起服务器；现在在 COM 前拒绝。 |

以下创建器于 2026-09-17 已从拒绝状态转为可工作状态，均已实时驱动并固定测试：
`select_set(action='all')` 用于工程图（`SelectSet.AddAll` 是二维工作表调用——Siemens 唯一示例是在带活动工作表的工程图上——会选中该工作表上的每个二维实体；零件或装配会返回 E_FAIL，因此调用前会拒绝）；`add_assembly_relation(planar|axial)`、`add_assembly_constraint(mate|align|planar_align|axial_align)`（`AssemblyDocument.CreateReference(occurrence, face)` 将出现体零件文档中的面包装到 `Relations3d.AddPlanar`/`AddAxial` 所需的 Reference 中——参见 Siemens 的“使用 References”页面；直接传入 face、RefPlanes 和 AsmRefPlanes 均返回 0x80040225。平面约束点为面的范围中点。两个放置好的盒体配合，两个圆柱同轴：Relations3d 增长一个）；`create_lofted_flange`（basic、advanced：`Models.AddLoftedFlange` 使用 `Origins` = 每个截面的第一条 `Line2d`/`Arc2d` 对象，使用 `OriginRefs` = 每个截面对应 `igStart`，最后一个为 `igNFType`——社区示例形状，并已在此服务器自己的轮廓上验证；平行平面上的两条开放直线可形成六面钣金件）；`create_stamped(bead)`（`Beads.Add` 使用 UI 创建的滚花所报告的截面——圆形、圆角或冲孔端头——且 `BeadSide` = 两个 `*SideDummy` 成员；igLeft/igRight 返回 E_FAIL；在基准平面和穿过钣金面的平面上均可使面数从 6 增至 20）；`create_slot`（沿开放直线使用有限或贯通范围可切割，面数从 6 增至 10；`igLeft` 与封闭轮廓会记录一个不移除任何内容的槽口，因此 `direction='Reverse'` 会拒绝）；`draw_3d_line`（`Sketches3D.Add()` + `Lines3D.Add(x1, y1, z1, x2, y2, z2)`，一个新工具）以及沿这些直线的 `structural_frame`，两种方法（`StructuralFrames.Add` 和 `AddByOrientation` 使用空坐标系名称可沿一条和两条直线构建——并且会话中第一次创建结构框架时会弹出提示性“Segments group ... 3D Draw”对话框，在点击 OK 前会阻塞调用，因此 `backends/dialogs.py` 会在调用运行期间关闭该对话框）；`create_flange(method='sync')`（见上文）；`create_split(plane_index)`（`Splits.Add(1, [model.Body], 1, [RefPlane], 0, 0)` 将盒体分割成两个设计实体，Models 从 1 增至 2）；`thicken(method='basic')`（`Models.AddThickenFeature` 接收 `Constructions.Item(n).Body.Faces`，可将拉伸曲面变为具有 12 个面的实体，三个方向均适用——曲面自身的 `Faces` 属性会抛出异常；`thicken(method='sync')` 执行相同调用，因为 `Thickens.AddSync` 位于 Model 上，而纯曲面文档没有该对象）。

已在 2026-09-17 的实时修复轮次中修复，均已实时驱动并固定测试：
`face_operation`（两种旋转）曾因向 `FaceRotates.Add`传入了错误的 `FaceRotateConstants` 成员而抛出 `E_INVALIDARG`（1、1、2 和 2、1、0 分别对应 ByGeometry=2、RecreateBlends=6、AxisEnd=4 / ByPoints=1、None=0——文字注释中成员名写对了，数值却写错了）；`delete_topology(blend)` 曾接受平面面并构建空内容（圆柱面可移除圆角，面数从 26 减至 23），现在会拒绝平面面；`draft_config(get_origin)` 曾丢失数值，因为 `GetSymbolFileOrigin` 的参数被声明为 `[in]`，而后期绑定调用返回 `None`——现在通过带 `[in, out]` 引用双精度参数的 `InvokeTypes` 读取，并在未设置原点时明确说明（`DISP_E_BADINDEX`，位于 `excepinfo` 中）；以及上文的变量问题。

这些修复来自较早扫描器发现的问题：顶点曾作为单元素点返回；范围槽位发生偏移，导致边常量被报告为距离；`create_assembly_hole` 未传入孔数据，Solid Edge 因此未记录孔（传入 `HoleData` 后可切割孔，面数从 6 增至 7）；两个装配凸台不接受作用范围零件，测量时却与无法影响的出现体实体相比较（它们已被记录，`ExtrudedProtrusions.Count` 从 0 增至 1，现在按此进行验证）；八个曲面创建器曾在 Solid Edge 并不存在该前置条件时拒绝执行。

### 4. 吞没表面仅部分审计

后端共有 771 个 `except Exception` 和 210 个 `contextlib.suppress`。其中写入后报告的切片由 `audit_reported_writes` 固定。读取侧已测量且干净：只有 10 个被吞没的读取使用字面量回退，其中 9 个回退到 `None`，调用方可据此与真实值区分。

### 5. CI 实际保护的内容

`.github/workflows/ci.yml` 只运行 ruff、format、mypy 和 `pytest -q`。
集成测试由 `addopts` 排除，运行器上没有 Solid Edge，而且七项审计位于单元测试中；当 `reference/typelib_dump.json` 不存在时，这些审计会**跳过**，而该文件已被 gitignore。在 CI 上，所有审计均处于无效状态，也不会执行任何 COM 调用。绿色 CI 的信号远弱于本地绿色：实时测试套件、审计和 `scripts/live_sweep.py` 才是重要的门禁，但它们只在安装了 Solid Edge 的环境中运行。

### 6. 已发布内容

`modernize` 已推送到 `origin`，并包含首个候选版本 `0.1.0rc1`（2026-09-18，见 `CHANGELOG.md`，标签为 `v0.1.0rc1`）。自合并 #3 以来，`master` 未再移动。没有 PR。

## “完成”意味着什么

不存在此项目已完成的状态，因为 Solid Edge 自有规则。一个可防御的标准是：

- [x] 每个工具至少实时运行一次，并将结果记录（`scripts/live_sweep.py` -> `reference/LIVE_SWEEP.md`）
- [x] 截至目前修复的每个缺陷都由一个不修复就会失败的测试固定（80 个集成测试，编写时均经过变异测试）
- [x] 为 49 个未验证的创建器提供集合增长检查
- [x] 每个测量工具进行一次数值正确性检查（包含角度变量，见上文）
- [ ] 分支已合并

## 如何重新测量

```bash
uv run pytest -q                       # unit
uv run pytest -m integration -q        # needs a running, licensed Solid Edge
uv run ruff check . && uv run mypy src/
for a in signatures receivers writes hasattr enum_args dead_params; do
  uv run python scripts/audit_com_$a.py
done
uv run python scripts/audit_reported_writes.py
```

```bash
uv run python scripts/count_verified_creators.py   # the creator table above
```

不要通过搜索装饰器名称来统计创建器。存在两类装饰器以及覆盖整个 mixin 的两种类级形式；只搜索一个名称曾两次低估此表。
