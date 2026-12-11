# CLAUDE.md

在此仓库中使用 Claude Code 时的指导。

## 项目简介

这是一个 Solid Edge MCP 服务器：基于 pywin32 COM 自动化的 FastMCP 2.x，仅支持 Windows，采用 MIT 许可证。
接口包括 119 个工具、53 个数据资源 + 2 个指南资源，以及 4 个提示词。

## 命令

```bash
uv sync --all-extras          # install (Python 3.11+, Windows)
uv run solidedge-mcp          # run the server (stdio)
uv run pytest                 # unit tests; integration tests are deselected by default
uv run pytest -m integration  # needs a running, licensed Solid Edge
uv run pytest tests/unit/test_features_extrude.py::TestCreateExtrude::test_success
uv run pytest --cov           # coverage report
uv run ruff check . && uv run ruff format .
uv run mypy src/

# COM conformance against the scraped type libraries
uv run python scripts/audit_com_signatures.py --by-file
uv run python scripts/audit_com_signatures.py --filter backends/features/_holes.py
uv run python scripts/audit_com_receivers.py
uv run python scripts/audit_com_writes.py
uv run python scripts/audit_com_hasattr.py
uv run python scripts/audit_reported_writes.py
uv run python scripts/audit_com_enum_args.py
uv run python scripts/audit_dead_params.py  # parameters declared and never read
uv run python scripts/count_verified_creators.py  # which create_* are checked, and how
uv run python scripts/scrape_typelibs.py    # regenerate the dump (needs Solid Edge)
```

CI（`.github/workflows/ci.yml`，windows-latest）运行 ruff check、ruff format --check、mypy 和 pytest。请确保四项全部通过。

## 发布

版本号位于 `pyproject.toml`、`src/solidedge_mcp/__init__.py` 和 `CHANGELOG.md` 顶部；三者不一致时 `tests/unit/test_version.py` 会失败。发布时应同步更新三处，运行 `uv lock`，执行完整门禁（四项 CI 棋查、七项审计、`pytest -m integration` 和针对运行中 Solid Edge 的 `scripts/live_sweep.py`），重新测量 `reference/VERIFICATION_STATUS.md`，提交后运行 `git tag -a v<version>`。候选版遵循 PEP 440（如 `0.1.0rc1`），标签保留 `v` 前缀。

## 目录结构

```
src/solidedge_mcp/
├── server.py          create_server(): FastMCP(instructions=...), register_tools()
├── managers.py        global manager instances (connection, doc_manager, sketch_manager, ...)
├── prompts/           SERVER_INSTRUCTIONS, WORKFLOWS_GUIDE, CONVENTIONS_GUIDE, register_prompts()
├── tools/             MCP surface. One module per area; each has register(mcp)
│   ├── _registry.py   register_tool()/register_resource(): COM-thread wrap + annotations + tags
│   ├── features/      feature tools split by family (_extrude.py, _cutout.py, ...)
│   ├── resources.py   53 solidedge:// resources (read-only JSON)
│   └── guide.py       solidedge://guide/workflows, solidedge://guide/conventions
└── backends/          COM automation
    ├── connection.py  SolidEdgeConnection: attach/start, liveness probe, reconnect
    ├── com_thread.py  ComThread: single STA worker; on_com_thread() decorator
    ├── errors.py      error_result(e): decodes com_error; tracebacks only if SOLIDEDGE_MCP_DEBUG
    ├── logging.py     stderr logger; level from SOLIDEDGE_MCP_LOG_LEVEL
    ├── documents.py   DocumentManager: tracks doc switches, clears sketch state
    ├── sketching.py   SketchManager: active_profile, accumulated_profiles
    ├── features/      FeatureManager mixins (_base.py has @verifies_geometry)
    ├── assembly/      AssemblyManager mixins
    ├── query/         QueryManager mixins
    ├── export/        ExportManager + ViewModel mixins
    ├── constants.py   Solid Edge enum values (cite the source enum in a comment)
    └── validation.py  validate_numerics(), validate_path()
tests/unit/            mocked-COM tests (conftest-free; fixtures per file)
tests/integration/     @pytest.mark.integration, real Solid Edge
scripts/               scrape_typelibs.py (load-bearing); manual/ = hand-run COM experiments
reference/             typelib_summary.md (committed), typelib_dump.json (gitignored, regenerate)
```

## 工具的构建方式

1. 在正确的管理器 mixin 上实现 **后端方法**。使用 `try/except Exception as e: return error_result(e)` 包裹 COM 调用。成功时返回带 `status` 键的 `dict[str, Any]`，不要直接返回裸回溯。
2. 在 `tools/<area>.py`（或 `tools/features/_<family>.py`）中实现**工具函数**。复合工具使用 `Literal[...]` 判别器（`method`/`type`/`action`）和 `match/case` 分派；`case _:` 必须返回 `{"error": "Unknown ..."}`。文档字符串面向 LLM，应简洁，说明单位和索引基数，并指出哪些参数适用于哪些方法。
3. 在该模块的 `register(mcp)` 中通过 `register_tool(mcp, fn, tags={...}, read_only=..., destructive=...)` 注册。不要直接调用 `mcp.tool()`；注册表负责将调用包装到 COM 线程并设置注解。
4. 测试位于 `tests/unit/test_tools_<area>.py`（分派及每个 case 标签）和 `tests/unit/test_<backend>.py`（使用 `assert_called_once_with` 棋查 COM 参数，而不只是检查状态）。
5. 如果新增 COM 覆盖，请更新 `reference/TYPELIB_IMPLEMENTATION_MAP.md`。

`reference/VERIFICATION_STATUS.md` 跟踪另一个问题——不是“此 API 是否已接入”，而是“它是否确实按承诺工作”。决定要处理的任务前请先阅读此文档；若修改了创建方法覆盖范围或审计规则，也要重新测量。文档包含每个数字的重新生成命令。

可使用 `grep -rc "register_tool(" src/solidedge_mcp/tools | awk -F: '{s+=$2} END {print s}'` 统计工具数量。

## Solid Edge / COM 规则

- **单位**：工具边界使用米和度。访问 COM 前使用 `math.radians` 转换为弧度。
- **平面索引采用从 1 开始**：1=Top/XY，2=Right/YZ，3=Front/XZ（`RefPlanes.Item(n)`）。工具中的面、边、特征和组件索引均从 0 开始，并在 COM 边界转换。
- **先草图后特征**：`create_sketch → draw_* → close_sketch → create_<feature>`。`close_sketch` 调用 `Profile.End(igProfileClosed)`，并将轮廓加入 `sketch_manager.accumulated_profiles`，随后由特征使用。
- **线程**：所有 COM 调用都运行在 `com_thread` 上。工具函数是普通同步 `def`。后端代码可以自由调用其他后端代码（嵌套调用内联执行）。
- **不要使用 `hasattr()` 检查 COM 代理能力。** 使用 `com_get(obj, "Member")` 并检查 `None`，或将 `doc.Type` 与 `DocumentTypeConstants` 比较。该探针会执行一次独立的 `GetIDsOfNames` 往返：成员不存在或 getter 抛错时都返回 False，因此真实错误会被静默转成“不支持”。这曾让所有层级都拒绝图层位于 `Sheet` 的工程图文档。`tests/unit/test_com_hasattr.py`（`scripts/audit_com_hasattr.py`）会强制此项为零且不需要类型库。
- **不要用 `==` 比较 COM 代理**；应比较 `FullName` 或 `Name`。
- **COM 集合采用从 1 开始的索引**（`Item(1)`）。
- **装配的基准平面是 `AsmRefPlanes`，不是 `RefPlanes`。** AssemblyDocument 根本没有 `RefPlanes` 成员；三个平面位于 `AsmRefPlanes`，索引顺序仍为 1=Top/XY、2=Right/YZ、3=Front/XZ，且 `ProfileSets` 在装配中的用法与零件相同。`sketching.py: ref_planes_of(doc)`负责选择正确对象。只查找 `RefPlanes` 曾导致装配中所有草图失败，使六个装配级创建方法都无法到达。
- **属性名不等于接口名。** `AssemblyFeatures.ExtrudedProtrusions` 返回 `AssemblyFeaturesExtrudedProtrusions`，但代码曾按接口名调用属性。`tests/unit/test_com_members.py` 看不到此问题，因为名称真实存在，只是并非该属性；只有接收器审计在接收器解析成功后才能发现。返回 COM 对象元组的帮助函数需要在 `TUPLE_SEEDS` 中登记。
- **装配特征侧面使用 `FeaturePropertyConstants`。** 任何库中都没有 `AssemblyFeaturePropertyConstants` 枚举。`AssemblyFeatures*.Add` 的侧面参数为 igLeft=1、igRight=2、igSymmetric=3；0 是 `igNullConstant`。Solid Edge 会接受错误值且不报错，因此错误值只会表现为几何未变化；装配切除曾传入 0 因而没有切除。`assembly/_base.py` 中的 `verifies_assembly_geometry` 会统计出现实体面的数量，因为 AssemblyDocument 没有 `Models`，零件级检查在此会静默失效。
- **装配孔需要 `HoleData`。** 对 `AssemblyFeaturesHoles.Add` 的 `pHoledata` 传入 `None` 不会记录孔且不会抛错，集合 Count 仍为 0。应通过装配自身的 `HoleDataCollection.Add(HoleType=igRegularHole, HoleDiameter=...)` 创建；使用它后调用才能切割放置的零件。
- **装配凸台不接受作用范围零件**，因此没有可变化的出现实体；`occurrence_face_count` 只能报告“没有变化”。此时应通过 `AssemblyFeatures.ExtrudedProtrusions.Count` 增长来验证。切除和孔接受作用范围零件，并通过出现实体面验证。
- **构造曲面不需要实体。** `Constructions.*Surfaces.Add` 可在空零件上工作；“需要基准特征”的保护是 Solid Edge 不具备的前置条件，曾因此屏蔽两个本可工作的调用。
- **`Application.ConvertByFilePath` 不说明是否执行成功**，且可能在写入器完成前返回。是否发生转换只能由输出文件证明；应轮询文件并报告大小，失败时报告错误。
- **`DesignEdgebarFeatures` 不仅包含特征。** 它还包含三个基准参考平面，而 `RefPlane` 根本没有 `Suppress` 成员，因此包含一个被抑制拉伸的零件会被读成四个条目，其中三个不能抑制。遍历特征树时必须跳过无法回答特征问题的条目，不要把缺失成员解释为“不支持”。
- **SAFEARRAY marshalling 是方法特定的。** 以下结论均已针对 Solid Edge 2026 验证，因此除非有新的证据，否则不要改动：
  - `[in,out] SAFEARRAY(VT_R8)*` 输出缓冲区（`Body.GetRange`、`Occurrence.GetMatrix`、质量属性缓冲区）：传入**普通 Python 列表**，并从**返回值**读取填充后的数值。带或不带 `VT_BYREF` 的 `VARIANT` 包装都会引发 `Objects for SAFEARRAYS must be sequences`。辅助函数：`query/_base.py: r8_array/i4_array/bool_array`。
  - Profile 和 edge 数组：`Rounds.Add` 接受 `VARIANT(VT_ARRAY | VT_DISPATCH, [...])`，并已通过集成测试验证，但螺旋 API 不接受该形式，需要普通的 `[profile]`。存疑时，普通序列是更安全的默认选择。
  - 类型库声明为 `[in] VT_R8*`、但 Solid Edge 实际会填充值的参数（`DraftDocument.GetSymbolFileOrigin`）：后期绑定调用返回 `None`，数值也随之丢失。应通过 `doc._oleobj_.InvokeTypes` 调用，并使用参数声明 `(VT_BYREF | VT_R8, 3)`，然后读取返回的元组；参见 `export/_draft.py`。
  - 枚举 `Variables.Item(i)` 时，尺寸可能显示为无名称条目；`Variables.Item("<display name>")` 可按显示名称返回该尺寸，而 `Variables.Query` 只有在 `NamedBy=seVariableNameByBoth` 时才能找到它（ByUser 仅查看用户变量，BySystem 仅查看尺寸和 PhysicalProperties_*）。角度变量以弧度保存；应通过 `UnitsType`（不是 `Units`，该成员不存在于任何接口）判断单位。
  - pywin32 会为每个参数提供位置槽位，包括 `[out]` 参数。当一个 `[out]` 参数位于必须传入的参数之间时，应使用类型库的参数名，通过关键字传入后面的参数。
- **Cutout** 使用集合级 API（`model.ExtrudedCutouts.AddFiniteMulti`），而不是 `Models.AddExtrudedCutout`。
- **Loft 或 sweep 会通过 `Origins` 数组配对其横截面**，每个条目都必须是位于对应截面上的点。`comutil.profile_origin` 从直线和圆弧取起点，并从圆取圆心。硬编码 `(0, 0)` 会使 Solid Edge 根本不构建任何几何，既不报错也没有几何，除非每个轮廓恰好经过草图原点。
- **可绘制 3D 草图直线**：先调用 `Sketches3D.Add()`，再调用 `Lines3D.Add(x1, y1, z1, x2, y2, z2)`，适用于零件和装配（`SketchManager.draw_line_3d`、`draw_3d_line` 工具）。`StructuralFrames.Add(part, n, [Line3D...], VT_EMPTY x3)` 和 `AddByOrientation(part, "", n, [Line3D...], VT_EMPTY x4)` 可沿这些直线生成框架。**一次会话中第一次生成框架会弹出提示框 "The Segments group of commands are replaced with the 3D Draw group..."；该提示框不会被 `DisplayAlerts` 抑制，并且会阻塞调用，直到点击 OK**；`backends/dialogs.py: dismiss_informational_dialog(text_prefix)` 会在调用运行期间只点击该提示框的 OK 按钮。沿此类直线调用 `Wires.Add` 时仍会返回 E_FAIL。
- **`SelectSet.AddAll` 是工程图工作表调用。** 它会选中活动工作表上的所有二维实体；在零件或装配中，无论当前选中什么都会返回 E_FAIL；`select_all` 会在调用前拒绝这些文档。
- **装配关系使用 References，而不是 faces。** `Relations3d.AddPlanar`/`AddAxial` 直接接收 face、RefPlane 或 AsmRefPlane 时会返回 0x80040225；应使用 `AssemblyDocument.CreateReference(occurrence, face_from_occurrence.OccurrenceDocument)` 创建目标对象（`assembly/_relations.py: _face_reference`），平面约束点必须位于面上（范围中点有效），NormalsAligned True 表示配合，False 表示对齐。
- **先搜索，再探测。** Siemens 在在线位置提供 API 参考（`https://support.industrysoftware.automation.siemens.com/trainings/se/106/api/SolidEdgePart~<Object>~<Member>.html`；备注中包含类型库缺失的信息，例如 `LoftedSurfaces.Add` 说明圆形截面的 `Origins` 为 `0`，`LoftedFlanges.Add` 说明 `OriginRefs` 为 `0`），社区示例位于 `github.com/SolidEdgeCommunity/Samples`，其中 `SheetMetal/CreateLoftedFlange` 给出了可构建 Lofted Flange 的形状：`Origins` 为各截面的 `Line2d`，`OriginRefs` 为 `igStart`，最后一个为 `igNFType`；开发者论坛 `community.sw.siemens.com`（只能在浏览器中正常显示）确认了 `Threads.Add` 是长期存在的缺陷。一天实时探测得到的形状，少于一下午阅读文档得到的形状。
- **调用创建器之前，先读取由 UI 创建的特征。** 安装目录中的 `Training` 文件夹包含带有 beads、louvers、threads、contour 和 lofted flanges 的零件；每个特征对象都会报告其参数（`Beads.Item(1).Side`、`.CrossSectionType`、`Thread.HoleData.*`、`Louver.ProfileDefiningFace`，以及用于草图平面和几何的 `GetProfiles()`）。正是通过这种方式发现了 Bead：`BeadSide` 是 `igNormalSideDummy`/`igReverseNormalSideDummy`（7/8），而不是会返回 E_FAIL 的 igLeft/igRight。
- **`Slots.Add` 可沿开放直线切割**：使用 `igRight` 和有限或贯通尺寸时为 6 到 10 个面；使用 `igLeft` 和封闭轮廓时会记录一个不会移除任何内容的 Slot。其两个 `KeyPointFlags` 接受 0，但该值不属于 `KeyPointExtentConstants` 的任何成员；枚举审计的 `ALLOWED` 记录了这对参数。
- **服务器确实能获取所需 faces 或 bodies 的两个调用**：`Splits.Add(1, [model.Body], 1, [RefPlane], 0, 0)` 会将几何拆分为两个设计体（第一个模型保留其面，因此检查会监视 `Models.*.Splits`）；`Models.AddThickenFeature(side, distance, n, faces)` 接收 `Constructions.Item(n).Body.Faces`，但曲面的自有 `Faces` 属性会引发异常，而且 `Thickens.AddSync` 位于 Model 上，而纯曲面文档没有该对象。
- **`@verifies_geometry` 会监视面数量和实体体积。** 将一个盒子镜像到自身的一个面上，会得到具有相同六个面的更宽盒子；只有体积发生变化。快照为 `(models, faces, volume)`；面数量不变时由体积决定，且两侧都可读取体积。
- **通过 COM 已知不支持（SE 2025/2026）**：`AssemblyFeaturesPatterns.Add`、`AssemblyFeaturesMirrors.Add`（E_ACCESSDENIED）；shell/thin-wall（需要交互式选面）；一个 cutout 草图中的多个不连续轮廓；`AssemblyFeatures.Recompute`（无论传入什么都返回 E_FAIL，应使用 `AssemblyDocument.UpdateAll`）；有序 `Flanges.Add*`（记录的 Flange 永远无法求解：Recompute 后范围、体积和面数量均不变，读取 `Status` 会引发异常）；`Flanges.AddSync` **确实可以构建，但文档必须在基本选项卡之前切换为同步模式**（同步文档会由 `create_flange` 路由到该方法），切换到有序选项卡后再切换会返回 E_FAIL；`ContourFlanges.AddSync`（在该文档中返回 E_INVALIDARG）；现有圆柱上的 `Threads.Add`（对凸台和带有每种 HoleData 的孔均返回 E_INVALIDARG；螺纹必须与孔一起创建）；`Louvers.Add`（同样会生成永远无法求解的形状）和 `Louvers.AddSync`（0x807B0086）；`ContourFlanges.AddEx`/`Add`（52 个开放轮廓位置均返回 E_FAIL）；`Constructions.LoftedSurfaces.Add`/`Add2` 和 `BlueSurfs.Add`（能够构建实体 Loft 的所有形状均返回 E_INVALIDARG）；`Constructions.SweptSurfaces.Add`（**会使 Solid Edge进程崩溃**：会话访问过几个文档后，第 5 次调用中的 3 次会崩溃；新实例使用 `Origins=[element]` 和 `OriginRefs=keypoint` 时可以构建。崩溃比拒绝更严重，因此工具会主动拒绝）。
- **`Documents.Add("SolidEdge.WeldmentDocument")` 会弹出模态框。** ProgID 已注册，Solid Edge 接受该调用，然后会查找默认焊件模板；如果安装中没有焊件环境，该文件不存在，并会弹出“Path not found”模态框，且 `DisplayAlerts` 不会抑制该框，只有用户点击后服务器才能继续。此时调用才返回 `0x80030003`。因此 `create_weldment` 不走 ProgID 路径，而是要求现有模板路径。每个文档创建器都会在任何 COM 调用之前拒绝磁盘上不存在的模板；此前该模板会静默回退到默认文档。
- **前基准面特性**：COM 的 Front plane "Normal" 指向世界坐标系的 −Y。Cutout 工具不会自动切换方向；此处应优先使用 `direction="Symmetric"`。
- **Export** 使用 `SaveCopyAs`，不要使用 `SaveAs`（后者会改变当前活动文档的保存目标）。
- **不要把已存在的路径交给 Solid Edge。** Solid Edge 会弹出“This file exists. Do you want to overwrite it?”模态提示，但 `DisplayAlerts` 不会抑制该提示。Solid Edge 只有一个 UI 线程，因此 COM 调用不会返回，后续所有调用都会排队等待，客户端最终会报出 `Connection closed`，看起来像服务器崩溃。所有写入操作都应先经过 `backends/validation.py: guard_overwrite(file_path, overwrite)`；默认拒绝覆盖，只有 `overwrite=True` 时才删除文件。任何新建的写入路径调用都应采用相同保护，并提供 `overwrite` 参数。

## 类型库参考

`reference/typelib_dump.json` 是 COM 签名和枚举值的事实来源，但它被 **gitignore 且全新克隆中不存在**。可使用 `uv run python scripts/scrape_typelibs.py` 重新生成（需要已安装 Solid Edge）。在此之前可使用 `reference/typelib_summary.md`（仅保留每个枚举的前几个值）和 `reference/TYPELIB_IMPLEMENTATION_MAP.md`。

当类型库转储与代码注释冲突时，还有第二个权威来源：Siemens 官方 SDK 文档（sesdk.chm 转换的 23,158 个 API 页面，命名规律 `类型库~类型~成员.md`，本机位于 `~/JERRY/新迪/技术支持工具包/15-合作伙伴/seSDK/sesdk_split/`）。2026-12-11 的审计正是以它为基准，定论并修复了 21 项假 API（薄壁 `Add*WithThinWall` 系列、`AddBodyFeature`、`AddMidPlane`、`AddPartViewByConfiguration`、`IsSuppressed`、`Get/SetThinWallOptions`、7 个 `igAssemblyFeature*` 特征类型枚举等），详见 `CHANGELOG.md` Unreleased。**MCP 源码注释不可信**：`_extrude.py` 曾声称 `AddExtrudedProtrusionWithThinWall` 有 40 个必需参数，SDK 证实真实方法只有 34 参数且无薄壁参数块——凡代码/注释与 SDK 冲突，以 SDK 为准。

规则：不要猜测常量或签名。查找后将准确值复制到 `constants.py`，并在注释中写明枚举名称；优先使用集合级 `Add*` 方法。

已实证的两条实现模式：

- **薄壁是独立对象模型，不是 Add 的参数**：先调真实 `Models.Add*Protrusion`（返回 Model），再 `Model.Thinwalls.Add(ThicknessSideConstants.igInside, thickness, [OpenFaces, ...])`。不存在任何 `Add*WithThinWall` 方法。
- **配置化工程图视图**：draft 类型库没有 `AddPartViewByConfiguration`；真实机制是 `AddPartView(...)` 拿回 DrawingView 后设置其 `Configuration`（read-write String）属性，相关还有 `MatchConfiguration`（Boolean）。

以下六项检查强制执行这些规则，转储文件不存在时会全部跳过：

| 检查                                                                       | 捕获的问题                                                                                                                                                                                                      |
| -------------------------------------------------------------------------- | --------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------- |
| `tests/unit/test_constants_typelib.py`                                   | 常量值与其枚举不一致。我们自定义词汇的类应放入 `LOCAL_GROUPINGS` 并附注说明。                                                                                                                                 |
| `tests/unit/test_com_members.py`                                         | COM 成员名不存在于任何类型库。此检查采用递增约束：新增名称会失败；修复后必须从 `UNVERIFIED` 中删除，才能再次通过。                                                                                            |
| `tests/unit/test_com_receivers.py`（`scripts/audit_com_receivers.py`） | 成员是从不包含该成员的接口读取的；名称检查无法发现此问题，因为该名称可能确实存在于另一个接口。                                                                                                                  |
| `scripts/audit_com_signatures.py`                                        | 调用参数数量错误。使用 `--filter <path>` 查看每个发现的完整参数列表，使用 `--by-file` 查看按文件统计。                                                                                                      |
| `tests/unit/test_com_enum_args.py`（`scripts/audit_com_enum_args.py`） | 常量值不属于参数声明的枚举成员，可能是游离字面量或来自错误常量类且落在目标枚举之外。它**无法**发现同一枚举中选错成员的情况，而这正是多数常量问题；只有真实几何验证才能发现。位掩码枚举接受 0 和任意组合。 |
| `tests/unit/test_com_writes.py`（`scripts/audit_com_writes.py`）       | 将值赋给方法成员，或赋给类型库标记为只读的属性。Solid Edge 会回答“Property 'Item.X' can not be set.”，外围 try/except 却可能把它转成报告成功。                                                                |

签名审计使用与接收器审计相同的推断逻辑解析接收器，因此 `doc.Occurrences.Item(1)` 会专门针对 `Occurrence` 检查，而不会针对所有包含该方法名的接口检查。之所以重要，是因为其回退逻辑刻意采用弱约束：未解析的接收器只需匹配任意一个包含该方法名的接口。这正是 `occurrence.Replace(path)` 得以通过的原因，而 `Occurrence.Replace` 实际需要两个参数。

接收器审计在接收器解析成功后，还会检查小写成员。PascalCase 通常是标准拼写，但类型库中共有 857 个小写成员名；强制要求 PascalCase 曾隐藏同一类的两个错误：`textbox.x` 和 `balloon.x` 实际上不属于任何接口，因此每个已报告的文本框和引线球标都会悄悄遗漏位置。服务器自有属性不参与该检查，因为 `self.active_profile` 无法解析到任何接口。

接收器审计会进一步沿声明类型推断接收器的类型：`doc.Models.Item(1).Features` 会解析为 PartDocument → Models → Model → Features。这正是用于捕获最尖锐的一类错误，即名称确实存在却属于错误接口，例如 `model.RevolvedSurfaces`（RevolvedSurfaces 实际属于 `Constructions`），或 `line.StartPoint.X`（Line2d 只有 `GetStartPoint()`）。

另外四项检查不需要类型库：

`tests/unit/test_manager_mro.py` 涉及另一种陷阱：每个 manager 都由十多个 mixin 构建，而两个 mixin 定义同一个方法时，其中一个会被静默变为不可访问。

`tests/unit/test_reported_writes.py`（`scripts/audit_reported_writes.py`）会在 COM 写入位于 `contextlib.suppress` 或无处理的 `try` 中，且写入值随后又被放回结果时失败。如果 Solid Edge拒绝写入，错误会被隐藏且调用方被告知已应用。此模式每次审查都会暴露问题：`TextBox.TextHeight`、`Leader.Text` 和 `FeatureControlFrame.Text` 不属于任何接口，`variable.DisplayName` 为只读，`DraftPrintUtility.PaperWidth` 使用毫米却被传入米，且无 PMI 的零件会拒绝 `PMI.Show`。应让写入抛出错误、报告 Solid Edge 实际保存的值，或在真实验证后将该写入对加入 `ALLOWED`。

`tests/unit/test_dead_params.py`（`scripts/audit_dead_params.py`）会在任一层级发现已声明却从未读取的参数时失败。这是本服务器最隐蔽的错误：调用成功、结果报告了调用方所要求的值，但该值从未到达 Solid Edge，因此没有任何内容可供拒绝。`add_adjustable_part(x, y, z)` 曾始终把零件放在原点，`create_parts_list(x, y)` 曾让 Solid Edge自行选择位置，`create_revolve(axis_type)` 曾提供一个从未读取的选项。真正无处使用的参数应使用 `del <param>` 明确说明，审计会将其视为有意处理。

### 无法构造 COM 调用时

某些方法需要服务器无法获得的对象，例如 `KeyPoint`、特定 `Face`、相切面或用户选择。不要传入 `None` 或猜测。应在不访问 COM 的情况下返回错误，并保留方法签名以确保工具分派仍然有效：

```python
return {
    "error": (
        "Normal cutout to a keypoint needs a KeyPoint or tangent face object, "
        "which this server cannot select. Use create_normal_cutout(distance) "
        "or the Solid Edge UI."
    ),
    "unsupported": True,
}
```

此规则同样适用于 Solid Edge 阻止自动化的 API，例如 `AssemblyFeaturesPatterns.Add` 和 `AssemblyFeaturesMirrors.Add`（2025/2026 版均返回 `E_ACCESSDENIED`）。诚实报告错误优于执行必然失败的调用。

## 测试说明

- 单元测试使用 `MagicMock` 模拟 COM；除非测试明确断言，否则错误的 COM 成员名仍可能通过。任何新增 COM 调用都应使用 `assert_called_once_with` 等断言检查参数。
- 当 `doc` 是 `unittest.mock` 对象时会绕过 `@verifies_geometry`；`tests/unit/test_features_base.py` 使用手工伪对象检查该行为。
- `tests/unit/test_server.py` 会构建真实服务器，并检查每个工具都有注解/标签且在 COM 线程上运行。
- 集成测试需要 Solid Edge，默认不会执行（`addopts = -m 'not integration'`）。
