# Solid Edge MCP Server

通过 [Model Context Protocol](https://modelcontextprotocol.io) 实现 AI 辅助 CAD。可从 Claude 或任意 MCP 客户端创建、分析、修改和导出 Solid Edge 模型。

**119 个工具** · **53 个资源 + 2 个指南** · **4 个提示词** · 仅支持 Windows（COM 自动化）· MIT

## 功能

- **连接**：连接到运行中的 Solid Edge，或启动 Solid Edge
- **文档**：创建、打开、保存和关闭零件、钣金、装配和工程图
- **草图**：二维轮廓，包括直线、圆、圆弧、矩形、多边形、样条及约束
- **特征**：拉伸、旋转、扫描、放样、螺旋、切除、孔、圆角、倒角、阵列、参考平面、曲面、钣金
- **装配**：放置组件、关系、变换、BOM 和干涉检查
- **工程图**：工程图视图、标注、尺寸和零件清单
- **查询**：几何、质量属性、特征树、变量和材料
- **导出**：STEP、STL、IGES、JT、Parasolid、PDF、DXF 和图像

## 工作覆盖情况

此处的每个数字都经过实际测量，[`reference/VERIFICATION_STATUS.md`](reference/VERIFICATION_STATUS.md) 中包含重新生成这些数据的命令。

- **213 个 `create_*` 后端方法中有 164 个会自行验证结果。** 检查实体的面数和体积，或特征所在的 COM 集合是否发生变化；否则调用会报告错误，而不是 `status: "created"`。成功调用却没有创建任何几何曾是本服务器的核心缺陷，现在不会再被默默忽略。
- **另外 49 个方法会在访问 COM 前拒绝执行**，并返回包含证据的 `unsupported: True`：可能是 Solid Edge 缺陷、会导致进程崩溃的调用，或只能由用户界面选择的对象。状态文档列出了每一项及其证据。主要包括扫描曲面和放样曲面、现有圆柱上的螺纹、顺序法兰和百叶窗、轮廓法兰、圆角、导线，以及装配阵列和镜像。
- **所有工具都已在真实 Solid Edge 上运行验证。** `scripts/live_sweep.py` 会记录全部 119 个工具在 [`reference/LIVE_SWEEP.md`](reference/LIVE_SWEEP.md) 中的结果：Solid Edge 2026 的 134 个案例中，116 个通过、16 个诚实拒绝、2 个为故意错误探测。
- 80 个集成测试固定了修复和已知答案零件；单元测试侧重结构形状，而非几何真值。
- **全部 COM 调用已对照 Siemens SDK 文档交叉校验**（2026-12-11）：21 项类型库中不存在的假 API 已定论并改为真实实现路径（薄壁 `Thinwalls` 后置、`AddCopiedPart`、`AddParallelByDistance` 半距中平面、`DrawingView.Configuration` 等），详见 `CHANGELOG.md`。

## 系统要求

- Windows 10/11
- 已安装并取得许可证的 Solid Edge，并至少启动过一次（以注册 COM 服务器）。已针对 Solid Edge 2025/2026 开发。
- Python 3.11+ 和 [uv](https://docs.astral.sh/uv/)

## 安装

```bash
git clone https://github.com/tylerwagler/SolidEdge-MCP
cd SolidEdge-MCP
uv sync --all-extras
```

## 配置客户端

**Claude Code**：将 [`examples/claude_code.mcp.json`](examples/claude_code.mcp.json) 复制到项目中的 `.mcp.json`（或运行 `claude mcp add solidedge -- uv --directory C:/path/to/SolidEdge-MCP run solidedge-mcp`）。

**Claude Desktop**：将 [`examples/claude_desktop_config.json`](examples/claude_desktop_config.json) 合并到 `claude_desktop_config.json`。

两个示例均使用：

```json
{
  "mcpServers": {
    "solidedge": {
      "command": "uv",
      "args": ["--directory", "C:/path/to/SolidEdge-MCP", "run", "solidedge-mcp"]
    }
  }
}
```

重启客户端，然后请求它连接到 Solid Edge。

### 环境变量

| 变量 | 作用 |
|---|---|
| `SOLIDEDGE_MCP_LOG_LEVEL` | `DEBUG`、`INFO`、`WARNING`（默认）或 `ERROR`。日志写入 stderr。 |
| `SOLIDEDGE_MCP_DEBUG` | 值为 `1` 时强制启用 DEBUG 日志，并在错误结果中包含 Python 回溯信息。 |

### 故障排查

- **服务器无法启动**：在终端运行 `uv --directory C:/path/to/SolidEdge-MCP run solidedge-mcp` 并查看 stderr。
- **“未连接”**：先调用 `manage_connection(action="connect")`。如果 Solid Edge 已重启，再次调用该方法；服务器会丢弃失效连接并重新附加。
- **装配阵列/镜像出现 COM 错误 0x80070005 (E_ACCESSDENIED)**：Solid Edge 2025/2026 会阻止这些 API 的自动化。请改用零件级阵列。
- **特征显示“已创建”但不可见**：服务器会在每个会改变实体的特征后验证几何，并在未发生变化时报告错误。请检查草图是否闭合以及草图所在平面是否正确。

## LLM 可见的约定

服务器通过 MCP `instructions` 以及两个资源发布这些约定：`solidedge://guide/workflows` 和 `solidedge://guide/conventions`：

- 长度单位为**米**，角度单位为**度**
- 参考平面采用**从 1 开始的索引**：1=Top (XY)，2=Right (YZ)，3=Front (XZ)
- 面、边、特征和组件采用**从 0 开始的索引**
- 每个结果都是字典；`{"error": ...}` 表示失败。COM 失败会携带 `hresult`。
- 实体需要闭合草图：`create_sketch → draw_* → close_sketch → create_extrude`

工具带有 MCP 注解（`read_only_hint`、`destructive_hint`）和标签（`part`、`assembly`、`draft`、`sheet_metal`、`query`、`export`、`app`、`document`、`sketch`、`diagnostics`），供客户端筛选工具清单。

## 架构

```
src/solidedge_mcp/
├── server.py          # FastMCP instance: instructions, registration
├── managers.py        # Global backend manager instances
├── prompts/           # Server instructions, guides, prompt templates
├── tools/             # MCP surface: one module per area, register() each
│   ├── _registry.py   #   register_tool/register_resource: COM thread + annotations
│   ├── features/      #   50 feature tools split by family
│   ├── resources.py   #   53 read-only solidedge:// resources
│   └── guide.py       #   solidedge://guide/* resources
└── backends/          # pywin32 COM automation
    ├── connection.py  # attach/start Solid Edge, liveness + reconnect
    ├── com_thread.py  # single STA worker thread all COM calls run on
    ├── errors.py      # com_error -> readable error dicts
    ├── documents.py   # create/open/save; tracks document switches
    ├── sketching.py   # 2D profiles
    ├── features/      # 3D features (mixin package)
    ├── assembly/      # assembly operations (mixin package)
    ├── query/         # interrogation (mixin package)
    ├── export/        # export, drafting, views (mixin package)
    └── constants.py   # Solid Edge enum values
```

每个工具和资源都会被调度到同一个 COM 工作线程（`CoInitializeEx` STA），因为 FastMCP 否则会在线程池中运行同步工具，而 COM 代理受线程单元限制。

## 开发

```bash
uv sync --all-extras
uv run pytest              # unit tests (mocked COM); integration tests deselected
uv run pytest -m integration   # needs a running, licensed Solid Edge
uv run pytest --cov        # coverage
uv run ruff check . && uv run ruff format --check .
uv run mypy src/
```

CI 会在 `windows-latest` 上对推送到 `master` 的提交及每个拉取请求运行 lint、格式检查、类型检查和单元测试。这是一个较弱的门禁：当被 gitignore 的类型库转储文件不存在时，COM 审计会跳过，而且 CI 运行器通常没有 Solid Edge，因此审计、`pytest -m integration` 和 `scripts/live_sweep.py` 只能在具备 Solid Edge 的机器上运行。发布标签前请运行这些检查。

### COM 一致性

单元测试使用能响应任意属性的对象模拟 COM，因此拼写错误的成员或错误的参数数量可能通过测试，只有在真实 Solid Edge 上才会失败。六项检查使用抓取的类型库弥补这一缺口，另外四项无需类型库：

```bash
uv run python scripts/audit_com_signatures.py --by-file
uv run python scripts/audit_com_signatures.py --filter backends/features/_holes.py
uv run python scripts/audit_com_receivers.py
uv run python scripts/audit_com_writes.py
uv run python scripts/audit_com_hasattr.py
uv run python scripts/audit_reported_writes.py
uv run python scripts/audit_com_enum_args.py
uv run python scripts/audit_dead_params.py
```

`tests/unit/test_constants_typelib.py` 会验证 `constants.py` 中的每个 COM 枚举值。`tests/unit/test_com_members.py` 会拒绝任何类型库中不存在的 COM 成员名。`tests/unit/test_com_receivers.py` 更进一步：它根据声明类型推断每个接收器，并在成员从不包含该成员的接口读取时失败；如果该成员名在别处确实存在，这种问题无法由名称检查发现。`tests/unit/test_com_writes.py` 检查相反方向：写入方法成员，或写入类型库标记为只读的属性。Solid Edge 会回答 `"Property 'Item.X' can not be set."`，而周围的 try/except 会把失效特征伪装成成功结果。转储文件缺失时这些检查都会跳过，因此全新克隆和 CI 仍能保持通过。

另外四项检查不需要类型库。`tests/unit/test_reported_writes.py` 会在 COM 写入被 suppress 吞掉、随后却报告已应用时失败；这正是代码库中大多数静默空操作的模式，从始终未变化的文本高度，到报告“未找到”的变量重命名。`tests/unit/test_com_hasattr.py` 会拒绝使用 `hasattr` 棢测 COM 代理能力的写法：该探针对不存在的成员和 getter 抛错的成员都会返回 False，这曾导致所有层级调用都将工程图文档拒绝为不支持，因为其图层位于 sheet 而不是 document。`tests/unit/test_manager_mro.py` 会在两个 mixin 为同一管理器定义同名方法时失败，因为其中一个方法将无法访问。

`tests/unit/test_dead_params.py` 会在工具或后端方法的参数已声明却从未读取时失败。下游无法发现此问题：Solid Edge 永远不会收到该值，因此没有任何内容可拒绝，调用最终会返回看似成功的结果。曾经有三个参数以这种方式发布：组件位置始终落在原点、零件清单位置由 Solid Edge 自行选择，以及旋转轴设置从未实际使用。真正无处使用的参数会用 `del <param>` 明确说明，审计因此会将其视为有意处理。

`scripts/scrape_typelibs.py` 从已安装的 Solid Edge 类型库重新生成 `reference/typelib_dump.json`（被 gitignore，约 20 MB）。`reference/typelib_summary.md` 是提交到仓库的摘要。`scripts/manual/` 保存手动运行的 COM 实验；它们不是测试。

## 许可证

MIT
