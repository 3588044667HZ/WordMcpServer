# WordMcpServer 工具能力与上下文评估

> 评估日期：2026-11-18
> 范围：`WordMcpServer/` 代码。评审时为 105 个 MCP 工具；实施后为 134 个，最新数据与落地记录见第 11 节。
> 目的：核验外部 agent 提出的 17 条改进建议，并评估工具数量对模型上下文的影响，给出渐进式披露方案。

---

## 1. 结论摘要

1. 外部建议的方向总体合理，但**约一半的“现状”描述不准确**：部分能力已经存在，只是没有按建议的形态提供（例如 `update_image` 已有缩放/裁剪/alt，`set_paragraph_shading` 已存在，`insert_caption` 已使用 SEQ 域，`find_replace_text` 已有 scope/occurrence）。
2. 当前 105 个工具的 `tools/list` 定义实测为 **44,426 字符 / 59,129 UTF-8 字节 / 约 16,300 tokens**（`cl100k_base`），平均约 155 tokens/工具。工具定义通常每轮请求都会进入上下文，这是持续性开销。
3. 如果按外部建议直接新增 15–17 个工具，预计增加到 **19–24k tokens**，对 64k 窗口占 30% 以上，对 131k 窗口接近 20%。因此**不建议继续按“一个操作一个工具”扩张**。
4. 建议优先采用**服务端分组 + 默认 core 工具集**，新增能力优先做成**复合工具**（插图+题注、范围格式化、文档地图、批量事务），而不是新增大量原子工具。工具数继续增长时，再引入 `tools_search + word_call` 路由器或 MCP 动态工具列表。

---

## 2. 上下文占用实测

### 2.1 测量结果

通过临时 .NET Framework harness 反射调用 `ToolRegistry.ToDefinitions()`，对当前 `bin\Debug\WordMcpServer.dll` 得到：

| 指标 | 数值 |
| --- | --- |
| 工具数量 | 105 |
| `tools/list` 定义 JSON 字符数 | 44,426 |
| UTF-8 字节数 | 59,129 |
| `cl100k_base` tokens | 16,332 |
| 平均 tokens/工具 | 约 155 |
| 平均字符/工具 | 约 423 |

说明：

- `cl100k` 只是基准 tokenizer；不同模型（DeepSeek、Claude、Qwen 等）对中文和 JSON 的切分不同，实际可能高于或低于该值，规划时应按 **16–20k** 预留。
- 工具定义不包含工具调用结果、system prompt、README 内容和文档正文。
- 大多数客户端会在每次请求中重新携带工具定义（即使有 prompt caching，也仍占用上下文窗口）。

### 2.2 Schema 最大的工具（Top 10）

| 工具 | 定义字符数 |
| --- | ---: |
| `set_paragraph_format` | 1,256 |
| `update_image` | 1,144 |
| `set_text_style` | 1,107 |
| `add_paragraph_runs` | 1,043 |
| `create_style` | 1,035 |
| `insert_image` | 1,032 |
| `set_page_setup` | 1,018 |
| `set_table_cell_style` | 966 |
| `modify_style` | 870 |
| `insert_cross_reference` | 810 |

这些 schema 里有大量枚举值和逐属性描述。压缩它们可节省约 20–30%，但无法解决工具数量增长的根本问题。

### 2.3 新增工具的边际成本估算

- 按当前平均复杂度：每新增 1 个工具约 **+155 tokens**。
- 复杂工具（`format_range`、`apply_batch`、`code_block`、`document_map`）预计每个 800–1,500 字符，约 **+300–550 tokens**。
- 新增 15 个工具：约 **+2.5k ~ +6k tokens**，总量约 **19–22k**。
- 新增 17 个工具且包含多个复杂 schema：约 **20–24k tokens**。

结论：**工具数量本身已经成为上下文预算问题**，且会降低模型选择正确工具的概率（105 个工具中已有多个名称/语义接近的工具）。

---

## 3. 对 17 条建议的逐条核验

判定口径：**属实** = 代码与描述一致；**部分属实** = 核心痛点存在，但部分能力已存在或描述过强；**不准确** = 所述现状与代码不符。

| # | 判定 | 核验结果 |
| --- | --- | --- |
| 1 | 基本属实 | `insert_image` 在目标段 `Range.Collapse(wdCollapseStart)` 后插图，确实落在段首（`WordService.cs:1204-1211`），且无 `after_paragraph`。但**不传 `paragraph_index` 时会新建独立段落追加到文末**（`WordService.cs:1198-1202`），“无法自成一段”只对指定目标段场景成立。 |
| 2 | 属实（有非文档化绕法） | `RequireString` 会 trim 并拒绝空串（`ToolArgumentValidator.cs:84-110`），`add_paragraph(text="")` 报 `INVALID_PARAMS`。但 `add_paragraph_runs(runs=[{"text":""}])` 可创建空段（`WordService.cs:1697-1718`），只是未文档化、不直观。 |
| 3 | 核心属实 | `find_text` 对全文所有匹配应用字体（`WordService.cs:493-499`、`4354-4377`），没有 occurrence 或字符偏移。`paragraph_index` 可整段格式化；`add_paragraph_runs` 可创建多 run 段落，但**不能对已有范围逐 token 着色**。 |
| 4 | 属实 | `ToolRegistry` 静态注册 105 个工具，无 `apply_batch` 或事务工具（`ToolRegistry.cs:47-193`）。每个写操作被 `WithUndoRecord` 包成一个撤销单元（`WordService.cs:3838-3841`、`3873`），没有跨操作原子性和共享撤销组。协议层虽有 JSON-RPC 数组批量（`McpProtocolProcessor.cs:57-71`），但非原子、不共享事务。 |
| 5 | 部分属实 | `add_paragraph`/`add_heading`/`insert_page_break` 已明确“插入到该段落之前”；`insert_image` 的 `paragraph_index` 语义未写明且实际是段首。没有 `after_text`/`before_text`/书签插入锚点。`list_images` 内嵌图使用集合索引（`WordService.cs:3147-3169`），无稳定名称/ID。 |
| 6 | 属实 | 无代码块高亮工具。 |
| 7 | 部分属实 | `set_paragraph_format` 无区间；但 `set_paragraph_shading` **已存在**（`ParagraphTools.cs:479-491`，仅单段），`set_list_format` **已支持 start/end 区间**（`ParagraphTools.cs:450-456`、`WordService.cs:5346`）。缺的是范围格式化/范围底纹，而不是全部缺失。 |
| 8 | 部分属实 | `update_image` 已有宽高、`scale_width_percent`/`scale_height_percent`、裁剪、alt、title（`InsertTools.cs:341-357`）；`list_images` 已返回 `alt_text`（`WordService.cs:3161-3169`）。缺少 `replace_image`、`fit_to_text_width`、内容哈希、来源路径（`ImageEntry` 字段见 `IWordService.cs:939-951`）。 |
| 9 | 属实 | 无 `get_document_map`/`get_paragraphs`，只有 `get_document_outline`（仅标题，`WordService.cs:344-392`）和 `get_document_text`（`WordService.cs:320-342`）。Word COM 对图片/OLE 在 `Range.Text` 中返回 `\x01`，代码未区分。 |
| 10 | 属实 | `DescribeParagraphDetail` 直接读取 `Range.Font.Name/Size`（`WordService.cs:5199-5235`，字体在 `5224-5226`）。混合 run 段落会得到 `font_name: ""`、`font_size: 9999999`，且 `ParagraphDetail` 没有 runs 摘要（字段见 `IWordService.cs:553-581`）。 |
| 11 | 部分属实 | `find_replace_text` 已有 `scope(document/selection/headers-footers)`、`occurrence`、`replace_all`（`SearchTools.cs:16-26`）；`find_text` 也有 scope（`SearchTools.cs:55-63`）。缺的是段落/范围 scope，以及 `set_text_style` 的 occurrence/范围（`ParagraphTools.cs:122-136`）。 |
| 12 | 部分属实 | `insert_caption` 已使用 Word 原生题注/SEQ 域（`WordService.cs:2824-2895`，README 第 100 行也说明 SEQ），交叉引用工具也已存在（`WordService.cs:2726-2821`），`update_fields` 可刷新编号（`DocumentTools.cs:290`）。缺的是“与图片绑定”和插入/删除后自动刷新域；编号机制本身不是缺口。 |
| 13 | 属实 | 无代码块/提示框/表头的 light/dark/print 主题预设。 |
| 14 | 部分属实 | 越界错误**已返回当前数量和允许范围**（例如 `WordService.cs:3998-3999`、`4135-4136`），不是只有模糊错误。缺的是“最近锚点”和 `dry_run`。 |
| 15 | 属实 | `ListDocuments` 的 `Path` 取 `doc.Path`（目录，`WordService.cs:75-83`），不是完整文件路径；`DocumentInfo` 有 `FullName`（`WordService.cs:4516`），但 `DocumentSummary` 未暴露（`IWordService.cs:27-35`）。 |
| 16 | 合理但未实测 | 无批量执行；`InsertImage` 未包 `WithScreenUpdating`（该方法仅用于表格、查找替换等 6 处：`WordService.cs:620/686/715/824/922/1879`），每次调用都同步封送到 Word 主线程。连续插图导致反复分页、耗时明显，需要实机测量后才能确认具体收益。 |
| 17 | 部分属实 | README、工具表、TEST_PROMPTS 已较完整（题注+交叉引用示例在 `TEST_PROMPTS.md:367-376`，撤销说明在 README 第 384–390 行）。但工具描述中确实没有“索引会随插入/删除漂移”的提示，也没有“插图+题注+居中”的组合示例。 |

### 3.1 容易被误判为“缺失”的现有能力

| 能力 | 位置 | 说明 |
| --- | --- | --- |
| 富文本段落 | `add_paragraph_runs` | 同一段落多 run，可分别设置字体/字号/颜色/粗斜体/下划线/高亮/上下标 |
| 段落底纹与边框 | `set_paragraph_shading` | 单段背景色、四周边框颜色/样式/宽度 |
| 列表区间 | `set_list_format` | 支持 `start_paragraph`/`end_paragraph` |
| 图片更新 | `update_image` | 宽高、缩放百分比、四向裁剪、alt、title |
| 图片来源/alt | `list_images` | 已返回 alt、尺寸、位置、所在段落；缺哈希和来源路径 |
| 题注自动编号 | `insert_caption` | 使用 Word 原生题注（SEQ 域） |
| 交叉引用 | `insert_cross_reference` | heading/bookmark/footnote/endnote/caption |
| 查找替换范围 | `find_replace_text` | document/selection/headers-footers + occurrence + replace_all |
| 查找范围 | `find_text` | document/selection/headers-footers |
| 越界错误 | 服务层 | 多数错误包含当前数量和允许范围 |
| 撤销分组 | `WithUndoRecord` | 每个 MCP 写操作是一个 Word 自定义撤销单元 |
| 备份/导出/表格/错误码 | `backup_document`、`export_to_pdf`、表格系列、`McpErrorCodes` | 已实现且质量可用 |

---

## 4. 现有工具清单的上下文成本

### 4.1 成本来源

1. **工具定义本身**：105 个工具约 16.3k tokens，每轮请求携带。
2. **工具输出**：`get_document_text` 有 `maxChars` 截断，但 211 段文档的全文、表格数据、图片列表仍可能很大。
3. **选择成本**：工具名称和描述相近会增加误选，例如 `update_image`/`update_hyperlink`、`set_text_style`/`apply_style`、`insert_note` 系列等。
4. **协议/客户端缓存**：客户端会缓存 `tools/list`；README 已说明工具数变化后需重启客户端（README 第 331、406 行）。这会影响动态披露方案的可控性。

### 4.2 一个重要的判断

**当前 105 个工具不是“刚好够用”，而是已经接近上下文和选择准确率的临界点。**
在新增能力前，应先决定“工具面”策略，而不是继续线性增加工具。

---

## 5. 渐进式披露方案对比

### 5.1 方案 A：服务端分组 + 配置过滤（推荐第一步）

在 `ToolRegistry` 中为每个工具增加元数据：

```text
name, group, layer(core/advanced), readOnly, schemaVersion
```

例如分组：`core`、`tables`、`academic`、`review`、`images`、`page-setup`、`styles`、`advanced`。
`mcp.config.json` 增加 `enabledGroups`，`tools/list` 只返回启用组。

| 维度 | 评价 |
| --- | --- |
| 上下文收益 | 默认 core 20–30 个工具，预计 3–5k tokens |
| 客户端兼容 | 最好：所有客户端都只是看到更少的工具 |
| 实现成本 | 低：静态注册表加过滤，不需要改协议 |
| 风险 | 改配置后需重连/重启客户端；隐藏工具需要文档说明 |
| 适用阶段 | 第一阶段，立即做 |

### 5.2 方案 B：客户端侧过滤

opencode 当前文档明确说明 MCP 工具会消耗上下文，并提供 `permissions` 隐藏/拒绝 `<server>_<tool>`；新版 Code Mode 还会按 server 聚合工具（需确认实际版本是否启用）。

| 维度 | 评价 |
| --- | --- |
| 上下文收益 | 取决于客户端；可隐藏低频工具 |
| 客户端兼容 | 仅特定客户端（opencode 等） |
| 实现成本 | 零服务端改动 |
| 风险 | 配置分散、不可移植；其他客户端仍看到全量工具 |
| 适用阶段 | 临时缓解/个人使用 |

### 5.3 方案 C：MCP 动态工具列表

MCP 规范支持 `notifications/tools/list_changed` 和 `tools/list` cursor 分页。服务端可以在运行中按场景启用/禁用工具，并通知客户端刷新。

| 维度 | 评价 |
| --- | --- |
| 上下文收益 | 理论最优，按需加载 |
| 客户端兼容 | 不确定：不同客户端对 `list_changed` 的刷新行为不一致 |
| 实现成本 | 中：需要动态注册表、通知、并发/会话级状态 |
| 风险 | 客户端缓存导致工具不可见；多会话状态复杂 |
| 适用阶段 | 第三阶段，确认目标客户端支持后再做 |

### 5.4 方案 D：核心工具 + 路由器（工具数继续增长时）

保留 20 个左右核心工具直接暴露，其余通过两个元工具访问：

- `word_tools_search(query)`：返回匹配工具的完整 name/description/inputSchema/examples
- `word_call(name, arguments)`：校验 name 后执行注册表中的工具

| 维度 | 评价 |
| --- | --- |
| 上下文收益 | 稳定在 4–6k tokens |
| 客户端兼容 | 好：所有客户端只需理解两个元工具 |
| 实现成本 | 中：搜索质量、schema 返回、权限/审计 |
| 风险 | 多一跳；丢失 `readOnlyHint` 等注解；模型可能不知道有哪些工具 |
| 适用阶段 | 工具数超过约 120 或上下文预算紧张时 |

### 5.5 方案 E：复合工具优先于原子工具

用少量复合工具覆盖高频工作流：

- `insert_figure`：图片 + 题注 + 对齐 + 尺寸 + 题注样式
- `format_range`：按段落/字符区间设置格式（可批量）
- `format_code_block`：等宽字体、底纹、边框、token 着色、keep_together
- `get_document_map`：段落摘要、样式、图片/公式/表格标志
- `apply_batch`：多操作、原子撤销、dry_run

5 个复合工具即可覆盖上一轮 P0/P1 的大部分价值，同时避免新增 15–17 个工具。

### 5.6 方案 F：压缩现有 schema

- 属性描述压到一句，枚举值只在必要处保留。
- 长示例、工作流说明移到 MCP server instructions 或 resources。
- 复用枚举/对象定义（`$defs` 或代码侧共享 schema 片段），避免每个工具重复长描述。
- 目标：在工具数不变的情况下降低 20–30% 定义体积。

### 5.7 方案对比总表

| 方案 | 上下文收益 | 兼容性 | 实现成本 | 推荐阶段 |
| --- | --- | --- | --- | --- |
| A 分组 + 配置过滤 | 高（core 3–5k） | 高 | 低 | 立即 |
| B 客户端 permissions | 中 | 仅部分客户端 | 零 | 临时 |
| C 动态 list_changed | 高 | 低/不确定 | 中 | 后期 |
| D 核心 + 路由器 | 很高（4–6k 稳定） | 高 | 中 | 工具 >120 时 |
| E 复合工具 | 中（抑制增长） | 高 | 中 | 与 A 同步 |
| F schema 压缩 | 中（20–30%） | 高 | 低 | 立即 |

---

## 6. 推荐路线

### 阶段 1：控制现有工具面（不改协议）

1. 给 `ToolRegistry` 的 105 个工具补 `group`/`layer`/`readOnly` 元数据。
2. 在 `McpSettings` 增加 `enabledGroups`，默认只启用 `core`（约 20–30 个高频工具）。
3. `tools/list` 按启用组过滤；`tools/call` 仍允许调用任何已注册工具（或按组拒绝，取决于安全策略）。
4. server instructions 中列出可用组及启用方式，避免模型“不知道有隐藏工具”。
5. 在 `tests/run_tests.ps1` 增加断言：工具数量、`tools/list` 字节数/估算 token 上限。

### 阶段 2：用复合工具补齐能力，而不是堆原子工具

优先实现：

1. `insert_figure`（对应建议 1、8 的高频部分）
2. `format_range`（对应建议 3、7、11）
3. `apply_batch`（对应建议 4；原子撤销 + dry_run）
4. `get_document_map` / `get_paragraphs`（对应建议 9、10；必须支持分页/摘要）
5. 空段落：允许 `add_paragraph(text="")` 或新增 `insert_empty_paragraph`（对应建议 2）
6. `format_code_block`（建议 6；可基于 `format_range` + 内置 tokenizer，不必单独做主题工具）

同时合并/下沉低频工具，保持工具总数不明显增长。

### 阶段 3：按需引入路由器或动态工具

满足任一条件时再考虑：

- 工具数 > 120；
- 默认 core 仍超过 8–10k tokens；
- 目标客户端确认支持 `list_changed` 且需要会话级工具切换。

优先选择 `tools_search + word_call`（跨客户端可靠），而不是依赖动态 `tools/list`。

---

## 7. 实现落点（供后续开发参考）

| 位置 | 改动 |
| --- | --- |
| `Mcp/Tools/ToolRegistry.cs` | 工具元数据、分组过滤、保留只读注解 |
| `Mcp/McpSettings.cs` | `enabledGroups` / 默认组配置 |
| `Mcp/Protocol/McpProtocolProcessor.cs` | 如需 `tools/list` 分页或 `list_changed` 通知，在此扩展 |
| `Services/WordService.cs` | 复合工具的服务层实现、`WithScreenUpdating`、`Repaginate`/输出分页 |
| `Mcp/Tools/*.cs` | 新复合工具的 schema 与参数校验，保持短描述 |
| `tests/run_tests.ps1` | 工具数量、分组可见性、token/字节预算回归 |
| `README.md` | 分组说明、默认 core 列表、如何启用高级组、索引漂移提示 |

### 7.1 复合工具的建议参数形态

```text
insert_figure(path, after_paragraph?, width?, height?, caption?, caption_style?, align?, alt_text?)
format_range(paragraph_index?, start?, end?, start_paragraph?, end_paragraph?, props...)
apply_batch(ops[], atomic=true, dry_run=false)
get_document_map(start?, end?, max_items?, include_text=true, include_format=true)
format_code_block(start_paragraph, end_paragraph, language, theme?, keep_together=true)
```

注意：

- `apply_batch` 的 `ops` 如果做成通用对象数组，schema 会很大；建议只支持少量固定 op 类型，或放在独立资源文档中说明。
- `get_document_map` 必须限制返回量；200+ 段文档的全量 map 可能比工具定义更占上下文。
- `format_code_block` 的主题不要单独做工具，作为参数即可，避免工具数继续膨胀。

---

## 8. 验证方法与回归建议

### 8.1 本次测量方法

1. 引用 `WordMcpServer\bin\Debug\WordMcpServer.dll` 和 `Newtonsoft.Json.dll`。
2. 用 stub `IWordService`（`RealProxy`）构造 `ToolRegistry`。
3. 调用 `ToDefinitions()`，序列化为 JSON。
4. 统计字符数、UTF-8 字节数，并用 `tiktoken` 的 `cl100k_base` 编码统计 tokens。

该测量不启动 Word、不依赖文档，可在构建产物上重复执行。

### 8.2 建议加入的回归断言

- `tools/list` 工具总数与预期一致。
- 默认 core 组工具数量在预算内（例如 <= 30）。
- `tools/list` JSON 字节数低于阈值（例如 60KB）或估算 tokens 低于阈值（例如 12k）。
- 新增工具必须有 `group` 和 `readOnly` 元数据。
- 复合工具的参数 schema 不超过约定字符数（例如 1,500 字符）。

---

## 9. 相关文件索引

| 主题 | 文件/位置 |
| --- | --- |
| 工具注册与定义 | `WordMcpServer/Mcp/Tools/ToolRegistry.cs:47-193` |
| 撤销记录 | `WordMcpServer/Services/WordService.cs:3838-3841`、`3873` |
| 插入图片 | `WordMcpServer/Services/WordService.cs:1168-1294` |
| 空文本校验 | `WordMcpServer/Mcp/Tools/ToolArgumentValidator.cs:84-110` |
| 富文本段落 | `WordMcpServer/Services/WordService.cs:1687-1727` |
| 文本样式匹配 | `WordMcpServer/Services/WordService.cs:4354-4377` |
| 图片列表/更新 | `WordMcpServer/Services/WordService.cs:3140-3287`、`Mcp/Tools/InsertTools.cs:341-357` |
| 段落详情回读 | `WordMcpServer/Services/WordService.cs:5199-5235` |
| 题注/交叉引用 | `WordMcpServer/Services/WordService.cs:2726-2895` |
| 查找替换 | `WordMcpServer/Mcp/Tools/SearchTools.cs:16-26` |
| 文档列表 | `WordMcpServer/Services/WordService.cs:75-83`、`IWordService.cs:27-35` |
| 协议批量 | `WordMcpServer/Mcp/Protocol/McpProtocolProcessor.cs:57-71` |
| 测试与示例 | `TEST_PROMPTS.md:367-376`、`README.md:384-390` |
| opencode MCP 配置 | `opencode.json`（`mcp.word`，端口 5101） |

---

## 10. 最终建议（一句话版）

**先不要新增 15–17 个原子工具；先把 105 个工具分组并默认只暴露 core，再用 5 个左右复合工具补齐“插图+题注、范围格式化、批量事务、文档地图、代码块”能力。**
当工具数超过约 120 或默认 core 仍超预算时，再引入 `tools_search + word_call` 路由器或动态工具列表。

---

## 11. 实施记录（2026-11-18）

已完成：

| 能力 | 实现 |
| --- | --- |
| 工具分组过滤 | `ToolRegistry` 增加 `ToolGroupMap` / `CoreToolNames` / `VisibleCount`；`McpSettings.EnabledToolGroups` 控制 `tools/list`；`tools/call` 仍可调用全部已注册工具 |
| 默认 core | 新生成的 `mcp.config.json` 默认 `["core"]`；旧配置缺少字段时回退 `all`，保持兼容 |
| 空段落 | `add_paragraph(text="")` 现在允许创建空段落 |
| 图文题注 | 新增 `insert_figure`（图片单独成段 + 可选题注/样式/对齐/宽高/alt） |
| 范围格式化 | 新增 `format_range`（单段偏移、多段范围、ranges 批量区间） |
| 结构化读取 | 新增 `get_document_map` / `get_paragraphs`（分页/摘要/图片/OLE/公式/域标志） |
| 代码块 | 新增 `format_code_block`（等宽字体/底纹/边框/keep_together + 基础 token 着色） |
| 批量事务 | 新增 `apply_batch`（共享 Word 自定义撤销组、失败回滚、dry_run） |
| 公式 | 新增 `insert_equation` / `list_equations` / `get_equation` / `convert_equation`（OMaths.Add + BuildUp；OMML 读取；linear/literal/math/normal 转换） |
| 区间/XML | 新增 `replace_range`（字符区间替换、保留格式、ranges 批量、bookmark 定位）与 `insert_xml`（Word 2003 WordML） |
| 大结果分页 | `get_document_map` 默认 60 段/80 字符，返回 `next_start`/`hint`，支持继续读取 |
| 格式读数 | `get_paragraph` 修正混合格式（null 而非 9999999/""）、增加 `font_mixed` / `has_equation` / `math_justification` / `bookmarks`；`include_runs` 解析 WordOpenXML run 摘要 |
| 大纲与路径 | `get_document_outline` 支持“正文样式+手工编号”降级识别（source=manual/fallback_used）；`path` 改为完整文件路径，新增 `directory` |
| 页面自检 | 新增 `capture_page_image`（Range.EnhMetaFileBits → PNG/JPEG/EMF，用于版式自检） |
| 排版布局 | 新增 `get_page_layout` / `detect_blanks` / `compact_layout` / `move_range` / `batch_resize_images` / `anchor_paragraph`；页面坐标/剩余高度、空白页检测、移动块、批量缩图、稳定锚点 |
| 交互工具 | 新增 `find_highlighted_text` / `get_active_context` / `select_range` / `preview_edits`；颜色查找、当前上下文、选区滚动、修改预览 |
| 引用跳转 | 新增 `list_reference_targets` / `insert_reference_link` / `goto_reference`；目标清单、内部超链接/REF 域、书签/标题/题注跳转 |
| 渐进式发现 | 新增 `tools_search` / `tools_describe` / `tools_call`；默认 progressive 只暴露 18 个工具，其余按需发现执行 |

最新实测（构建后 `bin\Debug`）：

| 指标 | 数值 |
| --- | ---: |
| 注册工具总数 | 134 |
| 全量 `tools/list` | 65,795 字符 / 87,980 字节 / 24,329 tokens |
| core `tools/list` | 34,204 字符 / 46,140 字节 / 12,911 tokens |
| core 工具数 | 54 |
| progressive `tools/list` | 13,166 字符 / 17,618 字节 / 4,855 tokens |
| progressive 工具数 | 18 |

待办：

- WPS 插件生态调研见 `WPS_ECOSYSTEM_RESEARCH.md`（基于 WPS 官方 npm 包与类型声明；官方文档站为 SPA，部分事实待实机复核）。
- 新增排版、交互、引用与渐进式发现工具已通过编译和 Word 实例直连验证；E2E 全量回归 **398/398 通过**（full 134 / core 54 / progressive 18）。
- `apply_batch` 的回滚语义已在 E2E 中验证：先成功写入一段、第二个操作失败时，整个自定义撤销记录被回滚。
