# WPS Office 插件生态调研

> 调研日期：2026-11-18  
> 目标：判断本项目（Word VSTO + 本地 MCP HTTP 服务器）迁移/扩展到 WPS 的可行路径。  
> 说明：WPS 开放平台文档站是 SPA（需浏览器执行 JavaScript），部分页面无法直接抓取正文。本文优先采用 WPS 官方 npm 包、官方 TypeScript 声明文件和 `wpsjs` 工具链内容；无法确认的事实标注“待验证”。
>
> 核验方式：2026-11-18 使用 `F:\selsnap` 的有头 Chrome（session `wps2`）打开 WPS 官方文档站，逐页核验 VSTO/VBA/发布/平台范围与 API 树；调研完成后已关闭该浏览器 session。selsnap MCP 服务仍运行在 `127.0.0.1:8765`。

---

## 1. 结论摘要

1. **WPS 官方主推的桌面扩展形态是“WPS 加载项”（JS 加载项）**，工具链为 `wpsjs`，支持原生/Vue/React，支持 `debug`、`build`、`publish`。官方加载项概述只明确 **Windows/Linux** 适配；`wpsjs` 版本说明提到 Mac/鸿蒙适配，但运行时支持仍需在目标版本验证（见 2.3）。
2. **WPS JS API 与 Word COM 对象模型高度相似**。官方 TypeScript 声明 `wps-jsapi-declare` 中包含 `Wps.Application`、`Documents`、`Document`、`Range`、`Paragraphs`、`Styles`、`Tables`、`Fields`、`Bookmarks`、`InlineShapes`、`Shapes`、`UndoRecord`、`ScreenUpdating`、`OMaths`、`InsertCaption`、`InsertCrossReference`、`ExportAsFixedFormat`、`SaveAs2` 等接口，说明“把 Word 工具服务层替换为 WPS 适配器”在 API 形态上是可行的。
3. **现有 VSTO 插件不能假定可直接在 WPS 中运行**。VSTO 绑定 Microsoft Word 进程与 `Microsoft.Office.Tools.*` 宿主；WPS 是独立进程和独立 JS 运行时。未找到官方 VSTO 兼容文档，需实机/向金山确认。不要把“WPS 支持 COM/VBA”直接等同于“WPS 能加载 VSTO”。
4. **推荐架构：保留 MCP 工具层与 JSON Schema，新增 WPS 适配层**。两条候选路线：
   - **C# MCP 服务 + WPS COM/自动化适配器**（如果目标 WPS 版本的 COM ProgID 与 Word 对象模型足够兼容）；
   - **Node/TypeScript MCP 服务 + WPS JS 加载项 + 本地 RPC 桥**（官方工具链最完整，跨平台更好，但需要重写服务层）。
5. **WPS JS 加载项本身不适合直接监听 HTTP 端口**。`wpsjs-rpc-sdk` 的方向是“外部网页/本地服务调用 WPS 加载项函数”，提供本地 HTTP/HTTPS 服务（默认 58890/58891）、静默启动、多进程/多用户和 WebSocket 回退。MCP 服务器应作为外部桥接进程，而不是假设加载项内可以跑 Kestrel/Node HTTP server。
6. **生态与分发**：`wpsjs publish` 生成 `publish.html` 部署页，支持在线/离线模式（离线为 `.7z`），`build --exe` 可在 Windows 打包为 exe；加载项管理支持安装/卸载/更新。是否可上架 WPS 官方应用市场、企业签名与审核要求，需在 WPS 开放平台确认（待验证）。

---

## 2. 官方支持的插件形态

### 2.1 WPS 加载项（JS 加载项）

官方工具链 `wpsjs` 的 README 说明：

- 快速创建 WPS 加载项项目，可指定文字/演示/电子表格，UI 框架支持原生/Vue/React；
- `wpsjs debug` 自动启动 WPS 客户端调试加载项；
- `wpsjs build` 构建，`wpsjs build --exe` 在 Windows 打包为 exe 便于分发；
- `wpsjs publish` 生成加载项部署页面，可在页面中安装/卸载/更新加载项；
- 版本说明中提到 Mac、Linux、PC 鸿蒙适配；但官方加载项概述正文只明确 Windows/Linux，macOS/鸿蒙运行时支持待验证。

加载项入口与生命周期（来自 `wpsjs` 模板 `packages/@wps-jsapi/wps/js/ribbon.js`）：

```js
function OnAddinLoad(ribbonUI) {
    window.Application.ribbonUI = ribbonUI
    window.Application.Enum = WPS_Enum
    ...
    return true
}

function OnAction(control) {
    const doc = window.Application.ActiveDocument
    ...
}
```

模板还展示了：

- `window.Application.ActiveDocument`
- `window.Application.Documents.Add()`
- `window.Application.Documents.OpenFromUrl(filePath)`
- `window.Application.PluginStorage`
- `window.Application.ShowDialog(...)`
- `window.Application.CreateTaskPane(...)`
- `window.Application.ApiEvent.AddApiEventListener('DocumentNew', ...)`
- `window.Application.OAAssist.WebNotify(...)`

这说明 WPS JS 加载项有完整的 Application/Document 对象、Ribbon 回调、对话框、任务窗格、事件和与业务系统通信能力。

来源：

- `wpsjs` npm：<https://www.npmjs.com/package/wpsjs>
- WPS 开放平台（加载项文档入口）：<https://open.wps.cn/docs/client/wpsLoad>
- WPS 开放平台首页：<https://open.wps.cn/>

### 2.2 COM / VBA / VSTO（2026-11-18 官方文档核验）

使用 selsnap 有头 Chrome 打开 WPS 官方文档站（`qn.cache.wpscdn.cn/encs/doc/office_v19`）并在站内搜索框核验：

- **VSTO：官方文档未找到直接支持说明**。搜索 `VSTO` 只命中枚举 `msoIodGroupVSTOR35Mgd` / `msoIodGroupVSTOR40Mgd`（Office ODF 加载组常量），不是 VSTO 插件支持说明。
- **VBA：部分版本存在，但不是唯一开发环境**。官方文档明确：“对于部分 VBA 和 WPS 宏编辑器共存的 WPS 版本，默认的开发环境是 VBA，您可以通过点击‘开发工具’选项卡的‘切换到 JS 环境’来切换当前的开发环境”。
- **WPS 宏编辑器使用 JavaScript 语法**。原文：“是一个为二次开发者设计的编写和编辑 JavaScript 代码调用或是扩展 WPS 功能的程序”“用 JS 的语法，把想要执行的动作编写成宏”。
- **COM/COMAddIns：站内搜索 `COM` 返回 0 条，但 API 树中存在 `Application.COMAddIns` 属性**。该搜索框只索引部分 API/枚举名称，因此不能据此断言不支持 COM；`COMAddIns` 只说明对象模型暴露了 COM 加载项集合，是否真正支持 VSTO/COM 加载流程仍需在目标 WPS 版本上实测（待验证）。
- VSTO 插件的运行依赖 Microsoft Word 进程中的 VSTO Runtime、`Microsoft.Office.Tools.Word` 宿主项和 Office PIA。WPS 的 JS 加载项是另一套运行时，**不能推断 VSTO 可直接复用**。

结论：**不要直接复用现有 VSTO 宿主/注册方式**。可以复用业务逻辑和工具 schema，但宿主适配层必须重写或实测。

来源：
- WPS 官方文档搜索页：<https://qn.cache.wpscdn.cn/encs/doc/office_v19/webhelpcontents.htm>
- WPS 宏编辑器概述：<https://qn.cache.wpscdn.cn/encs/doc/office_v19/topics/WPS%20%E9%9B%86%E6%88%90%E6%A8%A1%E5%BC%8F/WPS%E5%AE%8F%E7%BC%96%E8%BE%91%E5%99%A8%E5%BC%80%E5%8F%91/%E5%AE%8F%E7%BC%96%E8%BE%91%E5%99%A8%E6%A6%82%E8%BF%B0.html>
- 切换宏编辑器开发环境：<https://qn.cache.wpscdn.cn/encs/doc/office_v19/topics/WPS%20%E9%9B%86%E6%88%90%E6%A8%A1%E5%BC%8F/WPS%E5%AE%8F%E7%BC%96%E8%BE%91%E5%99%A8%E5%BC%80%E5%8F%91/%E5%88%87%E6%8D%A2%E5%AE%8F%E7%BC%96%E8%BE%91%E5%99%A8%E5%BC%80%E5%8F%91%E7%8E%AF%E5%A2%83.html>
- `MsoIodGroup` 枚举：<https://qn.cache.wpscdn.cn/encs/doc/office_v19/topics/WPS%20%E5%9F%BA%E7%A1%80%E6%8E%A5%E5%8F%A3/%E8%A1%A8%E6%A0%BC%20API%20%E5%8F%82%E8%80%83/%E6%9E%9A%E4%B8%BE/MsoIodGroup.html>
- `Application.COMAddIns` 属性：<https://qn.cache.wpscdn.cn/encs/doc/office_v19/apiObjectTemplate.htm?page=topics/WPS%20%E5%9F%BA%E7%A1%80%E6%8E%A5%E5%8F%A3/%E6%96%87%E5%AD%97%20API%20%E5%8F%82%E8%80%83/Application/Application%20.htm#Application.COMAddIns>

### 2.3 发布与部署（官方文档核验）

- **两种部署模式**：`jsplugins.xml` 模式和 `publish.xml` 模式。官方原文：“目前我们提供两种部署方式，jsplugins.xml 模式和 publish.xml 模式，两种都不需要用户去手动配置什么。只需要本地安装好相应版本的 WPS 就行。”
- **在线/离线发布**：
  - 在线模式：请求 `地址/ribbon.xml` 和 `地址/index.html`；
  - 离线模式：校验地址是否可访问压缩包；
  - 通过 `wpsjs publish` 生成 `publish.xml`（Windows 在 `%appdata%/kingsoft/wps/jsaddons`，Linux 在 `~/.local/share/Kingsoft/wps/jsaddons`）。
- **oem.ini 配置项**：`[Support] JsApiPlugin = true`、`[Server] JSPluginsServer = http://***/jsplugins.xml`。
- **个人版限制**：WPS 个人版从 `12.1.0.16910` 开始限制通过修改 `oem.ini` 加载加载项；原有 `jsplugins.xml` 部署方式在个人版不再支持，需要使用 `wpsjs publish` 重新发布。开发者模式需升级 `wpsjs`。
- **平台范围**：官方概述只明确“已针对 Windows/Linux 操作系统进行适配”。`wpsjs` 版本说明提到 Mac/鸿蒙适配，但本次未在官方文档正文找到 macOS/鸿蒙运行时支持说明（待验证）。
- **发布分支版本**：官方开发说明提到 publish 支持 Win 企业版 20200425 分支之后、Linux 企业版 20200530 分支之后；jsplugins 支持 Win 2019/2020、Linux 2019/2020 年 3 月之后版本。
- **企业分发/上架/签名**：官方文档只写“个人用户可以在 WPS 官网下载最新安装包；企业用户请联系贵公司的 WPS 项目负责人”，未找到应用市场、代码签名或审核规范（待验证）。
- 概述页目录中的“WPS 加载项发布说明”直链当前返回 404；发布内容以“WPS 加载项开发说明 → 发布部署”章节为准。

来源：
- WPS 加载项开发说明（含发布部署）：<https://qn.cache.wpscdn.cn/encs/doc/office_v19/topics/WPS%20%E9%9B%86%E6%88%90%E6%A8%A1%E5%BC%8F/WPS%20%E5%8A%A0%E8%BD%BD%E9%A1%B9%E5%BC%80%E5%8F%91/WPS%20%E5%8A%A0%E8%BD%BD%E9%A1%B9%E5%BC%80%E5%8F%91%E8%AF%B4%E6%98%8E.html>
- WPS 加载项可用性：<https://qn.cache.wpscdn.cn/encs/doc/office_v19/topics/WPS%20%E5%9F%BA%E7%A1%80%E6%8E%A5%E5%8F%A3/%E5%8A%A0%E8%BD%BD%E9%A1%B9%20API%20%E5%8F%82%E8%80%83/WPS%20%E5%8A%A0%E8%BD%BD%E9%A1%B9%E5%8F%AF%E7%94%A8%E6%80%A7.html>
- WPS 加载项概述（个人版限制）：<https://qn.cache.wpscdn.cn/encs/doc/office_v19/topics/WPS%20%E9%9B%86%E6%88%90%E6%A8%A1%E5%BC%8F/WPS%20%E5%8A%A0%E8%BD%BD%E9%A1%B9%E5%BC%80%E5%8F%91/%E5%8A%A0%E8%BD%BD%E9%A1%B9%E6%A6%82%E8%BF%B0.html>

---

## 3. WPS JS API 能力（来自官方类型声明）

`wps-jsapi-declare` 是 WPS 官方 npm 包（版本 2.2.0），其 `lib.wps.d.ts` 提供 `declare namespace Wps` 的完整声明。

2026-11-18 用 selsnap 有头 Chrome 打开官方文档 API 树（`webhelpcontents.htm`）核验：Application 对象下存在 `ActiveDocument`、`Documents`、`Selection`、`ScreenUpdating`、`UndoRecord`、`COMAddIns` 等成员；对象列表包含 `Document`、`Range`、`Paragraphs`、`InlineShapes`、`Shapes`、`Fields`、`Bookmarks`、`Styles`、`Tables`、`TablesOfContents` 等。说明官方文档与类型声明在“对象模型相似度”上相互印证（仍不等于逐项运行时行为一致）。

来源：<https://qn.cache.wpscdn.cn/encs/doc/office_v19/webhelpcontents.htm>

关键接口与能力：

| Word COM 能力 | WPS JS API 声明 | 结论 |
| --- | --- | --- |
| `Application.ActiveDocument` | `readonly ActiveDocument: Document` | 支持 |
| `Application.Documents` | `readonly Documents: Documents` | 支持 |
| `Application.Selection` | `readonly Selection: Selection` | 支持 |
| `Application.ScreenUpdating` | `ScreenUpdating: boolean` | 支持 |
| `Application.UndoRecord` | `readonly UndoRecord: UndoRecord` | 支持 |
| 自定义撤销记录 | `StartCustomRecord(Name?)` / `EndCustomRecord()` / `IsRecordingCustomRecord` | 支持 |
| `Document.Content` / `Range` | `readonly Content: Range`、`Range(Start?, End?)` | 支持 |
| `Document.Paragraphs` | `readonly Paragraphs: Paragraphs` | 支持 |
| `Document.Styles` | `readonly Styles: Styles` | 支持 |
| `Document.Tables` | `readonly Tables: Tables` | 支持 |
| `Document.Fields` / `FormFields` | `readonly Fields: Fields` | 支持 |
| `Document.Bookmarks` | `readonly Bookmarks: Bookmarks` | 支持 |
| `Document.InlineShapes` / `Shapes` | `readonly InlineShapes: InlineShapes`、`Shapes` | 支持 |
| `Document.TablesOfContents` | `readonly TablesOfContents: TablesOfContents` | 支持 |
| `Document.ExportAsFixedFormat` | 声明存在 | 支持 PDF 导出 |
| `Document.SaveAs2` | 声明存在 | 支持另存为 |
| `Range.InsertParagraphAfter` | 声明存在 | 支持段落操作 |
| `Range.InsertCaption` | 声明存在 | 支持题注（SEQ 域） |
| `Range.InsertCrossReference` | 声明存在 | 支持交叉引用 |
| `Range.OMaths` | 声明存在 | 支持公式对象 |
| `Range.Find` | 声明存在 | 支持查找 |
| `Range.Borders` / `Shading` / `ListFormat` | 声明存在 | 支持边框/底纹/列表 |
| `InlineShapes.AddPicture` | 声明存在 | 支持内嵌图片 |
| `Shapes.AddPicture` / `Anchor` / `WrapFormat` | 声明存在 | 支持浮动图片 |
| `Paragraph` / `ParagraphFormat` | 声明存在 | 支持段落格式 |

来源：`wps-jsapi-declare` npm：<https://www.npmjs.com/package/wps-jsapi-declare>

注意：

- 以上是**类型声明层面的能力**，不等于所有 WPS 版本、所有平台运行时行为完全一致；
- 实际迁移前应做 API 冒烟测试：打开文档、添加段落、插入图片+题注、字符范围着色、表格、查找替换、撤销、导出 PDF、读取文档地图；
- 建议锁定目标 WPS 版本，并对照 `wps-jsapi-declare` 版本。

### 3.1 对现有 111 个工具的迁移映射（初判）

| 现有工具/能力 | WPS 对应 API（声明/文档） | 初判 |
| --- | --- | --- |
| `insert_figure` | `InlineShapes.AddPicture` + `Range.InsertCaption` | 可直接映射，需实测题注段落定位 |
| `format_range` | `Range.Font` / `ParagraphFormat` | 可直接映射，字符偏移需适配 |
| `format_code_block` | `Range.Font` / `Shading` / `Borders` | 可直接映射，tokenizer 仍用现有逻辑 |
| `get_document_map` | `Document.Paragraphs` / `Range.InlineShapes` / `Fields` / `OMaths` | 可直接映射，注意枚举/类型差异 |
| `apply_batch` | `Application.UndoRecord.StartCustomRecord/EndCustomRecord` | 可映射，回滚行为需逐版本实测 |
| 段落/文本工具 | `Paragraphs`、`Range.InsertParagraphAfter`、`Range.Text` | 可直接映射 |
| 表格系列 | `Document.Tables`、`Table.Rows/Cells` | 可直接映射 |
| 查找替换 | `Range.Find` | 可直接映射，参数枚举需对照 |
| 题注/交叉引用/域 | `Range.InsertCaption`、`InsertCrossReference`、`Fields` | 可映射，SEQ/域更新行为需实测 |
| 图片更新/删除 | `InlineShape` / `Shape` 属性 | 可映射，缩放/裁剪属性需对照 |
| 导出 PDF | `Document.ExportAsFixedFormat` | 可直接映射 |
| 撤销 | `UndoRecord` | 可映射，自定义记录行为需实测 |
| VSTO 宿主/注册 | 未找到官方 VSTO 支持 | **不可直接复用**，需重写宿主适配层 |
| COM 加载 | `Application.COMAddIns` 存在，但加载流程未证实 | **待验证** |

> 结论：工具语义层大部分可以保留；真正的工作量在“WPS 适配层 + 运行时差异 + 发布部署”，而不是重写 111 个工具的 schema。

---

## 4. WPS 加载项与外部进程通信

`wpsjs-rpc-sdk`（官方 npm，版本 1.1.31）说明：

- 用于 WPS JS 加载项的 Web 前端页面编写；
- 支持单进程、多进程（`WpsClient`）、多用户（目前仅 Windows）模式；
- `WpsInvoke.InvokeAsHttp` / `InvokeAsHttps`：以 HTTP/HTTPS 启动 WPS，并调用加载项中的函数；
- `WpsInvoke.RegWebNotify`：注册前端页面接收 WPS 消息；
- `WpsClient.StartWpsInSilentMode`：静默启动；
- 加载项本地服务默认端口：HTTP `58890`，HTTPS `58891`；
- 1.1.31 版本增加 WebSocket 通讯，在 HTTP 多次请求失败时回退，避免浏览器安全拦截。

这对 MCP 架构的含义：

1. **MCP 服务器可以作为“外部桥接进程”**，通过本地 RPC/HTTP 调用 WPS 加载项暴露的函数；
2. **不要在 WPS 加载项里假设可以启动 Kestrel/Node HTTP server**；更稳妥的是“MCP 服务器进程 + WPS 加载项函数服务”；
3. 需要处理本地服务端口、浏览器安全提示、静默启动、多进程/多用户会话映射；
4. 若用 Node/TypeScript 实现 MCP 服务器，可直接参考 `wpsjs-rpc-sdk` 的调用方式；若用 C#，需要实现对应的本地 HTTP/WebSocket 协议或封装一个 Node 桥。

来源：`wpsjs-rpc-sdk` npm：<https://www.npmjs.com/package/wpsjs-rpc-sdk>

---

## 5. 分发与部署生态

`wpsjs publish` 的行为（来自 `wpsjs` 包源码 `src/lib/publish.js`）：

- 支持在线模式（部署 URL + `ribbon.xml`）和离线模式（`.7z` 包）；
- 生成 `publish.html`，其中包含加载项列表和安装/卸载/更新逻辑；
- 离线模式要求服务器地址以 `/` 结尾，加载项文件为 `<name>.7z`；
- 在线模式检查 `<url>/ribbon.xml`；
- 支持多用户模式标记；
- `build --exe` 可在 Windows 打包为 exe。

> 命名差异：`wpsjs` 源码中的部署页是 `publish.html`；官方开发说明称 publish 模式会在 `jsaddons` 目录写入 `publish.xml`。两者可能是“部署页 + 客户端注册文件”的关系，具体以目标 `wpsjs`/WPS 版本实测为准。

`wpsjs` README 还说明：

- `wpsjs debug` 自动启动 WPS 客户端；
- 加载项管理页面可查看当前环境的加载项并安装/卸载/更新；
- 版本说明提到 Mac、Linux、PC 鸿蒙适配；官方加载项概述只明确 Windows/Linux，跨平台运行时支持待验证。

未确认项（待验证）：

- 是否可上架 WPS 官方应用市场/插件市场；
- 企业统一下发、签名、审核、权限与安全策略；
- 离线包的更新机制和灰度发布能力；
- 加载项访问本地文件、网络、进程的权限边界。

---

## 6. 迁移架构建议

### 6.1 推荐原则

**保留 MCP 协议层、工具 schema、错误码和大部分业务语义；只替换文档操作适配层。**

现有项目的分层：

```text
MCP HTTP / JSON-RPC
  -> ToolRegistry / Tools（schema + 参数校验）
  -> IWordService（文档操作契约）
  -> WordService（Word COM）
```

迁移到 WPS 时建议：

```text
MCP HTTP / JSON-RPC
  -> ToolRegistry / Tools（尽量复用 schema）
  -> IWpsWordService（新契约，或复用 IWordService）
  -> WpsJsRpcAdapter / WpsComAdapter
  -> WPS 加载项函数 / WPS COM
```

### 6.2 路线 A：C# MCP + WPS COM 适配器

适用条件：

- 目标 WPS 版本提供稳定的 COM 自动化接口；
- 对象模型与 Word 足够接近（Range、Paragraphs、InlineShapes、Fields、Bookmarks、UndoRecord、ScreenUpdating）；
- 能接受 Windows-only。

优点：

- 最大化复用现有 C# 服务层、DTO、错误码、线程封送和 MCP 服务器；
- 迁移成本最低。

风险：

- WPS COM ProgID/类型库/对象模型差异；
- VSTO 宿主不可复用，需改为普通 COM 加载项或外部进程；
- 官方 API 树存在 `Application.COMAddIns`，但**未找到 COM 加载流程的官方说明**，不能据此直接排期；
- 需要实机验证 `UndoRecord`、`InlineShapes.AddPicture`、`InsertCaption`、`ExportAsFixedFormat` 等行为。

### 6.3 路线 B：Node/TypeScript MCP + WPS JS 加载项

适用条件：

- 希望覆盖 Windows/Linux（官方文档当前明确的范围）；macOS/鸿蒙是否可用需在目标版本验证；
- 接受重写服务层；
- 能接受“MCP 服务器 + WPS 加载项”的双进程架构。

优点：

- 使用 WPS 官方工具链（`wpsjs`、`wps-jsapi-declare`、`wpsjs-rpc-sdk`）；
- JS API 与 Word 对象模型相似，工具语义可映射；
- 分发（在线/离线/publish.html/exe）有官方路径。

风险：

- 需要实现本地 RPC/HTTP 桥，处理端口、静默启动、多进程/多用户和安全提示；
- 工具 schema/错误码/线程模型需要重新实现；
- 跨平台 API 差异需要逐项测试。

### 6.4 路线 C：WPS 加载项仅做 UI，MCP 仍为本地服务

适合：

- 保留现有 MCP 客户端体验；
- WPS 加载项只提供菜单/任务窗格和状态展示；
- 文档操作仍通过本地 MCP 服务调用 WPS 适配层。

这实际上是路线 A/B 的 UI 补充，不是独立迁移方案。

### 6.5 分阶段落地

1. **Spike（1–2 天）**：在目标 WPS 版本上验证 8 个核心操作：打开文档、读段落、加段落、插图片、加题注、范围着色、撤销、导出 PDF。
2. **契约冻结**：把 20–30 个 core 工具的参数/返回抽成与语言无关的 JSON Schema/TS 类型，确保 C# 与 TS 两端一致。
3. **适配器实现**：优先实现 core 工具；保持 `tools/list` 分组（core/all）策略，控制上下文。
4. **回归测试**：复用现有 MCP JSON-RPC 测试脚本，只替换后端适配器；为 WPS 增加平台/版本矩阵。
5. **分发**：`wpsjs publish` 在线/离线部署，评估企业签名与统一下发。

---

## 7. 风险与待验证问题

| 风险/问题 | 影响 | 建议 |
| --- | --- | --- |
| VSTO 不能直接运行在 WPS | 不能复用现有宿主/注册方式 | 先做 WPS 加载项 spike，不要假设兼容 |
| WPS JS API 与 Word COM 行为差异 | 部分工具需要重写或降级 | 按 core 工具逐项冒烟测试 |
| 本地 RPC 端口/安全提示 | 首次调用可能弹窗或被拦截 | 评估静默启动、WebSocket 回退、企业策略 |
| 多进程/多用户会话映射 | AI 操作可能落到错误文档 | 明确 session 与 WPS 客户端映射 |
| WPS 版本/平台差异 | 官方文档明确 Windows/Linux；Mac/鸿蒙待验证 | 建立版本矩阵和降级策略 |
| 离线包/签名/审核 | 企业分发受阻 | 在 WPS 开放平台确认上架与签名要求 |
| 文档保真度 | OOXML/域/题注/公式行为差异 | 用真实论文/报告做回归 |
| 许可证与分发条款 | 商业使用风险 | 阅读 WPS 开放平台与加载项分发协议 |

---

## 8. WPS Linux 端技术栈（补充核验）

**官方明确的部分：**

- WPS Office for Linux 以 **deb / rpm** 安装包分发，当前官网提供 x64；ARM 等架构指向 WPS 365 下载页。
- 官方文档明确 WPS 加载项底层基于 **Chromium**，并已针对 **Windows/Linux** 适配；因此 Linux 上的 JS 加载项运行在 Chromium 内核的 Web 容器中。
- Linux 的 publish 部署路径为 `~/.local/share/Kingsoft/wps/jsaddons`，`wpsjs` 支持 Linux 的 debug/publish。

**基于安装包/依赖的推断（官方未公开架构细节，需在目标版本复核）：**

- 桌面 UI 技术栈：社区与发行版打包分析普遍指向 **Qt**（多指向 Qt5；官方未公开具体版本）。
- 安装包 `control` 的系统依赖只有 `libc6`、`libfreetype6`、`libcups2`、`libglib2.0-0`、`libglu1-mesa`、`libsm6`、`libxrender1`、`libfontconfig1`、`libxext6`、`libxcb1`、`libbz2-1.0`、`libxkbcommon0` 等，**没有系统 Qt/CEF 依赖**；AUR 打包依赖同样未列 Qt/CEF。结合 `Installed-Size` 约 2.1GB，判断 Qt/Chromium 等运行时很可能**随安装包自带**，而不是依赖发行版 Qt。
- 文档排版/计算内核：闭源自研 C++ 引擎（业界共识；官方未公开实现细节）。
- 从包结构看是原生 Linux 应用，不是 Wine 套壳；也不是纯浏览器 WebOffice。可概括为：**Qt 桌面壳 + 自研 C++ 文档内核 + Chromium Web/JS 加载项运行时**。

> 对迁移的含义：Linux 端应优先走 **WPS JS 加载项 + 本地 RPC 桥**，而不是复用 VSTO/COM；Qt 版本、Chromium 版本和 ARM 支持需按目标 WPS 版本实测。

---

## 9. 参考链接

- WPS 开放平台：<https://open.wps.cn/>
- WPS 加载项文档入口：<https://open.wps.cn/docs/client/wpsLoad>
- `wpsjs`（官方加载项工具链）：<https://www.npmjs.com/package/wpsjs>
- `wps-jsapi-declare`（官方 TypeScript 声明）：<https://www.npmjs.com/package/wps-jsapi-declare>
- `wpsjs-rpc-sdk`（加载项与 Web 前端 RPC）：<https://www.npmjs.com/package/wpsjs-rpc-sdk>
- WPS 官网：<https://www.wps.cn/>
- WPS 官方文档搜索/API 树：<https://qn.cache.wpscdn.cn/encs/doc/office_v19/webhelpcontents.htm>
- WPS 加载项概述：<https://qn.cache.wpscdn.cn/encs/doc/office_v19/topics/WPS%20%E9%9B%86%E6%88%90%E6%A8%A1%E5%BC%8F/WPS%20%E5%8A%A0%E8%BD%BD%E9%A1%B9%E5%BC%80%E5%8F%91/%E5%8A%A0%E8%BD%BD%E9%A1%B9%E6%A6%82%E8%BF%B0.html>
- WPS 加载项开发说明（发布部署）：<https://qn.cache.wpscdn.cn/encs/doc/office_v19/topics/WPS%20%E9%9B%86%E6%88%90%E6%A8%A1%E5%BC%8F/WPS%20%E5%8A%A0%E8%BD%BD%E9%A1%B9%E5%BC%80%E5%8F%91/WPS%20%E5%8A%A0%E8%BD%BD%E9%A1%B9%E5%BC%80%E5%8F%91%E8%AF%B4%E6%98%8E.html>
- WPS 加载项可用性：<https://qn.cache.wpscdn.cn/encs/doc/office_v19/topics/WPS%20%E5%9F%BA%E7%A1%80%E6%8E%A5%E5%8F%A3/%E5%8A%A0%E8%BD%BD%E9%A1%B9%20API%20%E5%8F%82%E8%80%83/WPS%20%E5%8A%A0%E8%BD%BD%E9%A1%B9%E5%8F%AF%E7%94%A8%E6%80%A7.html>
- WPS Office for Linux 官网：<https://linux.wps.cn/>
- WPS Office for Linux 更新日志：<https://linux.wps.cn/wpslinuxlog>
- AUR `wps-office` 打包信息（依赖参考）：<https://aur.archlinux.org/packages/wps-office>

> 说明：WPS 开放平台入口是 SPA，正文在 `qn.cache.wpscdn.cn` 的 WinCHM 文档中。本次已用 selsnap 有头 Chrome 直接打开 topic/API 页面核验（VSTO/VBA/发布/平台范围），并与官方 npm 包 `lib.wps.d.ts` 相互印证。正式立项前仍应在目标 WPS 版本上做运行时冒烟测试。
