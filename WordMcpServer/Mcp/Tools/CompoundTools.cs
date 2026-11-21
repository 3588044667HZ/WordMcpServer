using System;
using System.Collections.Generic;
using Newtonsoft.Json.Linq;
using WordMcpServer.Logging;
using WordMcpServer.Services;

namespace WordMcpServer.Mcp.Tools
{
    /// <summary>插入图片并自动生成题注（图片自成一段）。</summary>
    public sealed class InsertFigureTool : ToolBase
    {
        public InsertFigureTool(IWordService service, IMcpLogger logger) : base(service, logger) { }

        public override string Name => "insert_figure";

        public override string Description =>
            "插入图片并可选自动添加题注：图片单独成段，可设置宽高、对齐、alt、题注文字/标签/样式/位置。适合论文插图、实验报告等“图+题注”场景。";

        public override JObject InputSchema => Schema(new JObject
        {
            ["path"] = Str("图片文件完整路径（png / jpg / bmp / gif 等）"),
            ["after_paragraph"] = Int("插入到该段落之后（1 基）；缺省追加到文档末尾", 1),
            ["width"] = Num("宽度（磅），可选", 1),
            ["height"] = Num("高度（磅），可选", 1),
            ["alt_text"] = Str("替代文字（可选）"),
            ["alignment"] = Str("图片段与题注段对齐", "left", "center", "right"),
            ["caption"] = Str("题注文字（可选；为空则不插入题注）"),
            ["caption_label"] = Str("题注标签（默认“图”）"),
            ["caption_style"] = Str("题注样式（如 caption / 题注 或自定义样式名）"),
            ["caption_position"] = Str("题注位置", "above", "below"),
        }, "path");

        public override JObject Execute(JObject arguments)
        {
            var request = new InsertFigureRequest
            {
                Path = ToolArgumentValidator.RequireString(arguments, "path"),
                AfterParagraph = ToolArgumentValidator.OptionalInt(arguments, "after_paragraph", 1),
                Width = ToolArgumentValidator.OptionalDouble(arguments, "width", 1),
                Height = ToolArgumentValidator.OptionalDouble(arguments, "height", 1),
                AltText = ToolArgumentValidator.OptionalString(arguments, "alt_text"),
                Alignment = ToolArgumentValidator.OptionalString(arguments, "alignment"),
                Caption = ToolArgumentValidator.OptionalString(arguments, "caption"),
                CaptionLabel = ToolArgumentValidator.OptionalString(arguments, "caption_label") ?? "图",
                CaptionStyle = ToolArgumentValidator.OptionalString(arguments, "caption_style"),
                CaptionPosition = ToolArgumentValidator.OptionalString(arguments, "caption_position") ?? "below",
            };
            Logger.Debug($"执行 insert_figure，path={request.Path}，caption={request.Caption}");
            return JObject.FromObject(Service.InsertFigure(request));
        }
    }

    /// <summary>段落/字符范围格式化。</summary>
    public sealed class FormatRangeTool : ToolBase
    {
        public FormatRangeTool(IWordService service, IMcpLogger logger) : base(service, logger) { }

        public override string Name => "format_range";

        public override string Description =>
            "对段落或字符区间应用文本/段落格式。可用 paragraph_index + start/end 精确到字符（适合代码逐 token 着色），用 start_paragraph/end_paragraph 覆盖多段，或用 ranges 一次提交多个区间。";

        public override JObject InputSchema => Schema(new JObject
        {
            ["paragraph_index"] = Int("单段索引（1 基，可选）", 1),
            ["bookmark"] = Str("按书签定位单段（稳定锚点，可选）"),
            ["start"] = Int("段内起始字符偏移（0 基，含）", 0),
            ["end"] = Int("段内结束字符偏移（0 基，不含）", 0),
            ["start_paragraph"] = Int("起始段落（1 基，可选）", 1),
            ["end_paragraph"] = Int("结束段落（1 基，含，可选）", 1),
            ["ranges"] = new JObject
            {
                ["type"] = "array",
                ["description"] = "多个 {paragraph_index, start, end} 区间；与 paragraph_index/start_paragraph 二选一",
                ["items"] = new JObject
                {
                    ["type"] = "object",
                    ["properties"] = new JObject
                    {
                        ["paragraph_index"] = Int("段落索引（1 基）", 1),
                        ["start"] = Int("段内起始偏移（0 基，含）", 0),
                        ["end"] = Int("段内结束偏移（0 基，不含）", 0),
                    },
                    ["required"] = new JArray { "paragraph_index" },
                },
            },
            ["font_name"] = Str("字体名称"),
            ["font_size"] = Num("字号（磅，1-400）", 1, 400),
            ["bold"] = Bool("加粗"),
            ["italic"] = Bool("斜体"),
            ["underline"] = Bool("下划线"),
            ["color"] = Str("字体颜色：#RRGGBB / #AARRGGBB / 颜色名"),
            ["highlight"] = Str("突出显示颜色"),
            ["all_caps"] = Bool("全部大写"),
            ["subscript"] = Bool("下标"),
            ["superscript"] = Bool("上标"),
            ["alignment"] = Str("段落对齐", "left", "center", "right", "justify", "distribute"),
            ["left_indent"] = Num("左缩进（磅）"),
            ["right_indent"] = Num("右缩进（磅）"),
            ["first_line_indent"] = Num("首行缩进（磅，可为负）"),
            ["space_before"] = Num("段前间距（磅）", 0),
            ["space_after"] = Num("段后间距（磅）", 0),
            ["line_spacing"] = Str("行距模式", "single", "1.5", "double", "at-least", "exactly", "multiple"),
            ["line_spacing_value"] = Num("行距数值（磅）", 0),
            ["keep_with_next"] = Bool("与下段同页"),
            ["keep_together"] = Bool("段中不分页"),
            ["page_break_before"] = Bool("段前分页"),
            ["outline_level"] = Str("大纲级别：body-text / level-1 .. level-9"),
        });

        public override JObject Execute(JObject arguments)
        {
            if (!HasAny(arguments, "font_name", "font_size", "bold", "italic", "underline", "color",
                    "highlight", "all_caps", "subscript", "superscript", "alignment", "left_indent",
                    "right_indent", "first_line_indent", "space_before", "space_after", "line_spacing",
                    "line_spacing_value", "keep_with_next", "keep_together", "page_break_before",
                    "outline_level"))
            {
                throw new McpToolException(McpErrorCodes.InvalidParams,
                    "至少提供一项文本格式或段落格式参数");
            }

            var request = new FormatRangeRequest
            {
                ParagraphIndex = ToolArgumentValidator.OptionalInt(arguments, "paragraph_index", 1),
                Bookmark = ToolArgumentValidator.OptionalString(arguments, "bookmark"),
                Start = ToolArgumentValidator.OptionalInt(arguments, "start", 0),
                End = ToolArgumentValidator.OptionalInt(arguments, "end", 0),
                StartParagraph = ToolArgumentValidator.OptionalInt(arguments, "start_paragraph", 1),
                EndParagraph = ToolArgumentValidator.OptionalInt(arguments, "end_paragraph", 1),
                Ranges = ParseRanges(arguments["ranges"] as JArray),
                TextStyle = new SetTextStyleRequest
                {
                    FontName = ToolArgumentValidator.OptionalString(arguments, "font_name"),
                    FontSize = ToolArgumentValidator.OptionalDouble(arguments, "font_size", 1, 400),
                    Bold = ToolArgumentValidator.OptionalBool(arguments, "bold"),
                    Italic = ToolArgumentValidator.OptionalBool(arguments, "italic"),
                    Underline = ToolArgumentValidator.OptionalBool(arguments, "underline"),
                    ColorArgb = ToolArgumentValidator.OptionalColor(arguments, "color"),
                    Highlight = ToolArgumentValidator.OptionalString(arguments, "highlight"),
                    AllCaps = ToolArgumentValidator.OptionalBool(arguments, "all_caps"),
                    Subscript = ToolArgumentValidator.OptionalBool(arguments, "subscript"),
                    Superscript = ToolArgumentValidator.OptionalBool(arguments, "superscript"),
                },
                ParagraphFormat = new SetParagraphFormatRequest
                {
                    Alignment = ToolArgumentValidator.OptionalString(arguments, "alignment"),
                    LeftIndent = ToolArgumentValidator.OptionalDouble(arguments, "left_indent"),
                    RightIndent = ToolArgumentValidator.OptionalDouble(arguments, "right_indent"),
                    FirstLineIndent = ToolArgumentValidator.OptionalDouble(arguments, "first_line_indent"),
                    SpaceBefore = ToolArgumentValidator.OptionalDouble(arguments, "space_before", 0),
                    SpaceAfter = ToolArgumentValidator.OptionalDouble(arguments, "space_after", 0),
                    LineSpacing = ToolArgumentValidator.OptionalString(arguments, "line_spacing"),
                    LineSpacingValue = ToolArgumentValidator.OptionalDouble(arguments, "line_spacing_value", 0),
                    KeepWithNext = ToolArgumentValidator.OptionalBool(arguments, "keep_with_next"),
                    KeepTogether = ToolArgumentValidator.OptionalBool(arguments, "keep_together"),
                    PageBreakBefore = ToolArgumentValidator.OptionalBool(arguments, "page_break_before"),
                    OutlineLevel = ToolArgumentValidator.OptionalString(arguments, "outline_level"),
                },
            };
            Logger.Debug($"执行 format_range，paragraphIndex={request.ParagraphIndex}，ranges={request.Ranges?.Count ?? 0}");
            return JObject.FromObject(Service.FormatRange(request));
        }

        private static System.Collections.Generic.List<FormatRangeTarget> ParseRanges(JArray array)
        {
            if (array == null || array.Count == 0)
            {
                return null;
            }

            var result = new System.Collections.Generic.List<FormatRangeTarget>();
            foreach (var token in array)
            {
                var item = token as JObject;
                if (item == null)
                {
                    throw new McpToolException(McpErrorCodes.InvalidParams, "ranges 的每一项必须是对象");
                }

                result.Add(new FormatRangeTarget
                {
                    ParagraphIndex = ToolArgumentValidator.RequireInt(item, "paragraph_index", 1),
                    Start = ToolArgumentValidator.OptionalInt(item, "start", 0),
                    End = ToolArgumentValidator.OptionalInt(item, "end", 0),
                });
            }

            return result;
        }

        private static bool HasAny(JObject arguments, params string[] names)
        {
            foreach (var name in names)
            {
                var token = arguments[name];
                if (token != null && token.Type != JTokenType.Null)
                {
                    return true;
                }
            }

            return false;
        }
    }

    /// <summary>读取文档结构地图。</summary>
    public sealed class GetDocumentMapTool : ToolBase
    {
        public GetDocumentMapTool(IWordService service, IMcpLogger logger) : base(service, logger) { }

        public override string Name => "get_document_map";

        public override string Description =>
            "读取文档段落地图：每段的索引、样式、文本摘要、表格/列表信息、图片/OLE/公式（含 equation_count/math_justification）/域标志。默认只返回 60 段；结果截断时返回 next_start，用 start_paragraph=next_start 继续分页。";

        public override JObject InputSchema => Schema(new JObject
        {
            ["start_paragraph"] = Int("起始段落（1 基，默认 1）", 1),
            ["end_paragraph"] = Int("结束段落（1 基，含，默认为最后一段）", 1),
            ["max_items"] = Int("最多返回段落数（默认 60，最大 2000）", 1, 2000),
            ["include_text"] = Bool("是否返回文本摘要（默认 true）"),
            ["max_text_chars"] = Int("每段文本最大字符数（默认 80，最大 2000）", 0, 2000),
        });

        public override JObject Execute(JObject arguments)
        {
            var request = new DocumentMapRequest
            {
                StartParagraph = ToolArgumentValidator.OptionalInt(arguments, "start_paragraph", 1),
                EndParagraph = ToolArgumentValidator.OptionalInt(arguments, "end_paragraph", 1),
                MaxItems = ToolArgumentValidator.OptionalInt(arguments, "max_items", 1, 2000) ?? 60,
                IncludeText = ToolArgumentValidator.OptionalBool(arguments, "include_text"),
                MaxTextChars = ToolArgumentValidator.OptionalInt(arguments, "max_text_chars", 0, 2000) ?? 80,
            };
            Logger.Debug("执行 get_document_map");
            return JObject.FromObject(Service.GetDocumentMap(request));
        }
    }

    /// <summary>批量读取段落详情。</summary>
    public sealed class GetParagraphsTool : ToolBase
    {
        public GetParagraphsTool(IWordService service, IMcpLogger logger) : base(service, logger) { }

        public override string Name => "get_paragraphs";

        public override string Description =>
            "批量读取段落详情（一次最多 200 段），返回每段的文本、样式、对齐、缩进、行距、字体、列表与是否在表格内。";

        public override JObject InputSchema => Schema(new JObject
        {
            ["start_paragraph"] = Int("起始段落（1 基）", 1),
            ["end_paragraph"] = Int("结束段落（1 基，含）", 1),
        }, "start_paragraph", "end_paragraph");

        public override JObject Execute(JObject arguments)
        {
            var start = ToolArgumentValidator.RequireInt(arguments, "start_paragraph", 1);
            var end = ToolArgumentValidator.RequireInt(arguments, "end_paragraph", 1);
            Logger.Debug($"执行 get_paragraphs，start={start}，end={end}");
            return JObject.FromObject(Service.GetParagraphs(start, end));
        }
    }

    /// <summary>代码块格式化（等宽字体/底纹/边框/基础 token 着色）。</summary>
    public sealed class FormatCodeBlockTool : ToolBase
    {
        public FormatCodeBlockTool(IWordService service, IMcpLogger logger) : base(service, logger) { }

        public override string Name => "format_code_block";

        public override string Description =>
            "把连续段落格式化为代码块：等宽字体、底纹、边框、keep_together，并按语言做基础 token 着色（关键字/字符串/注释/数字）。支持 matlab / python / csharp / javascript / c / java / sql / json / text。";

        public override JObject InputSchema => Schema(new JObject
        {
            ["start_paragraph"] = Int("起始段落（1 基）", 1),
            ["end_paragraph"] = Int("结束段落（1 基，含）", 1),
            ["language"] = Str("代码语言", "matlab", "python", "csharp", "javascript", "c", "java", "sql", "json", "text"),
            ["theme"] = Str("代码主题", "vs-light", "vs-dark", "print"),
            ["font_name"] = Str("等宽字体（默认 Consolas）"),
            ["font_size"] = Num("字号（磅，默认 9）", 1, 400),
            ["keep_together"] = Bool("段中不分页（默认 true）"),
        }, "start_paragraph", "end_paragraph");

        public override JObject Execute(JObject arguments)
        {
            var request = new FormatCodeBlockRequest
            {
                StartParagraph = ToolArgumentValidator.RequireInt(arguments, "start_paragraph", 1),
                EndParagraph = ToolArgumentValidator.RequireInt(arguments, "end_paragraph", 1),
                Language = ToolArgumentValidator.OptionalString(arguments, "language") ?? "text",
                Theme = ToolArgumentValidator.OptionalString(arguments, "theme") ?? "vs-light",
                FontName = ToolArgumentValidator.OptionalString(arguments, "font_name") ?? "Consolas",
                FontSize = ToolArgumentValidator.OptionalDouble(arguments, "font_size", 1, 400),
                KeepTogether = ToolArgumentValidator.OptionalBool(arguments, "keep_together"),
            };
            Logger.Debug($"执行 format_code_block，language={request.Language}，theme={request.Theme}");
            return JObject.FromObject(Service.FormatCodeBlock(request));
        }
    }

    /// <summary>批量执行已注册工具（共享撤销组，支持 dry_run）。</summary>
    public sealed class ApplyBatchTool : ToolBase
    {
        public ApplyBatchTool(IWordService service, IMcpLogger logger) : base(service, logger) { }

        /// <summary>由 ToolRegistry 在构造完成后注入，用于解析并调用其他工具。</summary>
        public ToolRegistry Registry { get; set; }

        /// <summary>批量中禁止调用的工具：会改变活动文档/撤销栈，破坏原子语义。</summary>
        private static readonly HashSet<string> BlockedBatchTools = new HashSet<string>(StringComparer.OrdinalIgnoreCase)
        {
            "apply_batch",
            "undo_last",
            "new_document",
            "open_document",
            "close_document",
            "activate_document",
        };

        public override string Name => "apply_batch";

        public override string Description =>
            "按顺序批量执行多个已注册工具（每次调用一个 MCP 请求完成多步操作）。atomic=true 时共享一个 Word 撤销组，失败时尝试整体回滚；dry_run=true 只校验工具名与参数形状，不执行。";

        public override JObject InputSchema => Schema(new JObject
        {
            ["ops"] = new JObject
            {
                ["type"] = "array",
                ["description"] = "按顺序执行的调用数组，每项 {tool, arguments}",
                ["items"] = new JObject
                {
                    ["type"] = "object",
                    ["properties"] = new JObject
                    {
                        ["tool"] = Str("已注册的工具名（不能是 apply_batch 自身）"),
                        ["arguments"] = new JObject
                        {
                            ["type"] = "object",
                            ["description"] = "该工具的参数对象（与单独调用时相同）",
                            ["additionalProperties"] = true,
                        },
                    },
                    ["required"] = new JArray { "tool" },
                },
            },
            ["atomic"] = Bool("是否共享一个撤销组并在失败时回滚（默认 true）"),
            ["dry_run"] = Bool("只校验工具名与参数形状，不执行（默认 false）"),
        }, "ops");

        public override JObject Execute(JObject arguments)
        {
            var ops = arguments["ops"] as JArray;
            if (ops == null || ops.Count == 0)
            {
                throw new McpToolException(McpErrorCodes.InvalidParams, "缺少必填参数：ops（至少一个操作）");
            }

            if (Registry == null)
            {
                throw new McpToolException(McpErrorCodes.InternalError, "批量工具未注入工具注册表");
            }

            var atomic = ToolArgumentValidator.OptionalBool(arguments, "atomic") ?? true;
            var dryRun = ToolArgumentValidator.OptionalBool(arguments, "dry_run") ?? false;
            var results = new JArray();
            var applied = 0;
            var appliedMutations = 0;
            var batchStarted = false;

            for (var i = 0; i < ops.Count; i++)
            {
                var item = ops[i] as JObject;
                if (item == null)
                {
                    throw new McpToolException(McpErrorCodes.InvalidParams,
                        $"ops[{i}] 必须是对象");
                }

                var toolName = ToolArgumentValidator.RequireString(item, "tool");
                if (BlockedBatchTools.Contains(toolName))
                {
                    throw new McpToolException(McpErrorCodes.InvalidParams,
                        $"ops[{i}] 不允许在 apply_batch 中调用：{toolName}（会改变活动文档或撤销栈）");
                }

                var tool = Registry.Find(toolName);
                if (tool == null)
                {
                    throw new McpToolException(McpErrorCodes.InvalidParams,
                        $"ops[{i}] 引用了未知工具：{toolName}");
                }

                JObject toolArguments = null;
                if (item["arguments"] != null && item["arguments"].Type != JTokenType.Null)
                {
                    toolArguments = item["arguments"] as JObject;
                    if (toolArguments == null)
                    {
                        throw new McpToolException(McpErrorCodes.InvalidParams,
                            $"ops[{i}].arguments 必须是对象");
                    }
                }

                toolArguments = toolArguments ?? new JObject();

                if (dryRun)
                {
                    results.Add(new JObject
                    {
                        ["index"] = i,
                        ["tool"] = toolName,
                        ["known"] = true,
                    });
                    continue;
                }

                if (atomic && !batchStarted)
                {
                    batchStarted = Service.BeginBatch("批量执行");
                }

                try
                {
                    var result = tool.Execute(toolArguments);
                    applied++;
                    if (!Registry.IsReadOnly(toolName))
                    {
                        appliedMutations++;
                    }

                    results.Add(new JObject
                    {
                        ["index"] = i,
                        ["tool"] = toolName,
                        ["result"] = result,
                    });
                }
                catch (McpToolException ex)
                {
                    if (atomic && batchStarted)
                    {
                        Service.EndBatch(appliedMutations > 0);
                    }

                    throw new McpToolException(ex.Code,
                        $"批量第 {i + 1} 个操作 {toolName} 失败（已成功 {applied} 个）：{ex.Message}");
                }
                catch (Exception ex)
                {
                    if (atomic && batchStarted)
                    {
                        Service.EndBatch(appliedMutations > 0);
                    }

                    throw new McpToolException(McpErrorCodes.OperationFailed,
                        $"批量第 {i + 1} 个操作 {toolName} 失败（已成功 {applied} 个）：{ex.Message}");
                }
            }

            if (atomic && batchStarted)
            {
                Service.EndBatch(false);
            }

            return new JObject
            {
                ["dry_run"] = dryRun,
                ["atomic"] = atomic,
                ["undo_group_started"] = batchStarted,
                ["applied_count"] = applied,
                ["applied_mutations"] = appliedMutations,
                ["results"] = results,
            };
        }
    }
}
