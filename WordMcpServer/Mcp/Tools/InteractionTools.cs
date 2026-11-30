using System;
using System.Collections.Generic;
using Newtonsoft.Json.Linq;
using WordMcpServer.Logging;
using WordMcpServer.Services;

namespace WordMcpServer.Mcp.Tools
{
    /// <summary>按高亮色/底纹色查找文字。</summary>
    public sealed class FindHighlightedTextTool : ToolBase
    {
        public FindHighlightedTextTool(IWordService service, IMcpLogger logger) : base(service, logger) { }

        public override string Name => "find_highlighted_text";

        public override string Description =>
            "按颜色查找文字：支持 Word 高亮（highlight）和字符底纹（shading），返回段落索引、段内 start/end、文本、颜色、页码和上下文。可直接把 start/end 交给 replace_range/format_range。颜色默认 yellow，kind=both 同时查两者。";

        public override JObject InputSchema => Schema(new JObject
        {
            ["color"] = Str("颜色名或 #RRGGBB（默认 yellow；any 表示任意颜色）"),
            ["kind"] = Str("颜色类型", "highlight", "shading", "both"),
            ["start_paragraph"] = Int("起始段落（1 基，默认 1）", 1),
            ["end_paragraph"] = Int("结束段落（1 基，含，默认最后一段）", 1),
            ["max_results"] = Int("最多返回匹配数（默认 100，最大 500）", 1, 500),
            ["max_chars"] = Int("底纹扫描最多字符数（默认 20000，最大 200000）", 100, 200000),
            ["context_chars"] = Int("匹配两侧上下文字符数（默认 30，最大 500）", 0, 500),
        });

        public override JObject Execute(JObject arguments)
        {
            var request = new FindHighlightedTextRequest
            {
                Color = ToolArgumentValidator.OptionalString(arguments, "color") ?? "yellow",
                Kind = ToolArgumentValidator.OptionalString(arguments, "kind") ?? "highlight",
                StartParagraph = ToolArgumentValidator.OptionalInt(arguments, "start_paragraph", 1),
                EndParagraph = ToolArgumentValidator.OptionalInt(arguments, "end_paragraph", 1),
                MaxResults = ToolArgumentValidator.OptionalInt(arguments, "max_results", 1, 500),
                MaxChars = ToolArgumentValidator.OptionalInt(arguments, "max_chars", 100, 200000),
                ContextChars = ToolArgumentValidator.OptionalInt(arguments, "context_chars", 0, 500),
            };
            Logger.Debug($"执行 find_highlighted_text，color={request.Color}，kind={request.Kind}");
            return JObject.FromObject(Service.FindHighlightedText(request));
        }
    }

    /// <summary>读取当前选区、所在段落和相邻上下文。</summary>
    public sealed class GetActiveContextTool : ToolBase
    {
        public GetActiveContextTool(IWordService service, IMcpLogger logger) : base(service, logger) { }

        public override string Name => "get_active_context";

        public override string Description =>
            "读取当前交互上下文：选区、光标所在段落详情、前后相邻段落摘要、所在页、附近批注、修订和高亮/底纹。适合用户说“帮我改这里/这段”时先定位。";

        public override JObject InputSchema => Schema(new JObject
        {
            ["before"] = Int("向前返回的段落数（默认 2，最大 10）", 0, 10),
            ["after"] = Int("向后返回的段落数（默认 2，最大 10）", 0, 10),
            ["max_text_chars"] = Int("相邻段落文本最大字符数（默认 120）", 0, 1000),
            ["include_runs"] = Bool("是否返回当前段落的 run 级格式（含 highlight/shading）"),
            ["include_comments"] = Bool("是否返回附近批注（默认 true）"),
            ["include_revisions"] = Bool("是否返回附近修订（默认 true）"),
            ["include_highlights"] = Bool("是否返回附近高亮/底纹文字（默认 true）"),
        });

        public override JObject Execute(JObject arguments)
        {
            var request = new ActiveContextRequest
            {
                Before = ToolArgumentValidator.OptionalInt(arguments, "before", 0, 10),
                After = ToolArgumentValidator.OptionalInt(arguments, "after", 0, 10),
                MaxTextChars = ToolArgumentValidator.OptionalInt(arguments, "max_text_chars", 0, 1000),
                IncludeRuns = ToolArgumentValidator.OptionalBool(arguments, "include_runs"),
                IncludeComments = ToolArgumentValidator.OptionalBool(arguments, "include_comments"),
                IncludeRevisions = ToolArgumentValidator.OptionalBool(arguments, "include_revisions"),
                IncludeHighlights = ToolArgumentValidator.OptionalBool(arguments, "include_highlights"),
            };
            Logger.Debug("执行 get_active_context");
            return JObject.FromObject(Service.GetActiveContext(request));
        }
    }

    /// <summary>在 Word 中选中指定范围并滚动到可见位置。</summary>
    public sealed class SelectRangeTool : ToolBase
    {
        public SelectRangeTool(IWordService service, IMcpLogger logger) : base(service, logger) { }

        public override string Name => "select_range";

        public override string Description =>
            "在 Word 中选中指定段落、字符区间、段落范围或书签，并把选区滚动到可见位置。适合查找/润色后让用户立即核对。";

        public override JObject InputSchema => Schema(new JObject
        {
            ["paragraph_index"] = Int("段落索引（1 基）", 1),
            ["start"] = Int("段内起始字符偏移（0 基，含）", 0),
            ["end"] = Int("段内结束字符偏移（0 基，不含）", 0),
            ["start_paragraph"] = Int("起始段落（1 基）", 1),
            ["end_paragraph"] = Int("结束段落（1 基，含）", 1),
            ["bookmark"] = Str("书签定位（与段落参数二选一）"),
            ["scroll"] = Bool("是否滚动到选区（默认 true）"),
        });

        public override JObject Execute(JObject arguments)
        {
            var request = new SelectRangeRequest
            {
                ParagraphIndex = ToolArgumentValidator.OptionalInt(arguments, "paragraph_index", 1),
                Start = ToolArgumentValidator.OptionalInt(arguments, "start", 0),
                End = ToolArgumentValidator.OptionalInt(arguments, "end", 0),
                StartParagraph = ToolArgumentValidator.OptionalInt(arguments, "start_paragraph", 1),
                EndParagraph = ToolArgumentValidator.OptionalInt(arguments, "end_paragraph", 1),
                Bookmark = ToolArgumentValidator.OptionalString(arguments, "bookmark"),
                Scroll = ToolArgumentValidator.OptionalBool(arguments, "scroll"),
            };
            Logger.Debug($"执行 select_range，paragraph={request.ParagraphIndex}");
            return JObject.FromObject(Service.SelectRange(request));
        }
    }

    /// <summary>预览一批文本替换，不修改文档。</summary>
    public sealed class PreviewEditsTool : ToolBase
    {
        public PreviewEditsTool(IWordService service, IMcpLogger logger) : base(service, logger) { }

        public override string Name => "preview_edits";

        public override string Description =>
            "预览一批文本替换：返回每处的 before/after、段内范围、前后上下文和字符差；检测重叠区间，但不修改文档。确认后可将相同 start/end 交给 replace_range 批量执行。";

        public override JObject InputSchema => Schema(new JObject
        {
            ["edits"] = new JObject
            {
                ["type"] = "array",
                ["description"] = "待预览的修改数组，每项 {paragraph_index|bookmark, start?, end?, text}",
                ["items"] = new JObject
                {
                    ["type"] = "object",
                    ["properties"] = new JObject
                    {
                        ["paragraph_index"] = Int("段落索引（1 基）", 1),
                        ["bookmark"] = Str("书签定位（与 paragraph_index 二选一）"),
                        ["start"] = Int("段内起始偏移（0 基，含）", 0),
                        ["end"] = Int("段内结束偏移（0 基，不含）", 0),
                        ["text"] = Str("替换后的文本"),
                    },
                    ["required"] = new JArray { "text" },
                },
            },
            ["context_chars"] = Int("预览上下文两侧字符数（默认 40）", 0, 500),
        }, "edits");

        public override JObject Execute(JObject arguments)
        {
            var array = arguments["edits"] as JArray;
            if (array == null || array.Count == 0)
            {
                throw new McpToolException(McpErrorCodes.InvalidParams, "缺少必填参数：edits（至少一项）");
            }

            var edits = new List<PreviewEditItem>();
            var index = 0;
            foreach (var token in array)
            {
                index++;
                var item = token as JObject;
                if (item == null)
                {
                    throw new McpToolException(McpErrorCodes.InvalidParams, $"edits[{index}] 必须是对象");
                }

                var edit = new PreviewEditItem
                {
                    ParagraphIndex = ToolArgumentValidator.OptionalInt(item, "paragraph_index", 1),
                    Bookmark = ToolArgumentValidator.OptionalString(item, "bookmark"),
                    Start = ToolArgumentValidator.OptionalInt(item, "start", 0),
                    End = ToolArgumentValidator.OptionalInt(item, "end", 0),
                    Text = item["text"] == null || item["text"].Type == JTokenType.Null
                        ? string.Empty
                        : item["text"].Value<string>(),
                };
                if (!edit.ParagraphIndex.HasValue && string.IsNullOrWhiteSpace(edit.Bookmark))
                {
                    throw new McpToolException(McpErrorCodes.InvalidParams,
                        $"edits[{index}] 必须提供 paragraph_index 或 bookmark");
                }

                edits.Add(edit);
            }

            var request = new PreviewEditsRequest
            {
                Edits = edits,
                ContextChars = ToolArgumentValidator.OptionalInt(arguments, "context_chars", 0, 500),
            };
            Logger.Debug($"执行 preview_edits，count={edits.Count}");
            return JObject.FromObject(Service.PreviewEdits(request));
        }
    }
}
