using Newtonsoft.Json.Linq;
using WordMcpServer.Logging;
using WordMcpServer.Services;

namespace WordMcpServer.Mcp.Tools
{
    /// <summary>按字符区间替换文本（可保留原格式）。</summary>
    public sealed class ReplaceRangeTool : ToolBase
    {
        public ReplaceRangeTool(IWordService service, IMcpLogger logger) : base(service, logger) { }

        public override string Name => "replace_range";

        public override string Description =>
            "按段落/字符偏移替换文本，保留原格式（默认）。适合行内公式片段、变量名等局部替换；可用 ranges 一次提交多个区间，默认倒序处理避免索引漂移。";

        public override JObject InputSchema => Schema(new JObject
        {
            ["paragraph_index"] = Int("段落索引（1 基，可选）", 1),
            ["bookmark"] = Str("按书签定位段落（稳定锚点，可选）"),
            ["start"] = Int("段内起始偏移（0 基，含，可选）", 0),
            ["end"] = Int("段内结束偏移（0 基，不含，可选）", 0),
            ["text"] = Str("替换文本；空字符串表示删除"),
            ["preserve_format"] = Bool("是否保留区间起始字符的格式（默认 true）"),
            ["reverse_order"] = Bool("是否按倒序处理 ranges（默认 true）"),
            ["ranges"] = new JObject
            {
                ["type"] = "array",
                ["description"] = "多个 {paragraph_index, start, end, text} 替换区间",
                ["items"] = new JObject
                {
                    ["type"] = "object",
                    ["properties"] = new JObject
                    {
                        ["paragraph_index"] = Int("段落索引（1 基）", 1),
                        ["start"] = Int("段内起始偏移（0 基，含）", 0),
                        ["end"] = Int("段内结束偏移（0 基，不含）", 0),
                        ["text"] = Str("替换文本"),
                    },
                    ["required"] = new JArray { "paragraph_index" },
                },
            },
        });

        public override JObject Execute(JObject arguments)
        {
            var request = new ReplaceRangeRequest
            {
                ParagraphIndex = ToolArgumentValidator.OptionalInt(arguments, "paragraph_index", 1),
                Bookmark = ToolArgumentValidator.OptionalString(arguments, "bookmark"),
                Start = ToolArgumentValidator.OptionalInt(arguments, "start", 0),
                End = ToolArgumentValidator.OptionalInt(arguments, "end", 0),
                Text = ToolArgumentValidator.OptionalString(arguments, "text"),
                PreserveFormat = ToolArgumentValidator.OptionalBool(arguments, "preserve_format"),
                ReverseOrder = ToolArgumentValidator.OptionalBool(arguments, "reverse_order"),
                Ranges = ParseRanges(arguments["ranges"] as JArray),
            };
            Logger.Debug($"执行 replace_range，paragraphIndex={request.ParagraphIndex}，ranges={request.Ranges?.Count ?? 0}");
            return JObject.FromObject(Service.ReplaceRange(request));
        }

        private static System.Collections.Generic.List<ReplaceRangeItem> ParseRanges(JArray array)
        {
            if (array == null || array.Count == 0)
            {
                return null;
            }

            var result = new System.Collections.Generic.List<ReplaceRangeItem>();
            foreach (var token in array)
            {
                var item = token as JObject;
                if (item == null)
                {
                    throw new McpToolException(McpErrorCodes.InvalidParams, "ranges 的每一项必须是对象");
                }

                result.Add(new ReplaceRangeItem
                {
                    ParagraphIndex = ToolArgumentValidator.RequireInt(item, "paragraph_index", 1),
                    Start = ToolArgumentValidator.OptionalInt(item, "start", 0),
                    End = ToolArgumentValidator.OptionalInt(item, "end", 0),
                    Text = ToolArgumentValidator.OptionalString(item, "text") ?? string.Empty,
                });
            }

            return result;
        }
    }

    /// <summary>插入 WordprocessingML/OMML XML。</summary>
    public sealed class InsertXmlTool : ToolBase
    {
        public InsertXmlTool(IWordService service, IMcpLogger logger) : base(service, logger) { }

        public override string Name => "insert_xml";

        public override string Description =>
            "在指定段落的字符位置插入 Word 2003 WordML（Range.InsertXML 只接受该格式，根节点需为 <w:wordDocument xmlns:w=\"http://schemas.microsoft.com/office/word/2003/wordml\">）。不支持 OOXML/OMML：公式请用 insert_equation，局部文本替换请用 replace_range。";

        public override JObject InputSchema => Schema(new JObject
        {
            ["xml"] = Str("Word 2003 WordML 字符串（<w:wordDocument> 根节点）"),
            ["paragraph_index"] = Int("目标段落（1 基，可选）", 1),
            ["bookmark"] = Str("按书签定位段落（稳定锚点，可选）"),
            ["start"] = Int("段内起始偏移（0 基，含，可选）", 0),
            ["end"] = Int("段内结束偏移（0 基，不含，可选）", 0),
        }, "xml");

        public override JObject Execute(JObject arguments)
        {
            var request = new InsertXmlRequest
            {
                Xml = ToolArgumentValidator.RequireString(arguments, "xml"),
                ParagraphIndex = ToolArgumentValidator.OptionalInt(arguments, "paragraph_index", 1),
                Bookmark = ToolArgumentValidator.OptionalString(arguments, "bookmark"),
                Start = ToolArgumentValidator.OptionalInt(arguments, "start", 0),
                End = ToolArgumentValidator.OptionalInt(arguments, "end", 0),
            };
            Logger.Debug($"执行 insert_xml，paragraphIndex={request.ParagraphIndex}，bookmark={request.Bookmark}");
            return JObject.FromObject(Service.InsertXml(request));
        }
    }
}
