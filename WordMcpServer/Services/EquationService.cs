using System;
using System.Collections.Generic;
using System.Linq;
using System.Xml.Linq;
using Microsoft.Office.Interop.Word;
using Newtonsoft.Json;
using WordMcpServer.Mcp;
using WordMcpServer.Mcp.Tools;

namespace WordMcpServer.Services
{
    // ============================== DTO ==============================

    /// <summary>insert_equation 请求。</summary>
    public sealed class InsertEquationRequest
    {
        [JsonProperty("linear")] public string Linear { get; set; }

        /// <summary>插入到该段落之后；缺省追加到文档末尾。</summary>
        [JsonProperty("after_paragraph")] public int? AfterParagraph { get; set; }

        /// <summary>display=true 时单独成段并居中；false 为行内公式。</summary>
        [JsonProperty("display")] public bool? Display { get; set; }

        /// <summary>center / center-group / left / right / inline。</summary>
        [JsonProperty("justification")] public string Justification { get; set; }

        /// <summary>是否调用 OMath.BuildUp（默认 true）。</summary>
        [JsonProperty("build_up")] public bool? BuildUp { get; set; }
    }

    /// <summary>公式条目。</summary>
    public sealed class EquationEntry
    {
        [JsonProperty("index")] public int Index { get; set; }
        [JsonProperty("paragraph_index")] public int ParagraphIndex { get; set; }
        [JsonProperty("type")] public string Type { get; set; }
        [JsonProperty("justification")] public string Justification { get; set; }
        [JsonProperty("text")] public string Text { get; set; }
        [JsonProperty("start")] public int Start { get; set; }
        [JsonProperty("end")] public int End { get; set; }
        [JsonProperty("omml")] public string Omml { get; set; }
    }

    /// <summary>公式列表。</summary>
    public sealed class EquationListResult
    {
        [JsonProperty("count")] public int Count { get; set; }
        [JsonProperty("items")] public List<EquationEntry> Items { get; set; } = new List<EquationEntry>();
    }

    // ============================== 服务契约扩展 ==============================

    public partial interface IWordService
    {
        EquationListResult ListEquations(bool includeOmml);
        EquationEntry GetEquation(int index, bool includeOmml);
        EquationEntry InsertEquation(InsertEquationRequest request);
        EquationEntry ConvertEquation(int index, string mode);
    }

    // ============================== 服务实现 ==============================

    public sealed partial class WordService
    {
        public EquationListResult ListEquations(bool includeOmml)
        {
            return Run("列出公式", () =>
            {
                var doc = GetActiveDocumentOrThrow();
                var result = new EquationListResult { Count = doc.OMaths.Count };
                for (var i = 1; i <= doc.OMaths.Count; i++)
                {
                    OMath math = null;
                    try
                    {
                        math = doc.OMaths[i];
                        result.Items.Add(DescribeEquation(doc, math, i, includeOmml));
                    }
                    finally
                    {
                        TryRelease(math);
                    }
                }

                return result;
            });
        }

        public EquationEntry GetEquation(int index, bool includeOmml)
        {
            return Run("读取公式", () =>
            {
                var doc = GetActiveDocumentOrThrow();
                var count = doc.OMaths.Count;
                if (index < 1 || index > count)
                {
                    throw new McpToolException(McpErrorCodes.InvalidParams,
                        $"公式索引 {index} 超出范围（当前共 {count} 个）");
                }

                OMath math = null;
                try
                {
                    math = doc.OMaths[index];
                    return DescribeEquation(doc, math, index, includeOmml);
                }
                finally
                {
                    TryRelease(math);
                }
            });
        }

        public EquationEntry InsertEquation(InsertEquationRequest request)
        {
            return Mutate("插入公式", () => WithScreenUpdating(() =>
            {
                var doc = GetActiveDocumentOrThrow();
                if (request == null || string.IsNullOrWhiteSpace(request.Linear))
                {
                    throw new McpToolException(McpErrorCodes.InvalidParams, "缺少必填参数：linear");
                }

                var linear = NormalizeText(request.Linear.Trim()) ?? string.Empty;
                int paragraphIndex;
                if (request.AfterParagraph.HasValue)
                {
                    var after = request.AfterParagraph.Value;
                    var anchor = GetParagraphOrThrow(doc, after);
                    if (SafeRead(() => (bool)anchor.Range.Information[WdInformation.wdWithInTable]))
                    {
                        throw new McpToolException(McpErrorCodes.InvalidParams,
                            "after_paragraph 不能位于表格内");
                    }

                    paragraphIndex = AddParagraphCore(doc, linear, after + 1);
                }
                else
                {
                    paragraphIndex = AddParagraphCore(doc, linear, null);
                }

                var paragraph = doc.Paragraphs[paragraphIndex];
                var range = paragraph.Range;
                if (range.End > range.Start)
                {
                    range.End = range.End - 1;
                }

                Range added = null;
                OMath math = null;
                try
                {
                    added = doc.OMaths.Add(range);
                    if (added.OMaths.Count > 0)
                    {
                        math = added.OMaths[1];
                    }
                    else if (doc.OMaths.Count > 0)
                    {
                        math = doc.OMaths[doc.OMaths.Count];
                    }

                    if (math == null)
                    {
                        throw new McpToolException(McpErrorCodes.OperationFailed,
                            "公式已创建但无法读取 OMath 对象");
                    }

                    var display = request.Display ?? true;
                    math.Type = display ? WdOMathType.wdOMathDisplay : WdOMathType.wdOMathInline;
                    math.Justification = ParseMathJustification(request.Justification,
                        display ? "center" : "inline");
                    if (request.BuildUp ?? true)
                    {
                        math.BuildUp();
                    }

                    if (display)
                    {
                        paragraph.Range.ParagraphFormat.Alignment =
                            math.Justification == WdOMathJc.wdOMathJcLeft
                                ? WdParagraphAlignment.wdAlignParagraphLeft
                                : math.Justification == WdOMathJc.wdOMathJcRight
                                    ? WdParagraphAlignment.wdAlignParagraphRight
                                    : WdParagraphAlignment.wdAlignParagraphCenter;
                    }

                    return DescribeEquation(doc, math, doc.OMaths.Count, false);
                }
                finally
                {
                    TryRelease(math);
                    TryRelease(added);
                }
            }));
        }

        public EquationEntry ConvertEquation(int index, string mode)
        {
            return Mutate("转换公式", () =>
            {
                var doc = GetActiveDocumentOrThrow();
                var count = doc.OMaths.Count;
                if (index < 1 || index > count)
                {
                    throw new McpToolException(McpErrorCodes.InvalidParams,
                        $"公式索引 {index} 超出范围（当前共 {count} 个）");
                }

                OMath math = null;
                try
                {
                    math = doc.OMaths[index];
                    var normalized = string.IsNullOrWhiteSpace(mode)
                        ? "linear"
                        : mode.Trim().ToLowerInvariant();
                    switch (normalized)
                    {
                        case "linear":
                        case "linearize":
                            math.Linearize();
                            break;
                        case "literal":
                        case "literal-text":
                            math.ConvertToLiteralText();
                            break;
                        case "math":
                        case "math-text":
                            math.ConvertToMathText();
                            break;
                        case "normal":
                        case "plain":
                        case "normal-text":
                            math.ConvertToNormalText();
                            break;
                        default:
                            throw new McpToolException(McpErrorCodes.UnsupportedType,
                                $"不支持的转换模式：{mode}（支持 linear / literal / math / normal）");
                    }

                    return new EquationEntry
                    {
                        Index = index,
                        ParagraphIndex = SafeRead(() => GetParagraphIndexAt(doc, math.Range.Start)),
                        Type = "converted",
                        Justification = null,
                        Text = TrimParagraphText(SafeRead(() => math.Range.Text)),
                        Start = SafeRead(() => math.Range.Start),
                        End = SafeRead(() => math.Range.End),
                    };
                }
                finally
                {
                    TryRelease(math);
                }
            });
        }

        private static EquationEntry DescribeEquation(Document doc, OMath math, int index, bool includeOmml)
        {
            var entry = new EquationEntry
            {
                Index = index,
                ParagraphIndex = SafeRead(() => GetParagraphIndexAt(doc, math.Range.Start)),
                Type = SafeRead(() => math.Type == WdOMathType.wdOMathDisplay ? "display" : "inline"),
                Justification = SafeRead(() => DescribeMathJustification(math.Justification)),
                Text = TrimParagraphText(SafeRead(() => math.Range.Text)),
                Start = SafeRead(() => math.Range.Start),
                End = SafeRead(() => math.Range.End),
            };

            if (includeOmml)
            {
                entry.Omml = SafeRead(() => ExtractOmml(math.Range.WordOpenXML));
            }

            return entry;
        }

        private static string ExtractOmml(string wordOpenXml)
        {
            if (string.IsNullOrWhiteSpace(wordOpenXml))
            {
                return null;
            }

            try
            {
                XNamespace m = "http://schemas.openxmlformats.org/officeDocument/2006/math";
                var document = XDocument.Parse(wordOpenXml);
                var math = document.Descendants(m + "oMath").FirstOrDefault();
                if (math != null)
                {
                    return math.ToString(SaveOptions.DisableFormatting);
                }

                var paragraph = document.Descendants(m + "oMathPara").FirstOrDefault();
                return paragraph?.ToString(SaveOptions.DisableFormatting);
            }
            catch
            {
                return null;
            }
        }

        private static WdOMathJc ParseMathJustification(string value, string fallback)
        {
            var requested = string.IsNullOrWhiteSpace(value) ? fallback : value.Trim().ToLowerInvariant();
            switch (requested)
            {
                case "center":
                case "center-group":
                case "centergroup":
                    return WdOMathJc.wdOMathJcCenterGroup;
                case "left":
                    return WdOMathJc.wdOMathJcLeft;
                case "right":
                    return WdOMathJc.wdOMathJcRight;
                case "inline":
                    return WdOMathJc.wdOMathJcInline;
                default:
                    throw new McpToolException(McpErrorCodes.UnsupportedType,
                        $"不支持的公式对齐：{value}（支持 center / center-group / left / right / inline）");
            }
        }
    }
}
