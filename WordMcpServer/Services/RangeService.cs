using System;
using System.Collections.Generic;
using Microsoft.Office.Interop.Word;
using Newtonsoft.Json;
using WordMcpServer.Mcp;
using WordMcpServer.Mcp.Tools;

namespace WordMcpServer.Services
{
    // ============================== 请求/结果 DTO ==============================

    /// <summary>单个字符区间替换。</summary>
    public sealed class ReplaceRangeItem
    {
        [JsonProperty("paragraph_index")] public int ParagraphIndex { get; set; }
        [JsonProperty("start")] public int? Start { get; set; }
        [JsonProperty("end")] public int? End { get; set; }
        [JsonProperty("text")] public string Text { get; set; }
    }

    /// <summary>replace_range 请求。</summary>
    public sealed class ReplaceRangeRequest
    {
        [JsonProperty("paragraph_index")] public int? ParagraphIndex { get; set; }
        [JsonProperty("bookmark")] public string Bookmark { get; set; }
        [JsonProperty("start")] public int? Start { get; set; }
        [JsonProperty("end")] public int? End { get; set; }
        [JsonProperty("text")] public string Text { get; set; }
        [JsonProperty("preserve_format")] public bool? PreserveFormat { get; set; }
        [JsonProperty("ranges")] public List<ReplaceRangeItem> Ranges { get; set; }
        [JsonProperty("reverse_order")] public bool? ReverseOrder { get; set; }
    }

    /// <summary>replace_range 结果。</summary>
    public sealed class ReplaceRangeResult
    {
        [JsonProperty("applied_count")] public int AppliedCount { get; set; }
        [JsonProperty("paragraph_count")] public int ParagraphCount { get; set; }
        [JsonProperty("message")] public string Message { get; set; }
    }

    /// <summary>insert_xml 请求（WordprocessingML / OMML）。</summary>
    public sealed class InsertXmlRequest
    {
        [JsonProperty("xml")] public string Xml { get; set; }
        [JsonProperty("paragraph_index")] public int? ParagraphIndex { get; set; }
        [JsonProperty("bookmark")] public string Bookmark { get; set; }
        [JsonProperty("start")] public int? Start { get; set; }
        [JsonProperty("end")] public int? End { get; set; }
    }

    /// <summary>insert_xml 结果。</summary>
    public sealed class InsertXmlResult
    {
        [JsonProperty("inserted")] public bool Inserted { get; set; }
        [JsonProperty("paragraph_count")] public int ParagraphCount { get; set; }
        [JsonProperty("text")] public string Text { get; set; }
    }

    // ============================== 服务契约扩展 ==============================

    public partial interface IWordService
    {
        ReplaceRangeResult ReplaceRange(ReplaceRangeRequest request);
        InsertXmlResult InsertXml(InsertXmlRequest request);
    }

    // ============================== 服务实现 ==============================

    public sealed partial class WordService
    {
        public ReplaceRangeResult ReplaceRange(ReplaceRangeRequest request)
        {
            return Mutate("替换字符区间", () => WithScreenUpdating(() =>
            {
                var doc = GetActiveDocumentOrThrow();
                if (request == null)
                {
                    throw new McpToolException(McpErrorCodes.InvalidParams, "缺少参数");
                }

                var targets = new List<ReplaceRangeItem>();
                if (request.Ranges != null && request.Ranges.Count > 0)
                {
                    targets.AddRange(request.Ranges);
                }
                else
                {
                    if (string.IsNullOrEmpty(request.Text) &&
                        !request.ParagraphIndex.HasValue &&
                        string.IsNullOrWhiteSpace(request.Bookmark))
                    {
                        throw new McpToolException(McpErrorCodes.InvalidParams,
                            "必须提供 paragraph_index/bookmark + text，或 ranges");
                    }

                    var index = ResolveParagraphIndex(doc, request.ParagraphIndex, request.Bookmark);
                    targets.Add(new ReplaceRangeItem
                    {
                        ParagraphIndex = index,
                        Start = request.Start,
                        End = request.End,
                        Text = request.Text ?? string.Empty,
                    });
                }

                // 默认倒序处理，避免同一段内前面的替换导致后面的字符偏移
                if (request.ReverseOrder ?? true)
                {
                    targets.Sort((a, b) =>
                    {
                        var paragraphCompare = b.ParagraphIndex.CompareTo(a.ParagraphIndex);
                        if (paragraphCompare != 0)
                        {
                            return paragraphCompare;
                        }

                        return (b.Start ?? 0).CompareTo(a.Start ?? 0);
                    });
                }

                var applied = 0;
                foreach (var target in targets)
                {
                    if (target == null)
                    {
                        continue;
                    }

                    ApplyRangeReplacement(doc, target, request.PreserveFormat ?? true);
                    applied++;
                }

                return new ReplaceRangeResult
                {
                    AppliedCount = applied,
                    ParagraphCount = doc.Paragraphs.Count,
                    Message = $"已替换 {applied} 个字符区间",
                };
            }));
        }

        public InsertXmlResult InsertXml(InsertXmlRequest request)
        {
            return Mutate("插入XML", () => WithScreenUpdating(() =>
            {
                var doc = GetActiveDocumentOrThrow();
                if (request == null || string.IsNullOrWhiteSpace(request.Xml))
                {
                    throw new McpToolException(McpErrorCodes.InvalidParams, "缺少必填参数：xml");
                }

                var index = ResolveParagraphIndex(doc, request.ParagraphIndex, request.Bookmark);
                var p = GetParagraphOrThrow(doc, index);
                var length = Math.Max(0, p.Range.End - p.Range.Start - 1);
                var start = request.Start ?? length;
                var end = request.End ?? start;
                if (start < 0 || end < start || end > length)
                {
                    throw new McpToolException(McpErrorCodes.InvalidParams,
                        $"段落 {index} 的 start/end 超出范围（文本长度 {length}）");
                }

                object rangeStart = p.Range.Start + start;
                object rangeEnd = p.Range.Start + end;
                Range range = null;
                try
                {
                    range = doc.Range(ref rangeStart, ref rangeEnd);
                    object transform = Type.Missing;
                    try
                    {
                        range.InsertXML(request.Xml, ref transform);
                    }
                    catch (Exception ex)
                    {
                        throw new McpToolException(McpErrorCodes.OperationFailed,
                            "插入XML失败：Range.InsertXML 只接受 Word 2003 WordML" +
                            "（根节点 <w:wordDocument xmlns:w=\"http://schemas.microsoft.com/office/word/2003/wordml\">）；" +
                            "公式请用 insert_equation。原始错误：" + ex.Message);
                    }

                    return new InsertXmlResult
                    {
                        Inserted = true,
                        ParagraphCount = doc.Paragraphs.Count,
                        Text = TrimParagraphText(SafeRead(() => range.Text)),
                    };
                }
                finally
                {
                    TryRelease(range);
                }
            }));
        }

        private static void ApplyRangeReplacement(Document doc, ReplaceRangeItem target, bool preserveFormat)
        {
            var p = GetParagraphOrThrow(doc, target.ParagraphIndex);
            var textLength = Math.Max(0, p.Range.End - p.Range.Start - 1);
            var start = target.Start ?? 0;
            var end = target.End ?? textLength;
            if (start < 0 || end < start || end > textLength)
            {
                throw new McpToolException(McpErrorCodes.InvalidParams,
                    $"段落 {target.ParagraphIndex} 的 start/end 超出范围（文本长度 {textLength}，" +
                    $"要求 0 <= start <= end <= {textLength}）");
            }

            SetTextStyleRequest sourceStyle = null;
            if (preserveFormat)
            {
                sourceStyle = CaptureRunStyle(doc, p, start, end);
            }

            object rangeStart = p.Range.Start + start;
            object rangeEnd = p.Range.Start + end;
            var replacement = target.Text ?? string.Empty;
            Range range = null;
            Range newRange = null;
            try
            {
                range = doc.Range(ref rangeStart, ref rangeEnd);
                if (start == end && replacement.Length > 0)
                {
                    range.InsertAfter(replacement);
                }
                else
                {
                    range.Text = replacement;
                }

                if (sourceStyle != null && replacement.Length > 0)
                {
                    object newStart = p.Range.Start + start;
                    object newEnd = (int)newStart + replacement.Length;
                    newRange = doc.Range(ref newStart, ref newEnd);
                    ApplyFont(newRange, sourceStyle);
                }
            }
            finally
            {
                TryRelease(newRange);
                TryRelease(range);
            }
        }

        private static SetTextStyleRequest CaptureRunStyle(Document doc, Paragraph paragraph, int start, int end)
        {
            Range source = null;
            try
            {
                var textLength = Math.Max(0, paragraph.Range.End - paragraph.Range.Start - 1);
                int sourceStart;
                int sourceEnd;
                if (end > start)
                {
                    sourceStart = start;
                    sourceEnd = start + 1;
                }
                else if (start > 0)
                {
                    sourceStart = start - 1;
                    sourceEnd = start;
                }
                else if (textLength > 0)
                {
                    sourceStart = 0;
                    sourceEnd = 1;
                }
                else
                {
                    return null;
                }

                object rangeStart = paragraph.Range.Start + sourceStart;
                object rangeEnd = paragraph.Range.Start + sourceEnd;
                source = doc.Range(ref rangeStart, ref rangeEnd);
                var font = source.Font;
                var style = new SetTextStyleRequest();

                var name = SafeRead(() => font.Name);
                if (!string.IsNullOrWhiteSpace(name))
                {
                    style.FontName = name;
                }

                var size = SafeRead(() => (int)font.Size);
                if (size != WdUndefinedValue && size > 0)
                {
                    style.FontSize = size;
                }

                style.Bold = SafeRead(() => ToNullableBool(font.Bold));
                style.Italic = SafeRead(() => ToNullableBool(font.Italic));
                var underline = SafeRead(() => (int)font.Underline);
                if (underline != WdUndefinedValue)
                {
                    style.Underline = underline != (int)WdUnderline.wdUnderlineNone;
                }

                return style;
            }
            catch
            {
                return null;
            }
            finally
            {
                TryRelease(source);
            }
        }
    }
}
