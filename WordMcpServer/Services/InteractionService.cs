using System;
using System.Collections.Generic;
using System.Drawing;
using System.Linq;
using System.Text;
using System.Xml.Linq;
using Microsoft.Office.Interop.Word;
using Newtonsoft.Json;
using WordMcpServer.Mcp;
using WordMcpServer.Mcp.Tools;

namespace WordMcpServer.Services
{
    // ============================== 交互 / 颜色 DTO ==============================

    /// <summary>find_highlighted_text 请求。</summary>
    public sealed class FindHighlightedTextRequest
    {
        public string Color { get; set; } = "yellow";

        /// <summary>highlight / shading / both。</summary>
        public string Kind { get; set; } = "highlight";
        public int? StartParagraph { get; set; }
        public int? EndParagraph { get; set; }
        public int? MaxResults { get; set; } = 100;
        public int? MaxChars { get; set; } = 20000;
        public int? ContextChars { get; set; } = 30;
    }

    /// <summary>带颜色的文字区间。</summary>
    public sealed class ColoredTextMatch
    {
        [JsonProperty("paragraph_index")] public int ParagraphIndex { get; set; }
        [JsonProperty("start")] public int Start { get; set; }
        [JsonProperty("end")] public int End { get; set; }
        [JsonProperty("text")] public string Text { get; set; }
        [JsonProperty("type")] public string Type { get; set; }
        [JsonProperty("color")] public string Color { get; set; }
        [JsonProperty("page")] public int Page { get; set; }
        [JsonProperty("context")] public string Context { get; set; }
    }

    /// <summary>find_highlighted_text 结果。</summary>
    public sealed class FindHighlightedTextResult
    {
        [JsonProperty("color")] public string Color { get; set; }
        [JsonProperty("kind")] public string Kind { get; set; }
        [JsonProperty("match_count")] public int MatchCount { get; set; }
        [JsonProperty("truncated")] public bool Truncated { get; set; }
        [JsonProperty("scanned_paragraphs")] public int ScannedParagraphs { get; set; }
        [JsonProperty("scanned_chars")] public int ScannedChars { get; set; }
        [JsonProperty("matches")] public List<ColoredTextMatch> Matches { get; set; } = new List<ColoredTextMatch>();
        [JsonProperty("message")] public string Message { get; set; }
    }

    /// <summary>get_active_context 请求。</summary>
    public sealed class ActiveContextRequest
    {
        public int? Before { get; set; } = 2;
        public int? After { get; set; } = 2;
        public int? MaxTextChars { get; set; } = 120;
        public bool? IncludeRuns { get; set; }
        public bool? IncludeComments { get; set; } = true;
        public bool? IncludeRevisions { get; set; } = true;
        public bool? IncludeHighlights { get; set; } = true;
    }

    /// <summary>上下文中相邻段落的轻量摘要。</summary>
    public sealed class ContextParagraph
    {
        [JsonProperty("paragraph_index")] public int ParagraphIndex { get; set; }
        [JsonProperty("text")] public string Text { get; set; }
        [JsonProperty("style")] public string Style { get; set; }
        [JsonProperty("page")] public int Page { get; set; }
        [JsonProperty("highlight")] public string Highlight { get; set; }
        [JsonProperty("in_table")] public bool InTable { get; set; }
        [JsonProperty("has_image")] public bool HasImage { get; set; }
        [JsonProperty("has_equation")] public bool HasEquation { get; set; }
    }

    /// <summary>get_active_context 结果。</summary>
    public sealed class ActiveContextResult
    {
        [JsonProperty("selection")] public SelectionInfo Selection { get; set; }
        [JsonProperty("paragraph_index")] public int ParagraphIndex { get; set; }
        [JsonProperty("paragraph")] public ParagraphDetail Paragraph { get; set; }
        [JsonProperty("before")] public List<ContextParagraph> Before { get; set; } = new List<ContextParagraph>();
        [JsonProperty("after")] public List<ContextParagraph> After { get; set; } = new List<ContextParagraph>();
        [JsonProperty("comments")] public List<CommentInfo> Comments { get; set; } = new List<CommentInfo>();
        [JsonProperty("revisions")] public List<RevisionInfo> Revisions { get; set; } = new List<RevisionInfo>();
        [JsonProperty("highlights")] public List<ColoredTextMatch> Highlights { get; set; } = new List<ColoredTextMatch>();
        [JsonProperty("paragraph_count")] public int ParagraphCount { get; set; }
        [JsonProperty("message")] public string Message { get; set; }
    }

    /// <summary>select_range 请求。</summary>
    public sealed class SelectRangeRequest
    {
        public int? ParagraphIndex { get; set; }
        public int? Start { get; set; }
        public int? End { get; set; }
        public int? StartParagraph { get; set; }
        public int? EndParagraph { get; set; }
        public string Bookmark { get; set; }
        public bool? Scroll { get; set; } = true;
    }

    /// <summary>preview_edits 的单条修改。</summary>
    public sealed class PreviewEditItem
    {
        public int? ParagraphIndex { get; set; }
        public string Bookmark { get; set; }
        public int? Start { get; set; }
        public int? End { get; set; }
        public string Text { get; set; }
    }

    /// <summary>preview_edits 请求。</summary>
    public sealed class PreviewEditsRequest
    {
        public List<PreviewEditItem> Edits { get; set; }
        public int? ContextChars { get; set; } = 40;
    }

    /// <summary>单条修改预览。</summary>
    public sealed class PreviewEditChange
    {
        [JsonProperty("index")] public int Index { get; set; }
        [JsonProperty("paragraph_index")] public int ParagraphIndex { get; set; }
        [JsonProperty("start")] public int Start { get; set; }
        [JsonProperty("end")] public int End { get; set; }
        [JsonProperty("before")] public string Before { get; set; }
        [JsonProperty("after")] public string After { get; set; }
        [JsonProperty("context_before")] public string ContextBefore { get; set; }
        [JsonProperty("context_after")] public string ContextAfter { get; set; }
        [JsonProperty("delta_chars")] public int DeltaChars { get; set; }
        [JsonProperty("warning")] public string Warning { get; set; }
    }

    /// <summary>preview_edits 结果。</summary>
    public sealed class PreviewEditsResult
    {
        [JsonProperty("edit_count")] public int EditCount { get; set; }
        [JsonProperty("has_conflicts")] public bool HasConflicts { get; set; }
        [JsonProperty("changes")] public List<PreviewEditChange> Changes { get; set; } = new List<PreviewEditChange>();
        [JsonProperty("message")] public string Message { get; set; }
    }

    // ============================== 服务契约扩展 ==============================

    public partial interface IWordService
    {
        FindHighlightedTextResult FindHighlightedText(FindHighlightedTextRequest request);
        ActiveContextResult GetActiveContext(ActiveContextRequest request);
        SelectionInfo SelectRange(SelectRangeRequest request);
        PreviewEditsResult PreviewEdits(PreviewEditsRequest request);
    }

    // ============================== 服务实现 ==============================

    public sealed partial class WordService
    {
        private const int WordAutoShading = unchecked((int)0xFF000000);

        public FindHighlightedTextResult FindHighlightedText(FindHighlightedTextRequest request)
        {
            return Run("查找彩色文字", () =>
            {
                var doc = GetActiveDocumentOrThrow();
                var req = request ?? new FindHighlightedTextRequest();
                var kind = NormalizeColorKind(req.Kind);
                var color = string.IsNullOrWhiteSpace(req.Color) ? "yellow" : req.Color.Trim();
                var maxResults = Math.Max(1, Math.Min(req.MaxResults ?? 100, 500));
                var maxChars = Math.Max(100, Math.Min(req.MaxChars ?? 20000, 200000));
                var contextChars = Math.Max(0, Math.Min(req.ContextChars ?? 30, 500));
                var total = doc.Paragraphs.Count;
                var startParagraph = Math.Max(1, req.StartParagraph ?? 1);
                var endParagraph = Math.Min(total, req.EndParagraph ?? total);
                if (endParagraph < startParagraph)
                {
                    var tmp = startParagraph;
                    startParagraph = endParagraph;
                    endParagraph = tmp;
                }
                if (startParagraph < 1 || endParagraph < 1)
                {
                    throw new McpToolException(McpErrorCodes.ParagraphOutOfRange, "段落范围无效");
                }

                var result = new FindHighlightedTextResult
                {
                    Color = color,
                    Kind = kind,
                    ScannedParagraphs = Math.Max(0, endParagraph - startParagraph + 1),
                };

                var requestedArgb = TryParseColorArgb(color);
                if (kind == "highlight" || kind == "both")
                {
                    Range range = null;
                    try
                    {
                        range = ResolveParagraphRange(doc, startParagraph, endParagraph);
                        FindHighlightsInRange(doc, range, color, requestedArgb, contextChars,
                            maxResults, result);
                    }
                    finally
                    {
                        TryRelease(range);
                    }
                }

                if ((kind == "shading" || kind == "both") && !result.Truncated)
                {
                    FindShadingInRange(doc, startParagraph, endParagraph, requestedArgb, contextChars,
                        maxResults, maxChars, result);
                }

                result.MatchCount = result.Matches.Count;
                result.Matches = result.Matches
                    .OrderBy(m => m.ParagraphIndex)
                    .ThenBy(m => m.Start)
                    .ThenBy(m => m.Type)
                    .ToList();
                result.Message = result.MatchCount == 0
                    ? $"未找到 {color} 的 {kind} 文字。"
                    : $"找到 {result.MatchCount} 个匹配；start/end 为段内字符偏移，可直接传给 replace_range。";
                return result;
            });
        }

        private static void FindHighlightsInRange(
            Document doc,
            Range range,
            string color,
            int? requestedArgb,
            int contextChars,
            int maxResults,
            FindHighlightedTextResult result)
        {
            Find find = null;
            try
            {
                find = range.Find;
                find.ClearFormatting();
                find.Text = string.Empty;
                find.Highlight = -1;
                find.Forward = true;
                find.Wrap = WdFindWrap.wdFindStop;
                find.MatchCase = false;
                find.MatchWildcards = false;

                object missing = Type.Missing;
                var lastStart = -1;
                var lastEnd = -1;
                while (find.Execute(ref missing, ref missing, ref missing, ref missing, ref missing,
                    ref missing, ref missing, ref missing, ref missing, ref missing, ref missing,
                    ref missing, ref missing, ref missing, ref missing))
                {
                    var start = range.Start;
                    var end = range.End;
                    if (start == lastStart && end == lastEnd)
                    {
                        break;
                    }

                    lastStart = start;
                    lastEnd = end;
                    var actualIndex = SafeRead(() => range.HighlightColorIndex);
                    var actualName = SafeRead(() => DescribeHighlight(actualIndex));
                    if (!HighlightMatches(actualIndex, actualName, color, requestedArgb))
                    {
                        continue;
                    }

                    var index = GetParagraphIndexAt(doc, start);
                    if (index < 1)
                    {
                        continue;
                    }

                    Paragraph paragraph = null;
                    try
                    {
                        paragraph = doc.Paragraphs[index];
                        var pRange = paragraph.Range;
                        var rawText = SafeRead(() => pRange.Text) ?? string.Empty;
                        var offsetStart = Math.Max(0, start - pRange.Start);
                        var offsetEnd = Math.Max(offsetStart, end - pRange.Start);
                        result.Matches.Add(new ColoredTextMatch
                        {
                            ParagraphIndex = index,
                            Start = offsetStart,
                            End = offsetEnd,
                            Text = CleanParagraphText(SafeRead(() => range.Text)),
                            Type = "highlight",
                            Color = actualName,
                            Page = SafeRead(() => (int)range.Information[WdInformation.wdActiveEndPageNumber]),
                            Context = BuildContext(rawText, offsetStart, offsetEnd, contextChars),
                        });
                    }
                    finally
                    {
                        TryRelease(paragraph);
                    }

                    if (result.Matches.Count >= maxResults)
                    {
                        result.Truncated = true;
                        break;
                    }
                }
            }
            finally
            {
                TryRelease(find);
            }
        }

        private static void FindShadingInRange(
            Document doc,
            int startParagraph,
            int endParagraph,
            int? requestedArgb,
            int contextChars,
            int maxResults,
            int maxChars,
            FindHighlightedTextResult result)
        {
            var scanned = 0;
            for (var index = startParagraph; index <= endParagraph; index++)
            {
                if (result.Matches.Count >= maxResults || scanned >= maxChars)
                {
                    result.Truncated = true;
                    break;
                }

                Paragraph paragraph = null;
                Range pRange = null;
                try
                {
                    paragraph = doc.Paragraphs[index];
                    pRange = paragraph.Range;
                    var rawText = SafeRead(() => pRange.Text) ?? string.Empty;
                    var textLength = Math.Max(0, rawText.Length - 1);
                    if (textLength == 0)
                    {
                        continue;
                    }

                    var xmlFill = GetParagraphShadingFill(pRange);
                    var wholeColor = SafeRead(() => (int)paragraph.Shading.BackgroundPatternColor);
                    if (wholeColor == WordAutoShading)
                    {
                        wholeColor = SafeRead(() => (int)pRange.Shading.BackgroundPatternColor);
                    }
                    if ((xmlFill != null && FillMatches(xmlFill, requestedArgb)) ||
                        (xmlFill == null && ShadingMatches(wholeColor, requestedArgb)))
                    {
                        result.Matches.Add(new ColoredTextMatch
                        {
                            ParagraphIndex = index,
                            Start = 0,
                            End = textLength,
                            Text = CleanParagraphText(rawText),
                            Type = "shading",
                            Color = xmlFill == null ? WdColorToHex((WdColor)wholeColor) : "#" + xmlFill.ToUpperInvariant(),
                            Page = SafeRead(() => (int)pRange.Information[WdInformation.wdActiveEndPageNumber]),
                            Context = BuildContext(rawText, 0, textLength, contextChars),
                        });
                        scanned += textLength;
                        continue;
                    }

                    var charCount = SafeRead(() => pRange.Characters.Count);
                    var spanStart = -1;
                    var spanColor = 0;
                    var spanText = new StringBuilder();
                    for (var charIndex = 1; charIndex <= charCount; charIndex++)
                    {
                        if (scanned >= maxChars || result.Matches.Count >= maxResults)
                        {
                            result.Truncated = true;
                            break;
                        }

                        Range character = null;
                        try
                        {
                            character = pRange.Characters[charIndex];
                            var ch = SafeRead(() => character.Text) ?? string.Empty;
                            var shadingColor = SafeRead(() => (int)character.Shading.BackgroundPatternColor);
                            var match = ch.Length > 0 && ch != "\r" && ch != "\a" &&
                                        ShadingMatches(shadingColor, requestedArgb);
                            var offset = SafeRead(() => character.Start) - pRange.Start;
                            if (match)
                            {
                                if (spanStart < 0)
                                {
                                    spanStart = offset;
                                    spanColor = shadingColor;
                                }

                                spanText.Append(ch);
                            }
                            else if (spanStart >= 0)
                            {
                                AddShadingMatch(result, index, pRange, rawText, spanStart,
                                    offset, spanText.ToString(), spanColor, contextChars);
                                spanStart = -1;
                                spanText.Clear();
                            }

                            scanned++;
                        }
                        finally
                        {
                            TryRelease(character);
                        }
                    }

                    if (spanStart >= 0)
                    {
                        AddShadingMatch(result, index, pRange, rawText, spanStart,
                            spanStart + spanText.Length, spanText.ToString(), spanColor, contextChars);
                    }
                }
                finally
                {
                    TryRelease(pRange);
                    TryRelease(paragraph);
                }
            }

            result.ScannedChars = scanned;
        }

        private static void AddShadingMatch(
            FindHighlightedTextResult result,
            int paragraphIndex,
            Range paragraphRange,
            string rawText,
            int start,
            int end,
            string text,
            int actualColor,
            int contextChars)
        {
            if (string.IsNullOrEmpty(text))
            {
                return;
            }

            var color = WdColorToHex((WdColor)actualColor);
            result.Matches.Add(new ColoredTextMatch
            {
                ParagraphIndex = paragraphIndex,
                Start = start,
                End = end,
                Text = text,
                Type = "shading",
                Color = color,
                Page = SafeRead(() => (int)paragraphRange.Information[WdInformation.wdActiveEndPageNumber]),
                Context = BuildContext(rawText, start, end, contextChars),
            });
        }

        private static bool HighlightMatches(
            WdColorIndex actualIndex,
            string actualName,
            string requestedColor,
            int? requestedArgb)
        {
            if (IsAnyColor(requestedColor))
            {
                return true;
            }

            if (string.Equals(actualName, "mixed", StringComparison.OrdinalIgnoreCase))
            {
                return false;
            }

            if (requestedArgb.HasValue)
            {
                var actualArgb = HighlightColorToArgb(actualIndex);
                return actualArgb.HasValue &&
                       (actualArgb.Value & 0xFFFFFF) == (requestedArgb.Value & 0xFFFFFF);
            }

            return string.Equals(actualName, NormalizeColorName(requestedColor),
                StringComparison.OrdinalIgnoreCase);
        }

        private static bool ShadingMatches(int actualValue, int? requestedArgb)
        {
            if (actualValue == WordAutoShading || actualValue == WdUndefinedValue)
            {
                return false;
            }

            if (!requestedArgb.HasValue)
            {
                return true;
            }

            return actualValue == (int)ArgbToWdColor(requestedArgb.Value);
        }

        private static string NormalizeColorKind(string kind)
        {
            var value = (kind ?? "highlight").Trim().ToLowerInvariant();
            if (value != "highlight" && value != "shading" && value != "both")
            {
                throw new McpToolException(McpErrorCodes.InvalidParams,
                    "kind 必须是 highlight / shading / both");
            }

            return value;
        }

        private static string NormalizeColorName(string color)
        {
            var value = (color ?? string.Empty).Trim().ToLowerInvariant();
            return value == "green" ? "bright-green" : value;
        }

        private static bool IsAnyColor(string color)
        {
            var value = (color ?? string.Empty).Trim();
            return value.Length == 0 || string.Equals(value, "any", StringComparison.OrdinalIgnoreCase) ||
                   string.Equals(value, "all", StringComparison.OrdinalIgnoreCase);
        }

        private static int? TryParseColorArgb(string color)
        {
            if (IsAnyColor(color))
            {
                return null;
            }

            var value = color.Trim();
            if (value.StartsWith("#", StringComparison.Ordinal))
            {
                var hex = value.Substring(1);
                int parsed;
                if ((hex.Length == 6 && int.TryParse(hex, System.Globalization.NumberStyles.HexNumber, null, out parsed)) ||
                    (hex.Length == 8 && int.TryParse(hex, System.Globalization.NumberStyles.HexNumber, null, out parsed)))
                {
                    return hex.Length == 6 ? unchecked((int)0xFF000000) | parsed : parsed;
                }
            }

            var known = System.Drawing.Color.FromName(value);
            if (known.IsKnownColor)
            {
                return known.ToArgb();
            }

            switch (value.ToLowerInvariant())
            {
                case "yellow": return unchecked((int)0xFFFFFF00);
                case "bright-green": return unchecked((int)0xFF00FF00);
                case "turquoise": return unchecked((int)0xFF00FFFF);
                case "pink": return unchecked((int)0xFFFF00FF);
                case "blue": return unchecked((int)0xFF0000FF);
                case "red": return unchecked((int)0xFFFF0000);
                case "dark-blue": return unchecked((int)0xFF000080);
                case "teal": return unchecked((int)0xFF008080);
                case "dark-green": return unchecked((int)0xFF008000);
                case "violet": return unchecked((int)0xFF800080);
                case "dark-red": return unchecked((int)0xFF800000);
                case "dark-yellow": return unchecked((int)0xFF808000);
                case "gray":
                case "gray-50": return unchecked((int)0xFF808080);
                case "gray-25": return unchecked((int)0xFFC0C0C0);
                case "black": return unchecked((int)0xFF000000);
                case "white": return unchecked((int)0xFFFFFFFF);
                default: return null;
            }
        }

        private static int? HighlightColorToArgb(WdColorIndex index)
        {
            switch (index)
            {
                case WdColorIndex.wdYellow: return unchecked((int)0xFFFFFF00);
                case WdColorIndex.wdBrightGreen: return unchecked((int)0xFF00FF00);
                case WdColorIndex.wdTurquoise: return unchecked((int)0xFF00FFFF);
                case WdColorIndex.wdPink: return unchecked((int)0xFFFF00FF);
                case WdColorIndex.wdBlue: return unchecked((int)0xFF0000FF);
                case WdColorIndex.wdRed: return unchecked((int)0xFFFF0000);
                case WdColorIndex.wdDarkBlue: return unchecked((int)0xFF000080);
                case WdColorIndex.wdTeal: return unchecked((int)0xFF008080);
                case WdColorIndex.wdGreen: return unchecked((int)0xFF008000);
                case WdColorIndex.wdViolet: return unchecked((int)0xFF800080);
                case WdColorIndex.wdDarkRed: return unchecked((int)0xFF800000);
                case WdColorIndex.wdDarkYellow: return unchecked((int)0xFF808000);
                case WdColorIndex.wdGray50: return unchecked((int)0xFF808080);
                case WdColorIndex.wdGray25: return unchecked((int)0xFFC0C0C0);
                case WdColorIndex.wdBlack: return unchecked((int)0xFF000000);
                case WdColorIndex.wdWhite: return unchecked((int)0xFFFFFFFF);
                default: return null;
            }
        }

        private static Range ResolveParagraphRange(Document doc, int startParagraph, int endParagraph)
        {
            GetParagraphOrThrow(doc, startParagraph);
            GetParagraphOrThrow(doc, endParagraph);
            object start = doc.Paragraphs[startParagraph].Range.Start;
            object end = doc.Paragraphs[endParagraph].Range.End;
            return doc.Range(ref start, ref end);
        }

        private static string GetParagraphShadingFill(Range paragraphRange)
        {
            try
            {
                var xml = paragraphRange.WordOpenXML;
                if (string.IsNullOrWhiteSpace(xml))
                {
                    return null;
                }

                XNamespace w = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
                var document = XDocument.Parse(xml);
                var paragraphProperties = document.Descendants(w + "pPr").FirstOrDefault();
                var shading = paragraphProperties?.Element(w + "shd");
                var fill = shading?.Attribute(w + "fill")?.Value;
                if (string.IsNullOrWhiteSpace(fill) ||
                    string.Equals(fill, "auto", StringComparison.OrdinalIgnoreCase))
                {
                    return null;
                }

                return fill;
            }
            catch
            {
                return null;
            }
        }

        private static bool FillMatches(string fill, int? requestedArgb)
        {
            if (string.IsNullOrWhiteSpace(fill) ||
                string.Equals(fill, "auto", StringComparison.OrdinalIgnoreCase))
            {
                return false;
            }

            if (!requestedArgb.HasValue)
            {
                return true;
            }

            var target = requestedArgb.Value;
            var r = ((target >> 16) & 0xFF).ToString("X2");
            var g = ((target >> 8) & 0xFF).ToString("X2");
            var b = (target & 0xFF).ToString("X2");
            return string.Equals(fill, r + g + b, StringComparison.OrdinalIgnoreCase);
        }
        private static string BuildContext(string rawText, int start, int end, int contextChars)
        {
            if (string.IsNullOrEmpty(rawText) || contextChars <= 0)
            {
                return null;
            }

            var from = Math.Max(0, start - contextChars);
            var to = Math.Min(rawText.Length, end + contextChars);
            return BuildContextSlice(rawText, from, to);
        }

        private static string BuildContextSlice(string rawText, int from, int to)
        {
            if (string.IsNullOrEmpty(rawText) || to <= from)
            {
                return null;
            }

            return rawText.Substring(from, to - from)
                .Replace("\r", " ")
                .Replace("\a", " ")
                .Replace("\f", " ")
                .Trim();
        }

        public ActiveContextResult GetActiveContext(ActiveContextRequest request)
        {
            return Run("读取当前上下文", () =>
            {
                var doc = GetActiveDocumentOrThrow();
                var req = request ?? new ActiveContextRequest();
                var total = doc.Paragraphs.Count;
                var selection = DescribeSelection(doc);
                var index = selection.ParagraphIndex;
                if (index < 1 || index > total)
                {
                    index = 1;
                }

                var beforeCount = Math.Max(0, Math.Min(req.Before ?? 2, 10));
                var afterCount = Math.Max(0, Math.Min(req.After ?? 2, 10));
                var maxText = Math.Max(0, Math.Min(req.MaxTextChars ?? 120, 1000));
                var contextStart = Math.Max(1, index - beforeCount);
                var contextEnd = Math.Min(total, index + afterCount);

                Paragraph current = null;
                ParagraphDetail currentDetail;
                try
                {
                    current = GetParagraphOrThrow(doc, index);
                    currentDetail = DescribeParagraphDetail(doc, current, index, req.IncludeRuns == true);
                }
                finally
                {
                    TryRelease(current);
                }

                var result = new ActiveContextResult
                {
                    Selection = selection,
                    ParagraphIndex = index,
                    Paragraph = currentDetail,
                    ParagraphCount = total,
                };

                for (var i = contextStart; i <= contextEnd; i++)
                {
                    if (i == index)
                    {
                        continue;
                    }

                    var item = DescribeContextParagraph(doc, i, maxText);
                    if (i < index)
                    {
                        result.Before.Add(item);
                    }
                    else
                    {
                        result.After.Add(item);
                    }
                }

                Range contextRange = null;
                try
                {
                    contextRange = ResolveParagraphRange(doc, contextStart, contextEnd);
                    if (req.IncludeComments ?? true)
                    {
                        foreach (var comment in ListComments())
                        {
                            if (comment.ScopeStart <= contextRange.End && comment.ScopeEnd >= contextRange.Start)
                            {
                                result.Comments.Add(comment);
                                if (result.Comments.Count >= 20)
                                {
                                    break;
                                }
                            }
                        }
                    }

                    if (req.IncludeRevisions ?? true)
                    {
                        foreach (var revision in ListRevisions())
                        {
                            if (revision.ParagraphIndex >= contextStart &&
                                revision.ParagraphIndex <= contextEnd)
                            {
                                result.Revisions.Add(revision);
                                if (result.Revisions.Count >= 20)
                                {
                                    break;
                                }
                            }
                        }
                    }

                    if (req.IncludeHighlights ?? true)
                    {
                        var highlightResult = FindHighlightedText(new FindHighlightedTextRequest
                        {
                            Color = "any",
                            Kind = "both",
                            StartParagraph = contextStart,
                            EndParagraph = contextEnd,
                            MaxResults = 20,
                            MaxChars = 5000,
                            ContextChars = 20,
                        });
                        result.Highlights = highlightResult.Matches;
                    }
                }
                finally
                {
                    TryRelease(contextRange);
                }

                result.Message = $"当前位于第 {selection.PageNumber} 页第 {index} 段；上下文段落 {contextStart}-{contextEnd}。";
                return result;
            });
        }

        private static ContextParagraph DescribeContextParagraph(Document doc, int index, int maxText)
        {
            Paragraph paragraph = null;
            try
            {
                paragraph = GetParagraphOrThrow(doc, index);
                var range = paragraph.Range;
                var text = TrimParagraphText(SafeRead(() => range.Text)) ?? string.Empty;
                if (maxText > 0 && text.Length > maxText)
                {
                    text = text.Substring(0, maxText);
                }

                return new ContextParagraph
                {
                    ParagraphIndex = index,
                    Text = text,
                    Style = SafeRead(() => ((Style)range.get_Style())?.NameLocal),
                    Page = SafeRead(() => (int)range.Information[WdInformation.wdActiveEndPageNumber]),
                    Highlight = SafeRead(() => DescribeHighlight(range.HighlightColorIndex)),
                    InTable = SafeRead(() => (bool)range.Information[WdInformation.wdWithInTable]),
                    HasImage = SafeRead(() => range.InlineShapes.Count) > 0,
                    HasEquation = SafeRead(() => range.OMaths.Count) > 0,
                };
            }
            finally
            {
                TryRelease(paragraph);
            }
        }

        public SelectionInfo SelectRange(SelectRangeRequest request)
        {
            return Run("选中范围", () =>
            {
                var doc = GetActiveDocumentOrThrow();
                var req = request ?? new SelectRangeRequest();
                Range range = null;
                try
                {
                    if (!string.IsNullOrWhiteSpace(req.Bookmark))
                    {
                        var name = req.Bookmark.Trim();
                        if (!doc.Bookmarks.Exists(name))
                        {
                            throw new McpToolException(McpErrorCodes.BookmarkNotFound, $"书签不存在：{name}");
                        }

                        Bookmark bookmark = null;
                        try
                        {
                            bookmark = doc.Bookmarks[name];
                            range = bookmark.Range;
                        }
                        finally
                        {
                            TryRelease(bookmark);
                        }
                    }
                    else if (req.StartParagraph.HasValue || req.EndParagraph.HasValue)
                    {
                        var start = req.StartParagraph ?? req.EndParagraph.Value;
                        var end = req.EndParagraph ?? start;
                        if (end < start)
                        {
                            var tmp = start;
                            start = end;
                            end = tmp;
                        }

                        range = ResolveParagraphRange(doc, start, end);
                    }
                    else
                    {
                        var index = req.ParagraphIndex ?? 1;
                        var paragraph = GetParagraphOrThrow(doc, index);
                        try
                        {
                            var textLength = Math.Max(0, paragraph.Range.End - paragraph.Range.Start - 1);
                            var startOffset = req.Start ?? 0;
                            var endOffset = req.End ?? textLength;
                            if (startOffset < 0 || endOffset < startOffset || endOffset > textLength)
                            {
                                throw new McpToolException(McpErrorCodes.InvalidParams,
                                    $"段落 {index} 的 start/end 超出范围（文本长度 {textLength}）");
                            }

                            object startObj = paragraph.Range.Start + startOffset;
                            object endObj = paragraph.Range.Start + endOffset;
                            range = doc.Range(ref startObj, ref endObj);
                        }
                        finally
                        {
                            TryRelease(paragraph);
                        }
                    }

                    var selection = _app.Selection;
                    selection.SetRange(range.Start, range.End);
                    if (req.Scroll ?? true)
                    {
                        try
                        {
                            object target = selection.Range;
                            object startAfter = true;
                            _app.ActiveWindow.ScrollIntoView(target, ref startAfter);
                        }
                        catch
                        {
                            // 滚动失败不影响选中
                        }
                    }

                    return DescribeSelection(doc);
                }
                finally
                {
                    TryRelease(range);
                }
            });
        }

        public PreviewEditsResult PreviewEdits(PreviewEditsRequest request)
        {
            return Run("预览修改", () =>
            {
                var doc = GetActiveDocumentOrThrow();
                if (request == null || request.Edits == null || request.Edits.Count == 0)
                {
                    throw new McpToolException(McpErrorCodes.InvalidParams, "缺少必填参数：edits");
                }

                var contextChars = Math.Max(0, Math.Min(request.ContextChars ?? 40, 500));
                var result = new PreviewEditsResult();
                var index = 0;
                foreach (var edit in request.Edits)
                {
                    index++;
                    if (edit == null)
                    {
                        continue;
                    }

                    var paragraphIndex = ResolveParagraphIndex(doc, edit.ParagraphIndex, edit.Bookmark);
                    Paragraph paragraph = null;
                    try
                    {
                        paragraph = GetParagraphOrThrow(doc, paragraphIndex);
                        var rawText = SafeRead(() => paragraph.Range.Text) ?? string.Empty;
                        var textLength = Math.Max(0, rawText.Length - 1);
                        var start = edit.Start ?? 0;
                        var end = edit.End ?? textLength;
                        if (start < 0 || end < start || end > textLength)
                        {
                            throw new McpToolException(McpErrorCodes.InvalidParams,
                                $"第 {index} 处修改的 start/end 超出段落 {paragraphIndex} 的文本长度 {textLength}");
                        }

                        var before = rawText.Substring(start, end - start);
                        var after = edit.Text ?? string.Empty;
                        var beforeContext = BuildContextSlice(rawText, Math.Max(0, start - contextChars), start);
                        var afterContext = BuildContextSlice(rawText, end, Math.Min(rawText.Length, end + contextChars));
                        result.Changes.Add(new PreviewEditChange
                        {
                            Index = index,
                            ParagraphIndex = paragraphIndex,
                            Start = start,
                            End = end,
                            Before = CleanParagraphText(before),
                            After = after,
                            ContextBefore = beforeContext,
                            ContextAfter = afterContext,
                            DeltaChars = after.Length - (end - start),
                        });
                    }
                    finally
                    {
                        TryRelease(paragraph);
                    }
                }

                MarkPreviewConflicts(result);
                result.EditCount = result.Changes.Count;
                result.HasConflicts = result.Changes.Any(c => !string.IsNullOrEmpty(c.Warning));
                result.Message = result.HasConflicts
                    ? "预览完成，但存在重叠区间；建议合并冲突后再执行。"
                    : "预览完成，未修改文档；确认后可把相同区间提交给 replace_range。";
                return result;
            });
        }

        private static void MarkPreviewConflicts(PreviewEditsResult result)
        {
            var grouped = result.Changes
                .GroupBy(c => c.ParagraphIndex)
                .Where(g => g.Count() > 1);
            foreach (var group in grouped)
            {
                var ordered = group.OrderBy(c => c.Start).ThenBy(c => c.End).ToList();
                for (var i = 1; i < ordered.Count; i++)
                {
                    if (ordered[i].Start < ordered[i - 1].End)
                    {
                        const string warning = "与另一处修改区间重叠";
                        ordered[i].Warning = warning;
                        ordered[i - 1].Warning = warning;
                    }
                }
            }
        }
    }
}
