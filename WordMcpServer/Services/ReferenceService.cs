using System;
using System.Collections.Generic;
using System.Linq;
using Microsoft.Office.Interop.Word;
using Newtonsoft.Json;
using WordMcpServer.Mcp;
using WordMcpServer.Mcp.Tools;

namespace WordMcpServer.Services
{
    // ============================== 引用 / 跳转 DTO ==============================

    /// <summary>list_reference_targets 请求。</summary>
    public sealed class ListReferenceTargetsRequest
    {
        public bool? IncludeBookmarks { get; set; } = true;
        public bool? IncludeHeadings { get; set; } = true;
        public bool? IncludeCaptions { get; set; } = true;
        public bool? IncludeHidden { get; set; }
        public int? MaxItems { get; set; } = 200;
        public int? MaxTextChars { get; set; } = 100;
    }

    /// <summary>可跳转的引用目标。</summary>
    public sealed class ReferenceTargetInfo
    {
        [JsonProperty("target_type")] public string TargetType { get; set; }
        [JsonProperty("name")] public string Name { get; set; }
        [JsonProperty("bookmark")] public string Bookmark { get; set; }
        [JsonProperty("text")] public string Text { get; set; }
        [JsonProperty("paragraph_index")] public int ParagraphIndex { get; set; }
        [JsonProperty("page")] public int Page { get; set; }
        [JsonProperty("level")] public int? Level { get; set; }
        [JsonProperty("source")] public string Source { get; set; }
        [JsonProperty("hidden")] public bool Hidden { get; set; }
    }

    /// <summary>list_reference_targets 结果。</summary>
    public sealed class ListReferenceTargetsResult
    {
        [JsonProperty("bookmark_count")] public int BookmarkCount { get; set; }
        [JsonProperty("heading_count")] public int HeadingCount { get; set; }
        [JsonProperty("caption_count")] public int CaptionCount { get; set; }
        [JsonProperty("total_count")] public int TotalCount { get; set; }
        [JsonProperty("returned_count")] public int ReturnedCount { get; set; }
        [JsonProperty("truncated")] public bool Truncated { get; set; }
        [JsonProperty("targets")] public List<ReferenceTargetInfo> Targets { get; set; } = new List<ReferenceTargetInfo>();
        [JsonProperty("hint")] public string Hint { get; set; }
    }

    /// <summary>insert_reference_link 请求。</summary>
    public sealed class InsertReferenceLinkRequest
    {
        /// <summary>bookmark / paragraph / heading / caption。</summary>
        public string TargetType { get; set; } = "bookmark";
        public string Target { get; set; }
        public int? TargetParagraph { get; set; }
        public string BookmarkName { get; set; }
        public string DisplayText { get; set; }
        public string LinkKind { get; set; } = "hyperlink";
        public int? ParagraphIndex { get; set; }
        public string Position { get; set; } = "end";
    }

    /// <summary>insert_reference_link 结果。</summary>
    public sealed class ReferenceLinkResult
    {
        [JsonProperty("inserted")] public bool Inserted { get; set; }
        [JsonProperty("link_kind")] public string LinkKind { get; set; }
        [JsonProperty("target_type")] public string TargetType { get; set; }
        [JsonProperty("bookmark")] public string Bookmark { get; set; }
        [JsonProperty("display_text")] public string DisplayText { get; set; }
        [JsonProperty("paragraph_index")] public int ParagraphIndex { get; set; }
        [JsonProperty("link_index")] public int? LinkIndex { get; set; }
        [JsonProperty("hyperlink_count")] public int HyperlinkCount { get; set; }
        [JsonProperty("message")] public string Message { get; set; }
    }

    /// <summary>goto_reference 请求。</summary>
    public sealed class GotoReferenceRequest
    {
        public string Bookmark { get; set; }
        public string TargetType { get; set; }
        public string Target { get; set; }
        public int? ParagraphIndex { get; set; }
        public bool? Scroll { get; set; } = true;
    }

    /// <summary>goto_reference 结果。</summary>
    public sealed class GotoReferenceResult
    {
        [JsonProperty("selection")] public SelectionInfo Selection { get; set; }
        [JsonProperty("bookmark")] public string Bookmark { get; set; }
        [JsonProperty("paragraph_index")] public int ParagraphIndex { get; set; }
        [JsonProperty("message")] public string Message { get; set; }
    }

    // ============================== 服务契约扩展 ==============================

    public partial interface IWordService
    {
        ListReferenceTargetsResult ListReferenceTargets(ListReferenceTargetsRequest request);
        ReferenceLinkResult InsertReferenceLink(InsertReferenceLinkRequest request);
        GotoReferenceResult GotoReference(GotoReferenceRequest request);
    }

    // ============================== 服务实现 ==============================

    public sealed partial class WordService
    {
        public ListReferenceTargetsResult ListReferenceTargets(ListReferenceTargetsRequest request)
        {
            return Run("列出引用目标", () =>
            {
                var doc = GetActiveDocumentOrThrow();
                var req = request ?? new ListReferenceTargetsRequest();
                var includeBookmarks = req.IncludeBookmarks ?? true;
                var includeHeadings = req.IncludeHeadings ?? true;
                var includeCaptions = req.IncludeCaptions ?? true;
                var includeHidden = req.IncludeHidden == true;
                var maxItems = Math.Max(1, Math.Min(req.MaxItems ?? 200, 1000));
                var maxText = Math.Max(0, Math.Min(req.MaxTextChars ?? 100, 1000));
                var result = new ListReferenceTargetsResult();

                if (includeBookmarks)
                {
                    for (var i = 1; i <= doc.Bookmarks.Count; i++)
                    {
                        Bookmark bookmark = null;
                        try
                        {
                            bookmark = doc.Bookmarks[i];
                            var name = SafeRead(() => bookmark.Name);
                            if (string.IsNullOrWhiteSpace(name))
                            {
                                continue;
                            }

                            var hidden = name.StartsWith("_", StringComparison.Ordinal) ||
                                         name.StartsWith("\\", StringComparison.Ordinal);
                            if (hidden && !includeHidden)
                            {
                                continue;
                            }

                            var start = SafeRead(() => bookmark.Range.Start);
                            var page = SafeRead(() => (int)bookmark.Range.Information[WdInformation.wdActiveEndPageNumber]);
                            result.BookmarkCount++;
                            AddReferenceTarget(result, new ReferenceTargetInfo
                            {
                                TargetType = "bookmark",
                                Name = name,
                                Bookmark = name,
                                Text = Truncate(SafeRead(() => TrimParagraphText(bookmark.Range.Text)), maxText),
                                ParagraphIndex = GetParagraphIndexAt(doc, start),
                                Page = page,
                                Hidden = hidden,
                            }, maxItems);
                        }
                        finally
                        {
                            TryRelease(bookmark);
                        }
                    }
                }

                if (includeHeadings)
                {
                    var outline = GetDocumentOutline(Math.Max(maxItems, 500));
                    foreach (var item in outline.Items)
                    {
                        result.HeadingCount++;
                        AddReferenceTarget(result, new ReferenceTargetInfo
                        {
                            TargetType = "heading",
                            Name = null,
                            Bookmark = null,
                            Text = Truncate(item.Text, maxText),
                            ParagraphIndex = item.ParagraphIndex,
                            Page = GetParagraphPage(doc, item.ParagraphIndex),
                            Level = item.Level,
                            Source = item.Source,
                            Hidden = false,
                        }, maxItems);
                    }
                }

                if (includeCaptions)
                {
                    for (var i = 1; i <= doc.Paragraphs.Count; i++)
                    {
                        Paragraph paragraph = null;
                        try
                        {
                            paragraph = doc.Paragraphs[i];
                            var style = SafeRead(() => ((Style)paragraph.Range.get_Style())?.NameLocal) ?? string.Empty;
                            var text = TrimParagraphText(SafeRead(() => paragraph.Range.Text)) ?? string.Empty;
                            var isCaption = style.IndexOf("caption", StringComparison.OrdinalIgnoreCase) >= 0 ||
                                            style.IndexOf("题注", StringComparison.OrdinalIgnoreCase) >= 0 ||
                                            System.Text.RegularExpressions.Regex.IsMatch(text, @"^[图表]\s*[0-9一二三四五六七八九十]+");
                            if (!isCaption || string.IsNullOrWhiteSpace(text))
                            {
                                continue;
                            }

                            result.CaptionCount++;
                            AddReferenceTarget(result, new ReferenceTargetInfo
                            {
                                TargetType = "caption",
                                Name = null,
                                Bookmark = null,
                                Text = Truncate(text, maxText),
                                ParagraphIndex = i,
                                Page = SafeRead(() => (int)paragraph.Range.Information[WdInformation.wdActiveEndPageNumber]),
                                Hidden = false,
                            }, maxItems);
                        }
                        finally
                        {
                            TryRelease(paragraph);
                        }
                    }
                }

                result.TotalCount = result.BookmarkCount + result.HeadingCount + result.CaptionCount;
                result.ReturnedCount = result.Targets.Count;
                result.Truncated = result.TotalCount > result.ReturnedCount;
                result.Hint = result.Truncated
                    ? "结果已截断，请增大 max_items 或使用 include_* 缩小范围。"
                    : "targets 可直接用于 insert_reference_link / goto_reference。";
                return result;
            });
        }

        public ReferenceLinkResult InsertReferenceLink(InsertReferenceLinkRequest request)
        {
            return Mutate("插入可跳转引用", () => WithScreenUpdating(() =>
            {
                var doc = GetActiveDocumentOrThrow();
                if (request == null)
                {
                    throw new McpToolException(McpErrorCodes.InvalidParams, "缺少参数");
                }

                var linkKind = (request.LinkKind ?? "hyperlink").Trim().ToLowerInvariant();
                if (linkKind != "hyperlink" && linkKind != "ref" && linkKind != "ref-field")
                {
                    throw new McpToolException(McpErrorCodes.InvalidParams,
                        "link_kind 必须是 hyperlink / ref / ref-field");
                }

                var resolved = ResolveReferenceTarget(doc, request.TargetType, request.Target,
                    request.TargetParagraph);
                var bookmark = resolved.Bookmark;
                if (string.IsNullOrWhiteSpace(bookmark))
                {
                    bookmark = EnsureReferenceBookmark(doc, resolved.ParagraphIndex, request.BookmarkName,
                        resolved.TargetType);
                }

                var displayText = string.IsNullOrWhiteSpace(request.DisplayText)
                    ? resolved.Text
                    : request.DisplayText.Trim();
                if (string.IsNullOrWhiteSpace(displayText))
                {
                    displayText = request.Target ?? bookmark;
                }

                Range anchor = null;
                int paragraphIndex;
                try
                {
                    if (request.ParagraphIndex.HasValue)
                    {
                        paragraphIndex = request.ParagraphIndex.Value;
                        var position = (request.Position ?? "end").Trim().ToLowerInvariant();
                        if (position == "start")
                        {
                            var p = GetParagraphOrThrow(doc, paragraphIndex);
                            anchor = p.Range;
                            anchor.Collapse(WdCollapseDirection.wdCollapseStart);
                        }
                        else
                        {
                            anchor = GetParagraphEndRange(doc, paragraphIndex);
                        }
                    }
                    else
                    {
                        paragraphIndex = AddParagraphCore(doc, null, null);
                        anchor = doc.Paragraphs[paragraphIndex].Range;
                        anchor.Collapse(WdCollapseDirection.wdCollapseStart);
                    }

                    int? linkIndex = null;
                    if (linkKind == "hyperlink")
                    {
                        object address = string.Empty;
                        object subAddress = bookmark;
                        object screenTip = "跳转到：" + resolved.Text;
                        object textToDisplay = displayText;
                        object target = string.Empty;
                        var link = doc.Hyperlinks.Add(anchor, ref address, ref subAddress, ref screenTip,
                            ref textToDisplay, ref target);
                        linkIndex = FindHyperlinkIndex(doc, link);
                        TryRelease(link);
                    }
                    else
                    {
                        object fieldType = WdFieldType.wdFieldEmpty;
                        object code = $"REF {bookmark} \\h";
                        object preserveFormatting = false;
                        Field field = null;
                        try
                        {
                            field = doc.Fields.Add(anchor, ref fieldType, ref code, ref preserveFormatting);
                            field.Update();
                        }
                        finally
                        {
                            TryRelease(field);
                        }
                    }

                    return new ReferenceLinkResult
                    {
                        Inserted = true,
                        LinkKind = linkKind,
                        TargetType = resolved.TargetType,
                        Bookmark = bookmark,
                        DisplayText = displayText,
                        ParagraphIndex = paragraphIndex,
                        LinkIndex = linkIndex,
                        HyperlinkCount = doc.Hyperlinks.Count,
                        Message = linkKind == "hyperlink"
                            ? $"已插入内部超链接：{displayText} -> {bookmark}"
                            : $"已插入 REF \\h 可跳转域：{bookmark}（显示目标文本）",
                    };
                }
                finally
                {
                    TryRelease(anchor);
                }
            }));
        }

        public GotoReferenceResult GotoReference(GotoReferenceRequest request)
        {
            return Run("跳转到引用", () =>
            {
                var doc = GetActiveDocumentOrThrow();
                if (request == null)
                {
                    throw new McpToolException(McpErrorCodes.InvalidParams, "缺少参数");
                }

                Range range = null;
                Bookmark bookmark = null;
                string bookmarkName = null;
                int paragraphIndex = 0;
                try
                {
                    if (!string.IsNullOrWhiteSpace(request.Bookmark))
                    {
                        bookmarkName = request.Bookmark.Trim();
                        if (!doc.Bookmarks.Exists(bookmarkName))
                        {
                            throw new McpToolException(McpErrorCodes.BookmarkNotFound,
                                $"书签不存在：{bookmarkName}");
                        }

                        bookmark = doc.Bookmarks[bookmarkName];
                        range = bookmark.Range;
                        paragraphIndex = GetParagraphIndexAt(doc, range.Start);
                    }
                    else
                    {
                        var resolved = ResolveReferenceTarget(doc, request.TargetType, request.Target,
                            request.ParagraphIndex, false);
                        paragraphIndex = resolved.ParagraphIndex;
                        var paragraph = GetParagraphOrThrow(doc, paragraphIndex);
                        range = paragraph.Range;
                    }

                    var selection = _app.Selection;
                    selection.SetRange(range.Start, range.End);
                    if (request.Scroll ?? true)
                    {
                        try
                        {
                            object target = selection.Range;
                            object startAfter = true;
                            _app.ActiveWindow.ScrollIntoView(target, ref startAfter);
                        }
                        catch
                        {
                            // 滚动失败不影响跳转
                        }
                    }

                    return new GotoReferenceResult
                    {
                        Selection = DescribeSelection(doc),
                        Bookmark = bookmarkName,
                        ParagraphIndex = paragraphIndex,
                        Message = $"已跳转到第 {paragraphIndex} 段" +
                                  (string.IsNullOrEmpty(bookmarkName) ? "" : $"（书签 {bookmarkName}）"),
                    };
                }
                finally
                {
                    TryRelease(range);
                    TryRelease(bookmark);
                }
            });
        }

        private static void AddReferenceTarget(
            ListReferenceTargetsResult result,
            ReferenceTargetInfo target,
            int maxItems)
        {
            if (result.Targets.Count < maxItems)
            {
                result.Targets.Add(target);
            }
        }

        private static int GetParagraphPage(Document doc, int paragraphIndex)
        {
            if (paragraphIndex < 1 || paragraphIndex > doc.Paragraphs.Count)
            {
                return 0;
            }

            Paragraph paragraph = null;
            try
            {
                paragraph = doc.Paragraphs[paragraphIndex];
                return SafeRead(() => (int)paragraph.Range.Information[WdInformation.wdActiveEndPageNumber]);
            }
            finally
            {
                TryRelease(paragraph);
            }
        }

        private static string Truncate(string text, int maxChars)
        {
            if (string.IsNullOrEmpty(text))
            {
                return string.Empty;
            }

            text = text.Trim();
            return maxChars <= 0 || text.Length <= maxChars ? text : text.Substring(0, maxChars);
        }

        private static ResolvedReference ResolveReferenceTarget(
            Document doc,
            string targetType,
            string target,
            int? targetParagraph,
            bool createBookmark = true)
        {
            var type = string.IsNullOrWhiteSpace(targetType)
                ? "bookmark"
                : targetType.Trim().ToLowerInvariant();
            var value = (target ?? string.Empty).Trim();
            int paragraphIndex;
            string text;
            string bookmark = null;

            switch (type)
            {
                case "bookmark":
                    if (string.IsNullOrWhiteSpace(value) || !doc.Bookmarks.Exists(value))
                    {
                        throw new McpToolException(McpErrorCodes.BookmarkNotFound,
                            $"书签不存在：{value}");
                    }

                    Bookmark targetBookmark = null;
                    try
                    {
                        targetBookmark = doc.Bookmarks[value];
                        paragraphIndex = GetParagraphIndexAt(doc, targetBookmark.Range.Start);
                        text = TrimParagraphText(SafeRead(() => targetBookmark.Range.Text)) ?? value;
                        bookmark = value;
                    }
                    finally
                    {
                        TryRelease(targetBookmark);
                    }
                    break;

                case "paragraph":
                    paragraphIndex = targetParagraph ?? ParsePositiveInt(value, "target_paragraph");
                    GetParagraphOrThrow(doc, paragraphIndex);
                    text = TrimParagraphText(SafeRead(() => doc.Paragraphs[paragraphIndex].Range.Text)) ??
                           $"第 {paragraphIndex} 段";
                    break;

                case "heading":
                    paragraphIndex = targetParagraph ?? FindHeadingParagraph(doc, value);
                    if (paragraphIndex < 1)
                    {
                        throw new McpToolException(McpErrorCodes.TextNotFound,
                            $"未找到标题：{value}");
                    }

                    GetParagraphOrThrow(doc, paragraphIndex);
                    text = TrimParagraphText(SafeRead(() => doc.Paragraphs[paragraphIndex].Range.Text)) ?? value;
                    break;

                case "caption":
                    paragraphIndex = targetParagraph ?? FindCaptionParagraph(doc, value);
                    if (paragraphIndex < 1)
                    {
                        throw new McpToolException(McpErrorCodes.TextNotFound,
                            $"未找到题注：{value}");
                    }

                    GetParagraphOrThrow(doc, paragraphIndex);
                    text = TrimParagraphText(SafeRead(() => doc.Paragraphs[paragraphIndex].Range.Text)) ?? value;
                    break;

                default:
                    throw new McpToolException(McpErrorCodes.UnsupportedType,
                        "target_type 必须是 bookmark / paragraph / heading / caption");
            }

            return new ResolvedReference
            {
                TargetType = type,
                ParagraphIndex = paragraphIndex,
                Text = text,
                Bookmark = bookmark,
            };
        }

        private static int FindHeadingParagraph(Document doc, string target)
        {
            if (string.IsNullOrWhiteSpace(target))
            {
                return -1;
            }

            var wanted = target.Trim();
            for (var i = 1; i <= doc.Paragraphs.Count; i++)
            {
                Paragraph paragraph = null;
                try
                {
                    paragraph = doc.Paragraphs[i];
                    var level = GetOutlineLevel(paragraph);
                    if (level < 1 && !TryDetectManualHeading(paragraph, out level))
                    {
                        continue;
                    }

                    var text = TrimParagraphText(SafeRead(() => paragraph.Range.Text)) ?? string.Empty;
                    if (string.Equals(text, wanted, StringComparison.OrdinalIgnoreCase) ||
                        text.IndexOf(wanted, StringComparison.OrdinalIgnoreCase) >= 0)
                    {
                        return i;
                    }
                }
                finally
                {
                    TryRelease(paragraph);
                }
            }

            return -1;
        }

        private static int FindCaptionParagraph(Document doc, string target)
        {
            if (string.IsNullOrWhiteSpace(target))
            {
                return -1;
            }

            var wanted = target.Trim();
            for (var i = 1; i <= doc.Paragraphs.Count; i++)
            {
                Paragraph paragraph = null;
                try
                {
                    paragraph = doc.Paragraphs[i];
                    var style = SafeRead(() => ((Style)paragraph.Range.get_Style())?.NameLocal) ?? string.Empty;
                    var text = TrimParagraphText(SafeRead(() => paragraph.Range.Text)) ?? string.Empty;
                    var isCaption = style.IndexOf("caption", StringComparison.OrdinalIgnoreCase) >= 0 ||
                                    style.IndexOf("题注", StringComparison.OrdinalIgnoreCase) >= 0 ||
                                    System.Text.RegularExpressions.Regex.IsMatch(text,
                                        @"^[图表]\s*[0-9一二三四五六七八九十]+");
                    if (isCaption &&
                        (string.Equals(text, wanted, StringComparison.OrdinalIgnoreCase) ||
                         text.IndexOf(wanted, StringComparison.OrdinalIgnoreCase) >= 0))
                    {
                        return i;
                    }
                }
                finally
                {
                    TryRelease(paragraph);
                }
            }

            return -1;
        }

        private static int ParsePositiveInt(string value, string name)
        {
            int result;
            if (!int.TryParse(value, out result) || result < 1)
            {
                throw new McpToolException(McpErrorCodes.InvalidParams,
                    $"{name} 必须是 >=1 的整数（收到：{value}）");
            }

            return result;
        }

        private static string EnsureReferenceBookmark(
            Document doc,
            int paragraphIndex,
            string requestedName,
            string targetType)
        {
            var paragraph = GetParagraphOrThrow(doc, paragraphIndex);
            var name = string.IsNullOrWhiteSpace(requestedName)
                ? $"mcp_ref_{targetType}_{paragraphIndex}"
                : SanitizeBookmarkName(requestedName);
            if (doc.Bookmarks.Exists(name))
            {
                return name;
            }

            var suffix = 1;
            var baseName = name;
            while (doc.Bookmarks.Exists(name))
            {
                name = baseName + "_" + suffix;
                suffix++;
            }

            Bookmark bookmark = null;
            try
            {
                object rangeObj = paragraph.Range;
                bookmark = doc.Bookmarks.Add(name, ref rangeObj);
                return name;
            }
            finally
            {
                TryRelease(bookmark);
            }
        }

        private static string SanitizeBookmarkName(string name)
        {
            var chars = name.Trim()
                .Select(ch => char.IsLetterOrDigit(ch) || ch == '_' ? ch : '_')
                .ToArray();
            var value = new string(chars);
            if (value.Length == 0 || !char.IsLetter(value[0]))
            {
                value = "mcp_ref_" + value;
            }

            return value.Length > 40 ? value.Substring(0, 40) : value;
        }

        private sealed class ResolvedReference
        {
            public string TargetType;
            public int ParagraphIndex;
            public string Text;
            public string Bookmark;
        }
    }
}
