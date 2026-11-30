using System;
using System.Collections.Generic;
using System.Linq;
using Microsoft.Office.Interop.Word;
using Newtonsoft.Json;
using WordMcpServer.Mcp;
using WordMcpServer.Mcp.Tools;

namespace WordMcpServer.Services
{
    // ============================== 排版 DTO ==============================

    /// <summary>get_page_layout 请求。</summary>
    public sealed class PageLayoutRequest
    {
        public int? StartParagraph { get; set; }
        public int? EndParagraph { get; set; }
        public int? Page { get; set; }
        public bool? IncludePages { get; set; }
        public bool? IncludeParagraphs { get; set; }
        public int? MaxParagraphs { get; set; }
        public int? MaxTextChars { get; set; }
        public double? BlankThreshold { get; set; }
    }

    /// <summary>单页版式摘要。</summary>
    public sealed class PageLayoutPage
    {
        [JsonProperty("page")] public int Page { get; set; }
        [JsonProperty("section_index")] public int SectionIndex { get; set; }
        [JsonProperty("page_width")] public double PageWidth { get; set; }
        [JsonProperty("page_height")] public double PageHeight { get; set; }
        [JsonProperty("usable_width")] public double UsableWidth { get; set; }
        [JsonProperty("usable_height")] public double UsableHeight { get; set; }
        [JsonProperty("content_top")] public double ContentTop { get; set; }
        [JsonProperty("content_bottom")] public double ContentBottom { get; set; }
        [JsonProperty("first_content_y")] public double FirstContentY { get; set; }
        [JsonProperty("last_content_y")] public double LastContentY { get; set; }
        [JsonProperty("top_free")] public double TopFree { get; set; }
        [JsonProperty("bottom_free")] public double BottomFree { get; set; }
        [JsonProperty("free_height")] public double FreeHeight { get; set; }
        [JsonProperty("occupied_height")] public double OccupiedHeight { get; set; }
        [JsonProperty("occupancy_ratio")] public double OccupancyRatio { get; set; }
        [JsonProperty("is_blank")] public bool IsBlank { get; set; }
        [JsonProperty("is_low_fill")] public bool IsLowFill { get; set; }
        [JsonProperty("paragraph_count")] public int ParagraphCount { get; set; }
        [JsonProperty("image_count")] public int ImageCount { get; set; }
        [JsonProperty("page_break_count")] public int PageBreakCount { get; set; }
        [JsonProperty("page_break_before_count")] public int PageBreakBeforeCount { get; set; }
        [JsonProperty("first_paragraph")] public int? FirstParagraph { get; set; }
        [JsonProperty("last_paragraph")] public int? LastParagraph { get; set; }
        [JsonProperty("suggested_action")] public string SuggestedAction { get; set; }
    }

    /// <summary>单段版式摘要。</summary>
    public sealed class ParagraphLayoutInfo
    {
        [JsonProperty("paragraph_index")] public int ParagraphIndex { get; set; }
        [JsonProperty("page")] public int Page { get; set; }
        [JsonProperty("end_page")] public int EndPage { get; set; }
        [JsonProperty("start_y")] public double StartY { get; set; }
        [JsonProperty("end_y")] public double EndY { get; set; }
        [JsonProperty("line_height")] public double LineHeight { get; set; }
        [JsonProperty("height")] public double Height { get; set; }
        [JsonProperty("remaining_height")] public double? RemainingHeight { get; set; }
        [JsonProperty("in_table")] public bool InTable { get; set; }
        [JsonProperty("is_empty")] public bool IsEmpty { get; set; }
        [JsonProperty("has_page_break")] public bool HasPageBreak { get; set; }
        [JsonProperty("page_break_before")] public bool PageBreakBefore { get; set; }
        [JsonProperty("image_count")] public int ImageCount { get; set; }
        [JsonProperty("has_table")] public bool HasTable { get; set; }
        [JsonProperty("has_equation")] public bool HasEquation { get; set; }
        [JsonProperty("text")] public string Text { get; set; }
        [JsonProperty("text_truncated")] public bool TextTruncated { get; set; }
    }

    /// <summary>get_page_layout 结果。</summary>
    public sealed class PageLayoutInfo
    {
        [JsonProperty("page_count")] public int PageCount { get; set; }
        [JsonProperty("section_count")] public int SectionCount { get; set; }
        [JsonProperty("paragraph_count")] public int ParagraphCount { get; set; }
        [JsonProperty("scanned_paragraphs")] public int ScannedParagraphs { get; set; }
        [JsonProperty("truncated")] public bool Truncated { get; set; }
        [JsonProperty("partial_start")] public bool PartialStart { get; set; }
        [JsonProperty("blank_threshold")] public double BlankThreshold { get; set; }
        [JsonProperty("blank_page_count")] public int BlankPageCount { get; set; }
        [JsonProperty("low_fill_page_count")] public int LowFillPageCount { get; set; }
        [JsonProperty("pages")] public List<PageLayoutPage> Pages { get; set; } = new List<PageLayoutPage>();
        [JsonProperty("paragraphs")] public List<ParagraphLayoutInfo> Paragraphs { get; set; }
        [JsonProperty("hint")] public string Hint { get; set; }
    }

    /// <summary>detect_blanks 请求。</summary>
    public sealed class DetectBlanksRequest
    {
        public double? Threshold { get; set; }
        public bool? IncludeLowFill { get; set; }
        public int? Page { get; set; }
    }

    /// <summary>detect_blanks 结果。</summary>
    public sealed class DetectBlanksResult
    {
        [JsonProperty("page_count")] public int PageCount { get; set; }
        [JsonProperty("blank_threshold")] public double BlankThreshold { get; set; }
        [JsonProperty("blank_page_count")] public int BlankPageCount { get; set; }
        [JsonProperty("low_fill_page_count")] public int LowFillPageCount { get; set; }
        [JsonProperty("blank_pages")] public List<PageLayoutPage> BlankPages { get; set; } = new List<PageLayoutPage>();
        [JsonProperty("low_fill_pages")] public List<PageLayoutPage> LowFillPages { get; set; } = new List<PageLayoutPage>();
        [JsonProperty("suggestions")] public List<string> Suggestions { get; set; } = new List<string>();
        [JsonProperty("hint")] public string Hint { get; set; }
    }

    /// <summary>compact_layout 请求。</summary>
    public sealed class CompactLayoutRequest
    {
        public double? Threshold { get; set; }
        public bool? Apply { get; set; }
        public bool? RemovePageBreaks { get; set; }
        public bool? RemoveEmptyParagraphs { get; set; }
        public int? MaxActions { get; set; }
    }

    /// <summary>compact_layout 的单个动作。</summary>
    public sealed class CompactLayoutAction
    {
        [JsonProperty("action")] public string Action { get; set; }
        [JsonProperty("page")] public int Page { get; set; }
        [JsonProperty("paragraph_index")] public int ParagraphIndex { get; set; }
        [JsonProperty("char_index")] public int? CharIndex { get; set; }
        [JsonProperty("detail")] public string Detail { get; set; }
        [JsonProperty("applied")] public bool Applied { get; set; }
        [JsonProperty("error")] public string Error { get; set; }
    }

    /// <summary>compact_layout 结果。</summary>
    public sealed class CompactLayoutResult
    {
        [JsonProperty("applied")] public bool Applied { get; set; }
        [JsonProperty("blank_threshold")] public double BlankThreshold { get; set; }
        [JsonProperty("before_page_count")] public int BeforePageCount { get; set; }
        [JsonProperty("after_page_count")] public int AfterPageCount { get; set; }
        [JsonProperty("before_blank_page_count")] public int BeforeBlankPageCount { get; set; }
        [JsonProperty("after_blank_page_count")] public int AfterBlankPageCount { get; set; }
        [JsonProperty("planned_count")] public int PlannedCount { get; set; }
        [JsonProperty("applied_count")] public int AppliedCount { get; set; }
        [JsonProperty("actions")] public List<CompactLayoutAction> Actions { get; set; } = new List<CompactLayoutAction>();
        [JsonProperty("message")] public string Message { get; set; }
    }

    /// <summary>move_range 请求。</summary>
    public sealed class MoveRangeRequest
    {
        public int? SourceStartParagraph { get; set; }
        public int? SourceEndParagraph { get; set; }
        public string SourceBookmark { get; set; }
        public int? TargetParagraph { get; set; }
        public string TargetBookmark { get; set; }
        public string Position { get; set; } = "before";
    }

    /// <summary>move_range 结果。</summary>
    public sealed class MoveRangeResult
    {
        [JsonProperty("moved")] public bool Moved { get; set; }
        [JsonProperty("source_paragraphs")] public int SourceParagraphs { get; set; }
        [JsonProperty("new_start_paragraph")] public int NewStartParagraph { get; set; }
        [JsonProperty("paragraph_count")] public int ParagraphCount { get; set; }
        [JsonProperty("message")] public string Message { get; set; }
    }

    /// <summary>batch_resize_images 请求。</summary>
    public sealed class BatchResizeImagesRequest
    {
        public string Kind { get; set; } = "inline";
        public List<int> Indexes { get; set; }
        public List<int> Pages { get; set; }
        public int? StartParagraph { get; set; }
        public int? EndParagraph { get; set; }
        public double? Width { get; set; }
        public double? Height { get; set; }
        public double? MaxWidth { get; set; }
        public double? MaxHeight { get; set; }
        public double? ScalePercent { get; set; }
        public bool? LockAspectRatio { get; set; }
        public bool? FitToPage { get; set; }
        public bool? AllowEnlarge { get; set; }
        public double? ReserveHeight { get; set; }
        public bool? DryRun { get; set; }
    }

    /// <summary>单张图片缩放结果。</summary>
    public sealed class ImageResizeResult
    {
        [JsonProperty("kind")] public string Kind { get; set; }
        [JsonProperty("index")] public int Index { get; set; }
        [JsonProperty("name")] public string Name { get; set; }
        [JsonProperty("page")] public int Page { get; set; }
        [JsonProperty("paragraph_index")] public int ParagraphIndex { get; set; }
        [JsonProperty("old_width")] public double OldWidth { get; set; }
        [JsonProperty("old_height")] public double OldHeight { get; set; }
        [JsonProperty("new_width")] public double NewWidth { get; set; }
        [JsonProperty("new_height")] public double NewHeight { get; set; }
        [JsonProperty("skipped")] public bool Skipped { get; set; }
        [JsonProperty("reason")] public string Reason { get; set; }
    }

    /// <summary>batch_resize_images 结果。</summary>
    public sealed class BatchResizeImagesResult
    {
        [JsonProperty("kind")] public string Kind { get; set; }
        [JsonProperty("dry_run")] public bool DryRun { get; set; }
        [JsonProperty("matched")] public int Matched { get; set; }
        [JsonProperty("resized")] public int Resized { get; set; }
        [JsonProperty("skipped")] public int Skipped { get; set; }
        [JsonProperty("failed")] public int Failed { get; set; }
        [JsonProperty("images")] public List<ImageResizeResult> Images { get; set; } = new List<ImageResizeResult>();
        [JsonProperty("message")] public string Message { get; set; }
    }

    /// <summary>anchor_paragraph 请求。</summary>
    public sealed class AnchorParagraphRequest
    {
        public int ParagraphIndex { get; set; }
        public string Name { get; set; }
        public bool? ReplaceExisting { get; set; }
    }

    /// <summary>anchor_paragraph 结果。</summary>
    public sealed class AnchorParagraphResult
    {
        [JsonProperty("created")] public bool Created { get; set; }
        [JsonProperty("bookmark")] public string Bookmark { get; set; }
        [JsonProperty("paragraph_index")] public int ParagraphIndex { get; set; }
        [JsonProperty("start")] public int Start { get; set; }
        [JsonProperty("end")] public int End { get; set; }
        [JsonProperty("text")] public string Text { get; set; }
        [JsonProperty("paragraph_count")] public int ParagraphCount { get; set; }
    }

    // ============================== 服务契约扩展 ==============================

    public partial interface IWordService
    {
        PageLayoutInfo GetPageLayout(PageLayoutRequest request);
        DetectBlanksResult DetectBlanks(DetectBlanksRequest request);
        CompactLayoutResult CompactLayout(CompactLayoutRequest request);
        MoveRangeResult MoveRange(MoveRangeRequest request);
        BatchResizeImagesResult BatchResizeImages(BatchResizeImagesRequest request);
        AnchorParagraphResult AnchorParagraph(AnchorParagraphRequest request);
    }

    // ============================== 服务实现 ==============================

    public sealed partial class WordService
    {
        private const double DefaultBlankThreshold = 150.0;

        public PageLayoutInfo GetPageLayout(PageLayoutRequest request)
        {
            return Run("读取页面布局", () =>
            {
                var doc = GetActiveDocumentOrThrow();
                var layout = BuildPageLayout(doc, request ?? new PageLayoutRequest());
                if (request != null && request.Page.HasValue)
                {
                    if (request.Page.Value < 1 || request.Page.Value > layout.PageCount)
                    {
                        throw new McpToolException(McpErrorCodes.InvalidParams,
                            $"page {request.Page.Value} 超出范围（当前共 {layout.PageCount} 页）");
                    }

                    if (layout.Pages == null)
                    {
                        layout.Pages = new List<PageLayoutPage>();
                    }
                    layout.Pages = layout.Pages
                        .Where(p => p.Page == request.Page.Value)
                        .ToList();

                    if (layout.Paragraphs != null)
                    {
                        layout.Paragraphs = layout.Paragraphs
                            .Where(p => p.Page == request.Page.Value || p.EndPage == request.Page.Value)
                            .ToList();
                    }

                    layout.BlankPageCount = layout.Pages.Count(p => p.IsBlank);
                    layout.LowFillPageCount = layout.Pages.Count(p => p.IsLowFill);
                }

                return layout;
            });
        }

        public DetectBlanksResult DetectBlanks(DetectBlanksRequest request)
        {
            return Run("检测空白页", () =>
            {
                var doc = GetActiveDocumentOrThrow();
                var threshold = request?.Threshold ?? DefaultBlankThreshold;
                if (threshold < 0)
                {
                    throw new McpToolException(McpErrorCodes.InvalidParams, "threshold 不能为负数");
                }

                var layout = BuildPageLayout(doc, new PageLayoutRequest
                {
                    IncludePages = true,
                    IncludeParagraphs = false,
                    BlankThreshold = threshold,
                });

                var pages = layout.Pages;
                if (request?.Page.HasValue == true)
                {
                    pages = pages.Where(p => p.Page == request.Page.Value).ToList();
                }

                var blankPages = pages.Where(p => p.IsBlank).ToList();
                var lowFillPages = (request?.IncludeLowFill ?? true)
                    ? pages.Where(p => p.IsLowFill).ToList()
                    : new List<PageLayoutPage>();

                var suggestions = new List<string>();
                foreach (var page in blankPages)
                {
                    suggestions.Add($"第 {page.Page} 页为空白页：检查段前分页、手动分页符或空段落。");
                }

                foreach (var page in lowFillPages)
                {
                    suggestions.Add(page.ImageCount > 0
                        ? $"第 {page.Page} 页底部剩余 {Math.Round(page.BottomFree, 1)} 磅：可缩小图片或移动“图+题注”块。"
                        : $"第 {page.Page} 页底部剩余 {Math.Round(page.BottomFree, 1)} 磅：可移动内容块、减少段距或删除分页。");
                }

                return new DetectBlanksResult
                {
                    PageCount = layout.PageCount,
                    BlankThreshold = threshold,
                    BlankPageCount = blankPages.Count,
                    LowFillPageCount = lowFillPages.Count,
                    BlankPages = blankPages,
                    LowFillPages = lowFillPages,
                    Suggestions = suggestions,
                    Hint = layout.Truncated
                        ? "检测受到 max_paragraphs 限制，结果可能不完整。"
                        : (blankPages.Count == 0 && lowFillPages.Count == 0
                            ? "未发现空白页或明显底部空白。"
                            : "检测完成；如要执行删分页/删空段，请调用 compact_layout。"),
                };
            });
        }

        public CompactLayoutResult CompactLayout(CompactLayoutRequest request)
        {
            var threshold = request?.Threshold ?? DefaultBlankThreshold;
            if (threshold < 0)
            {
                throw new McpToolException(McpErrorCodes.InvalidParams, "threshold 不能为负数");
            }

            var apply = request?.Apply == true;
            var removePageBreaks = request?.RemovePageBreaks ?? true;
            var removeEmptyParagraphs = request?.RemoveEmptyParagraphs ?? false;
            var maxActions = request?.MaxActions ?? 20;
            if (maxActions < 1 || maxActions > 100)
            {
                throw new McpToolException(McpErrorCodes.InvalidParams, "max_actions 必须在 1-100 之间");
            }

            Func<Document, CompactLayoutResult> action = doc =>
            {
                var before = BuildPageLayout(doc, new PageLayoutRequest
                {
                    IncludePages = true,
                    IncludeParagraphs = true,
                    MaxParagraphs = 2000,
                    MaxTextChars = 60,
                    BlankThreshold = threshold,
                });

                var actions = BuildCompactActions(doc, before, threshold, removePageBreaks, removeEmptyParagraphs);
                actions = DeduplicateCompactActions(actions).Take(maxActions).ToList();

                var result = new CompactLayoutResult
                {
                    Applied = apply,
                    BlankThreshold = threshold,
                    BeforePageCount = before.PageCount,
                    AfterPageCount = before.PageCount,
                    BeforeBlankPageCount = before.BlankPageCount,
                    AfterBlankPageCount = before.BlankPageCount,
                    PlannedCount = actions.Count,
                    Actions = actions,
                };

                if (!apply)
                {
                    result.Message = actions.Count == 0
                        ? "未发现可自动处理的分页符/空段落。"
                        : $"已生成 {actions.Count} 个候选动作；确认后传 apply=true 执行（仍建议先保存文档）。";
                    return result;
                }

                ApplyCompactActions(doc, actions, result);

                var after = BuildPageLayout(doc, new PageLayoutRequest
                {
                    IncludePages = true,
                    IncludeParagraphs = false,
                    MaxParagraphs = 2000,
                    BlankThreshold = threshold,
                });

                result.AfterPageCount = after.PageCount;
                result.AfterBlankPageCount = after.BlankPageCount;
                result.Message = $"已执行 {result.AppliedCount}/{actions.Count} 个动作；页数 {before.PageCount} -> {after.PageCount}，空白页 {before.BlankPageCount} -> {after.BlankPageCount}。";
                return result;
            };

            return apply ? Mutate("紧凑排版", () => WithScreenUpdating(() => action(GetActiveDocumentOrThrow())))
                         : Run("分析紧凑排版", () => action(GetActiveDocumentOrThrow()));
        }

        public MoveRangeResult MoveRange(MoveRangeRequest request)
        {
            return Mutate("移动内容范围", () => WithScreenUpdating(() =>
            {
                var doc = GetActiveDocumentOrThrow();
                if (request == null)
                {
                    throw new McpToolException(McpErrorCodes.InvalidParams, "缺少参数");
                }

                int sourceStart;
                int sourceEnd;
                Range source = null;
                Bookmark sourceBookmark = null;
                try
                {
                    if (!string.IsNullOrWhiteSpace(request.SourceBookmark))
                    {
                        var name = request.SourceBookmark.Trim();
                        if (!doc.Bookmarks.Exists(name))
                        {
                            throw new McpToolException(McpErrorCodes.BookmarkNotFound, $"书签不存在：{name}");
                        }

                        sourceBookmark = doc.Bookmarks[name];
                        source = sourceBookmark.Range;
                        sourceStart = source.Start;
                        sourceEnd = source.End;
                    }
                    else
                    {
                        if (!request.SourceStartParagraph.HasValue)
                        {
                            throw new McpToolException(McpErrorCodes.InvalidParams,
                                "必须提供 source_bookmark 或 source_start_paragraph");
                        }

                        var start = request.SourceStartParagraph.Value;
                        var end = request.SourceEndParagraph ?? start;
                        if (end < start)
                        {
                            var tmp = start;
                            start = end;
                            end = tmp;
                        }

                        GetParagraphOrThrow(doc, start);
                        GetParagraphOrThrow(doc, end);
                        sourceStart = doc.Paragraphs[start].Range.Start;
                        sourceEnd = doc.Paragraphs[end].Range.End;
                        object s = sourceStart;
                        object e = sourceEnd;
                        source = doc.Range(ref s, ref e);
                    }

                    if (sourceEnd <= sourceStart)
                    {
                        throw new McpToolException(McpErrorCodes.InvalidParams, "源范围为空，无法移动");
                    }

                    var position = (request.Position ?? "before").Trim().ToLowerInvariant();
                    if (position != "before" && position != "after" && position != "end")
                    {
                        throw new McpToolException(McpErrorCodes.InvalidParams,
                            "position 必须是 before / after / end");
                    }

                    Range target = null;
                    Bookmark targetBookmark = null;
                    try
                    {
                        if (!string.IsNullOrWhiteSpace(request.TargetBookmark))
                        {
                            var name = request.TargetBookmark.Trim();
                            if (!doc.Bookmarks.Exists(name))
                            {
                                throw new McpToolException(McpErrorCodes.BookmarkNotFound, $"书签不存在：{name}");
                            }

                            targetBookmark = doc.Bookmarks[name];
                            target = targetBookmark.Range;
                            target.Collapse(position == "after"
                                ? WdCollapseDirection.wdCollapseEnd
                                : WdCollapseDirection.wdCollapseStart);
                        }
                        else if (position == "end")
                        {
                            target = doc.Content;
                            target.Collapse(WdCollapseDirection.wdCollapseEnd);
                        }
                        else
                        {
                            if (!request.TargetParagraph.HasValue)
                            {
                                throw new McpToolException(McpErrorCodes.InvalidParams,
                                    "必须提供 target_paragraph 或 target_bookmark（position=end 除外）");
                            }

                            var targetParagraph = GetParagraphOrThrow(doc, request.TargetParagraph.Value);
                            target = targetParagraph.Range;
                            target.Collapse(position == "after"
                                ? WdCollapseDirection.wdCollapseEnd
                                : WdCollapseDirection.wdCollapseStart);
                        }

                        var targetPos = target.Start;
                        if (targetPos >= sourceStart && targetPos <= sourceEnd)
                        {
                            throw new McpToolException(McpErrorCodes.InvalidParams,
                                "目标位置落在源范围内，无法移动");
                        }

                        var sourceParagraphs = SafeRead(() => source.Paragraphs.Count);
                        var sourceLength = sourceEnd - sourceStart;
                        var targetAfterSource = targetPos > sourceEnd;
                        var formatted = source.FormattedText;
                        try
                        {
                            target.FormattedText = formatted;
                            var insertedLength = Math.Max(0, target.End - targetPos);

                            object ds;
                            object de;
                            if (targetAfterSource)
                            {
                                ds = sourceStart;
                                de = sourceEnd;
                            }
                            else
                            {
                                ds = sourceStart + insertedLength;
                                de = sourceEnd + insertedLength;
                            }

                            var deleteRange = doc.Range(ref ds, ref de);
                            try
                            {
                                deleteRange.Delete();
                            }
                            finally
                            {
                                TryRelease(deleteRange);
                            }

                            var finalPos = targetAfterSource ? targetPos - sourceLength : targetPos;
                            if (finalPos < 0)
                            {
                                finalPos = 0;
                            }

                            var newStart = GetParagraphIndexAt(doc, finalPos);
                            if (newStart < 1 || newStart > doc.Paragraphs.Count)
                            {
                                newStart = doc.Paragraphs.Count;
                            }

                            return new MoveRangeResult
                            {
                                Moved = true,
                                SourceParagraphs = sourceParagraphs,
                                NewStartParagraph = newStart,
                                ParagraphCount = doc.Paragraphs.Count,
                                Message = $"已移动 {sourceParagraphs} 段到第 {newStart} 段位置（保留图片/公式/格式）。",
                            };
                        }
                        finally
                        {
                            TryRelease(formatted);
                        }
                    }
                    finally
                    {
                        TryRelease(target);
                        TryRelease(targetBookmark);
                    }
                }
                finally
                {
                    TryRelease(source);
                    TryRelease(sourceBookmark);
                }
            }));
        }

        public BatchResizeImagesResult BatchResizeImages(BatchResizeImagesRequest request)
        {
            if (request == null)
            {
                throw new McpToolException(McpErrorCodes.InvalidParams, "缺少参数");
            }

            var dryRun = request.DryRun == true;
            Func<Document, BatchResizeImagesResult> action = doc => ResizeImagesCore(doc, request);
            return dryRun
                ? Run("预演批量缩放图片", () => WithScreenUpdating(() => action(GetActiveDocumentOrThrow())))
                : Mutate("批量缩放图片", () => WithScreenUpdating(() => action(GetActiveDocumentOrThrow())));
        }

        public AnchorParagraphResult AnchorParagraph(AnchorParagraphRequest request)
        {
            return Mutate("创建段落锚点", () =>
            {
                var doc = GetActiveDocumentOrThrow();
                if (request == null)
                {
                    throw new McpToolException(McpErrorCodes.InvalidParams, "缺少参数");
                }

                var paragraph = GetParagraphOrThrow(doc, request.ParagraphIndex);
                var name = NormalizeAnchorName(request.Name, request.ParagraphIndex);
                if (doc.Bookmarks.Exists(name))
                {
                    if (!(request.ReplaceExisting ?? true))
                    {
                        throw new McpToolException(McpErrorCodes.InvalidParams,
                            $"书签已存在：{name}（可传 replace_existing=true 覆盖）");
                    }

                    doc.Bookmarks[name].Delete();
                }

                Bookmark bookmark = null;
                try
                {
                    object rangeObj = paragraph.Range;
                    bookmark = doc.Bookmarks.Add(name, ref rangeObj);
                    return new AnchorParagraphResult
                    {
                        Created = true,
                        Bookmark = name,
                        ParagraphIndex = request.ParagraphIndex,
                        Start = SafeRead(() => bookmark.Range.Start),
                        End = SafeRead(() => bookmark.Range.End),
                        Text = TrimParagraphText(SafeRead(() => paragraph.Range.Text)),
                        ParagraphCount = doc.Paragraphs.Count,
                    };
                }
                finally
                {
                    TryRelease(bookmark);
                }
            });
        }

        // ============================== 页面布局 ==============================

        private static PageLayoutInfo BuildPageLayout(Document doc, PageLayoutRequest request)
        {
            var threshold = request.BlankThreshold ?? DefaultBlankThreshold;
            if (threshold < 0)
            {
                throw new McpToolException(McpErrorCodes.InvalidParams, "blank_threshold 不能为负数");
            }

            var totalParagraphs = doc.Paragraphs.Count;
            var pageCount = GetDocumentPageCount(doc);
            var includePages = request.IncludePages ?? true;
            var includeParagraphs = request.IncludeParagraphs ?? true;
            var maxParagraphs = Math.Max(1, Math.Min(request.MaxParagraphs ?? 2000, 20000));
            var maxTextChars = Math.Max(0, Math.Min(request.MaxTextChars ?? 80, 2000));

            var start = Math.Max(1, request.StartParagraph ?? 1);
            var end = Math.Min(totalParagraphs, request.EndParagraph ?? totalParagraphs);
            if (end < start)
            {
                var tmp = start;
                start = end;
                end = tmp;
            }

            var scanCount = Math.Min(end - start + 1, maxParagraphs);
            var scanEnd = start + scanCount - 1;
            var truncated = scanEnd < end;
            var paragraphs = new List<ParagraphLayoutInfo>();
            var accumulators = new Dictionary<int, PageAccumulator>();

            for (var index = start; index <= scanEnd; index++)
            {
                ParagraphLayoutInfo info;
                try
                {
                    info = DescribeParagraphLayout(doc, index, maxTextChars);
                }
                catch
                {
                    continue;
                }

                if (info.Page < 1)
                {
                    continue;
                }

                if (info.EndPage < info.Page)
                {
                    info.EndPage = info.Page;
                }

                paragraphs.Add(info);
                AccumulatePage(accumulators, info);
                if (info.EndPage > pageCount)
                {
                    pageCount = info.EndPage;
                }
            }

            if (pageCount < 1)
            {
                pageCount = 1;
            }

            var lastSection = 1;
            for (var pageNumber = 1; pageNumber <= pageCount; pageNumber++)
            {
                PageAccumulator acc;
                if (!accumulators.TryGetValue(pageNumber, out acc))
                {
                    acc = new PageAccumulator();
                    accumulators[pageNumber] = acc;
                }

                if (acc.SectionIndex < 1 || acc.SectionIndex > doc.Sections.Count)
                {
                    acc.SectionIndex = lastSection;
                }
                else
                {
                    lastSection = acc.SectionIndex;
                }
            }

            var setupCache = new Dictionary<int, PageSetupInfo>();
            var pageMap = new Dictionary<int, PageLayoutPage>();
            var pages = new List<PageLayoutPage>();

            for (var pageNumber = 1; pageNumber <= pageCount; pageNumber++)
            {
                var acc = accumulators[pageNumber];
                var setup = GetPageSetupCached(doc, acc.SectionIndex, setupCache);
                var contentTop = setup.TopMargin;
                var contentBottom = Math.Max(contentTop + 1, setup.PageHeight - setup.BottomMargin);
                var usableHeight = Math.Max(1, contentBottom - contentTop);
                var usableWidth = Math.Max(1, setup.PageWidth - setup.LeftMargin - setup.RightMargin - setup.Gutter);

                var hasMeaningful = acc.HasMeaningful;
                var firstY = acc.HasMeaningful ? acc.FirstY : contentTop;
                var lastY = acc.HasMeaningful ? acc.LastY : contentTop;

                if (acc.ForceFull)
                {
                    hasMeaningful = true;
                    firstY = Math.Min(firstY, contentTop);
                    lastY = contentBottom;
                }

                if (acc.CrossEnd)
                {
                    hasMeaningful = true;
                    firstY = Math.Min(firstY, contentTop);
                    lastY = Math.Max(lastY, contentTop);
                }

                firstY = Math.Max(contentTop, Math.Min(contentBottom, firstY));
                lastY = Math.Max(firstY, Math.Min(contentBottom, lastY));

                var isBlank = !hasMeaningful;
                var topFree = isBlank ? 0 : Math.Max(0, firstY - contentTop);
                var bottomFree = isBlank ? usableHeight : Math.Max(0, contentBottom - lastY);
                var freeHeight = isBlank ? usableHeight : topFree + bottomFree;
                var occupiedHeight = Math.Max(0, Math.Min(usableHeight, lastY - contentTop));

                var page = new PageLayoutPage
                {
                    Page = pageNumber,
                    SectionIndex = acc.SectionIndex,
                    PageWidth = Math.Round(setup.PageWidth, 2),
                    PageHeight = Math.Round(setup.PageHeight, 2),
                    UsableWidth = Math.Round(usableWidth, 2),
                    UsableHeight = Math.Round(usableHeight, 2),
                    ContentTop = Math.Round(contentTop, 2),
                    ContentBottom = Math.Round(contentBottom, 2),
                    FirstContentY = Math.Round(isBlank ? contentTop : firstY, 2),
                    LastContentY = Math.Round(isBlank ? contentTop : lastY, 2),
                    TopFree = Math.Round(topFree, 2),
                    BottomFree = Math.Round(bottomFree, 2),
                    FreeHeight = Math.Round(freeHeight, 2),
                    OccupiedHeight = Math.Round(occupiedHeight, 2),
                    OccupancyRatio = usableHeight <= 0 ? 0 : Math.Round(occupiedHeight / usableHeight, 4),
                    IsBlank = isBlank,
                    IsLowFill = !isBlank && bottomFree >= threshold,
                    ParagraphCount = acc.ParagraphCount,
                    ImageCount = acc.ImageCount,
                    PageBreakCount = acc.PageBreakCount,
                    PageBreakBeforeCount = acc.PageBreakBeforeCount,
                    FirstParagraph = acc.FirstParagraph > 0 ? (int?)acc.FirstParagraph : null,
                    LastParagraph = acc.LastParagraph > 0 ? (int?)acc.LastParagraph : null,
                };

                page.SuggestedAction = page.IsBlank
                    ? "remove_page_break_or_empty_paragraph"
                    : (page.IsLowFill
                        ? (page.ImageCount > 0 ? "resize_images_or_move_figure" : "move_block_or_reduce_spacing")
                        : null);

                pages.Add(page);
                pageMap[pageNumber] = page;
            }

            if (includeParagraphs)
            {
                foreach (var paragraph in paragraphs)
                {
                    PageLayoutPage page;
                    if (pageMap.TryGetValue(paragraph.EndPage, out page))
                    {
                        var bottom = paragraph.EndY + paragraph.LineHeight;
                        paragraph.RemainingHeight = Math.Round(Math.Max(0, page.ContentBottom - bottom), 2);
                    }
                }
            }

            var blankPageCount = pages.Count(p => p.IsBlank);
            var lowFillPageCount = pages.Count(p => p.IsLowFill);
            return new PageLayoutInfo
            {
                PageCount = pageCount,
                SectionCount = doc.Sections.Count,
                ParagraphCount = totalParagraphs,
                ScannedParagraphs = paragraphs.Count,
                Truncated = truncated,
                PartialStart = start > 1,
                BlankThreshold = threshold,
                BlankPageCount = blankPageCount,
                LowFillPageCount = lowFillPageCount,
                Pages = includePages ? pages : null,
                Paragraphs = includeParagraphs ? paragraphs : null,
                Hint = truncated
                    ? $"已扫描 {paragraphs.Count}/{Math.Max(0, end - start + 1)} 段；如需完整结果请增大 max_paragraphs。"
                    : (start > 1 ? "从非首段开始扫描，前面页面的摘要可能不完整。" : null),
            };
        }

        private static ParagraphLayoutInfo DescribeParagraphLayout(Document doc, int paragraphIndex, int maxTextChars)
        {
            Paragraph paragraph = null;
            Range range = null;
            Range startRange = null;
            Range endRange = null;
            try
            {
                paragraph = doc.Paragraphs[paragraphIndex];
                range = paragraph.Range;
                var rawText = SafeRead(() => range.Text) ?? string.Empty;
                var cleanText = CleanParagraphText(rawText);
                var start = range.Start;
                var end = range.End;
                var endPos = Math.Max(start, end - 1);

                object startObj = start;
                startRange = doc.Range(ref startObj, ref startObj);
                object endObj = endPos;
                endRange = doc.Range(ref endObj, ref endObj);

                var page = GetInformationInt(startRange, WdInformation.wdActiveEndPageNumber);
                var endPage = GetInformationInt(endRange, WdInformation.wdActiveEndPageNumber);
                var startY = GetInformationDouble(startRange, WdInformation.wdVerticalPositionRelativeToPage);
                var endY = GetInformationDouble(endRange, WdInformation.wdVerticalPositionRelativeToPage);
                var lineHeight = EstimateLineHeight(paragraph, range);
                var imageCount = SafeRead(() => range.InlineShapes.Count);
                var hasTable = SafeRead(() => range.Tables.Count) > 0;
                var hasEquation = SafeRead(() => range.OMaths.Count) > 0;
                var textTruncated = maxTextChars > 0 && cleanText.Length > maxTextChars;
                var preview = maxTextChars <= 0
                    ? string.Empty
                    : (textTruncated ? cleanText.Substring(0, maxTextChars) : cleanText);

                return new ParagraphLayoutInfo
                {
                    ParagraphIndex = paragraphIndex,
                    Page = page,
                    EndPage = endPage > 0 ? endPage : page,
                    StartY = Math.Round(startY, 2),
                    EndY = Math.Round(endY, 2),
                    LineHeight = Math.Round(lineHeight, 2),
                    Height = page == endPage
                        ? Math.Round(Math.Max(0, endY + lineHeight - startY), 2)
                        : 0,
                    InTable = SafeRead(() => (bool)range.Information[WdInformation.wdWithInTable]),
                    IsEmpty = cleanText.Length == 0 && imageCount == 0 && !hasTable && !hasEquation,
                    HasPageBreak = rawText.IndexOf('\f') >= 0,
                    PageBreakBefore = SafeRead(() => paragraph.PageBreakBefore == -1),
                    ImageCount = imageCount,
                    HasTable = hasTable,
                    HasEquation = hasEquation,
                    Text = preview,
                    TextTruncated = textTruncated,
                };
            }
            finally
            {
                TryRelease(range);
                TryRelease(startRange);
                TryRelease(endRange);
                TryRelease(paragraph);
            }
        }

        private static void AccumulatePage(Dictionary<int, PageAccumulator> accumulators, ParagraphLayoutInfo info)
        {
            PageAccumulator start;
            if (!accumulators.TryGetValue(info.Page, out start))
            {
                start = new PageAccumulator();
                accumulators[info.Page] = start;
            }

            start.ParagraphCount++;
            start.ImageCount += info.ImageCount;
            if (info.PageBreakBefore)
            {
                start.PageBreakBeforeCount++;
            }

            if (info.HasPageBreak)
            {
                start.PageBreakCount++;
            }

            if (start.FirstParagraph == 0)
            {
                start.FirstParagraph = info.ParagraphIndex;
            }

            start.LastParagraph = info.ParagraphIndex;
            if (!info.IsEmpty)
            {
                start.HasMeaningful = true;
                start.FirstY = Math.Min(start.FirstY, info.StartY);
                start.LastY = Math.Max(start.LastY, info.EndY + info.LineHeight);
            }

            if (info.EndPage > info.Page)
            {
                start.ForceFull = true;
                for (var page = info.Page + 1; page < info.EndPage; page++)
                {
                    PageAccumulator middle;
                    if (!accumulators.TryGetValue(page, out middle))
                    {
                        middle = new PageAccumulator();
                        accumulators[page] = middle;
                    }

                    middle.ForceFull = true;
                }

                PageAccumulator end;
                if (!accumulators.TryGetValue(info.EndPage, out end))
                {
                    end = new PageAccumulator();
                    accumulators[info.EndPage] = end;
                }

                end.CrossEnd = true;
                end.HasMeaningful = true;
                end.LastY = Math.Max(end.LastY, info.EndY + info.LineHeight);
            }
        }

        private static List<CompactLayoutAction> BuildCompactActions(
            Document doc,
            PageLayoutInfo layout,
            double threshold,
            bool removePageBreaks,
            bool removeEmptyParagraphs)
        {
            var actions = new List<CompactLayoutAction>();
            if (layout.Pages == null || layout.Paragraphs == null)
            {
                return actions;
            }

            var byIndex = layout.Paragraphs.ToDictionary(p => p.ParagraphIndex);
            foreach (var page in layout.Pages.Where(p => p.IsBlank))
            {
                var emptyOnPage = layout.Paragraphs
                    .Where(p => p.Page == page.Page && p.IsEmpty && !p.InTable)
                    .Select(p => p.ParagraphIndex)
                    .ToList();

                if (removeEmptyParagraphs && doc.Paragraphs.Count > 1)
                {
                    foreach (var index in emptyOnPage)
                    {
                        actions.Add(new CompactLayoutAction
                        {
                            Action = "delete_empty_paragraph",
                            Page = page.Page,
                            ParagraphIndex = index,
                            Detail = "删除空白页上的空段落",
                        });
                    }
                }

                if (removePageBreaks && page.FirstParagraph.HasValue)
                {
                    var first = page.FirstParagraph.Value;
                    var previous = first - 1;
                    ParagraphLayoutInfo previousInfo;
                    if (previous > 0 && byIndex.TryGetValue(previous, out previousInfo) && previousInfo.HasPageBreak)
                    {
                        actions.AddRange(CreatePageBreakActions(previousInfo, page.Page));
                    }

                    ParagraphLayoutInfo firstInfo;
                    if (byIndex.TryGetValue(first, out firstInfo))
                    {
                        if (firstInfo.HasPageBreak && !emptyOnPage.Contains(first))
                        {
                            actions.AddRange(CreatePageBreakActions(firstInfo, page.Page));
                        }

                        if (firstInfo.PageBreakBefore)
                        {
                            actions.Add(new CompactLayoutAction
                            {
                                Action = "clear_page_break_before",
                                Page = page.Page,
                                ParagraphIndex = first,
                                Detail = "清除段前分页，避免产生空白页",
                            });
                        }
                    }

                    var next = page.Page + 1;
                    if (next <= layout.PageCount)
                    {
                        ParagraphLayoutInfo nextFirst;
                        if (byIndex.TryGetValue(first + 1, out nextFirst) &&
                            nextFirst.Page == next &&
                            nextFirst.PageBreakBefore)
                        {
                            actions.Add(new CompactLayoutAction
                            {
                                Action = "clear_page_break_before",
                                Page = page.Page,
                                ParagraphIndex = nextFirst.ParagraphIndex,
                                Detail = "清除下一页首段的段前分页，让内容回填空白页",
                            });
                        }
                    }
                }
            }

            return actions;
        }

        private static IEnumerable<CompactLayoutAction> CreatePageBreakActions(ParagraphLayoutInfo info, int page)
        {
            yield return new CompactLayoutAction
            {
                Action = "delete_page_break",
                Page = page,
                ParagraphIndex = info.ParagraphIndex,
                Detail = "删除产生空白页的手动分页符",
            };
        }

        private static List<CompactLayoutAction> DeduplicateCompactActions(List<CompactLayoutAction> actions)
        {
            var seen = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            return actions
                .Where(a => a != null)
                .Where(a => seen.Add($"{a.Action}|{a.ParagraphIndex}|{a.CharIndex}"))
                .ToList();
        }

        private static void ApplyCompactActions(Document doc, List<CompactLayoutAction> actions, CompactLayoutResult result)
        {
            // 从后往前执行，避免段落索引变化。
            var ordered = actions
                .OrderByDescending(a => a.ParagraphIndex)
                .ThenByDescending(a => a.Action == "delete_page_break")
                .ToList();

            foreach (var action in ordered)
            {
                if (action.ParagraphIndex < 1 || action.ParagraphIndex > doc.Paragraphs.Count)
                {
                    action.Error = "段落索引已失效";
                    continue;
                }

                try
                {
                    var paragraph = doc.Paragraphs[action.ParagraphIndex];
                    switch (action.Action)
                    {
                        case "delete_page_break":
                            if (DeleteLastPageBreakInParagraph(doc, paragraph))
                            {
                                action.Applied = true;
                                result.AppliedCount++;
                            }
                            else
                            {
                                action.Error = "未找到手动分页符";
                            }
                            break;
                        case "clear_page_break_before":
                            paragraph.PageBreakBefore = 0;
                            action.Applied = true;
                            result.AppliedCount++;
                            break;
                        case "delete_empty_paragraph":
                            if (doc.Paragraphs.Count > 1 &&
                                string.IsNullOrWhiteSpace(CleanParagraphText(SafeRead(() => paragraph.Range.Text))))
                            {
                                paragraph.Range.Delete();
                                action.Applied = true;
                                result.AppliedCount++;
                            }
                            else
                            {
                                action.Error = "段落已非空或文档不能没有段落";
                            }
                            break;
                    }
                }
                catch (Exception ex)
                {
                    action.Error = ex.Message;
                }
            }

            result.Actions = actions;
        }

        private static bool DeleteLastPageBreakInParagraph(Document doc, Paragraph paragraph)
        {
            var text = SafeRead(() => paragraph.Range.Text) ?? string.Empty;
            var index = text.LastIndexOf('\f');
            if (index < 0)
            {
                return false;
            }

            var start = paragraph.Range.Start + index;
            object s = start;
            object e = start + 1;
            var range = doc.Range(ref s, ref e);
            try
            {
                range.Delete();
                return true;
            }
            finally
            {
                TryRelease(range);
            }
        }

        private sealed class PageAccumulator
        {
            public int SectionIndex;
            public bool HasMeaningful;
            public bool ForceFull;
            public bool CrossEnd;
            public double FirstY = double.MaxValue;
            public double LastY = double.MinValue;
            public int ParagraphCount;
            public int ImageCount;
            public int PageBreakCount;
            public int PageBreakBeforeCount;
            public int FirstParagraph;
            public int LastParagraph;
        }

        private static int GetDocumentPageCount(Document doc)
        {
            object missing = Type.Missing;
            var count = SafeRead(() => doc.ComputeStatistics(WdStatistic.wdStatisticPages, ref missing));
            return Math.Max(1, count);
        }

        private static PageSetupInfo GetPageSetupCached(
            Document doc,
            int sectionIndex,
            Dictionary<int, PageSetupInfo> cache)
        {
            if (sectionIndex < 1 || sectionIndex > doc.Sections.Count)
            {
                sectionIndex = 1;
            }

            PageSetupInfo setup;
            if (!cache.TryGetValue(sectionIndex, out setup))
            {
                setup = DescribePageSetup(doc, sectionIndex);
                cache[sectionIndex] = setup;
            }

            return setup;
        }

        private static int GetInformationInt(Range range, WdInformation information)
        {
            try
            {
                return Convert.ToInt32(range.Information[information]);
            }
            catch
            {
                return 0;
            }
        }

        private static double GetInformationDouble(Range range, WdInformation information)
        {
            try
            {
                return Convert.ToDouble(range.Information[information]);
            }
            catch
            {
                return 0;
            }
        }

        private static double EstimateLineHeight(Paragraph paragraph, Range range)
        {
            double spacing = SafeRead(() => (double)range.ParagraphFormat.LineSpacing);
            int fontSize = SafeRead(() => (int)range.Font.Size);
            var fallback = fontSize > 0 && fontSize < 1000 ? fontSize * 1.5 : 12.0;
            var height = spacing > 0 && spacing < 1000 ? spacing : fallback;

            try
            {
                var count = range.InlineShapes.Count;
                for (var i = 1; i <= count; i++)
                {
                    InlineShape shape = null;
                    try
                    {
                        shape = range.InlineShapes[i];
                        height = Math.Max(height, SafeRead(() => (double)shape.Height));
                    }
                    finally
                    {
                        TryRelease(shape);
                    }
                }
            }
            catch
            {
                // 图片高度读取失败时保留行高估算
            }

            return Math.Max(1, height);
        }

        private static string CleanParagraphText(string text)
        {
            if (string.IsNullOrEmpty(text))
            {
                return string.Empty;
            }

            return text
                .Replace("\r", string.Empty)
                .Replace("\a", string.Empty)
                .Replace("\f", string.Empty)
                .Replace("\v", string.Empty)
                .Trim();
        }

        // ============================== 批量缩放 ==============================

        private BatchResizeImagesResult ResizeImagesCore(Document doc, BatchResizeImagesRequest request)
        {
            var kind = (request.Kind ?? "inline").Trim().ToLowerInvariant();
            if (kind != "inline" && kind != "floating" && kind != "all")
            {
                throw new McpToolException(McpErrorCodes.InvalidParams, "kind 必须是 inline / floating / all");
            }

            var lockAspect = request.LockAspectRatio ?? true;
            var allowEnlarge = request.AllowEnlarge == true;
            var dryRun = request.DryRun == true;
            var reserve = Math.Max(0, request.ReserveHeight ?? 0);
            if (!request.Width.HasValue && !request.Height.HasValue &&
                !request.MaxWidth.HasValue && !request.MaxHeight.HasValue &&
                !request.ScalePercent.HasValue && request.FitToPage != true)
            {
                throw new McpToolException(McpErrorCodes.InvalidParams,
                    "至少提供 width/height/max_width/max_height/scale_percent 之一，或 fit_to_page=true");
            }

            var result = new BatchResizeImagesResult
            {
                Kind = kind,
                DryRun = dryRun,
            };

            var setupCache = new Dictionary<int, PageSetupInfo>();
            if (kind == "inline" || kind == "all")
            {
                var count = doc.InlineShapes.Count;
                for (var i = 1; i <= count; i++)
                {
                    InlineShape shape = null;
                    try
                    {
                        shape = doc.InlineShapes[i];
                        var type = SafeRead(() => shape.Type);
                        if (type != WdInlineShapeType.wdInlineShapePicture &&
                            type != WdInlineShapeType.wdInlineShapeLinkedPicture)
                        {
                            continue;
                        }

                        var paragraphIndex = GetParagraphIndexAt(doc, SafeRead(() => shape.Range.Start));
                        var page = GetShapePage(shape.Range);
                        if (!MatchesImageFilter(request, i, page, paragraphIndex))
                        {
                            continue;
                        }

                        var item = ResizeInlineShape(doc, i, shape, request, lockAspect, allowEnlarge, dryRun,
                            setupCache, reserve, page, paragraphIndex);
                        AddImageResult(result, item);
                    }
                    catch (Exception ex)
                    {
                        result.Failed++;
                        result.Images.Add(new ImageResizeResult
                        {
                            Kind = "inline",
                            Index = i,
                            Skipped = true,
                            Reason = "缩放失败：" + ex.Message,
                        });
                    }
                    finally
                    {
                        TryRelease(shape);
                    }
                }
            }

            if (kind == "floating" || kind == "all")
            {
                var count = doc.Shapes.Count;
                for (var i = 1; i <= count; i++)
                {
                    Shape shape = null;
                    try
                    {
                        shape = doc.Shapes[i];
                        var type = SafeRead(() => shape.Type);
                        if (type != Microsoft.Office.Core.MsoShapeType.msoPicture &&
                            type != Microsoft.Office.Core.MsoShapeType.msoLinkedPicture)
                        {
                            continue;
                        }

                        var anchorStart = SafeRead(() => shape.Anchor.Start);
                        var paragraphIndex = GetParagraphIndexAt(doc, anchorStart);
                        var page = GetShapePage(shape.Anchor);
                        if (!MatchesImageFilter(request, i, page, paragraphIndex))
                        {
                            continue;
                        }

                        var item = ResizeFloatingShape(doc, i, shape, request, lockAspect, allowEnlarge, dryRun,
                            setupCache, reserve, page, paragraphIndex);
                        AddImageResult(result, item);
                    }
                    catch (Exception ex)
                    {
                        result.Failed++;
                        result.Images.Add(new ImageResizeResult
                        {
                            Kind = "floating",
                            Index = i,
                            Skipped = true,
                            Reason = "缩放失败：" + ex.Message,
                        });
                    }
                    finally
                    {
                        TryRelease(shape);
                    }
                }
            }

            result.Message = dryRun
                ? $"匹配 {result.Matched} 张图片；预演完成，未修改文档。"
                : $"匹配 {result.Matched} 张图片，缩放 {result.Resized} 张，跳过 {result.Skipped} 张，失败 {result.Failed} 张。";
            return result;
        }

        private static ImageResizeResult ResizeInlineShape(
            Document doc,
            int index,
            InlineShape shape,
            BatchResizeImagesRequest request,
            bool lockAspect,
            bool allowEnlarge,
            bool dryRun,
            Dictionary<int, PageSetupInfo> setupCache,
            double reserve,
            int page,
            int paragraphIndex)
        {
            var oldWidth = SafeRead(() => (double)shape.Width);
            var oldHeight = SafeRead(() => (double)shape.Height);
            var item = new ImageResizeResult
            {
                Kind = "inline",
                Index = index,
                Page = page,
                ParagraphIndex = paragraphIndex,
                OldWidth = Math.Round(oldWidth, 2),
                OldHeight = Math.Round(oldHeight, 2),
                NewWidth = Math.Round(oldWidth, 2),
                NewHeight = Math.Round(oldHeight, 2),
            };

            if (oldWidth <= 0 || oldHeight <= 0)
            {
                item.Skipped = true;
                item.Reason = "图片尺寸无效";
                return item;
            }

            var setup = GetShapePageSetup(doc, shape.Range, setupCache);
            var contentBottom = setup.PageHeight - setup.BottomMargin;
            var top = GetInformationDouble(shape.Range, WdInformation.wdVerticalPositionRelativeToPage);
            var availableHeight = Math.Max(1, contentBottom - top - reserve);
            var target = CalculateTargetSize(oldWidth, oldHeight, request, setup, availableHeight, allowEnlarge);
            if (target == null)
            {
                item.Skipped = true;
                item.Reason = "没有可应用的尺寸约束";
                return item;
            }

            item.NewWidth = Math.Round(target.Item1, 2);
            item.NewHeight = Math.Round(target.Item2, 2);
            if (Math.Abs(item.NewWidth - oldWidth) < 0.01 && Math.Abs(item.NewHeight - oldHeight) < 0.01)
            {
                item.Skipped = true;
                item.Reason = "尺寸无需变化";
                return item;
            }

            if (!dryRun)
            {
                SetShapeSize(shape, item.NewWidth, item.NewHeight, lockAspect);
                item.NewWidth = Math.Round(SafeRead(() => (double)shape.Width), 2);
                item.NewHeight = Math.Round(SafeRead(() => (double)shape.Height), 2);
            }

            return item;
        }

        private static ImageResizeResult ResizeFloatingShape(
            Document doc,
            int index,
            Shape shape,
            BatchResizeImagesRequest request,
            bool lockAspect,
            bool allowEnlarge,
            bool dryRun,
            Dictionary<int, PageSetupInfo> setupCache,
            double reserve,
            int page,
            int paragraphIndex)
        {
            var oldWidth = SafeRead(() => (double)shape.Width);
            var oldHeight = SafeRead(() => (double)shape.Height);
            var item = new ImageResizeResult
            {
                Kind = "floating",
                Index = index,
                Name = SafeRead(() => shape.Name),
                Page = page,
                ParagraphIndex = paragraphIndex,
                OldWidth = Math.Round(oldWidth, 2),
                OldHeight = Math.Round(oldHeight, 2),
                NewWidth = Math.Round(oldWidth, 2),
                NewHeight = Math.Round(oldHeight, 2),
            };

            if (oldWidth <= 0 || oldHeight <= 0)
            {
                item.Skipped = true;
                item.Reason = "图片尺寸无效";
                return item;
            }

            var setup = GetShapePageSetup(doc, shape.Anchor, setupCache);
            var availableHeight = Math.Max(1, setup.PageHeight - setup.TopMargin - setup.BottomMargin - reserve);
            var target = CalculateTargetSize(oldWidth, oldHeight, request, setup, availableHeight, allowEnlarge);
            if (target == null)
            {
                item.Skipped = true;
                item.Reason = "没有可应用的尺寸约束";
                return item;
            }

            item.NewWidth = Math.Round(target.Item1, 2);
            item.NewHeight = Math.Round(target.Item2, 2);
            if (Math.Abs(item.NewWidth - oldWidth) < 0.01 && Math.Abs(item.NewHeight - oldHeight) < 0.01)
            {
                item.Skipped = true;
                item.Reason = "尺寸无需变化";
                return item;
            }

            if (!dryRun)
            {
                SetShapeSize(shape, item.NewWidth, item.NewHeight, lockAspect);
                item.NewWidth = Math.Round(SafeRead(() => (double)shape.Width), 2);
                item.NewHeight = Math.Round(SafeRead(() => (double)shape.Height), 2);
            }

            return item;
        }

        private static Tuple<double, double> CalculateTargetSize(
            double oldWidth,
            double oldHeight,
            BatchResizeImagesRequest request,
            PageSetupInfo setup,
            double availableHeight,
            bool allowEnlarge)
        {
            double? maxWidth = request.MaxWidth;
            double? maxHeight = request.MaxHeight;
            if (request.FitToPage == true)
            {
                var pageWidth = Math.Max(1, setup.PageWidth - setup.LeftMargin - setup.RightMargin - setup.Gutter);
                maxWidth = maxWidth.HasValue ? Math.Min(maxWidth.Value, pageWidth) : pageWidth;
                maxHeight = maxHeight.HasValue ? Math.Min(maxHeight.Value, availableHeight) : availableHeight;
            }

            double targetWidth = oldWidth;
            double targetHeight = oldHeight;
            var hasTarget = false;

            if (request.Width.HasValue || request.Height.HasValue)
            {
                hasTarget = true;
                if (request.Width.HasValue && request.Height.HasValue && !(request.LockAspectRatio ?? true))
                {
                    targetWidth = request.Width.Value;
                    targetHeight = request.Height.Value;
                }
                else if (request.Width.HasValue)
                {
                    targetWidth = request.Width.Value;
                    targetHeight = request.LockAspectRatio ?? true
                        ? oldHeight * targetWidth / oldWidth
                        : oldHeight;
                }
                else
                {
                    targetHeight = request.Height.Value;
                    targetWidth = request.LockAspectRatio ?? true
                        ? oldWidth * targetHeight / oldHeight
                        : oldWidth;
                }
            }

            if (!hasTarget && (maxWidth.HasValue || maxHeight.HasValue))
            {
                hasTarget = true;
                var scale = 1.0;
                if (maxWidth.HasValue)
                {
                    scale = Math.Min(scale, maxWidth.Value / oldWidth);
                }

                if (maxHeight.HasValue)
                {
                    scale = Math.Min(scale, maxHeight.Value / oldHeight);
                }

                if (!allowEnlarge)
                {
                    scale = Math.Min(scale, 1.0);
                }

                targetWidth = oldWidth * scale;
                targetHeight = oldHeight * scale;
            }

            if (request.ScalePercent.HasValue)
            {
                hasTarget = true;
                var scale = request.ScalePercent.Value / 100.0;
                targetWidth *= scale;
                targetHeight *= scale;
            }

            if (!hasTarget)
            {
                return null;
            }

            if (maxWidth.HasValue && targetWidth > maxWidth.Value)
            {
                var scale = maxWidth.Value / targetWidth;
                targetWidth *= scale;
                targetHeight *= scale;
            }

            if (maxHeight.HasValue && targetHeight > maxHeight.Value)
            {
                var scale = maxHeight.Value / targetHeight;
                targetWidth *= scale;
                targetHeight *= scale;
            }

            if (targetWidth <= 0 || targetHeight <= 0)
            {
                return null;
            }

            return Tuple.Create(targetWidth, targetHeight);
        }

        private static void SetShapeSize(dynamic shape, double width, double height, bool lockAspect)
        {
            try
            {
                shape.LockAspectRatio = Microsoft.Office.Core.MsoTriState.msoFalse;
            }
            catch
            {
                // 某些图片类型不支持锁定纵横比
            }

            try
            {
                shape.Width = (float)width;
                shape.Height = (float)height;
            }
            finally
            {
                try
                {
                    shape.LockAspectRatio = lockAspect
                        ? Microsoft.Office.Core.MsoTriState.msoTrue
                        : Microsoft.Office.Core.MsoTriState.msoFalse;
                }
                catch
                {
                    // 忽略
                }
            }
        }

        private static bool MatchesImageFilter(
            BatchResizeImagesRequest request,
            int index,
            int page,
            int paragraphIndex)
        {
            if (request.Indexes != null && request.Indexes.Count > 0 && !request.Indexes.Contains(index))
            {
                return false;
            }

            if (request.Pages != null && request.Pages.Count > 0 && !request.Pages.Contains(page))
            {
                return false;
            }

            if (request.StartParagraph.HasValue && paragraphIndex < request.StartParagraph.Value)
            {
                return false;
            }

            if (request.EndParagraph.HasValue && paragraphIndex > request.EndParagraph.Value)
            {
                return false;
            }

            return true;
        }

        private static void AddImageResult(BatchResizeImagesResult result, ImageResizeResult item)
        {
            result.Matched++;
            if (item.Skipped)
            {
                result.Skipped++;
            }
            else
            {
                result.Resized++;
            }

            result.Images.Add(item);
        }

        private static int GetShapePage(Range range)
        {
            try
            {
                if (range == null)
                {
                    return 0;
                }

                object start = range.Start;
                var collapsed = range.Document.Range(ref start, ref start);
                try
                {
                    return GetInformationInt(collapsed, WdInformation.wdActiveEndPageNumber);
                }
                finally
                {
                    TryRelease(collapsed);
                }
            }
            catch
            {
                return 0;
            }
        }

        private static PageSetupInfo GetShapePageSetup(
            Document doc,
            Range range,
            Dictionary<int, PageSetupInfo> cache)
        {
            var section = 1;
            try
            {
                object start = range.Start;
                var collapsed = doc.Range(ref start, ref start);
                try
                {
                    section = GetInformationInt(collapsed, WdInformation.wdActiveEndSectionNumber);
                }
                finally
                {
                    TryRelease(collapsed);
                }
            }
            catch
            {
                section = 1;
            }

            return GetPageSetupCached(doc, section, cache);
        }

        private static string NormalizeAnchorName(string name, int paragraphIndex)
        {
            var value = string.IsNullOrWhiteSpace(name)
                ? "mcp_p" + paragraphIndex
                : name.Trim();
            var chars = value
                .Select(ch => char.IsLetterOrDigit(ch) || ch == '_' ? ch : '_')
                .ToArray();
            value = new string(chars);
            if (value.Length == 0 || !char.IsLetter(value[0]))
            {
                value = "mcp_" + value;
            }

            if (value.Length > 40)
            {
                value = value.Substring(0, 40);
            }

            return value;
        }
    }
}
