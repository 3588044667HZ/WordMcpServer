using System;
using System.Collections.Generic;
using Microsoft.Office.Interop.Word;
using Newtonsoft.Json;
using WordMcpServer.Mcp;
using WordMcpServer.Mcp.Tools;
using OfficeCore = Microsoft.Office.Core;

namespace WordMcpServer.Services
{
    // ============================== 复合工具 DTO ==============================

    /// <summary>insert_figure 请求：图片 + 题注一次完成。</summary>
    public sealed class InsertFigureRequest
    {
        public string Path { get; set; }

        /// <summary>插入到该段落之后；缺省追加到文档末尾。</summary>
        public int? AfterParagraph { get; set; }

        public double? Width { get; set; }
        public double? Height { get; set; }
        public string AltText { get; set; }

        /// <summary>left / center / right；同时作用于图片段与题注段。</summary>
        public string Alignment { get; set; }

        /// <summary>题注文字；为空时不插入题注。</summary>
        public string Caption { get; set; }

        /// <summary>题注标签，默认“图”。</summary>
        public string CaptionLabel { get; set; } = "图";

        /// <summary>题注样式（如 caption / 题注 或自定义样式名）。</summary>
        public string CaptionStyle { get; set; }

        /// <summary>above / below，默认 below。</summary>
        public string CaptionPosition { get; set; } = "below";
    }

    /// <summary>insert_figure 结果。</summary>
    public sealed class InsertFigureResult
    {
        [JsonProperty("image_index")] public int ImageIndex { get; set; }
        [JsonProperty("image_paragraph_index")] public int ImageParagraphIndex { get; set; }
        [JsonProperty("caption_paragraph_index")] public int? CaptionParagraphIndex { get; set; }
        [JsonProperty("width")] public double Width { get; set; }
        [JsonProperty("height")] public double Height { get; set; }
        [JsonProperty("paragraph_count")] public int ParagraphCount { get; set; }
        [JsonProperty("message")] public string Message { get; set; }
    }

    /// <summary>format_range 的单段/字符区间。</summary>
    public sealed class FormatRangeTarget
    {
        [JsonProperty("paragraph_index")] public int ParagraphIndex { get; set; }

        /// <summary>段内字符偏移（0 基，含）；缺省 0。</summary>
        [JsonProperty("start")] public int? Start { get; set; }

        /// <summary>段内字符偏移（0 基，不含）；缺省到段落文本末尾。</summary>
        [JsonProperty("end")] public int? End { get; set; }
    }

    /// <summary>format_range 请求。</summary>
    public sealed class FormatRangeRequest
    {
        [JsonProperty("paragraph_index")] public int? ParagraphIndex { get; set; }
        [JsonProperty("bookmark")] public string Bookmark { get; set; }
        [JsonProperty("start")] public int? Start { get; set; }
        [JsonProperty("end")] public int? End { get; set; }
        [JsonProperty("start_paragraph")] public int? StartParagraph { get; set; }
        [JsonProperty("end_paragraph")] public int? EndParagraph { get; set; }
        [JsonProperty("ranges")] public List<FormatRangeTarget> Ranges { get; set; }

        /// <summary>字符格式；未提供的字段保持不变。</summary>
        public SetTextStyleRequest TextStyle { get; set; }

        /// <summary>段落格式；未提供的字段保持不变。</summary>
        public SetParagraphFormatRequest ParagraphFormat { get; set; }
    }

    /// <summary>format_range 结果。</summary>
    public sealed class FormatRangeResult
    {
        [JsonProperty("applied_count")] public int AppliedCount { get; set; }
        [JsonProperty("paragraph_count")] public int ParagraphCount { get; set; }
        [JsonProperty("message")] public string Message { get; set; }
    }

    /// <summary>get_document_map 请求。</summary>
    public sealed class DocumentMapRequest
    {
        [JsonProperty("start_paragraph")] public int? StartParagraph { get; set; }
        [JsonProperty("end_paragraph")] public int? EndParagraph { get; set; }
        [JsonProperty("max_items")] public int? MaxItems { get; set; }
        [JsonProperty("include_text")] public bool? IncludeText { get; set; }
        [JsonProperty("max_text_chars")] public int? MaxTextChars { get; set; }
    }

    /// <summary>文档地图中的单个段落摘要。</summary>
    public sealed class DocumentMapItem
    {
        [JsonProperty("paragraph_index")] public int ParagraphIndex { get; set; }
        [JsonProperty("style")] public string Style { get; set; }
        [JsonProperty("alignment")] public string Alignment { get; set; }
        [JsonProperty("outline_level")] public string OutlineLevel { get; set; }
        [JsonProperty("text")] public string Text { get; set; }
        [JsonProperty("text_truncated")] public bool TextTruncated { get; set; }
        [JsonProperty("in_table")] public bool InTable { get; set; }
        [JsonProperty("list_type")] public string ListType { get; set; }
        [JsonProperty("list_level")] public int? ListLevel { get; set; }
        [JsonProperty("has_image")] public bool HasImage { get; set; }
        [JsonProperty("has_ole")] public bool HasOle { get; set; }
        [JsonProperty("has_equation")] public bool HasEquation { get; set; }
        [JsonProperty("equation_count")] public int EquationCount { get; set; }
        [JsonProperty("math_justification")] public string MathJustification { get; set; }
        [JsonProperty("has_field")] public bool HasField { get; set; }
    }

    /// <summary>get_document_map 结果。</summary>
    public sealed class DocumentMapResult
    {
        [JsonProperty("start_paragraph")] public int StartParagraph { get; set; }
        [JsonProperty("end_paragraph")] public int EndParagraph { get; set; }
        [JsonProperty("paragraph_count")] public int ParagraphCount { get; set; }
        [JsonProperty("returned_count")] public int ReturnedCount { get; set; }
        [JsonProperty("truncated")] public bool Truncated { get; set; }
        [JsonProperty("next_start")] public int? NextStart { get; set; }
        [JsonProperty("hint")] public string Hint { get; set; }
        [JsonProperty("items")] public List<DocumentMapItem> Items { get; set; } = new List<DocumentMapItem>();
    }

    /// <summary>get_paragraphs 结果。</summary>
    public sealed class ParagraphBatchResult
    {
        [JsonProperty("start_paragraph")] public int StartParagraph { get; set; }
        [JsonProperty("end_paragraph")] public int EndParagraph { get; set; }
        [JsonProperty("paragraph_count")] public int ParagraphCount { get; set; }
        [JsonProperty("returned_count")] public int ReturnedCount { get; set; }
        [JsonProperty("truncated")] public bool Truncated { get; set; }
        [JsonProperty("items")] public List<ParagraphDetail> Items { get; set; } = new List<ParagraphDetail>();
    }

    /// <summary>format_code_block 请求。</summary>
    public sealed class FormatCodeBlockRequest
    {
        [JsonProperty("start_paragraph")] public int StartParagraph { get; set; }
        [JsonProperty("end_paragraph")] public int EndParagraph { get; set; }
        [JsonProperty("language")] public string Language { get; set; } = "text";
        [JsonProperty("theme")] public string Theme { get; set; } = "vs-light";
        [JsonProperty("font_name")] public string FontName { get; set; } = "Consolas";
        [JsonProperty("font_size")] public double? FontSize { get; set; }
        [JsonProperty("keep_together")] public bool? KeepTogether { get; set; }
    }

    /// <summary>format_code_block 结果。</summary>
    public sealed class FormatCodeBlockResult
    {
        [JsonProperty("paragraphs_formatted")] public int ParagraphsFormatted { get; set; }
        [JsonProperty("tokens_colored")] public int TokensColored { get; set; }
        [JsonProperty("language")] public string Language { get; set; }
        [JsonProperty("theme")] public string Theme { get; set; }
        [JsonProperty("message")] public string Message { get; set; }
    }

    // ============================== 服务契约扩展 ==============================

    public partial interface IWordService
    {
        InsertFigureResult InsertFigure(InsertFigureRequest request);
        FormatRangeResult FormatRange(FormatRangeRequest request);
        DocumentMapResult GetDocumentMap(DocumentMapRequest request);
        ParagraphBatchResult GetParagraphs(int startParagraph, int endParagraph);
        FormatCodeBlockResult FormatCodeBlock(FormatCodeBlockRequest request);

        /// <summary>开始一个跨多次工具调用的 Word 自定义撤销记录；返回是否成功开始。</summary>
        bool BeginBatch(string name);

        /// <summary>结束批量撤销记录；rollback=true 时尝试撤销整个记录。</summary>
        bool EndBatch(bool rollback);
    }

    // ============================== 服务实现 ==============================

    public sealed partial class WordService
    {
        private const int DefaultDocumentMapMaxItems = 60;
        private const int DefaultDocumentMapTextChars = 80;
        private const int MaxParagraphBatchSize = 200;

        private UndoRecord _batchUndoRecord;

        public bool BeginBatch(string name)
        {
            return Run("开始批量操作", () =>
            {
                if (_batchUndoRecord != null)
                {
                    throw new McpToolException(McpErrorCodes.OperationFailed,
                        "已有批量操作正在进行，不支持嵌套 apply_batch");
                }

                var undo = _app.UndoRecord;
                if (undo != null && !undo.IsRecordingCustomRecord)
                {
                    undo.StartCustomRecord("MCP: " + (string.IsNullOrWhiteSpace(name) ? "批量操作" : name));
                    _batchUndoRecord = undo;
                    return true;
                }

                return false;
            });
        }

        public bool EndBatch(bool rollback)
        {
            return Run("结束批量操作", () =>
            {
                var undo = _batchUndoRecord;
                _batchUndoRecord = null;
                if (undo == null)
                {
                    return false;
                }

                try
                {
                    undo.EndCustomRecord();
                }
                catch
                {
                    // 记录结束失败时仍尝试回滚
                }

                if (rollback)
                {
                    try
                    {
                        var doc = _app.ActiveDocument;
                        if (doc != null)
                        {
                            object times = 1;
                            doc.Undo(ref times);
                        }
                    }
                    catch
                    {
                        // 回滚失败时保留已执行结果，由调用方返回错误
                    }
                }

                return true;
            });
        }

        public InsertFigureResult InsertFigure(InsertFigureRequest request)
        {
            return Mutate("插入图片与题注", () => WithScreenUpdating(() =>
            {
                var doc = GetActiveDocumentOrThrow();
                if (request == null || string.IsNullOrWhiteSpace(request.Path))
                {
                    throw new McpToolException(McpErrorCodes.InvalidParams, "缺少必填参数：path");
                }

                int imageParagraphIndex;
                if (request.AfterParagraph.HasValue)
                {
                    var after = request.AfterParagraph.Value;
                    var anchorParagraph = GetParagraphOrThrow(doc, after);
                    if (SafeRead(() => (bool)anchorParagraph.Range.Information[WdInformation.wdWithInTable]))
                    {
                        throw new McpToolException(McpErrorCodes.InvalidParams,
                            "after_paragraph 不能位于表格内；请指定表格之后的段落");
                    }

                    imageParagraphIndex = AddParagraphCore(doc, null, after + 1);
                }
                else
                {
                    imageParagraphIndex = AddParagraphCore(doc, null, null);
                }

                var image = InsertImage(new InsertImageRequest
                {
                    Path = request.Path,
                    Width = request.Width,
                    Height = request.Height,
                    Alignment = request.Alignment,
                    Layout = "inline",
                    AltText = request.AltText,
                    ParagraphIndex = imageParagraphIndex,
                });

                int? captionIndex = null;
                if (!string.IsNullOrWhiteSpace(request.Caption))
                {
                    var caption = InsertCaption(new InsertCaptionRequest
                    {
                        Label = request.CaptionLabel,
                        Title = request.Caption,
                        Position = request.CaptionPosition,
                        ParagraphIndex = imageParagraphIndex,
                    });

                    captionIndex = caption.ParagraphIndex;
                    if (!string.IsNullOrWhiteSpace(request.CaptionStyle))
                    {
                        var captionParagraph = GetParagraphOrThrow(doc, captionIndex.Value);
                        object styleObj = ResolveStyleValue(doc, request.CaptionStyle);
                        captionParagraph.Range.set_Style(ref styleObj);
                    }

                    if (!string.IsNullOrWhiteSpace(request.Alignment))
                    {
                        var captionParagraph = GetParagraphOrThrow(doc, captionIndex.Value);
                        captionParagraph.Range.ParagraphFormat.Alignment = ParseAlignment(request.Alignment);
                    }
                }

                // 题注插在图片上方时，图片段落索引会 +1；按图片本身的 Range 重新定位
                var finalImageParagraphIndex = image.ParagraphIndex;
                InlineShape insertedShape = null;
                try
                {
                    insertedShape = doc.InlineShapes[image.Index];
                    finalImageParagraphIndex = GetParagraphIndexAt(doc, SafeRead(() => insertedShape.Range.Start));
                }
                finally
                {
                    TryRelease(insertedShape);
                }

                return new InsertFigureResult
                {
                    ImageIndex = image.Index,
                    ImageParagraphIndex = finalImageParagraphIndex,
                    CaptionParagraphIndex = captionIndex,
                    Width = image.Width,
                    Height = image.Height,
                    ParagraphCount = doc.Paragraphs.Count,
                    Message = captionIndex.HasValue ? "已插入图片与题注" : "已插入图片",
                };
            }));
        }

        public FormatRangeResult FormatRange(FormatRangeRequest request)
        {
            return Mutate("范围格式化", () => WithScreenUpdating(() =>
            {
                var doc = GetActiveDocumentOrThrow();
                if (request == null)
                {
                    throw new McpToolException(McpErrorCodes.InvalidParams, "缺少参数");
                }

                if (request.TextStyle == null && request.ParagraphFormat == null)
                {
                    throw new McpToolException(McpErrorCodes.InvalidParams,
                        "至少提供文本格式或段落格式参数之一");
                }

                var applied = 0;
                if (request.Ranges != null && request.Ranges.Count > 0)
                {
                    foreach (var target in request.Ranges)
                    {
                        if (target == null)
                        {
                            continue;
                        }

                        ApplyFormatTarget(doc, request, target.ParagraphIndex, target.Start, target.End);
                        applied++;
                    }
                }
                else if (request.ParagraphIndex.HasValue || !string.IsNullOrWhiteSpace(request.Bookmark))
                {
                    var index = ResolveParagraphIndex(doc, request.ParagraphIndex, request.Bookmark);
                    ApplyFormatTarget(doc, request, index, request.Start, request.End);
                    applied = 1;
                }
                else if (request.StartParagraph.HasValue && request.EndParagraph.HasValue)
                {
                    var startIndex = request.StartParagraph.Value;
                    var endIndex = request.EndParagraph.Value;
                    ValidateParagraphRange(doc, startIndex, endIndex);

                    if (request.Start.HasValue || request.End.HasValue)
                    {
                        // 多段 + 偏移：应用到从首段偏移到末段偏移的连续文档范围
                        var first = GetParagraphOrThrow(doc, startIndex);
                        var last = GetParagraphOrThrow(doc, endIndex);
                        var firstStart = first.Range.Start;
                        var lastStart = last.Range.Start;
                        var lastLength = Math.Max(0, last.Range.End - last.Range.Start - 1);
                        var startOffset = request.Start ?? 0;
                        var endOffset = request.End ?? lastLength;
                        if (startOffset < 0 || endOffset < startOffset)
                        {
                            throw new McpToolException(McpErrorCodes.InvalidParams,
                                "start/end 必须满足 0 <= start <= end");
                        }

                        var startPos = firstStart + startOffset;
                        var endPos = lastStart + Math.Min(endOffset, lastLength);
                        ApplyFormatToDocumentRange(doc, request, startPos, endPos, startIndex, endIndex);
                        applied = endIndex - startIndex + 1;
                    }
                    else
                    {
                        var first = GetParagraphOrThrow(doc, startIndex);
                        var last = GetParagraphOrThrow(doc, endIndex);
                        ApplyFormatToDocumentRange(doc, request,
                            first.Range.Start, Math.Max(first.Range.Start, last.Range.End - 1),
                            startIndex, endIndex);
                        applied = endIndex - startIndex + 1;
                    }
                }
                else
                {
                    throw new McpToolException(McpErrorCodes.InvalidParams,
                        "必须提供 paragraph_index、bookmark、ranges 或 start_paragraph+end_paragraph");
                }

                return new FormatRangeResult
                {
                    AppliedCount = applied,
                    ParagraphCount = doc.Paragraphs.Count,
                    Message = $"已格式化 {applied} 个范围",
                };
            }));
        }

        public DocumentMapResult GetDocumentMap(DocumentMapRequest request)
        {
            return Run("读取文档地图", () =>
            {
                var doc = GetActiveDocumentOrThrow();
                var total = doc.Paragraphs.Count;
                var start = request != null && request.StartParagraph.HasValue
                    ? Math.Max(1, request.StartParagraph.Value)
                    : 1;
                var end = request != null && request.EndParagraph.HasValue
                    ? Math.Min(total, request.EndParagraph.Value)
                    : total;
                if (start > end)
                {
                    throw new McpToolException(McpErrorCodes.InvalidParams,
                        $"start_paragraph ({start}) 不能大于 end_paragraph ({end})");
                }

                var maxItems = request != null && request.MaxItems.HasValue
                    ? Math.Max(1, Math.Min(2000, request.MaxItems.Value))
                    : DefaultDocumentMapMaxItems;
                var includeText = request == null || !request.IncludeText.HasValue || request.IncludeText.Value;
                var maxTextChars = request != null && request.MaxTextChars.HasValue
                    ? Math.Max(0, Math.Min(2000, request.MaxTextChars.Value))
                    : DefaultDocumentMapTextChars;

                var flags = BuildParagraphFlags(doc);
                var result = new DocumentMapResult
                {
                    StartParagraph = start,
                    EndParagraph = end,
                    ParagraphCount = total,
                };

                for (var i = start; i <= end; i++)
                {
                    if (result.Items.Count >= maxItems)
                    {
                        result.Truncated = true;
                        result.NextStart = i;
                        break;
                    }

                    Paragraph p = null;
                    try
                    {
                        p = doc.Paragraphs[i];
                        var text = TrimParagraphText(SafeRead(() => p.Range.Text)) ?? string.Empty;
                        var truncated = false;
                        if (includeText && text.Length > maxTextChars)
                        {
                            text = text.Substring(0, maxTextChars);
                            truncated = true;
                        }
                        else if (!includeText)
                        {
                            text = null;
                        }

                        ParagraphFlags flag;
                        flags.TryGetValue(i, out flag);
                        var equationCount = SafeRead(() => p.Range.OMaths.Count);
                        string mathJustification = null;
                        if (equationCount > 0)
                        {
                            OMath math = null;
                            try
                            {
                                math = p.Range.OMaths[1];
                                mathJustification = SafeRead(() => DescribeMathJustification(math.Justification));
                            }
                            finally
                            {
                                TryRelease(math);
                            }
                        }

                        result.Items.Add(new DocumentMapItem
                        {
                            ParagraphIndex = i,
                            Style = SafeRead(() => ((Style)p.Range.get_Style())?.NameLocal),
                            Alignment = SafeRead(() => DescribeAlignment(p.Alignment)),
                            OutlineLevel = SafeRead(() => DescribeOutlineLevel(p.OutlineLevel)),
                            Text = text,
                            TextTruncated = truncated,
                            InTable = SafeRead(() => (bool)p.Range.Information[WdInformation.wdWithInTable]),
                            ListType = SafeRead(() => DescribeListType(p.Range.ListFormat.ListType)),
                            ListLevel = SafeRead(() => (int?)p.Range.ListFormat.ListLevelNumber),
                            HasImage = flag != null && flag.HasImage,
                            HasOle = flag != null && flag.HasOle,
                            HasEquation = equationCount > 0,
                            EquationCount = equationCount,
                            MathJustification = mathJustification,
                            HasField = SafeRead(() => p.Range.Fields.Count > 0),
                        });
                    }
                    finally
                    {
                        TryRelease(p);
                    }
                }

                result.ReturnedCount = result.Items.Count;
                if (result.Truncated)
                {
                    result.Hint = result.NextStart.HasValue
                        ? $"结果已截断；使用 start_paragraph={result.NextStart.Value} 继续读取"
                        : "结果已截断；请缩小 max_text_chars 或使用 include_text=false";
                }

                return result;
            });
        }

        public ParagraphBatchResult GetParagraphs(int startParagraph, int endParagraph)
        {
            return Run("批量读取段落", () =>
            {
                var doc = GetActiveDocumentOrThrow();
                var total = doc.Paragraphs.Count;
                var start = Math.Max(1, startParagraph);
                var end = Math.Min(total, endParagraph);
                if (start > end)
                {
                    throw new McpToolException(McpErrorCodes.InvalidParams,
                        $"start_paragraph ({start}) 不能大于 end_paragraph ({end})");
                }

                var result = new ParagraphBatchResult
                {
                    StartParagraph = start,
                    EndParagraph = end,
                    ParagraphCount = total,
                };

                for (var i = start; i <= end; i++)
                {
                    if (result.Items.Count >= MaxParagraphBatchSize)
                    {
                        result.Truncated = true;
                        break;
                    }

                    var p = GetParagraphOrThrow(doc, i);
                    result.Items.Add(DescribeParagraphDetail(doc, p, i));
                }

                result.ReturnedCount = result.Items.Count;
                return result;
            });
        }

        public FormatCodeBlockResult FormatCodeBlock(FormatCodeBlockRequest request)
        {
            return Mutate("格式化代码块", () => WithScreenUpdating(() =>
            {
                var doc = GetActiveDocumentOrThrow();
                if (request == null)
                {
                    throw new McpToolException(McpErrorCodes.InvalidParams, "缺少参数");
                }

                ValidateParagraphRange(doc, request.StartParagraph, request.EndParagraph);
                var language = NormalizeCodeLanguage(request.Language);
                var theme = ParseCodeTheme(request.Theme);
                var fontName = string.IsNullOrWhiteSpace(request.FontName) ? "Consolas" : request.FontName.Trim();
                var fontSize = request.FontSize ?? 9.0;
                if (fontSize < 1 || fontSize > 400)
                {
                    throw new McpToolException(McpErrorCodes.InvalidParams, "font_size 必须在 1-400 之间");
                }

                var formatted = 0;
                var colored = 0;
                for (var i = request.StartParagraph; i <= request.EndParagraph; i++)
                {
                    Paragraph p = null;
                    try
                    {
                        p = doc.Paragraphs[i];
                        var range = p.Range;

                        ApplyFont(range, new SetTextStyleRequest
                        {
                            FontName = fontName,
                            FontSize = fontSize,
                        });

                        range.ParagraphFormat.LeftIndent = 12;
                        range.ParagraphFormat.RightIndent = 0;
                        range.ParagraphFormat.SpaceBefore = 0;
                        range.ParagraphFormat.SpaceAfter = 0;
                        range.ParagraphFormat.LineSpacingRule = WdLineSpacing.wdLineSpaceSingle;
                        range.ParagraphFormat.KeepTogether = (request.KeepTogether ?? true) ? -1 : 0;
                        if (i < request.EndParagraph)
                        {
                            range.ParagraphFormat.KeepWithNext = -1;
                        }

                        if (theme.Background.HasValue)
                        {
                            range.Shading.BackgroundPatternColor = ArgbToWdColor(theme.Background.Value);
                        }

                        ApplyCodeBorders(range, theme.Border);

                        if (!string.Equals(language, "text", StringComparison.Ordinal))
                        {
                            colored += ColorizeCodeParagraph(doc, p, language, theme);
                        }

                        formatted++;
                    }
                    finally
                    {
                        TryRelease(p);
                    }
                }

                return new FormatCodeBlockResult
                {
                    ParagraphsFormatted = formatted,
                    TokensColored = colored,
                    Language = language,
                    Theme = string.IsNullOrWhiteSpace(request.Theme) ? "vs-light" : request.Theme.Trim(),
                    Message = $"已格式化 {formatted} 段代码",
                };
            }));
        }

        // ============================== 内部辅助 ==============================

        private static void ApplyFormatTarget(Document doc, FormatRangeRequest request,
            int paragraphIndex, int? start, int? end)
        {
            var p = GetParagraphOrThrow(doc, paragraphIndex);
            var textLength = Math.Max(0, p.Range.End - p.Range.Start - 1);
            var startOffset = start ?? 0;
            var endOffset = end ?? textLength;
            if (startOffset < 0 || endOffset < startOffset || endOffset > textLength)
            {
                throw new McpToolException(McpErrorCodes.InvalidParams,
                    $"段落 {paragraphIndex} 的 start/end 超出范围（文本长度 {textLength}，" +
                    $"要求 0 <= start <= end <= {textLength}）");
            }

            if (request.TextStyle != null && startOffset < endOffset)
            {
                object rangeStart = p.Range.Start + startOffset;
                object rangeEnd = p.Range.Start + endOffset;
                Range textRange = null;
                try
                {
                    textRange = doc.Range(ref rangeStart, ref rangeEnd);
                    ApplyFont(textRange, request.TextStyle);
                }
                finally
                {
                    TryRelease(textRange);
                }
            }

            if (request.ParagraphFormat != null)
            {
                ApplyParagraphFormat(p.Range.ParagraphFormat, request.ParagraphFormat);
            }
        }

        private static void ApplyFormatToDocumentRange(Document doc, FormatRangeRequest request,
            int startPosition, int endPosition, int startParagraph, int endParagraph)
        {
            if (request.TextStyle != null && endPosition > startPosition)
            {
                object rangeStart = startPosition;
                object rangeEnd = endPosition;
                Range range = null;
                try
                {
                    range = doc.Range(ref rangeStart, ref rangeEnd);
                    ApplyFont(range, request.TextStyle);
                }
                finally
                {
                    TryRelease(range);
                }
            }

            if (request.ParagraphFormat != null)
            {
                for (var i = startParagraph; i <= endParagraph; i++)
                {
                    var p = GetParagraphOrThrow(doc, i);
                    ApplyParagraphFormat(p.Range.ParagraphFormat, request.ParagraphFormat);
                }
            }
        }

        private static void ValidateParagraphRange(Document doc, int startParagraph, int endParagraph)
        {
            var total = doc.Paragraphs.Count;
            if (startParagraph < 1 || endParagraph > total || startParagraph > endParagraph)
            {
                throw new McpToolException(McpErrorCodes.ParagraphOutOfRange,
                    $"段落范围 {startParagraph}-{endParagraph} 非法（当前共 {total} 段）");
            }
        }

        private sealed class ParagraphFlags
        {
            public bool HasImage;
            public bool HasOle;
        }

        private static Dictionary<int, ParagraphFlags> BuildParagraphFlags(Document doc)
        {
            var result = new Dictionary<int, ParagraphFlags>();

            for (var i = 1; i <= doc.InlineShapes.Count; i++)
            {
                InlineShape shape = null;
                try
                {
                    shape = doc.InlineShapes[i];
                    var type = SafeRead(() => shape.Type);
                    var isImage = type == WdInlineShapeType.wdInlineShapePicture
                        || type == WdInlineShapeType.wdInlineShapeLinkedPicture;
                    var isOle = type == WdInlineShapeType.wdInlineShapeEmbeddedOLEObject
                        || type == WdInlineShapeType.wdInlineShapeOLEControlObject;
                    if (!isImage && !isOle)
                    {
                        continue;
                    }

                    var paragraphIndex = GetParagraphIndexAt(doc, SafeRead(() => shape.Range.Start));
                    if (paragraphIndex < 1)
                    {
                        continue;
                    }

                    ParagraphFlags flags;
                    if (!result.TryGetValue(paragraphIndex, out flags))
                    {
                        flags = new ParagraphFlags();
                        result[paragraphIndex] = flags;
                    }

                    flags.HasImage = flags.HasImage || isImage;
                    flags.HasOle = flags.HasOle || isOle;
                }
                finally
                {
                    TryRelease(shape);
                }
            }

            for (var i = 1; i <= doc.Shapes.Count; i++)
            {
                Shape shape = null;
                try
                {
                    shape = doc.Shapes[i];
                    var type = SafeRead(() => shape.Type);
                    if (type != OfficeCore.MsoShapeType.msoPicture
                        && type != OfficeCore.MsoShapeType.msoLinkedPicture)
                    {
                        continue;
                    }

                    var paragraphIndex = GetParagraphIndexAt(doc, SafeRead(() => shape.Anchor.Start));
                    if (paragraphIndex < 1)
                    {
                        continue;
                    }

                    ParagraphFlags flags;
                    if (!result.TryGetValue(paragraphIndex, out flags))
                    {
                        flags = new ParagraphFlags();
                        result[paragraphIndex] = flags;
                    }

                    flags.HasImage = true;
                }
                finally
                {
                    TryRelease(shape);
                }
            }

            return result;
        }

        private static string NormalizeCodeLanguage(string language)
        {
            var value = string.IsNullOrWhiteSpace(language) ? "text" : language.Trim().ToLowerInvariant();
            switch (value)
            {
                case "matlab":
                case "m":
                    return "matlab";
                case "python":
                case "py":
                    return "python";
                case "csharp":
                case "c#":
                case "cs":
                    return "csharp";
                case "javascript":
                case "js":
                case "typescript":
                case "ts":
                    return "javascript";
                case "c":
                case "cpp":
                case "c++":
                case "java":
                    return "c";
                case "sql":
                    return "sql";
                case "json":
                    return "json";
                case "text":
                case "plain":
                case "plaintext":
                    return "text";
                default:
                    throw new McpToolException(McpErrorCodes.UnsupportedType,
                        $"不支持的代码语言：{language}（支持 matlab / python / csharp / javascript / c / java / sql / json / text）");
            }
        }

        private sealed class CodeTheme
        {
            public int Keyword;
            public bool KeywordBold;
            public int String;
            public int Comment;
            public int Number;
            public int? Background;
            public int Border;

            public static CodeTheme Light()
            {
                return new CodeTheme
                {
                    Keyword = Rgb(0, 0, 255),
                    KeywordBold = true,
                    String = Rgb(163, 21, 21),
                    Comment = Rgb(0, 128, 0),
                    Number = Rgb(9, 134, 88),
                    Background = Rgb(246, 248, 250),
                    Border = Rgb(208, 215, 222),
                };
            }

            public static CodeTheme Dark()
            {
                return new CodeTheme
                {
                    Keyword = Rgb(86, 156, 214),
                    KeywordBold = true,
                    String = Rgb(206, 145, 120),
                    Comment = Rgb(106, 153, 85),
                    Number = Rgb(181, 206, 168),
                    Background = Rgb(30, 30, 30),
                    Border = Rgb(60, 60, 60),
                };
            }

            public static CodeTheme Print()
            {
                return new CodeTheme
                {
                    Keyword = Rgb(0, 0, 0),
                    KeywordBold = true,
                    String = Rgb(51, 51, 51),
                    Comment = Rgb(102, 102, 102),
                    Number = Rgb(51, 51, 51),
                    Background = Rgb(242, 242, 242),
                    Border = Rgb(128, 128, 128),
                };
            }
        }

        private static CodeTheme ParseCodeTheme(string theme)
        {
            var value = string.IsNullOrWhiteSpace(theme) ? "vs-light" : theme.Trim().ToLowerInvariant();
            switch (value)
            {
                case "vs-light":
                case "light":
                case "default":
                    return CodeTheme.Light();
                case "vs-dark":
                case "dark":
                    return CodeTheme.Dark();
                case "print":
                    return CodeTheme.Print();
                default:
                    throw new McpToolException(McpErrorCodes.UnsupportedType,
                        $"不支持的代码主题：{theme}（支持 vs-light / vs-dark / print）");
            }
        }

        private static int Rgb(int r, int g, int b)
        {
            return unchecked((int)0xFF000000) | ((r & 0xFF) << 16) | ((g & 0xFF) << 8) | (b & 0xFF);
        }

        private static void ApplyCodeBorders(Range range, int borderColor)
        {
            var borderStyle = WdLineStyle.wdLineStyleSingle;
            foreach (var borderType in new[]
                     {
                         WdBorderType.wdBorderTop,
                         WdBorderType.wdBorderLeft,
                         WdBorderType.wdBorderBottom,
                         WdBorderType.wdBorderRight,
                     })
            {
                Border border = null;
                try
                {
                    border = range.Borders[borderType];
                    border.LineStyle = borderStyle;
                    border.Color = ArgbToWdColor(borderColor);
                    border.LineWidth = WdLineWidth.wdLineWidth050pt;
                }
                catch
                {
                    // 单条边框失败不影响代码块其余格式
                }
                finally
                {
                    TryRelease(border);
                }
            }
        }

        private static int ColorizeCodeParagraph(Document doc, Paragraph paragraph, string language, CodeTheme theme)
        {
            var text = TrimParagraphText(SafeRead(() => paragraph.Range.Text)) ?? string.Empty;
            if (text.Length == 0)
            {
                return 0;
            }

            var baseStart = SafeRead(() => paragraph.Range.Start);
            var keywords = GetCodeKeywords(language);
            var colored = 0;
            var i = 0;
            while (i < text.Length)
            {
                if (IsLineComment(text, i, language))
                {
                    ApplyCodeToken(doc, baseStart, i, text.Length, theme.Comment, false);
                    colored++;
                    break;
                }

                if (IsBlockCommentStart(text, i, language))
                {
                    var end = text.IndexOf("*/", i + 2, StringComparison.Ordinal);
                    end = end < 0 ? text.Length : end + 2;
                    ApplyCodeToken(doc, baseStart, i, end, theme.Comment, false);
                    colored++;
                    i = end;
                    continue;
                }

                var c = text[i];
                if (c == '"' || c == '\'')
                {
                    var end = FindStringEnd(text, i, c);
                    ApplyCodeToken(doc, baseStart, i, end, theme.String, false);
                    colored++;
                    i = end;
                    continue;
                }

                if (char.IsDigit(c))
                {
                    var end = i + 1;
                    while (end < text.Length && (char.IsLetterOrDigit(text[end]) || text[end] == '.' ||
                                                 text[end] == '_' || text[end] == 'x' || text[end] == 'X'))
                    {
                        end++;
                    }

                    ApplyCodeToken(doc, baseStart, i, end, theme.Number, false);
                    colored++;
                    i = end;
                    continue;
                }

                if (IsIdentifierStart(c))
                {
                    var end = i + 1;
                    while (end < text.Length && IsIdentifierPart(text[end]))
                    {
                        end++;
                    }

                    var word = text.Substring(i, end - i);
                    if (keywords.Contains(word))
                    {
                        ApplyCodeToken(doc, baseStart, i, end, theme.Keyword, theme.KeywordBold);
                        colored++;
                    }

                    i = end;
                    continue;
                }

                i++;
            }

            return colored;
        }

        private static void ApplyCodeToken(Document doc, int baseStart, int start, int end, int color, bool bold)
        {
            if (end <= start)
            {
                return;
            }

            object rangeStart = baseStart + start;
            object rangeEnd = baseStart + end;
            Range range = null;
            try
            {
                range = doc.Range(ref rangeStart, ref rangeEnd);
                ApplyFont(range, new SetTextStyleRequest
                {
                    ColorArgb = color,
                    Bold = bold,
                });
            }
            finally
            {
                TryRelease(range);
            }
        }

        private static bool IsLineComment(string text, int index, string language)
        {
            switch (language)
            {
                case "matlab":
                    return text[index] == '%';
                case "python":
                    return text[index] == '#';
                case "sql":
                    return text[index] == '-' && index + 1 < text.Length && text[index + 1] == '-';
                case "csharp":
                case "javascript":
                case "c":
                    return text[index] == '/' && index + 1 < text.Length && text[index + 1] == '/';
                default:
                    return false;
            }
        }

        private static bool IsBlockCommentStart(string text, int index, string language)
        {
            if ((language == "csharp" || language == "javascript" || language == "c" || language == "sql")
                && index + 1 < text.Length && text[index] == '/' && text[index + 1] == '*')
            {
                return true;
            }

            return false;
        }

        private static int FindStringEnd(string text, int start, char quote)
        {
            var i = start + 1;
            while (i < text.Length)
            {
                if (text[i] == '\\' && i + 1 < text.Length)
                {
                    i += 2;
                    continue;
                }

                if (text[i] == quote)
                {
                    if (i + 1 < text.Length && text[i + 1] == quote)
                    {
                        i += 2;
                        continue;
                    }

                    return i + 1;
                }

                i++;
            }

            return text.Length;
        }

        private static bool IsIdentifierStart(char c)
        {
            return char.IsLetter(c) || c == '_';
        }

        private static bool IsIdentifierPart(char c)
        {
            return char.IsLetterOrDigit(c) || c == '_';
        }

        private static HashSet<string> GetCodeKeywords(string language)
        {
            switch (language)
            {
                case "matlab":
                    return MatlabKeywords;
                case "python":
                    return PythonKeywords;
                case "csharp":
                    return CSharpKeywords;
                case "javascript":
                    return JavaScriptKeywords;
                case "sql":
                    return SqlKeywords;
                case "json":
                    return JsonKeywords;
                default:
                    return EmptyKeywords;
            }
        }

        private static readonly HashSet<string> EmptyKeywords = new HashSet<string>(StringComparer.Ordinal);
        private static readonly HashSet<string> MatlabKeywords = new HashSet<string>(StringComparer.Ordinal)
        {
            "function", "end", "if", "else", "elseif", "for", "while", "switch", "case", "otherwise",
            "try", "catch", "return", "break", "continue", "global", "persistent", "classdef",
            "properties", "methods", "events", "parfor", "spmd",
        };
        private static readonly HashSet<string> PythonKeywords = new HashSet<string>(StringComparer.Ordinal)
        {
            "def", "class", "if", "elif", "else", "for", "while", "try", "except", "finally", "with",
            "return", "yield", "import", "from", "as", "pass", "break", "continue", "lambda",
            "global", "nonlocal", "assert", "raise", "in", "is", "not", "and", "or", "None",
            "True", "False", "async", "await",
        };
        private static readonly HashSet<string> CSharpKeywords = new HashSet<string>(StringComparer.Ordinal)
        {
            "using", "namespace", "class", "struct", "interface", "enum", "public", "private",
            "protected", "internal", "static", "readonly", "const", "void", "int", "string",
            "double", "float", "bool", "var", "new", "return", "if", "else", "for", "foreach",
            "while", "switch", "case", "break", "continue", "try", "catch", "finally", "throw",
            "async", "await", "get", "set", "partial", "sealed", "override", "virtual", "abstract",
        };
        private static readonly HashSet<string> JavaScriptKeywords = new HashSet<string>(StringComparer.Ordinal)
        {
            "function", "var", "let", "const", "if", "else", "for", "while", "switch", "case",
            "break", "continue", "return", "new", "this", "class", "extends", "import", "export",
            "default", "try", "catch", "finally", "throw", "async", "await", "true", "false",
            "null", "undefined",
        };
        private static readonly HashSet<string> SqlKeywords = new HashSet<string>(StringComparer.OrdinalIgnoreCase)
        {
            "select", "from", "where", "insert", "into", "update", "delete", "create", "table",
            "alter", "drop", "join", "left", "right", "inner", "outer", "on", "group", "by",
            "order", "having", "as", "and", "or", "not", "null", "is", "in", "values", "set",
            "distinct", "limit",
        };
        private static readonly HashSet<string> JsonKeywords = new HashSet<string>(StringComparer.Ordinal)
        {
            "true", "false", "null",
        };
    }
}
