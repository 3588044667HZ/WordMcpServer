using System;
using System.Collections.Generic;
using Newtonsoft.Json.Linq;
using WordMcpServer.Logging;
using WordMcpServer.Services;

namespace WordMcpServer.Mcp.Tools
{
    /// <summary>读取页面布局：每页/每段的页码、纵向位置、可用高度和空白页标记。</summary>
    public sealed class GetPageLayoutTool : ToolBase
    {
        public GetPageLayoutTool(IWordService service, IMcpLogger logger) : base(service, logger) { }

        public override string Name => "get_page_layout";

        public override string Description =>
            "读取页面布局：返回每页的页号、节、页面尺寸、正文上下边界、首末内容位置、剩余高度、空白页/低填充标记，以及每段所在页和纵向坐标。适合判断大段空白、图片是否跨页、移动内容块前定位。";

        public override JObject InputSchema => Schema(new JObject
        {
            ["page"] = Int("只看指定页（1 基）", 1),
            ["start_paragraph"] = Int("起始段落（1 基，默认 1）", 1),
            ["end_paragraph"] = Int("结束段落（1 基，含，默认最后一段）", 1),
            ["include_pages"] = Bool("是否返回 pages（默认 true）"),
            ["include_paragraphs"] = Bool("是否返回 paragraphs（默认 true）"),
            ["blank_threshold"] = Num("底部空白判定阈值（磅，默认 150）", 0),
            ["max_paragraphs"] = Int("最多扫描段落数（默认 2000，最大 20000）", 1, 20000),
            ["max_text_chars"] = Int("每段文本预览最大字符数（默认 80，0 表示不返回）", 0, 2000),
        });

        public override JObject Execute(JObject arguments)
        {
            var request = new PageLayoutRequest
            {
                Page = ToolArgumentValidator.OptionalInt(arguments, "page", 1),
                StartParagraph = ToolArgumentValidator.OptionalInt(arguments, "start_paragraph", 1),
                EndParagraph = ToolArgumentValidator.OptionalInt(arguments, "end_paragraph", 1),
                IncludePages = ToolArgumentValidator.OptionalBool(arguments, "include_pages"),
                IncludeParagraphs = ToolArgumentValidator.OptionalBool(arguments, "include_paragraphs"),
                BlankThreshold = ToolArgumentValidator.OptionalDouble(arguments, "blank_threshold", 0),
                MaxParagraphs = ToolArgumentValidator.OptionalInt(arguments, "max_paragraphs", 1, 20000),
                MaxTextChars = ToolArgumentValidator.OptionalInt(arguments, "max_text_chars", 0, 2000),
            };
            Logger.Debug($"执行 get_page_layout，page={request.Page}");
            return JObject.FromObject(Service.GetPageLayout(request));
        }
    }

    /// <summary>检测空白页/低填充页。</summary>
    public sealed class DetectBlanksTool : ToolBase
    {
        public DetectBlanksTool(IWordService service, IMcpLogger logger) : base(service, logger) { }

        public override string Name => "detect_blanks";

        public override string Description =>
            "检测文档中的空白页和底部大段空白页，返回页号、剩余高度、图片数，并给出缩图/移块/删分页建议。只读，不修改文档。";

        public override JObject InputSchema => Schema(new JObject
        {
            ["threshold"] = Num("底部空白阈值（磅，默认 150）", 0),
            ["include_low_fill"] = Bool("是否返回低填充页（默认 true）"),
            ["page"] = Int("只检测指定页（1 基）", 1),
        });

        public override JObject Execute(JObject arguments)
        {
            var request = new DetectBlanksRequest
            {
                Threshold = ToolArgumentValidator.OptionalDouble(arguments, "threshold", 0),
                IncludeLowFill = ToolArgumentValidator.OptionalBool(arguments, "include_low_fill"),
                Page = ToolArgumentValidator.OptionalInt(arguments, "page", 1),
            };
            Logger.Debug("执行 detect_blanks");
            return JObject.FromObject(Service.DetectBlanks(request));
        }
    }

    /// <summary>紧凑排版：分析并可选执行删分页/删空段。</summary>
    public sealed class CompactLayoutTool : ToolBase
    {
        public CompactLayoutTool(IWordService service, IMcpLogger logger) : base(service, logger) { }

        public override string Name => "compact_layout";

        public override string Description =>
            "分析空白页并生成紧凑排版动作（删除手动分页符、清除段前分页、可选删除空白页空段）。默认 dry_run（apply=false）；确认后传 apply=true 执行。缩图/移动图题块请配合 batch_resize_images / move_range。";

        public override JObject InputSchema => Schema(new JObject
        {
            ["threshold"] = Num("底部空白阈值（磅，默认 150）", 0),
            ["apply"] = Bool("是否执行动作（默认 false，只生成计划）"),
            ["remove_page_breaks"] = Bool("删除空白页相关的手动分页符/段前分页（默认 true）"),
            ["remove_empty_paragraphs"] = Bool("删除空白页上的空段落（默认 false）"),
            ["max_actions"] = Int("最多执行动作数（默认 20，最大 100）", 1, 100),
        });

        public override JObject Execute(JObject arguments)
        {
            var request = new CompactLayoutRequest
            {
                Threshold = ToolArgumentValidator.OptionalDouble(arguments, "threshold", 0),
                Apply = ToolArgumentValidator.OptionalBool(arguments, "apply"),
                RemovePageBreaks = ToolArgumentValidator.OptionalBool(arguments, "remove_page_breaks"),
                RemoveEmptyParagraphs = ToolArgumentValidator.OptionalBool(arguments, "remove_empty_paragraphs"),
                MaxActions = ToolArgumentValidator.OptionalInt(arguments, "max_actions", 1, 100),
            };
            Logger.Debug($"执行 compact_layout，apply={request.Apply}");
            return JObject.FromObject(Service.CompactLayout(request));
        }
    }

    /// <summary>移动段落/书签范围，保留图片、公式和格式。</summary>
    public sealed class MoveRangeTool : ToolBase
    {
        public MoveRangeTool(IWordService service, IMcpLogger logger) : base(service, logger) { }

        public override string Name => "move_range";

        public override string Description =>
            "移动一段连续段落或书签范围到目标段落/书签的前后或文档末尾。使用 Word FormattedText 复制 + 删除源范围，保留内嵌图片、OLE/MathType 公式、文本格式和段落格式。适合把“图+题注”整块移到下一页或与题目合并。";

        public override JObject InputSchema => Schema(new JObject
        {
            ["source_start_paragraph"] = Int("源起始段落（1 基）", 1),
            ["source_end_paragraph"] = Int("源结束段落（1 基，含；缺省=start）", 1),
            ["source_bookmark"] = Str("源书签；与 source_start_paragraph 二选一"),
            ["target_paragraph"] = Int("目标段落（1 基）", 1),
            ["target_bookmark"] = Str("目标书签；与 target_paragraph 二选一"),
            ["position"] = Str("插入到目标位置", "before", "after", "end"),
        });

        public override JObject Execute(JObject arguments)
        {
            var request = new MoveRangeRequest
            {
                SourceStartParagraph = ToolArgumentValidator.OptionalInt(arguments, "source_start_paragraph", 1),
                SourceEndParagraph = ToolArgumentValidator.OptionalInt(arguments, "source_end_paragraph", 1),
                SourceBookmark = ToolArgumentValidator.OptionalString(arguments, "source_bookmark"),
                TargetParagraph = ToolArgumentValidator.OptionalInt(arguments, "target_paragraph", 1),
                TargetBookmark = ToolArgumentValidator.OptionalString(arguments, "target_bookmark"),
                Position = ToolArgumentValidator.OptionalString(arguments, "position") ?? "before",
            };
            Logger.Debug($"执行 move_range，source={request.SourceStartParagraph}，target={request.TargetParagraph}");
            return JObject.FromObject(Service.MoveRange(request));
        }
    }

    /// <summary>批量缩放图片（按页/段落/索引筛选，可锁定纵横比并适配页面）。</summary>
    public sealed class BatchResizeImagesTool : ToolBase
    {
        public BatchResizeImagesTool(IWordService service, IMcpLogger logger) : base(service, logger) { }

        public override string Name => "batch_resize_images";

        public override string Description =>
            "批量缩放内嵌/浮动图片：按索引、页码或段落范围筛选；支持 width/height、max_width/max_height、scale_percent，锁定纵横比，fit_to_page=true 时按页面可用宽度和图片下方剩余高度自动适配。dry_run=true 可先预演。";

        public override JObject InputSchema => Schema(new JObject
        {
            ["kind"] = Str("图片类型", "inline", "floating", "all"),
            ["indexes"] = IntArray("图片索引列表（1 基）"),
            ["pages"] = IntArray("页码列表（1 基）"),
            ["start_paragraph"] = Int("起始段落（1 基）", 1),
            ["end_paragraph"] = Int("结束段落（1 基，含）", 1),
            ["width"] = Num("目标宽度（磅）", 1),
            ["height"] = Num("目标高度（磅）", 1),
            ["max_width"] = Num("最大宽度（磅）", 1),
            ["max_height"] = Num("最大高度（磅）", 1),
            ["scale_percent"] = Num("缩放百分比（如 50 表示 50%）", 1, 1000),
            ["lock_aspect_ratio"] = Bool("锁定纵横比（默认 true）"),
            ["fit_to_page"] = Bool("按页面可用宽度/图片下方剩余高度适配（默认 false）"),
            ["allow_enlarge"] = Bool("允许放大（仅 max_* 约束时生效，默认 false）"),
            ["reserve_height"] = Num("页面底部预留高度（磅，默认 0）", 0),
            ["dry_run"] = Bool("只预演不修改（默认 false）"),
        });

        public override JObject Execute(JObject arguments)
        {
            var request = new BatchResizeImagesRequest
            {
                Kind = ToolArgumentValidator.OptionalString(arguments, "kind") ?? "inline",
                Indexes = OptionalIntArray(arguments, "indexes"),
                Pages = OptionalIntArray(arguments, "pages"),
                StartParagraph = ToolArgumentValidator.OptionalInt(arguments, "start_paragraph", 1),
                EndParagraph = ToolArgumentValidator.OptionalInt(arguments, "end_paragraph", 1),
                Width = ToolArgumentValidator.OptionalDouble(arguments, "width", 1),
                Height = ToolArgumentValidator.OptionalDouble(arguments, "height", 1),
                MaxWidth = ToolArgumentValidator.OptionalDouble(arguments, "max_width", 1),
                MaxHeight = ToolArgumentValidator.OptionalDouble(arguments, "max_height", 1),
                ScalePercent = ToolArgumentValidator.OptionalDouble(arguments, "scale_percent", 1, 1000),
                LockAspectRatio = ToolArgumentValidator.OptionalBool(arguments, "lock_aspect_ratio"),
                FitToPage = ToolArgumentValidator.OptionalBool(arguments, "fit_to_page"),
                AllowEnlarge = ToolArgumentValidator.OptionalBool(arguments, "allow_enlarge"),
                ReserveHeight = ToolArgumentValidator.OptionalDouble(arguments, "reserve_height", 0),
                DryRun = ToolArgumentValidator.OptionalBool(arguments, "dry_run"),
            };
            Logger.Debug($"执行 batch_resize_images，kind={request.Kind}，dryRun={request.DryRun}");
            return JObject.FromObject(Service.BatchResizeImages(request));
        }

        private static List<int> OptionalIntArray(JObject arguments, string name)
        {
            var token = arguments[name];
            if (token == null || token.Type == JTokenType.Null)
            {
                return null;
            }

            if (token.Type != JTokenType.Array)
            {
                throw new McpToolException(McpErrorCodes.InvalidParams, $"{name} 必须是整数数组");
            }

            var result = new List<int>();
            foreach (var item in (JArray)token)
            {
                if (item.Type != JTokenType.Integer && item.Type != JTokenType.Float)
                {
                    throw new McpToolException(McpErrorCodes.InvalidParams, $"{name} 的每个元素必须是整数");
                }

                var value = item.Value<double>();
                if (Math.Abs(value - Math.Round(value)) > 0.0001 || value < 1)
                {
                    throw new McpToolException(McpErrorCodes.InvalidParams, $"{name} 的每个元素必须是 >=1 的整数");
                }

                result.Add((int)Math.Round(value));
            }

            return result;
        }
    }

    /// <summary>为段落创建稳定书签锚点。</summary>
    public sealed class AnchorParagraphTool : ToolBase
    {
        public AnchorParagraphTool(IWordService service, IMcpLogger logger) : base(service, logger) { }

        public override string Name => "anchor_paragraph";

        public override string Description =>
            "给指定段落创建稳定书签（默认名 mcp_p{段落索引}），后续 format_range/replace_range/move_range 等工具可用 bookmark 参数定位，避免段落索引随插入/删除漂移。";

        public override JObject InputSchema => Schema(new JObject
        {
            ["paragraph_index"] = Int("段落索引（1 基）", 1),
            ["name"] = Str("书签名称（可选，自动净化为字母/数字/下划线）"),
            ["replace_existing"] = Bool("书签已存在时是否覆盖（默认 true）"),
        }, "paragraph_index");

        public override JObject Execute(JObject arguments)
        {
            var request = new AnchorParagraphRequest
            {
                ParagraphIndex = ToolArgumentValidator.RequireInt(arguments, "paragraph_index", 1),
                Name = ToolArgumentValidator.OptionalString(arguments, "name"),
                ReplaceExisting = ToolArgumentValidator.OptionalBool(arguments, "replace_existing"),
            };
            Logger.Debug($"执行 anchor_paragraph，paragraphIndex={request.ParagraphIndex}");
            return JObject.FromObject(Service.AnchorParagraph(request));
        }
    }
}
