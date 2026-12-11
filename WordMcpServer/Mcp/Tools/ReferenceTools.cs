using Newtonsoft.Json.Linq;
using WordMcpServer.Logging;
using WordMcpServer.Services;

namespace WordMcpServer.Mcp.Tools
{
    /// <summary>列出可跳转的引用目标。</summary>
    public sealed class ListReferenceTargetsTool : ToolBase
    {
        public ListReferenceTargetsTool(IWordService service, IMcpLogger logger) : base(service, logger) { }

        public override string Name => "list_reference_targets";

        public override string Description =>
            "列出可跳转引用目标：书签、标题、题注（含段落索引、页码、标题级别）。返回的 targets 可直接交给 insert_reference_link 或 goto_reference。默认过滤 Word 内部隐藏书签。";

        public override JObject InputSchema => Schema(new JObject
        {
            ["include_bookmarks"] = Bool("是否包含书签（默认 true）"),
            ["include_headings"] = Bool("是否包含标题（默认 true）"),
            ["include_captions"] = Bool("是否包含题注（默认 true）"),
            ["include_hidden"] = Bool("是否包含 _Toc/_Ref 等隐藏书签（默认 false）"),
            ["max_items"] = Int("最多返回目标数（默认 200，最大 1000）", 1, 1000),
            ["max_text_chars"] = Int("目标文本最大字符数（默认 100）", 0, 1000),
        });

        public override JObject Execute(JObject arguments)
        {
            var request = new ListReferenceTargetsRequest
            {
                IncludeBookmarks = ToolArgumentValidator.OptionalBool(arguments, "include_bookmarks"),
                IncludeHeadings = ToolArgumentValidator.OptionalBool(arguments, "include_headings"),
                IncludeCaptions = ToolArgumentValidator.OptionalBool(arguments, "include_captions"),
                IncludeHidden = ToolArgumentValidator.OptionalBool(arguments, "include_hidden"),
                MaxItems = ToolArgumentValidator.OptionalInt(arguments, "max_items", 1, 1000),
                MaxTextChars = ToolArgumentValidator.OptionalInt(arguments, "max_text_chars", 0, 1000),
            };
            Logger.Debug("执行 list_reference_targets");
            return JObject.FromObject(Service.ListReferenceTargets(request));
        }
    }

    /// <summary>插入可跳转引用链接。</summary>
    public sealed class InsertReferenceLinkTool : ToolBase
    {
        public InsertReferenceLinkTool(IWordService service, IMcpLogger logger) : base(service, logger) { }

        public override string Name => "insert_reference_link";

        public override string Description =>
            "插入可点击跳转的引用：目标可以是书签、段落、标题文字或题注文字；非书签目标会自动创建 mcp_ref_* 书签。link_kind=hyperlink 插入内部超链接，ref/ref-field 插入 REF \\h 可跳转域。可指定显示文字、插入段落和段内位置。";

        public override JObject InputSchema => Schema(new JObject
        {
            ["target_type"] = Str("目标类型", "bookmark", "paragraph", "heading", "caption"),
            ["target"] = Str("书签名、标题/题注文字；paragraph 类型可填段落号"),
            ["target_paragraph"] = Int("目标段落索引（1 基；优先于按文字查找）", 1),
            ["bookmark_name"] = Str("为段落/标题/题注自动创建的书签名称（可选）"),
            ["display_text"] = Str("链接显示文字（可选，默认使用目标文本）"),
            ["link_kind"] = Str("链接方式", "hyperlink", "ref", "ref-field"),
            ["paragraph_index"] = Int("插入到该段落（1 基；缺省追加新段落）", 1),
            ["position"] = Str("插入位置（默认 end）", "start", "end"),
        });

        public override JObject Execute(JObject arguments)
        {
            var request = new InsertReferenceLinkRequest
            {
                TargetType = ToolArgumentValidator.OptionalString(arguments, "target_type") ?? "bookmark",
                Target = ToolArgumentValidator.OptionalString(arguments, "target"),
                TargetParagraph = ToolArgumentValidator.OptionalInt(arguments, "target_paragraph", 1),
                BookmarkName = ToolArgumentValidator.OptionalString(arguments, "bookmark_name"),
                DisplayText = ToolArgumentValidator.OptionalString(arguments, "display_text"),
                LinkKind = ToolArgumentValidator.OptionalString(arguments, "link_kind") ?? "hyperlink",
                ParagraphIndex = ToolArgumentValidator.OptionalInt(arguments, "paragraph_index", 1),
                Position = ToolArgumentValidator.OptionalString(arguments, "position") ?? "end",
            };
            Logger.Debug($"执行 insert_reference_link，targetType={request.TargetType}，target={request.Target}");
            return JObject.FromObject(Service.InsertReferenceLink(request));
        }
    }

    /// <summary>跳转到书签/标题/题注/段落。</summary>
    public sealed class GotoReferenceTool : ToolBase
    {
        public GotoReferenceTool(IWordService service, IMcpLogger logger) : base(service, logger) { }

        public override string Name => "goto_reference";

        public override string Description =>
            "跳转到书签名、段落、标题文字或题注文字，选中并滚动到 Word 可见位置。适合验证可跳转引用是否指向正确位置。";

        public override JObject InputSchema => Schema(new JObject
        {
            ["bookmark"] = Str("书签名称（与 target_type/target 二选一）"),
            ["target_type"] = Str("目标类型", "bookmark", "paragraph", "heading", "caption"),
            ["target"] = Str("标题/题注文字；paragraph 类型可填段落号"),
            ["paragraph_index"] = Int("目标段落索引（1 基，可选）", 1),
            ["scroll"] = Bool("是否滚动到目标（默认 true）"),
        });

        public override JObject Execute(JObject arguments)
        {
            var request = new GotoReferenceRequest
            {
                Bookmark = ToolArgumentValidator.OptionalString(arguments, "bookmark"),
                TargetType = ToolArgumentValidator.OptionalString(arguments, "target_type"),
                Target = ToolArgumentValidator.OptionalString(arguments, "target"),
                ParagraphIndex = ToolArgumentValidator.OptionalInt(arguments, "paragraph_index", 1),
                Scroll = ToolArgumentValidator.OptionalBool(arguments, "scroll"),
            };
            Logger.Debug($"执行 goto_reference，bookmark={request.Bookmark}，target={request.Target}");
            return JObject.FromObject(Service.GotoReference(request));
        }
    }
}
