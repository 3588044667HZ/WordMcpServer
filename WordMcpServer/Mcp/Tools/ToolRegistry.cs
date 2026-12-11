using System;
using System.Collections.Generic;
using System.Linq;
using Newtonsoft.Json.Linq;
using WordMcpServer.Logging;
using WordMcpServer.Services;

namespace WordMcpServer.Mcp.Tools
{
    /// <summary>
    /// 工具注册表：持有全部 MCP 工具实例，
    /// 供 tools/list（返回定义）与 tools/call（按名执行）使用。
    /// 在插件启动时一次性构造，运行期间不变（线程安全）。
    /// </summary>
    public sealed class ToolRegistry
    {
        /// <summary>只读工具集合（MCP annotations.readOnlyHint = true）。</summary>
        private static readonly HashSet<string> ReadOnlyTools = new HashSet<string>
        {
            "get_active_document_info",
            "list_documents",
            "get_document_text",
            "get_document_outline",
            "get_document_statistics",
            "list_styles",
            "get_table_data",
            "find_text",
            "get_bookmark_text",
            "get_header_footer",
            "list_comments",
            "get_page_setup",
            "get_paragraph",
            "get_document_properties",
            "list_notes",
            "get_note",
            "list_hyperlinks",
            "get_selection",
            "list_images",
            "list_revisions",
            "get_comment",
            "get_document_map",
            "get_paragraphs",
            "list_equations",
            "get_equation",
            "get_page_layout",
            "detect_blanks",
            "find_highlighted_text",
            "get_active_context",
            "preview_edits",
            "list_reference_targets",
            "tools_search",
            "tools_describe",
        };

        /// <summary>
        /// 工具分组表。新增工具必须在此登记，否则启动时抛出异常。
        /// 分组用于 mcp.config.json 的 EnabledToolGroups 过滤，不改变 tools/call 的可调用性。
        /// </summary>
        private static readonly Dictionary<string, string> ToolGroupMap =
            new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase)
            {
                { "get_active_document_info", "document" },
                { "list_documents", "document" },
                { "new_document", "document" },
                { "open_document", "document" },
                { "activate_document", "document" },
                { "close_document", "document" },
                { "save_document", "document" },
                { "backup_document", "document" },
                { "export_to_pdf", "document" },
                { "get_document_text", "document" },
                { "get_document_outline", "document" },
                { "get_document_statistics", "document" },
                { "update_fields", "document" },
                { "get_document_properties", "document" },
                { "set_document_properties", "document" },
                { "set_track_changes", "document" },
                { "accept_revisions", "document" },
                { "reject_revisions", "document" },

                { "add_paragraph", "paragraph" },
                { "add_heading", "paragraph" },
                { "set_paragraph_format", "paragraph" },
                { "set_text_style", "paragraph" },
                { "insert_page_break", "paragraph" },
                { "insert_section_break", "paragraph" },
                { "add_paragraph_runs", "paragraph" },
                { "set_list_format", "paragraph" },
                { "set_paragraph_shading", "paragraph" },
                { "get_paragraph", "paragraph" },
                { "delete_paragraph", "paragraph" },
                { "delete_text", "paragraph" },
                { "insert_text_at_cursor", "paragraph" },
                { "undo_last", "paragraph" },

                { "insert_table", "table" },
                { "get_table_data", "table" },
                { "update_table_data", "table" },
                { "insert_table_rows", "table" },
                { "delete_table_row", "table" },
                { "merge_table_cells", "table" },
                { "set_table_cell_style", "table" },
                { "set_table_layout", "table" },
                { "delete_table", "table" },
                { "insert_table_columns", "table" },
                { "delete_table_column", "table" },
                { "split_table_cell", "table" },
                { "set_row_height", "table" },
                { "set_table_style", "table" },
                { "set_table_borders", "table" },
                { "set_cell_padding", "table" },
                { "sort_table", "table" },
                { "convert_table_to_text", "table" },
                { "convert_text_to_table", "table" },

                { "find_replace_text", "search" },
                { "find_text", "search" },
                { "find_highlighted_text", "search" },
                { "list_reference_targets", "search" },
                { "insert_bookmark", "search" },
                { "get_bookmark_text", "search" },
                { "delete_bookmark", "search" },
                { "insert_hyperlink", "search" },
                { "list_hyperlinks", "search" },
                { "update_hyperlink", "search" },
                { "delete_hyperlinks", "search" },

                { "apply_style", "style" },
                { "list_styles", "style" },
                { "create_style", "style" },
                { "modify_style", "style" },
                { "delete_style", "style" },

                { "insert_image", "image" },
                { "list_images", "image" },
                { "update_image", "image" },
                { "delete_image", "image" },
                { "insert_figure", "image" },
                { "batch_resize_images", "image" },
                { "format_range", "formatting" },
                { "format_code_block", "formatting" },
                { "preview_edits", "formatting" },
                { "replace_range", "paragraph" },
                { "insert_xml", "paragraph" },
                { "anchor_paragraph", "paragraph" },
                { "insert_equation", "formula" },
                { "list_equations", "formula" },
                { "get_equation", "formula" },
                { "convert_equation", "formula" },
                { "get_document_map", "document" },
                { "tools_search", "discovery" },
                { "tools_describe", "discovery" },
                { "tools_call", "discovery" },
                { "get_paragraphs", "document" },
                { "apply_batch", "document" },

                { "insert_toc", "page" },
                { "update_toc", "page" },
                { "set_header_footer", "page" },
                { "get_header_footer", "page" },
                { "add_watermark", "page" },
                { "remove_watermark", "page" },
                { "get_page_layout", "page" },
                { "detect_blanks", "page" },
                { "compact_layout", "page" },
                { "get_page_setup", "page" },
                { "set_page_setup", "page" },
                { "set_page_numbers", "page" },
                { "insert_cover_page", "page" },
                { "capture_page_image", "page" },

                { "insert_comment", "comment" },
                { "list_comments", "comment" },
                { "delete_comment", "comment" },
                { "get_comment", "comment" },
                { "reply_comment", "comment" },
                { "resolve_comment", "comment" },

                { "insert_footnote", "note" },
                { "insert_endnote", "note" },
                { "list_notes", "note" },
                { "get_note", "note" },
                { "delete_note", "note" },
                { "set_note_options", "note" },

                { "insert_cross_reference", "academic" },
                { "insert_reference_link", "academic" },
                { "insert_caption", "academic" },
                { "insert_field", "academic" },

                { "get_selection", "selection" },
                { "get_active_context", "selection" },
                { "select_range", "selection" },
                { "goto_reference", "selection" },
                { "replace_selection", "selection" },
                { "goto_page", "selection" },
                { "move_paragraph", "selection" },
                { "move_range", "selection" },
                { "copy_range", "selection" },

                { "list_revisions", "review" },
                { "accept_revision", "review" },
                { "reject_revision", "review" },

                { "protect_document", "protection" },
                { "unprotect_document", "protection" },
                { "mark_as_final", "protection" },
            };

        /// <summary>
        /// 默认 core 组：覆盖打开/读取/编辑/图片/表格/查找/题注/撤销等高频场景。
        /// EnabledToolGroups 包含 core 时这些工具可见。
        /// </summary>
        private static readonly HashSet<string> CoreToolNames =
            new HashSet<string>(StringComparer.OrdinalIgnoreCase)
            {
                "get_active_document_info",
                "list_documents",
                "new_document",
                "open_document",
                "save_document",
                "backup_document",
                "export_to_pdf",
                "get_document_text",
                "get_document_outline",
                "add_paragraph",
                "add_heading",
                "add_paragraph_runs",
                "set_paragraph_format",
                "set_text_style",
                "get_paragraph",
                "delete_paragraph",
                "undo_last",
                "insert_table",
                "get_table_data",
                "update_table_data",
                "delete_table",
                "find_replace_text",
                "find_text",
                "insert_image",
                "list_images",
                "update_image",
                "insert_caption",
                "insert_cross_reference",
                "update_fields",
                "insert_comment",
                "insert_figure",
                "format_range",
                "replace_range",
                "insert_equation",
                "list_equations",
                "capture_page_image",
                "get_page_setup",
                "set_page_setup",
                "get_document_map",
                "get_paragraphs",
                "get_page_layout",
                "detect_blanks",
                "compact_layout",
                "move_range",
                "batch_resize_images",
                "anchor_paragraph",
                "find_highlighted_text",
                "get_active_context",
                "select_range",
                "preview_edits",
                "list_reference_targets",
                "insert_reference_link",
                "goto_reference",
                "apply_batch",
            };

        /// <summary>
        /// 渐进式披露默认集：只暴露高频工作流和 tools_search/describe/call；
        /// 其余工具通过 tools_call 按需调用。
        /// </summary>
        private static readonly HashSet<string> MinimalToolNames =
            new HashSet<string>(StringComparer.OrdinalIgnoreCase)
            {
                "get_active_document_info",
                "get_document_text",
                "get_document_outline",
                "add_paragraph",
                "set_paragraph_format",
                "format_range",
                "replace_range",
                "find_text",
                "find_replace_text",
                "insert_table",
                "insert_image",
                "get_active_context",
                "preview_edits",
                "select_range",
                "undo_last",
            };

        private readonly Dictionary<string, ITool> _tools;
        private readonly JArray _definitions;
        private readonly HashSet<string> _enabledGroups;

        public ToolRegistry(IWordService wordService, IMcpLogger logger, IEnumerable<string> enabledGroups = null)
        {
            _enabledGroups = NormalizeGroups(enabledGroups);
            var applyBatchTool = new ApplyBatchTool(wordService, logger);
            var toolsSearch = new ToolsSearchTool(wordService, logger);
            var toolsDescribe = new ToolsDescribeTool(wordService, logger);
            var toolsCall = new ToolsCallTool(wordService, logger);
            var tools = new ITool[]
            {
                // 文档（12）
                new GetActiveDocumentInfoTool(wordService, logger),
                new ListDocumentsTool(wordService, logger),
                new NewDocumentTool(wordService, logger),
                new OpenDocumentTool(wordService, logger),
                new ActivateDocumentTool(wordService, logger),
                new CloseDocumentTool(wordService, logger),
                new SaveDocumentTool(wordService, logger),
                new BackupDocumentTool(wordService, logger),
                new ExportPdfTool(wordService, logger),
                new GetDocumentTextTool(wordService, logger),
                new GetDocumentOutlineTool(wordService, logger),
                new GetDocumentStatisticsTool(wordService, logger),

                // 段落与文本（10 + 6）
                new AddParagraphTool(wordService, logger),
                new AddHeadingTool(wordService, logger),
                new SetParagraphFormatTool(wordService, logger),
                new SetTextStyleTool(wordService, logger),
                new InsertPageBreakTool(wordService, logger),
                new InsertSectionBreakTool(wordService, logger),
                new ApplyStyleTool(wordService, logger),
                new ListStylesTool(wordService, logger),
                new InsertTextAtCursorTool(wordService, logger),
                new UndoLastTool(wordService, logger),
                new GetParagraphTool(wordService, logger),
                new DeleteParagraphTool(wordService, logger),
                new DeleteTextTool(wordService, logger),
                new AddParagraphRunsTool(wordService, logger),
                new SetListFormatTool(wordService, logger),
                new SetParagraphShadingTool(wordService, logger),

                // 表格（8 + 6）
                new InsertTableTool(wordService, logger),
                new GetTableDataTool(wordService, logger),
                new UpdateTableDataTool(wordService, logger),
                new InsertTableRowsTool(wordService, logger),
                new DeleteTableRowTool(wordService, logger),
                new MergeTableCellsTool(wordService, logger),
                new SetTableCellStyleTool(wordService, logger),
                new SetTableLayoutTool(wordService, logger),
                new DeleteTableTool(wordService, logger),
                new InsertTableColumnsTool(wordService, logger),
                new DeleteTableColumnTool(wordService, logger),
                new SplitTableCellTool(wordService, logger),
                new SetRowHeightTool(wordService, logger),
                new SetTableStyleTool(wordService, logger),

                // 查找与链接（6）
                new FindReplaceTextTool(wordService, logger),
                new FindTextTool(wordService, logger),
                new InsertBookmarkTool(wordService, logger),
                new GetBookmarkTextTool(wordService, logger),
                new DeleteBookmarkTool(wordService, logger),
                new InsertHyperlinkTool(wordService, logger),

                // 插入与批注（8 + 3）
                new InsertImageTool(wordService, logger),
                new InsertTocTool(wordService, logger),
                new UpdateTocTool(wordService, logger),
                new SetHeaderFooterTool(wordService, logger),
                new GetHeaderFooterTool(wordService, logger),
                new InsertCommentTool(wordService, logger),
                new ListCommentsTool(wordService, logger),
                new DeleteCommentTool(wordService, logger),
                new AddWatermarkTool(wordService, logger),
                new RemoveWatermarkTool(wordService, logger),
                new InsertFootnoteTool(wordService, logger),

                // 论文增强：注释 / 超链接 / 交叉引用 / 题注 / 域（11）
                new InsertEndnoteTool(wordService, logger),
                new ListNotesTool(wordService, logger),
                new GetNoteTool(wordService, logger),
                new DeleteNoteTool(wordService, logger),
                new SetNoteOptionsTool(wordService, logger),
                new ListHyperlinksTool(wordService, logger),
                new UpdateHyperlinkTool(wordService, logger),
                new DeleteHyperlinkTool(wordService, logger),
                new InsertCrossReferenceTool(wordService, logger),
                new InsertCaptionTool(wordService, logger),
                new InsertFieldTool(wordService, logger),

                // 页面设置（2）
                new GetPageSetupTool(wordService, logger),
                new SetPageSetupTool(wordService, logger),

                // 域与文档属性（6）
                new UpdateFieldsTool(wordService, logger),
                new GetDocumentPropertiesTool(wordService, logger),
                new SetDocumentPropertiesTool(wordService, logger),
                new SetTrackChangesTool(wordService, logger),
                new AcceptRevisionsTool(wordService, logger),
                new RejectRevisionsTool(wordService, logger),

                // 样式管理（3）
                new CreateStyleTool(wordService, logger),
                new ModifyStyleTool(wordService, logger),
                new DeleteStyleTool(wordService, logger),

                // P0 增强：选区 / 移动 / 图片 / 页眉页脚 / 修订 / 批注 / 表格 / 保护 / 封面（24）
                new GetSelectionTool(wordService, logger),
                new ReplaceSelectionTool(wordService, logger),
                new GotoPageTool(wordService, logger),
                new MoveParagraphTool(wordService, logger),
                new CopyRangeTool(wordService, logger),
                new ListImagesTool(wordService, logger),
                new UpdateImageTool(wordService, logger),
                new DeleteImageTool(wordService, logger),
                new SetPageNumbersTool(wordService, logger),
                new ListRevisionsTool(wordService, logger),
                new AcceptRevisionTool(wordService, logger),
                new RejectRevisionTool(wordService, logger),
                new GetCommentTool(wordService, logger),
                new ReplyCommentTool(wordService, logger),
                new ResolveCommentTool(wordService, logger),
                new SetTableBordersTool(wordService, logger),
                new SetCellPaddingTool(wordService, logger),
                new SortTableTool(wordService, logger),
                new ConvertTableToTextTool(wordService, logger),
                new ConvertTextToTableTool(wordService, logger),
                new ProtectDocumentTool(wordService, logger),
                new UnprotectDocumentTool(wordService, logger),
                new MarkAsFinalTool(wordService, logger),
                new InsertCoverPageTool(wordService, logger),

                // 复合工具：图文题注 / 范围格式化 / 文档地图 / 批量读取 / 代码块
                new InsertFigureTool(wordService, logger),
                new FormatRangeTool(wordService, logger),
                new GetDocumentMapTool(wordService, logger),
                new GetParagraphsTool(wordService, logger),
                new FormatCodeBlockTool(wordService, logger),
                new ReplaceRangeTool(wordService, logger),
                new InsertXmlTool(wordService, logger),
                new InsertEquationTool(wordService, logger),
                new ListEquationsTool(wordService, logger),
                new GetEquationTool(wordService, logger),
                new ConvertEquationTool(wordService, logger),
                new CapturePageImageTool(wordService, logger),
                new GetPageLayoutTool(wordService, logger),
                new DetectBlanksTool(wordService, logger),
                new CompactLayoutTool(wordService, logger),
                new MoveRangeTool(wordService, logger),
                new BatchResizeImagesTool(wordService, logger),
                new AnchorParagraphTool(wordService, logger),
                new FindHighlightedTextTool(wordService, logger),
                new GetActiveContextTool(wordService, logger),
                new SelectRangeTool(wordService, logger),
                new PreviewEditsTool(wordService, logger),
                new ListReferenceTargetsTool(wordService, logger),
                new InsertReferenceLinkTool(wordService, logger),
                new GotoReferenceTool(wordService, logger),
                toolsSearch,
                toolsDescribe,
                toolsCall,
                applyBatchTool,
            };

            var missingGroups = tools
                .Where(t => !ToolGroupMap.ContainsKey(t.Name))
                .Select(t => t.Name)
                .ToList();
            if (missingGroups.Count > 0)
            {
                throw new InvalidOperationException(
                    "以下工具未在 ToolGroupMap 中登记分组：" + string.Join(", ", missingGroups));
            }

            _tools = tools.ToDictionary(t => t.Name, t => t);
            applyBatchTool.Registry = this;
            toolsSearch.Registry = this;
            toolsDescribe.Registry = this;
            toolsCall.Registry = this;
            _definitions = new JArray();
            foreach (var tool in tools)
            {
                var group = ToolGroupMap[tool.Name];
                if (!IsToolVisible(tool.Name, group))
                {
                    continue;
                }

                var definition = new JObject
                {
                    ["name"] = tool.Name,
                    ["description"] = tool.Description,
                    ["inputSchema"] = tool.InputSchema,
                };

                // MCP 规范：只读工具标注 readOnlyHint，便于客户端区分读写操作
                if (ReadOnlyTools.Contains(tool.Name))
                {
                    definition["annotations"] = new JObject { ["readOnlyHint"] = true };
                }

                _definitions.Add(definition);
            }
        }

        /// <summary>已注册工具总数（不受分组过滤影响）。</summary>
        public int Count => _tools.Count;

        /// <summary>tools/list 实际暴露的工具数（受 EnabledToolGroups 过滤）。</summary>
        public int VisibleCount => _definitions.Count;

        /// <summary>当前生效的分组（all / core / 具体分组名）。</summary>
        public IEnumerable<string> EnabledGroups => _enabledGroups;

        /// <summary>指定工具是否为只读（用于批量回滚判断）。</summary>
        public bool IsReadOnly(string name) => ReadOnlyTools.Contains(name);

        /// <summary>返回全部已注册工具（用于渐进式发现）。</summary>
        public IEnumerable<ITool> GetAllTools() => _tools.Values.OrderBy(t => t.Name, StringComparer.OrdinalIgnoreCase);

        /// <summary>返回工具分组。</summary>
        public string GetGroup(string name)
        {
            string group;
            return ToolGroupMap.TryGetValue(name, out group) ? group : "other";
        }

        /// <summary>按名称查找工具；未找到返回 null。</summary>
        public ITool Find(string name)
        {
            if (string.IsNullOrEmpty(name))
            {
                return null;
            }

            ITool tool;
            return _tools.TryGetValue(name, out tool) ? tool : null;
        }

        /// <summary>返回 MCP tools/list 所需的工具定义数组（深拷贝，防止外部修改内部缓存）。</summary>
        public JArray ToDefinitions()
        {
            var result = new JArray();
            foreach (var definition in _definitions)
            {
                result.Add(definition.DeepClone());
            }

            return result;
        }

        private bool IsToolVisible(string name, string group)
        {
            if (_enabledGroups.Contains("all") || _enabledGroups.Contains(group))
            {
                return true;
            }

            if (_enabledGroups.Contains("progressive") &&
                (MinimalToolNames.Contains(name) || string.Equals(group, "discovery", StringComparison.OrdinalIgnoreCase)))
            {
                return true;
            }

            return _enabledGroups.Contains("core") && CoreToolNames.Contains(name);
        }

        /// <summary>
        /// 归一化分组配置：空值回退到 all（兼容旧配置）；包含 all 时忽略其他分组；
        /// 分组名大小写不敏感。
        /// </summary>
        private static HashSet<string> NormalizeGroups(IEnumerable<string> groups)
        {
            var result = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            if (groups != null)
            {
                foreach (var raw in groups)
                {
                    var value = raw == null ? null : raw.Trim();
                    if (!string.IsNullOrEmpty(value))
                    {
                        result.Add(value);
                    }
                }
            }

            if (result.Count == 0 || result.Contains("all"))
            {
                result.Clear();
                result.Add("all");
            }

            return result;
        }
    }
}
