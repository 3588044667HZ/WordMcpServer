using System;
using System.Collections.Generic;
using System.Linq;
using Newtonsoft.Json.Linq;
using WordMcpServer.Logging;
using WordMcpServer.Services;

namespace WordMcpServer.Mcp.Tools
{
    /// <summary>渐进式披露：搜索已注册工具。</summary>
    public sealed class ToolsSearchTool : ToolBase
    {
        public ToolsSearchTool(IWordService service, IMcpLogger logger) : base(service, logger) { }

        /// <summary>由 ToolRegistry 在构造后注入。</summary>
        public ToolRegistry Registry { get; set; }

        public override string Name => "tools_search";

        public override string Description =>
            "渐进式工具发现：按关键词、分组或只读属性搜索全部已注册工具，默认只返回名称/分组/短描述。找到目标后用 tools_describe 查看参数，再用 tools_call 执行，避免一次加载全部工具 schema。";

        public override JObject InputSchema => Schema(new JObject
        {
            ["query"] = Str("关键词，匹配工具名、描述和分组（可空）"),
            ["group"] = Str("只搜索指定分组，如 paragraph / table / page / academic / discovery"),
            ["read_only"] = Bool("只返回只读工具"),
            ["limit"] = Int("最多返回数量（默认 20，最大 100）", 1, 100),
            ["include_schema"] = Bool("是否同时返回 inputSchema（默认 false）"),
        });

        public override JObject Execute(JObject arguments)
        {
            if (Registry == null)
            {
                throw new McpToolException(McpErrorCodes.InternalError, "工具发现未注入注册表");
            }

            var query = ToolArgumentValidator.OptionalString(arguments, "query");
            var groupFilter = ToolArgumentValidator.OptionalString(arguments, "group");
            var readOnlyFilter = ToolArgumentValidator.OptionalBool(arguments, "read_only");
            var limit = ToolArgumentValidator.OptionalInt(arguments, "limit", 1, 100) ?? 20;
            var includeSchema = ToolArgumentValidator.OptionalBool(arguments, "include_schema") ?? false;
            var normalized = (query ?? string.Empty).Trim().ToLowerInvariant();

            var matches = new List<Tuple<int, ITool, string>>();
            foreach (var tool in Registry.GetAllTools())
            {
                var group = Registry.GetGroup(tool.Name);
                if (!string.IsNullOrWhiteSpace(groupFilter) &&
                    !string.Equals(group, groupFilter.Trim(), StringComparison.OrdinalIgnoreCase))
                {
                    continue;
                }

                if (readOnlyFilter.HasValue && Registry.IsReadOnly(tool.Name) != readOnlyFilter.Value)
                {
                    continue;
                }

                var score = 0;
                var name = tool.Name.ToLowerInvariant();
                var description = (tool.Description ?? string.Empty).ToLowerInvariant();
                if (normalized.Length > 0)
                {
                    if (name == normalized) score = 100;
                    else if (name.StartsWith(normalized, StringComparison.Ordinal)) score = 80;
                    else if (name.Contains(normalized)) score = 60;
                    else if (group.IndexOf(normalized, StringComparison.OrdinalIgnoreCase) >= 0) score = 40;
                    else if (description.Contains(normalized)) score = 20;
                    else continue;
                }

                matches.Add(Tuple.Create(score, tool, group));
            }

            var ordered = matches
                .OrderByDescending(m => m.Item1)
                .ThenBy(m => m.Item2.Name, StringComparer.OrdinalIgnoreCase)
                .Take(limit)
                .ToList();

            var result = new JArray();
            foreach (var item in ordered)
            {
                var obj = new JObject
                {
                    ["name"] = item.Item2.Name,
                    ["group"] = item.Item3,
                    ["read_only"] = Registry.IsReadOnly(item.Item2.Name),
                    ["description"] = item.Item2.Description,
                };
                if (includeSchema)
                {
                    obj["inputSchema"] = item.Item2.InputSchema;
                }

                result.Add(obj);
            }

            return new JObject
            {
                ["total"] = matches.Count,
                ["returned"] = result.Count,
                ["tools"] = result,
                ["hint"] = result.Count == 0
                    ? "没有匹配工具；可换关键词或先不传 group。"
                    : "下一步：tools_describe(name) 看参数，tools_call(name, arguments) 执行。",
            };
        }
    }

    /// <summary>渐进式披露：读取单个工具完整定义。</summary>
    public sealed class ToolsDescribeTool : ToolBase
    {
        public ToolsDescribeTool(IWordService service, IMcpLogger logger) : base(service, logger) { }

        public ToolRegistry Registry { get; set; }

        public override string Name => "tools_describe";

        public override string Description =>
            "渐进式披露：读取指定工具的完整描述和 inputSchema。先用 tools_search 找到名称，再用本工具查看参数。";

        public override JObject InputSchema => Schema(new JObject
        {
            ["name"] = Str("工具名称，例如 get_page_layout"),
        }, "name");

        public override JObject Execute(JObject arguments)
        {
            if (Registry == null)
            {
                throw new McpToolException(McpErrorCodes.InternalError, "工具发现未注入注册表");
            }

            var name = ToolArgumentValidator.RequireString(arguments, "name");
            var tool = Registry.Find(name);
            if (tool == null)
            {
                throw new McpToolException(McpErrorCodes.InvalidParams, $"未知工具：{name}");
            }

            return new JObject
            {
                ["name"] = tool.Name,
                ["group"] = Registry.GetGroup(tool.Name),
                ["read_only"] = Registry.IsReadOnly(tool.Name),
                ["description"] = tool.Description,
                ["inputSchema"] = tool.InputSchema,
            };
        }
    }

    /// <summary>渐进式披露：按名称执行任意已注册工具。</summary>
    public sealed class ToolsCallTool : ToolBase
    {
        public ToolsCallTool(IWordService service, IMcpLogger logger) : base(service, logger) { }

        public ToolRegistry Registry { get; set; }

        public override string Name => "tools_call";

        public override string Description =>
            "渐进式披露执行器：按名称调用任意已注册工具（包括未出现在 tools/list 中的工具），arguments 与直接调用该工具相同。先用 tools_search/tools_describe 发现参数。";

        public override JObject InputSchema => Schema(new JObject
        {
            ["name"] = Str("已注册工具名称"),
            ["arguments"] = new JObject
            {
                ["type"] = "object",
                ["description"] = "目标工具参数对象（与直接调用相同）",
                ["additionalProperties"] = true,
            },
        }, "name");

        public override JObject Execute(JObject arguments)
        {
            if (Registry == null)
            {
                throw new McpToolException(McpErrorCodes.InternalError, "工具发现未注入注册表");
            }

            var name = ToolArgumentValidator.RequireString(arguments, "name");
            if (string.Equals(name, Name, StringComparison.OrdinalIgnoreCase))
            {
                throw new McpToolException(McpErrorCodes.InvalidParams, "tools_call 不能递归调用自身");
            }

            var tool = Registry.Find(name);
            if (tool == null)
            {
                throw new McpToolException(McpErrorCodes.InvalidParams, $"未知工具：{name}");
            }

            var targetArgs = arguments["arguments"] as JObject ?? new JObject();
            Logger.Debug($"执行 tools_call，name={name}");
            return tool.Execute(targetArgs);
        }
    }
}
