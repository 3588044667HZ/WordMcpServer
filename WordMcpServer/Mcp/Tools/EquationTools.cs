using Newtonsoft.Json.Linq;
using WordMcpServer.Logging;
using WordMcpServer.Services;

namespace WordMcpServer.Mcp.Tools
{
    /// <summary>插入 Word 公式（线性格式，OMath.BuildUp）。</summary>
    public sealed class InsertEquationTool : ToolBase
    {
        public InsertEquationTool(IWordService service, IMcpLogger logger) : base(service, logger) { }

        public override string Name => "insert_equation";

        public override string Description =>
            "插入 Word 原生公式：把线性格式（如 x^2 + y^2 = z^2、\\frac{a}{b}）写入新段落，通过 OMaths.Add + BuildUp 转成可编辑公式。display=true 单独成段并居中；display=false 为行内公式。";

        public override JObject InputSchema => Schema(new JObject
        {
            ["linear"] = Str("线性公式文本，如 x^2 + y^2 = z^2 或 \\frac{a}{b}"),
            ["after_paragraph"] = Int("插入到该段落之后（1 基，可选）；缺省追加到文档末尾", 1),
            ["display"] = Bool("是否单独成段/居中（默认 true）"),
            ["justification"] = Str("公式对齐", "center", "center-group", "left", "right", "inline"),
            ["build_up"] = Bool("是否调用 BuildUp（默认 true）"),
        }, "linear");

        public override JObject Execute(JObject arguments)
        {
            var request = new InsertEquationRequest
            {
                Linear = ToolArgumentValidator.RequireString(arguments, "linear"),
                AfterParagraph = ToolArgumentValidator.OptionalInt(arguments, "after_paragraph", 1),
                Display = ToolArgumentValidator.OptionalBool(arguments, "display"),
                Justification = ToolArgumentValidator.OptionalString(arguments, "justification"),
                BuildUp = ToolArgumentValidator.OptionalBool(arguments, "build_up"),
            };
            Logger.Debug($"执行 insert_equation，display={request.Display}");
            return JObject.FromObject(Service.InsertEquation(request));
        }
    }

    /// <summary>列出文档中的公式。</summary>
    public sealed class ListEquationsTool : ToolBase
    {
        public ListEquationsTool(IWordService service, IMcpLogger logger) : base(service, logger) { }

        public override string Name => "list_equations";

        public override string Description =>
            "列出文档中的 Word 原生公式（OMath）：索引、段落、display/inline、对齐、文本范围；可选返回 OMML（WordOpenXML）。";

        public override JObject InputSchema => Schema(new JObject
        {
            ["include_omml"] = Bool("是否返回每个公式的 OMML XML（默认 false）"),
        });

        public override JObject Execute(JObject arguments)
        {
            var includeOmml = ToolArgumentValidator.OptionalBool(arguments, "include_omml") ?? false;
            Logger.Debug($"执行 list_equations，includeOmml={includeOmml}");
            return JObject.FromObject(Service.ListEquations(includeOmml));
        }
    }

    /// <summary>读取单个公式。</summary>
    public sealed class GetEquationTool : ToolBase
    {
        public GetEquationTool(IWordService service, IMcpLogger logger) : base(service, logger) { }

        public override string Name => "get_equation";

        public override string Description => "读取指定公式的段落、类型、对齐、文本范围，可选返回 OMML XML。";

        public override JObject InputSchema => Schema(new JObject
        {
            ["index"] = Int("公式索引（1 基）", 1),
            ["include_omml"] = Bool("是否返回 OMML XML（默认 false）"),
        }, "index");

        public override JObject Execute(JObject arguments)
        {
            var index = ToolArgumentValidator.RequireInt(arguments, "index", 1);
            var includeOmml = ToolArgumentValidator.OptionalBool(arguments, "include_omml") ?? false;
            Logger.Debug($"执行 get_equation，index={index}");
            return JObject.FromObject(Service.GetEquation(index, includeOmml));
        }
    }

    /// <summary>转换公式形态。</summary>
    public sealed class ConvertEquationTool : ToolBase
    {
        public ConvertEquationTool(IWordService service, IMcpLogger logger) : base(service, logger) { }

        public override string Name => "convert_equation";

        public override string Description =>
            "转换公式形态：linear（线性化）、literal（字面文本）、math（数学文本）或 normal（普通文本，去除公式对象）。";

        public override JObject InputSchema => Schema(new JObject
        {
            ["index"] = Int("公式索引（1 基）", 1),
            ["mode"] = Str("转换模式", "linear", "literal", "math", "normal"),
        }, "index", "mode");

        public override JObject Execute(JObject arguments)
        {
            var index = ToolArgumentValidator.RequireInt(arguments, "index", 1);
            var mode = ToolArgumentValidator.RequireString(arguments, "mode");
            Logger.Debug($"执行 convert_equation，index={index}，mode={mode}");
            return JObject.FromObject(Service.ConvertEquation(index, mode));
        }
    }
}
