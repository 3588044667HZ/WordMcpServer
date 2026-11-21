using Newtonsoft.Json.Linq;
using WordMcpServer.Logging;
using WordMcpServer.Services;

namespace WordMcpServer.Mcp.Tools
{
    /// <summary>导出指定页为图片（用于版式自检）。</summary>
    public sealed class CapturePageImageTool : ToolBase
    {
        public CapturePageImageTool(IWordService service, IMcpLogger logger) : base(service, logger) { }

        public override string Name => "capture_page_image";

        public override string Description =>
            "把指定页的内容导出为 PNG/JPEG/EMF 图片（基于 Word Range.EnhMetaFileBits），用于在没有外部 PDF 渲染器时检查实际版式。注意：图像是页面内容范围，不包含完整纸张空白、页边距和页眉页脚背景。";

        public override JObject InputSchema => Schema(new JObject
        {
            ["page"] = Int("页码（1 基，默认 1）", 1),
            ["output_path"] = Str("输出图片完整路径（如 C:\\temp\\page1.png）"),
            ["format"] = Str("输出格式", "png", "jpg", "jpeg", "emf"),
            ["scale"] = Num("缩放倍数（0.1-4，默认 1）", 0.1, 4),
        }, "output_path");

        public override JObject Execute(JObject arguments)
        {
            var request = new CapturePageImageRequest
            {
                Page = ToolArgumentValidator.OptionalInt(arguments, "page", 1) ?? 1,
                OutputPath = ToolArgumentValidator.RequireString(arguments, "output_path"),
                Format = ToolArgumentValidator.OptionalString(arguments, "format") ?? "png",
                Scale = ToolArgumentValidator.OptionalDouble(arguments, "scale", 0.1, 4),
            };
            Logger.Debug($"执行 capture_page_image，page={request.Page}，output={request.OutputPath}");
            return JObject.FromObject(Service.CapturePageImage(request));
        }
    }
}
