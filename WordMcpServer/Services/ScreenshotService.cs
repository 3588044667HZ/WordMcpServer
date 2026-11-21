using System;
using System.Drawing;
using System.Drawing.Imaging;
using System.IO;
using Microsoft.Office.Interop.Word;
using Newtonsoft.Json;
using WordMcpServer.Mcp;
using WordMcpServer.Mcp.Tools;

namespace WordMcpServer.Services
{
    /// <summary>capture_page_image 请求。</summary>
    public sealed class CapturePageImageRequest
    {
        [JsonProperty("page")] public int Page { get; set; } = 1;
        [JsonProperty("output_path")] public string OutputPath { get; set; }
        [JsonProperty("format")] public string Format { get; set; } = "png";

        /// <summary>输出缩放（0.1-4，默认 1）。</summary>
        [JsonProperty("scale")] public double? Scale { get; set; }
    }

    /// <summary>capture_page_image 结果。</summary>
    public sealed class CapturePageImageResult
    {
        [JsonProperty("output_path")] public string OutputPath { get; set; }
        [JsonProperty("page")] public int Page { get; set; }
        [JsonProperty("width")] public int Width { get; set; }
        [JsonProperty("height")] public int Height { get; set; }
        [JsonProperty("size_bytes")] public long SizeBytes { get; set; }
        [JsonProperty("format")] public string Format { get; set; }
    }

    public partial interface IWordService
    {
        CapturePageImageResult CapturePageImage(CapturePageImageRequest request);
    }

    public sealed partial class WordService
    {
        public CapturePageImageResult CapturePageImage(CapturePageImageRequest request)
        {
            return Run("页面截图", () =>
            {
                var doc = GetActiveDocumentOrThrow();
                if (request == null || string.IsNullOrWhiteSpace(request.OutputPath))
                {
                    throw new McpToolException(McpErrorCodes.InvalidParams, "缺少必填参数：output_path");
                }

                object statisticMissing = Type.Missing;
                int pageCount;
                try
                {
                    pageCount = doc.ComputeStatistics(WdStatistic.wdStatisticPages, ref statisticMissing);
                }
                catch
                {
                    pageCount = 0;
                }
                if (request.Page < 1 || request.Page > pageCount)
                {
                    throw new McpToolException(McpErrorCodes.InvalidParams,
                        $"页码 {request.Page} 超出范围（当前共 {pageCount} 页）");
                }

                var outputPath = Path.GetFullPath(request.OutputPath);
                var directory = Path.GetDirectoryName(outputPath);
                if (!string.IsNullOrEmpty(directory) && !Directory.Exists(directory))
                {
                    throw new McpToolException(McpErrorCodes.FileNotFound, $"目录不存在：{directory}");
                }

                var format = (request.Format ?? "png").Trim().ToLowerInvariant();
                if (format != "png" && format != "jpg" && format != "jpeg" && format != "emf")
                {
                    throw new McpToolException(McpErrorCodes.UnsupportedType,
                        $"不支持的图片格式：{request.Format}（支持 png / jpg / jpeg / emf）");
                }

                object what = WdGoToItem.wdGoToPage;
                object which = WdGoToDirection.wdGoToAbsolute;
                object count = request.Page;
                object missing = Type.Missing;
                _app.Selection.GoTo(ref what, ref which, ref count, ref missing);

                Bookmark pageBookmark = null;
                Range pageRange = null;
                try
                {
                    if (!_app.Selection.Bookmarks.Exists("\\Page"))
                    {
                        throw new McpToolException(McpErrorCodes.OperationFailed,
                            "无法定位当前页范围（内置书签 \\Page 不存在）");
                    }

                    pageBookmark = _app.Selection.Bookmarks["\\Page"];
                    pageRange = pageBookmark.Range;

                    var bits = pageRange.EnhMetaFileBits as byte[];
                    if (bits == null || bits.Length == 0)
                    {
                        throw new McpToolException(McpErrorCodes.OperationFailed,
                            $"第 {request.Page} 页无法生成图像（EnhMetaFileBits 为空）");
                    }

                    int width;
                    int height;
                    if (format == "emf")
                    {
                        File.WriteAllBytes(outputPath, bits);
                        using (var stream = new MemoryStream(bits))
                        using (var metafile = new Metafile(stream))
                        {
                            width = metafile.Width;
                            height = metafile.Height;
                        }
                    }
                    else
                    {
                        var scale = Math.Max(0.1, Math.Min(4.0, request.Scale ?? 1.0));
                        using (var stream = new MemoryStream(bits))
                        using (var metafile = new Metafile(stream))
                        {
                            width = Math.Max(1, (int)Math.Round(metafile.Width * scale));
                            height = Math.Max(1, (int)Math.Round(metafile.Height * scale));
                            using (var bitmap = new Bitmap(width, height))
                            using (var graphics = Graphics.FromImage(bitmap))
                            {
                                graphics.Clear(Color.White);
                                graphics.DrawImage(metafile, 0, 0, width, height);
                                var imageFormat = format == "png" ? ImageFormat.Png : ImageFormat.Jpeg;
                                bitmap.Save(outputPath, imageFormat);
                            }
                        }
                    }

                    var info = new FileInfo(outputPath);
                    return new CapturePageImageResult
                    {
                        OutputPath = outputPath,
                        Page = request.Page,
                        Width = width,
                        Height = height,
                        SizeBytes = info.Exists ? info.Length : 0,
                        Format = format,
                    };
                }
                finally
                {
                    TryRelease(pageRange);
                    TryRelease(pageBookmark);
                }
            });
        }
    }
}
