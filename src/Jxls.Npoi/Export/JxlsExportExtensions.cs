using System;
using System.Collections.Generic;
using System.IO;
using Jxls.Builder;
using Jxls.Transform.Npoi;

namespace Jxls.Npoi.Export
{
    /// <summary>
    /// Fluent multi-format export extensions (HTML, CSV, JSON, Markdown) on <see cref="JxlsNpoiTemplateFillerBuilder"/>.
    /// </summary>
    public static class JxlsExportExtensions
    {
        public static string BuildAndFillToHtml(
            this JxlsNpoiTemplateFillerBuilder builder,
            IDictionary<string, object?> data,
            HtmlExportOptions? options = null)
        {
            using var excelMs = FillToMemoryStream(builder, data);
            return NpoiHtmlExporter.ExportToString(excelMs, options);
        }

        public static string BuildAndFillToCsv(
            this JxlsNpoiTemplateFillerBuilder builder,
            IDictionary<string, object?> data,
            CsvExportOptions? options = null)
        {
            using var excelMs = FillToMemoryStream(builder, data);
            return NpoiCsvExporter.ExportToString(excelMs, options);
        }

        public static string BuildAndFillToJson(
            this JxlsNpoiTemplateFillerBuilder builder,
            IDictionary<string, object?> data,
            JsonExportOptions? options = null)
        {
            using var excelMs = FillToMemoryStream(builder, data);
            return NpoiJsonExporter.ExportToString(excelMs, options);
        }

        public static string BuildAndFillToMarkdown(
            this JxlsNpoiTemplateFillerBuilder builder,
            IDictionary<string, object?> data,
            MarkdownExportOptions? options = null)
        {
            using var excelMs = FillToMemoryStream(builder, data);
            return NpoiMarkdownExporter.ExportToString(excelMs, options);
        }

        public static string BuildAndFillToSvg(
            this JxlsNpoiTemplateFillerBuilder builder,
            IDictionary<string, object?> data,
            SvgExportOptions? options = null)
        {
            using var excelMs = FillToMemoryStream(builder, data);
            return NpoiSvgExporter.ExportToString(excelMs, options);
        }

        public static byte[] BuildAndFillToOds(
            this JxlsNpoiTemplateFillerBuilder builder,
            IDictionary<string, object?> data,
            OdsExportOptions? options = null)
        {
            using var excelMs = FillToMemoryStream(builder, data);
            return NpoiOdsExporter.ExportToBytes(excelMs, options);
        }

        public static void BuildAndFillToOds(
            this JxlsNpoiTemplateFillerBuilder builder,
            IDictionary<string, object?> data,
            Stream odsOutputStream,
            OdsExportOptions? options = null)
        {
            using var excelMs = FillToMemoryStream(builder, data);
            NpoiOdsExporter.Export(excelMs, odsOutputStream, options);
        }

        public static IReadOnlyList<RagChunk> BuildAndFillToRagChunks(
            this JxlsNpoiTemplateFillerBuilder builder,
            IDictionary<string, object?> data,
            RagChunkOptions? options = null)
        {
            using var excelMs = FillToMemoryStream(builder, data);
            return NpoiRagChunkExporter.Export(excelMs, options);
        }

        public static string BuildAndFillToNdjson(
            this JxlsNpoiTemplateFillerBuilder builder,
            IDictionary<string, object?> data,
            NdjsonExportOptions? options = null)
        {
            using var excelMs = FillToMemoryStream(builder, data);
            return NpoiNdjsonExporter.ExportToString(excelMs, options);
        }

        private static MemoryStream FillToMemoryStream(JxlsNpoiTemplateFillerBuilder builder, IDictionary<string, object?> data)
        {
            if (builder == null) throw new ArgumentNullException(nameof(builder));
            if (data == null) throw new ArgumentNullException(nameof(data));

            using var rawOut = new MemoryStream();
            builder.BuildAndFill(data, new JxlsOutputStream(rawOut));
            return new MemoryStream(rawOut.ToArray());
        }
    }
}
