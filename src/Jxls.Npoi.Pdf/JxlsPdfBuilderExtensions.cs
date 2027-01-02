using System;
using System.Collections.Generic;
using System.IO;
using Jxls.Npoi.Pdf.Raster;
using Jxls.Transform.Npoi;

namespace Jxls.Npoi.Pdf
{
    /// <summary>
    /// Fluent PDF export extension methods for <see cref="JxlsNpoiTemplateFillerBuilder"/>.
    /// </summary>
    public static class JxlsPdfBuilderExtensions
    {
        /// <summary>
        /// Fills the Excel template with <paramref name="data"/> and exports the resulting workbook directly to a PDF stream.
        /// </summary>
        public static void BuildAndFillToPdf(
            this JxlsNpoiTemplateFillerBuilder builder,
            IDictionary<string, object?> data,
            Stream pdfOutputStream,
            PdfExportOptions? options = null)
        {
            if (builder == null) throw new ArgumentNullException(nameof(builder));
            if (data == null) throw new ArgumentNullException(nameof(data));
            if (pdfOutputStream == null) throw new ArgumentNullException(nameof(pdfOutputStream));

            byte[] excelBytes = builder.BuildAndFill(data);
            using var excelMs = new MemoryStream(excelBytes, writable: false);
            NpoiPdfExporter.Export(excelMs, pdfOutputStream, options);
        }

        /// <summary>
        /// Fills the Excel template with <paramref name="data"/> and returns the exported PDF bytes.
        /// </summary>
        public static byte[] BuildAndFillToPdf(
            this JxlsNpoiTemplateFillerBuilder builder,
            IDictionary<string, object?> data,
            PdfExportOptions? options = null)
        {
            using var pdfMs = new MemoryStream();
            builder.BuildAndFillToPdf(data, pdfMs, options);
            return pdfMs.ToArray();
        }

        /// <summary>
        /// Fills the Excel template with <paramref name="data"/> and writes the exported PDF to <paramref name="pdfFilePath"/>.
        /// </summary>
        public static void BuildAndFillToPdf(
            this JxlsNpoiTemplateFillerBuilder builder,
            IDictionary<string, object?> data,
            string pdfFilePath,
            PdfExportOptions? options = null)
        {
            if (string.IsNullOrWhiteSpace(pdfFilePath))
            {
                throw new ArgumentException("PDF output path must not be null or empty.", nameof(pdfFilePath));
            }

            string? dir = Path.GetDirectoryName(pdfFilePath);
            if (!string.IsNullOrEmpty(dir) && !Directory.Exists(dir))
            {
                Directory.CreateDirectory(dir);
            }

            using var fs = File.Create(pdfFilePath);
            builder.BuildAndFillToPdf(data, fs, options);
        }

        /// <summary>
        /// Fills the Excel template with <paramref name="data"/> and rasterizes the target worksheet
        /// directly to a pure-managed RGBA PNG byte array (zero native / SkiaSharp dependencies).
        /// </summary>
        public static byte[] BuildAndFillToPng(
            this JxlsNpoiTemplateFillerBuilder builder,
            IDictionary<string, object?> data,
            PngRasterOptions? options = null)
        {
            if (builder == null) throw new ArgumentNullException(nameof(builder));
            if (data == null) throw new ArgumentNullException(nameof(data));

            byte[] excelBytes = builder.BuildAndFill(data);
            using var excelMs = new MemoryStream(excelBytes, writable: false);
            return NpoiPngRasterizer.RenderToPng(excelMs, options);
        }

        /// <summary>
        /// Fills the Excel template with <paramref name="data"/> and writes the rasterized PNG to <paramref name="pngFilePath"/>.
        /// </summary>
        public static void BuildAndFillToPng(
            this JxlsNpoiTemplateFillerBuilder builder,
            IDictionary<string, object?> data,
            string pngFilePath,
            PngRasterOptions? options = null)
        {
            if (string.IsNullOrWhiteSpace(pngFilePath))
            {
                throw new ArgumentException("PNG output path must not be null or empty.", nameof(pngFilePath));
            }

            byte[] pngBytes = builder.BuildAndFillToPng(data, options);
            string? dir = Path.GetDirectoryName(pngFilePath);
            if (!string.IsNullOrEmpty(dir) && !Directory.Exists(dir))
            {
                Directory.CreateDirectory(dir);
            }
            File.WriteAllBytes(pngFilePath, pngBytes);
        }
    }
}
