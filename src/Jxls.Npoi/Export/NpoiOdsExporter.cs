using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.IO.Compression;
using System.Linq;
using System.Text;
using System.Xml.Linq;
using NPOI.HSSF.UserModel;
using NPOI.SS.UserModel;
using NPOI.SS.Util;
using NPOI.XSSF.UserModel;

namespace Jxls.Npoi.Export
{
    public sealed class OdsExportOptions
    {
        /// <summary>Evaluates workbook formulas before exporting. Defaults to <c>true</c>.</summary>
        public bool EvaluateFormulas { get; set; } = true;

        /// <summary>Optional subset of sheet names to export. When null/empty, exports all visible sheets.</summary>
        public IReadOnlyList<string>? SheetNames { get; set; }

        /// <summary>Optional document title written to <c>meta.xml</c>.</summary>
        public string? Title { get; set; }

        /// <summary>Optional document author written to <c>meta.xml</c>.</summary>
        public string? Author { get; set; }
    }

    /// <summary>
    /// Pure-managed OASIS OpenDocument Spreadsheet (<c>.ods</c>, ODF 1.2) exporter for LibreOffice Calc and EU/Gov compliance.
    /// Zero native dependencies; preserves multiple sheets, formulas, typed numeric/date/boolean cells, merged regions,
    /// column widths, background fills, and font styling.
    /// </summary>
    public static class NpoiOdsExporter
    {
        private const string OdsMimeType = "application/vnd.oasis.opendocument.spreadsheet";

        private static readonly XNamespace OfficeNs = "urn:oasis:names:tc:opendocument:xmlns:office:1.0";
        private static readonly XNamespace TableNs = "urn:oasis:names:tc:opendocument:xmlns:table:1.0";
        private static readonly XNamespace TextNs = "urn:oasis:names:tc:opendocument:xmlns:text:1.0";
        private static readonly XNamespace StyleNs = "urn:oasis:names:tc:opendocument:xmlns:style:1.0";
        private static readonly XNamespace FoNs = "urn:oasis:names:tc:opendocument:xmlns:xsl-fo-compatible:1.0";
        private static readonly XNamespace MetaNs = "urn:oasis:names:tc:opendocument:xmlns:meta:1.0";
        private static readonly XNamespace DcNs = "http://purl.org/dc/elements/1.1/";
        private static readonly XNamespace ManifestNs = "urn:oasis:names:tc:opendocument:xmlns:manifest:1.0";
        private static readonly XNamespace OfNs = "urn:oasis:names:tc:opendocument:xmlns:of:1.2";

        public static byte[] ExportToBytes(Stream excelStream, OdsExportOptions? options = null)
        {
            if (excelStream == null) throw new ArgumentNullException(nameof(excelStream));
            using var wb = WorkbookFactory.Create(excelStream);
            return ExportToBytes(wb, options);
        }

        public static byte[] ExportToBytes(IWorkbook workbook, OdsExportOptions? options = null)
        {
            using var ms = new MemoryStream();
            Export(workbook, ms, options);
            return ms.ToArray();
        }

        public static void Export(Stream excelStream, Stream odsOutputStream, OdsExportOptions? options = null)
        {
            if (excelStream == null) throw new ArgumentNullException(nameof(excelStream));
            using var wb = WorkbookFactory.Create(excelStream);
            Export(wb, odsOutputStream, options);
        }

        public static void Export(IWorkbook workbook, Stream odsOutputStream, OdsExportOptions? options = null)
        {
            if (workbook == null) throw new ArgumentNullException(nameof(workbook));
            if (odsOutputStream == null) throw new ArgumentNullException(nameof(odsOutputStream));

            options ??= new OdsExportOptions();
            if (options.EvaluateFormulas)
            {
                NpoiHtmlExporter.TryEvaluateAll(workbook);
            }

            var sheets = NpoiHtmlExporter.ResolveSheets(workbook, options.SheetNames);

            using var buffer = new MemoryStream();
            using (var zip = new ZipArchive(buffer, ZipArchiveMode.Create, leaveOpen: true))
            {
                // 1. ODF 1.2 Part 3 §3.3: 'mimetype' MUST be first entry and uncompressed (Stored)
                var mimeEntry = zip.CreateEntry("mimetype", CompressionLevel.NoCompression);
                using (var ms = mimeEntry.Open())
                {
                    byte[] mimeBytes = Encoding.ASCII.GetBytes(OdsMimeType);
                    ms.Write(mimeBytes, 0, mimeBytes.Length);
                }

                // 2. META-INF/manifest.xml
                WriteXmlEntry(zip, "META-INF/manifest.xml", BuildManifest());

                // 3. meta.xml
                WriteXmlEntry(zip, "meta.xml", BuildMeta(options));

                // 4. styles.xml
                WriteXmlEntry(zip, "styles.xml", BuildStyles());

                // 5. content.xml
                WriteXmlEntry(zip, "content.xml", BuildContent(workbook, sheets));
            }

            buffer.Position = 0;
            buffer.CopyTo(odsOutputStream);
        }

        private static XDocument BuildManifest()
        {
            return new XDocument(
                new XDeclaration("1.0", "UTF-8", null),
                new XElement(ManifestNs + "manifest",
                    new XAttribute(XNamespace.Xmlns + "manifest", ManifestNs.NamespaceName),
                    new XAttribute(ManifestNs + "version", "1.2"),
                    new XElement(ManifestNs + "file-entry",
                        new XAttribute(ManifestNs + "full-path", "/"),
                        new XAttribute(ManifestNs + "version", "1.2"),
                        new XAttribute(ManifestNs + "media-type", OdsMimeType)),
                    new XElement(ManifestNs + "file-entry",
                        new XAttribute(ManifestNs + "full-path", "content.xml"),
                        new XAttribute(ManifestNs + "media-type", "text/xml")),
                    new XElement(ManifestNs + "file-entry",
                        new XAttribute(ManifestNs + "full-path", "styles.xml"),
                        new XAttribute(ManifestNs + "media-type", "text/xml")),
                    new XElement(ManifestNs + "file-entry",
                        new XAttribute(ManifestNs + "full-path", "meta.xml"),
                        new XAttribute(ManifestNs + "media-type", "text/xml"))));
        }

        private static XDocument BuildMeta(OdsExportOptions options)
        {
            var metaEl = new XElement(OfficeNs + "meta",
                new XElement(MetaNs + "generator", "Jxls.Net"),
                new XElement(MetaNs + "creation-date", DateTime.UtcNow.ToString("yyyy-MM-ddTHH:mm:ssZ", CultureInfo.InvariantCulture)));

            if (!string.IsNullOrWhiteSpace(options.Title))
            {
                metaEl.Add(new XElement(DcNs + "title", options.Title));
            }
            if (!string.IsNullOrWhiteSpace(options.Author))
            {
                metaEl.Add(new XElement(DcNs + "creator", options.Author));
            }

            return new XDocument(
                new XDeclaration("1.0", "UTF-8", null),
                new XElement(OfficeNs + "document-meta",
                    new XAttribute(XNamespace.Xmlns + "office", OfficeNs.NamespaceName),
                    new XAttribute(XNamespace.Xmlns + "meta", MetaNs.NamespaceName),
                    new XAttribute(XNamespace.Xmlns + "dc", DcNs.NamespaceName),
                    new XAttribute(OfficeNs + "version", "1.2"),
                    metaEl));
        }

        private static XDocument BuildStyles()
        {
            return new XDocument(
                new XDeclaration("1.0", "UTF-8", null),
                new XElement(OfficeNs + "document-styles",
                    new XAttribute(XNamespace.Xmlns + "office", OfficeNs.NamespaceName),
                    new XAttribute(XNamespace.Xmlns + "style", StyleNs.NamespaceName),
                    new XAttribute(XNamespace.Xmlns + "fo", FoNs.NamespaceName),
                    new XAttribute(OfficeNs + "version", "1.2"),
                    new XElement(OfficeNs + "styles",
                        new XElement(StyleNs + "default-style",
                            new XAttribute(StyleNs + "family", "table-cell"),
                            new XElement(StyleNs + "text-properties",
                                new XAttribute(StyleNs + "font-name", "Arial"),
                                new XAttribute(FoNs + "font-size", "10pt"))))));
        }

        private static XDocument BuildContent(IWorkbook workbook, List<ISheet> sheets)
        {
            var autoStyles = new XElement(OfficeNs + "automatic-styles");
            var spreadsheet = new XElement(OfficeNs + "spreadsheet");
            var cellStyleCache = new Dictionary<string, string>(StringComparer.Ordinal);
            var colStyleCache = new Dictionary<string, string>(StringComparer.Ordinal);
            var formatter = new DataFormatter(CultureInfo.InvariantCulture);

            foreach (var sheet in sheets)
            {
                var tableEl = new XElement(TableNs + "table",
                    new XAttribute(TableNs + "name", sheet.SheetName));

                int firstRow = Math.Max(0, sheet.FirstRowNum);
                int lastRow = sheet.LastRowNum;
                int maxCol = 0;
                for (int r = firstRow; r <= lastRow; r++)
                {
                    var row = sheet.GetRow(r);
                    if (row != null && row.LastCellNum > maxCol) maxCol = row.LastCellNum;
                }

                // Merged region lookup
                var mergedOrigins = new Dictionary<(int Row, int Col), CellRangeAddress>();
                var mergedCovered = new HashSet<(int Row, int Col)>();
                for (int m = 0; m < sheet.NumMergedRegions; m++)
                {
                    var rg = sheet.GetMergedRegion(m);
                    if (rg == null) continue;
                    mergedOrigins[(rg.FirstRow, rg.FirstColumn)] = rg;
                    if (rg.LastColumn + 1 > maxCol) maxCol = rg.LastColumn + 1;
                    for (int mr = rg.FirstRow; mr <= rg.LastRow; mr++)
                    {
                        for (int mc = rg.FirstColumn; mc <= rg.LastColumn; mc++)
                        {
                            if (mr != rg.FirstRow || mc != rg.FirstColumn) mergedCovered.Add((mr, mc));
                        }
                    }
                }

                for (int c = 0; c < Math.Max(1, maxCol); c++)
                {
                    double px = 64.0;
                    try { double p = sheet.GetColumnWidthInPixels(c); if (p > 0) px = p; } catch { }
                    string widthCm = (px * 2.54 / 96.0).ToString("0.00", CultureInfo.InvariantCulture) + "cm";
                    if (!colStyleCache.TryGetValue(widthCm, out string? colStyleName))
                    {
                        colStyleName = $"co{colStyleCache.Count + 1}";
                        colStyleCache[widthCm] = colStyleName;
                        autoStyles.Add(new XElement(StyleNs + "style",
                            new XAttribute(StyleNs + "name", colStyleName),
                            new XAttribute(StyleNs + "family", "table-column"),
                            new XElement(StyleNs + "table-column-properties",
                                new XAttribute(StyleNs + "column-width", widthCm))));
                    }
                    tableEl.Add(new XElement(TableNs + "table-column",
                        new XAttribute(TableNs + "style-name", colStyleName)));
                }

                for (int r = 0; r <= lastRow; r++)
                {
                    var rowEl = new XElement(TableNs + "table-row");
                    var row = sheet.GetRow(r);

                    for (int c = 0; c < maxCol; c++)
                    {
                        if (mergedCovered.Contains((r, c)))
                        {
                            rowEl.Add(new XElement(TableNs + "covered-table-cell"));
                            continue;
                        }

                        var cell = row?.GetCell(c);
                        var cellEl = new XElement(TableNs + "table-cell");

                        if (mergedOrigins.TryGetValue((r, c), out var region))
                        {
                            int colSpan = region.LastColumn - region.FirstColumn + 1;
                            int rowSpan = region.LastRow - region.FirstRow + 1;
                            if (colSpan > 1) cellEl.Add(new XAttribute(TableNs + "number-columns-spanned", colSpan));
                            if (rowSpan > 1) cellEl.Add(new XAttribute(TableNs + "number-rows-spanned", rowSpan));
                        }

                        if (cell != null)
                        {
                            string? styleName = GetOrCreateCellStyle(workbook, cell, autoStyles, cellStyleCache);
                            if (!string.IsNullOrEmpty(styleName))
                            {
                                cellEl.Add(new XAttribute(TableNs + "style-name", styleName!));
                            }
                            PopulateOdsCellValue(cell, cellEl, formatter);
                        }

                        rowEl.Add(cellEl);
                    }

                    tableEl.Add(rowEl);
                }

                spreadsheet.Add(tableEl);
            }

            return new XDocument(
                new XDeclaration("1.0", "UTF-8", null),
                new XElement(OfficeNs + "document-content",
                    new XAttribute(XNamespace.Xmlns + "office", OfficeNs.NamespaceName),
                    new XAttribute(XNamespace.Xmlns + "table", TableNs.NamespaceName),
                    new XAttribute(XNamespace.Xmlns + "text", TextNs.NamespaceName),
                    new XAttribute(XNamespace.Xmlns + "style", StyleNs.NamespaceName),
                    new XAttribute(XNamespace.Xmlns + "fo", FoNs.NamespaceName),
                    new XAttribute(XNamespace.Xmlns + "of", OfNs.NamespaceName),
                    new XAttribute(OfficeNs + "version", "1.2"),
                    autoStyles,
                    new XElement(OfficeNs + "body", spreadsheet)));
        }

        private static void PopulateOdsCellValue(ICell cell, XElement cellEl, DataFormatter formatter)
        {
            if (cell.CellType == CellType.Formula)
            {
                string f = cell.CellFormula?.Trim() ?? string.Empty;
                if (!string.IsNullOrEmpty(f))
                {
                    cellEl.Add(new XAttribute(TableNs + "formula", "of:=" + ConvertToOdfFormula(f)));
                }

                switch (cell.CachedFormulaResultType)
                {
                    case CellType.Numeric:
                        cellEl.Add(new XAttribute(OfficeNs + "value-type", "float"));
                        cellEl.Add(new XAttribute(OfficeNs + "value", cell.NumericCellValue.ToString("R", CultureInfo.InvariantCulture)));
                        cellEl.Add(new XElement(TextNs + "p", cell.NumericCellValue.ToString("G", CultureInfo.InvariantCulture)));
                        break;
                    case CellType.Boolean:
                        cellEl.Add(new XAttribute(OfficeNs + "value-type", "boolean"));
                        cellEl.Add(new XAttribute(OfficeNs + "boolean-value", cell.BooleanCellValue ? "true" : "false"));
                        cellEl.Add(new XElement(TextNs + "p", cell.BooleanCellValue ? "TRUE" : "FALSE"));
                        break;
                    case CellType.String:
                        cellEl.Add(new XAttribute(OfficeNs + "value-type", "string"));
                        cellEl.Add(new XElement(TextNs + "p", cell.StringCellValue ?? string.Empty));
                        break;
                }
                return;
            }

            switch (cell.CellType)
            {
                case CellType.Numeric:
                    if (DateUtil.IsCellDateFormatted(cell) && cell.DateCellValue.HasValue)
                    {
                        var dt = cell.DateCellValue.Value;
                        cellEl.Add(new XAttribute(OfficeNs + "value-type", "date"));
                        cellEl.Add(new XAttribute(OfficeNs + "date-value", dt.ToString("yyyy-MM-dd", CultureInfo.InvariantCulture)));
                        cellEl.Add(new XElement(TextNs + "p", dt.ToString("yyyy-MM-dd", CultureInfo.InvariantCulture)));
                    }
                    else
                    {
                        cellEl.Add(new XAttribute(OfficeNs + "value-type", "float"));
                        cellEl.Add(new XAttribute(OfficeNs + "value", cell.NumericCellValue.ToString("R", CultureInfo.InvariantCulture)));
                        cellEl.Add(new XElement(TextNs + "p", formatter.FormatCellValue(cell)));
                    }
                    break;
                case CellType.Boolean:
                    cellEl.Add(new XAttribute(OfficeNs + "value-type", "boolean"));
                    cellEl.Add(new XAttribute(OfficeNs + "boolean-value", cell.BooleanCellValue ? "true" : "false"));
                    cellEl.Add(new XElement(TextNs + "p", cell.BooleanCellValue ? "TRUE" : "FALSE"));
                    break;
                case CellType.String:
                    cellEl.Add(new XAttribute(OfficeNs + "value-type", "string"));
                    cellEl.Add(new XElement(TextNs + "p", cell.StringCellValue ?? string.Empty));
                    break;
            }
        }

        private static string ConvertToOdfFormula(string excelFormula)
        {
            // Wrap simple A1 / A1:B5 references in ODF bracket notation [.A1:.B5] when not already bracketed
            return System.Text.RegularExpressions.Regex.Replace(
                excelFormula,
                @"(?<![A-Za-z0-9_.])(\$?[A-Za-z]{1,3}\$?[0-9]{1,7}(?::\$?[A-Za-z]{1,3}\$?[0-9]{1,7})?)(?![A-Za-z0-9_(])",
                m =>
                {
                    string v = m.Value;
                    int colon = v.IndexOf(':');
                    return colon > 0
                        ? $"[.{v.Substring(0, colon)}: .{v.Substring(colon + 1)}]".Replace(": .", ":.")
                        : $"[.{v}]";
                });
        }

        private static string? GetOrCreateCellStyle(
            IWorkbook workbook,
            ICell cell,
            XElement autoStyles,
            Dictionary<string, string> cache)
        {
            var style = cell.CellStyle;
            if (style == null) return null;

            string? bgHex = null;
            if (style.FillPattern == FillPattern.SolidForeground)
            {
                bgHex = TryGetFillHex(workbook, style);
            }

            var font = workbook.GetFontAt(style.FontIndex);
            bool bold = font?.IsBold ?? false;
            bool italic = font?.IsItalic ?? false;
            string? fgHex = font != null ? TryGetFontHex(workbook, font) : null;

            if (bgHex == null && !bold && !italic && fgHex == null) return null;

            string key = $"{bgHex}|{bold}|{italic}|{fgHex}";
            if (cache.TryGetValue(key, out string? existing)) return existing;

            string name = $"ce{cache.Count + 1}";
            cache[key] = name;

            var styleEl = new XElement(StyleNs + "style",
                new XAttribute(StyleNs + "name", name),
                new XAttribute(StyleNs + "family", "table-cell"));

            if (bgHex != null)
            {
                styleEl.Add(new XElement(StyleNs + "table-cell-properties",
                    new XAttribute(FoNs + "background-color", bgHex)));
            }

            if (bold || italic || fgHex != null)
            {
                var tp = new XElement(StyleNs + "text-properties");
                if (bold) tp.Add(new XAttribute(FoNs + "font-weight", "bold"));
                if (italic) tp.Add(new XAttribute(FoNs + "font-style", "italic"));
                if (fgHex != null) tp.Add(new XAttribute(FoNs + "color", fgHex));
                styleEl.Add(tp);
            }

            autoStyles.Add(styleEl);
            return name;
        }

        private static string? TryGetFillHex(IWorkbook workbook, ICellStyle style)
        {
            if (style is XSSFCellStyle xssf && xssf.FillForegroundXSSFColor?.RGB is { Length: >= 3 } rgb)
            {
                int o = rgb.Length == 4 ? 1 : 0;
                return $"#{rgb[o]:X2}{rgb[o + 1]:X2}{rgb[o + 2]:X2}";
            }
            if (workbook is HSSFWorkbook hwb && style.FillForegroundColor != IndexedColors.Automatic.Index)
            {
                var c = hwb.GetCustomPalette().GetColor(style.FillForegroundColor);
                if (c?.RGB is { Length: >= 3 } hrgb) return $"#{hrgb[0]:X2}{hrgb[1]:X2}{hrgb[2]:X2}";
            }
            return null;
        }

        private static string? TryGetFontHex(IWorkbook workbook, IFont font)
        {
            if (font is XSSFFont xssf && xssf.GetXSSFColor()?.RGB is { Length: >= 3 } rgb)
            {
                int o = rgb.Length == 4 ? 1 : 0;
                return $"#{rgb[o]:X2}{rgb[o + 1]:X2}{rgb[o + 2]:X2}";
            }
            return null;
        }

        private static void WriteXmlEntry(ZipArchive zip, string entryName, XDocument doc)
        {
            var entry = zip.CreateEntry(entryName, CompressionLevel.Optimal);
            using var s = entry.Open();
            using var sw = new StreamWriter(s, new UTF8Encoding(encoderShouldEmitUTF8Identifier: false));
            doc.Save(sw, SaveOptions.DisableFormatting);
        }
    }
}
