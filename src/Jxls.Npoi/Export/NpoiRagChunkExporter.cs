using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.Linq;
using System.Text;
using NPOI.SS.UserModel;
using NPOI.SS.Util;
using NPOI.XSSF.UserModel;

namespace Jxls.Npoi.Export
{
    /// <summary>
    /// Configuration options for <see cref="NpoiRagChunkExporter"/>.
    /// </summary>
    public sealed class RagChunkOptions
    {
        /// <summary>
        /// Target maximum character length per emitted RAG chunk (roughly 4 chars ≈ 1 token). Default: 2000.
        /// </summary>
        public int MaxCharsPerChunk { get; set; } = 2000;

        /// <summary>
        /// Zero-based index of the header row to propagate into every chunk. Default: 0.
        /// </summary>
        public int HeaderRowIndex { get; set; } = 0;

        /// <summary>
        /// Evaluates cached formula values before chunk extraction. Default: <c>true</c>.
        /// </summary>
        public bool EvaluateFormulas { get; set; } = true;

        /// <summary>
        /// Appends a compact formula summary note when cells in a chunk contain Excel formulas. Default: <c>true</c>.
        /// </summary>
        public bool IncludeFormulaMetadata { get; set; } = true;

        /// <summary>
        /// Appends chart title &amp; series summaries on the first chunk of a worksheet containing charts. Default: <c>true</c>.
        /// </summary>
        public bool IncludeChartSummaries { get; set; } = true;

        /// <summary>
        /// Optional specific worksheet name to export. If null/empty, all visible sheets are exported.
        /// </summary>
        public string? SheetName { get; set; }
    }

    /// <summary>
    /// A single LLM/RAG-ready document chunk extracted from an Excel worksheet, preserving sheet context
    /// and table headers so vector retrieval never loses column meaning.
    /// </summary>
    public sealed class RagChunk
    {
        public string ChunkId { get; }
        public string SheetName { get; }
        public int ChunkIndex { get; }
        public int StartRow { get; }
        public int EndRow { get; }
        public string Content { get; }
        public int EstimatedTokens => (Content.Length + 3) / 4;
        public IReadOnlyDictionary<string, string> Metadata { get; }

        public RagChunk(
            string chunkId,
            string sheetName,
            int chunkIndex,
            int startRow,
            int endRow,
            string content,
            IReadOnlyDictionary<string, string> metadata)
        {
            ChunkId = chunkId;
            SheetName = sheetName;
            ChunkIndex = chunkIndex;
            StartRow = startRow;
            EndRow = endRow;
            Content = content;
            Metadata = metadata;
        }
    }

    /// <summary>
    /// Pure-managed Excel-to-RAG chunker for AI/LLM pipelines (Semantic Kernel, LangChain, Vector DBs).
    /// Splits large worksheets into token-bounded Markdown chunks while repeating sheet context and table headers
    /// in every chunk and attaching formula &amp; chart metadata.
    /// </summary>
    public static class NpoiRagChunkExporter
    {
        public static IReadOnlyList<RagChunk> Export(Stream excelStream, RagChunkOptions? options = null)
        {
            if (excelStream == null) throw new ArgumentNullException(nameof(excelStream));
            using var wb = WorkbookFactory.Create(excelStream);
            return Export(wb, options);
        }

        public static IReadOnlyList<RagChunk> Export(IWorkbook workbook, RagChunkOptions? options = null)
        {
            if (workbook == null) throw new ArgumentNullException(nameof(workbook));
            options ??= new RagChunkOptions();
            int maxChars = Math.Max(200, options.MaxCharsPerChunk);

            if (options.EvaluateFormulas)
            {
                NpoiHtmlExporter.TryEvaluateAll(workbook);
            }

            var formatter = new DataFormatter(CultureInfo.InvariantCulture);
            var chunks = new List<RagChunk>();

            for (int s = 0; s < workbook.NumberOfSheets; s++)
            {
                var sheet = workbook.GetSheetAt(s);
                if (sheet == null) continue;
                if (!string.IsNullOrEmpty(options.SheetName) &&
                    !string.Equals(sheet.SheetName, options.SheetName, StringComparison.OrdinalIgnoreCase))
                {
                    continue;
                }
                if (string.IsNullOrEmpty(options.SheetName) && workbook.IsSheetHidden(s))
                {
                    continue;
                }

                ExportSheet(sheet, options, maxChars, formatter, chunks);
            }

            return chunks;
        }

        private static void ExportSheet(
            ISheet sheet,
            RagChunkOptions options,
            int maxChars,
            DataFormatter formatter,
            List<RagChunk> chunks)
        {
            if (sheet.LastRowNum < options.HeaderRowIndex) return;

            var headerRow = sheet.GetRow(options.HeaderRowIndex);
            if (headerRow == null || headerRow.LastCellNum <= 0) return;

            int colCount = headerRow.LastCellNum;
            var headers = new string[colCount];
            for (int c = 0; c < colCount; c++)
            {
                var hc = headerRow.GetCell(c);
                string txt = hc != null ? NpoiHtmlExporter.FormatCellText(hc, formatter).Trim() : string.Empty;
                headers[c] = string.IsNullOrEmpty(txt) ? $"Col{c + 1}" : EscapePipe(txt);
            }

            string headerBlock = BuildHeaderBlock(sheet.SheetName, headers);
            string chartSummary = options.IncludeChartSummaries ? BuildChartSummary(sheet) : string.Empty;

            var sb = new StringBuilder(maxChars + 256);
            sb.Append(headerBlock);
            if (!string.IsNullOrEmpty(chartSummary))
            {
                sb.AppendLine(chartSummary);
            }

            int chunkIndex = 0;
            int chunkStartRow = -1;
            int chunkEndRow = -1;
            var chunkFormulas = new List<string>();
            bool hasDataRows = false;

            void FlushChunk()
            {
                if (!hasDataRows) return;

                if (options.IncludeFormulaMetadata && chunkFormulas.Count > 0)
                {
                    sb.AppendLine();
                    sb.Append("Formulas: ").AppendLine(string.Join("; ", chunkFormulas.Take(10)));
                }

                var meta = new Dictionary<string, string>(StringComparer.Ordinal)
                {
                    ["sheet"] = sheet.SheetName,
                    ["chunkIndex"] = chunkIndex.ToString(CultureInfo.InvariantCulture),
                    ["startRow"] = (chunkStartRow + 1).ToString(CultureInfo.InvariantCulture),
                    ["endRow"] = (chunkEndRow + 1).ToString(CultureInfo.InvariantCulture),
                    ["headers"] = string.Join(", ", headers),
                    ["hasFormulas"] = chunkFormulas.Count > 0 ? "true" : "false"
                };

                chunks.Add(new RagChunk(
                    $"{sheet.SheetName}#chunk-{chunkIndex}",
                    sheet.SheetName,
                    chunkIndex,
                    chunkStartRow + 1,
                    chunkEndRow + 1,
                    sb.ToString().TrimEnd(),
                    meta));

                chunkIndex++;
                sb.Clear();
                sb.Append(headerBlock);
                chunkStartRow = -1;
                chunkEndRow = -1;
                chunkFormulas.Clear();
                hasDataRows = false;
            }

            for (int r = options.HeaderRowIndex + 1; r <= sheet.LastRowNum; r++)
            {
                var row = sheet.GetRow(r);
                if (row == null) continue;

                var rowLine = new StringBuilder(128);
                rowLine.Append('|');
                bool anyNonEmpty = false;
                var rowFormulas = new List<string>();

                for (int c = 0; c < colCount; c++)
                {
                    var cell = row.GetCell(c);
                    string val = cell != null ? NpoiHtmlExporter.FormatCellText(cell, formatter).Trim() : string.Empty;
                    if (!string.IsNullOrEmpty(val)) anyNonEmpty = true;
                    rowLine.Append(' ').Append(EscapePipe(val)).Append(" |");

                    if (options.IncludeFormulaMetadata && cell != null && cell.CellType == CellType.Formula && !string.IsNullOrWhiteSpace(cell.CellFormula))
                    {
                        string addr = new CellReference(r, c).FormatAsString();
                        rowFormulas.Add($"{addr}={cell.CellFormula}");
                    }
                }

                if (!anyNonEmpty) continue;
                rowLine.AppendLine();

                // Flush current chunk if adding this row would exceed MaxCharsPerChunk
                if (hasDataRows && sb.Length + rowLine.Length > maxChars)
                {
                    FlushChunk();
                }

                if (chunkStartRow < 0) chunkStartRow = r;
                chunkEndRow = r;
                sb.Append(rowLine);
                if (rowFormulas.Count > 0) chunkFormulas.AddRange(rowFormulas);
                hasDataRows = true;
            }

            FlushChunk();
        }

        private static string BuildHeaderBlock(string sheetName, string[] headers)
        {
            var sb = new StringBuilder(256);
            sb.Append("## Sheet: ").AppendLine(sheetName);
            sb.Append('|');
            foreach (var h in headers) sb.Append(' ').Append(h).Append(" |");
            sb.AppendLine();
            sb.Append('|');
            for (int i = 0; i < headers.Length; i++) sb.Append(" --- |");
            sb.AppendLine();
            return sb.ToString();
        }

        private static string BuildChartSummary(ISheet sheet)
        {
            if (sheet is not XSSFSheet xssfSheet) return string.Empty;
            var charts = ChartDataExtractor.ExtractCharts(xssfSheet.Workbook, xssfSheet);
            if (charts.Count == 0) return string.Empty;

            var parts = new List<string>(charts.Count);
            foreach (var ch in charts)
            {
                string title = string.IsNullOrWhiteSpace(ch.Title) ? ch.Kind.ToString() : ch.Title;
                parts.Add($"{title} ({ch.Kind}, {ch.Series.Count} series)");
            }
            return $"Charts: {string.Join("; ", parts)}";
        }

        private static string EscapePipe(string s)
            => s.Replace("|", "\\|").Replace("\r", " ").Replace("\n", " ");
    }
}
