using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.Linq;
using System.Text;
using System.Text.RegularExpressions;
using NPOI.SS.UserModel;
using NPOI.SS.Util;
using NPOI.XSSF.UserModel;

namespace Jxls.Npoi.Template
{
    /// <summary>
    /// Reverse-engineers an existing sample Excel report (<c>.xlsx</c>) into a reusable JXLS template
    /// (<c>jx:area</c>, <c>jx:each</c>, <c>${item.Prop}</c> placeholders, preserved cell styles and formulas),
    /// along with a matching C# POCO model and sample JSON payload.
    /// </summary>
    public static class JxlsTemplateReverseEngineer
    {
        private static readonly Regex RangeRefRegex = new Regex(
            @"(?<col1>\$?[A-Z]{1,3})(?<row1>\$?\d+):(?<col2>\$?[A-Z]{1,3})(?<row2>\$?\d+)",
            RegexOptions.Compiled | RegexOptions.CultureInvariant);

        public static ReverseEngineerResult ReverseEngineerFile(
            string sampleXlsxPath,
            ReverseEngineerOptions? options = null)
        {
            if (string.IsNullOrWhiteSpace(sampleXlsxPath))
                throw new ArgumentException("Sample workbook path must not be empty.", nameof(sampleXlsxPath));

            using var fs = File.OpenRead(sampleXlsxPath);
            return ReverseEngineer(fs, options);
        }

        public static ReverseEngineerResult ReverseEngineer(
            Stream sampleXlsxStream,
            ReverseEngineerOptions? options = null)
        {
            if (sampleXlsxStream == null) throw new ArgumentNullException(nameof(sampleXlsxStream));
            options ??= new ReverseEngineerOptions();

            byte[] rawBytes = ReadAllBytes(sampleXlsxStream);
            using var ms = new MemoryStream(rawBytes, writable: false);
            using var wb = new XSSFWorkbook(ms);

            ISheet? sheet = !string.IsNullOrWhiteSpace(options.SheetName)
                ? wb.GetSheet(options.SheetName)
                : (wb.NumberOfSheets > 0 ? wb.GetSheetAt(0) : null);

            if (sheet == null)
                throw new InvalidOperationException("Workbook contains no worksheets.");

            string sheetName = sheet.SheetName;

            // 1. Detect header row, repeating data rows, and optional total row
            int headerRowIdx = DetectHeaderRow(sheet);
            var headerRow = sheet.GetRow(headerRowIdx)
                ?? throw new InvalidOperationException("Could not detect a table header row in the worksheet.");

            int firstCol = -1;
            int lastCol = -1;
            for (int c = 0; c < headerRow.LastCellNum; c++)
            {
                var cell = headerRow.GetCell(c);
                if (cell != null && !string.IsNullOrWhiteSpace(GetCellText(cell)))
                {
                    if (firstCol < 0) firstCol = c;
                    lastCol = c;
                }
            }
            if (firstCol < 0 || lastCol < firstCol)
                throw new InvalidOperationException("Detected header row contains no non-empty column headers.");

            int dataStartRow = headerRowIdx + 1;
            int dataEndRow = dataStartRow;
            int? totalRowIdx = null;

            for (int r = dataStartRow; r <= sheet.LastRowNum; r++)
            {
                var row = sheet.GetRow(r);
                if (row == null || IsRowBlank(row, firstCol, lastCol))
                {
                    break;
                }

                if (r > dataStartRow && IsTotalRow(row, firstCol, lastCol))
                {
                    totalRowIdx = r;
                    break;
                }

                dataEndRow = r;
            }

            if (dataEndRow < dataStartRow || sheet.GetRow(dataStartRow) == null)
                throw new InvalidOperationException("Could not detect repeating data rows beneath the header row.");

            // 2. Analyze columns & extract sample data before mutating workbook
            var columns = AnalyzeColumns(sheet, headerRow, firstCol, lastCol, dataStartRow, dataEndRow);
            string sampleJson = BuildSampleJson(sheet, columns, dataStartRow, dataEndRow, options.ItemsVariableName);
            string csharpCode = BuildCSharpModelCode(columns, options);

            // 3. Transform workbook into a reusable JXLS template
            var templateDataRow = sheet.GetRow(dataStartRow) ?? sheet.CreateRow(dataStartRow);
            foreach (var col in columns)
            {
                var cell = templateDataRow.GetCell(col.ColumnIndex) ?? templateDataRow.CreateCell(col.ColumnIndex);
                if (!col.IsFormulaColumn)
                {
                    cell.SetCellValue($"${{{options.ItemVariableName}.{col.PropertyName}}}");
                }
            }

            int extraRows = dataEndRow - dataStartRow;
            int finalAreaLastRow = dataStartRow;

            if (totalRowIdx.HasValue)
            {
                int targetTotalRowIdx = dataStartRow + 1;
                var origTotalRow = sheet.GetRow(totalRowIdx.Value);
                if (origTotalRow != null && extraRows > 0)
                {
                    // Copy total row up to dataStartRow + 1, rewriting range formulas (e.g. D2:D5 -> D2:D2)
                    var newTotalRow = sheet.GetRow(targetTotalRowIdx) ?? sheet.CreateRow(targetTotalRowIdx);
                    newTotalRow.Height = origTotalRow.Height;
                    CopyTotalRowWithCollapsedRanges(origTotalRow, newTotalRow, dataStartRow + 1, dataEndRow + 1);
                }
                else if (origTotalRow != null)
                {
                    RewriteTotalRowFormulasInPlace(origTotalRow, dataStartRow + 1, dataEndRow + 1);
                }

                // Remove leftover rows after targetTotalRowIdx up to totalRowIdx
                for (int r = totalRowIdx.Value; r > targetTotalRowIdx; r--)
                {
                    var rem = sheet.GetRow(r);
                    if (rem != null) sheet.RemoveRow(rem);
                }
                finalAreaLastRow = targetTotalRowIdx;
            }
            else if (extraRows > 0)
            {
                for (int r = dataEndRow; r > dataStartRow; r--)
                {
                    var rem = sheet.GetRow(r);
                    if (rem != null) sheet.RemoveRow(rem);
                }
                finalAreaLastRow = dataStartRow;
            }

            // Compute full sheet area bounds
            int areaLastCol = lastCol;
            for (int r = 0; r <= finalAreaLastRow; r++)
            {
                var row = sheet.GetRow(r);
                if (row != null && row.LastCellNum - 1 > areaLastCol)
                {
                    areaLastCol = row.LastCellNum - 1;
                }
            }

            string areaLastCell = new CellReference(finalAreaLastRow, areaLastCol).FormatAsString();
            string eachLastCell = new CellReference(dataStartRow, lastCol).FormatAsString();

            // Inject jx:area comment on A1 (0, 0)
            SetOrAppendJxlsComment(wb, sheet, 0, 0, $"jx:area(lastCell=\"{areaLastCell}\")");

            // Inject jx:each comment on (dataStartRow, firstCol)
            SetOrAppendJxlsComment(
                wb,
                sheet,
                dataStartRow,
                firstCol,
                $"jx:each(items=\"{options.ItemsVariableName}\" var=\"{options.ItemVariableName}\" lastCell=\"{eachLastCell}\")");

            using var outMs = new MemoryStream();
            wb.Write(outMs, leaveOpen: true);

            return new ReverseEngineerResult(
                outMs.ToArray(),
                csharpCode,
                sampleJson,
                sheetName,
                headerRowIdx,
                dataStartRow,
                dataEndRow,
                totalRowIdx,
                columns);
        }

        private static int DetectHeaderRow(ISheet sheet)
        {
            int bestRow = 0;
            int bestScore = -1;

            for (int r = 0; r <= Math.Min(sheet.LastRowNum, 30); r++)
            {
                var row = sheet.GetRow(r);
                if (row == null || row.LastCellNum < 2) continue;

                int stringCells = 0;
                for (int c = 0; c < row.LastCellNum; c++)
                {
                    var cell = row.GetCell(c);
                    if (cell != null && cell.CellType == CellType.String && !string.IsNullOrWhiteSpace(cell.StringCellValue))
                    {
                        stringCells++;
                    }
                }

                if (stringCells < 2) continue;

                // Bonus if the very next row has data in overlapping columns
                var nextRow = sheet.GetRow(r + 1);
                int nextNonEmpty = 0;
                if (nextRow != null)
                {
                    for (int c = 0; c < row.LastCellNum; c++)
                    {
                        var nc = nextRow.GetCell(c);
                        if (nc != null && nc.CellType != CellType.Blank) nextNonEmpty++;
                    }
                }

                int score = stringCells * 10 + (nextNonEmpty >= 2 ? 20 : 0);
                if (score > bestScore)
                {
                    bestScore = score;
                    bestRow = r;
                }
            }

            return bestRow;
        }

        private static bool IsRowBlank(IRow row, int firstCol, int lastCol)
        {
            for (int c = firstCol; c <= lastCol; c++)
            {
                var cell = row.GetCell(c);
                if (cell != null && cell.CellType != CellType.Blank)
                {
                    if (cell.CellType == CellType.String && string.IsNullOrWhiteSpace(cell.StringCellValue))
                        continue;
                    return false;
                }
            }
            return true;
        }

        private static bool IsTotalRow(IRow row, int firstCol, int lastCol)
        {
            for (int c = firstCol; c <= lastCol; c++)
            {
                var cell = row.GetCell(c);
                if (cell == null) continue;
                if (cell.CellType == CellType.Formula)
                {
                    string f = (cell.CellFormula ?? string.Empty).ToUpperInvariant();
                    if (f.Contains("SUM(") || f.Contains("SUBTOTAL(") || f.Contains("AVERAGE("))
                        return true;
                }
                if (c == firstCol && cell.CellType == CellType.String)
                {
                    string txt = (cell.StringCellValue ?? string.Empty).Trim();
                    if (txt.StartsWith("Total", StringComparison.OrdinalIgnoreCase) ||
                        txt.StartsWith("Grand Total", StringComparison.OrdinalIgnoreCase) ||
                        txt.StartsWith("Subtotal", StringComparison.OrdinalIgnoreCase) ||
                        txt.StartsWith("Tổng", StringComparison.OrdinalIgnoreCase))
                    {
                        return true;
                    }
                }
            }
            return false;
        }

        private static List<ReverseEngineeredColumn> AnalyzeColumns(
            ISheet sheet,
            IRow headerRow,
            int firstCol,
            int lastCol,
            int dataStartRow,
            int dataEndRow)
        {
            var result = new List<ReverseEngineeredColumn>();
            var usedPropNames = new HashSet<string>(StringComparer.OrdinalIgnoreCase);

            for (int c = firstCol; c <= lastCol; c++)
            {
                string header = GetCellText(headerRow.GetCell(c)).Trim();
                if (string.IsNullOrEmpty(header)) header = $"Column{c - firstCol + 1}";

                string propName = ToPascalIdentifier(header, $"Column{c - firstCol + 1}");
                string uniqueProp = propName;
                int suffix = 2;
                while (!usedPropNames.Add(uniqueProp))
                {
                    uniqueProp = $"{propName}{suffix++}";
                }

                bool hasFormula = false;
                string? formulaTemplate = null;
                bool allInt = true;
                bool allNumeric = true;
                bool allDate = true;
                bool allBool = true;
                int nonBlankCount = 0;

                for (int r = dataStartRow; r <= dataEndRow; r++)
                {
                    var cell = sheet.GetRow(r)?.GetCell(c);
                    if (cell == null || cell.CellType == CellType.Blank) continue;
                    nonBlankCount++;

                    if (cell.CellType == CellType.Formula)
                    {
                        hasFormula = true;
                        formulaTemplate ??= cell.CellFormula;
                        allInt = false;
                        allDate = false;
                        allBool = false;
                        continue;
                    }

                    switch (cell.CellType)
                    {
                        case CellType.Numeric:
                            allBool = false;
                            if (DateUtil.IsCellDateFormatted(cell))
                            {
                                allInt = false;
                                allNumeric = false;
                            }
                            else
                            {
                                allDate = false;
                                double v = cell.NumericCellValue;
                                if (Math.Abs(v - Math.Truncate(v)) > 1e-9 || v > int.MaxValue || v < int.MinValue)
                                    allInt = false;
                            }
                            break;
                        case CellType.Boolean:
                            allInt = false;
                            allNumeric = false;
                            allDate = false;
                            break;
                        default:
                            allInt = false;
                            allNumeric = false;
                            allDate = false;
                            allBool = false;
                            break;
                    }
                }

                string csType;
                if (hasFormula) csType = "decimal";
                else if (nonBlankCount == 0) csType = "string";
                else if (allBool) csType = "bool";
                else if (allDate) csType = "DateTime";
                else if (allInt) csType = "int";
                else if (allNumeric) csType = "decimal";
                else csType = "string";

                result.Add(new ReverseEngineeredColumn(c, header, uniqueProp, csType, hasFormula, formulaTemplate));
            }

            return result;
        }

        private static void CopyTotalRowWithCollapsedRanges(IRow srcRow, IRow dstRow, int dataStartRow1Based, int dataEndRow1Based)
        {
            for (int c = 0; c < srcRow.LastCellNum; c++)
            {
                var srcCell = srcRow.GetCell(c);
                var dstCell = dstRow.GetCell(c);
                if (srcCell == null)
                {
                    if (dstCell != null) dstRow.RemoveCell(dstCell);
                    continue;
                }

                dstCell ??= dstRow.CreateCell(c);
                dstCell.CellStyle = srcCell.CellStyle;

                switch (srcCell.CellType)
                {
                    case CellType.String:
                        dstCell.SetCellValue(srcCell.StringCellValue);
                        break;
                    case CellType.Numeric:
                        dstCell.SetCellValue(srcCell.NumericCellValue);
                        break;
                    case CellType.Boolean:
                        dstCell.SetCellValue(srcCell.BooleanCellValue);
                        break;
                    case CellType.Formula:
                        dstCell.SetCellFormula(CollapseFormulaRange(srcCell.CellFormula, dataStartRow1Based, dataEndRow1Based));
                        break;
                    default:
                        dstCell.SetBlank();
                        break;
                }
            }
        }

        private static void RewriteTotalRowFormulasInPlace(IRow totalRow, int dataStartRow1Based, int dataEndRow1Based)
        {
            for (int c = 0; c < totalRow.LastCellNum; c++)
            {
                var cell = totalRow.GetCell(c);
                if (cell != null && cell.CellType == CellType.Formula)
                {
                    cell.SetCellFormula(CollapseFormulaRange(cell.CellFormula, dataStartRow1Based, dataEndRow1Based));
                }
            }
        }

        private static string CollapseFormulaRange(string formula, int startRow1, int endRow1)
        {
            if (string.IsNullOrWhiteSpace(formula)) return formula;
            return RangeRefRegex.Replace(formula, m =>
            {
                string r1Str = m.Groups["row1"].Value.TrimStart('$');
                string r2Str = m.Groups["row2"].Value.TrimStart('$');
                if (int.TryParse(r1Str, NumberStyles.Integer, CultureInfo.InvariantCulture, out int r1) &&
                    int.TryParse(r2Str, NumberStyles.Integer, CultureInfo.InvariantCulture, out int r2) &&
                    r1 == startRow1 && r2 == endRow1)
                {
                    string prefix1 = m.Groups["row1"].Value.StartsWith("$", StringComparison.Ordinal) ? "$" : "";
                    string prefix2 = m.Groups["row2"].Value.StartsWith("$", StringComparison.Ordinal) ? "$" : "";
                    return $"{m.Groups["col1"].Value}{prefix1}{startRow1}:{m.Groups["col2"].Value}{prefix2}{startRow1}";
                }
                return m.Value;
            });
        }

        private static void SetOrAppendJxlsComment(IWorkbook wb, ISheet sheet, int rowIdx, int colIdx, string directive)
        {
            var row = sheet.GetRow(rowIdx) ?? sheet.CreateRow(rowIdx);
            var cell = row.GetCell(colIdx) ?? row.CreateCell(colIdx);

            string newText = directive;
            if (cell.CellComment != null)
            {
                string existing = cell.CellComment.String?.String ?? string.Empty;
                if (!string.IsNullOrWhiteSpace(existing))
                {
                    newText = existing.TrimEnd() + "\n" + directive;
                }
                cell.RemoveCellComment();
            }

            var factory = wb.GetCreationHelper();
            var drawing = sheet.CreateDrawingPatriarch();
            var anchor = factory.CreateClientAnchor();
            anchor.Col1 = colIdx;
            anchor.Col2 = colIdx + 3;
            anchor.Row1 = rowIdx;
            anchor.Row2 = rowIdx + 2;

            var comment = drawing.CreateCellComment(anchor);
            comment.Author = "Jxls.Net";
            comment.String = factory.CreateRichTextString(newText);
            cell.CellComment = comment;
        }

        private static string BuildCSharpModelCode(List<ReverseEngineeredColumn> columns, ReverseEngineerOptions options)
        {
            var sb = new StringBuilder(1024);
            sb.AppendLine("using System;");
            sb.AppendLine("using System.Collections.Generic;");
            sb.AppendLine();
            sb.AppendLine($"namespace {options.Namespace}");
            sb.AppendLine("{");
            sb.AppendLine($"    public sealed class {options.ItemClassName}");
            sb.AppendLine("    {");
            foreach (var col in columns)
            {
                if (col.IsFormulaColumn) continue;
                string defaultInit = col.CSharpType == "string" ? " = string.Empty;" : "";
                sb.AppendLine($"        public {col.CSharpType} {col.PropertyName} {{ get; set; }}{defaultInit}");
            }
            sb.AppendLine("    }");
            sb.AppendLine();
            string itemsProp = ToPascalIdentifier(options.ItemsVariableName, "Items");
            sb.AppendLine("    public sealed class ReportContext");
            sb.AppendLine("    {");
            sb.AppendLine($"        public List<{options.ItemClassName}> {itemsProp} {{ get; set; }} = new List<{options.ItemClassName}>();");
            sb.AppendLine("    }");
            sb.AppendLine("}");
            return sb.ToString();
        }

        private static string BuildSampleJson(
            ISheet sheet,
            List<ReverseEngineeredColumn> columns,
            int dataStartRow,
            int dataEndRow,
            string itemsVarName)
        {
            var sb = new StringBuilder(1024);
            sb.Append("{\"").Append(EscapeJson(itemsVarName)).Append("\":[");
            bool firstRow = true;
            for (int r = dataStartRow; r <= dataEndRow; r++)
            {
                var row = sheet.GetRow(r);
                if (row == null) continue;
                if (!firstRow) sb.Append(',');
                firstRow = false;
                sb.Append('{');
                bool firstCol = true;
                foreach (var col in columns)
                {
                    if (col.IsFormulaColumn) continue;
                    if (!firstCol) sb.Append(',');
                    firstCol = false;
                    sb.Append('"').Append(EscapeJson(col.PropertyName)).Append("\":");
                    var cell = row.GetCell(col.ColumnIndex);
                    AppendJsonValue(sb, cell);
                }
                sb.Append('}');
            }
            sb.Append("]}");
            return sb.ToString();
        }

        private static void AppendJsonValue(StringBuilder sb, ICell? cell)
        {
            if (cell == null || cell.CellType == CellType.Blank)
            {
                sb.Append("null");
                return;
            }
            switch (cell.CellType)
            {
                case CellType.Boolean:
                    sb.Append(cell.BooleanCellValue ? "true" : "false");
                    break;
                case CellType.Numeric:
                    if (DateUtil.IsCellDateFormatted(cell) && cell.DateCellValue.HasValue)
                    {
                        sb.Append('"').Append(cell.DateCellValue.Value.ToString("O", CultureInfo.InvariantCulture)).Append('"');
                    }
                    else
                    {
                        sb.Append(cell.NumericCellValue.ToString("G15", CultureInfo.InvariantCulture));
                    }
                    break;
                default:
                    sb.Append('"').Append(EscapeJson(GetCellText(cell))).Append('"');
                    break;
            }
        }

        private static string GetCellText(ICell? cell)
        {
            if (cell == null) return string.Empty;
            return cell.CellType switch
            {
                CellType.String => cell.StringCellValue ?? string.Empty,
                CellType.Numeric => cell.NumericCellValue.ToString(CultureInfo.InvariantCulture),
                CellType.Boolean => cell.BooleanCellValue ? "true" : "false",
                CellType.Formula => cell.CellFormula ?? string.Empty,
                _ => string.Empty
            };
        }

        private static string ToPascalIdentifier(string raw, string fallback)
        {
            if (string.IsNullOrWhiteSpace(raw)) return fallback;
            var parts = Regex.Split(raw.Trim(), @"[^A-Za-z0-9]+")
                .Where(p => !string.IsNullOrEmpty(p))
                .ToList();
            if (parts.Count == 0) return fallback;

            var sb = new StringBuilder();
            foreach (var part in parts)
            {
                sb.Append(char.ToUpperInvariant(part[0]));
                if (part.Length > 1) sb.Append(part.Substring(1));
            }
            string id = sb.ToString();
            if (char.IsDigit(id[0])) id = "_" + id;
            return id;
        }

        private static string EscapeJson(string s)
        {
            var sb = new StringBuilder(s.Length);
            foreach (char ch in s)
            {
                switch (ch)
                {
                    case '"': sb.Append("\\\""); break;
                    case '\\': sb.Append("\\\\"); break;
                    case '\r': sb.Append("\\r"); break;
                    case '\n': sb.Append("\\n"); break;
                    case '\t': sb.Append("\\t"); break;
                    default: sb.Append(ch); break;
                }
            }
            return sb.ToString();
        }

        private static byte[] ReadAllBytes(Stream stream)
        {
            if (stream.CanSeek) stream.Position = 0;
            using var ms = new MemoryStream();
            stream.CopyTo(ms);
            return ms.ToArray();
        }
    }
}
