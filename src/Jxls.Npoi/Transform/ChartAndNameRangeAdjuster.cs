using System;
using System.IO;
using System.Linq;
using System.Text.RegularExpressions;
using System.Xml.Linq;
using Jxls.Common;
using Jxls.Logging;
using NPOI.XSSF.UserModel;

namespace Jxls.Transform.Npoi
{
    /// <summary>
    /// Helper that expands Excel chart series formulas (<c>&lt;c:f&gt;</c>) and named ranges (<c>IName</c>)
    /// when a template area grows vertically during <c>jx:each</c>.
    /// Works across all OOXML chart types (Bar, Line, Pie, Area, Scatter, Combo, etc.) by updating the chart part XML.
    /// </summary>
    public static class ChartAndNameRangeAdjuster
    {
        private static readonly XNamespace ChartNs = "http://schemas.openxmlformats.org/drawingml/2006/chart";

        // Matches: optional 'Sheet Name'! or SheetName! followed by optional $Col$Row : $Col$Row
        private static readonly Regex SheetRangeRegex = new(
            @"^(?:(?:'((?:[^']|'')+)'|([^'!]+))!)?(\$?)([A-Z]+)(\$?)(\d+):(\$?)([A-Z]+)(\$?)(\d+)$",
            RegexOptions.Compiled | RegexOptions.IgnoreCase);

        public static void AdjustNamedRanges(NPOI.SS.UserModel.IWorkbook workbook, CellRef refCell, Size size, IJxlsLogger logger)
        {
            if (size.Height <= 0 || string.IsNullOrEmpty(refCell.SheetName))
            {
                return;
            }

            try
            {
                var names = workbook.GetAllNames();
                if (names == null || names.Count == 0)
                {
                    return;
                }

                foreach (var name in names)
                {
                    string formula = name.RefersToFormula;
                    if (string.IsNullOrWhiteSpace(formula))
                    {
                        continue;
                    }

                    string? updated = TryExpandRangeFormula(formula, refCell, size, defaultSheetName: null);
                    if (updated != null && !string.Equals(updated, formula, StringComparison.Ordinal))
                    {
                        name.RefersToFormula = updated;
                    }
                }
            }
            catch (Exception ex)
            {
                logger.Warn(ex, $"Unable to adjust named ranges for ref '{refCell}'");
            }
        }

        public static void AdjustChartRanges(XSSFSheet xssfSheet, CellRef refCell, Size size, IJxlsLogger logger)
        {
            if (size.Height <= 0 || string.IsNullOrEmpty(refCell.SheetName))
            {
                return;
            }

            try
            {
                foreach (var rel in xssfSheet.GetRelations())
                {
                    if (rel is not XSSFDrawing drawing)
                    {
                        continue;
                    }

                    var charts = drawing.GetCharts();
                    if (charts == null || charts.Count == 0)
                    {
                        continue;
                    }

                    foreach (var chart in charts)
                    {
                        var part = chart.GetPackagePart();
                        if (part == null)
                        {
                            continue;
                        }

                        XDocument doc;
                        using (var input = part.GetInputStream())
                        {
                            doc = XDocument.Load(input, LoadOptions.PreserveWhitespace);
                        }

                        bool modified = false;
                        foreach (var formulaElem in doc.Descendants(ChartNs + "f"))
                        {
                            string text = formulaElem.Value?.Trim() ?? string.Empty;
                            if (string.IsNullOrEmpty(text))
                            {
                                continue;
                            }

                            string? updated = TryExpandRangeFormula(text, refCell, size, defaultSheetName: refCell.SheetName);
                            if (updated != null && !string.Equals(updated, text, StringComparison.Ordinal))
                            {
                                formulaElem.Value = updated;
                                modified = true;
                            }
                        }

                        if (modified)
                        {
                            using var output = part.GetOutputStream();
                            output.SetLength(0);
                            doc.Save(output, SaveOptions.DisableFormatting);
                        }
                    }
                }
            }
            catch (Exception ex)
            {
                logger.Warn(ex, $"Unable to adjust chart series ranges on sheet '{xssfSheet.SheetName}'");
            }
        }

        public static string? TryExpandRangeFormula(string formula, CellRef refCell, Size size, string? defaultSheetName)
        {
            string trimmed = formula.Trim();
            var match = SheetRangeRegex.Match(trimmed);
            if (!match.Success)
            {
                return null;
            }

            string? rawSheet = match.Groups[1].Success
                ? match.Groups[1].Value.Replace("''", "'")
                : match.Groups[2].Success
                    ? match.Groups[2].Value
                    : defaultSheetName;

            if (string.IsNullOrEmpty(rawSheet) ||
                !string.Equals(rawSheet, refCell.SheetName, StringComparison.OrdinalIgnoreCase))
            {
                return null;
            }

            string col1Dollar = match.Groups[3].Value;
            string col1Letters = match.Groups[4].Value.ToUpperInvariant();
            string row1Dollar = match.Groups[5].Value;
            int row1 = int.Parse(match.Groups[6].Value) - 1; // 0-based

            string col2Dollar = match.Groups[7].Value;
            string col2Letters = match.Groups[8].Value.ToUpperInvariant();
            string row2Dollar = match.Groups[9].Value;
            int row2 = int.Parse(match.Groups[10].Value) - 1; // 0-based

            int col1 = NPOI.SS.Util.CellReference.ConvertColStringToIndex(col1Letters);
            int col2 = NPOI.SS.Util.CellReference.ConvertColStringToIndex(col2Letters);

            var areaRef = new AreaRef(
                new CellRef(rawSheet, Math.Min(row1, row2), Math.Min(col1, col2)),
                new CellRef(rawSheet, Math.Max(row1, row2), Math.Max(col1, col2)));

            if (!areaRef.Contains(refCell))
            {
                return null;
            }

            int newLastRow = Math.Max(areaRef.LastCellRef.Row, refCell.Row + size.Height - 1);
            if (newLastRow == areaRef.LastCellRef.Row)
            {
                return null;
            }

            string sheetPrefix = match.Groups[1].Success
                ? $"'{match.Groups[1].Value}'!"
                : match.Groups[2].Success
                    ? $"{match.Groups[2].Value}!"
                    : string.Empty;

            return $"{sheetPrefix}{col1Dollar}{col1Letters}{row1Dollar}{row1 + 1}:{col2Dollar}{col2Letters}{row2Dollar}{newLastRow + 1}";
        }
    }
}
