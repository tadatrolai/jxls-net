using System;
using System.Collections.Generic;
using System.IO;
using System.Text.RegularExpressions;
using Jxls.Area;
using Jxls.Common;
using Jxls.Npoi.Template;
using Jxls.Transform.Npoi;
using NPOI.SS.UserModel;
using NPOI.SS.Util;
using NPOI.XSSF.UserModel;

namespace Jxls.Command.Npoi
{
    /// <summary>
    /// Smart Document Assembly command (<c>jx:include</c>) that embeds a reusable sub-template <c>.xlsx</c>
    /// block (header, footer, legal terms, or sub-report) into the target worksheet at the command's position.
    /// Copies cell values (evaluating <c>${expr}</c>), styles, merged regions, row heights, and column widths,
    /// with built-in recursion depth protection (<see cref="MaxIncludeDepth"/>) and path-traversal enforcement.
    /// Usage in Excel cell comment:
    /// <c>jx:include(template="header.xlsx" sheet="Header" area="A1:D3" lastCell="D3")</c>.
    /// </summary>
    public class IncludeCommand : AbstractCommand
    {
        public const string CommandName = "include";
        public const int MaxIncludeDepth = 8;

        private const string DepthContextKey = "__jxls_includeDepth";
        private static readonly Regex ExprRegex = new(@"\$\{([^}]+)\}", RegexOptions.Compiled);

        private IArea? _area;

        /// <summary>Logical name or relative path of the sub-template <c>.xlsx</c> (or expression resolving to a string).</summary>
        public string? Template { get; set; }

        /// <summary>Optional sheet name inside the sub-template. Defaults to the first sheet (index 0).</summary>
        public string? Sheet { get; set; }

        /// <summary>Optional A1 range inside the sub-template (e.g. <c>"A1:E4"</c>). Defaults to the used range.</summary>
        public string? Area { get; set; }

        /// <summary>Optional boolean condition; when false, the include is skipped.</summary>
        public string? Condition { get; set; }

        public override string Name => CommandName;

        public override ICommand AddArea(IArea area)
        {
            if (area == null) return this;
            if (AreaList.Count > 0)
            {
                throw new JxlsException("You can add only a single area to 'include' command");
            }
            _area = area;
            return base.AddArea(area);
        }

        public override Size ApplyAt(CellRef cellRef, IContext context)
        {
            IArea area = _area ?? throw new InvalidOperationException("No area is defined for include command");

            if (!string.IsNullOrWhiteSpace(Condition) && !context.IsConditionTrue(Condition!))
            {
                return Size.ZeroSize;
            }

            if (area.Transformer is not NpoiTransformer transformer || transformer.Workbook == null || string.IsNullOrEmpty(cellRef.SheetName))
            {
                return area.ApplyAt(cellRef, context);
            }

            int depth = 0;
            object? depthObj = context.GetVar(DepthContextKey);
            if (depthObj is int existingDepth)
            {
                depth = existingDepth;
            }

            if (depth >= MaxIncludeDepth)
            {
                throw new JxlsException($"Maximum jx:include nesting depth ({MaxIncludeDepth}) exceeded for template '{Template}'.");
            }

            string templateName = ResolveStringParam(Template, context);
            if (string.IsNullOrWhiteSpace(templateName))
            {
                throw new JxlsException("jx:include requires a non-empty 'template' attribute.");
            }

            var resolver = transformer.SubTemplateResolver ?? context.GetVar(SubTemplateResolver.ContextKey) as ISubTemplateResolver;
            if (resolver == null)
            {
                throw new JxlsException("No ISubTemplateResolver configured. Call .WithSubTemplateResolver(...) on JxlsNpoiTemplateFillerBuilder.");
            }

            ISheet? targetSheet = transformer.Workbook.GetSheet(cellRef.SheetName);
            if (targetSheet == null)
            {
                return Size.ZeroSize;
            }

            context.PutVar(DepthContextKey, depth + 1);
            try
            {
                using Stream subStream = resolver.Resolve(templateName);
                using IWorkbook subWb = WorkbookFactory.Create(subStream);

                ISheet? srcSheet = string.IsNullOrWhiteSpace(Sheet)
                    ? (subWb.NumberOfSheets > 0 ? subWb.GetSheetAt(0) : null)
                    : subWb.GetSheet(ResolveStringParam(Sheet, context));

                if (srcSheet == null)
                {
                    throw new JxlsException($"Sub-template '{templateName}' does not contain sheet '{Sheet ?? "(index 0)"}'.");
                }

                (int startRow, int endRow, int startCol, int endCol) = ResolveSourceBounds(srcSheet, Area);
                if (endRow < startRow || endCol < startCol)
                {
                    return Size.ZeroSize;
                }

                var styleMap = new Dictionary<short, ICellStyle>();

                for (int sr = startRow; sr <= endRow; sr++)
                {
                    IRow? srcRow = srcSheet.GetRow(sr);
                    int dr = cellRef.Row + (sr - startRow);
                    IRow dstRow = targetSheet.GetRow(dr) ?? targetSheet.CreateRow(dr);

                    if (srcRow != null && srcRow.Height > 0)
                    {
                        dstRow.Height = srcRow.Height;
                    }

                    if (srcRow == null) continue;

                    for (int sc = startCol; sc <= endCol; sc++)
                    {
                        ICell? srcCell = srcRow.GetCell(sc);
                        if (srcCell == null) continue;

                        int dc = cellRef.Col + (sc - startCol);
                        ICell dstCell = dstRow.GetCell(dc) ?? dstRow.CreateCell(dc);

                        CopyCellValueWithEvaluation(srcCell, dstCell, context);

                        if (srcCell.CellStyle != null)
                        {
                            short srcStyleIdx = srcCell.CellStyle.Index;
                            if (!styleMap.TryGetValue(srcStyleIdx, out ICellStyle? clonedStyle))
                            {
                                clonedStyle = transformer.Workbook.CreateCellStyle();
                                try
                                {
                                    clonedStyle.CloneStyleFrom(srcCell.CellStyle);
                                }
                                catch
                                {
                                    // Best-effort style clone across different workbook implementations
                                }
                                styleMap[srcStyleIdx] = clonedStyle;
                            }
                            dstCell.CellStyle = clonedStyle;
                        }
                    }
                }

                // Copy column widths for included columns when target column still has default width
                for (int sc = startCol; sc <= endCol; sc++)
                {
                    int dc = cellRef.Col + (sc - startCol);
                    double srcWidth = srcSheet.GetColumnWidth(sc);
                    if (srcWidth > 0 && Math.Abs(targetSheet.GetColumnWidth(dc) - (targetSheet.DefaultColumnWidth * 256.0)) < 1.0)
                    {
                        targetSheet.SetColumnWidth(dc, (int)Math.Round(srcWidth));
                    }
                }

                // Copy merged regions that fall inside the included source bounds
                for (int m = 0; m < srcSheet.NumMergedRegions; m++)
                {
                    CellRangeAddress? mr = srcSheet.GetMergedRegion(m);
                    if (mr == null) continue;
                    if (mr.FirstRow >= startRow && mr.LastRow <= endRow &&
                        mr.FirstColumn >= startCol && mr.LastColumn <= endCol)
                    {
                        var shifted = new CellRangeAddress(
                            cellRef.Row + (mr.FirstRow - startRow),
                            cellRef.Row + (mr.LastRow - startRow),
                            cellRef.Col + (mr.FirstColumn - startCol),
                            cellRef.Col + (mr.LastColumn - startCol));
                        TryAddMergedRegion(targetSheet, shifted);
                    }
                }

                return new Size(endCol - startCol + 1, endRow - startRow + 1);
            }
            finally
            {
                context.PutVar(DepthContextKey, depth);
            }
        }

        private static string ResolveStringParam(string? raw, IContext context)
        {
            if (string.IsNullOrWhiteSpace(raw)) return string.Empty;
            string trimmed = raw!.Trim();
            if ((trimmed.StartsWith("'", StringComparison.Ordinal) && trimmed.EndsWith("'", StringComparison.Ordinal)) ||
                (trimmed.StartsWith("\"", StringComparison.Ordinal) && trimmed.EndsWith("\"", StringComparison.Ordinal)))
            {
                return trimmed.Substring(1, trimmed.Length - 2);
            }

            if (trimmed.Contains("${"))
            {
                return ExprRegex.Replace(trimmed, m => Convert.ToString(context.Evaluate(m.Groups[1].Value.Trim())) ?? string.Empty);
            }

            try
            {
                object? eval = context.Evaluate(trimmed);
                if (eval is string s && !string.IsNullOrEmpty(s))
                {
                    return s;
                }
            }
            catch
            {
                // Treat as literal template name
            }

            return trimmed;
        }

        private static void CopyCellValueWithEvaluation(ICell srcCell, ICell dstCell, IContext context)
        {
            switch (srcCell.CellType)
            {
                case CellType.String:
                    string text = srcCell.StringCellValue ?? string.Empty;
                    if (text.Contains("${"))
                    {
                        var singleMatch = ExprRegex.Match(text);
                        if (singleMatch.Success && singleMatch.Length == text.Length)
                        {
                            object? evaluated = context.Evaluate(singleMatch.Groups[1].Value.Trim());
                            SetTypedCellValue(dstCell, evaluated);
                        }
                        else
                        {
                            string interpolated = ExprRegex.Replace(text, m =>
                                Convert.ToString(context.Evaluate(m.Groups[1].Value.Trim())) ?? string.Empty);
                            dstCell.SetCellValue(interpolated);
                        }
                    }
                    else
                    {
                        dstCell.SetCellValue(text);
                    }
                    break;
                case CellType.Numeric:
                    dstCell.SetCellValue(srcCell.NumericCellValue);
                    break;
                case CellType.Boolean:
                    dstCell.SetCellValue(srcCell.BooleanCellValue);
                    break;
                case CellType.Formula:
                    dstCell.SetCellFormula(srcCell.CellFormula);
                    break;
                case CellType.Blank:
                    dstCell.SetBlank();
                    break;
            }
        }

        private static void SetTypedCellValue(ICell cell, object? value)
        {
            if (value == null)
            {
                cell.SetBlank();
                return;
            }
            switch (value)
            {
                case bool b:
                    cell.SetCellValue(b);
                    break;
                case byte or sbyte or short or ushort or int or uint or long or ulong or float or double or decimal:
                    cell.SetCellValue(Convert.ToDouble(value));
                    break;
                case DateTime dt:
                    cell.SetCellValue(dt);
                    break;
                default:
                    cell.SetCellValue(Convert.ToString(value) ?? string.Empty);
                    break;
            }
        }

        private static (int StartRow, int EndRow, int StartCol, int EndCol) ResolveSourceBounds(ISheet sheet, string? areaRef)
        {
            if (!string.IsNullOrWhiteSpace(areaRef))
            {
                var range = CellRangeAddress.ValueOf(areaRef!.Trim());
                return (range.FirstRow, range.LastRow, range.FirstColumn, range.LastColumn);
            }

            int minRow = int.MaxValue, maxRow = -1, minCol = int.MaxValue, maxCol = -1;
            for (int r = sheet.FirstRowNum; r <= sheet.LastRowNum; r++)
            {
                IRow? row = sheet.GetRow(r);
                if (row == null || row.LastCellNum <= 0) continue;
                if (r < minRow) minRow = r;
                if (r > maxRow) maxRow = r;
                if (row.FirstCellNum >= 0 && row.FirstCellNum < minCol) minCol = row.FirstCellNum;
                if (row.LastCellNum - 1 > maxCol) maxCol = row.LastCellNum - 1;
            }

            if (maxRow < 0 || maxCol < 0) return (0, -1, 0, -1);
            return (minRow, maxRow, minCol, maxCol);
        }

        private static void TryAddMergedRegion(ISheet sheet, CellRangeAddress region)
        {
            for (int i = 0; i < sheet.NumMergedRegions; i++)
            {
                CellRangeAddress? existing = sheet.GetMergedRegion(i);
                if (existing != null && existing.Intersects(region))
                {
                    return;
                }
            }
            sheet.AddMergedRegion(region);
        }
    }
}
