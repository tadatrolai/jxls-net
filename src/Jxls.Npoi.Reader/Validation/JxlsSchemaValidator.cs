using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.Linq;
using NPOI.SS.UserModel;
using NPOI.SS.Util;
using NPOI.XSSF.UserModel;

namespace Jxls.Npoi.Reader.Validation
{
    /// <summary>
    /// Validates incoming Excel workbooks against a declarative <see cref="ExcelSchemaContract"/>
    /// and optionally exports an annotated error workbook with red-highlighted invalid cells and
    /// Excel cell comments explaining each violation.
    /// </summary>
    public static class JxlsSchemaValidator
    {
        private static readonly DataFormatter Formatter = new(CultureInfo.InvariantCulture);

        /// <summary>
        /// Validates an Excel stream against <paramref name="contract"/>.
        /// </summary>
        public static SchemaValidationReport Validate(Stream xlsxStream, ExcelSchemaContract contract)
        {
            if (xlsxStream == null) throw new ArgumentNullException(nameof(xlsxStream));
            using var workbook = WorkbookFactory.Create(xlsxStream);
            return Validate(workbook, contract);
        }

        /// <summary>
        /// Validates an in-memory NPOI <see cref="IWorkbook"/> against <paramref name="contract"/>.
        /// </summary>
        public static SchemaValidationReport Validate(IWorkbook workbook, ExcelSchemaContract contract)
        {
            if (workbook == null) throw new ArgumentNullException(nameof(workbook));
            if (contract == null) throw new ArgumentNullException(nameof(contract));

            ISheet? sheet = string.IsNullOrWhiteSpace(contract.SheetName)
                ? (workbook.NumberOfSheets > 0 ? workbook.GetSheetAt(0) : null)
                : workbook.GetSheet(contract.SheetName);

            var errors = new List<SchemaValidationError>();
            if (sheet == null)
            {
                string missingName = contract.SheetName ?? "(Sheet 0)";
                errors.Add(new SchemaValidationError(missingName, 0, 0, "A1", "", "SheetExists", "", $"Worksheet '{missingName}' was not found."));
                return new SchemaValidationReport(missingName, 0, errors);
            }

            IRow? headerRow = sheet.GetRow(contract.HeaderRowIndex);
            var headerMap = new Dictionary<string, int>(StringComparer.OrdinalIgnoreCase);
            if (headerRow != null)
            {
                for (int c = headerRow.FirstCellNum; c < headerRow.LastCellNum; c++)
                {
                    if (c < 0) continue;
                    string h = ReadCellAsString(headerRow.GetCell(c)).Trim();
                    if (!string.IsNullOrEmpty(h) && !headerMap.ContainsKey(h))
                    {
                        headerMap[h] = c;
                    }
                }
            }

            // Pre-load foreign key reference sets
            var fkLookups = new Dictionary<SchemaColumnRuleBuilder, HashSet<string>>();
            foreach (var colRule in contract.Columns)
            {
                if (!headerMap.ContainsKey(colRule.HeaderName))
                {
                    if (contract.FailOnMissingColumns)
                    {
                        errors.Add(new SchemaValidationError(
                            sheet.SheetName,
                            contract.HeaderRowIndex,
                            0,
                            $"A{contract.HeaderRowIndex + 1}",
                            colRule.HeaderName,
                            "ColumnExists",
                            "",
                            $"Required column header '{colRule.HeaderName}' is missing."));
                    }
                    continue;
                }

                if (!string.IsNullOrEmpty(colRule.ForeignKeySheet) && !string.IsNullOrEmpty(colRule.ForeignKeyColumn))
                {
                    fkLookups[colRule] = LoadForeignKeySet(workbook, colRule.ForeignKeySheet!, colRule.ForeignKeyColumn!, colRule.ForeignKeyHeaderRowIndex);
                }
            }

            var uniqueTrackers = contract.Columns
                .Where(c => c.IsUnique)
                .ToDictionary(c => c, _ => new HashSet<string>(StringComparer.OrdinalIgnoreCase));

            int rowsValidated = 0;
            for (int r = contract.HeaderRowIndex + 1; r <= sheet.LastRowNum; r++)
            {
                IRow? row = sheet.GetRow(r);
                if (row == null || IsRowEmpty(row)) continue;
                rowsValidated++;

                foreach (var colRule in contract.Columns)
                {
                    if (!headerMap.TryGetValue(colRule.HeaderName, out int colIdx)) continue;

                    ICell? cell = row.GetCell(colIdx);
                    string raw = ReadCellAsString(cell).Trim();
                    string addr = new CellReference(r, colIdx).FormatAsString();

                    if (string.IsNullOrEmpty(raw))
                    {
                        if (colRule.IsRequired)
                        {
                            errors.Add(new SchemaValidationError(sheet.SheetName, r, colIdx, addr, colRule.HeaderName, "Required", raw, $"Column '{colRule.HeaderName}' is required."));
                        }
                        continue;
                    }

                    // Data type check
                    double numericVal = double.NaN;
                    bool hasNumeric = false;
                    switch (colRule.DataType)
                    {
                        case SchemaColumnType.Integer:
                            if (!long.TryParse(raw, NumberStyles.Integer, CultureInfo.InvariantCulture, out long intVal))
                            {
                                errors.Add(new SchemaValidationError(sheet.SheetName, r, colIdx, addr, colRule.HeaderName, "Integer", raw, $"Value '{raw}' is not a valid integer."));
                            }
                            else
                            {
                                numericVal = intVal;
                                hasNumeric = true;
                            }
                            break;
                        case SchemaColumnType.Decimal:
                            if (cell != null && cell.CellType == CellType.Numeric && !DateUtil.IsCellDateFormatted(cell))
                            {
                                numericVal = cell.NumericCellValue;
                                hasNumeric = true;
                            }
                            else if (double.TryParse(raw, NumberStyles.Float | NumberStyles.AllowThousands, CultureInfo.InvariantCulture, out double dblVal))
                            {
                                numericVal = dblVal;
                                hasNumeric = true;
                            }
                            else
                            {
                                errors.Add(new SchemaValidationError(sheet.SheetName, r, colIdx, addr, colRule.HeaderName, "Decimal", raw, $"Value '{raw}' is not a valid number."));
                            }
                            break;
                        case SchemaColumnType.Boolean:
                            if (!bool.TryParse(raw, out _) && raw != "0" && raw != "1")
                            {
                                errors.Add(new SchemaValidationError(sheet.SheetName, r, colIdx, addr, colRule.HeaderName, "Boolean", raw, $"Value '{raw}' is not a valid boolean."));
                            }
                            break;
                        case SchemaColumnType.Date:
                            bool isExcelDate = cell != null && cell.CellType == CellType.Numeric && DateUtil.IsCellDateFormatted(cell);
                            if (!isExcelDate && !DateTime.TryParse(raw, CultureInfo.InvariantCulture, DateTimeStyles.None, out _))
                            {
                                errors.Add(new SchemaValidationError(sheet.SheetName, r, colIdx, addr, colRule.HeaderName, "Date", raw, $"Value '{raw}' is not a valid date."));
                            }
                            break;
                    }

                    // Range check
                    if (hasNumeric)
                    {
                        if (colRule.MinValue.HasValue && numericVal < colRule.MinValue.Value)
                        {
                            errors.Add(new SchemaValidationError(sheet.SheetName, r, colIdx, addr, colRule.HeaderName, "Range", raw, $"Value {numericVal} is below minimum {colRule.MinValue.Value}."));
                        }
                        if (colRule.MaxValue.HasValue && numericVal > colRule.MaxValue.Value)
                        {
                            errors.Add(new SchemaValidationError(sheet.SheetName, r, colIdx, addr, colRule.HeaderName, "Range", raw, $"Value {numericVal} exceeds maximum {colRule.MaxValue.Value}."));
                        }
                    }

                    // Length check
                    if (colRule.MinLength.HasValue && raw.Length < colRule.MinLength.Value)
                    {
                        errors.Add(new SchemaValidationError(sheet.SheetName, r, colIdx, addr, colRule.HeaderName, "MinLength", raw, $"Length {raw.Length} is shorter than minimum {colRule.MinLength.Value}."));
                    }
                    if (colRule.MaxLength.HasValue && raw.Length > colRule.MaxLength.Value)
                    {
                        errors.Add(new SchemaValidationError(sheet.SheetName, r, colIdx, addr, colRule.HeaderName, "MaxLength", raw, $"Length {raw.Length} exceeds maximum {colRule.MaxLength.Value}."));
                    }

                    // Regex check
                    if (colRule.CompiledRegex != null && !colRule.CompiledRegex.IsMatch(raw))
                    {
                        errors.Add(new SchemaValidationError(sheet.SheetName, r, colIdx, addr, colRule.HeaderName, "Regex", raw, $"Value '{raw}' does not match pattern '{colRule.RegexPattern}'."));
                    }

                    // Allowed values check
                    if (colRule.AllowedValuesSet != null && !colRule.AllowedValuesSet.Contains(raw))
                    {
                        errors.Add(new SchemaValidationError(sheet.SheetName, r, colIdx, addr, colRule.HeaderName, "AllowedValues", raw, $"Value '{raw}' is not in the allowed set."));
                    }

                    // Unique check
                    if (uniqueTrackers.TryGetValue(colRule, out var seen) && !seen.Add(raw))
                    {
                        errors.Add(new SchemaValidationError(sheet.SheetName, r, colIdx, addr, colRule.HeaderName, "Unique", raw, $"Duplicate value '{raw}' in unique column '{colRule.HeaderName}'."));
                    }

                    // Foreign Key check
                    if (fkLookups.TryGetValue(colRule, out var fkSet) && !fkSet.Contains(raw))
                    {
                        errors.Add(new SchemaValidationError(sheet.SheetName, r, colIdx, addr, colRule.HeaderName, "ForeignKey", raw, $"Value '{raw}' does not exist in '{colRule.ForeignKeySheet}.{colRule.ForeignKeyColumn}'."));
                    }

                    // Custom predicate
                    if (colRule.CustomPredicate != null && !colRule.CustomPredicate(raw))
                    {
                        errors.Add(new SchemaValidationError(sheet.SheetName, r, colIdx, addr, colRule.HeaderName, "Custom", raw, colRule.CustomErrorMessage ?? "Custom validation failed."));
                    }
                }
            }

            return new SchemaValidationReport(sheet.SheetName, rowsValidated, errors);
        }

        /// <summary>
        /// Validates <paramref name="inputXlsx"/> against <paramref name="contract"/> and writes an annotated
        /// copy to <paramref name="annotatedOutputXlsx"/> with red-highlighted invalid cells and explanatory cell comments.
        /// </summary>
        public static SchemaValidationReport ValidateAndAnnotate(Stream inputXlsx, ExcelSchemaContract contract, Stream annotatedOutputXlsx)
        {
            if (inputXlsx == null) throw new ArgumentNullException(nameof(inputXlsx));
            if (annotatedOutputXlsx == null) throw new ArgumentNullException(nameof(annotatedOutputXlsx));

            using var workbook = WorkbookFactory.Create(inputXlsx);
            var report = Validate(workbook, contract);
            AnnotateWorkbook(workbook, report);
            workbook.Write(annotatedOutputXlsx, leaveOpen: true);
            return report;
        }

        /// <summary>
        /// Highlights all invalid cells in <paramref name="workbook"/> with a red fill and attaches Excel comments.
        /// </summary>
        public static void AnnotateWorkbook(IWorkbook workbook, SchemaValidationReport report)
        {
            if (workbook == null) throw new ArgumentNullException(nameof(workbook));
            if (report == null || report.IsValid) return;

            var errorStyle = workbook.CreateCellStyle();
            errorStyle.FillForegroundColor = IndexedColors.Rose.Index;
            errorStyle.FillPattern = FillPattern.SolidForeground;
            var errorFont = workbook.CreateFont();
            errorFont.Color = IndexedColors.DarkRed.Index;
            errorFont.IsBold = true;
            errorStyle.SetFont(errorFont);

            var grouped = report.Errors.GroupBy(e => (e.SheetName, e.RowIndex, e.ColumnIndex));
            var helper = workbook.GetCreationHelper();
            var drawingCache = new Dictionary<ISheet, IDrawing<IShape>>();

            foreach (var grp in grouped)
            {
                ISheet? sheet = workbook.GetSheet(grp.Key.SheetName);
                if (sheet == null) continue;

                IRow row = sheet.GetRow(grp.Key.RowIndex) ?? sheet.CreateRow(grp.Key.RowIndex);
                ICell cell = row.GetCell(grp.Key.ColumnIndex) ?? row.CreateCell(grp.Key.ColumnIndex);
                cell.CellStyle = errorStyle;

                if (!drawingCache.TryGetValue(sheet, out IDrawing<IShape>? drawing))
                {
                    drawing = sheet.CreateDrawingPatriarch();
                    drawingCache[sheet] = drawing;
                }

                string commentText = string.Join("\n", grp.Select(e => $"• [{e.Rule}] {e.Message}"));
                cell.RemoveCellComment();

                IClientAnchor anchor = helper.CreateClientAnchor();
                anchor.Col1 = grp.Key.ColumnIndex;
                anchor.Col2 = grp.Key.ColumnIndex + 3;
                anchor.Row1 = grp.Key.RowIndex;
                anchor.Row2 = grp.Key.RowIndex + Math.Min(6, grp.Count() + 2);

                IComment comment = drawing.CreateCellComment(anchor);
                comment.Author = "JxlsSchemaValidator";
                comment.String = helper.CreateRichTextString(commentText);
                cell.CellComment = comment;
            }
        }

        private static HashSet<string> LoadForeignKeySet(IWorkbook workbook, string refSheetName, string refColumnHeader, int headerRowIndex)
        {
            var set = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            ISheet? refSheet = workbook.GetSheet(refSheetName);
            if (refSheet == null) return set;

            IRow? headerRow = refSheet.GetRow(headerRowIndex);
            if (headerRow == null) return set;

            int refColIdx = -1;
            for (int c = headerRow.FirstCellNum; c < headerRow.LastCellNum; c++)
            {
                if (c < 0) continue;
                if (string.Equals(ReadCellAsString(headerRow.GetCell(c)).Trim(), refColumnHeader, StringComparison.OrdinalIgnoreCase))
                {
                    refColIdx = c;
                    break;
                }
            }
            if (refColIdx < 0) return set;

            for (int r = headerRowIndex + 1; r <= refSheet.LastRowNum; r++)
            {
                ICell? cell = refSheet.GetRow(r)?.GetCell(refColIdx);
                string val = ReadCellAsString(cell).Trim();
                if (!string.IsNullOrEmpty(val))
                {
                    set.Add(val);
                }
            }
            return set;
        }

        private static string ReadCellAsString(ICell? cell)
        {
            if (cell == null) return string.Empty;
            try
            {
                if (cell.CellType == CellType.String) return cell.StringCellValue ?? string.Empty;
                return Formatter.FormatCellValue(cell) ?? string.Empty;
            }
            catch
            {
                return cell.ToString() ?? string.Empty;
            }
        }

        private static bool IsRowEmpty(IRow row)
        {
            if (row.LastCellNum <= 0) return true;
            for (int c = row.FirstCellNum; c < row.LastCellNum; c++)
            {
                if (c < 0) continue;
                if (!string.IsNullOrWhiteSpace(ReadCellAsString(row.GetCell(c)))) return false;
            }
            return true;
        }
    }
}
