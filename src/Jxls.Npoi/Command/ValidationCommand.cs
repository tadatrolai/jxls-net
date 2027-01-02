using System;
using System.Collections;
using System.Collections.Generic;
using System.Globalization;
using System.Runtime.CompilerServices;
using System.Text.RegularExpressions;
using Jxls.Area;
using Jxls.Common;
using Jxls.Transform.Npoi;
using NPOI.SS.UserModel;
using NPOI.SS.Util;

namespace Jxls.Command.Npoi
{
    /// <summary>
    /// Attaches dynamic Excel Data Validation (dropdown lists, cascading <c>INDIRECT</c> lists, numeric/date/text-length
    /// constraints, custom formulas) evaluated from context expressions.
    /// Automatically spills long dropdown lists (&gt; 255 characters) into a hidden <c>_jxls_dv</c> sheet so Excel
    /// never truncates or rejects the validation rule.
    /// Usage: <c>jx:validation(type="list" items="statuses" promptTitle="Status" errorMessage="Pick a valid status" lastCell="C2")</c>.
    /// </summary>
    public class ValidationCommand : AbstractCommand
    {
        public const string CommandName = "validation";

        private static readonly ConditionalWeakTable<IWorkbook, HiddenListRegistry> ListRegistries = new();
        private static readonly Regex RelativeCellRefRegex = new(@"(?<![A-Za-z0-9_!])(\$?[A-Za-z]{1,3})(\d+)(?!\s*\()", RegexOptions.Compiled);

        private IArea? _area;

        /// <summary>Validation type: <c>list</c>, <c>whole</c>, <c>decimal</c>, <c>date</c>, <c>textLength</c>, <c>custom</c>.</summary>
        public string Type { get; set; } = "list";

        /// <summary>Expression evaluating to an <see cref="IEnumerable"/> or comma-separated string for list dropdowns.</summary>
        public string? Items { get; set; }

        /// <summary>Formula constraint (e.g. <c>=INDIRECT(A2)</c>, <c>=Lists!$A$1:$A$10</c>, or custom boolean formula).</summary>
        public string? Formula { get; set; }

        /// <summary>Minimum bound for numeric/date/textLength validations.</summary>
        public string? Min { get; set; }

        /// <summary>Maximum bound for numeric/date/textLength validations.</summary>
        public string? Max { get; set; }

        /// <summary>Operator: <c>between</c>, <c>notBetween</c>, <c>equal</c>, <c>notEqual</c>, <c>greaterThan</c>, <c>lessThan</c>, <c>greaterOrEqual</c>, <c>lessOrEqual</c>.</summary>
        public string? Operator { get; set; }

        /// <summary>Whether empty cells are allowed (<c>true</c> by default).</summary>
        public string? AllowBlank { get; set; }

        public string? PromptTitle { get; set; }
        public string? PromptText { get; set; }
        public string? ErrorTitle { get; set; }
        public string? ErrorMessage { get; set; }
        public string? ErrorStyle { get; set; }

        public override string Name => CommandName;

        public override ICommand AddArea(IArea area)
        {
            if (area == null) return this;
            if (AreaList.Count > 0)
            {
                throw new JxlsException("You can add only a single area to 'validation' command");
            }
            _area = area;
            return base.AddArea(area);
        }

        public override Size ApplyAt(CellRef cellRef, IContext context)
        {
            IArea area = _area ?? throw new InvalidOperationException("No area is defined for validation command");
            Size size = area.ApplyAt(cellRef, context);

            if (area.Transformer is not NpoiTransformer transformer || string.IsNullOrEmpty(cellRef.SheetName))
            {
                return size;
            }

            ISheet? sheet = transformer.Workbook.GetSheet(cellRef.SheetName);
            if (sheet == null) return size;

            IDataValidationHelper helper = sheet.GetDataValidationHelper();
            IDataValidationConstraint? constraint = BuildConstraint(transformer.Workbook, helper, area, cellRef, context);
            if (constraint == null) return size;

            int endRow = cellRef.Row + Math.Max(1, size.Height) - 1;
            int endCol = cellRef.Col + Math.Max(1, size.Width) - 1;
            var regions = new CellRangeAddressList(cellRef.Row, endRow, cellRef.Col, endCol);

            IDataValidation validation = helper.CreateValidation(constraint, regions);
            validation.EmptyCellAllowed = !string.Equals(AllowBlank?.Trim(), "false", StringComparison.OrdinalIgnoreCase);

            if (string.Equals(Type, "list", StringComparison.OrdinalIgnoreCase))
            {
                validation.SuppressDropDownArrow = true; // NPOI/XSSF quirk: true displays the dropdown arrow in Excel
            }

            if (!string.IsNullOrWhiteSpace(PromptTitle) || !string.IsNullOrWhiteSpace(PromptText))
            {
                validation.ShowPromptBox = true;
                validation.CreatePromptBox(PromptTitle ?? string.Empty, PromptText ?? string.Empty);
            }

            if (!string.IsNullOrWhiteSpace(ErrorTitle) || !string.IsNullOrWhiteSpace(ErrorMessage))
            {
                validation.ShowErrorBox = true;
                validation.CreateErrorBox(ErrorTitle ?? "Invalid Input", ErrorMessage ?? "Value does not match validation rules.");
                validation.ErrorStyle = ParseErrorStyle(ErrorStyle);
            }

            sheet.AddValidationData(validation);
            return size;
        }

        private IDataValidationConstraint? BuildConstraint(
            IWorkbook workbook,
            IDataValidationHelper helper,
            IArea area,
            CellRef targetCellRef,
            IContext context)
        {
            string typeNorm = (Type ?? "list").Trim().ToLowerInvariant();
            int rowDelta = targetCellRef.Row - area.StartCellRef.Row;

            if (typeNorm == "list")
            {
                if (!string.IsNullOrWhiteSpace(Formula))
                {
                    string adjusted = AdjustFormulaRowRefs(Formula!.Trim(), rowDelta);
                    return helper.CreateFormulaListConstraint(adjusted);
                }

                var items = ResolveListItems(Items, context);
                if (items.Count == 0) return null;

                int joinedLen = 0;
                for (int i = 0; i < items.Count; i++)
                {
                    joinedLen += items[i].Length + (i > 0 ? 1 : 0);
                }

                // Excel hard limit for inline explicit list constraints is 255 characters
                if (joinedLen <= 250)
                {
                    return helper.CreateExplicitListConstraint(items.ToArray());
                }

                string rangeFormula = SpillToHiddenSheet(workbook, items);
                return helper.CreateFormulaListConstraint(rangeFormula);
            }

            if (typeNorm == "custom")
            {
                if (string.IsNullOrWhiteSpace(Formula)) return null;
                string adjusted = AdjustFormulaRowRefs(Formula!.Trim(), rowDelta);
                return helper.CreateCustomConstraint(adjusted);
            }

            int op = ParseOperator(Operator, Min, Max);
            string f1 = EvaluateBound(Min, context) ?? "0";
            string f2 = EvaluateBound(Max, context) ?? f1;

            return typeNorm switch
            {
                "whole" or "integer" => helper.CreateintConstraint(op, f1, f2),
                "decimal" => helper.CreateDecimalConstraint(op, f1, f2),
                "date" => helper.CreateDateConstraint(op, f1, f2, "yyyy-MM-dd"),
                "textlength" => helper.CreateTextLengthConstraint(op, f1, f2),
                _ => null
            };
        }

        private static List<string> ResolveListItems(string? expr, IContext context)
        {
            var result = new List<string>();
            if (string.IsNullOrWhiteSpace(expr)) return result;

            object? evaluated = null;
            try
            {
                evaluated = context.Evaluate(expr!.Trim());
            }
            catch
            {
                evaluated = expr!.Trim();
            }

            if (evaluated is string s)
            {
                foreach (var part in s.Split(new[] { ',' }, StringSplitOptions.RemoveEmptyEntries))
                {
                    string trimmed = part.Trim();
                    if (trimmed.Length > 0) result.Add(trimmed);
                }
            }
            else if (evaluated is IEnumerable enumerable)
            {
                foreach (var item in enumerable)
                {
                    string? text = item?.ToString()?.Trim();
                    if (!string.IsNullOrEmpty(text)) result.Add(text!);
                }
            }
            return result;
        }

        private static string SpillToHiddenSheet(IWorkbook workbook, List<string> items)
        {
            var registry = ListRegistries.GetOrCreateValue(workbook);
            string key = string.Join("\u001F", items);
            if (registry.RangeByKey.TryGetValue(key, out string? cachedRange))
            {
                return cachedRange;
            }

            const string sheetName = "_jxls_dv";
            ISheet? dvSheet = workbook.GetSheet(sheetName);
            if (dvSheet == null)
            {
                dvSheet = workbook.CreateSheet(sheetName);
                int idx = workbook.GetSheetIndex(dvSheet);
                workbook.SetSheetHidden(idx, SheetVisibility.Hidden);
            }

            int col = registry.NextColumn++;
            for (int r = 0; r < items.Count; r++)
            {
                IRow row = dvSheet.GetRow(r) ?? dvSheet.CreateRow(r);
                row.CreateCell(col).SetCellValue(items[r]);
            }

            string colLetter = CellReference.ConvertNumToColString(col);
            string formula = $"'{sheetName}'!${colLetter}$1:${colLetter}${items.Count}";
            registry.RangeByKey[key] = formula;
            return formula;
        }

        private static string AdjustFormulaRowRefs(string formula, int rowDelta)
        {
            if (rowDelta == 0) return formula;
            return RelativeCellRefRegex.Replace(formula, match =>
            {
                string colPart = match.Groups[1].Value;
                if (int.TryParse(match.Groups[2].Value, NumberStyles.Integer, CultureInfo.InvariantCulture, out int rowNum))
                {
                    // Skip absolute row refs (preceded by $)
                    int idx = match.Index + colPart.Length;
                    if (idx > 0 && formula[idx - 1] == '$')
                    {
                        return match.Value;
                    }
                    int newRow = Math.Max(1, rowNum + rowDelta);
                    return colPart + newRow.ToString(CultureInfo.InvariantCulture);
                }
                return match.Value;
            });
        }

        private static string? EvaluateBound(string? expr, IContext context)
        {
            if (string.IsNullOrWhiteSpace(expr)) return null;
            string trimmed = expr!.Trim();
            try
            {
                object? val = context.Evaluate(trimmed);
                if (val is IFormattable fmt) return fmt.ToString(null, CultureInfo.InvariantCulture);
                return val?.ToString();
            }
            catch
            {
                return trimmed;
            }
        }

        private static int ParseOperator(string? op, string? min, string? max)
        {
            if (string.IsNullOrWhiteSpace(op))
            {
                if (!string.IsNullOrWhiteSpace(min) && !string.IsNullOrWhiteSpace(max)) return OperatorType.BETWEEN;
                if (!string.IsNullOrWhiteSpace(min)) return OperatorType.GREATER_OR_EQUAL;
                return OperatorType.LESS_OR_EQUAL;
            }

            return op!.Trim().ToLowerInvariant() switch
            {
                "between" => OperatorType.BETWEEN,
                "notbetween" => OperatorType.NOT_BETWEEN,
                "equal" => OperatorType.EQUAL,
                "notequal" => OperatorType.NOT_EQUAL,
                "greaterthan" => OperatorType.GREATER_THAN,
                "lessthan" => OperatorType.LESS_THAN,
                "greaterorequal" => OperatorType.GREATER_OR_EQUAL,
                "lessorequal" => OperatorType.LESS_OR_EQUAL,
                _ => OperatorType.BETWEEN
            };
        }

        private static int ParseErrorStyle(string? style)
        {
            return (style ?? "stop").Trim().ToLowerInvariant() switch
            {
                "warning" => ERRORSTYLE.WARNING,
                "info" or "information" => ERRORSTYLE.INFO,
                _ => ERRORSTYLE.STOP
            };
        }

        private sealed class HiddenListRegistry
        {
            public Dictionary<string, string> RangeByKey { get; } = new(StringComparer.Ordinal);
            public int NextColumn { get; set; }
        }
    }
}
