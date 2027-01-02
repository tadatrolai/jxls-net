using System;
using System.Collections.Generic;
using System.Globalization;
using System.Runtime.CompilerServices;
using Jxls.Common;
using Jxls.Transform.Npoi;
using NPOI.SS.UserModel;
using NPOI.XSSF.Streaming;

namespace Jxls.Command.Npoi
{
    internal sealed class FormControlDefinition
    {
        public string SheetName { get; set; } = string.Empty;
        public int Row { get; set; }
        public int Col { get; set; }
        public string ControlType { get; set; } = "dropdown";
        public string? Name { get; set; }
        public string? Label { get; set; }
        public string? LinkedCell { get; set; }
        public string? ListRange { get; set; }
        public string? Options { get; set; }
        public string? Value { get; set; }
        public int Min { get; set; } = 0;
        public int Max { get; set; } = 100;
        public int Step { get; set; } = 1;
    }

    /// <summary>
    /// Built-in <c>jx:formControl</c> command that declares an interactive Excel Form Control
    /// (<c>dropdown</c>, <c>checkbox</c>, <c>radio</c>, <c>spin</c>, <c>scroll</c>, <c>textbox</c>, <c>button</c>)
    /// backed by native OOXML <c>xl/ctrlProps/ctrlPropN.xml</c> metadata and compatible with
    /// interactive PDF AcroForm export (<c>PdfExportOptions.EnableAcroForm = true</c>).
    /// <example>
    /// <c>jx:formControl(type="dropdown" name="Status" options="Open,InProgress,Closed" value="${item.Status}" linkedCell="C2" lastCell="B2")</c>
    /// </example>
    /// </summary>
    public class FormControlCommand : AbstractCommand
    {
        public const string CommandName = "formControl";

        internal static readonly ConditionalWeakTable<IWorkbook, List<FormControlDefinition>> WorkbookFormControls = new();

        public override string Name => CommandName;

        /// <summary>Control type: <c>dropdown</c>, <c>checkbox</c>, <c>radio</c>, <c>spin</c>, <c>scroll</c>, <c>textbox</c>, or <c>button</c>.</summary>
        public string Type { get; set; } = "dropdown";

        /// <summary>Optional control/field name (used as AcroForm <c>/T</c> name in PDF export).</summary>
        public string? ControlName { get; set; }

        /// <summary>Optional display label or caption.</summary>
        public string? Label { get; set; }

        /// <summary>Optional linked cell address (e.g. <c>"C2"</c>). Defaults to the command cell itself.</summary>
        public string? LinkedCell { get; set; }

        /// <summary>Optional cell range for dropdown list items (e.g. <c>"E1:E5"</c>).</summary>
        public string? ListRange { get; set; }

        /// <summary>Optional comma-separated inline options for dropdown controls (e.g. <c>"Open,Closed"</c>).</summary>
        public string? Options { get; set; }

        /// <summary>Optional initial value or expression (e.g. <c>"${item.Status}"</c>).</summary>
        public string? Value { get; set; }

        /// <summary>Minimum value for <c>spin</c>/<c>scroll</c> controls. Defaults to <c>"0"</c>.</summary>
        public string Min { get; set; } = "0";

        /// <summary>Maximum value for <c>spin</c>/<c>scroll</c> controls. Defaults to <c>"100"</c>.</summary>
        public string Max { get; set; } = "100";

        /// <summary>Step increment for <c>spin</c>/<c>scroll</c> controls. Defaults to <c>"1"</c>.</summary>
        public string Step { get; set; } = "1";

        public override Size ApplyAt(CellRef cellRef, IContext context)
        {
            if (AreaList.Count == 0)
            {
                return Size.ZeroSize;
            }

            var area = AreaList[0];
            var size = area.ApplyAt(cellRef, context);

            if (area.Transformer is not NpoiTransformer npoiTransformer)
            {
                return size;
            }

            var workbook = npoiTransformer.Workbook;
            var targetWb = workbook is SXSSFWorkbook sxssf ? (IWorkbook)sxssf.XssfWorkbook : workbook;

            string? resolvedValue = EvaluateString(Value, context);
            string? resolvedOptions = EvaluateString(Options, context);
            string? resolvedLabel = EvaluateString(Label, context);

            var sheet = workbook.GetSheet(cellRef.SheetName);
            if (sheet != null && !string.IsNullOrEmpty(resolvedValue))
            {
                var row = sheet.GetRow(cellRef.Row) ?? sheet.CreateRow(cellRef.Row);
                var cell = row.GetCell(cellRef.Col) ?? row.CreateCell(cellRef.Col);
                string t = (Type ?? "dropdown").Trim().ToLowerInvariant();
                if (t == "checkbox" || t == "radio")
                {
                    bool isChecked = string.Equals(resolvedValue, "true", StringComparison.OrdinalIgnoreCase) ||
                                     resolvedValue == "1" ||
                                     string.Equals(resolvedValue, "yes", StringComparison.OrdinalIgnoreCase);
                    cell.SetCellValue(isChecked ? "☑" : "☐");
                }
                else
                {
                    cell.SetCellValue(resolvedValue);
                }
            }

            var list = WorkbookFormControls.GetOrCreateValue(targetWb);
            lock (list)
            {
                list.Add(new FormControlDefinition
                {
                    SheetName = cellRef.SheetName ?? string.Empty,
                    Row = cellRef.Row,
                    Col = cellRef.Col,
                    ControlType = (Type ?? "dropdown").Trim().ToLowerInvariant(),
                    Name = !string.IsNullOrWhiteSpace(ControlName) ? ControlName!.Trim() : null,
                    Label = resolvedLabel,
                    LinkedCell = LinkedCell?.Trim(),
                    ListRange = ListRange?.Trim(),
                    Options = resolvedOptions,
                    Value = resolvedValue,
                    Min = ParseInt(Min, 0),
                    Max = ParseInt(Max, 100),
                    Step = ParseInt(Step, 1)
                });
            }

            return size;
        }

        private static string? EvaluateString(string? raw, IContext context)
        {
            if (string.IsNullOrWhiteSpace(raw)) return null;
            string trimmed = raw!.Trim();
            if (trimmed.StartsWith("${", StringComparison.Ordinal) && trimmed.EndsWith("}", StringComparison.Ordinal))
            {
                string expr = trimmed.Substring(2, trimmed.Length - 3).Trim();
                return context.Evaluate(expr)?.ToString();
            }
            return trimmed;
        }

        private static int ParseInt(string? raw, int fallback)
            => int.TryParse(raw?.Trim(), NumberStyles.Integer, CultureInfo.InvariantCulture, out int v) ? v : fallback;
    }
}
