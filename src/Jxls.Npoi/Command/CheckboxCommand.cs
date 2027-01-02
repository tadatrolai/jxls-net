using System;
using System.Collections.Generic;
using System.Globalization;
using System.Runtime.CompilerServices;
using Jxls.Common;
using Jxls.Transform.Npoi;
using NPOI.SS.UserModel;
using NPOI.XSSF.Streaming;
using NPOI.XSSF.UserModel;

namespace Jxls.Command.Npoi
{
    /// <summary>
    /// Built-in <c>jx:checkbox</c> command that renders a styled boolean checkbox cell (<c>☑</c> / <c>☐</c>
    /// or custom symbols) with optional checked/unchecked colors, ensuring consistent rendering across
    /// Microsoft Excel, LibreOffice, HTML, SVG, and PDF exports.
    /// <example>
    /// <c>jx:checkbox(lastCell="E2" value="${item.IsApproved}" checkedText="☑" uncheckedText="☐" checkedColor="#16A34A" uncheckedColor="#9CA3AF")</c>
    /// </example>
    /// </summary>
    public class CheckboxCommand : AbstractCommand
    {
        public const string CommandName = "checkbox";

        private static readonly ConditionalWeakTable<IWorkbook, Dictionary<string, ICellStyle>> StyleCache = new();

        public override string Name => CommandName;

        /// <summary>Boolean expression or literal value (e.g. <c>"${item.IsApproved}"</c>).</summary>
        public string? Value { get; set; }

        /// <summary>Symbol rendered when true. Defaults to <c>"☑"</c>.</summary>
        public string CheckedText { get; set; } = "☑";

        /// <summary>Symbol rendered when false. Defaults to <c>"☐"</c>.</summary>
        public string UncheckedText { get; set; } = "☐";

        /// <summary>Optional hex font color when checked (default <c>"#16A34A"</c>).</summary>
        public string CheckedColor { get; set; } = "#16A34A";

        /// <summary>Optional hex font color when unchecked (default <c>"#9CA3AF"</c>).</summary>
        public string UncheckedColor { get; set; } = "#9CA3AF";

        /// <summary>When <c>"true"</c>, writes a native Excel boolean value (<c>TRUE</c>/<c>FALSE</c>) instead of glyph text.</summary>
        public string NativeBoolean { get; set; } = "false";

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

            bool isChecked = EvaluateBoolean(Value, context);
            bool useNativeBool = string.Equals(NativeBoolean?.Trim(), "true", StringComparison.OrdinalIgnoreCase);

            var workbook = npoiTransformer.Workbook;
            var sheet = workbook.GetSheet(cellRef.SheetName);
            if (sheet == null) return size;

            var row = sheet.GetRow(cellRef.Row) ?? sheet.CreateRow(cellRef.Row);
            var cell = row.GetCell(cellRef.Col) ?? row.CreateCell(cellRef.Col);

            if (useNativeBool)
            {
                cell.SetCellValue(isChecked);
            }
            else
            {
                cell.SetCellValue(isChecked ? CheckedText : UncheckedText);
            }

            string colorHex = isChecked ? CheckedColor : UncheckedColor;
            cell.CellStyle = GetOrCreateCheckboxStyle(workbook, cell.CellStyle, colorHex);

            return size;
        }

        private static ICellStyle GetOrCreateCheckboxStyle(IWorkbook workbook, ICellStyle? baseStyle, string colorHex)
        {
            var cacheWb = workbook is SXSSFWorkbook sxssf ? (IWorkbook)sxssf.XssfWorkbook : workbook;
            var cache = StyleCache.GetOrCreateValue(cacheWb);

            int baseIdx = baseStyle?.Index ?? -1;
            string key = $"{baseIdx}|{colorHex}";
            lock (cache)
            {
                if (cache.TryGetValue(key, out var existing))
                {
                    return existing;
                }

                var style = workbook.CreateCellStyle();
                if (baseStyle != null)
                {
                    style.CloneStyleFrom(baseStyle);
                }
                style.Alignment = HorizontalAlignment.Center;
                style.VerticalAlignment = VerticalAlignment.Center;

                var font = workbook.CreateFont();
                if (baseStyle != null)
                {
                    var baseFont = workbook.GetFontAt(baseStyle.FontIndex);
                    if (baseFont != null)
                    {
                        font.FontName = baseFont.FontName;
                        font.FontHeightInPoints = baseFont.FontHeightInPoints;
                        font.IsBold = baseFont.IsBold;
                    }
                }
                if (font is XSSFFont xssfFont && TryParseRgb(colorHex, out var rgb))
                {
                    xssfFont.SetColor(new XSSFColor(rgb, null));
                }
                style.SetFont(font);

                cache[key] = style;
                return style;
            }
        }

        private static bool EvaluateBoolean(string? raw, IContext context)
        {
            if (string.IsNullOrWhiteSpace(raw)) return false;
            string trimmed = raw!.Trim();
            object? val;
            if (trimmed.StartsWith("${", StringComparison.Ordinal) && trimmed.EndsWith("}", StringComparison.Ordinal))
            {
                string expr = trimmed.Substring(2, trimmed.Length - 3).Trim();
                val = context.Evaluate(expr);
            }
            else
            {
                val = context.Evaluate(trimmed) ?? trimmed;
            }

            if (val == null) return false;
            if (val is bool b) return b;
            if (val is sbyte or byte or short or ushort or int or uint or long or ulong or float or double or decimal)
            {
                return Convert.ToDouble(val, CultureInfo.InvariantCulture) != 0.0;
            }

            string s = val.ToString()?.Trim() ?? string.Empty;
            return string.Equals(s, "true", StringComparison.OrdinalIgnoreCase) ||
                   string.Equals(s, "yes", StringComparison.OrdinalIgnoreCase) ||
                   s == "1";
        }

        private static bool TryParseRgb(string? hex, out byte[] rgb)
        {
            rgb = Array.Empty<byte>();
            if (string.IsNullOrWhiteSpace(hex)) return false;
            string clean = hex!.Trim().TrimStart('#');
            if (clean.Length == 8) clean = clean.Substring(2);
            if (clean.Length != 6) return false;
            if (!byte.TryParse(clean.Substring(0, 2), NumberStyles.HexNumber, CultureInfo.InvariantCulture, out byte r) ||
                !byte.TryParse(clean.Substring(2, 2), NumberStyles.HexNumber, CultureInfo.InvariantCulture, out byte g) ||
                !byte.TryParse(clean.Substring(4, 2), NumberStyles.HexNumber, CultureInfo.InvariantCulture, out byte b))
            {
                return false;
            }
            rgb = new[] { r, g, b };
            return true;
        }
    }
}
