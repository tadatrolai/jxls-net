using System;
using System.Collections.Generic;
using System.Globalization;
using System.Runtime.CompilerServices;
using Jxls.Area;
using Jxls.Common;
using Jxls.Transform.Npoi;
using NPOI.OOXML.XSSF.UserModel;
using NPOI.SS.UserModel;
using NPOI.XSSF.UserModel;

namespace Jxls.Command.Npoi
{
    /// <summary>
    /// Dynamically applies cell styling (background fill, font color, bold, italic, underline, number format)
    /// evaluated from expressions in the JXLS context.
    /// Uses a per-workbook style &amp; font cache so repeated rows never hit Excel's 64,000 CellStyle limit.
    /// Usage in Excel cell comment:
    /// <c>jx:style(lastCell="E2" bg="item.Overdue ? '#FFEBEE' : null" fontColor="item.Overdue ? '#C62828' : null" bold="item.IsTotal" condition="item.Highlight")</c>.
    /// </summary>
    public class StyleCommand : AbstractCommand
    {
        public const string CommandName = "style";

        private static readonly ConditionalWeakTable<IWorkbook, WorkbookStyleCache> StyleCaches = new();

        private IArea? _area;

        /// <summary>Optional boolean expression; when specified, styles are only applied if true.</summary>
        public string? Condition { get; set; }

        /// <summary>Background hex color expression or literal (e.g. <c>"#FFEBEE"</c> or <c>"item.BgHex"</c>).</summary>
        public string? Bg { get; set; }

        /// <summary>Font hex color expression or literal (e.g. <c>"#C62828"</c>).</summary>
        public string? FontColor { get; set; }

        /// <summary>Optional boolean expression or literal for bold font.</summary>
        public string? Bold { get; set; }

        /// <summary>Optional boolean expression or literal for italic font.</summary>
        public string? Italic { get; set; }

        /// <summary>Optional boolean expression or literal for single underline.</summary>
        public string? Underline { get; set; }

        /// <summary>Optional Excel number format expression or literal (e.g. <c>"#,##0.00"</c>).</summary>
        public string? DataFormat { get; set; }

        public override string Name => CommandName;

        public override ICommand AddArea(IArea area)
        {
            if (area == null)
            {
                return this;
            }
            if (AreaList.Count > 0)
            {
                throw new JxlsException("You can add only a single area to 'style' command");
            }
            _area = area;
            return base.AddArea(area);
        }

        public override Size ApplyAt(CellRef cellRef, IContext context)
        {
            IArea area = _area ?? throw new InvalidOperationException("No area is defined for style command");
            Size size = area.ApplyAt(cellRef, context);

            if (!string.IsNullOrWhiteSpace(Condition) && !context.IsConditionTrue(Condition!))
            {
                return size;
            }

            if (area.Transformer is not NpoiTransformer transformer || string.IsNullOrEmpty(cellRef.SheetName))
            {
                return size;
            }

            string? bgHex = NormalizeHex(EvaluateString(Bg, context));
            string? fontColorHex = NormalizeHex(EvaluateString(FontColor, context));
            bool? bold = EvaluateBool(Bold, context);
            bool? italic = EvaluateBool(Italic, context);
            bool? underline = EvaluateBool(Underline, context);
            string? dataFormat = EvaluateString(DataFormat, context);

            if (bgHex == null && fontColorHex == null && bold == null && italic == null && underline == null && string.IsNullOrEmpty(dataFormat))
            {
                return size;
            }

            IWorkbook workbook = transformer.Workbook;
            ISheet? sheet = workbook.GetSheet(cellRef.SheetName);
            if (sheet == null)
            {
                return size;
            }

            var cache = StyleCaches.GetOrCreateValue(workbook);
            int width = Math.Max(1, size.Width);
            int height = Math.Max(1, size.Height);

            for (int r = cellRef.Row; r < cellRef.Row + height; r++)
            {
                IRow? row = sheet.GetRow(r);
                if (row == null) continue;

                for (int c = cellRef.Col; c < cellRef.Col + width; c++)
                {
                    ICell? cell = row.GetCell(c);
                    if (cell == null) continue;

                    ICellStyle baseStyle = cell.CellStyle ?? workbook.GetCellStyleAt(0);
                    string cacheKey = $"{baseStyle.Index}|{bgHex}|{fontColorHex}|{bold}|{italic}|{underline}|{dataFormat}";

                    if (!cache.Styles.TryGetValue(cacheKey, out ICellStyle? cachedStyle))
                    {
                        cachedStyle = CreateDerivedStyle(workbook, baseStyle, cache, bgHex, fontColorHex, bold, italic, underline, dataFormat);
                        cache.Styles[cacheKey] = cachedStyle;
                    }

                    cell.CellStyle = cachedStyle;
                }
            }

            return size;
        }

        private static ICellStyle CreateDerivedStyle(
            IWorkbook workbook,
            ICellStyle baseStyle,
            WorkbookStyleCache cache,
            string? bgHex,
            string? fontColorHex,
            bool? bold,
            bool? italic,
            bool? underline,
            string? dataFormat)
        {
            ICellStyle style = workbook.CreateCellStyle();
            style.CloneStyleFrom(baseStyle);

            if (bgHex != null && TryParseRgb(bgHex, out byte br, out byte bg, out byte bb))
            {
                style.FillPattern = FillPattern.SolidForeground;
                if (style is XSSFCellStyle xssfStyle)
                {
                    var bgColor = new XSSFColor((IIndexedColorMap?)null);
                    bgColor.SetRgb(new[] { br, bg, bb });
                    xssfStyle.SetFillForegroundColor(bgColor);
                }
                else
                {
                    style.FillForegroundColor = IndexedColors.LightYellow.Index;
                }
            }

            if (fontColorHex != null || bold.HasValue || italic.HasValue || underline.HasValue)
            {
                IFont baseFont = workbook.GetFontAt(baseStyle.FontIndex);
                string fontKey = $"{baseFont.Index}|{fontColorHex}|{bold}|{italic}|{underline}";
                if (!cache.Fonts.TryGetValue(fontKey, out IFont? derivedFont))
                {
                    derivedFont = workbook.CreateFont();
                    derivedFont.FontName = baseFont.FontName;
                    derivedFont.FontHeightInPoints = baseFont.FontHeightInPoints;
                    derivedFont.IsBold = bold ?? baseFont.IsBold;
                    derivedFont.IsItalic = italic ?? baseFont.IsItalic;
                    derivedFont.Underline = underline.HasValue
                        ? (underline.Value ? FontUnderlineType.Single : FontUnderlineType.None)
                        : baseFont.Underline;
                    derivedFont.IsStrikeout = baseFont.IsStrikeout;
                    derivedFont.Color = baseFont.Color;

                    if (fontColorHex != null && TryParseRgb(fontColorHex, out byte fr, out byte fg, out byte fb))
                    {
                        if (derivedFont is XSSFFont xssfFont)
                        {
                            var fColor = new XSSFColor((IIndexedColorMap?)null);
                            fColor.SetRgb(new[] { fr, fg, fb });
                            xssfFont.SetColor(fColor);
                        }
                        else
                        {
                            derivedFont.Color = IndexedColors.Red.Index;
                        }
                    }

                    cache.Fonts[fontKey] = derivedFont;
                }

                style.SetFont(derivedFont);
            }

            if (!string.IsNullOrEmpty(dataFormat))
            {
                style.DataFormat = workbook.CreateDataFormat().GetFormat(dataFormat);
            }

            return style;
        }

        private static string? EvaluateString(string? expr, IContext context)
        {
            if (string.IsNullOrWhiteSpace(expr)) return null;
            string trimmed = expr!.Trim();
            if (trimmed.StartsWith("#", StringComparison.Ordinal))
            {
                return trimmed;
            }
            string csharpExpr = ConvertSingleQuotedStrings(trimmed);
            try
            {
                object? val = context.Evaluate(csharpExpr);
                return val?.ToString();
            }
            catch
            {
                // Treat non-expression literals (e.g. "#,##0.00") as literal values
                return trimmed;
            }
        }

        private static string ConvertSingleQuotedStrings(string expr)
        {
            if (expr.IndexOf('\'') < 0) return expr;
            var sb = new System.Text.StringBuilder(expr.Length);
            bool inDouble = false;
            for (int i = 0; i < expr.Length; i++)
            {
                char ch = expr[i];
                if (ch == '"' && (i == 0 || expr[i - 1] != '\\'))
                {
                    inDouble = !inDouble;
                    sb.Append(ch);
                }
                else if (ch == '\'' && !inDouble)
                {
                    sb.Append('"');
                }
                else
                {
                    sb.Append(ch);
                }
            }
            return sb.ToString();
        }

        private static bool? EvaluateBool(string? expr, IContext context)
        {
            if (string.IsNullOrWhiteSpace(expr)) return null;
            string trimmed = expr!.Trim();
            if (bool.TryParse(trimmed, out bool literal)) return literal;
            try
            {
                object? val = context.Evaluate(trimmed);
                if (val is bool b) return b;
                if (val != null && bool.TryParse(val.ToString(), out bool parsed)) return parsed;
            }
            catch
            {
                // Ignore invalid boolean expressions
            }
            return null;
        }

        private static string? NormalizeHex(string? raw)
        {
            if (string.IsNullOrWhiteSpace(raw)) return null;
            string s = raw!.Trim();
            if (s.StartsWith("#", StringComparison.Ordinal)) s = s.Substring(1);
            if (s.Length == 3)
            {
                s = new string(new[] { s[0], s[0], s[1], s[1], s[2], s[2] });
            }
            return s.Length == 6 ? "#" + s.ToUpperInvariant() : null;
        }

        private static bool TryParseRgb(string hex, out byte r, out byte g, out byte b)
        {
            r = g = b = 0;
            string s = hex.StartsWith("#", StringComparison.Ordinal) ? hex.Substring(1) : hex;
            if (s.Length != 6) return false;
            return byte.TryParse(s.Substring(0, 2), NumberStyles.HexNumber, CultureInfo.InvariantCulture, out r) &&
                   byte.TryParse(s.Substring(2, 2), NumberStyles.HexNumber, CultureInfo.InvariantCulture, out g) &&
                   byte.TryParse(s.Substring(4, 2), NumberStyles.HexNumber, CultureInfo.InvariantCulture, out b);
        }

        private sealed class WorkbookStyleCache
        {
            public Dictionary<string, ICellStyle> Styles { get; } = new(StringComparer.Ordinal);
            public Dictionary<string, IFont> Fonts { get; } = new(StringComparer.Ordinal);
        }
    }
}
