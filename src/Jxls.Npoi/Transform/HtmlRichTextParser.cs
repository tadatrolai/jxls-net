using System;
using System.Collections.Generic;
using System.Globalization;
using System.Net;
using System.Runtime.CompilerServices;
using System.Text;
using System.Text.RegularExpressions;
using NPOI.HSSF.UserModel;
using NPOI.SS.UserModel;
using NPOI.XSSF.UserModel;

namespace Jxls.Transform.Npoi
{
    /// <summary>
    /// Pure-managed HTML-to-Excel RichText converter with per-workbook font caching and XSS/HTML-bomb guards.
    /// Supports <c>&lt;b&gt;</c>, <c>&lt;strong&gt;</c>, <c>&lt;i&gt;</c>, <c>&lt;em&gt;</c>, <c>&lt;u&gt;</c>,
    /// <c>&lt;s&gt;</c>, <c>&lt;del&gt;</c>, <c>&lt;br&gt;</c>, <c>&lt;p&gt;</c>, <c>&lt;div&gt;</c>,
    /// <c>&lt;ul&gt;&lt;li&gt;</c>, and <c>&lt;span style="color:#...; font-size:...; font-family:..."&gt;</c>.
    /// </summary>
    public static class HtmlRichTextParser
    {
        public const int MaxNestingDepth = 16;
        public const int MaxExcelCellLength = 32767;

        private static readonly Regex DangerousBlockRegex = new(
            @"<(script|style|iframe|object|noscript)\b[^>]*>[\s\S]*?</\1\s*>",
            RegexOptions.Compiled | RegexOptions.IgnoreCase);

        private static readonly Regex StylePropRegex = new(
            @"([a-zA-Z\-]+)\s*:\s*([^;""']+)",
            RegexOptions.Compiled);

        private static readonly Regex AttrRegex = new(
            @"([a-zA-Z\-]+)\s*=\s*(?:""([^""]*)""|'([^']*)'|([^\s>]+))",
            RegexOptions.Compiled);

        private static readonly ConditionalWeakTable<IWorkbook, Dictionary<string, IFont>> FontCache = new();
        private static readonly ConditionalWeakTable<IWorkbook, Dictionary<short, ICellStyle>> WrapStyleCache = new();

        private struct StyleState
        {
            public bool Bold;
            public bool Italic;
            public bool Underline;
            public bool Strikeout;
            public string? ColorHex; // RRGGBB
            public double? FontSizePt;
            public string? FontFamily;
        }

        private readonly struct TextRun
        {
            public int Start { get; }
            public int End { get; }
            public StyleState Style { get; }

            public TextRun(int start, int end, StyleState style)
            {
                Start = start;
                End = end;
                Style = style;
            }
        }

        /// <summary>
        /// Parses an HTML fragment and writes a formatted <see cref="IRichTextString"/> into <paramref name="cell"/>.
        /// Safely strips <c>&lt;script&gt;</c>, <c>&lt;style&gt;</c>, and <c>&lt;iframe&gt;</c> blocks.
        /// </summary>
        public static void ApplyHtmlToCell(ICell cell, string? html)
        {
            if (cell == null) throw new ArgumentNullException(nameof(cell));

            if (string.IsNullOrEmpty(html))
            {
                cell.SetCellValue(string.Empty);
                return;
            }

            var workbook = cell.Sheet.Workbook;
            var baseFont = cell.CellStyle != null
                ? workbook.GetFontAt(cell.CellStyle.FontIndex)
                : workbook.GetFontAt(0);

            var baseStyle = new StyleState
            {
                Bold = baseFont?.IsBold ?? false,
                Italic = baseFont?.IsItalic ?? false,
                Underline = baseFont != null && baseFont.Underline != FontUnderlineType.None,
                Strikeout = baseFont?.IsStrikeout ?? false,
                FontFamily = baseFont?.FontName ?? "Calibri",
                FontSizePt = baseFont?.FontHeightInPoints ?? 11.0
            };

            string sanitized = DangerousBlockRegex.Replace(html!, string.Empty);

            var plainText = new StringBuilder(Math.Min(sanitized.Length, MaxExcelCellLength));
            var runs = new List<TextRun>();
            var stack = new Stack<StyleState>();
            stack.Push(baseStyle);

            int pos = 0;
            int len = sanitized.Length;
            bool inListItem = false;

            while (pos < len && plainText.Length < MaxExcelCellLength)
            {
                int tagStart = sanitized.IndexOf('<', pos);
                if (tagStart < 0)
                {
                    AppendText(plainText, runs, sanitized.Substring(pos), stack.Peek());
                    break;
                }

                if (tagStart > pos)
                {
                    AppendText(plainText, runs, sanitized.Substring(pos, tagStart - pos), stack.Peek());
                }

                int tagEnd = sanitized.IndexOf('>', tagStart + 1);
                if (tagEnd < 0)
                {
                    AppendText(plainText, runs, sanitized.Substring(tagStart), stack.Peek());
                    break;
                }

                string rawTag = sanitized.Substring(tagStart + 1, tagEnd - tagStart - 1).Trim();
                pos = tagEnd + 1;

                if (string.IsNullOrEmpty(rawTag) || rawTag.StartsWith("!", StringComparison.Ordinal))
                {
                    continue;
                }

                bool isClosing = rawTag.StartsWith("/", StringComparison.Ordinal);
                bool isSelfClosing = rawTag.EndsWith("/", StringComparison.Ordinal);
                string cleaned = rawTag.TrimStart('/').TrimEnd('/').Trim();

                int spaceIdx = cleaned.IndexOfAny(new[] { ' ', '\t', '\r', '\n' });
                string tagName = (spaceIdx >= 0 ? cleaned.Substring(0, spaceIdx) : cleaned).ToLowerInvariant();
                string attrPart = spaceIdx >= 0 ? cleaned.Substring(spaceIdx + 1) : string.Empty;

                if (tagName == "br")
                {
                    AppendNewline(plainText);
                    continue;
                }

                if (tagName is "p" or "div" or "h1" or "h2" or "h3" or "h4" or "tr")
                {
                    if (isClosing)
                    {
                        if (stack.Count > 1) stack.Pop();
                        AppendNewline(plainText);
                    }
                    else
                    {
                        if (plainText.Length > 0 && plainText[plainText.Length - 1] != '\n')
                        {
                            AppendNewline(plainText);
                        }
                        if (!isSelfClosing && stack.Count < MaxNestingDepth)
                        {
                            var next = ApplyTagStyle(stack.Peek(), tagName, attrPart);
                            stack.Push(next);
                        }
                    }
                    continue;
                }

                if (tagName == "li")
                {
                    if (isClosing)
                    {
                        inListItem = false;
                        if (stack.Count > 1) stack.Pop();
                    }
                    else
                    {
                        if (plainText.Length > 0 && plainText[plainText.Length - 1] != '\n')
                        {
                            AppendNewline(plainText);
                        }
                        AppendRaw(plainText, runs, "• ", stack.Peek());
                        inListItem = true;
                        if (!isSelfClosing && stack.Count < MaxNestingDepth)
                        {
                            stack.Push(ApplyTagStyle(stack.Peek(), tagName, attrPart));
                        }
                    }
                    continue;
                }

                if (tagName is "ul" or "ol")
                {
                    if (isClosing && inListItem) inListItem = false;
                    continue;
                }

                if (tagName is "b" or "strong" or "i" or "em" or "u" or "s" or "del" or "strike" or "span" or "font")
                {
                    if (isClosing)
                    {
                        if (stack.Count > 1) stack.Pop();
                    }
                    else if (!isSelfClosing && stack.Count < MaxNestingDepth)
                    {
                        stack.Push(ApplyTagStyle(stack.Peek(), tagName, attrPart));
                    }
                }
            }

            string finalText = plainText.ToString().TrimEnd('\n');
            if (finalText.Length > MaxExcelCellLength)
            {
                finalText = finalText.Substring(0, MaxExcelCellLength);
            }

            IRichTextString richText = workbook is HSSFWorkbook
                ? (IRichTextString)new HSSFRichTextString(finalText)
                : new XSSFRichTextString(finalText);

            foreach (var run in runs)
            {
                int start = Math.Min(run.Start, finalText.Length);
                int end = Math.Min(run.End, finalText.Length);
                if (end <= start) continue;

                var font = GetOrCreateFont(workbook, run.Style);
                richText.ApplyFont(start, end, font);
            }

            cell.SetCellValue(richText);

            // Auto-enable WrapText when the rendered text has line breaks
            if (finalText.IndexOf('\n') >= 0 && (cell.CellStyle == null || !cell.CellStyle.WrapText))
            {
                cell.CellStyle = GetOrCreateWrappedStyle(workbook, cell.CellStyle);
            }
        }

        private static void AppendText(StringBuilder sb, List<TextRun> runs, string rawText, StyleState style)
        {
            string decoded = WebUtility.HtmlDecode(rawText);
            if (string.IsNullOrEmpty(decoded)) return;

            // Normalize CRLF/CR to LF
            decoded = decoded.Replace("\r\n", "\n").Replace("\r", "\n");
            AppendRaw(sb, runs, decoded, style);
        }

        private static void AppendRaw(StringBuilder sb, List<TextRun> runs, string text, StyleState style)
        {
            int remaining = MaxExcelCellLength - sb.Length;
            if (remaining <= 0) return;

            if (text.Length > remaining)
            {
                text = text.Substring(0, remaining);
            }

            int start = sb.Length;
            sb.Append(text);
            int end = sb.Length;
            if (end > start)
            {
                runs.Add(new TextRun(start, end, style));
            }
        }

        private static void AppendNewline(StringBuilder sb)
        {
            if (sb.Length < MaxExcelCellLength)
            {
                sb.Append('\n');
            }
        }

        private static StyleState ApplyTagStyle(StyleState current, string tagName, string attrPart)
        {
            var next = current;

            switch (tagName)
            {
                case "b":
                case "strong":
                    next.Bold = true;
                    break;
                case "i":
                case "em":
                    next.Italic = true;
                    break;
                case "u":
                    next.Underline = true;
                    break;
                case "s":
                case "del":
                case "strike":
                    next.Strikeout = true;
                    break;
                case "h1":
                    next.Bold = true;
                    next.FontSizePt = 16;
                    break;
                case "h2":
                    next.Bold = true;
                    next.FontSizePt = 14;
                    break;
                case "h3":
                    next.Bold = true;
                    next.FontSizePt = 12;
                    break;
            }

            if (string.IsNullOrWhiteSpace(attrPart))
            {
                return next;
            }

            foreach (Match m in AttrRegex.Matches(attrPart))
            {
                string attrName = m.Groups[1].Value.ToLowerInvariant();
                string attrVal = m.Groups[2].Success ? m.Groups[2].Value
                    : m.Groups[3].Success ? m.Groups[3].Value
                    : m.Groups[4].Value;

                if (attrName == "style")
                {
                    ApplyInlineCss(ref next, attrVal);
                }
                else if (tagName == "font")
                {
                    if (attrName == "color") next.ColorHex = ParseCssColor(attrVal) ?? next.ColorHex;
                    else if (attrName == "face") next.FontFamily = attrVal.Trim();
                    else if (attrName == "size" && double.TryParse(attrVal.Trim(), NumberStyles.Any, CultureInfo.InvariantCulture, out var sz))
                        next.FontSizePt = sz <= 7 ? sz * 3 + 5 : sz;
                }
            }

            return next;
        }

        private static void ApplyInlineCss(ref StyleState state, string css)
        {
            foreach (Match m in StylePropRegex.Matches(css))
            {
                string prop = m.Groups[1].Value.Trim().ToLowerInvariant();
                string val = m.Groups[2].Value.Trim();

                switch (prop)
                {
                    case "color":
                        var hex = ParseCssColor(val);
                        if (hex != null) state.ColorHex = hex;
                        break;
                    case "font-weight":
                        if (val.Equals("bold", StringComparison.OrdinalIgnoreCase) ||
                            (int.TryParse(val, out int weight) && weight >= 600))
                        {
                            state.Bold = true;
                        }
                        break;
                    case "font-style":
                        if (val.Equals("italic", StringComparison.OrdinalIgnoreCase) ||
                            val.Equals("oblique", StringComparison.OrdinalIgnoreCase))
                        {
                            state.Italic = true;
                        }
                        break;
                    case "text-decoration":
                        if (val.IndexOf("underline", StringComparison.OrdinalIgnoreCase) >= 0) state.Underline = true;
                        if (val.IndexOf("line-through", StringComparison.OrdinalIgnoreCase) >= 0) state.Strikeout = true;
                        break;
                    case "font-family":
                        var primary = val.Split(',')[0].Trim().Trim('\'', '"');
                        if (!string.IsNullOrEmpty(primary)) state.FontFamily = primary;
                        break;
                    case "font-size":
                        var pt = ParseCssFontSizePt(val);
                        if (pt.HasValue) state.FontSizePt = pt.Value;
                        break;
                }
            }
        }

        private static string? ParseCssColor(string value)
        {
            string v = value.Trim();
            if (v.StartsWith("#", StringComparison.Ordinal))
            {
                string hex = v.Substring(1);
                if (hex.Length == 3)
                {
                    hex = $"{hex[0]}{hex[0]}{hex[1]}{hex[1]}{hex[2]}{hex[2]}";
                }
                if (hex.Length == 6 && int.TryParse(hex, NumberStyles.HexNumber, CultureInfo.InvariantCulture, out _))
                {
                    return hex.ToUpperInvariant();
                }
            }

            return v.ToLowerInvariant() switch
            {
                "red" => "FF0000",
                "green" => "008000",
                "blue" => "0000FF",
                "black" => "000000",
                "white" => "FFFFFF",
                "gray" or "grey" => "808080",
                "orange" => "FFA500",
                "purple" => "800080",
                "navy" => "000080",
                _ => null
            };
        }

        private static double? ParseCssFontSizePt(string value)
        {
            string v = value.Trim().ToLowerInvariant();
            if (v.EndsWith("pt", StringComparison.Ordinal) &&
                double.TryParse(v.Substring(0, v.Length - 2), NumberStyles.Any, CultureInfo.InvariantCulture, out double pt))
            {
                return Math.Max(6, Math.Min(72, pt));
            }
            if (v.EndsWith("px", StringComparison.Ordinal) &&
                double.TryParse(v.Substring(0, v.Length - 2), NumberStyles.Any, CultureInfo.InvariantCulture, out double px))
            {
                return Math.Max(6, Math.Min(72, Math.Round(px * 0.75, 1)));
            }
            return null;
        }

        private static IFont GetOrCreateFont(IWorkbook workbook, StyleState style)
        {
            string key = $"{style.FontFamily}|{style.FontSizePt:F1}|{style.Bold}|{style.Italic}|{style.Underline}|{style.Strikeout}|{style.ColorHex}";
            var cache = FontCache.GetOrCreateValue(workbook);
            lock (cache)
            {
                if (cache.TryGetValue(key, out var existing))
                {
                    return existing;
                }

                var font = workbook.CreateFont();
                if (!string.IsNullOrEmpty(style.FontFamily))
                {
                    font.FontName = style.FontFamily;
                }
                if (style.FontSizePt.HasValue)
                {
                    font.FontHeightInPoints = style.FontSizePt.Value;
                }
                font.IsBold = style.Bold;
                font.IsItalic = style.Italic;
                font.Underline = style.Underline ? FontUnderlineType.Single : FontUnderlineType.None;
                font.IsStrikeout = style.Strikeout;

                if (!string.IsNullOrEmpty(style.ColorHex) && style.ColorHex!.Length == 6)
                {
                    byte r = Convert.ToByte(style.ColorHex.Substring(0, 2), 16);
                    byte g = Convert.ToByte(style.ColorHex.Substring(2, 2), 16);
                    byte b = Convert.ToByte(style.ColorHex.Substring(4, 2), 16);

                    if (font is XSSFFont xssfFont)
                    {
                        var color = new XSSFColor((NPOI.OOXML.XSSF.UserModel.IIndexedColorMap?)null);
                        color.SetRgb(new[] { r, g, b });
                        xssfFont.SetColor(color);
                    }
                    else
                    {
                        font.Color = IndexedColors.Red.Index;
                    }
                }

                cache[key] = font;
                return font;
            }
        }

        private static ICellStyle GetOrCreateWrappedStyle(IWorkbook workbook, ICellStyle? baseStyle)
        {
            short baseIdx = baseStyle?.Index ?? 0;
            var cache = WrapStyleCache.GetOrCreateValue(workbook);
            lock (cache)
            {
                if (cache.TryGetValue(baseIdx, out var cached))
                {
                    return cached;
                }

                var style = workbook.CreateCellStyle();
                if (baseStyle != null)
                {
                    style.CloneStyleFrom(baseStyle);
                }
                style.WrapText = true;
                cache[baseIdx] = style;
                return style;
            }
        }
    }
}
