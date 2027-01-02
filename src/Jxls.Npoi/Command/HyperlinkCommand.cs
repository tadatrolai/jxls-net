using System;
using System.Collections.Generic;
using System.Globalization;
using System.Runtime.CompilerServices;
using System.Text.RegularExpressions;
using Jxls.Area;
using Jxls.Command;
using Jxls.Common;
using Jxls.Transform.Npoi;
using NPOI.SS.UserModel;

namespace Jxls.Command.Npoi
{
    /// <summary>
    /// Implements the declarative <c>jx:hyperlink</c> command for creating dynamic external URLs,
    /// email links, or internal cross-sheet navigation links directly from Excel template comments.
    /// <para>
    /// Examples:<br/>
    /// <c>jx:hyperlink(url="${item.Website}" label="${item.Name}" lastCell="A2")</c><br/>
    /// <c>jx:hyperlink(sheet="${dept.Name}!A1" label="Open ${dept.Name}" lastCell="B2")</c>
    /// </para>
    /// </summary>
    public class HyperlinkCommand : AbstractCommand
    {
        public const string CommandName = "hyperlink";

        private static readonly Regex ExprRegex = new(@"\$\{([^}]+)\}", RegexOptions.Compiled);
        private static readonly ConditionalWeakTable<IWorkbook, Dictionary<short, ICellStyle>> LinkStyleCache = new();

        private IArea? _area;

        /// <summary>External URL or file address (supports <c>${expr}</c> interpolation).</summary>
        public string? Url { get; set; }

        /// <summary>Internal workbook target such as <c>"Summary!A1"</c> or <c>"${sheetName}"</c>.</summary>
        public string? Sheet { get; set; }

        /// <summary>Optional email address (automatically prefixed with <c>mailto:</c>).</summary>
        public string? Email { get; set; }

        /// <summary>Optional display label (supports <c>${expr}</c>). When omitted, keeps the cell's evaluated text.</summary>
        public string? Label { get; set; }

        /// <summary>Optional explicit link type: <c>URL</c>, <c>DOCUMENT</c>, <c>EMAIL</c>, or <c>FILE</c>.</summary>
        public string? Type { get; set; }

        /// <summary>Whether to apply blue underlined hyperlink styling. Defaults to <c>"true"</c>.</summary>
        public string StyleLink { get; set; } = "true";

        public override string Name => CommandName;

        public override ICommand AddArea(IArea area)
        {
            if (AreaList.Count >= 1)
            {
                throw new ArgumentException("You can only add 1 area to 'hyperlink' command!");
            }
            _area = area;
            return base.AddArea(area);
        }

        public override Size ApplyAt(CellRef cellRef, IContext context)
        {
            if (_area == null)
            {
                throw new ArgumentException("No area is defined for hyperlink command");
            }

            Size resultSize = _area.ApplyAt(cellRef, context);

            if (_area.Transformer is not NpoiTransformer npoiTransformer || string.IsNullOrEmpty(cellRef.SheetName))
            {
                return resultSize;
            }

            var workbook = npoiTransformer.Workbook;
            var sheet = workbook.GetSheet(cellRef.SheetName);
            if (sheet == null)
            {
                return resultSize;
            }

            var (address, linkType) = ResolveTarget(context);
            if (string.IsNullOrWhiteSpace(address))
            {
                return resultSize;
            }

            string? evaluatedLabel = !string.IsNullOrWhiteSpace(Label)
                ? Interpolate(Label!, context)
                : null;

            bool applyStyle = !string.Equals(StyleLink?.Trim(), "false", StringComparison.OrdinalIgnoreCase);
            var row = sheet.GetRow(cellRef.Row) ?? sheet.CreateRow(cellRef.Row);
            var cell = row.GetCell(cellRef.Col) ?? row.CreateCell(cellRef.Col);

            var creationHelper = workbook.GetCreationHelper();
            var hyperlink = creationHelper.CreateHyperlink(linkType);
            hyperlink.Address = address!;
            cell.Hyperlink = hyperlink;

            if (!string.IsNullOrEmpty(evaluatedLabel))
            {
                cell.SetCellValue(evaluatedLabel);
                hyperlink.Label = evaluatedLabel;
            }
            else if (cell.CellType == CellType.Blank)
            {
                cell.SetCellValue(address);
                hyperlink.Label = address;
            }

            if (applyStyle)
            {
                ApplyLinkStyle(workbook, cell);
            }

            return resultSize;
        }

        private (string? Address, HyperlinkType LinkType) ResolveTarget(IContext context)
        {
            if (!string.IsNullOrWhiteSpace(Sheet))
            {
                string target = Interpolate(Sheet!, context).Trim();
                if (target.Length == 0) return (null, HyperlinkType.Document);
                string formatted = FormatDocumentAddress(target);
                return (formatted, ParseLinkType(Type, HyperlinkType.Document));
            }

            if (!string.IsNullOrWhiteSpace(Email))
            {
                string email = Interpolate(Email!, context).Trim();
                if (email.Length == 0) return (null, HyperlinkType.Email);
                if (!email.StartsWith("mailto:", StringComparison.OrdinalIgnoreCase))
                {
                    email = "mailto:" + email;
                }
                return (email, ParseLinkType(Type, HyperlinkType.Email));
            }

            if (!string.IsNullOrWhiteSpace(Url))
            {
                string url = Interpolate(Url!, context).Trim();
                if (url.Length == 0) return (null, HyperlinkType.Url);
                var inferred = url.StartsWith("mailto:", StringComparison.OrdinalIgnoreCase)
                    ? HyperlinkType.Email
                    : HyperlinkType.Url;
                return (url, ParseLinkType(Type, inferred));
            }

            return (null, HyperlinkType.Url);
        }

        internal static string FormatDocumentAddress(string target)
        {
            int bangIdx = target.IndexOf('!');
            string sheetPart;
            string cellPart;
            if (bangIdx >= 0)
            {
                sheetPart = target.Substring(0, bangIdx).Trim().Trim('\'');
                cellPart = target.Substring(bangIdx + 1).Trim();
                if (cellPart.Length == 0) cellPart = "A1";
            }
            else
            {
                sheetPart = target.Trim().Trim('\'');
                cellPart = "A1";
            }

            bool needsQuote = false;
            for (int i = 0; i < sheetPart.Length; i++)
            {
                char c = sheetPart[i];
                if (!char.IsLetterOrDigit(c) && c != '_')
                {
                    needsQuote = true;
                    break;
                }
            }

            string quotedSheet = needsQuote ? $"'{sheetPart.Replace("'", "''")}'" : sheetPart;
            return $"{quotedSheet}!{cellPart}";
        }

        private static HyperlinkType ParseLinkType(string? rawType, HyperlinkType fallback)
        {
            if (string.IsNullOrWhiteSpace(rawType)) return fallback;
            return rawType!.Trim().ToUpperInvariant() switch
            {
                "URL" => HyperlinkType.Url,
                "DOCUMENT" => HyperlinkType.Document,
                "EMAIL" => HyperlinkType.Email,
                "FILE" => HyperlinkType.File,
                _ => fallback
            };
        }

        private static string Interpolate(string template, IContext context)
        {
            if (template.IndexOf("${", StringComparison.Ordinal) < 0)
            {
                return template;
            }

            return ExprRegex.Replace(template, match =>
            {
                string expr = match.Groups[1].Value.Trim();
                try
                {
                    object? val = context.Evaluate(expr);
                    return val == null ? string.Empty : Convert.ToString(val, CultureInfo.InvariantCulture) ?? string.Empty;
                }
                catch
                {
                    return string.Empty;
                }
            });
        }

        private static void ApplyLinkStyle(IWorkbook workbook, ICell cell)
        {
            var baseStyle = cell.CellStyle ?? workbook.GetCellStyleAt(0);
            var cache = LinkStyleCache.GetOrCreateValue(workbook);
            ICellStyle styled;
            lock (cache)
            {
                if (!cache.TryGetValue(baseStyle.Index, out styled!))
                {
                    styled = workbook.CreateCellStyle();
                    styled.CloneStyleFrom(baseStyle);
                    var baseFont = workbook.GetFontAt(baseStyle.FontIndex);
                    var linkFont = workbook.CreateFont();
                    linkFont.FontName = baseFont.FontName;
                    linkFont.FontHeightInPoints = baseFont.FontHeightInPoints;
                    linkFont.IsBold = baseFont.IsBold;
                    linkFont.IsItalic = baseFont.IsItalic;
                    linkFont.Underline = FontUnderlineType.Single;
                    linkFont.Color = IndexedColors.Blue.Index;
                    styled.SetFont(linkFont);
                    cache[baseStyle.Index] = styled;
                }
            }
            cell.CellStyle = styled;
        }
    }
}
