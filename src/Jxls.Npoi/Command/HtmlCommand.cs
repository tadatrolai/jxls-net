using System;
using Jxls.Common;
using Jxls.Transform.Npoi;

namespace Jxls.Command.Npoi
{
    /// <summary>
    /// Built-in <c>jx:html</c> command that converts an HTML string into native Excel RichText formatting
    /// (<c>&lt;b&gt;</c>, <c>&lt;i&gt;</c>, <c>&lt;u&gt;</c>, <c>&lt;s&gt;</c>, <c>&lt;br/&gt;</c>,
    /// <c>&lt;ul&gt;&lt;li&gt;</c>, <c>&lt;span style="color:#..."&gt;</c>) with safe XSS tag stripping.
    /// <example>
    /// <c>jx:html(lastCell="C2" value="${item.DescriptionHtml}")</c>
    /// </example>
    /// </summary>
    public class HtmlCommand : AbstractCommand
    {
        public const string CommandName = "html";

        public override string Name => CommandName;

        /// <summary>Expression or literal HTML string (e.g. <c>"${item.DescriptionHtml}"</c>).</summary>
        public string? Value { get; set; }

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

            var sheet = npoiTransformer.Workbook.GetSheet(cellRef.SheetName);
            var row = sheet?.GetRow(cellRef.Row) ?? sheet?.CreateRow(cellRef.Row);
            var cell = row?.GetCell(cellRef.Col) ?? row?.CreateCell(cellRef.Col);
            if (cell == null)
            {
                return size;
            }

            string? html;
            if (!string.IsNullOrWhiteSpace(Value))
            {
                html = EvaluateHtml(Value!, context);
            }
            else
            {
                html = cell.CellType == NPOI.SS.UserModel.CellType.String
                    ? cell.StringCellValue
                    : cell.ToString();
            }

            HtmlRichTextParser.ApplyHtmlToCell(cell, html);
            return size;
        }

        private static string? EvaluateHtml(string rawValue, IContext context)
        {
            string trimmed = rawValue.Trim();
            if (trimmed.StartsWith("${", StringComparison.Ordinal) && trimmed.EndsWith("}", StringComparison.Ordinal))
            {
                string expr = trimmed.Substring(2, trimmed.Length - 3).Trim();
                return context.Evaluate(expr)?.ToString();
            }

            // Also support plain expression without ${...} if it resolves in context (e.g. value="item.Html")
            if (!trimmed.Contains("<"))
            {
                try
                {
                    var evaluated = context.Evaluate(trimmed);
                    if (evaluated != null) return evaluated.ToString();
                }
                catch
                {
                    // Fall back to literal text
                }
            }

            return rawValue;
        }
    }
}
