using System;
using Jxls.Area;
using Jxls.Common;
using Jxls.Transform.Npoi;
using NPOI.SS.UserModel;

namespace Jxls.Command.Npoi
{
    /// <summary>
    /// Attaches a dynamic Excel cell comment evaluated from expressions in the JXLS context.
    /// Usage in Excel cell comment:
    /// <c>jx:comment(text="item.Note" author="item.Reviewer" condition="item.HasNote" visible="false" lastCell="B2")</c>.
    /// </summary>
    public class CommentCommand : AbstractCommand
    {
        public const string CommandName = "comment";

        private IArea? _area;

        /// <summary>Expression evaluating to the comment text.</summary>
        public string? Text { get; set; }

        /// <summary>Optional author expression or literal author name.</summary>
        public string? Author { get; set; }

        /// <summary>Optional boolean expression; when specified, the comment is only added if true.</summary>
        public string? Condition { get; set; }

        /// <summary>Optional visibility flag (<c>true</c> / <c>false</c>); defaults to <c>false</c>.</summary>
        public string? Visible { get; set; }

        /// <summary>Comment box width in columns (default 3).</summary>
        public int Width { get; set; } = 3;

        /// <summary>Comment box height in rows (default 2).</summary>
        public int Height { get; set; } = 2;

        public override string Name => CommandName;

        public void SetWidth(string width)
        {
            if (int.TryParse(width, out int parsed) && parsed > 0)
            {
                Width = parsed;
            }
        }

        public void SetHeight(string height)
        {
            if (int.TryParse(height, out int parsed) && parsed > 0)
            {
                Height = parsed;
            }
        }

        public override ICommand AddArea(IArea area)
        {
            if (area == null)
            {
                return this;
            }
            if (AreaList.Count > 0)
            {
                throw new JxlsException("You can add only a single area to 'comment' command");
            }
            _area = area;
            return base.AddArea(area);
        }

        public override Size ApplyAt(CellRef cellRef, IContext context)
        {
            IArea area = _area ?? throw new InvalidOperationException("No area is defined for comment command");
            Size size = area.ApplyAt(cellRef, context);

            if (string.IsNullOrWhiteSpace(Text))
            {
                return size;
            }

            if (!string.IsNullOrWhiteSpace(Condition) && !context.IsConditionTrue(Condition!))
            {
                return size;
            }

            if (area.Transformer is not NpoiTransformer transformer || string.IsNullOrEmpty(cellRef.SheetName))
            {
                return size;
            }

            object? evaluatedText = EvaluateOrFallback(Text!, context, fallbackToLiteral: false);
            string? commentText = evaluatedText?.ToString();
            if (string.IsNullOrEmpty(commentText))
            {
                return size;
            }

            string authorText = string.Empty;
            if (!string.IsNullOrWhiteSpace(Author))
            {
                object? evaluatedAuthor = EvaluateOrFallback(Author!, context, fallbackToLiteral: true);
                authorText = evaluatedAuthor?.ToString() ?? string.Empty;
            }

            ISheet? sheet = transformer.Workbook.GetSheet(cellRef.SheetName);
            if (sheet == null)
            {
                return size;
            }

            IRow row = sheet.GetRow(cellRef.Row) ?? sheet.CreateRow(cellRef.Row);
            ICell cell = row.GetCell(cellRef.Col) ?? row.CreateCell(cellRef.Col);

            // Remove any pre-existing comment on this cell to avoid NPOI duplicate-comment ArgumentException.
            if (cell.CellComment != null)
            {
                cell.RemoveCellComment();
            }

            ICreationHelper factory = transformer.Workbook.GetCreationHelper();
            IClientAnchor anchor = factory.CreateClientAnchor();
            anchor.Col1 = cell.ColumnIndex + 1;
            anchor.Col2 = cell.ColumnIndex + 1 + Math.Max(1, Width);
            anchor.Row1 = cell.RowIndex;
            anchor.Row2 = cell.RowIndex + Math.Max(1, Height);

            NpoiUtil.SetCellComment(cell, commentText, authorText, anchor);

            if (string.Equals(Visible?.Trim(), "true", StringComparison.OrdinalIgnoreCase) && cell.CellComment != null)
            {
                cell.CellComment.Visible = true;
            }

            return size;
        }

        private static object? EvaluateOrFallback(string expression, IContext context, bool fallbackToLiteral)
        {
            try
            {
                object? value = context.Evaluate(expression);
                if (value != null || !fallbackToLiteral)
                {
                    return value;
                }
            }
            catch
            {
                if (!fallbackToLiteral)
                {
                    throw;
                }
            }
            return expression;
        }
    }
}
