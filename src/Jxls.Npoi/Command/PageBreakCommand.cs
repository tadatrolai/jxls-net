using System;
using Jxls.Area;
using Jxls.Common;
using Jxls.Transform.Npoi;
using NPOI.SS.UserModel;

namespace Jxls.Command.Npoi
{
    /// <summary>
    /// Inserts dynamic horizontal (row) and/or vertical (column) Excel print page breaks.
    /// Usage in Excel cell comment:
    /// <c>jx:pageBreak(lastCell="C3")</c>,
    /// <c>jx:pageBreak(type="col" lastCell="C3")</c>,
    /// <c>jx:pageBreak(type="both" position="after" condition="item.IsLastInGroup" lastCell="C3")</c>.
    /// </summary>
    public class PageBreakCommand : AbstractCommand
    {
        public const string CommandName = "pageBreak";

        private IArea? _area;

        /// <summary>Break direction: <c>row</c> (default), <c>col</c> / <c>column</c>, or <c>both</c>.</summary>
        public string? Type { get; set; } = "row";

        /// <summary>Break placement relative to the command area: <c>after</c> (default) or <c>before</c>.</summary>
        public string? Position { get; set; } = "after";

        /// <summary>Optional boolean expression; when specified, the page break is only inserted if true.</summary>
        public string? Condition { get; set; }

        public override string Name => CommandName;

        public override ICommand AddArea(IArea area)
        {
            if (area == null)
            {
                return this;
            }
            if (AreaList.Count > 0)
            {
                throw new JxlsException("You can add only a single area to 'pageBreak' command");
            }
            _area = area;
            return base.AddArea(area);
        }

        public override Size ApplyAt(CellRef cellRef, IContext context)
        {
            IArea area = _area ?? throw new InvalidOperationException("No area is defined for pageBreak command");
            Size size = area.ApplyAt(cellRef, context);

            if (!string.IsNullOrWhiteSpace(Condition) && !context.IsConditionTrue(Condition!))
            {
                return size;
            }

            if (area.Transformer is not NpoiTransformer transformer || string.IsNullOrEmpty(cellRef.SheetName))
            {
                return size;
            }

            ISheet? sheet = transformer.Workbook.GetSheet(cellRef.SheetName);
            if (sheet == null)
            {
                return size;
            }

            bool before = string.Equals(Position?.Trim(), "before", StringComparison.OrdinalIgnoreCase);
            string breakType = (Type ?? "row").Trim().ToLowerInvariant();

            if (breakType == "row" || breakType == "both")
            {
                if (before)
                {
                    if (cellRef.Row > 0)
                    {
                        sheet.SetRowBreak(cellRef.Row - 1);
                    }
                }
                else
                {
                    int targetRow = cellRef.Row + Math.Max(0, size.Height - 1);
                    sheet.SetRowBreak(targetRow);
                }
            }

            if (breakType == "col" || breakType == "column" || breakType == "both")
            {
                if (before)
                {
                    if (cellRef.Col > 0)
                    {
                        sheet.SetColumnBreak(cellRef.Col - 1);
                    }
                }
                else
                {
                    int targetCol = cellRef.Col + Math.Max(0, size.Width - 1);
                    sheet.SetColumnBreak(targetCol);
                }
            }

            return size;
        }
    }
}
