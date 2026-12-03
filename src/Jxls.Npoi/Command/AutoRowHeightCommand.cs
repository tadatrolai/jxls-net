using System;
using Jxls.Area;
using Jxls.Common;
using Jxls.Transform.Npoi;
using NPOI.SS.UserModel;
using NPOI.XSSF.UserModel;

namespace Jxls.Command.Npoi
{
    /// <summary>
    /// Automatically adjust row height to fit content by setting row height to -1.
    /// </summary>
    public class AutoRowHeightCommand : AbstractCommand
    {
        public const string CommandName = "autoRowHeight";

        private IArea? _area;

        public override string Name => CommandName;

        public override ICommand AddArea(IArea area)
        {
            if (area == null)
            {
                return this;
            }
            if (AreaList.Count > 0)
            {
                throw new JxlsException("You can add only a single area to 'autoRowHeight' command");
            }
            _area = area;
            return base.AddArea(area);
        }

        public override Size ApplyAt(CellRef cellRef, IContext context)
        {
            IArea area = _area ?? throw new InvalidOperationException("No area is defined for autoRowHeight command");
            Size size = area.ApplyAt(cellRef, context);
            var transformer = (NpoiTransformer)area.Transformer!;
            IRow? row = transformer.Workbook.GetSheet(cellRef.SheetName!)?.GetRow(cellRef.Row);
            if (row != null)
            {
                RemoveDyDescentAttr(row);
                row.Height = -1;
            }
            return size;
        }

        private static void RemoveDyDescentAttr(IRow row)
        {
            // NPOI CT_Row does not expose dyDescent; setting row.Height = -1 suffices.
            _ = row;
        }
    }
}
