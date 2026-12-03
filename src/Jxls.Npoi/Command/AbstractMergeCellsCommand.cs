using System;
using System.Globalization;
using Jxls.Area;
using Jxls.Common;
using Jxls.Transform.Npoi;
using NPOI.SS.UserModel;
using NPOI.SS.Util;

namespace Jxls.Command.Npoi
{
    public abstract class AbstractMergeCellsCommand : AbstractCommand
    {
        public IArea? Area { get; set; }
        public string? Rows { get; set; }

        public override ICommand AddArea(IArea area)
        {
            if (AreaList.Count >= 1)
            {
                throw new ArgumentException($"You can only add 1 area to '{Name}' command!");
            }
            Area = area;
            return base.AddArea(area);
        }

        protected void MergeCells(CellRef cellRef, int rows, int cols)
        {
            var transformer = (NpoiTransformer)GetTransformer()!;
            IWorkbook workbook = transformer.Workbook;
            ISheet sheet = workbook.GetSheet(cellRef.SheetName!);
            var region = new CellRangeAddress(
                cellRef.Row,
                cellRef.Row + rows - 1,
                cellRef.Col,
                cellRef.Col + cols - 1);
            sheet.AddMergedRegion(region);

            ICellStyle? cellStyle = null;
            try
            {
                cellStyle = transformer.GetCellStyle(cellRef);
            }
            catch
            {
                // ignore
            }

            for (int i = region.FirstRow; i <= region.LastRow; i++)
            {
                IRow row = sheet.GetRow(i) ?? sheet.CreateRow(i);
                for (int j = region.FirstColumn; j <= region.LastColumn; j++)
                {
                    ICell cell = row.GetCell(j) ?? row.CreateCell(j);
                    if (cellStyle == null)
                    {
                        cell.CellStyle.Alignment = HorizontalAlignment.Center;
                        cell.CellStyle.VerticalAlignment = VerticalAlignment.Center;
                    }
                    else
                    {
                        cell.CellStyle = cellStyle;
                    }
                }
            }
        }

        protected int Evaluate(string? expression, CellRef cellRef, IContext context)
        {
            if (!string.IsNullOrWhiteSpace(expression))
            {
                try
                {
                    object? result = context.Evaluate(expression!);
                    if (result != null)
                    {
                        return Convert.ToInt32(result, CultureInfo.InvariantCulture);
                    }
                }
                catch (Exception e)
                {
                    GetLogger().HandleEvaluationException(e, cellRef.ToString(), expression!);
                }
            }
            return 0;
        }
    }
}
