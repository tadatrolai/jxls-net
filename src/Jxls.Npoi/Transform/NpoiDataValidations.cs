using Jxls.Area;
using Jxls.Command;
using Jxls.Common;
using Jxls.Logging;
using NPOI.SS.UserModel;
using NPOI.SS.Util;

namespace Jxls.Transform.Npoi
{
    public class NpoiDataValidations
    {
        public static bool FeatureToggle { get; set; } = true;

        public void DataValidation(IArea area, Size size, EachCommand.Direction direction, ISheet sheet, IJxlsLogger logger)
        {
            AreaRef areaRef = area.AreaRef;
            CellRef first = areaRef.FirstCellRef;
            CellRef last = areaRef.LastCellRef;
            foreach (IDataValidation v in sheet.GetDataValidations())
            {
                foreach (CellRangeAddress region in v.Regions.CellRangeAddresses)
                {
                    int vRow = region.FirstRow;
                    int vCol = region.FirstColumn;
                    if (region.NumberOfCells == 1 && areaRef.Contains(vRow, vCol))
                    {
                        switch (direction)
                        {
                            case EachCommand.Direction.DOWN:
                                Down(size, sheet, v, first, last, vRow, vCol);
                                break;
                            case EachCommand.Direction.RIGHT:
                                Right(size, sheet, v, first, last, vRow, vCol);
                                break;
                        }
                    }
                }
            }
        }

        private static void Down(Size size, ISheet sheet, IDataValidation v, CellRef first, CellRef last, int row, int col)
        {
            int height = last.Row - first.Row + 1;
            if (height == 1)
            {
                CopyDataValidation(v, sheet, new CellRangeAddressList(row + 1, row + size.Height - 1, col, col));
            }
            else
            {
                for (int r = row + height; r < first.Row + size.Height; r += height)
                {
                    CopyDataValidation(v, sheet, new CellRangeAddressList(r, r, col, col));
                }
            }
        }

        private static void Right(Size size, ISheet sheet, IDataValidation v, CellRef first, CellRef last, int row, int col)
        {
            int width = last.Col - first.Col + 1;
            if (width == 1)
            {
                CopyDataValidation(v, sheet, new CellRangeAddressList(row, row, col + 1, col + size.Width));
            }
            else
            {
                for (int c = col + width; c < first.Col + size.Width; c += width)
                {
                    CopyDataValidation(v, sheet, new CellRangeAddressList(row, row, c, c));
                }
            }
        }

        private static void CopyDataValidation(IDataValidation v, ISheet sheet, CellRangeAddressList addressList)
        {
            IDataValidation nv = sheet.GetDataValidationHelper().CreateValidation(v.ValidationConstraint, addressList);
            nv.ErrorStyle = v.ErrorStyle;
            nv.ShowErrorBox = v.ShowErrorBox;
            nv.CreateErrorBox(v.ErrorBoxTitle, v.ErrorBoxText);
            nv.EmptyCellAllowed = v.EmptyCellAllowed;
            nv.SuppressDropDownArrow = v.SuppressDropDownArrow;
            sheet.AddValidationData(nv);
        }
    }
}
