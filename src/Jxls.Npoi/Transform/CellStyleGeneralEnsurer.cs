using System.Reflection;
using Jxls.Builder;
using Jxls.Logging;
using NPOI.OpenXmlFormats.Spreadsheet;
using NPOI.SS.UserModel;
using NPOI.XSSF.UserModel;

namespace Jxls.Transform.Npoi
{
    /// <summary>
    /// POI bug 66679 compensation.
    /// </summary>
    public class CellStyleGeneralEnsurer : ITemplateProcessor
    {
        private static readonly MethodInfo? GetCtCellMethod =
            typeof(XSSFCell).GetMethod("GetCTCell", BindingFlags.Instance | BindingFlags.NonPublic | BindingFlags.Public);
        public void Process(object template, JxlsStreaming streaming, IJxlsLogger logger)
        {
            if (template is XSSFWorkbook workbook)
            {
                Process(workbook);
            }
        }

        public void Process(XSSFWorkbook workbook)
        {
            foreach (ISheet sheet in workbook)
            {
                foreach (IRow row in sheet)
                {
                    foreach (ICell cell in row)
                    {
                        if (cell is XSSFCell xssfCell)
                        {
                            ProcessCell(xssfCell);
                        }
                    }
                }
            }
        }

        protected virtual void ProcessCell(XSSFCell cell)
        {
            if (GetCtCellMethod?.Invoke(cell, null) is CT_Cell ctCell && ctCell.IsSetS())
            {
                return;
            }
            string? style = cell.Sheet.GetColumnStyle(cell.ColumnIndex)?.GetDataFormatString();
            if ("General".Equals(style, System.StringComparison.Ordinal))
            {
                return;
            }
            if (cell.CellType == CellType.String)
            {
                string? content = cell.StringCellValue;
                if (content != null && content.Contains("${"))
                {
                    Fix(cell, content);
                }
            }
        }

        protected virtual void Fix(XSSFCell cell, string content)
        {
            cell.CellStyle = cell.Row.Sheet.Workbook.GetCellStyleAt(0);
        }
    }
}
