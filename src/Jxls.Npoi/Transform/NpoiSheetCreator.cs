using System;
using Jxls.Builder;
using NPOI.SS.UserModel;
using NPOI.XSSF.UserModel;

namespace Jxls.Transform.Npoi
{
    public class NpoiSheetCreator : ISheetCreator
    {
        /// <summary>
        /// true: use CloneSheet(), false: use CreateSheet()
        /// </summary>
        public bool IsCloneSheet { get; set; } = true;

        public object CreateSheet(object workbook, string sourceSheetName, string targetSheetName)
        {
            ISheet src;
            ISheet dest;
            if (IsCloneSheet && workbook is XSSFWorkbook xwb)
            {
                src = xwb.GetSheet(sourceSheetName);
                int srcIndex = xwb.GetSheetIndex(sourceSheetName);
                dest = xwb.CloneSheet(srcIndex, targetSheetName);
            }
            else if (workbook is IWorkbook wb)
            {
                src = wb.GetSheet(sourceSheetName);
                dest = wb.CreateSheet(targetSheetName);
            }
            else
            {
                throw new ArgumentException("Parameter workbook must be of type IWorkbook", nameof(workbook));
            }

            CopySheetSetup(src, dest);
            CopyPrintSetup(src, dest);
            return dest;
        }

        protected virtual void CopySheetSetup(ISheet src, ISheet dest)
        {
            int srcIndex = src.Workbook.GetSheetIndex(src);
            string? area = src.Workbook.GetPrintArea(srcIndex);
            if (area != null)
            {
                int destIndex = dest.Workbook.GetSheetIndex(dest);
                dest.Workbook.SetPrintArea(destIndex, area.Substring(area.IndexOf('!') + 1));
            }

            dest.Autobreaks = src.Autobreaks;
            foreach (int i in src.ColumnBreaks)
            {
                dest.SetColumnBreak(i);
            }
            foreach (int i in src.RowBreaks)
            {
                dest.SetRowBreak(i);
            }

            dest.DefaultColumnWidth = src.DefaultColumnWidth;
            dest.DefaultRowHeight = src.DefaultRowHeight;
            dest.DefaultRowHeightInPoints = src.DefaultRowHeightInPoints;
            dest.DisplayGuts = src.DisplayGuts;
            dest.FitToPage = src.FitToPage;
            dest.ForceFormulaRecalculation = src.ForceFormulaRecalculation;
            dest.HorizontallyCenter = src.HorizontallyCenter;

            dest.SetMargin(MarginType.LeftMargin, src.GetMargin(MarginType.LeftMargin));
            dest.SetMargin(MarginType.RightMargin, src.GetMargin(MarginType.RightMargin));
            dest.SetMargin(MarginType.TopMargin, src.GetMargin(MarginType.TopMargin));
            dest.SetMargin(MarginType.BottomMargin, src.GetMargin(MarginType.BottomMargin));
            dest.SetMargin(MarginType.HeaderMargin, src.GetMargin(MarginType.HeaderMargin));
            dest.SetMargin(MarginType.FooterMargin, src.GetMargin(MarginType.FooterMargin));

            dest.IsPrintGridlines = src.IsPrintGridlines;
            dest.RowSumsBelow = src.RowSumsBelow;
            dest.RowSumsRight = src.RowSumsRight;
            dest.VerticallyCenter = src.VerticallyCenter;
            dest.DisplayFormulas = src.DisplayFormulas;
            dest.DisplayGridlines = src.DisplayGridlines;
            dest.DisplayZeros = src.DisplayZeros;
            dest.DisplayRowColHeadings = src.DisplayRowColHeadings;
            dest.IsRightToLeft = src.IsRightToLeft;
            dest.RepeatingColumns = src.RepeatingColumns;
            dest.RepeatingRows = src.RepeatingRows;

            // Preserve Freeze Pane state (jxlsteam/jxls#420)
            if (src.PaneInformation is { } pane && (pane.VerticalSplitPosition > 0 || pane.HorizontalSplitPosition > 0))
            {
                dest.CreateFreezePane(
                    pane.VerticalSplitPosition,
                    pane.HorizontalSplitPosition,
                    pane.VerticalSplitLeftColumn,
                    pane.HorizontalSplitTopRow);
            }

            CopyHeaderOrFooter(src.Header, dest.Header);
            CopyHeaderOrFooter(src.Footer, dest.Footer);

            if (src is XSSFSheet xs && dest is XSSFSheet xd)
            {
                XSSFHeaderFooterProperties hfs = xs.HeaderFooterProperties;
                XSSFHeaderFooterProperties hfd = xd.HeaderFooterProperties;
                if (hfs.DifferentOddEven)
                {
                    CopyHeaderOrFooter(xs.EvenHeader, xd.EvenHeader);
                    CopyHeaderOrFooter(xs.EvenFooter, xd.EvenFooter);
                    CopyHeaderOrFooter(xs.OddHeader, xd.OddHeader);
                    CopyHeaderOrFooter(xs.OddFooter, xd.OddFooter);
                }
                hfd.DifferentOddEven = hfs.DifferentOddEven;
                hfd.DifferentFirst = hfs.DifferentFirst;
                hfd.AlignWithMargins = hfs.AlignWithMargins;
                hfd.ScaleWithDoc = hfs.ScaleWithDoc;
            }

            dest.SetZoom(100);
        }

        protected static void CopyHeaderOrFooter(IHeaderFooter src, IHeaderFooter dest)
        {
            dest.Left = src.Left;
            dest.Center = src.Center;
            dest.Right = src.Right;
        }

        protected virtual void CopyPrintSetup(ISheet src, ISheet dest)
        {
            IPrintSetup srcPrintSetup = src.PrintSetup;
            IPrintSetup destPrintSetup = dest.PrintSetup;
            destPrintSetup.Copies = srcPrintSetup.Copies;
            destPrintSetup.Draft = srcPrintSetup.Draft;
            destPrintSetup.FitHeight = srcPrintSetup.FitHeight;
            destPrintSetup.FitWidth = srcPrintSetup.FitWidth;
            destPrintSetup.FooterMargin = srcPrintSetup.FooterMargin;
            destPrintSetup.HeaderMargin = srcPrintSetup.HeaderMargin;
            destPrintSetup.HResolution = srcPrintSetup.HResolution;
            destPrintSetup.Landscape = srcPrintSetup.Landscape;
            destPrintSetup.LeftToRight = srcPrintSetup.LeftToRight;
            destPrintSetup.NoColor = srcPrintSetup.NoColor;
            destPrintSetup.NoOrientation = srcPrintSetup.NoOrientation;
            destPrintSetup.Notes = srcPrintSetup.Notes;
            destPrintSetup.PageStart = srcPrintSetup.PageStart;
            destPrintSetup.PaperSize = srcPrintSetup.PaperSize;
            destPrintSetup.Scale = srcPrintSetup.Scale;
            destPrintSetup.UsePage = srcPrintSetup.UsePage;
            destPrintSetup.ValidSettings = srcPrintSetup.ValidSettings;
            destPrintSetup.VResolution = srcPrintSetup.VResolution;
        }
    }
}
