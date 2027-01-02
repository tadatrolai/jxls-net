using System;
using Jxls.Common;
using Jxls.Logging;
using NPOI.OpenXmlFormats.Spreadsheet;
using NPOI.SS.Util;
using NPOI.XSSF.UserModel;

namespace Jxls.Transform.Npoi
{
    /// <summary>
    /// Expands Excel Tables (<c>ListObject</c> / <see cref="XSSFTable"/>) cleanly when <c>jx:each</c>
    /// grows rows or columns inside a table:
    /// <list type="bullet">
    ///   <item>Updates <c>CT_Table.@ref</c> vertically and horizontally.</item>
    ///   <item>Synchronizes <c>CT_Table.autoFilter.@ref</c> (excluding the totals row when present).</item>
    ///   <item>Preserves at least one data row when <c>jx:each</c> renders 0 items so Excel never triggers a repair dialog.</item>
    /// </list>
    /// </summary>
    public static class TableRangeAdjuster
    {
        public static void AdjustTables(XSSFSheet xssfSheet, CellRef refCell, Size size, IJxlsLogger logger)
        {
            if (xssfSheet == null || string.IsNullOrEmpty(refCell.SheetName))
            {
                return;
            }

            try
            {
                var tables = xssfSheet.GetTables();
                if (tables == null || tables.Count == 0)
                {
                    return;
                }

                foreach (XSSFTable table in tables)
                {
                    CT_Table ctTable = table.GetCTTable();
                    if (ctTable == null || string.IsNullOrWhiteSpace(ctTable.@ref))
                    {
                        continue;
                    }

                    CellRangeAddress tableRange = CellRangeAddress.ValueOf(ctTable.@ref);
                    bool colInside = refCell.Col >= tableRange.FirstColumn && refCell.Col <= tableRange.LastColumn;
                    bool rowInside = refCell.Row >= tableRange.FirstRow && refCell.Row <= tableRange.LastRow;
                    if (!colInside || !rowInside)
                    {
                        continue;
                    }

                    int headerRows = ctTable.headerRowCount > 0 ? (int)ctTable.headerRowCount : 1;
                    int totalsRows = (int)ctTable.totalsRowCount;

                    int minDataLastRow = tableRange.FirstRow + Math.Max(headerRows, 1);
                    int computedLastRow = size.Height > 0
                        ? Math.Max(minDataLastRow, refCell.Row + size.Height - 1 + totalsRows)
                        : Math.Max(minDataLastRow, tableRange.FirstRow + headerRows + totalsRows);

                    int computedLastCol = size.Width > 0
                        ? Math.Max(tableRange.LastColumn, refCell.Col + size.Width - 1)
                        : tableRange.LastColumn;

                    var newTableRange = new CellRangeAddress(
                        tableRange.FirstRow,
                        computedLastRow,
                        tableRange.FirstColumn,
                        computedLastCol);

                    ctTable.@ref = newTableRange.FormatAsString();

                    // Keep table-scoped AutoFilter synchronized (covers header + data rows, excluding totals row)
                    if (ctTable.autoFilter != null)
                    {
                        int afLastRow = Math.Max(tableRange.FirstRow, computedLastRow - totalsRows);
                        var newAfRange = new CellRangeAddress(
                            tableRange.FirstRow,
                            afLastRow,
                            tableRange.FirstColumn,
                            computedLastCol);
                        ctTable.autoFilter.@ref = newAfRange.FormatAsString();
                    }

                    table.UpdateReferences();
                }
            }
            catch (Exception ex)
            {
                logger.Warn(ex, $"Unable to adjust Excel Table range on sheet '{refCell.SheetName}'");
            }
        }
    }
}
