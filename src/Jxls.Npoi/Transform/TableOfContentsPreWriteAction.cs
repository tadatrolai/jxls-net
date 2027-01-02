using System;
using System.Collections.Generic;
using Jxls.Builder;
using Jxls.Command.Npoi;
using Jxls.Common;
using Jxls.Transform;
using NPOI.SS.UserModel;
using NPOI.SS.Util;

namespace Jxls.Transform.Npoi
{
    /// <summary>
    /// Configuration options for automatically generating a navigable Table of Contents worksheet.
    /// </summary>
    public class TocOptions
    {
        /// <summary>Name of the generated TOC worksheet. Defaults to <c>"Contents"</c>.</summary>
        public string SheetName { get; set; } = "Contents";

        /// <summary>Heading title displayed in cell A1 of the TOC worksheet.</summary>
        public string Title { get; set; } = "Table of Contents";

        /// <summary>Whether to include hidden/very-hidden sheets in the TOC. Defaults to <c>false</c>.</summary>
        public bool IncludeHiddenSheets { get; set; } = false;

        /// <summary>Optional set of worksheet names to exclude from the TOC (case-insensitive).</summary>
        public HashSet<string> ExcludeSheets { get; } = new(StringComparer.OrdinalIgnoreCase);

        /// <summary>Whether to insert a clickable back-to-TOC link on each target sheet. Defaults to <c>true</c>.</summary>
        public bool IncludeBackLinks { get; set; } = true;

        /// <summary>Display text for the back-to-TOC hyperlink.</summary>
        public string BackLinkText { get; set; } = "← Back to Contents";

        /// <summary>
        /// Optional explicit cell reference on target sheets for the back-link (e.g. <c>"G1"</c>).
        /// When <c>null</c>, places the link at <c>A1</c> if blank, otherwise in the next free column of row 1.
        /// </summary>
        public string? BackLinkCell { get; set; }

        /// <summary>Whether to activate and select the TOC worksheet as the initial sheet when opened. Defaults to <c>true</c>.</summary>
        public bool ActivateTocSheet { get; set; } = true;
    }

    /// <summary>
    /// Pre-write action that generates a styled Table of Contents worksheet at index 0 with clickable
    /// internal hyperlinks to every visible worksheet and optional return links on each target worksheet.
    /// </summary>
    public class TableOfContentsPreWriteAction : IPreWriteAction
    {
        private readonly TocOptions _options;

        public TableOfContentsPreWriteAction(TocOptions? options = null)
        {
            _options = options ?? new TocOptions();
        }

        public void PreWrite(ITransformer transformer, IPublicContext context)
        {
            if (transformer is not NpoiTransformer npoiTransformer) return;
            var workbook = npoiTransformer.Workbook;
            if (workbook == null) return;

            string tocSheetName = string.IsNullOrWhiteSpace(_options.SheetName) ? "Contents" : _options.SheetName.Trim();

            // Remove existing sheet with the same name so re-runs stay clean
            int existingIdx = workbook.GetSheetIndex(tocSheetName);
            if (existingIdx >= 0)
            {
                workbook.RemoveSheetAt(existingIdx);
            }

            // Collect target sheets before creating TOC
            var targetSheets = new List<ISheet>();
            for (int i = 0; i < workbook.NumberOfSheets; i++)
            {
                var sheet = workbook.GetSheetAt(i);
                if (string.Equals(sheet.SheetName, tocSheetName, StringComparison.OrdinalIgnoreCase)) continue;
                if (_options.ExcludeSheets.Contains(sheet.SheetName)) continue;
                if (!_options.IncludeHiddenSheets && (workbook.IsSheetHidden(i) || workbook.IsSheetVeryHidden(i))) continue;
                targetSheets.Add(sheet);
            }

            var tocSheet = workbook.CreateSheet(tocSheetName);
            workbook.SetSheetOrder(tocSheetName, 0);

            var creationHelper = workbook.GetCreationHelper();

            // Styles
            var titleStyle = workbook.CreateCellStyle();
            var titleFont = workbook.CreateFont();
            titleFont.IsBold = true;
            titleFont.FontHeightInPoints = 14;
            titleStyle.SetFont(titleFont);

            var headerStyle = workbook.CreateCellStyle();
            var headerFont = workbook.CreateFont();
            headerFont.IsBold = true;
            headerFont.Color = IndexedColors.White.Index;
            headerStyle.SetFont(headerFont);
            headerStyle.FillForegroundColor = IndexedColors.DarkBlue.Index;
            headerStyle.FillPattern = FillPattern.SolidForeground;

            var linkStyle = workbook.CreateCellStyle();
            var linkFont = workbook.CreateFont();
            linkFont.Underline = FontUnderlineType.Single;
            linkFont.Color = IndexedColors.Blue.Index;
            linkStyle.SetFont(linkFont);

            // Title row
            var titleRow = tocSheet.CreateRow(0);
            var titleCell = titleRow.CreateCell(0);
            titleCell.SetCellValue(_options.Title);
            titleCell.CellStyle = titleStyle;

            // Header row
            var headerRow = tocSheet.CreateRow(2);
            string[] headers = { "#", "Worksheet", "Rows", "Navigation" };
            for (int c = 0; c < headers.Length; c++)
            {
                var hc = headerRow.CreateCell(c);
                hc.SetCellValue(headers[c]);
                hc.CellStyle = headerStyle;
            }

            // Populate TOC entries + optional back-links
            for (int i = 0; i < targetSheets.Count; i++)
            {
                var target = targetSheets[i];
                var row = tocSheet.CreateRow(3 + i);

                row.CreateCell(0).SetCellValue(i + 1);
                row.CreateCell(1).SetCellValue(target.SheetName);
                int populatedRows = target.PhysicalNumberOfRows;
                row.CreateCell(2).SetCellValue(populatedRows);

                var navCell = row.CreateCell(3);
                string jumpAddress = HyperlinkCommand.FormatDocumentAddress($"{target.SheetName}!A1");
                var link = creationHelper.CreateHyperlink(HyperlinkType.Document);
                link.Address = jumpAddress;
                navCell.Hyperlink = link;
                navCell.SetCellValue($"Open {target.SheetName}");
                link.Label = $"Open {target.SheetName}";
                navCell.CellStyle = linkStyle;

                if (_options.IncludeBackLinks)
                {
                    AddBackLink(target, tocSheetName, creationHelper, linkStyle);
                }
            }

            tocSheet.SetColumnWidth(0, 6 * 256);
            tocSheet.SetColumnWidth(1, 30 * 256);
            tocSheet.SetColumnWidth(2, 12 * 256);
            tocSheet.SetColumnWidth(3, 30 * 256);

            if (_options.ActivateTocSheet)
            {
                workbook.SetActiveSheet(0);
                workbook.SetSelectedTab(0);
            }
        }

        private void AddBackLink(ISheet targetSheet, string tocSheetName, ICreationHelper creationHelper, ICellStyle linkStyle)
        {
            int rowIdx = 0;
            int colIdx = 0;

            if (!string.IsNullOrWhiteSpace(_options.BackLinkCell))
            {
                var cellReference = new CellReference(_options.BackLinkCell);
                rowIdx = Math.Max(0, cellReference.Row);
                colIdx = Math.Max(0, (int)cellReference.Col);
            }
            else
            {
                var row0 = targetSheet.GetRow(0);
                if (row0 != null)
                {
                    var a1 = row0.GetCell(0);
                    if (a1 != null && a1.CellType != CellType.Blank)
                    {
                        colIdx = Math.Max(1, (int)row0.LastCellNum);
                    }
                }
            }

            var targetRow = targetSheet.GetRow(rowIdx) ?? targetSheet.CreateRow(rowIdx);
            var backCell = targetRow.GetCell(colIdx) ?? targetRow.CreateCell(colIdx);
            var backLink = creationHelper.CreateHyperlink(HyperlinkType.Document);
            backLink.Address = HyperlinkCommand.FormatDocumentAddress($"{tocSheetName}!A1");
            backCell.Hyperlink = backLink;
            backCell.SetCellValue(_options.BackLinkText);
            backLink.Label = _options.BackLinkText;
            backCell.CellStyle = linkStyle;
        }
    }
}
