using System;
using Jxls.Common;
using NPOI.SS.UserModel;

namespace Jxls.Transform.Npoi
{
    /// <summary>
    /// Writable cell value implementation for Hyperlink.
    /// </summary>
    public class WritableHyperlink : IWritableCellValue
    {
        public const string LinkUrl = "URL";
        public const string LinkDocument = "DOCUMENT";
        public const string LinkEmail = "EMAIL";
        public const string LinkFile = "FILE";

        public string Address { get; set; }
        public string Title { get; set; }
        public HyperlinkType LinkType { get; }
        private ICellStyle? _linkStyle;

        public WritableHyperlink(string address, string title)
            : this(address, title, LinkUrl)
        {
        }

        public WritableHyperlink(string address, string title, string linkTypeString)
        {
            Address = address;
            Title = title;
            LinkType = linkTypeString switch
            {
                LinkUrl => HyperlinkType.Url,
                LinkDocument => HyperlinkType.Document,
                LinkEmail => HyperlinkType.Email,
                LinkFile => HyperlinkType.File,
                _ => throw new ArgumentException(
                    $"Link type must be one of the following values: {LinkUrl},{LinkDocument},{LinkEmail},{LinkFile}",
                    nameof(linkTypeString))
            };
        }

        public WritableHyperlink(string address, string title, HyperlinkType linkType)
        {
            Address = address;
            Title = title;
            LinkType = linkType;
        }

        /// <summary>
        /// Creates an internal workbook hyperlink (<see cref="HyperlinkType.Document"/>) pointing to a target
        /// sheet and cell reference (e.g. <c>'Sales Summary'!A1</c>), automatically quoting sheet names when needed.
        /// </summary>
        public static WritableHyperlink SheetLink(string sheetName, string cellRef = "A1", string? title = null)
        {
            if (string.IsNullOrWhiteSpace(sheetName))
            {
                throw new ArgumentException("Sheet name cannot be null or empty.", nameof(sheetName));
            }
            string targetCell = string.IsNullOrWhiteSpace(cellRef) ? "A1" : cellRef.Trim();
            string formattedSheet = NeedsSheetQuoting(sheetName)
                ? $"'{sheetName.Replace("'", "''")}'"
                : sheetName;
            string address = $"{formattedSheet}!{targetCell}";
            return new WritableHyperlink(address, title ?? sheetName, HyperlinkType.Document);
        }

        private static bool NeedsSheetQuoting(string sheetName)
        {
            for (int i = 0; i < sheetName.Length; i++)
            {
                char c = sheetName[i];
                if (!char.IsLetterOrDigit(c) && c != '_')
                {
                    return true;
                }
            }
            return false;
        }

        public object WriteToCell(ICell cell, IContext context)
        {
            IWorkbook workbook = cell.Sheet.Workbook;
            ICreationHelper createHelper = workbook.GetCreationHelper();
            IHyperlink hyperlink = createHelper.CreateHyperlink(LinkType);
            hyperlink.Address = Address;
            cell.Hyperlink = hyperlink;
            hyperlink.Label = Title; // after setting Hyperlink!
            cell.SetCellValue(Title);
            _linkStyle ??= cell.CellStyle;
            cell.CellStyle = _linkStyle;
            return cell;
        }
    }
}
