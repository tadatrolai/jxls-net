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
