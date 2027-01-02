using Jxls.Builder.Xls;
using NPOI.SS.UserModel;

namespace Jxls.Transform.Npoi
{
    /// <summary>
    /// NPOI utility methods.
    /// </summary>
    public class NpoiUtil
    {
        public static void SetCellComment(ICell cell, string? commentText, string? commentAuthor, IClientAnchor? anchor)
        {
            ISheet sheet = cell.Sheet;
            IWorkbook wb = sheet.Workbook;
            IDrawing<IShape> drawing = sheet.CreateDrawingPatriarch();
            ICreationHelper factory = wb.GetCreationHelper();
            if (anchor == null)
            {
                anchor = factory.CreateClientAnchor();
                anchor.Col1 = cell.ColumnIndex + 1;
                anchor.Col2 = cell.ColumnIndex + 3;
                anchor.Row1 = cell.RowIndex;
                anchor.Row2 = cell.RowIndex + 2;
            }
            IComment comment = drawing.CreateCellComment(anchor);
            comment.String = factory.CreateRichTextString(commentText ?? string.Empty);
            comment.Author = commentAuthor ?? string.Empty;
            cell.CellComment = comment;
        }

        /// <summary>
        /// Helper method callable from expressions in Excel cells.
        /// </summary>
        public IWritableCellValue Hyperlink(string address, string title, string linkTypeString)
            => new WritableHyperlink(address, title, linkTypeString);

        /// <summary>
        /// Helper method callable from expressions in Excel cells.
        /// </summary>
        public IWritableCellValue Hyperlink(string address, string title)
            => new WritableHyperlink(address, title);

        /// <summary>
        /// Helper method callable from expressions in Excel cells to create an internal sheet-to-sheet hyperlink
        /// (e.g. <c>${util.SheetLink("Details", "A1", "View Details")}</c>).
        /// </summary>
        public IWritableCellValue SheetLink(string sheetName, string cellRef = "A1", string? title = null)
            => WritableHyperlink.SheetLink(sheetName, cellRef, title);

        public static bool IsJxComment(string? cellComment)
        {
            if (cellComment == null) return false;
            string[] commentLines = cellComment.Split('\n');
            foreach (string commentLine in commentLines)
            {
                string trimmed = commentLine.Trim();
                if (XlsCommentAreaBuilder.IsCommandString(trimmed))
                {
                    return true;
                }
                if (trimmed.EndsWith(">") || trimmed.StartsWith("<"))
                {
                    return true;
                }
            }
            return false;
        }
    }
}
