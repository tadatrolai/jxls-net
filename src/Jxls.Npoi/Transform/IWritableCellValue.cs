using Jxls.Common;
using NPOI.SS.UserModel;

namespace Jxls.Transform.Npoi
{
    /// <summary>
    /// Defines an interface for a cell value which knows how to write itself to a cell.
    /// </summary>
    public interface IWritableCellValue
    {
        object WriteToCell(ICell cell, IContext context);
    }
}
