using Jxls.Common;

namespace Jxls.Command
{
    public interface ICellDataUpdater
    {
        void UpdateCellData(CellData cellData, CellRef targetCell, IContext context);
    }
}
