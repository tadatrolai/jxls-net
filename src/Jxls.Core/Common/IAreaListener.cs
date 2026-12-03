namespace Jxls.Common
{
    public interface IAreaListener
    {
        void BeforeApplyAtCell(CellRef cellRef, IContext context);
        void AfterApplyAtCell(CellRef cellRef, IContext context);
        void BeforeTransformCell(CellRef srcCell, CellRef targetCell, IContext context);
        void AfterTransformCell(CellRef srcCell, CellRef targetCell, IContext context);
    }
}
