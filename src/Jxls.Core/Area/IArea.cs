using System.Collections.Generic;
using Jxls.Command;
using Jxls.Common;
using Jxls.Formula;
using Jxls.Transform;

namespace Jxls.Area
{
    public interface IArea
    {
        Size ApplyAt(CellRef cellRef, IContext context);
        CellRef StartCellRef { get; }
        Size Size { get; }
        AreaRef AreaRef { get; }
        List<CommandData> CommandDataList { get; }
        void AddCommand(AreaRef areaRef, ICommand command);
        ITransformer? Transformer { get; }
        void ProcessFormulas(IFormulaProcessor formulaProcessor);
        void AddAreaListener(IAreaListener listener);
        List<IAreaListener> AreaListeners { get; }
        List<ICommand> FindCommandByName(string name);
        void Reset();
        ICommand? ParentCommand { get; set; }
        void ClearCells();
    }
}
