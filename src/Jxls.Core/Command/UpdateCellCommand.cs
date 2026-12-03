using Jxls.Area;
using Jxls.Common;

namespace Jxls.Command
{
    public class UpdateCellCommand : AbstractCommand
    {
        public const string CommandName = "updateCell";

        private IArea? _area;
        public string? Updater { get; set; }
        public ICellDataUpdater? CellDataUpdater { get; set; }

        public override string Name => CommandName;

        public override ICommand AddArea(IArea area)
        {
            const string message = "You can only add a single cell area to '" + CommandName + "' command!";
            if (AreaList.Count >= 1)
            {
                throw new JxlsException(message);
            }
            if (area != null && area.Size.Height != 1 && area.Size.Width != 1)
            {
                throw new JxlsException(message);
            }
            _area = area;
            return base.AddArea(area!);
        }

        public override Size ApplyAt(CellRef cellRef, IContext context)
        {
            var updaterInstance = CreateCellDataUpdater(context);
            if (updaterInstance != null && _area != null && _area.Transformer != null)
            {
                var srcCell = _area.StartCellRef;
                var cellData = _area.Transformer.GetCellData(srcCell);
                if (cellData != null)
                {
                    updaterInstance.UpdateCellData(cellData, cellRef, context);
                }
            }
            return _area != null ? _area.ApplyAt(cellRef, context) : Size.ZeroSize;
        }

        private ICellDataUpdater? CreateCellDataUpdater(IContext context)
        {
            if (CellDataUpdater != null)
            {
                return CellDataUpdater;
            }
            if (Updater == null)
            {
                throw new JxlsException("updater must not be null");
            }
            object? updaterInstance = context.GetVar(Updater);
            if (updaterInstance is ICellDataUpdater u)
            {
                return u;
            }
            throw new JxlsException($"Value of var '{Updater}' must implement ICellDataUpdater!");
        }
    }
}
