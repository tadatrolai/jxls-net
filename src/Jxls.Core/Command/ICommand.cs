using System.Collections.Generic;
using Jxls.Area;
using Jxls.Common;

namespace Jxls.Command
{
    public interface ICommand
    {
        string Name { get; }
        List<IArea> AreaList { get; }
        ICommand AddArea(IArea area);
        Size ApplyAt(CellRef cellRef, IContext context);
        void Reset();
        string? ShiftMode { get; set; }
        bool? LockRange { get; set; }
        void SetLockRange(string? isLock);
    }
}
