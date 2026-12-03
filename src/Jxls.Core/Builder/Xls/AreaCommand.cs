using Jxls.Command;
using Jxls.Common;

namespace Jxls.Builder.Xls
{
    public class AreaCommand : AbstractCommand
    {
        public const string CommandName = "area";

        public override string Name => CommandName;

        public override Size ApplyAt(CellRef cellRef, IContext context) => Size.ZeroSize;

        public void SetSheetStreaming(string ignored) { }
    }
}
