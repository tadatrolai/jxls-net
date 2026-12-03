using Jxls.Area;
using Jxls.Common;

namespace Jxls.Command
{
    public class IfCommand : AbstractCommand
    {
        public const string CommandName = "if";

        public string? Condition { get; set; }
        public IArea IfArea { get; private set; } = XlsArea.EmptyArea;
        public IArea ElseArea { get; private set; } = XlsArea.EmptyArea;

        public IfCommand() { }

        public IfCommand(string condition)
        {
            Condition = condition;
        }

        public IfCommand(string condition, XlsArea ifArea)
            : this(condition, ifArea, XlsArea.EmptyArea)
        {
        }

        public IfCommand(string condition, IArea? ifArea, IArea? elseArea)
        {
            Condition = condition;
            IfArea = ifArea ?? XlsArea.EmptyArea;
            ElseArea = elseArea ?? XlsArea.EmptyArea;
            base.AddArea(IfArea);
            base.AddArea(ElseArea);
        }

        public override string Name => CommandName;

        public override ICommand AddArea(IArea area)
        {
            if (AreaList.Count >= 2)
            {
                throw new JxlsException("Cannot add any more areas to this IfCommand. You can add only 1 area for 'if' part and 1 area for 'else' part");
            }
            if (AreaList.Count == 0)
            {
                IfArea = area;
            }
            else
            {
                ElseArea = area;
            }
            return base.AddArea(area);
        }

        public override Size ApplyAt(CellRef cellRef, IContext context)
        {
            if (Condition != null && context.IsConditionTrue(Condition))
            {
                return IfArea.ApplyAt(cellRef, context);
            }
            return ElseArea.ApplyAt(cellRef, context);
        }
    }
}
