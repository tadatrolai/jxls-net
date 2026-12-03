using System.Collections.Generic;
using NPOI.SS.UserModel;
using NPOI.SS.Util;

namespace Jxls.Transform.Npoi
{
    public class NpoiConditionalFormatting
    {
        public List<IConditionalFormattingRule> Rules { get; } = new();
        public List<CellRangeAddress> Ranges { get; }

        internal NpoiConditionalFormatting(IConditionalFormatting conditionalFormatting)
        {
            for (int i = 0; i < conditionalFormatting.NumberOfRules; i++)
            {
                Rules.Add(conditionalFormatting.GetRule(i));
            }
            Ranges = new List<CellRangeAddress>(conditionalFormatting.GetFormattingRanges());
        }
    }
}
