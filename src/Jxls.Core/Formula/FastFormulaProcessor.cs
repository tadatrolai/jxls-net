using System;
using System.Collections.Generic;
using System.Text.RegularExpressions;
using Jxls.Area;
using Jxls.Common;
using Jxls.Transform;

namespace Jxls.Formula
{
    public class FastFormulaProcessor : AbstractFormulaProcessor
    {
        public override void ProcessAreaFormulas(ITransformer transformer, IArea area)
        {
            foreach (var formulaCellData in transformer.GetFormulaCells())
            {
                if (!(area != null && area.AreaRef != null &&
                      !string.Equals(area.AreaRef.SheetName, formulaCellData.SheetName, StringComparison.Ordinal)))
                {
                    ProcessTargetFormulaCells(formulaCellData, transformer, area!);
                }
            }
        }

        protected override void ProcessTargetFormulaCell(int i, CellData formulaCellData, FormulaProcessorContext fpc)
        {
            ProcessTargetCellRefMap(i, formulaCellData, fpc.TargetFormulaCellRef, fpc);
            ProcessJointedCellRefMap(i, fpc);
            ProcessTargetFormula(formulaCellData, fpc);
        }

        private void ProcessTargetCellRefMap(int i, CellData formulaCellData, CellRef targetFormulaCellRef, FormulaProcessorContext fpc)
        {
            fpc.IsFormulaCellRefsEmpty = true;
            foreach (var cellRefEntry in fpc.TargetCellRefMap)
            {
                var targetCells = cellRefEntry.Value;
                if (targetCells.Count == 0)
                {
                    continue;
                }
                fpc.IsFormulaCellRefsEmpty = false;
                string replacementString;
                if (formulaCellData.Strategy == CellData.FormulaStrategy.BY_COLUMN)
                {
                    var targetCellRefs = CreateTargetCellRefListByColumn(targetFormulaCellRef, targetCells, fpc.UsedCellRefs);
                    fpc.UsedCellRefs.AddRange(targetCellRefs);
                    replacementString = CreateTargetCellRef(targetCellRefs);
                }
                else if (targetCells.Count == fpc.TargetFormulaCells.Count)
                {
                    replacementString = targetCells[i].CellName;
                }
                else
                {
                    var rangeList = GroupByRanges(targetCells, fpc.TargetFormulaCells.Count);
                    if (rangeList.Count == fpc.TargetFormulaCells.Count)
                    {
                        replacementString = CreateTargetCellRef(rangeList[i]);
                    }
                    else
                    {
                        replacementString = CreateTargetCellRef(targetCells);
                    }
                }

                string from = RegexJointedLookBehind
                    + SheetNameRegex(cellRefEntry.Key)
                    + GetStrictCellNameRegex(Regex.Escape(cellRefEntry.Key.CellName));
                string to = EscapeReplacement(replacementString);
                fpc.TargetFormulaString = Regex.Replace(fpc.TargetFormulaString, from, to);
            }
        }

        private void ProcessJointedCellRefMap(int i, FormulaProcessorContext fpc)
        {
            fpc.IsFormulaJointedCellRefsEmpty = true;
            foreach (var jointedCellRefEntry in fpc.JointedCellRefMap)
            {
                var targetCellRefList = jointedCellRefEntry.Value;
                if (targetCellRefList.Count == 0)
                {
                    continue;
                }
                fpc.IsFormulaJointedCellRefsEmpty = false;
                var rangeList = GroupByRanges(targetCellRefList, fpc.TargetFormulaCells.Count);
                string replacementString = rangeList.Count == fpc.TargetFormulaCells.Count
                    ? CreateTargetCellRef(rangeList[i])
                    : CreateTargetCellRef(targetCellRefList);

                fpc.TargetFormulaString = Regex.Replace(
                    fpc.TargetFormulaString,
                    Regex.Escape(jointedCellRefEntry.Key),
                    EscapeReplacement(replacementString));
            }
        }

        private static string GetStrictCellNameRegex(string name)
            => $"(?<=[^A-Z]|^){name}(?=\\D|$)";
    }
}
