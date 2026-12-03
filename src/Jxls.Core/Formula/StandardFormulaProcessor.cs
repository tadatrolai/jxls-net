using System;
using System.Collections.Generic;
using System.Text.RegularExpressions;
using Jxls.Area;
using Jxls.Common;
using Jxls.Transform;

namespace Jxls.Formula
{
    public class StandardFormulaProcessor : AbstractFormulaProcessor
    {
        private const int MaxNumArgsForSum = 255;

        public override void ProcessAreaFormulas(ITransformer transformer, IArea area)
        {
            foreach (var formulaCellData in transformer.GetFormulaCells())
            {
                if (formulaCellData.Area != null &&
                    string.Equals(area.AreaRef.SheetName, formulaCellData.SheetName, StringComparison.Ordinal))
                {
                    ProcessTargetFormulaCells(formulaCellData, transformer, area);
                }
            }
        }

        protected override void ProcessTargetFormulaCell(int i, CellData formulaCellData, FormulaProcessorContext fpc)
        {
            var formulaSourceAreaRef = formulaCellData.Area!.AreaRef;
            var formulaTargetAreaRef = formulaCellData.TargetParentAreaRef[i];
            ProcessTargetCellRefMap(formulaCellData, fpc.TargetFormulaCellRef, formulaSourceAreaRef, formulaTargetAreaRef, fpc);
            ProcessJointedCellRefMap(fpc.TargetFormulaCellRef, formulaSourceAreaRef, formulaTargetAreaRef, fpc);
            ProcessTargetFormula(formulaCellData, fpc);
        }

        private void ProcessTargetCellRefMap(
            CellData formulaCellData,
            CellRef targetFormulaCellRef,
            AreaRef formulaSourceAreaRef,
            AreaRef formulaTargetAreaRef,
            FormulaProcessorContext fpc)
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
                var replacementCells = FindFormulaCellRefReplacements(
                    fpc.Transformer, targetFormulaCellRef, formulaSourceAreaRef,
                    formulaTargetAreaRef, cellRefEntry.Key, targetCells);

                if (formulaCellData.Strategy == CellData.FormulaStrategy.BY_COLUMN)
                {
                    replacementCells = CreateTargetCellRefListByColumn(targetFormulaCellRef, replacementCells, fpc.UsedCellRefs);
                    fpc.UsedCellRefs.AddRange(replacementCells);
                }

                string replacementString = CreateTargetCellRef(replacementCells);
                if (fpc.TargetFormulaString.StartsWith("SUM", StringComparison.Ordinal)
                    && CountOccurrences(replacementString, ',') >= MaxNumArgsForSum)
                {
                    fpc.TargetFormulaString = replacementString.Replace(",", "+");
                }
                else
                {
                    string from = RegexJointedLookBehind
                        + SheetNameRegex(cellRefEntry.Key)
                        + RegexExcludePrefixSymbols
                        + Regex.Escape(cellRefEntry.Key.CellName);
                    string to = EscapeReplacement(replacementString);
                    fpc.TargetFormulaString = Regex.Replace(fpc.TargetFormulaString, from, to);
                }
            }
        }

        private void ProcessJointedCellRefMap(
            CellRef targetFormulaCellRef,
            AreaRef formulaSourceAreaRef,
            AreaRef formulaTargetAreaRef,
            FormulaProcessorContext fpc)
        {
            fpc.IsFormulaJointedCellRefsEmpty = true;
            foreach (var jointedCellRefEntry in fpc.JointedCellRefMap)
            {
                var targetCellRefList = jointedCellRefEntry.Value;
                if (targetCellRefList.Count == 0)
                {
                    continue;
                }
                targetCellRefList.Sort();
                fpc.IsFormulaJointedCellRefsEmpty = false;
                var replacementCells = FindFormulaCellRefReplacements(
                    fpc.Transformer, targetFormulaCellRef, formulaSourceAreaRef,
                    formulaTargetAreaRef, null, targetCellRefList);
                string replacementString = CreateTargetCellRef(replacementCells);
                fpc.TargetFormulaString = Regex.Replace(
                    fpc.TargetFormulaString,
                    Regex.Escape(jointedCellRefEntry.Key),
                    EscapeReplacement(replacementString));
            }
        }

        private static List<CellRef> FindFormulaCellRefReplacements(
            ITransformer transformer,
            CellRef targetFormulaCellRef,
            AreaRef formulaSourceAreaRef,
            AreaRef formulaTargetAreaRef,
            CellRef? cellReference,
            List<CellRef> cellReferenceTargets)
        {
            if (cellReference != null && !formulaSourceAreaRef.Contains(cellReference))
            {
                var cellRefData = transformer.GetCellData(cellReference);
                if (cellRefData != null && cellRefData.TargetParentAreaRef.Count > 0)
                {
                    var targetReferences = new List<CellRef>();
                    foreach (var targetAreaRef in cellRefData.TargetParentAreaRef)
                    {
                        if (targetAreaRef.Contains(targetFormulaCellRef))
                        {
                            foreach (var targetRef in cellReferenceTargets)
                            {
                                if (targetAreaRef.Contains(targetRef))
                                {
                                    targetReferences.Add(targetRef);
                                }
                            }
                            return targetReferences;
                        }
                    }
                }
                return cellReferenceTargets;
            }
            return FindRelevantCellReferences(cellReferenceTargets, formulaTargetAreaRef);
        }

        private static List<CellRef> FindRelevantCellReferences(List<CellRef> cellReferenceTargets, AreaRef targetFormulaArea)
        {
            var relevantCellRefs = new List<CellRef>(cellReferenceTargets.Count);
            foreach (var targetCellRef in cellReferenceTargets)
            {
                if (targetFormulaArea.Contains(targetCellRef))
                {
                    relevantCellRefs.Add(targetCellRef);
                }
            }
            return relevantCellRefs;
        }

        private static int CountOccurrences(string str, char symbol)
        {
            int count = 0;
            for (int i = 0; i < str.Length; i++)
            {
                if (str[i] == symbol) count++;
            }
            return count;
        }
    }
}
