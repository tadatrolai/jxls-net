using System;
using System.Collections.Generic;
using System.Text;
using System.Text.RegularExpressions;
using Jxls.Area;
using Jxls.Common;
using Jxls.Transform;
using Jxls.Util;

namespace Jxls.Formula
{
    public abstract class AbstractFormulaProcessor : IFormulaProcessor
    {
        protected const string RegexJointedLookBehind = @"(?<!U_\([^)]{0,100})";
        public const string RegexCellRef = @"([a-zA-Z_]+[a-zA-Z0-9_]*![a-zA-Z]+[0-9]+"
            + @"|[a-zA-Z_]+[a-zA-Z0-9_]*\[[a-zA-Z0-9 _]+\]"
            + @"|(?<!\d)[a-zA-Z]+[0-9]+"
            + @"|'[^?\\/:'*]+'![a-zA-Z]+[0-9]+)";
        public const string RegexCellRefExcludingJointed = RegexJointedLookBehind + RegexCellRef;
        private static readonly Regex RegexCellRefExcludingJointedPattern = new(RegexCellRefExcludingJointed, RegexOptions.Compiled);
        private static readonly Regex RegexCellRefPattern = new(RegexCellRef, RegexOptions.Compiled);
        private const string RegexJointedCellRef = @"U_\([^\)]+\)";
        public static readonly Regex RegexJointedCellRefPattern = new(RegexJointedCellRef, RegexOptions.Compiled);
        protected const string RegexExcludePrefixSymbols = @"(?<!\w)";

        public abstract void ProcessAreaFormulas(ITransformer transformer, IArea area);

        protected IDictionary<CellRef, List<CellRef>> BuildTargetCellRefMap(ITransformer transformer, IArea? area, CellData formulaCellData)
        {
            var targetCellRefMap = new Dictionary<CellRef, List<CellRef>>();
            var formulaCellRefs = GetFormulaCellRefs(formulaCellData.Formula);
            foreach (var cellRef in formulaCellRefs)
            {
                var pos = new CellRef(cellRef);
                if (pos.IsValid)
                {
                    if (pos.SheetName == null)
                    {
                        pos.SheetName = formulaCellData.SheetName;
                        pos.IgnoreSheetNameInFormat = true;
                    }
                    var targetCellDataList = new List<CellRef>(transformer.GetTargetCellRef(pos));
                    if (targetCellDataList.Count == 0 && area != null && !area.AreaRef.Contains(pos))
                    {
                        targetCellDataList.Add(pos);
                    }
                    targetCellRefMap[pos] = targetCellDataList;
                }
            }
            return targetCellRefMap;
        }

        protected IDictionary<string, List<CellRef>> BuildJointedCellRefMap(ITransformer transformer, CellData formulaCellData)
        {
            var jointedCellRefMap = new Dictionary<string, List<CellRef>>(StringComparer.Ordinal);
            var jointedCellRefs = GetJointedCellRefs(formulaCellData.Formula);
            foreach (var jointedCellRef in jointedCellRefs)
            {
                var nestedCellRefs = GetCellRefsFromJointedCellRef(jointedCellRef);
                var jointedCellRefList = new List<CellRef>();
                foreach (var cellRef in nestedCellRefs)
                {
                    var pos = new CellRef(cellRef);
                    if (pos.SheetName == null)
                    {
                        pos.SheetName = formulaCellData.SheetName;
                        pos.IgnoreSheetNameInFormat = true;
                    }
                    jointedCellRefList.AddRange(transformer.GetTargetCellRef(pos));
                }
                jointedCellRefMap[jointedCellRef] = jointedCellRefList;
            }
            return jointedCellRefMap;
        }

        protected List<string> GetCellRefsFromJointedCellRef(string jointedCellRef)
            => GetStringPartsByPattern(jointedCellRef, RegexCellRefPattern);

        public static List<string> GetFormulaCellRefs(string? formula)
            => GetStringPartsByPattern(formula, RegexCellRefExcludingJointedPattern);

        protected List<string> GetJointedCellRefs(string? formula)
            => GetStringPartsByPattern(formula, RegexJointedCellRefPattern);

        private static List<string> GetStringPartsByPattern(string? str, Regex pattern)
        {
            var cellRefs = new List<string>();
            if (str != null)
            {
                foreach (Match match in pattern.Matches(str))
                {
                    cellRefs.Add(match.Value);
                }
            }
            return cellRefs;
        }

        internal static string CreateTargetCellRef(IList<CellRef>? targetCellDataList)
        {
            if (targetCellDataList == null || targetCellDataList.Count == 0)
            {
                return string.Empty;
            }
            int size = targetCellDataList.Count;
            if (size == 1)
            {
                return targetCellDataList[0].CellName;
            }

            for (int i = 0; i < size - 1; i++)
            {
                if (!string.Equals(targetCellDataList[i].SheetName, targetCellDataList[i + 1].SheetName, StringComparison.Ordinal))
                {
                    return BuildCellRefsString(targetCellDataList);
                }
            }

            var upperLeft = targetCellDataList[0];
            var lowerRight = targetCellDataList[size - 1];
            int rowCount = lowerRight.Row - upperLeft.Row + 1;
            int colCount = lowerRight.Col - upperLeft.Col + 1;
            if (size != colCount * rowCount)
            {
                return BuildCellRefsString(targetCellDataList);
            }
            if (rowCount == 1 || colCount == 1)
            {
                return $"{upperLeft.CellName}:{lowerRight.CellName}";
            }

            int minRow = upperLeft.Row;
            int minCol = upperLeft.Col;
            int maxRow = minRow;
            int maxCol = minCol;
            foreach (var cell in targetCellDataList)
            {
                if (cell.Col < minCol) minCol = cell.Col;
                if (cell.Col > maxCol) maxCol = cell.Col;
                if (cell.Row < minRow) minRow = cell.Row;
                if (cell.Row > maxRow) maxRow = cell.Row;
            }
            if (!(maxRow == lowerRight.Row && minRow == upperLeft.Row && maxCol == lowerRight.Col && minCol == upperLeft.Col))
            {
                return BuildCellRefsString(targetCellDataList);
            }

            return $"{upperLeft.CellName}:{lowerRight.CellName}";
        }

        private static string BuildCellRefsString(IList<CellRef> cellRefs)
        {
            var sb = new StringBuilder();
            for (int i = 0; i < cellRefs.Count; i++)
            {
                if (i > 0) sb.Append(',');
                sb.Append(cellRefs[i].CellName);
            }
            return sb.ToString();
        }

        protected List<List<CellRef>> GroupByRanges(List<CellRef> cellRefList, int targetRangeCount)
        {
            var colRanges = GroupByColRange(cellRefList);
            if (targetRangeCount == 0 || colRanges.Count == targetRangeCount)
            {
                return colRanges;
            }
            var rowRanges = GroupByRowRange(cellRefList);
            return rowRanges.Count == targetRangeCount ? rowRanges : colRanges;
        }

        protected List<List<CellRef>> GroupByColRange(List<CellRef>? cellRefList)
        {
            var rangeList = new List<List<CellRef>>();
            if (cellRefList == null || cellRefList.Count == 0)
            {
                return rangeList;
            }
            var copy = new List<CellRef>(cellRefList);
            copy.Sort(new CellRefColPrecedenceComparator());

            string? sheetName = copy[0].SheetName;
            int row = copy[0].Row;
            int col = copy[0].Col;
            var currentRange = new List<CellRef> { copy[0] };
            bool rangeComplete = false;
            for (int i = 1; i < copy.Count; i++)
            {
                var cellRef = copy[i];
                if (!string.Equals(cellRef.SheetName, sheetName, StringComparison.Ordinal))
                {
                    rangeComplete = true;
                }
                else
                {
                    int rowDelta = cellRef.Row - row;
                    int colDelta = cellRef.Col - col;
                    if (rowDelta == 1 && colDelta == 0)
                    {
                        currentRange.Add(cellRef);
                    }
                    else
                    {
                        rangeComplete = true;
                    }
                }
                sheetName = cellRef.SheetName;
                row = cellRef.Row;
                col = cellRef.Col;
                if (rangeComplete)
                {
                    rangeList.Add(currentRange);
                    currentRange = new List<CellRef> { cellRef };
                    rangeComplete = false;
                }
            }
            rangeList.Add(currentRange);
            return rangeList;
        }

        protected List<List<CellRef>> GroupByRowRange(List<CellRef>? cellRefList)
        {
            var rangeList = new List<List<CellRef>>();
            if (cellRefList == null || cellRefList.Count == 0)
            {
                return rangeList;
            }
            var copy = new List<CellRef>(cellRefList);
            copy.Sort(new CellRefRowPrecedenceComparator());

            string? sheetName = copy[0].SheetName;
            int row = copy[0].Row;
            int col = copy[0].Col;
            var currentRange = new List<CellRef> { copy[0] };
            bool rangeComplete = false;
            for (int i = 1; i < copy.Count; i++)
            {
                var cellRef = copy[i];
                if (!string.Equals(cellRef.SheetName, sheetName, StringComparison.Ordinal))
                {
                    rangeComplete = true;
                }
                else
                {
                    int rowDelta = cellRef.Row - row;
                    int colDelta = cellRef.Col - col;
                    if (colDelta == 1 && rowDelta == 0)
                    {
                        currentRange.Add(cellRef);
                    }
                    else
                    {
                        rangeComplete = true;
                    }
                }
                sheetName = cellRef.SheetName;
                row = cellRef.Row;
                col = cellRef.Col;
                if (rangeComplete)
                {
                    rangeList.Add(currentRange);
                    currentRange = new List<CellRef> { cellRef };
                    rangeComplete = false;
                }
            }
            rangeList.Add(currentRange);
            return rangeList;
        }

        protected static string SheetNameRegex(CellRef cellRefKey)
            => cellRefKey.IgnoreSheetNameInFormat ? "(?<!!)" : string.Empty;

        protected static string EscapeReplacement(string replacement)
            => replacement.Replace("$", "$$");

        protected List<CellRef> CreateTargetCellRefListByColumn(CellRef targetFormulaCellRef, List<CellRef> targetCells, List<CellRef> cellRefsToExclude)
        {
            var resultCellList = new List<CellRef>();
            int col = targetFormulaCellRef.Col;
            foreach (var targetCell in targetCells)
            {
                if (targetCell.Col == col
                    && targetCell.Row < targetFormulaCellRef.Row
                    && !cellRefsToExclude.Contains(targetCell))
                {
                    resultCellList.Add(targetCell);
                }
            }
            return resultCellList;
        }

        protected class FormulaProcessorContext
        {
            public ITransformer Transformer { get; set; } = null!;
            public List<CellRef> TargetFormulaCells { get; set; } = new();
            public IDictionary<CellRef, List<CellRef>> TargetCellRefMap { get; set; } = new Dictionary<CellRef, List<CellRef>>();
            public IDictionary<string, List<CellRef>> JointedCellRefMap { get; set; } = new Dictionary<string, List<CellRef>>();
            public List<CellRef> UsedCellRefs { get; } = new();
            public bool IsFormulaCellRefsEmpty { get; set; }
            public bool IsFormulaJointedCellRefsEmpty { get; set; }
            public string TargetFormulaString { get; set; } = string.Empty;
            public CellRef TargetFormulaCellRef { get; set; } = null!;
        }

        protected void ProcessTargetFormulaCells(CellData formulaCellData, ITransformer transformer, IArea area)
        {
            transformer.Logger.Debug($"Processing formula cell {formulaCellData}");
            var fpc = CreateFormulaProcessorContext(formulaCellData, transformer, area);

            for (int i = 0; i < fpc.TargetFormulaCells.Count; i++)
            {
                fpc.TargetFormulaCellRef = fpc.TargetFormulaCells[i];
                fpc.TargetFormulaString = formulaCellData.Formula ?? string.Empty;
                if (formulaCellData.IsParameterizedFormulaCell && i < formulaCellData.EvaluatedFormulas.Count)
                {
                    fpc.TargetFormulaString = formulaCellData.EvaluatedFormulas[i];
                }
                ProcessTargetFormulaCell(i, formulaCellData, fpc);
            }
        }

        protected abstract void ProcessTargetFormulaCell(int i, CellData formulaCellData, FormulaProcessorContext fpc);

        protected FormulaProcessorContext CreateFormulaProcessorContext(CellData formulaCellData, ITransformer transformer, IArea area)
        {
            return new FormulaProcessorContext
            {
                Transformer = transformer,
                TargetFormulaCells = formulaCellData.TargetPos,
                TargetCellRefMap = BuildTargetCellRefMap(transformer, area, formulaCellData),
                JointedCellRefMap = BuildJointedCellRefMap(transformer, formulaCellData)
            };
        }

        protected void ProcessTargetFormula(CellData formulaCellData, FormulaProcessorContext fpc)
        {
            string? formattedSheet = fpc.TargetFormulaCellRef.FormattedSheetName;
            if (!string.IsNullOrEmpty(formattedSheet))
            {
                string sheetNameReplacementRegex = Regex.Escape(formattedSheet + CellRefUtil.SheetNameDelimiter);
                fpc.TargetFormulaString = Regex.Replace(fpc.TargetFormulaString, sheetNameReplacementRegex, string.Empty);
            }

            if (fpc.IsFormulaCellRefsEmpty && fpc.IsFormulaJointedCellRefsEmpty
                && (!formulaCellData.IsParameterizedFormulaCell || formulaCellData.IsJointedFormulaCell))
            {
                fpc.TargetFormulaString = formulaCellData.DefaultValue ?? "0";
            }

            if (!string.IsNullOrEmpty(fpc.TargetFormulaString))
            {
                fpc.Transformer.SetFormula(new CellRef(fpc.TargetFormulaCellRef), fpc.TargetFormulaString);
            }
        }
    }
}
