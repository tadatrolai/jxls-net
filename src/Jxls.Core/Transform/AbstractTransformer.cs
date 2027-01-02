using System;
using System.Collections.Generic;
using System.IO;
using Jxls.Area;
using Jxls.Builder;
using Jxls.Command;
using Jxls.Common;
using Jxls.Logging;

namespace Jxls.Transform
{
    public abstract class AbstractTransformer : ITransformer
    {
        public bool IgnoreColumnProps { get; protected set; }
        public bool IgnoreRowProps { get; protected set; }
        protected readonly Dictionary<string, SheetData> SheetMap = new(StringComparer.Ordinal);
        public bool IsEvaluateFormulas { get; set; }
        public bool IsFullFormulaRecalculationOnOpening { get; set; }
        public virtual bool IsForwardOnly => false;
        public abstract IJxlsLogger Logger { get; set; }

        public abstract void Transform(CellRef srcCellRef, CellRef targetCellRef, IContext context, bool updateRowHeight);
        public abstract void SetOutputStream(Stream outputStream);
        public abstract void Write();
        public abstract void SetFormula(CellRef cellRef, string formulaString);
        public abstract void ResetArea(AreaRef areaRef);
        public abstract void ClearCell(CellRef cellRef);
        public abstract List<CellData> GetCommentedCells();
        public abstract void SetHidden(string sheetName, bool hidden);
        public abstract void UpdateRowHeight(string? srcSheetName, int srcRowNum, string? targetSheetName, int targetRowNum);
        public abstract void DataValidation(IArea area, Size size, EachCommand.Direction direction);
        public abstract void SetSheetCreator(ISheetCreator sheetCreator);

        public virtual List<CellRef> GetTargetCellRef(CellRef cellRef)
        {
            var cellData = GetCellData(cellRef);
            return cellData != null ? cellData.TargetPos : new List<CellRef>();
        }

        public virtual void ResetTargetCellRefs()
        {
            foreach (var sheetData in SheetMap.Values)
            {
                for (int i = 0; i < sheetData.NumberOfRows; i++)
                {
                    var rowData = sheetData.GetRowData(i);
                    if (rowData != null)
                    {
                        for (int j = 0; j < rowData.NumberOfCells; j++)
                        {
                            var cellData = rowData.GetCellData(j);
                            cellData?.ResetTargetPos();
                        }
                    }
                }
            }
        }

        public virtual CellData? GetCellData(CellRef? cellRef)
        {
            if (cellRef == null || cellRef.SheetName == null)
            {
                return null;
            }
            if (!SheetMap.TryGetValue(cellRef.SheetName, out var sheetData))
            {
                return null;
            }
            var rowData = sheetData.GetRowData(cellRef.Row);
            return rowData?.GetCellData(cellRef.Col);
        }

        public virtual void SetIgnoreColumnProps(bool ignoreColumnProps) => IgnoreColumnProps = ignoreColumnProps;
        public virtual void SetIgnoreRowProps(bool ignoreRowProps) => IgnoreRowProps = ignoreRowProps;

        public virtual ISet<CellData> GetFormulaCells()
        {
            var formulaCells = new HashSet<CellData>();
            foreach (var sheetData in SheetMap.Values)
            {
                for (int i = 0; i < sheetData.NumberOfRows; i++)
                {
                    var rowData = sheetData.GetRowData(i);
                    if (rowData != null)
                    {
                        for (int j = 0; j < rowData.NumberOfCells; j++)
                        {
                            var cellData = rowData.GetCellData(j);
                            if (cellData != null && cellData.IsFormulaCell)
                            {
                                formulaCells.Add(cellData);
                            }
                        }
                    }
                }
            }
            return formulaCells;
        }

        public virtual bool DeleteSheet(string sheetName) => SheetMap.Remove(sheetName);

        public virtual void AdjustTableSize(CellRef refCell, Size size) { }

        public virtual void GroupRows(string sheetName, int fromRow, int toRow, bool collapse = false) { }

        public virtual void Dispose() { }

        public virtual void WriteButNotCloseStream()
            => throw new NotSupportedException($"WriteButNotCloseStream operation is not implemented in {GetType().Name}");
    }
}
