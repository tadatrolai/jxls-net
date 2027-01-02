using System.Collections.Generic;
using System.IO;
using Jxls.Area;
using Jxls.Builder;
using Jxls.Command;
using Jxls.Common;
using Jxls.Logging;

namespace Jxls.Transform
{
    public interface ITransformer
    {
        void Transform(CellRef srcCellRef, CellRef targetCellRef, IContext context, bool updateRowHeight);
        void SetOutputStream(Stream outputStream);
        void WriteButNotCloseStream();
        void Write();
        void Dispose();
        void SetFormula(CellRef cellRef, string formulaString);
        ISet<CellData> GetFormulaCells();
        CellData? GetCellData(CellRef? cellRef);
        List<CellRef> GetTargetCellRef(CellRef cellRef);
        void ResetTargetCellRefs();
        void ResetArea(AreaRef areaRef);
        void ClearCell(CellRef cellRef);
        List<CellData> GetCommentedCells();
        bool DeleteSheet(string sheetName);
        void SetHidden(string sheetName, bool hidden);
        void UpdateRowHeight(string? srcSheetName, int srcRowNum, string? targetSheetName, int targetRowNum);
        void AdjustTableSize(CellRef refCell, Size size);
        void GroupRows(string sheetName, int fromRow, int toRow, bool collapse = false);
        void DataValidation(IArea area, Size size, EachCommand.Direction direction);
        bool IsEvaluateFormulas { get; set; }
        bool IsFullFormulaRecalculationOnOpening { get; set; }
        bool IsForwardOnly { get; }
        IJxlsLogger Logger { get; set; }
        void SetIgnoreColumnProps(bool ignoreColumnProps);
        void SetIgnoreRowProps(bool ignoreRowProps);
        void SetSheetCreator(ISheetCreator sheetCreator);
    }
}
