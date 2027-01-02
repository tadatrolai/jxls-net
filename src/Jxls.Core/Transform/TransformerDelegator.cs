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
    public class TransformerDelegator : ITransformer
    {
        protected readonly ITransformer Transformer;

        public TransformerDelegator(ITransformer transformer)
        {
            Transformer = transformer ?? throw new ArgumentNullException(nameof(transformer));
        }

        public virtual void Transform(CellRef srcCellRef, CellRef targetCellRef, IContext context, bool updateRowHeight)
            => Transformer.Transform(srcCellRef, targetCellRef, context, updateRowHeight);

        public virtual void SetOutputStream(Stream outputStream)
            => Transformer.SetOutputStream(outputStream);

        public virtual void WriteButNotCloseStream()
            => Transformer.WriteButNotCloseStream();

        protected virtual void BeforeWrite() { }

        public virtual void Write()
        {
            BeforeWrite();
            Transformer.Write();
        }

        public virtual void Dispose() => Transformer.Dispose();
        public virtual void SetFormula(CellRef cellRef, string formulaString) => Transformer.SetFormula(cellRef, formulaString);
        public virtual ISet<CellData> GetFormulaCells() => Transformer.GetFormulaCells();
        public virtual CellData? GetCellData(CellRef? cellRef) => Transformer.GetCellData(cellRef);
        public virtual List<CellRef> GetTargetCellRef(CellRef cellRef) => Transformer.GetTargetCellRef(cellRef);
        public virtual void ResetTargetCellRefs() => Transformer.ResetTargetCellRefs();
        public virtual void ResetArea(AreaRef areaRef) => Transformer.ResetArea(areaRef);
        public virtual void ClearCell(CellRef cellRef) => Transformer.ClearCell(cellRef);
        public virtual List<CellData> GetCommentedCells() => Transformer.GetCommentedCells();
        public virtual bool DeleteSheet(string sheetName) => Transformer.DeleteSheet(sheetName);
        public virtual void SetHidden(string sheetName, bool hidden) => Transformer.SetHidden(sheetName, hidden);
        public virtual void UpdateRowHeight(string? srcSheetName, int srcRowNum, string? targetSheetName, int targetRowNum)
            => Transformer.UpdateRowHeight(srcSheetName, srcRowNum, targetSheetName, targetRowNum);
        public virtual void AdjustTableSize(CellRef refCell, Size size) => Transformer.AdjustTableSize(refCell, size);
        public virtual void GroupRows(string sheetName, int fromRow, int toRow, bool collapse = false)
            => Transformer.GroupRows(sheetName, fromRow, toRow, collapse);
        public virtual void DataValidation(IArea area, Size size, EachCommand.Direction direction)
            => Transformer.DataValidation(area, size, direction);

        public virtual bool IsEvaluateFormulas
        {
            get => Transformer.IsEvaluateFormulas;
            set => Transformer.IsEvaluateFormulas = value;
        }

        public virtual bool IsFullFormulaRecalculationOnOpening
        {
            get => Transformer.IsFullFormulaRecalculationOnOpening;
            set => Transformer.IsFullFormulaRecalculationOnOpening = value;
        }

        public virtual bool IsForwardOnly => Transformer.IsForwardOnly;

        public virtual IJxlsLogger Logger
        {
            get => Transformer.Logger;
            set => Transformer.Logger = value;
        }

        public virtual void SetIgnoreColumnProps(bool ignoreColumnProps) => Transformer.SetIgnoreColumnProps(ignoreColumnProps);
        public virtual void SetIgnoreRowProps(bool ignoreRowProps) => Transformer.SetIgnoreRowProps(ignoreRowProps);
        public virtual void SetSheetCreator(ISheetCreator sheetCreator) => Transformer.SetSheetCreator(sheetCreator);
    }
}
