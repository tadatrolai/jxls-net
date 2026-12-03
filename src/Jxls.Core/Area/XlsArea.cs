using System;
using System.Collections.Generic;
using Jxls.Command;
using Jxls.Common;
using Jxls.Common.CellShift;
using Jxls.Formula;
using Jxls.Transform;

namespace Jxls.Area
{
    public class XlsArea : IArea
    {
        public static readonly XlsArea EmptyArea = new(new CellRef(null, 0, 0), Size.ZeroSize);

        public List<CommandData> CommandDataList { get; } = new();
        public ITransformer? Transformer { get; set; }
        public ICommand? ParentCommand { get; set; }
        private CellRange? _cellRange;
        public CellRef StartCellRef { get; }
        public Size Size { get; }
        public List<IAreaListener> AreaListeners { get; } = new();
        private bool _cellsCleared;
        private readonly ICellShiftStrategy _innerCellShiftStrategy = new InnerCellShiftStrategy();
        private readonly ICellShiftStrategy _adjacentCellShiftStrategy = new AdjacentCellShiftStrategy();

        public XlsArea(AreaRef areaRef, ITransformer? transformer)
        {
            var startCell = areaRef.FirstCellRef;
            var endCell = areaRef.LastCellRef;
            StartCellRef = startCell;
            Size = new Size(endCell.Col - startCell.Col + 1, endCell.Row - startCell.Row + 1);
            Transformer = transformer;
        }

        public XlsArea(string areaRef, ITransformer? transformer)
            : this(new AreaRef(areaRef), transformer)
        {
        }

        public XlsArea(CellRef startCell, CellRef endCell, ITransformer? transformer)
            : this(new AreaRef(startCell, endCell), transformer)
        {
        }

        public XlsArea(CellRef startCellRef, Size size, List<CommandData>? commandDataList, ITransformer? transformer)
        {
            StartCellRef = startCellRef;
            Size = size;
            if (commandDataList != null)
            {
                CommandDataList = commandDataList;
            }
            Transformer = transformer;
        }

        public XlsArea(CellRef startCellRef, Size size)
            : this(startCellRef, size, null, null)
        {
        }

        public XlsArea(CellRef startCellRef, Size size, ITransformer? transformer)
            : this(startCellRef, size, null, transformer)
        {
        }

        public void AddCommand(AreaRef areaRef, ICommand command)
        {
            var thisAreaRef = new AreaRef(StartCellRef, Size);
            if (!thisAreaRef.Contains(areaRef))
            {
                throw new ArgumentException($"Cannot add command '{command.Name}' to area {thisAreaRef} at {areaRef}");
            }
            CommandDataList.Add(new CommandData(areaRef, command));
        }

        public void AddCommand(string areaRef, ICommand command)
            => CommandDataList.Add(new CommandData(areaRef, command));

        private void ExcludeCells(CellRef startCellRef, Size size)
        {
            _cellRange!.ExcludeCells(
                startCellRef.Col - StartCellRef.Col,
                startCellRef.Col - StartCellRef.Col + size.Width - 1,
                startCellRef.Row - StartCellRef.Row,
                startCellRef.Row - StartCellRef.Row + size.Height - 1);
        }

        private void CreateCellRange()
        {
            _cellRange = new CellRange(StartCellRef, Size.Width, Size.Height);
            foreach (var commandData in CommandDataList)
            {
                if (commandData.Command.LockRange == true)
                {
                    ExcludeCells(commandData.SourceStartCellRef, commandData.SourceSize);
                }
            }
        }

        public Size ApplyAt(CellRef cellRef, IContext context)
        {
            if (ReferenceEquals(this, EmptyArea))
            {
                return Size.ZeroSize;
            }
            Transformer?.Logger.Debug($"Applying XlsArea at {cellRef}");
            FireBeforeApplyEvent(cellRef, context);
            CreateCellRange();
            var commandsArea = TransformTopStaticArea(cellRef, context);
            int lastProcessedRow = -1;
            for (int i = 0; i < CommandDataList.Count; i++)
            {
                lastProcessedRow = ProcessCommand(CommandDataList[i], i, cellRef, lastProcessedRow, context);
            }
            TransformStaticCells(cellRef, context, commandsArea);
            FireAfterApplyEvent(cellRef, context);
            var finalSize = new Size(_cellRange!.CalculateWidth(), _cellRange.CalculateHeight());
            if (context.IsUpdateCellDataArea)
            {
                var newAreaRef = new AreaRef(cellRef, finalSize);
                UpdateCellDataFinalAreaForFormulaCells(newAreaRef);
            }
            foreach (var commandData in CommandDataList)
            {
                commandData.ResetStartCellAndSize();
            }
            return finalSize;
        }

        private int ProcessCommand(CommandData commandData, int i, CellRef cellRef, int lastProcessedRow, IContext context)
        {
            _cellRange!.ResetChangeMatrix();
            string? shiftMode = commandData.Command.ShiftMode;
            _cellRange.CellShiftStrategy = DetectCellShiftStrategy(shiftMode);
            var commandStartCellRef = commandData.StartCellRef;
            var commandInitialSize = commandData.Size;
            int startCol = commandStartCellRef.Col - StartCellRef.Col;
            int startRow = commandStartCellRef.Row - StartCellRef.Row;
            if (startRow > lastProcessedRow)
            {
                TransformStaticCells(cellRef, context, startRow, 0, startRow, startCol - 1);
                lastProcessedRow = startRow;
            }
            var newCell = new CellRef(cellRef.SheetName, startRow + cellRef.Row, startCol + cellRef.Col);
            var commandNewSize = commandData.Command.ApplyAt(newCell, context);
            int widthChange = commandNewSize.Width - commandInitialSize.Width;
            int heightChange = commandNewSize.Height - commandInitialSize.Height;
            int endCol = startCol + commandInitialSize.Width - 1;
            int endRow = startRow + commandInitialSize.Height - 1;
            if (heightChange != 0)
            {
                ProcessHeightChange(i, commandStartCellRef, startCol, endCol, endRow, heightChange);
            }
            if (widthChange != 0)
            {
                ProcessWidthChange(i, commandStartCellRef, startRow, endRow, endCol, widthChange);
            }
            return lastProcessedRow;
        }

        private void ProcessHeightChange(int i, CellRef commandStartCellRef, int startCol, int endCol, int endRow, int heightChange)
        {
            _cellRange!.ShiftCellsWithColBlock(startCol, endCol, endRow, heightChange, true);
            var commandsToShift = FindCommandsForVerticalShift(
                CommandDataList.GetRange(i + 1, CommandDataList.Count - (i + 1)), startCol, endCol, endRow, heightChange);
            foreach (var commandDataToShift in commandsToShift)
            {
                var commandDataStartCellRef = commandDataToShift.StartCellRef;
                int relativeRow = commandDataStartCellRef.Row - StartCellRef.Row;
                int relativeStartCol = commandDataStartCellRef.Col - StartCellRef.Col;
                int relativeEndCol = relativeStartCol + commandDataToShift.Size.Width - 1;
                _cellRange.ShiftCellsWithColBlock(
                    relativeStartCol, relativeEndCol,
                    relativeRow + commandDataToShift.Size.Height - 1, heightChange, false);
                commandDataToShift.StartCellRef = new CellRef(
                    commandStartCellRef.SheetName,
                    commandDataStartCellRef.Row + heightChange,
                    commandDataStartCellRef.Col);
                if (heightChange < 0)
                {
                    var initialStartCellRef = commandDataToShift.SourceStartCellRef;
                    var initialSize = commandDataToShift.SourceSize;
                    int initialStartRow = initialStartCellRef.Row - StartCellRef.Row;
                    int initialEndRow = initialStartRow + initialSize.Height - 1;
                    int initialStartCol = initialStartCellRef.Col - StartCellRef.Col;
                    int initialEndCol = initialStartCol + initialSize.Width - 1;
                    _cellRange.ClearCells(initialStartCol, initialEndCol, initialStartRow, initialEndRow);
                }
            }
        }

        private void ProcessWidthChange(int i, CellRef commandStartCellRef, int startRow, int endRow, int endCol, int widthChange)
        {
            _cellRange!.ShiftCellsWithRowBlock(startRow, endRow, endCol, widthChange, true);
            var commandsToShift = FindCommandsForHorizontalShift(
                CommandDataList.GetRange(i + 1, CommandDataList.Count - (i + 1)), startRow, endRow, endCol, widthChange);
            foreach (var commandDataToShift in commandsToShift)
            {
                var commandDataStartCellRef = commandDataToShift.StartCellRef;
                int relativeCol = commandDataStartCellRef.Col - StartCellRef.Col;
                int relativeStartRow = commandDataStartCellRef.Row - StartCellRef.Row;
                int relativeEndRow = relativeStartRow + commandDataToShift.Size.Height - 1;
                _cellRange.ShiftCellsWithRowBlock(
                    relativeStartRow, relativeEndRow,
                    relativeCol + commandDataToShift.Size.Width - 1, widthChange, false);
                commandDataToShift.StartCellRef = new CellRef(
                    commandStartCellRef.SheetName,
                    commandDataStartCellRef.Row,
                    commandDataStartCellRef.Col + widthChange);
                if (widthChange < 0)
                {
                    var initialStartCellRef = commandDataToShift.SourceStartCellRef;
                    var initialSize = commandDataToShift.SourceSize;
                    int initialStartRow = initialStartCellRef.Row - StartCellRef.Row;
                    int initialEndRow = initialStartRow + initialSize.Height - 1;
                    int initialStartCol = initialStartCellRef.Col - StartCellRef.Col;
                    int initialEndCol = initialStartCol + initialSize.Width - 1;
                    _cellRange.ClearCells(initialStartCol, initialEndCol, initialStartRow, initialEndRow);
                }
            }
        }

        private void TransformStaticCells(CellRef cellRef, IContext context, AreaRef commandsArea)
        {
            int relativeStartRow = commandsArea.FirstCellRef.Row;
            int relativeStartCol = commandsArea.FirstCellRef.Col + 1;
            if (Transformer != null && Transformer.IsForwardOnly)
            {
                relativeStartRow = commandsArea.LastCellRef.Row + 1;
                relativeStartCol = 0;
            }
            TransformStaticCells(cellRef, context, relativeStartRow, relativeStartCol, Size.Height - 1, Size.Width - 1);
        }

        private HashSet<CommandData> FindCommandsForHorizontalShift(List<CommandData> commandList, int startRow, int endRow, int shiftingCol, int widthChange)
        {
            var result = new HashSet<CommandData>();
            for (int i = 0; i < commandList.Count; i++)
            {
                var commandData = commandList[i];
                if (result.Contains(commandData)) continue;

                var commandDataStartCellRef = commandData.StartCellRef;
                int relativeCol = commandDataStartCellRef.Col - StartCellRef.Col;
                int relativeStartRow = commandDataStartCellRef.Row - StartCellRef.Row;
                int relativeEndRow = relativeStartRow + commandData.Size.Height - 1;
                if (relativeCol > shiftingCol)
                {
                    bool isShiftingNeeded = false;
                    if (widthChange > 0)
                    {
                        if ((relativeStartRow >= startRow && relativeStartRow <= endRow)
                            || (relativeEndRow >= startRow && relativeEndRow <= endRow)
                            || (startRow >= relativeStartRow && startRow <= relativeEndRow))
                        {
                            isShiftingNeeded = true;
                        }
                    }
                    else
                    {
                        if (relativeStartRow >= startRow && relativeEndRow <= endRow
                            && IsNoHighCommandsInArea(commandList, shiftingCol + 1, relativeCol - 1, startRow, endRow))
                        {
                            isShiftingNeeded = true;
                        }
                    }
                    if (isShiftingNeeded)
                    {
                        result.Add(commandData);
                        var dependent = FindCommandsForHorizontalShift(
                            commandList.GetRange(i + 1, commandList.Count - (i + 1)),
                            relativeStartRow,
                            relativeEndRow,
                            relativeCol + commandData.Size.Width - 1,
                            widthChange);
                        result.UnionWith(dependent);
                    }
                }
            }
            return result;
        }

        private bool IsNoHighCommandsInArea(List<CommandData> commandList, int startCol, int endCol, int startRow, int endRow)
        {
            foreach (var commandData in commandList)
            {
                var commandDataStartCellRef = commandData.StartCellRef;
                int relativeCol = commandDataStartCellRef.Col - StartCellRef.Col;
                int relativeEndCol = relativeCol + commandData.Size.Width - 1;
                int relativeStartRow = commandDataStartCellRef.Row - StartCellRef.Row;
                int relativeEndRow = relativeStartRow + commandData.Size.Height - 1;

                if (relativeCol >= startCol && relativeEndCol <= endCol
                    && ((relativeStartRow < startRow && relativeEndRow >= startRow) || (relativeEndRow > endRow && relativeStartRow <= endRow)))
                {
                    return false;
                }
            }
            return true;
        }

        private HashSet<CommandData> FindCommandsForVerticalShift(List<CommandData> commandList, int startCol, int endCol, int shiftingRow, int heightChange)
        {
            var result = new HashSet<CommandData>();
            int count = commandList.Count;
            for (int i = 0; i < count; i++)
            {
                var commandData = commandList[i];
                if (result.Contains(commandData)) continue;

                var commandDataStartCellRef = commandData.StartCellRef;
                int relativeRow = commandDataStartCellRef.Row - StartCellRef.Row;
                int relativeStartCol = commandDataStartCellRef.Col - StartCellRef.Col;
                int relativeEndCol = relativeStartCol + commandData.Size.Width - 1;
                if (relativeRow > shiftingRow)
                {
                    bool isShiftingNeeded = false;
                    if (heightChange > 0)
                    {
                        if ((relativeStartCol >= startCol && relativeStartCol <= endCol)
                            || (relativeEndCol >= startCol && relativeEndCol <= endCol)
                            || (startCol >= relativeStartCol && startCol <= relativeEndCol))
                        {
                            isShiftingNeeded = true;
                        }
                    }
                    else
                    {
                        if (relativeStartCol >= startCol && relativeEndCol <= endCol
                            && IsNoWideCommandsInArea(commandList, startCol, endCol, shiftingRow + 1, relativeRow - 1))
                        {
                            isShiftingNeeded = true;
                        }
                    }
                    if (isShiftingNeeded)
                    {
                        result.Add(commandData);
                        var dependent = FindCommandsForVerticalShift(
                            commandList.GetRange(i + 1, count - (i + 1)),
                            relativeStartCol,
                            relativeEndCol,
                            relativeRow + commandData.Size.Height - 1,
                            heightChange);
                        result.UnionWith(dependent);
                    }
                }
            }
            return result;
        }

        private bool IsNoWideCommandsInArea(List<CommandData> commandList, int startCol, int endCol, int startRow, int endRow)
        {
            foreach (var commandData in commandList)
            {
                var commandDataStartCellRef = commandData.StartCellRef;
                int relativeRow = commandDataStartCellRef.Row - StartCellRef.Row;
                int relativeEndRow = relativeRow + commandData.Size.Height - 1;
                int relativeStartCol = commandDataStartCellRef.Col - StartCellRef.Col;
                int relativeEndCol = relativeStartCol + commandData.Size.Width - 1;
                if (relativeRow >= startRow && relativeEndRow <= endRow
                    && ((relativeStartCol < startCol && relativeEndCol >= startCol) || (relativeEndCol > endCol && relativeStartCol <= endCol)))
                {
                    return false;
                }
            }
            return true;
        }

        private ICellShiftStrategy DetectCellShiftStrategy(string? shiftMode)
            => string.Equals(AbstractCommand.AdjacentShiftMode, shiftMode, StringComparison.OrdinalIgnoreCase)
                ? _adjacentCellShiftStrategy
                : _innerCellShiftStrategy;

        private void UpdateCellDataFinalAreaForFormulaCells(AreaRef newAreaRef)
        {
            if (Transformer == null) return;
            string? sheetName = StartCellRef.SheetName;
            int offsetRow = StartCellRef.Row;
            int startCol = StartCellRef.Col;
            for (int col = 0; col < Size.Width; col++)
            {
                for (int row = 0; row < Size.Height; row++)
                {
                    if (!_cellRange!.IsExcluded(row, col))
                    {
                        var srcCell = new CellRef(sheetName, offsetRow + row, startCol + col);
                        var cellData = Transformer.GetCellData(srcCell);
                        if (cellData != null && cellData.IsFormulaCell)
                        {
                            cellData.AddTargetParentAreaRef(newAreaRef);
                        }
                    }
                }
            }
        }

        private AreaRef TransformTopStaticArea(CellRef cellRef, IContext context)
        {
            var topLeftCommandCell = FindRelativeTopCommandCellRef();
            var bottomRightCommandCell = FindRelativeBottomCommandCellRef();
            int topStaticAreaLastRow = topLeftCommandCell.Row - 1;
            for (int col = 0; col < Size.Width; col++)
            {
                for (int row = 0; row <= topStaticAreaLastRow; row++)
                {
                    TransformStaticCell(cellRef, context, row, col);
                }
            }

            if (ParentCommand == null)
            {
                UpdateRowHeights(cellRef, 0, topStaticAreaLastRow);
            }
            return new AreaRef(topLeftCommandCell, bottomRightCommandCell);
        }

        private void TransformStaticCell(CellRef cellRef, IContext context, int row, int col)
        {
            if (_cellRange!.IsExcluded(row, col)) return;
            var relativeCell = _cellRange.GetCell(row, col)!;
            var srcCell = new CellRef(StartCellRef.SheetName, StartCellRef.Row + row, StartCellRef.Col + col);
            var targetCell = new CellRef(cellRef.SheetName, relativeCell.Row + cellRef.Row, relativeCell.Col + cellRef.Col);
            FireBeforeTransformCell(srcCell, targetCell, context);
            try
            {
                UpdateCellDataArea(srcCell, targetCell, context);
                bool updateRowHeight = ParentCommand != null;
                Transformer?.Transform(srcCell, targetCell, context, updateRowHeight);
                _cellRange.MarkAsTransformed(row, col);
            }
            catch (Exception e)
            {
                Transformer?.Logger.HandleTransformException(e, srcCell.ToString(), targetCell.ToString());
            }
            FireAfterTransformCell(srcCell, targetCell, context);
        }

        private void UpdateRowHeights(CellRef areaStartCellRef, int relativeStartRow, int relativeEndRow)
        {
            if (Transformer == null) return;
            for (int relativeSrcRow = relativeStartRow; relativeSrcRow <= relativeEndRow; relativeSrcRow++)
            {
                if (!_cellRange!.ContainsCommandsInRow(relativeSrcRow))
                {
                    int relativeTargetRow = _cellRange.FindTargetRow(relativeSrcRow);
                    int targetRow = areaStartCellRef.Row + relativeTargetRow;
                    int srcRow = StartCellRef.Row + relativeSrcRow;
                    try
                    {
                        Transformer.UpdateRowHeight(StartCellRef.SheetName, srcRow, areaStartCellRef.SheetName, targetRow);
                    }
                    catch (Exception e)
                    {
                        Transformer.Logger.HandleUpdateRowHeightsException(e, relativeSrcRow, targetRow);
                    }
                }
            }
        }

        private CellRef FindRelativeTopCommandCellRef()
        {
            int topCommandRow = StartCellRef.Row + Size.Height;
            int topCommandCol = StartCellRef.Col + Size.Width;
            foreach (var data in CommandDataList)
            {
                if (data.StartCellRef.Row <= topCommandRow && data.StartCellRef.Col <= topCommandCol)
                {
                    topCommandRow = data.StartCellRef.Row;
                    topCommandCol = data.StartCellRef.Col;
                }
            }
            return new CellRef(topCommandRow - StartCellRef.Row, topCommandCol - StartCellRef.Col);
        }

        private CellRef FindRelativeBottomCommandCellRef()
        {
            int bottomCommandRow = StartCellRef.Row;
            int bottomCommandCol = StartCellRef.Col;
            foreach (var data in CommandDataList)
            {
                if (data.StartCellRef.Row + data.Size.Height >= bottomCommandRow)
                {
                    bottomCommandRow = data.StartCellRef.Row + data.Size.Height - 1;
                    bottomCommandCol = data.StartCellRef.Col + data.Size.Width - 1;
                }
            }
            return new CellRef(bottomCommandRow - StartCellRef.Row, bottomCommandCol - StartCellRef.Col);
        }

        private void FireBeforeApplyEvent(CellRef cellRef, IContext context)
        {
            foreach (var areaListener in AreaListeners)
            {
                areaListener.BeforeApplyAtCell(cellRef, context);
            }
        }

        private void FireAfterApplyEvent(CellRef cellRef, IContext context)
        {
            foreach (var areaListener in AreaListeners)
            {
                areaListener.AfterApplyAtCell(cellRef, context);
            }
        }

        public void ClearCells()
        {
            if (_cellsCleared || Transformer == null) return;
            string? sheetName = StartCellRef.SheetName;
            int startRow = StartCellRef.Row;
            int startCol = StartCellRef.Col;
            for (int row = 0; row < Size.Height; row++)
            {
                for (int col = 0; col < Size.Width; col++)
                {
                    Transformer.ClearCell(new CellRef(sheetName, startRow + row, startCol + col));
                }
            }
            Transformer.ResetArea(AreaRef);
            _cellsCleared = true;
        }

        private void TransformStaticCells(
            CellRef cellRef,
            IContext context,
            int relativeStartRow,
            int relativeStartCol,
            int relativeEndRow,
            int relativeEndCol)
        {
            string? sheetName = StartCellRef.SheetName;
            int offsetRow = StartCellRef.Row;
            int startCol = StartCellRef.Col;
            for (int col = 0; col <= relativeEndCol; col++)
            {
                for (int row = relativeStartRow; row <= relativeEndRow; row++)
                {
                    if (row == relativeStartRow && col < relativeStartCol) continue;
                    if (!_cellRange!.IsExcluded(row, col) && !_cellRange.IsTransformed(row, col))
                    {
                        var relativeCell = _cellRange.GetCell(row, col)!;
                        var srcCell = new CellRef(sheetName, offsetRow + row, startCol + col);
                        var targetCell = new CellRef(cellRef.SheetName, relativeCell.Row + cellRef.Row, relativeCell.Col + cellRef.Col);
                        FireBeforeTransformCell(srcCell, targetCell, context);
                        try
                        {
                            UpdateCellDataArea(srcCell, targetCell, context);
                            bool updateRowHeight = ParentCommand != null;
                            Transformer?.Transform(srcCell, targetCell, context, updateRowHeight);
                            _cellRange.MarkAsTransformed(row, col);
                        }
                        catch (Exception e)
                        {
                            Transformer?.Logger.HandleTransformException(e, srcCell.ToString(), targetCell.ToString());
                        }
                        FireAfterTransformCell(srcCell, targetCell, context);
                    }
                }
            }
            if (ParentCommand == null)
            {
                UpdateRowHeights(cellRef, relativeStartRow, relativeEndRow);
            }
        }

        private void UpdateCellDataArea(CellRef srcCell, CellRef targetCell, IContext context)
        {
            if (context.IsUpdateCellDataArea && Transformer != null)
            {
                var cellData = Transformer.GetCellData(srcCell);
                if (cellData != null)
                {
                    cellData.Area = this;
                    cellData.AddTargetPos(targetCell);
                }
            }
        }

        private void FireBeforeTransformCell(CellRef srcCell, CellRef targetCell, IContext context)
        {
            foreach (var areaListener in AreaListeners)
            {
                areaListener.BeforeTransformCell(srcCell, targetCell, context);
            }
        }

        private void FireAfterTransformCell(CellRef srcCell, CellRef targetCell, IContext context)
        {
            foreach (var areaListener in AreaListeners)
            {
                areaListener.AfterTransformCell(srcCell, targetCell, context);
            }
        }

        public AreaRef AreaRef => new(StartCellRef, Size);

        public void ProcessFormulas(IFormulaProcessor formulaProcessor)
            => formulaProcessor.ProcessAreaFormulas(Transformer!, this);

        public void AddAreaListener(IAreaListener listener) => AreaListeners.Add(listener);

        public List<ICommand> FindCommandByName(string name)
        {
            var commands = new List<ICommand>();
            foreach (var commandData in CommandDataList)
            {
                if (name != null && string.Equals(name, commandData.Command.Name, StringComparison.Ordinal))
                {
                    commands.Add(commandData.Command);
                }
            }
            return commands;
        }

        public void Reset()
        {
            foreach (var commandData in CommandDataList)
            {
                commandData.Reset();
            }
            Transformer?.ResetTargetCellRefs();
        }

        public override string ToString()
            => $"{StartCellRef} {Size} {(ParentCommand == null ? string.Empty : ParentCommand.GetType().Name)}";
    }
}
