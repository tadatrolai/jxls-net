using System;
using System.Collections.Generic;
using System.IO;
using Jxls.Area;
using Jxls.Builder;
using Jxls.Builder.Xls;
using Jxls.Command;
using Jxls.Common;
using Jxls.Logging;
using Jxls.Transform;
using Xunit;

namespace Jxls.Tests.Core;

public class XlsCommentAreaBuilderTests
{
    private sealed class FakeTransformer : ITransformer
    {
        private readonly List<CellData> _commentedCells = new();
        private readonly Dictionary<string, CellData> _cellMap = new();

        public void AddCommentedCell(string cellRef, string comment)
        {
            var cr = new CellRef(cellRef);
            var cd = new CellData(cr) { CellComment = comment };
            _commentedCells.Add(cd);
            _cellMap[cr.CellName] = cd;
        }

        public List<CellData> GetCommentedCells() => _commentedCells;
        public CellData? GetCellData(CellRef? cellRef)
            => cellRef != null && _cellMap.TryGetValue(cellRef.CellName, out var cd) ? cd : null;

        public bool IsEvaluateFormulas { get; set; }
        public bool IsFullFormulaRecalculationOnOpening { get; set; }
        public bool IsForwardOnly => false;
        public IJxlsLogger Logger { get; set; } = new ConsoleJxlsLogger();

        public void Transform(CellRef srcCellRef, CellRef targetCellRef, IContext context, bool updateRowHeight) { }
        public void SetOutputStream(Stream outputStream) { }
        public void WriteButNotCloseStream() { }
        public void Write() { }
        public void Dispose() { }
        public void SetFormula(CellRef cellRef, string formulaString) { }
        public ISet<CellData> GetFormulaCells() => new HashSet<CellData>();
        public List<CellRef> GetTargetCellRef(CellRef cellRef) => new();
        public void ResetTargetCellRefs() { }
        public void ResetArea(AreaRef areaRef) { }
        public void ClearCell(CellRef cellRef) { }
        public bool DeleteSheet(string sheetName) => true;
        public void SetHidden(string sheetName, bool hidden) { }
        public void UpdateRowHeight(string? srcSheetName, int srcRowNum, string? targetSheetName, int targetRowNum) { }
        public void AdjustTableSize(CellRef refCell, Size size) { }
        public void GroupRows(string sheetName, int fromRow, int toRow, bool collapse = false) { }
        public void DataValidation(IArea area, Size size, EachCommand.Direction direction) { }
        public void SetIgnoreColumnProps(bool ignoreColumnProps) { }
        public void SetIgnoreRowProps(bool ignoreRowProps) { }
        public void SetSheetCreator(ISheetCreator sheetCreator) { }
    }

    [Fact]
    public void Build_ParsesAreaAndNestedEachCommand()
    {
        var transformer = new FakeTransformer();
        transformer.AddCommentedCell("Sheet1!A1", "jx:area(lastCell=\"D10\")");
        transformer.AddCommentedCell("Sheet1!A2",
            "jx:each(items=\"employees\" var=\"emp\" varIndex=\"idx\" direction=\"DOWN\" select=\"emp.Active\" orderBy=\"emp.Name ASC\" groupBy=\"emp.Dept\" multisheet=\"sheets\" lastCell=\"D2\")");

        var builder = new XlsCommentAreaBuilder();
        var areas = builder.Build(transformer, false);

        Assert.Single(areas);
        var rootArea = areas[0];
        Assert.Equal(new AreaRef("Sheet1!A1:D10"), rootArea.AreaRef);
        Assert.Single(rootArea.CommandDataList);

        var eachCmd = Assert.IsType<EachCommand>(rootArea.CommandDataList[0].Command);
        Assert.Equal("employees", eachCmd.Items);
        Assert.Equal("emp", eachCmd.Var);
        Assert.Equal("idx", eachCmd.VarIndex);
        Assert.Equal(EachCommand.Direction.DOWN, eachCmd.EachDirection);
        Assert.Equal("emp.Active", eachCmd.Select);
        Assert.Equal("emp.Name ASC", eachCmd.OrderBy);
        Assert.Equal("emp.Dept", eachCmd.GroupBy);
        Assert.Equal("sheets", eachCmd.Multisheet);
        Assert.Equal(new AreaRef("Sheet1!A2:D2"), eachCmd.AreaList[0].AreaRef);
    }

    [Fact]
    public void Build_ParsesIfCommandWithAreas()
    {
        var transformer = new FakeTransformer();
        transformer.AddCommentedCell("Sheet1!A1", "jx:area(lastCell=\"C5\")");
        transformer.AddCommentedCell("Sheet1!A2",
            "jx:if(condition=\"emp.Salary > 1000\" lastCell=\"C2\" areas=[\"A2:C2\",\"A3:C3\"])");

        var builder = new XlsCommentAreaBuilder();
        var areas = builder.Build(transformer, false);

        var ifCmd = Assert.IsType<IfCommand>(areas[0].CommandDataList[0].Command);
        Assert.Equal("emp.Salary > 1000", ifCmd.Condition);
        Assert.NotNull(ifCmd.IfArea);
        Assert.NotNull(ifCmd.ElseArea);
        Assert.Equal(new AreaRef("Sheet1!A2:C2"), ifCmd.IfArea.AreaRef);
        Assert.Equal(new AreaRef("Sheet1!A3:C3"), ifCmd.ElseArea.AreaRef);
    }

    [Fact]
    public void Build_ParsesGridAndUpdateCellCommands()
    {
        var transformer = new FakeTransformer();
        transformer.AddCommentedCell("Sheet1!A1", "jx:area(lastCell=\"D5\")");
        transformer.AddCommentedCell("Sheet1!A2",
            "jx:grid(headers=\"headers\" data=\"rows\" lastCell=\"B3\")");
        transformer.AddCommentedCell("Sheet1!C4",
            "jx:updateCell(updater=\"myUpdater\" lastCell=\"C4\")");

        var builder = new XlsCommentAreaBuilder();
        var areas = builder.Build(transformer, false);

        Assert.Equal(2, areas[0].CommandDataList.Count);
        var gridCmd = Assert.IsType<GridCommand>(areas[0].CommandDataList[0].Command);
        Assert.Equal("headers", gridCmd.Headers);
        Assert.Equal("rows", gridCmd.Data);

        var updateCmd = Assert.IsType<UpdateCellCommand>(areas[0].CommandDataList[1].Command);
        Assert.Equal("myUpdater", updateCmd.Updater);
    }

    [Fact]
    public void Build_InvalidCommentSyntax_ThrowsJxlsCommentException()
    {
        var transformer = new FakeTransformer();
        transformer.AddCommentedCell("Sheet1!A1", "jx:area(lastCell=\"D5\""); // missing closing paren

        var builder = new XlsCommentAreaBuilder();
        Assert.Throws<JxlsCommentException>(() => builder.Build(transformer, false));
    }
}
