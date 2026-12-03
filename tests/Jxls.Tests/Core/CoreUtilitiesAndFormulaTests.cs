using System.Collections.Generic;
using Jxls.Common;
using Jxls.Common.CellShift;
using Jxls.Expression;
using Jxls.Functions;
using Jxls.Util;
using Xunit;

namespace Jxls.Tests.Core;

public class CoreUtilitiesAndFormulaTests
{
    private sealed class Item
    {
        public string Name { get; set; } = string.Empty;
        public int Score { get; set; }
    }

    [Fact]
    public void LiteralsExtractor_ExtractsMultiLineCommands()
    {
        var extractor = new LiteralsExtractor();
        var text = "jx:each(items=\"list\"\nvar=\"x\"\nlastCell=\"B2\")\njx:area(lastCell=\"C5\")";
        var lines = extractor.Extract(text);

        Assert.Equal(2, lines.Count);
        Assert.Contains("jx:each", lines[0]);
        Assert.Contains("jx:area", lines[1]);
    }

    [Fact]
    public void OrderByComparator_SortsAscendingAndDescending()
    {
        var items = new List<object?>
        {
            new Item { Name = "B", Score = 10 },
            new Item { Name = "A", Score = 30 },
            new Item { Name = "A", Score = 20 }
        };

        var comparator = new OrderByComparator<object?>(
            new List<string> { "Name ASC", "Score DESC" });

        items.Sort(comparator);

        Assert.Equal("A", ((Item)items[0]!).Name);
        Assert.Equal(30, ((Item)items[0]!).Score);
        Assert.Equal(20, ((Item)items[1]!).Score);
        Assert.Equal("B", ((Item)items[2]!).Name);
    }

    [Fact]
    public void GroupSum_DoubleAndDecimalSummarizerBuilders()
    {
        var itemsList = new List<object?>
        {
            new Item { Name = "X", Score = 10 },
            new Item { Name = "Y", Score = 25 }
        };

        var doubleSum = new GroupSum<double>(new DoubleSummarizerBuilder()).Sum("Score", itemsList);
        Assert.Equal(35.0, doubleSum, 5);

        var decimalSum = new GroupSum<decimal>(new DecimalSummarizerBuilder()).Sum("Score", itemsList);
        Assert.Equal(35m, decimalSum);
    }

    [Fact]
    public void CellShiftStrategies_CheckShiftBehavior()
    {
        var inner = new InnerCellShiftStrategy();
        var adjacent = new AdjacentCellShiftStrategy();

        var cellInCol = new CellRef("Sheet1!B5");
        var cellToRight = new CellRef("Sheet1!E2");
        var start = new CellRef("Sheet1!B2");
        var end = new CellRef("Sheet1!D4");

        Assert.True(inner.RequiresColShifting(cellToRight, start.Row, end.Row, start.Col));
        Assert.False(inner.RequiresColShifting(cellInCol, start.Row, end.Row, start.Col));

        Assert.True(adjacent.RequiresRowShifting(cellInCol, start.Col, end.Col, start.Row));
        Assert.False(adjacent.RequiresRowShifting(cellToRight, start.Col, end.Col, start.Row));
    }

    [Fact]
    public void CellRefUtil_ParsesAndFormatsCellReferences()
    {
        Assert.Equal("AA", CellRefUtil.ConvertNumToColString(26));
        var parsed = CellRefUtil.SeparateRefParts("Sheet1!$B$2");
        Assert.Equal("Sheet1", parsed[0]);
        Assert.Equal("$B", parsed[1]);
        Assert.Equal("$2", parsed[2]);
    }
}
