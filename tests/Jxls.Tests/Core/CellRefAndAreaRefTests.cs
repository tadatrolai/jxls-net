using Jxls.Common;
using Xunit;

namespace Jxls.Tests.Core;

public class CellRefAndAreaRefTests
{
    [Fact]
    public void CellRef_ParsesSheetAndCell_WithZeroBasedCoordinates()
    {
        var cell = new CellRef("Sheet1!B2");

        Assert.Equal("Sheet1", cell.SheetName);
        Assert.Equal(1, cell.Row);
        Assert.Equal(1, cell.Col);
        Assert.False(cell.IsRowAbs);
        Assert.False(cell.IsColAbs);
        Assert.Equal("Sheet1!B2", cell.CellName);
    }

    [Fact]
    public void CellRef_ParsesAbsoluteCoordinates()
    {
        var cell = new CellRef("$A$1");

        Assert.Null(cell.SheetName);
        Assert.Equal(0, cell.Row);
        Assert.Equal(0, cell.Col);
        Assert.True(cell.IsRowAbs);
        Assert.True(cell.IsColAbs);
        Assert.Equal("$A$1", cell.CellName);
    }

    [Fact]
    public void CellRef_ParsesQuotedSheetAndMultiLetterColumn()
    {
        var cell = new CellRef("'My Sheet'!AA10");

        Assert.Equal("My Sheet", cell.SheetName);
        Assert.Equal(9, cell.Row);
        Assert.Equal(26, cell.Col);
        Assert.Equal("'My Sheet'!AA10", cell.CellName);
    }

    [Fact]
    public void CellRef_ZeroBasedConstructor_FormatsCellName()
    {
        var cell = new CellRef("Summary", 4, 2);

        Assert.Equal("Summary", cell.SheetName);
        Assert.Equal(4, cell.Row);
        Assert.Equal(2, cell.Col);
        Assert.Equal("Summary!C5", cell.CellName);
    }

    [Fact]
    public void AreaRef_ParsesRange_ComputesSizeAndContains()
    {
        var area = new AreaRef("Sheet1!B2:D5");

        Assert.Equal("Sheet1", area.SheetName);
        Assert.Equal(new Size(3, 4), area.Size);
        Assert.True(area.Contains(new CellRef("Sheet1!B2")));
        Assert.True(area.Contains(new CellRef("Sheet1!C3")));
        Assert.True(area.Contains(new CellRef("Sheet1!D5")));
        Assert.False(area.Contains(new CellRef("Sheet1!E5")));
        Assert.False(area.Contains(new CellRef("Sheet2!C3")));
    }

    [Fact]
    public void CellRefRowPrecedenceComparator_OrdersByRowThenCol()
    {
        var comparator = new CellRefRowPrecedenceComparator();
        var a1 = new CellRef("Sheet1!A1");
        var b1 = new CellRef("Sheet1!B1");
        var a2 = new CellRef("Sheet1!A2");

        Assert.True(comparator.Compare(a1, b1) < 0);
        Assert.True(comparator.Compare(b1, a2) < 0);
        Assert.Equal(0, comparator.Compare(a1, new CellRef("Sheet1!A1")));
    }

    [Fact]
    public void CellRefColPrecedenceComparator_OrdersByColThenRow()
    {
        var comparator = new CellRefColPrecedenceComparator();
        var a1 = new CellRef("Sheet1!A1");
        var a2 = new CellRef("Sheet1!A2");
        var b1 = new CellRef("Sheet1!B1");

        Assert.True(comparator.Compare(a1, a2) < 0);
        Assert.True(comparator.Compare(a2, b1) < 0);
        Assert.Equal(0, comparator.Compare(b1, new CellRef("Sheet1!B1")));
    }
}
