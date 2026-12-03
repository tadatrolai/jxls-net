using System;
using System.Collections.Generic;
using Jxls.Command;
using Jxls.Common;
using NPOI.SS.UserModel;
using NPOI.SS.Util;
using NPOI.XSSF.UserModel;
using Xunit;

namespace Jxls.Tests.Integration;

public class NpoiCommandsIntegrationTests
{
    private sealed class PrefixCellDataUpdater : ICellDataUpdater
    {
        public void UpdateCellData(CellData cellData, CellRef targetCell, IContext context)
        {
            string? name = context.Evaluate("emp.Name")?.ToString();
            cellData.CellValue = $"[UPDATED] {name}";
        }
    }

    [Fact]
    public void MergeCellsCommand_CreatesMergedRegionsInOutputSheet()
    {
        using var template = ExcelTemplateTestHelper.CreateXlsxTemplate((wb, sheet, drawing) =>
        {
            ExcelTemplateTestHelper.SetCell(
                sheet,
                0,
                0,
                "Merged Title",
                comment: "jx:area(lastCell=\"D2\")\njx:mergeCells(cols=\"4\" rows=\"1\" lastCell=\"D1\")",
                drawing: drawing);
            ExcelTemplateTestHelper.SetCell(sheet, 1, 0, "Subheader");
        });

        var data = new Dictionary<string, object?>(StringComparer.Ordinal);
        using XSSFWorkbook outWb = ExcelTemplateTestHelper.FillXlsx(template, data);
        ISheet outSheet = outWb.GetSheet("Template");

        Assert.True(outSheet.NumMergedRegions > 0);
        CellRangeAddress merged = outSheet.GetMergedRegion(0);
        Assert.Equal(0, merged.FirstRow);
        Assert.Equal(0, merged.LastRow);
        Assert.Equal(0, merged.FirstColumn);
        Assert.Equal(3, merged.LastColumn);
        Assert.Equal("Merged Title", outSheet.GetRow(0).GetCell(0).StringCellValue);
    }

    [Fact]
    public void AutoRowHeightCommand_ResetsRowHeightToAuto()
    {
        using var template = ExcelTemplateTestHelper.CreateXlsxTemplate((wb, sheet, drawing) =>
        {
            IRow row = sheet.CreateRow(0);
            row.Height = 800; // Explicit fixed height in template
            ExcelTemplateTestHelper.SetCell(
                sheet,
                0,
                0,
                "Long wrapped text",
                comment: "jx:area(lastCell=\"A1\")\njx:autoRowHeight(lastCell=\"A1\")",
                drawing: drawing);
        });

        var data = new Dictionary<string, object?>(StringComparer.Ordinal);
        using XSSFWorkbook outWb = ExcelTemplateTestHelper.FillXlsx(template, data);
        ISheet outSheet = outWb.GetSheet("Template");

        // AutoRowHeightCommand sets row.Height = -1, which in XSSF clears custom height (reverts to DefaultRowHeight)
        short actualHeight = outSheet.GetRow(0).Height;
        Assert.NotEqual((short)800, actualHeight);
        Assert.True(actualHeight == -1 || actualHeight == outSheet.DefaultRowHeight);
    }

    [Fact]
    public void UpdateCellCommand_InvokesCustomCellDataUpdater()
    {
        var emp = new Employee { Name = "Alice", Payment = 3000m, Bonus = 0.1m };

        using var template = ExcelTemplateTestHelper.CreateXlsxTemplate((wb, sheet, drawing) =>
        {
            ExcelTemplateTestHelper.SetCell(
                sheet,
                0,
                0,
                "${emp.Name}",
                comment: "jx:area(lastCell=\"B1\")\njx:updateCell(updater=\"myUpdater\" lastCell=\"A1\")",
                drawing: drawing);
            ExcelTemplateTestHelper.SetCell(sheet, 0, 1, "${emp.Payment}");
        });

        var data = new Dictionary<string, object?>(StringComparer.Ordinal)
        {
            ["emp"] = emp,
            ["myUpdater"] = new PrefixCellDataUpdater()
        };

        using XSSFWorkbook outWb = ExcelTemplateTestHelper.FillXlsx(template, data);
        ISheet outSheet = outWb.GetSheet("Template");

        Assert.Equal("[UPDATED] Alice", outSheet.GetRow(0).GetCell(0).StringCellValue);
        Assert.Equal(3000d, outSheet.GetRow(0).GetCell(1).NumericCellValue, 5);
    }

    [Fact]
    public void ImageCommand_EmbedsPngPictureInWorkbook()
    {
        using var template = ExcelTemplateTestHelper.CreateXlsxTemplate((wb, sheet, drawing) =>
        {
            ExcelTemplateTestHelper.SetCell(
                sheet,
                0,
                0,
                "",
                comment: "jx:area(lastCell=\"B2\")\njx:image(src=\"logo\" imageType=\"PNG\" lastCell=\"B2\")",
                drawing: drawing);
        });

        var data = new Dictionary<string, object?>(StringComparer.Ordinal)
        {
            ["logo"] = ExcelTemplateTestHelper.MinimalPngBytes
        };

        using XSSFWorkbook outWb = ExcelTemplateTestHelper.FillXlsx(template, data);
        var pictures = outWb.GetAllPictures();
        Assert.NotEmpty(pictures);
        var pic = Assert.IsAssignableFrom<IPictureData>(pictures[0]);
        Assert.Equal(ExcelTemplateTestHelper.MinimalPngBytes.Length, pic.Data.Length);
    }
}
