using System;
using System.Collections.Generic;
using System.IO;
using Jxls.Template;
using NPOI.SS.UserModel;
using NPOI.XSSF.UserModel;
using Xunit;

namespace Jxls.Tests.Integration;

public class GridAndSimpleExporterTests
{
    [Fact]
    public void GridCommand_RendersHeadersAndDataRows()
    {
        var employees = ExcelTemplateTestHelper.CreateSampleEmployees();
        var headers = new List<string> { "Name", "Payment", "Bonus" };

        using var template = ExcelTemplateTestHelper.CreateXlsxTemplate((wb, sheet, drawing) =>
        {
            ExcelTemplateTestHelper.SetCell(
                sheet,
                0,
                0,
                "${header}",
                comment: "jx:area(lastCell=\"A2\")\njx:grid(headers=\"headers\" data=\"data\" props=\"Name,Payment,Bonus\" lastCell=\"A2\" areas=[\"A1:A1\",\"A2:A2\"])",
                drawing: drawing);
            ExcelTemplateTestHelper.SetCell(sheet, 1, 0, "${cell}");
        });

        var data = new Dictionary<string, object?>(StringComparer.Ordinal)
        {
            ["headers"] = headers,
            ["data"] = employees
        };

        using XSSFWorkbook outWb = ExcelTemplateTestHelper.FillXlsx(template, data);
        ISheet outSheet = outWb.GetSheet("Template");

        // Header row (row 0)
        IRow headerRow = outSheet.GetRow(0);
        Assert.NotNull(headerRow);
        Assert.Equal("Name", headerRow.GetCell(0).StringCellValue);
        Assert.Equal("Payment", headerRow.GetCell(1).StringCellValue);
        Assert.Equal("Bonus", headerRow.GetCell(2).StringCellValue);

        // Data rows (rows 1..5)
        for (int i = 0; i < employees.Count; i++)
        {
            IRow row = outSheet.GetRow(1 + i);
            Assert.NotNull(row);
            Assert.Equal(employees[i].Name, row.GetCell(0).StringCellValue);
            Assert.Equal((double)employees[i].Payment, row.GetCell(1).NumericCellValue, 5);
            Assert.Equal((double)employees[i].Bonus, row.GetCell(2).NumericCellValue, 5);
        }
    }

    [Fact]
    public void SimpleExporter_GridExport_RendersHeadersAndEmployees()
    {
        var employees = ExcelTemplateTestHelper.CreateSampleEmployees();
        var headers = new List<string> { "Employee Name", "Salary", "Bonus Rate" };

        using var outMs = new MemoryStream();
        var exporter = new SimpleExporter();
        exporter.GridExport(headers, employees, "Name,Payment,Bonus", outMs);

        byte[] bytes = outMs.ToArray();
        Assert.NotEmpty(bytes);

        using var outWb = new XSSFWorkbook(new MemoryStream(bytes));
        ISheet outSheet = outWb.GetSheetAt(0);
        Assert.NotNull(outSheet);

        IRow headerRow = outSheet.GetRow(0);
        Assert.NotNull(headerRow);
        Assert.Equal("Employee Name", headerRow.GetCell(0).StringCellValue);
        Assert.Equal("Salary", headerRow.GetCell(1).StringCellValue);
        Assert.Equal("Bonus Rate", headerRow.GetCell(2).StringCellValue);

        for (int i = 0; i < employees.Count; i++)
        {
            IRow row = outSheet.GetRow(1 + i);
            Assert.NotNull(row);
            Assert.Equal(employees[i].Name, row.GetCell(0).StringCellValue);
            Assert.Equal((double)employees[i].Payment, row.GetCell(1).NumericCellValue, 5);
            Assert.Equal((double)employees[i].Bonus, row.GetCell(2).NumericCellValue, 5);
        }
    }
}
