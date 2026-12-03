using System;
using System.Collections.Generic;
using Jxls.Formula;
using NPOI.SS.UserModel;
using NPOI.XSSF.UserModel;
using Xunit;

namespace Jxls.Tests.Integration;

public class EachAndFormulaIntegrationTests
{
    [Theory]
    [InlineData(false)] // StandardFormulaProcessor
    [InlineData(true)]  // FastFormulaProcessor
    public void EachAndSumFormulas_ExpandsFiveEmployeesAndRewritesFormulas(bool useFastFormulaProcessor)
    {
        var employees = ExcelTemplateTestHelper.CreateSampleEmployees();

        using var template = ExcelTemplateTestHelper.CreateXlsxTemplate((wb, sheet, drawing) =>
        {
            ICellStyle headerStyle = wb.CreateCellStyle();
            IFont boldFont = wb.CreateFont();
            boldFont.IsBold = true;
            headerStyle.SetFont(boldFont);

            // Row 0 (Excel Row 1): Title + jx:area(lastCell="D4")
            ExcelTemplateTestHelper.SetCell(sheet, 0, 0, "Employee Report", headerStyle, "jx:area(lastCell=\"D4\")", drawing);

            // Row 1 (Excel Row 2): Headers
            ExcelTemplateTestHelper.SetCell(sheet, 1, 0, "Name", headerStyle);
            ExcelTemplateTestHelper.SetCell(sheet, 1, 1, "Payment", headerStyle);
            ExcelTemplateTestHelper.SetCell(sheet, 1, 2, "Bonus", headerStyle);
            ExcelTemplateTestHelper.SetCell(sheet, 1, 3, "Total", headerStyle);

            // Row 2 (Excel Row 3): jx:each(items="employees" var="emp" lastCell="D3")
            ExcelTemplateTestHelper.SetCell(sheet, 2, 0, "${emp.Name}", comment: "jx:each(items=\"employees\" var=\"emp\" lastCell=\"D3\")", drawing: drawing);
            ExcelTemplateTestHelper.SetCell(sheet, 2, 1, "${emp.Payment}");
            ExcelTemplateTestHelper.SetCell(sheet, 2, 2, "${emp.Bonus}");
            ExcelTemplateTestHelper.SetCell(sheet, 2, 3, "${emp.Payment + emp.Bonus}");

            // Row 3 (Excel Row 4): Total row with SUM(B3), SUM(C3), SUM(D3)
            ExcelTemplateTestHelper.SetCell(sheet, 3, 0, "Total", headerStyle);
            ExcelTemplateTestHelper.SetFormula(sheet, 3, 1, "SUM(B3)", headerStyle);
            ExcelTemplateTestHelper.SetFormula(sheet, 3, 2, "SUM(C3)", headerStyle);
            ExcelTemplateTestHelper.SetFormula(sheet, 3, 3, "SUM(D3)", headerStyle);
        });

        var data = new Dictionary<string, object?>(StringComparer.Ordinal)
        {
            ["employees"] = employees
        };

        using XSSFWorkbook outWb = ExcelTemplateTestHelper.FillXlsx(template, data, b =>
        {
            if (useFastFormulaProcessor)
            {
                b.WithFastFormulaProcessor();
            }
            else
            {
                b.WithFormulaProcessor(new StandardFormulaProcessor());
            }
        });

        ISheet outSheet = outWb.GetSheet("Template");
        Assert.NotNull(outSheet);

        // Verify header style preserved
        Assert.True(outWb.GetFontAt(outSheet.GetRow(1).GetCell(0).CellStyle.FontIndex).IsBold);

        // Verify all 5 employee rows (rows 2..6 in 0-based indexing, Excel rows 3..7)
        for (int i = 0; i < employees.Count; i++)
        {
            IRow row = outSheet.GetRow(2 + i);
            Assert.NotNull(row);
            Assert.Equal(employees[i].Name, row.GetCell(0).StringCellValue);
            Assert.Equal((double)employees[i].Payment, row.GetCell(1).NumericCellValue, 5);
            Assert.Equal((double)employees[i].Bonus, row.GetCell(2).NumericCellValue, 5);
            Assert.Equal((double)(employees[i].Payment + employees[i].Bonus), row.GetCell(3).NumericCellValue, 5);
        }

        // Verify Total row at index 7 (Excel row 8)
        IRow totalRow = outSheet.GetRow(7);
        Assert.NotNull(totalRow);
        Assert.Equal("Total", totalRow.GetCell(0).StringCellValue);
        Assert.Equal("SUM(B3:B7)", totalRow.GetCell(1).CellFormula);
        Assert.Equal("SUM(C3:C7)", totalRow.GetCell(2).CellFormula);
        Assert.Equal("SUM(D3:D7)", totalRow.GetCell(3).CellFormula);
    }

    [Fact]
    public void Each_SupportsCamelCasePropertyAccess()
    {
        var employees = ExcelTemplateTestHelper.CreateSampleEmployees();

        using var template = ExcelTemplateTestHelper.CreateXlsxTemplate((wb, sheet, drawing) =>
        {
            ExcelTemplateTestHelper.SetCell(sheet, 0, 0, "Name", comment: "jx:area(lastCell=\"B2\")", drawing: drawing);
            ExcelTemplateTestHelper.SetCell(sheet, 0, 1, "Payment");

            ExcelTemplateTestHelper.SetCell(sheet, 1, 0, "${emp.name}", comment: "jx:each(items=\"employees\" var=\"emp\" lastCell=\"B2\")", drawing: drawing);
            ExcelTemplateTestHelper.SetCell(sheet, 1, 1, "${emp.payment}");
        });

        var data = new Dictionary<string, object?>(StringComparer.Ordinal)
        {
            ["employees"] = employees
        };

        using XSSFWorkbook outWb = ExcelTemplateTestHelper.FillXlsx(template, data);
        ISheet outSheet = outWb.GetSheet("Template");

        for (int i = 0; i < employees.Count; i++)
        {
            IRow row = outSheet.GetRow(1 + i);
            Assert.Equal(employees[i].Name, row.GetCell(0).StringCellValue);
            Assert.Equal((double)employees[i].Payment, row.GetCell(1).NumericCellValue, 5);
        }
    }
}
