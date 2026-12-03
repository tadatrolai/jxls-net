using System;
using System.Collections.Generic;
using NPOI.SS.UserModel;
using NPOI.XSSF.UserModel;
using Xunit;

namespace Jxls.Tests.Integration;

public class IfCommandIntegrationTests
{
    [Fact]
    public void IfCommand_WithIfAndElseAreas_RendersMatchingBranchOnly()
    {
        var employees = ExcelTemplateTestHelper.CreateSampleEmployees();
        // Elsa: 1500 (< 2000 -> Low)
        // Oleg: 2300 (>= 2000 -> High)
        // Neil: 2500 (>= 2000 -> High)
        // Maria: 1700 (< 2000 -> Low)
        // John: 2800 (>= 2000 -> High)

        using var template = ExcelTemplateTestHelper.CreateXlsxTemplate((wb, sheet, drawing) =>
        {
            // Area A1:C4
            ExcelTemplateTestHelper.SetCell(sheet, 0, 0, "Name", comment: "jx:area(lastCell=\"C4\")", drawing: drawing);
            ExcelTemplateTestHelper.SetCell(sheet, 0, 1, "Payment");
            ExcelTemplateTestHelper.SetCell(sheet, 0, 2, "Tier");

            // Row 1..3 (Excel rows 2..4): jx:each over A2:C4, containing jx:if at A3 with areas=["A3:C3","A4:C4"]
            // Actually, put jx:each on A2 with lastCell="C4", and jx:if on A3 with lastCell="C3" areas=["A3:C3","A4:C4"]
            // Wait: if jx:each is on A2:C3 (1 row) vs A3:C4 (2 rows), let's put jx:each on A2 with lastCell="C3" and jx:if on A2?
            // Even cleaner: jx:each on A2 with lastCell="C3" where A2:C2 is ifArea and A3:C3 is elseArea ->
            // jx:each(items="employees" var="emp" lastCell="C3") on A2, or jx:each on A3 with lastCell="C4" and jx:if on A3:
            // Let's use the exact comment from spec: jx:if(condition="emp.Payment >= 2000" lastCell="C3" areas=["A3:C3","A4:C4"])
            // Row 1 (Excel row 2): subheader / spacer or jx:each(items="employees" var="emp" lastCell="C4") on A3
            ExcelTemplateTestHelper.SetCell(
                sheet,
                2,
                0,
                "${emp.Name}",
                comment: "jx:each(items=\"employees\" var=\"emp\" lastCell=\"C4\")\njx:if(condition=\"emp.Payment >= 2000\" lastCell=\"C4\" areas=[\"A3:C3\",\"A4:C4\"])",
                drawing: drawing);
            ExcelTemplateTestHelper.SetCell(sheet, 2, 1, "${emp.Payment}");
            ExcelTemplateTestHelper.SetCell(sheet, 2, 2, "High");

            ExcelTemplateTestHelper.SetCell(sheet, 3, 0, "${emp.Name}");
            ExcelTemplateTestHelper.SetCell(sheet, 3, 1, "${emp.Payment}");
            ExcelTemplateTestHelper.SetCell(sheet, 3, 2, "Low");
        });

        var data = new Dictionary<string, object?>(StringComparer.Ordinal)
        {
            ["employees"] = employees
        };

        using XSSFWorkbook outWb = ExcelTemplateTestHelper.FillXlsx(template, data);
        ISheet outSheet = outWb.GetSheet("Template");

        // Header at row 0, empty row 1, then 5 employees starting at row 2..6
        string[] expectedTiers = { "Low", "High", "High", "Low", "High" };
        for (int i = 0; i < employees.Count; i++)
        {
            IRow row = outSheet.GetRow(2 + i);
            Assert.NotNull(row);
            Assert.Equal(employees[i].Name, row.GetCell(0).StringCellValue);
            Assert.Equal((double)employees[i].Payment, row.GetCell(1).NumericCellValue, 5);
            Assert.Equal(expectedTiers[i], row.GetCell(2).StringCellValue);
        }
    }

    [Fact]
    public void IfCommand_SingleBranch_OmitsNonMatchingRows()
    {
        var employees = ExcelTemplateTestHelper.CreateSampleEmployees();
        // Only >= 2000: Oleg (2300), Neil (2500), John (2800)

        using var template = ExcelTemplateTestHelper.CreateXlsxTemplate((wb, sheet, drawing) =>
        {
            ExcelTemplateTestHelper.SetCell(sheet, 0, 0, "Name", comment: "jx:area(lastCell=\"B2\")", drawing: drawing);
            ExcelTemplateTestHelper.SetCell(sheet, 0, 1, "Payment");

            ExcelTemplateTestHelper.SetCell(
                sheet,
                1,
                0,
                "${emp.Name}",
                comment: "jx:each(items=\"employees\" var=\"emp\" lastCell=\"B2\")\njx:if(condition=\"emp.Payment >= 2000\" lastCell=\"B2\")",
                drawing: drawing);
            ExcelTemplateTestHelper.SetCell(sheet, 1, 1, "${emp.Payment}");
        });

        var data = new Dictionary<string, object?>(StringComparer.Ordinal)
        {
            ["employees"] = employees
        };

        using XSSFWorkbook outWb = ExcelTemplateTestHelper.FillXlsx(template, data);
        ISheet outSheet = outWb.GetSheet("Template");

        string[] expectedNames = { "Oleg", "Neil", "John" };
        double[] expectedPayments = { 2300, 2500, 2800 };

        for (int i = 0; i < expectedNames.Length; i++)
        {
            IRow row = outSheet.GetRow(1 + i);
            Assert.NotNull(row);
            Assert.Equal(expectedNames[i], row.GetCell(0).StringCellValue);
            Assert.Equal(expectedPayments[i], row.GetCell(1).NumericCellValue, 5);
        }

        IRow? afterRow = outSheet.GetRow(1 + expectedNames.Length);
        Assert.True(afterRow == null || afterRow.GetCell(0) == null || afterRow.GetCell(0).CellType == CellType.Blank);
    }
}
