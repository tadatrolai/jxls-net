using System;
using System.Collections.Generic;
using NPOI.SS.UserModel;
using NPOI.XSSF.UserModel;
using Xunit;

namespace Jxls.Tests.Integration;

public class EachAdvancedIntegrationTests
{
    [Fact]
    public void Each_WithSelectAndOrderByAsc_FiltersAndSortsAscending()
    {
        var employees = ExcelTemplateTestHelper.CreateSampleEmployees();
        // Active employees: Elsa (1500), Oleg (2300), Neil (2500), John (2800). Maria is inactive.
        // Sorted by emp.Name ASC: Elsa, John, Neil, Oleg

        using var template = ExcelTemplateTestHelper.CreateXlsxTemplate((wb, sheet, drawing) =>
        {
            ExcelTemplateTestHelper.SetCell(sheet, 0, 0, "Name", comment: "jx:area(lastCell=\"B2\")", drawing: drawing);
            ExcelTemplateTestHelper.SetCell(sheet, 0, 1, "Payment");

            ExcelTemplateTestHelper.SetCell(
                sheet,
                1,
                0,
                "${emp.Name}",
                comment: "jx:each(items=\"employees\" var=\"emp\" select=\"emp.Active\" orderBy=\"emp.Name ASC\" lastCell=\"B2\")",
                drawing: drawing);
            ExcelTemplateTestHelper.SetCell(sheet, 1, 1, "${emp.Payment}");
        });

        var data = new Dictionary<string, object?>(StringComparer.Ordinal)
        {
            ["employees"] = employees
        };

        using XSSFWorkbook outWb = ExcelTemplateTestHelper.FillXlsx(template, data);
        ISheet outSheet = outWb.GetSheet("Template");

        string[] expectedNames = { "Elsa", "John", "Neil", "Oleg" };
        double[] expectedPayments = { 1500, 2800, 2500, 2300 };

        for (int i = 0; i < expectedNames.Length; i++)
        {
            IRow row = outSheet.GetRow(1 + i);
            Assert.NotNull(row);
            Assert.Equal(expectedNames[i], row.GetCell(0).StringCellValue);
            Assert.Equal(expectedPayments[i], row.GetCell(1).NumericCellValue, 5);
        }

        // Row 5 (index 5) should be empty / not populated with Maria
        IRow? extraRow = outSheet.GetRow(1 + expectedNames.Length);
        Assert.True(extraRow == null || extraRow.GetCell(0) == null || extraRow.GetCell(0).CellType == CellType.Blank);
    }

    [Fact]
    public void Each_WithOrderByPaymentDesc_SortsDescending()
    {
        var employees = ExcelTemplateTestHelper.CreateSampleEmployees();
        // Payment DESC: John (2800), Neil (2500), Oleg (2300), Maria (1700), Elsa (1500)

        using var template = ExcelTemplateTestHelper.CreateXlsxTemplate((wb, sheet, drawing) =>
        {
            ExcelTemplateTestHelper.SetCell(sheet, 0, 0, "Name", comment: "jx:area(lastCell=\"B2\")", drawing: drawing);
            ExcelTemplateTestHelper.SetCell(sheet, 0, 1, "Payment");

            ExcelTemplateTestHelper.SetCell(
                sheet,
                1,
                0,
                "${emp.Name}",
                comment: "jx:each(items=\"employees\" var=\"emp\" orderBy=\"emp.Payment DESC\" lastCell=\"B2\")",
                drawing: drawing);
            ExcelTemplateTestHelper.SetCell(sheet, 1, 1, "${emp.Payment}");
        });

        var data = new Dictionary<string, object?>(StringComparer.Ordinal)
        {
            ["employees"] = employees
        };

        using XSSFWorkbook outWb = ExcelTemplateTestHelper.FillXlsx(template, data);
        ISheet outSheet = outWb.GetSheet("Template");

        string[] expectedNames = { "John", "Neil", "Oleg", "Maria", "Elsa" };
        double[] expectedPayments = { 2800, 2500, 2300, 1700, 1500 };

        for (int i = 0; i < expectedNames.Length; i++)
        {
            IRow row = outSheet.GetRow(1 + i);
            Assert.Equal(expectedNames[i], row.GetCell(0).StringCellValue);
            Assert.Equal(expectedPayments[i], row.GetCell(1).NumericCellValue, 5);
        }
    }

    [Fact]
    public void Each_WithGroupBy_GroupsItemsByDepartment()
    {
        var employees = ExcelTemplateTestHelper.CreateSampleEmployees();

        using var template = ExcelTemplateTestHelper.CreateXlsxTemplate((wb, sheet, drawing) =>
        {
            // Area A1:B4
            ExcelTemplateTestHelper.SetCell(sheet, 0, 0, "Department Report", comment: "jx:area(lastCell=\"B4\")", drawing: drawing);

            // Outer each with groupBy="emp.Department", groupOrder="ASC"
            // Row 1 (Excel row 2): Department header ${group.item.Department}
            // Row 2 (Excel row 3): Inner each over group.items
            ExcelTemplateTestHelper.SetCell(
                sheet,
                1,
                0,
                "${group.item.Department}",
                comment: "jx:each(items=\"employees\" var=\"group\" groupBy=\"group.Department\" groupOrder=\"ASC\" lastCell=\"B3\")",
                drawing: drawing);

            ExcelTemplateTestHelper.SetCell(
                sheet,
                2,
                0,
                "${e.Name}",
                comment: "jx:each(items=\"group.items\" var=\"e\" lastCell=\"B3\")",
                drawing: drawing);
            ExcelTemplateTestHelper.SetCell(sheet, 2, 1, "${e.Payment}");
        });

        var data = new Dictionary<string, object?>(StringComparer.Ordinal)
        {
            ["employees"] = employees
        };

        using XSSFWorkbook outWb = ExcelTemplateTestHelper.FillXlsx(template, data);
        ISheet outSheet = outWb.GetSheet("Template");

        // Expected layout (grouped ASC: Engineering, HR, Sales):
        // Row 1: Engineering
        // Row 2: Elsa | 1500
        // Row 3: Oleg | 2300
        // Row 4: HR
        // Row 5: John | 2800
        // Row 6: Sales
        // Row 7: Neil | 2500
        // Row 8: Maria | 1700
        Assert.Equal("Engineering", outSheet.GetRow(1).GetCell(0).StringCellValue);
        Assert.Equal("Elsa", outSheet.GetRow(2).GetCell(0).StringCellValue);
        Assert.Equal(1500, outSheet.GetRow(2).GetCell(1).NumericCellValue, 5);
        Assert.Equal("Oleg", outSheet.GetRow(3).GetCell(0).StringCellValue);
        Assert.Equal(2300, outSheet.GetRow(3).GetCell(1).NumericCellValue, 5);

        Assert.Equal("HR", outSheet.GetRow(4).GetCell(0).StringCellValue);
        Assert.Equal("John", outSheet.GetRow(5).GetCell(0).StringCellValue);
        Assert.Equal(2800, outSheet.GetRow(5).GetCell(1).NumericCellValue, 5);

        Assert.Equal("Sales", outSheet.GetRow(6).GetCell(0).StringCellValue);
        Assert.Equal("Neil", outSheet.GetRow(7).GetCell(0).StringCellValue);
        Assert.Equal(2500, outSheet.GetRow(7).GetCell(1).NumericCellValue, 5);
        Assert.Equal("Maria", outSheet.GetRow(8).GetCell(0).StringCellValue);
        Assert.Equal(1700, outSheet.GetRow(8).GetCell(1).NumericCellValue, 5);
    }

    [Fact]
    public void Each_WithDirectionRight_ExpandsHorizontally()
    {
        var employees = ExcelTemplateTestHelper.CreateSampleEmployees();

        using var template = ExcelTemplateTestHelper.CreateXlsxTemplate((wb, sheet, drawing) =>
        {
            ExcelTemplateTestHelper.SetCell(sheet, 0, 0, "Employees", comment: "jx:area(lastCell=\"B3\")", drawing: drawing);

            // B2:B3 expanded RIGHT across columns B, C, D, E, F
            ExcelTemplateTestHelper.SetCell(
                sheet,
                1,
                1,
                "${emp.Name}",
                comment: "jx:each(items=\"employees\" var=\"emp\" direction=\"RIGHT\" lastCell=\"B3\")",
                drawing: drawing);
            ExcelTemplateTestHelper.SetCell(sheet, 2, 1, "${emp.Payment}");
        });

        var data = new Dictionary<string, object?>(StringComparer.Ordinal)
        {
            ["employees"] = employees
        };

        using XSSFWorkbook outWb = ExcelTemplateTestHelper.FillXlsx(template, data);
        ISheet outSheet = outWb.GetSheet("Template");

        for (int i = 0; i < employees.Count; i++)
        {
            Assert.Equal(employees[i].Name, outSheet.GetRow(1).GetCell(1 + i).StringCellValue);
            Assert.Equal((double)employees[i].Payment, outSheet.GetRow(2).GetCell(1 + i).NumericCellValue, 5);
        }
    }
}
