using System;
using System.Collections.Generic;
using Jxls.Builder;
using NPOI.HSSF.UserModel;
using NPOI.SS.UserModel;
using NPOI.XSSF.UserModel;
using Xunit;

namespace Jxls.Tests.Integration;

public class MultiSheetAndStreamingTests
{
    [Theory]
    [InlineData(KeepTemplateSheet.Delete)]
    [InlineData(KeepTemplateSheet.Keep)]
    public void MultisheetEach_GeneratesOneSheetPerItemAndRespectsKeepTemplateSheet(KeepTemplateSheet keepMode)
    {
        var employees = new List<Employee>
        {
            new() { Name = "Elsa", Payment = 1500m, Bonus = 0.15m, Department = "Engineering" },
            new() { Name = "Oleg", Payment = 2300m, Bonus = 0.25m, Department = "Sales" },
            new() { Name = "Neil", Payment = 2500m, Bonus = 0.00m, Department = "HR" }
        };
        var sheetNames = new List<string> { "ElsaSheet", "OlegSheet", "NeilSheet" };

        using var template = ExcelTemplateTestHelper.CreateXlsxTemplate("Template", (wb, sheet, drawing) =>
        {
            ExcelTemplateTestHelper.SetCell(sheet, 0, 0, "Name", comment: "jx:area(lastCell=\"B2\")", drawing: drawing);
            ExcelTemplateTestHelper.SetCell(sheet, 0, 1, "Payment");

            ExcelTemplateTestHelper.SetCell(
                sheet,
                1,
                0,
                "${emp.Name}",
                comment: "jx:each(items=\"employees\" var=\"emp\" multisheet=\"sheetNames\" lastCell=\"B2\")",
                drawing: drawing);
            ExcelTemplateTestHelper.SetCell(sheet, 1, 1, "${emp.Payment}");
        });

        var data = new Dictionary<string, object?>(StringComparer.Ordinal)
        {
            ["employees"] = employees,
            ["sheetNames"] = sheetNames
        };

        using XSSFWorkbook outWb = ExcelTemplateTestHelper.FillXlsx(template, data, b => b.WithKeepTemplateSheet(keepMode));

        if (keepMode == KeepTemplateSheet.Delete)
        {
            Assert.Equal(3, outWb.NumberOfSheets);
            Assert.Null(outWb.GetSheet("Template"));
        }
        else
        {
            Assert.Equal(4, outWb.NumberOfSheets);
            Assert.NotNull(outWb.GetSheet("Template"));
        }

        for (int i = 0; i < employees.Count; i++)
        {
            ISheet s = outWb.GetSheet(sheetNames[i]);
            Assert.NotNull(s);
            Assert.Equal("Name", s.GetRow(0).GetCell(0).StringCellValue);
            Assert.Equal(employees[i].Name, s.GetRow(1).GetCell(0).StringCellValue);
            Assert.Equal((double)employees[i].Payment, s.GetRow(1).GetCell(1).NumericCellValue, 5);
        }
    }

    [Fact]
    public void HssfXlsTemplate_RoundTrip_ProducesValidXlsOutput()
    {
        var employees = ExcelTemplateTestHelper.CreateSampleEmployees();

        using var template = ExcelTemplateTestHelper.CreateXlsTemplate((wb, sheet, drawing) =>
        {
            ExcelTemplateTestHelper.SetCell(sheet, 0, 0, "Name", comment: "jx:area(lastCell=\"B2\")", drawing: drawing);
            ExcelTemplateTestHelper.SetCell(sheet, 0, 1, "Payment");

            ExcelTemplateTestHelper.SetCell(
                sheet,
                1,
                0,
                "${emp.Name}",
                comment: "jx:each(items=\"employees\" var=\"emp\" lastCell=\"B2\")",
                drawing: drawing);
            ExcelTemplateTestHelper.SetCell(sheet, 1, 1, "${emp.Payment}");
        });

        var data = new Dictionary<string, object?>(StringComparer.Ordinal)
        {
            ["employees"] = employees
        };

        using HSSFWorkbook outWb = ExcelTemplateTestHelper.FillXls(template, data);
        ISheet outSheet = outWb.GetSheet("Template");
        Assert.NotNull(outSheet);

        for (int i = 0; i < employees.Count; i++)
        {
            IRow row = outSheet.GetRow(1 + i);
            Assert.NotNull(row);
            Assert.Equal(employees[i].Name, row.GetCell(0).StringCellValue);
            Assert.Equal((double)employees[i].Payment, row.GetCell(1).NumericCellValue, 5);
        }
    }

    [Fact]
    public void StreamingOn_SxssfWorkbook_ProducesValidXlsxWithExactData()
    {
        var employees = ExcelTemplateTestHelper.CreateSampleEmployees();

        using var template = ExcelTemplateTestHelper.CreateXlsxTemplate((wb, sheet, drawing) =>
        {
            ExcelTemplateTestHelper.SetCell(sheet, 0, 0, "Name", comment: "jx:area(lastCell=\"C2\")", drawing: drawing);
            ExcelTemplateTestHelper.SetCell(sheet, 0, 1, "Payment");
            ExcelTemplateTestHelper.SetCell(sheet, 0, 2, "Bonus");

            ExcelTemplateTestHelper.SetCell(
                sheet,
                1,
                0,
                "${emp.Name}",
                comment: "jx:each(items=\"employees\" var=\"emp\" lastCell=\"C2\")",
                drawing: drawing);
            ExcelTemplateTestHelper.SetCell(sheet, 1, 1, "${emp.Payment}");
            ExcelTemplateTestHelper.SetCell(sheet, 1, 2, "${emp.Bonus}");
        });

        var data = new Dictionary<string, object?>(StringComparer.Ordinal)
        {
            ["employees"] = employees
        };

        using XSSFWorkbook outWb = ExcelTemplateTestHelper.FillXlsx(
            template,
            data,
            b => b.WithStreaming(JxlsStreaming.StreamingOn));

        ISheet outSheet = outWb.GetSheet("Template");
        Assert.NotNull(outSheet);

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
