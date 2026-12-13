using System;
using System.Collections.Generic;
using System.Data;
using System.IO;
using System.Runtime.CompilerServices;
using System.Threading;
using System.Threading.Tasks;
using Jxls.Builder;
using Jxls.Common;
using Jxls.Extensions.DependencyInjection;
using Jxls.Transform.Npoi;
using Microsoft.Extensions.DependencyInjection;
using NPOI.XSSF.UserModel;
using Xunit;

namespace Jxls.Tests.Integration;

public class JavaParityEdgeCaseTests
{
    [Fact]
    public void TC01_DataTableBinding_MapsRowsAndDbNullCorrectly()
    {
        var table = new DataTable("Employees");
        table.Columns.Add("Name", typeof(string));
        table.Columns.Add("Payment", typeof(decimal));
        table.Columns.Add("Note", typeof(string));

        table.Rows.Add("Alice", 1200m, "Lead");
        table.Rows.Add("Bob", 950m, DBNull.Value);
        table.Rows.Add("Charlie", 1500m, "Senior");

        using var template = ExcelTemplateTestHelper.CreateXlsxTemplate((_, sheet, drawing) =>
        {
            ExcelTemplateTestHelper.SetCell(sheet, 0, 0, "Name", comment: "jx:area(lastCell=\"C2\")", drawing: drawing);
            ExcelTemplateTestHelper.SetCell(sheet, 0, 1, "Payment");
            ExcelTemplateTestHelper.SetCell(sheet, 0, 2, "Note");

            ExcelTemplateTestHelper.SetCell(sheet, 1, 0, "${e.Name}", comment: "jx:each(items=\"employees\" var=\"e\" lastCell=\"C2\")", drawing: drawing);
            ExcelTemplateTestHelper.SetCell(sheet, 1, 1, "${e.Payment}");
            ExcelTemplateTestHelper.SetCell(sheet, 1, 2, "${e.Note}");
        });

        var data = new Dictionary<string, object?>().PutDataTable("employees", table);
        using var outStream = new MemoryStream();

        JxlsNpoiTemplateFillerBuilder.NewInstance()
            .WithTemplate(template)
            .Build()
            .Fill(data, new JxlsOutputStream(outStream));

        using var wb = new XSSFWorkbook(new MemoryStream(outStream.ToArray()));
        var sheet = wb.GetSheetAt(0);

        Assert.Equal("Alice", sheet.GetRow(1).GetCell(0).StringCellValue);
        Assert.Equal(1200d, sheet.GetRow(1).GetCell(1).NumericCellValue);
        Assert.Equal("Lead", sheet.GetRow(1).GetCell(2).StringCellValue);

        Assert.Equal("Bob", sheet.GetRow(2).GetCell(0).StringCellValue);
        Assert.Equal(950d, sheet.GetRow(2).GetCell(1).NumericCellValue);
        Assert.True(string.IsNullOrEmpty(sheet.GetRow(2).GetCell(2)?.ToString()));

        Assert.Equal("Charlie", sheet.GetRow(3).GetCell(0).StringCellValue);
    }

    [Fact]
    public void TC01b_DataReaderBinding_MapsRowsCorrectly()
    {
        var table = new DataTable();
        table.Columns.Add("Code", typeof(string));
        table.Columns.Add("Amount", typeof(int));
        table.Rows.Add("A01", 10);
        table.Rows.Add("A02", DBNull.Value);

        using var reader = table.CreateDataReader();
        var data = new Dictionary<string, object?>().PutDataReader("items", reader);

        var rows = Assert.IsAssignableFrom<IList<IDictionary<string, object?>>>(data["items"]);
        Assert.Equal(2, rows.Count);
        Assert.Equal("A01", rows[0]["Code"]);
        Assert.Null(rows[1]["Amount"]);
    }

    [Fact]
    public async Task TC02_FillAsync_WithAsyncEnumerableAndCancellation_Works()
    {
        using var template = ExcelTemplateTestHelper.CreateXlsxTemplate((_, sheet, drawing) =>
        {
            ExcelTemplateTestHelper.SetCell(sheet, 0, 0, "Name", comment: "jx:area(lastCell=\"A2\")", drawing: drawing);
            ExcelTemplateTestHelper.SetCell(sheet, 1, 0, "${e.Name}", comment: "jx:each(items=\"employees\" var=\"e\" lastCell=\"A2\")", drawing: drawing);
        });

        var filler = JxlsNpoiTemplateFillerBuilder.NewInstance()
            .WithTemplate(template)
            .Build();

        using var outStream = new MemoryStream();
        await filler.FillAsync("employees", StreamEmployeesAsync(), new JxlsOutputStream(outStream));

        using var wb = new XSSFWorkbook(new MemoryStream(outStream.ToArray()));
        var sheet = wb.GetSheetAt(0);
        Assert.Equal("Async-1", sheet.GetRow(1).GetCell(0).StringCellValue);
        Assert.Equal("Async-2", sheet.GetRow(2).GetCell(0).StringCellValue);

        using var cts = new CancellationTokenSource();
        cts.Cancel();
        await Assert.ThrowsAnyAsync<OperationCanceledException>(
            () => filler.FillAsync(new Dictionary<string, object?>(), new JxlsOutputStream(new MemoryStream()), cts.Token));
    }

    [Fact]
    public async Task TC03_DependencyInjection_AddJxlsNpoi_ResolvesAndFillsWorkbook()
    {
        var services = new ServiceCollection();
        services.AddJxlsNpoi();
        await using var provider = services.BuildServiceProvider();

        var reportService = provider.GetRequiredService<IJxlsReportService>();

        using var template = ExcelTemplateTestHelper.CreateXlsxTemplate((_, sheet, drawing) =>
        {
            ExcelTemplateTestHelper.SetCell(sheet, 0, 0, "Title: ${title}", comment: "jx:area(lastCell=\"A1\")", drawing: drawing);
        });

        var bytes = await reportService.FillToBytesAsync(
            template,
            new Dictionary<string, object?> { ["title"] = "Q4 Report" });

        Assert.NotEmpty(bytes);
        using var wb = new XSSFWorkbook(new MemoryStream(bytes));
        Assert.Equal("Title: Q4 Report", wb.GetSheetAt(0).GetRow(0).GetCell(0).StringCellValue);
    }

    private static async IAsyncEnumerable<Employee> StreamEmployeesAsync(
        [EnumeratorCancellation] CancellationToken ct = default)
    {
        await Task.Yield();
        ct.ThrowIfCancellationRequested();
        yield return new Employee { Name = "Async-1", Payment = 100m };
        await Task.Yield();
        yield return new Employee { Name = "Async-2", Payment = 200m };
    }
}
