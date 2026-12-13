using System.Collections.Generic;
using System.IO;
using System.Threading;
using Jxls.Extensions.DependencyInjection;
using Microsoft.AspNetCore.Builder;
using Microsoft.AspNetCore.Http;
using NPOI.XSSF.UserModel;

var builder = WebApplication.CreateBuilder(args);
builder.Services.AddJxlsNpoi();

var app = builder.Build();

app.MapGet("/reports/employees", async (IJxlsReportService reportService, CancellationToken ct) =>
{
    using var template = CreateInMemoryTemplate();
    var data = new Dictionary<string, object?>
    {
        ["employees"] = new[]
        {
            new { Name = "Alice", Department = "Engineering", Salary = 2400m },
            new { Name = "Bob", Department = "Sales", Salary = 1950m }
        }
    };

    var bytes = await reportService.FillToBytesAsync(template, data, ct);
    return Results.File(
        bytes,
        "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        "employees-report.xlsx");
});

app.Run();

static MemoryStream CreateInMemoryTemplate()
{
    var ms = new MemoryStream();
    using var wb = new XSSFWorkbook();
    var sheet = wb.CreateSheet("Report");
    var drawing = sheet.CreateDrawingPatriarch();
    var factory = wb.GetCreationHelper();

    var h0 = sheet.CreateRow(0).CreateCell(0);
    h0.SetCellValue("Employee");
    var c1 = drawing.CreateCellComment(factory.CreateClientAnchor());
    c1.String = factory.CreateRichTextString("jx:area(lastCell=\"A2\")");
    h0.CellComment = c1;

    var r1 = sheet.CreateRow(1).CreateCell(0);
    r1.SetCellValue("${e.Name}");
    var c2 = drawing.CreateCellComment(factory.CreateClientAnchor());
    c2.String = factory.CreateRichTextString("jx:each(items=\"employees\" var=\"e\" lastCell=\"A2\")");
    r1.CellComment = c2;

    wb.Write(ms, leaveOpen: true);
    ms.Position = 0;
    return ms;
}
