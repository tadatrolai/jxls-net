using System;
using System.Collections.Generic;
using System.IO;
using System.Text.Json;
using Jxls.Builder;
using Jxls.Npoi.Pdf;
using Jxls.Transform.Npoi;
using Jxls.Validation.Npoi;
using NPOI.XSSF.UserModel;

var employees = new[]
{
    new { Name = "Alice", Department = "Engineering", Salary = 2400m },
    new { Name = "Bob", Department = "Product", Salary = 2100m },
    new { Name = "Charlie", Department = "Engineering", Salary = 2800m }
};

var data = new Dictionary<string, object?> { ["employees"] = employees };

// 1. Build a sample JXLS Excel template in memory and save a copy for CLI demo
var templatePath = Path.Combine(Path.GetTempPath(), "jxls-sample-template.xlsx");
var dataJsonPath = Path.Combine(Path.GetTempPath(), "jxls-sample-data.json");
var xlsxOutputPath = Path.Combine(Path.GetTempPath(), "jxls-sample-output.xlsx");
var pdfOutputPath = Path.Combine(Path.GetTempPath(), "jxls-sample-output.pdf");

using var templateStream = new MemoryStream();
using (var wb = new XSSFWorkbook())
{
    var sheet = wb.CreateSheet("Employees");
    var drawing = sheet.CreateDrawingPatriarch();
    var factory = wb.GetCreationHelper();

    void SetComment(NPOI.SS.UserModel.ICell cell, string text)
    {
        var anchor = factory.CreateClientAnchor();
        anchor.Col1 = cell.ColumnIndex;
        anchor.Col2 = cell.ColumnIndex + 3;
        anchor.Row1 = cell.RowIndex;
        anchor.Row2 = cell.RowIndex + 2;
        var comment = drawing.CreateCellComment(anchor);
        comment.String = factory.CreateRichTextString(text);
        cell.CellComment = comment;
    }

    var header = sheet.CreateRow(0);
    var h0 = header.CreateCell(0); h0.SetCellValue("Name"); SetComment(h0, "jx:area(lastCell=\"C2\")");
    header.CreateCell(1).SetCellValue("Department");
    header.CreateCell(2).SetCellValue("Salary");

    var row = sheet.CreateRow(1);
    var c0 = row.CreateCell(0); c0.SetCellValue("${e.Name}"); SetComment(c0, "jx:each(items=\"employees\" var=\"e\" lastCell=\"C2\")");
    row.CreateCell(1).SetCellValue("${e.Department}");
    row.CreateCell(2).SetCellValue("${e.Salary}");

    wb.Write(templateStream, leaveOpen: true);
}

var templateBytes = templateStream.ToArray();
File.WriteAllBytes(templatePath, templateBytes);
var sampleJson = JsonSerializer.Serialize(new { employees }, new JsonSerializerOptions { WriteIndented = true });
File.WriteAllText(dataJsonPath, sampleJson);

// 2. Pre-flight validate the template (static + dry-run with JSON data)
using (var validateStream = new MemoryStream(templateBytes, writable: false))
{
    var validation = JxlsTemplateValidator.Validate(validateStream, new TemplateValidationOptions
    {
        SampleJsonData = sampleJson
    });

    Console.WriteLine($"Template validation: IsValid={validation.IsValid} (Errors={validation.ErrorCount}, Warnings={validation.WarningCount})");
    if (!validation.IsValid)
    {
        foreach (var issue in validation.Issues)
        {
            Console.WriteLine($"  {issue}");
        }
        return;
    }
}

// 3. Fill to Excel (.xlsx)
using (var xlsxTemplateStream = new MemoryStream(templateBytes, writable: false))
{
    JxlsNpoiTemplateFillerBuilder.NewInstance()
        .WithTemplate(xlsxTemplateStream)
        .Build()
        .Fill(data, new JxlsOutputFile(xlsxOutputPath));
}
Console.WriteLine($"Generated Excel report: {xlsxOutputPath} ({new FileInfo(xlsxOutputPath).Length} bytes)");

// 4. Fill and export directly to PDF (.pdf) via Jxls.Npoi.Pdf (pure-managed Apache-2.0)
using (var pdfTemplateStream = new MemoryStream(templateBytes, writable: false))
{
    JxlsNpoiTemplateFillerBuilder.NewInstance()
        .WithTemplate(pdfTemplateStream)
        .BuildAndFillToPdf(data, pdfOutputPath, new PdfExportOptions
        {
            PageSize = PdfPageSize.A4,
            ShowGridlines = true,
            ShowPageNumbers = true
        });
}
Console.WriteLine($"Generated PDF report:   {pdfOutputPath} ({new FileInfo(pdfOutputPath).Length} bytes)");

// 5. Print ready-to-run Jxls.Cli commands using the generated template & JSON
Console.WriteLine();
Console.WriteLine("Try Jxls.Cli (dotnet tool install -g Jxls.Cli) with these files:");
Console.WriteLine($"  jxls validate \"{templatePath}\" --data \"{dataJsonPath}\"");
Console.WriteLine($"  jxls fill \"{templatePath}\" --data \"{dataJsonPath}\" --out \"{xlsxOutputPath}\"");
