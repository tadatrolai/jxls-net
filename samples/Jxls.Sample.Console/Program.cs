using System;
using System.Collections.Generic;
using System.IO;
using Jxls.Builder;
using Jxls.Transform.Npoi;
using NPOI.XSSF.UserModel;

var employees = new[]
{
    new { Name = "Alice", Department = "Engineering", Salary = 2400m },
    new { Name = "Bob", Department = "Product", Salary = 2100m },
    new { Name = "Charlie", Department = "Engineering", Salary = 2800m }
};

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
templateStream.Position = 0;

var outputPath = Path.Combine(Path.GetTempPath(), "jxls-sample-output.xlsx");
JxlsNpoiTemplateFillerBuilder.NewInstance()
    .WithTemplate(templateStream)
    .Build()
    .Fill(new Dictionary<string, object?> { ["employees"] = employees }, new JxlsOutputFile(outputPath));

Console.WriteLine($"Generated Excel report: {outputPath} ({new FileInfo(outputPath).Length} bytes)");
