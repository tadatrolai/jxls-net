using System;
using System.Collections.Generic;
using System.IO;
using Jxls.Builder;
using Jxls.Transform.Npoi;
using NPOI.HSSF.UserModel;
using NPOI.SS.UserModel;
using NPOI.XSSF.UserModel;

namespace Jxls.Tests.Integration;

public sealed class Employee
{
    public string Name { get; set; } = string.Empty;
    public decimal Payment { get; set; }
    public decimal Bonus { get; set; }
    public string Department { get; set; } = string.Empty;
    public bool Active { get; set; } = true;
}

public static class ExcelTemplateTestHelper
{
    // Valid 1x1 transparent PNG (67 bytes)
    public static readonly byte[] MinimalPngBytes = Convert.FromBase64String(
        "iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAQAAAC1HAwCAAAAC0lEQVR42mNkYAAAAAYAAjCB0C8AAAAASUVORK5CYII=");

    public static List<Employee> CreateSampleEmployees() =>
        new()
        {
            new Employee { Name = "Elsa", Payment = 1500m, Bonus = 0.15m, Department = "Engineering", Active = true },
            new Employee { Name = "Oleg", Payment = 2300m, Bonus = 0.25m, Department = "Engineering", Active = true },
            new Employee { Name = "Neil", Payment = 2500m, Bonus = 0.00m, Department = "Sales", Active = true },
            new Employee { Name = "Maria", Payment = 1700m, Bonus = 0.15m, Department = "Sales", Active = false },
            new Employee { Name = "John", Payment = 2800m, Bonus = 0.20m, Department = "HR", Active = true }
        };

    public static MemoryStream CreateXlsxTemplate(Action<IWorkbook, ISheet, IDrawing<IShape>> build)
        => CreateTemplate(new XSSFWorkbook(), "Template", build);

    public static MemoryStream CreateXlsxTemplate(string sheetName, Action<IWorkbook, ISheet, IDrawing<IShape>> build)
        => CreateTemplate(new XSSFWorkbook(), sheetName, build);

    public static MemoryStream CreateXlsTemplate(Action<IWorkbook, ISheet, IDrawing<IShape>> build)
        => CreateTemplate(new HSSFWorkbook(), "Template", build);

    private static MemoryStream CreateTemplate(IWorkbook workbook, string sheetName, Action<IWorkbook, ISheet, IDrawing<IShape>> build)
    {
        ISheet sheet = workbook.CreateSheet(sheetName);
        IDrawing<IShape> drawing = sheet.CreateDrawingPatriarch();
        build(workbook, sheet, drawing);
        var ms = new MemoryStream();
        workbook.Write(ms, leaveOpen: true);
        workbook.Close();
        ms.Position = 0;
        return ms;
    }

    public static ICell SetCell(
        ISheet sheet,
        int rowIdx,
        int colIdx,
        object? value,
        ICellStyle? style = null,
        string? comment = null,
        IDrawing<IShape>? drawing = null)
    {
        IRow row = sheet.GetRow(rowIdx) ?? sheet.CreateRow(rowIdx);
        ICell cell = row.GetCell(colIdx) ?? row.CreateCell(colIdx);

        switch (value)
        {
            case null:
                break;
            case string s:
                cell.SetCellValue(s);
                break;
            case double d:
                cell.SetCellValue(d);
                break;
            case decimal m:
                cell.SetCellValue((double)m);
                break;
            case int i:
                cell.SetCellValue(i);
                break;
            case long l:
                cell.SetCellValue(l);
                break;
            case bool b:
                cell.SetCellValue(b);
                break;
            case DateTime dt:
                cell.SetCellValue(dt);
                break;
            default:
                cell.SetCellValue(value.ToString());
                break;
        }

        if (style != null)
        {
            cell.CellStyle = style;
        }

        if (comment != null && drawing != null)
        {
            AddComment(sheet, drawing, cell, comment);
        }

        return cell;
    }

    public static ICell SetFormula(
        ISheet sheet,
        int rowIdx,
        int colIdx,
        string formula,
        ICellStyle? style = null,
        string? comment = null,
        IDrawing<IShape>? drawing = null)
    {
        IRow row = sheet.GetRow(rowIdx) ?? sheet.CreateRow(rowIdx);
        ICell cell = row.GetCell(colIdx) ?? row.CreateCell(colIdx);
        cell.SetCellFormula(formula);
        if (style != null)
        {
            cell.CellStyle = style;
        }
        if (comment != null && drawing != null)
        {
            AddComment(sheet, drawing, cell, comment);
        }
        return cell;
    }

    public static void AddComment(ISheet sheet, IDrawing<IShape> drawing, ICell cell, string commentText)
    {
        ICreationHelper factory = sheet.Workbook.GetCreationHelper();
        IClientAnchor anchor = factory.CreateClientAnchor();
        anchor.Col1 = cell.ColumnIndex;
        anchor.Col2 = cell.ColumnIndex + 2;
        anchor.Row1 = cell.RowIndex;
        anchor.Row2 = cell.RowIndex + 2;
        IComment comment = drawing.CreateCellComment(anchor);
        comment.String = factory.CreateRichTextString(commentText);
        comment.Author = "Test";
        cell.CellComment = comment;
    }

    public static byte[] FillToBytes(
        Stream templateStream,
        IDictionary<string, object?> data,
        Action<JxlsNpoiTemplateFillerBuilder>? configure = null)
    {
        templateStream.Position = 0;
        var builder = JxlsNpoiTemplateFillerBuilder.NewInstance()
            .WithExceptionThrower()
            .WithTemplate(templateStream);
        configure?.Invoke(builder);

        using var outMs = new MemoryStream();
        builder.BuildAndFill(data, new JxlsOutputStream(() => outMs));
        return outMs.ToArray();
    }

    public static XSSFWorkbook FillXlsx(
        Stream templateStream,
        IDictionary<string, object?> data,
        Action<JxlsNpoiTemplateFillerBuilder>? configure = null)
    {
        byte[] bytes = FillToBytes(templateStream, data, configure);
        return new XSSFWorkbook(new MemoryStream(bytes));
    }

    public static HSSFWorkbook FillXls(
        Stream templateStream,
        IDictionary<string, object?> data,
        Action<JxlsNpoiTemplateFillerBuilder>? configure = null)
    {
        byte[] bytes = FillToBytes(templateStream, data, configure);
        return new HSSFWorkbook(new MemoryStream(bytes));
    }
}
