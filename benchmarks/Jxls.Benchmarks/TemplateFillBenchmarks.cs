using System.Collections.Generic;
using System.IO;
using BenchmarkDotNet.Attributes;
using BenchmarkDotNet.Running;
using Jxls.Builder;
using Jxls.Transform.Npoi;
using NPOI.XSSF.UserModel;

BenchmarkSwitcher.FromAssembly(typeof(TemplateFillBenchmarks).Assembly).Run(args);

[MemoryDiagnoser]
public class TemplateFillBenchmarks
{
    public sealed record RowItem(int Id, string Name, decimal Amount);

    private byte[] _templateBytes = null!;
    private List<RowItem> _rows = null!;

    [Params(1_000, 10_000, 50_000)]
    public int RowCount { get; set; }

    [GlobalSetup]
    public void Setup()
    {
        _rows = new List<RowItem>(RowCount);
        for (var i = 0; i < RowCount; i++)
        {
            _rows.Add(new RowItem(i + 1, $"User-{i + 1}", (i + 1) * 12.5m));
        }

        using var ms = new MemoryStream();
        using var wb = new XSSFWorkbook();
        var sheet = wb.CreateSheet("Data");
        var drawing = sheet.CreateDrawingPatriarch();
        var factory = wb.GetCreationHelper();

        var h0 = sheet.CreateRow(0).CreateCell(0);
        h0.SetCellValue("Id");
        var anchor1 = factory.CreateClientAnchor();
        anchor1.Col1 = 0; anchor1.Row1 = 0; anchor1.Col2 = 2; anchor1.Row2 = 1;
        var c1 = drawing.CreateCellComment(anchor1);
        c1.String = factory.CreateRichTextString("jx:area(lastCell=\"C2\")");
        h0.CellComment = c1;
        sheet.GetRow(0).CreateCell(1).SetCellValue("Name");
        sheet.GetRow(0).CreateCell(2).SetCellValue("Amount");

        var r1 = sheet.CreateRow(1);
        var d0 = r1.CreateCell(0);
        d0.SetCellValue("${r.Id}");
        var anchor2 = factory.CreateClientAnchor();
        anchor2.Col1 = 0; anchor2.Row1 = 1; anchor2.Col2 = 2; anchor2.Row2 = 2;
        var c2 = drawing.CreateCellComment(anchor2);
        c2.String = factory.CreateRichTextString("jx:each(items=\"rows\" var=\"r\" lastCell=\"C2\")");
        d0.CellComment = c2;
        r1.CreateCell(1).SetCellValue("${r.Name}");
        r1.CreateCell(2).SetCellValue("${r.Amount}");

        wb.Write(ms, leaveOpen: true);
        _templateBytes = ms.ToArray();
    }

    [Benchmark(Baseline = true)]
    public void FillStandardXlsx()
    {
        using var template = new MemoryStream(_templateBytes);
        using var output = new MemoryStream();
        JxlsNpoiTemplateFillerBuilder.NewInstance()
            .WithTemplate(template)
            .Build()
            .Fill(new Dictionary<string, object?> { ["rows"] = _rows }, new JxlsOutputStream(output));
    }

    [Benchmark]
    public void FillStreamingSxssf()
    {
        using var template = new MemoryStream(_templateBytes);
        using var output = new MemoryStream();
        JxlsNpoiTemplateFillerBuilder.NewInstance()
            .WithTemplate(template)
            .WithStreaming(JxlsStreaming.StreamingOn)
            .Build()
            .Fill(new Dictionary<string, object?> { ["rows"] = _rows }, new JxlsOutputStream(output));
    }
}
