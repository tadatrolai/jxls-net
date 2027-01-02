# Jxls.Net

[![NuGet](https://img.shields.io/nuget/v/Jxls.Npoi.svg?label=NuGet%20Jxls.Npoi)](https://www.nuget.org/packages/Jxls.Npoi)
[![NuGet Core](https://img.shields.io/nuget/v/Jxls.Core.svg?label=NuGet%20Jxls.Core)](https://www.nuget.org/packages/Jxls.Core)
[![CI](https://github.com/tadatrolai/jxls-net/actions/workflows/ci.yml/badge.svg)](https://github.com/tadatrolai/jxls-net/actions/workflows/ci.yml)
[![License](https://img.shields.io/badge/License-Apache%202.0-blue.svg)](LICENSE)

**Jxls.Net** is a C# / .NET port of [JXLS 3.x](https://github.com/jxlsteam/jxls) for **declarative Excel template-based report generation**. Design your report layout, styles, charts, and formulas directly in Excel (`.xlsx` or `.xls`), annotate cells with `jx:*` comments, and fill them with .NET objects or dictionaries — no brittle cell-by-cell imperative code.

> **AI / LLM Agents:** See [`llms.txt`](llms.txt) for a concise, single-file API and template syntax reference.

---

## Features

- **100% Declarative Excel Templates**: `jx:area`, `jx:each` (`select`, `orderBy`, `groupBy`, `groupOutline`, `collapseOutline`, `direction="RIGHT"`, `multisheet`), `jx:if` (`ifArea` / `elseArea`), `jx:grid`, `jx:updateCell`, `jx:mergeCells`, `jx:areaColumnMerge`, `jx:autoRowHeight`, `jx:image`, `jx:pageBreak`, `jx:comment`, `jx:style`, `jx:validation`, `jx:sparkline`, `jx:html`, `jx:chart`, `jx:format`, `jx:checkbox`, `jx:pivot`, `jx:lock`.
- **Enterprise Visual, Calculation, Security & Reporting Suite (v4.1–v6.0)**:
  - **In-Process Formula Engine & Custom UDFs (v5.1)**: `.WithFormulaEvaluation()` + `.WithCustomFunction("TAX_VN", ...)` with modern Excel 365 polyfills (`XLOOKUP`, `IFS`, `TEXTJOIN`, `SWITCH`, `IFNA`, `MAXIFS`, `MINIFS`) and `DataTable`/`DataSet` zero-boilerplate binding (`PutDataTable` / `PutDataSet`).
  - **Declarative Native Charts, PivotTables & Rich Conditional Formatting (v5.2–v6.0)**: `jx:chart` (Column/Bar/Line/Pie/Area/Scatter), `jx:pivot` (`XSSFPivotTable` bound dynamically to expanded `jx:each` ranges), `jx:format` (DataBars, 2/3-Color Scales, IconSets, Top10, Duplicate), `jx:checkbox`, and `.WithSheetView(...)` (tab colors, zoom, visibility, RTL, gridlines).
  - **Zero-Trust Enterprise Security (v5.1–v6.0)**:
    - **OOXML XML-DSig Digital Signatures**: `.WithDigitalSignature(X509Certificate2)` & `WorkbookDigitalSigner.Verify(...)` (RSA-SHA256 / ECDSA-SHA256 with per-part tamper detection).
    - **Formula Injection (CWE-1236) & PII Redaction**: `.WithFormulaInjectionProtection(...)` & `.WithPiiRedaction(...)` (emails, phones, credit cards, national IDs, custom regex).
    - **`.xlsm` Macro Policy & Protection**: `.WithMacroPolicy(MacroPolicy.Preserve | Strip | Reject)`, `.WithWorkbookProtection(...)`, `.WithSheetProtection(...)` + `jx:lock(locked="false")`, and AES `.xlsx` encryption (`.WithTemplatePassword(...)` & `.WithEncryption(...)`).
  - **PDF v3 (`Jxls.Npoi.Pdf`)**: Pure-managed Unicode TrueType (`CIDFontType2` + `/ToUnicode` CMap for Vietnamese/CJK), JPEG/PNG XObjects (`jx:image`, `jx:qr`, `jx:barcode`), **PDF Bookmarks/Outlines** per sheet, **Vector Sparklines** (`<x14:sparklineGroups>`), **PDF Document Metadata** (`/Info`), auto-calc, diagonal watermarks, and print headers/footers.
  - **Multi-Format Export & Workbook Composition**: Export templates directly to **Vector SVG** (`NpoiSvgExporter` / `BuildAndFillToSvg`), **HTML5**, **CSV** (RFC 4180 + UTF-8 BOM), **JSON**, and **Markdown**, plus `JxlsWorkbookComposer` (`Merge`, `SplitBySheet`, `SplitToZip`).
  - **Zero-Buffering Streaming & Reverse Reader**: Stream `IDataReader` / `DbDataReader` and `IAsyncEnumerable<T>` directly into `SXSSF`, plus `Jxls.Npoi.Reader` (`ExcelReader.FromTemplate<T>`) for template-driven import with per-cell validation.
  - **CI/CD Linter & Snapshot Diff (`Jxls.Cli`)**: `jxls validate`, `jxls fill --format xlsx|svg|html|csv|json|md`, and `jxls diff` (Console/JSON/Markdown + numeric tolerance).
- **Automatic Excel Formula Expansion**: `SUM(B3)` automatically rewrites to `SUM(B3:B102)` after dynamic row/column expansion (`StandardFormulaProcessor` & `FastFormulaProcessor`).
- **Full `.xlsx`, `.xls`, and `SXSSF` Streaming Support**: Powered by **NPOI 2.8.1** (Apache-2.0).
- **Sandboxed Expression Engine**: Powered by **DynamicExpresso.Core** (MIT) — supports POCOs, `IDictionary<string, object?>`, `ExpandoObject`, nested properties, arithmetic/ternary, and case-insensitive lookup (existing Java JXLS templates like `${emp.name}` work directly with C# `Employee.Name`).
- **Multi-Target**: `netstandard2.0` + `net8.0` (compatible with .NET Framework 4.8+ and .NET 6/8/9/10).

---

## Installation

```bash
dotnet add package Jxls.Npoi
```

*(Installing `Jxls.Npoi` automatically includes `Jxls.Core`.)*

---

## 10-Line Quickstart

1. In `template.xlsx`:
   - Cell `A1` comment: `jx:area(lastCell="D4")`
   - Cell `A3` comment: `jx:each(items="employees" var="emp" lastCell="D3")`
   - Row 3 cells: `${emp.Name}`, `${emp.Payment}`, `${emp.Bonus}`, `${emp.Payment + emp.Bonus}`
   - Row 4 cells: `Total`, `=SUM(B3)`, `=SUM(C3)`, `=SUM(D3)`
2. Fill the template in C#:

```csharp
using System.Collections.Generic;
using Jxls.Builder;
using Jxls.Transform.Npoi;

var data = new Dictionary<string, object?>
{
    ["employees"] = new[]
    {
        new { Name = "Alice", Payment = 3000m, Bonus = 450m },
        new { Name = "Bob",   Payment = 2500m, Bonus = 250m }
    }
};

JxlsNpoiTemplateFillerBuilder.NewInstance()
    .WithTemplate("template.xlsx")
    .BuildAndFill(data, new JxlsOutputFile("output.xlsx"));
```

### Quick Grid Export (No Template File Needed)

```csharp
using Jxls.Template;

var headers = new List<string> { "Name", "Payment", "Bonus" };
using var output = File.Create("export.xlsx");
SimpleExporter.GridExport(headers, employees, "Name,Payment,Bonus", output);
```

### Direct JSON Data Binding

```csharp
using Jxls.Common;

var data = JsonContextExtensions.ParseJsonObject(jsonString);
// Or attach a JSON array/stream to an existing context:
data.PutJson("items", jsonArrayString);
```

### Template Validation (CI/CD Linter & CLI)

```csharp
using Jxls.Validation.Npoi;

var result = JxlsTemplateValidator.ValidateFile("template.xlsx", new TemplateValidationOptions
{
    SampleJsonData = File.ReadAllText("sample.json")
});
if (!result.IsValid) throw new InvalidOperationException(result.ToString());
```

```bash
dotnet tool install -g Jxls.Cli
jxls validate template.xlsx --data sample.json --json
jxls fill template.xlsx --data sample.json --out report.xlsx
```

### Pure-Managed Excel-to-PDF Export (`Jxls.Npoi.Pdf`)

```csharp
using Jxls.Npoi.Pdf;
using Jxls.Transform.Npoi;

JxlsNpoiTemplateFillerBuilder.NewInstance()
    .WithTemplate("invoice.xlsx")
    .BuildAndFillToPdf(data, "invoice.pdf", new PdfExportOptions
    {
        PageSize = PdfPageSize.A4,
        FitColumnsToPageWidth = true
    });
```

*(Formula recalculation before saving is enabled by default via `WithRecalculateFormulasBeforeSaving(true)`.)*

---

## Supported Template Commands

| Command | Purpose | Example |
| :--- | :--- | :--- |
| `jx:area` | Defines root template area | `jx:area(lastCell="D4")` |
| `jx:each` | Iterates collections (rows, columns, multi-sheet, grouping, sorting, filtering) | `jx:each(items="emps" var="e" lastCell="D3" select="e.Active" orderBy="e.Name ASC")` |
| `jx:if` | Conditional rendering with optional `else` area | `jx:if(condition="e.Payment >= 2000" lastCell="C3" areas=["A3:C3","A4:C4"])` |
| `jx:grid` | Dynamic headers + rows grid | `jx:grid(headers="headers" data="rows" props="Name,Payment" lastCell="A2")` |
| `jx:mergeCells` | Dynamic cell merging | `jx:mergeCells(lastCell="C2" cols="3")` |
| `jx:image` | Embeds PNG/JPEG/EMF/WMF images from `byte[]` | `jx:image(src="logo" imageType="PNG" lastCell="B4")` |
| `jx:autoRowHeight` | Auto-adjusts row height | `jx:autoRowHeight(lastCell="D3")` |
| `jx:updateCell` | Custom cell transformation hook (`ICellDataUpdater`) | `jx:updateCell(updater="myUpdater" lastCell="B3")` |
| `jx:pageBreak` | Dynamic horizontal/vertical print page breaks (optional `condition`) | `jx:pageBreak(type="row" condition="it.BreakAfter" lastCell="C3")` |
| `jx:chart` | Native OOXML Excel charts bound dynamically to `jx:each` ranges | `jx:chart(type="column" categories="A2:A2" series="B2:B2" title="Revenue" lastCell="F2")` |
| `jx:format` | Rich conditional formatting (DataBars, ColorScales, IconSets, Top10, Duplicate) | `jx:format(type="dataBar" color="#4472C4" lastCell="C2")` |
| `jx:checkbox` | Styled checkboxes (`☑`/`☐`) or native Excel boolean cells | `jx:checkbox(value="${item.Done}" checkedColor="#16A34A" lastCell="D2")` |
| `jx:pivot` | Native `XSSFPivotTable` bound dynamically to expanded `jx:each` ranges | `jx:pivot(sourceRange="Data!A1:D2" rows="Region" columns="Quarter" values="Amount:sum" lastCell="A3")` |
| `jx:lock` | Cell-level `IsLocked`/`IsHidden` override under `.WithSheetProtection(...)` | `jx:lock(locked="false" hidden="true" lastCell="B2")` |
| `jx:qr` *(optional `Jxls.Npoi.Barcodes`)* | Cross-platform PNG QR code rendering via `QRCoder` | `jx:qr(value="invoice.QrPayload" pixelsPerModule="10" ecc="M" lastCell="B4")` |
| `jx:barcode` *(optional `Jxls.Npoi.Barcodes`)* | Pure-managed 1D barcode PNG (`Code128`, `Code39`) | `jx:barcode(value="item.Sku" format="Code128" height="60" lastCell="C3")` |

---

## Benchmarks

Measured with **BenchmarkDotNet v0.14.0** (`IterationCount=3, LaunchCount=1, WarmupCount=1`) on **.NET 8.0.15** (X64 RyuJIT AVX2), Intel Core i7-10700 (2.90GHz, 8 cores / 16 threads), Windows 11. Source: [`benchmarks/Jxls.Benchmarks/TemplateFillBenchmarks.cs`](benchmarks/Jxls.Benchmarks/TemplateFillBenchmarks.cs) (3 columns per row via `jx:each` over POCOs).

| Method             | RowCount | Mean        | StdDev     | Allocated | Alloc Ratio | vs. v3.1.0 |
|------------------- |--------- |------------:|-----------:|----------:|------------:|-----------:|
| FillStandardXlsx   | 1000     |    86.74 ms |  20.166 ms |  15.41 MB |        1.00 | **6.2x faster, -81% RAM** |
| FillStreamingSxssf | 1000     |    61.15 ms |   2.837 ms |  15.08 MB |        0.98 | **9.4x faster, -82% RAM** |
| FillStandardXlsx   | 10000    |   546.62 ms | 127.030 ms | 141.62 MB |        1.00 | **8.1x faster, -83% RAM** |
| FillStreamingSxssf | 10000    |   306.53 ms | 109.989 ms | 113.16 MB |        0.80 | **14.0x faster, -86% RAM** |
| FillStandardXlsx   | 50000    | 1,148.42 ms | 107.335 ms | 705.73 MB |        1.00 | **19.1x faster, -83% RAM** |
| FillStreamingSxssf | 50000    |   768.76 ms | 148.897 ms | 548.63 MB |        0.78 | **29.7x faster, -86% RAM** |

> **Reproduce locally:**
> ```bash
> cd benchmarks/Jxls.Benchmarks
> dotnet run -c Release -- --filter *TemplateFillBenchmarks* --job short
> ```

---

## Documentation

- **Docs Site:** [tadatrolai.github.io/jxls-net](https://tadatrolai.github.io/jxls-net/)
- **AI / LLM Reference:** [`llms.txt`](llms.txt)
- **Changelog:** [`CHANGELOG.md`](CHANGELOG.md)

---

## Building & Testing

```bash
dotnet build Jxls.Net.sln --configuration Release
dotnet test Jxls.Net.sln --configuration Release
```

---

## Attribution & License

**Jxls.Net** is a C# / .NET port derived from [jxlsteam/jxls](https://github.com/jxlsteam/jxls).
Licensed under the **Apache License, Version 2.0**. See [LICENSE](LICENSE) and [NOTICE](NOTICE) for details.
