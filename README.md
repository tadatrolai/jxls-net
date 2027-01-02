# Jxls.Net

[![NuGet](https://img.shields.io/nuget/v/Jxls.Npoi.svg?label=NuGet%20Jxls.Npoi)](https://www.nuget.org/packages/Jxls.Npoi)
[![NuGet Core](https://img.shields.io/nuget/v/Jxls.Core.svg?label=NuGet%20Jxls.Core)](https://www.nuget.org/packages/Jxls.Core)
[![CI](https://github.com/tadatrolai/jxls-net/actions/workflows/ci.yml/badge.svg)](https://github.com/tadatrolai/jxls-net/actions/workflows/ci.yml)
[![License](https://img.shields.io/badge/License-Apache%202.0-blue.svg)](LICENSE)

**Jxls.Net** is a C# / .NET port of [JXLS 3.x](https://github.com/jxlsteam/jxls) for **declarative Excel template-based report generation**. Design your report layout, styles, charts, and formulas directly in Excel (`.xlsx` or `.xls`), annotate cells with `jx:*` comments, and fill them with .NET objects or dictionaries — no brittle cell-by-cell imperative code.

> **AI / LLM Agents:** See [`llms.txt`](llms.txt) for a concise, single-file API and template syntax reference.

---

## Features

- **100% Declarative Excel Templates**: `jx:area`, `jx:each` (`select`, `orderBy`, `groupBy`, `groupOutline`, `collapseOutline`, `direction="RIGHT"`, `multisheet`), `jx:if` (`ifArea` / `elseArea`), `jx:grid`, `jx:updateCell`, `jx:mergeCells`, `jx:areaColumnMerge`, `jx:autoRowHeight`, `jx:image`, `jx:pageBreak`, `jx:comment`, `jx:threadComment`, `jx:style`, `jx:validation`, `jx:sparkline`, `jx:html`, `jx:chart`, `jx:format`, `jx:checkbox`, `jx:pivot`, `jx:lock`, `jx:hyperlink`, `jx:shape`, `jx:subtotal`, `jx:table`, `jx:slicer`, `jx:formControl`.
- **Enterprise Visual, Calculation, Compliance, AI/Data & Rendering Suite (v4.1–v8.0, 100% Pure-Managed)**:
  - **Excel 365 Dynamic Arrays, `LAMBDA`, Financial/Stat, Structured Refs & Solvers (v5.1–v7.1)**:
    - `.WithFormulaEvaluation()` + `.WithCustomFunction("TAX_VN", ...)` with modern polyfills (`XLOOKUP`, `XMATCH`, `IFS`, `TEXTJOIN`, `SWITCH`, `IFNA`, `MAXIFS`, `MINIFS`), **Excel 365 Dynamic Arrays** (`UNIQUE`, `SORT`, `FILTER`, `SEQUENCE`, `TEXTSPLIT`, `VSTACK`, `HSTACK`, `LET` with 2D spill & `#SPILL!` detection), **Functional `LAMBDA` Engine** (`LAMBDA`, `MAP`, `REDUCE`, `SCAN`, `BYROW`, `BYCOL`, `MAKEARRAY`), **Regex** (`REGEXMATCH`, `REGEXEXTRACT`, `REGEXREPLACE`), **Financial/Stat** (`XIRR`, `XNPV`, `IRR`, `MIRR`, `PMT`, `IPMT`, `PPMT`, `RATE`, `NPER`, `FORECAST.LINEAR`, `PERCENTILE.INC`, `STDEV.S`, `CORREL`), and **Excel Table Structured References** (`SalesTable[Amount]`, `[@Qty]*[@Price]`).
    - `JxlsFormulaAuditor.Audit(IWorkbook)` (Precedents/Dependents graph, 3-color DFS Circular Reference detector, formula error scanner), `JxlsGoalSeek.Solve(...)` (hybrid Secant + Brent solver), and `JxlsWhatIfSolver` (1D & 2D sensitivity data tables).
  - **Declarative Tables, Slicers, Charts v2, PivotTables, Shapes, Form Controls & Themes (v5.2–v8.0)**:
    - `jx:table` (native OOXML `XSSFTable` / `ListObject` + AutoFilter + Total Row `SUBTOTAL`), `jx:slicer` (native OOXML Table Slicers), `jx:formControl` (`dropdown|checkbox|radio|spin|scroll|textbox|button` -> `/xl/ctrlProps/` + AcroForm PDF), `jx:chart` v2 (Column, Bar, Line, Pie, Area, Scatter, **Combo Dual-Axis**, **Doughnut**, **Radar**, Stacking, Data Labels & Trendlines), `jx:pivot` (`XSSFPivotTable`), `jx:shape`, `jx:subtotal`, `jx:format` (DataBars, ColorScales, IconSets, Top10, Duplicate), `jx:checkbox`, `jx:hyperlink` + `.WithTableOfContents(...)`, `jx:threadComment`, `.WithTheme(...)`, and `.WithSheetView(...)`.
  - **Zero-Trust Enterprise Security, Optimizer & 3-Way Merge (v5.1–v8.0)**:
    - **OOXML XML-DSig Digital Signatures**: `.WithDigitalSignature(X509Certificate2)` & `WorkbookDigitalSigner.Verify(...)` (RSA-SHA256 / ECDSA-SHA256).
    - **Workbook Optimizer & 3-Way Merge (v7.2)**: `.WithOptimization(...)` / `JxlsWorkbookOptimizer` (phantom row/cell trimming, `sharedStrings.xml` deduplication, unused style pruning, `calcChain` strip, max ZIP compression) and `JxlsWorkbookMerger` (3-way cell/formula merge with `MarkConflict`/`Ours`/`Theirs` + `_MergeAudit` sheet).
    - **GDPR Privacy Scrubber, Sensitivity Labels & Anti-Injection**: `.WithPrivacyScrubber(...)`, `.WithSensitivityLabel(...)` (Microsoft Purview `MSIP_Label_*`), `.WithFormulaInjectionProtection(...)` (CWE-1236), `.WithPiiRedaction(...)`, `.WithMacroPolicy(Preserve|Strip|Reject)`, `.WithWorkbookProtection(...)`, `.WithSheetProtection(...)` + `jx:lock(locked="false")`, and AES `.xlsx` encryption.
  - **PDF v5 & Pure-Managed PNG Rasterizer (`Jxls.Npoi.Pdf`)**:
    - **PAdES Digital Signatures** (`PdfDigitalSigner`, pure-managed DER ASN.1 CMS/PKCS#7 RSA-SHA256 / ECDSA-SHA256, `/SigFlags 3`), **PDF 2.0 AES-256 Encryption** (`PdfEncryptionAlgorithm.Aes256`, `V=5, R=6`, plus RC4-128), **PDF/UA-1 Accessibility Tagging** (`EnablePdfUa = true`, ISO 14289-1 `/StructTreeRoot`, `Table/TR/TH/TD`, `Figure /Alt`, `pdfuaid:part=1`), **PDF/A-2b** archival compliance, **Fit-to-M×N Page Scaling & Horizontal Tiling** (`FitToWidth`/`FitToHeight` + `RepeatingColumns`), **Fillable AcroForm PDF** (`EnableAcroForm = true`), **Vector Charts v2, Shapes & DataBars**, Clickable Hyperlinks, Bookmarks, Vector Sparklines, and Unicode TrueType (`CIDFontType2` + `/ToUnicode` CMap).
    - **Pure-Managed Spreadsheet-to-PNG (`NpoiPngRasterizer` / `.BuildAndFillToPng(...)`)**: zero native dependencies (no SkiaSharp, no `libgdiplus`) across Windows, Linux, macOS, and Docker.
  - **2D & Retail Barcodes v2 (`Jxls.Npoi.Barcodes`)**: Pure-managed **QR Code**, **DataMatrix (ECC200)**, **PDF417**, **Code128**, **Code39**, **EAN-13**, **UPC-A**, and **GS1-128**.
  - **AI/LLM RAG, Reverse Engineering, Multi-Format Export & SAX Streaming Reader (v4.2–v7.2)**:
    - **Excel-to-JXLS Reverse Engineer (`JxlsTemplateReverseEngineer`)**: converts an existing sample `.xlsx` into a ready-to-use JXLS template + C# POCO model + sample JSON.
    - **AI/LLM & Data Pipelines**: **RAG Chunk Exporter** (`NpoiRagChunkExporter` / `.BuildAndFillToRagChunks(...)` with token-bounded Markdown + repeated headers), **NDJSON Exporter** (`NpoiNdjsonExporter` / `.BuildAndFillToNdjson(...)`), and **Type-Inferred CSV/TSV Importer** (`CsvTypeInferredImporter` in `Jxls.Npoi.Reader`).
    - Export directly to **Vector SVG** (with Charts v2), **Interactive HTML5 Viewer** (`HtmlExportOptions.Interactive = true` — zero-CDN tabs, search, sort, Print & CSV export), **OpenDocument (`.ods`, ODF 1.2)**, **CSV**, **JSON**, and **Markdown**.
    - **Forward-Only SAX Reader (`JxlsStreamingReader`)** in `Jxls.Npoi.Reader` (`O(1)` row memory, `Read<T>` / `ReadAsync<T>`) + template-driven `ExcelReader.FromTemplate<T>`, `JxlsBatchProcessor`, `JxlsWorkbookComposer`, and `IDataReader`/`IAsyncEnumerable<T>`/`DataTable`/`DataSet` binding.
  - **Enterprise CLI (`Jxls.Cli`)**: `jxls validate`, `jxls fill --format xlsx|svg|html|csv|json|md|ods [--interactive]`, `jxls render` (pure-managed PNG), `jxls optimize`, `jxls merge`, `jxls reverse`, `jxls diff`, `jxls scaffold`, `jxls audit`, `jxls scrub`, and `jxls batch`.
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

### Pure-Managed Excel-to-PDF & PNG Export (`Jxls.Npoi.Pdf`)

```csharp
using Jxls.Npoi.Pdf;
using Jxls.Transform.Npoi;

JxlsNpoiTemplateFillerBuilder.NewInstance()
    .WithTemplate("invoice.xlsx")
    .BuildAndFillToPdf(data, "invoice.pdf", new PdfExportOptions
    {
        PageSize = PdfPageSize.A4,
        FitToWidth = 1,
        EnablePdfUa = true,
        EnableAcroForm = true,
        SigningCertificate = x509Cert, // Pure-managed PAdES PKCS#7 signature
        EncryptionAlgorithm = PdfEncryptionAlgorithm.Aes256
    });

// Pure-managed RGBA PNG sheet thumbnail / preview (zero SkiaSharp / libgdiplus)
JxlsNpoiTemplateFillerBuilder.NewInstance()
    .WithTemplate("invoice.xlsx")
    .BuildAndFillToPng(data, "invoice.png");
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
| `jx:hyperlink` | Dynamic external URL, email, or internal sheet hyperlink | `jx:hyperlink(url="${item.Url}" label="${item.Name}" lastCell="B2")` |
| `jx:shape` | Native DrawingML shapes, callouts & KPI cards | `jx:shape(type="roundRect" text="KPI: ${kpi}" fill="#1E3A8A" textColor="#FFFFFF" lastCell="D4")` |
| `jx:subtotal` | Native Excel `SUBTOTAL(9/109, ...)` + collapsible row outline groups | `jx:subtotal(function="SUM" range="B2:B2" label="Subtotal" groupOutline="true" lastCell="C3")` |
| `jx:threadComment` | Excel 365 threaded comments with replies and resolved status | `jx:threadComment(author="Alice" text="Verify ${amt}" replies="Bob: Approved" resolved="true" lastCell="B2")` |
| `jx:table` | Native OOXML Excel Table (`ListObject`) with AutoFilter & Total Row | `jx:table(tableName="SalesTable" style="TableStyleMedium9" showTotalRow="true" totals="Amount:SUM" lastCell="D2")` |
| `jx:slicer` | Native OOXML Table Slicer linked to an Excel Table column | `jx:slicer(table="SalesTable" column="Region" caption="Region" columns="2" lastCell="F1")` |
| `jx:formControl` | Interactive Excel form control (`/xl/ctrlProps/`) & PDF AcroForm widget | `jx:formControl(type="dropdown" items="${statuses}" value="${item.Status}" name="status" lastCell="C2")` |
| `jx:qr` *(optional `Jxls.Npoi.Barcodes`)* | Cross-platform PNG QR code rendering via `QRCoder` | `jx:qr(value="invoice.QrPayload" pixelsPerModule="10" ecc="M" lastCell="B4")` |
| `jx:barcode` *(optional `Jxls.Npoi.Barcodes`)* | Pure-managed 1D/2D barcodes (`Code128`, `Code39`, `EAN13`, `UPCA`, `GS1128`, `DataMatrix`, `PDF417`) | `jx:barcode(value="item.Sku" format="DataMatrix" height="60" lastCell="C3")` |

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
