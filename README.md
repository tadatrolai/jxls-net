# Jxls.Net

[![NuGet](https://img.shields.io/nuget/v/Jxls.Npoi.svg?label=NuGet%20Jxls.Npoi)](https://www.nuget.org/packages/Jxls.Npoi)
[![NuGet Core](https://img.shields.io/nuget/v/Jxls.Core.svg?label=NuGet%20Jxls.Core)](https://www.nuget.org/packages/Jxls.Core)
[![CI](https://github.com/tadatrolai/jxls-net/actions/workflows/ci.yml/badge.svg)](https://github.com/tadatrolai/jxls-net/actions/workflows/ci.yml)
[![License](https://img.shields.io/badge/License-Apache%202.0-blue.svg)](LICENSE)

**Jxls.Net** is a C# / .NET port of [JXLS 3.x](https://github.com/jxlsteam/jxls) for **declarative Excel template-based report generation**. Design your report layout, styles, charts, and formulas directly in Excel (`.xlsx` or `.xls`), annotate cells with `jx:*` comments, and fill them with .NET objects or dictionaries — no brittle cell-by-cell imperative code.

> **AI / LLM Agents:** See [`llms.txt`](llms.txt) for a concise, single-file API and template syntax reference.

---

## Features

- **100% Declarative Excel Templates**: `jx:area`, `jx:each` (`select`, `orderBy`, `groupBy`, `direction="RIGHT"`, `multisheet`), `jx:if` (`ifArea` / `elseArea`), `jx:grid`, `jx:updateCell`, `jx:mergeCells`, `jx:areaColumnMerge`, `jx:autoRowHeight`, `jx:image`.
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

---

## Benchmarks

Measured with **BenchmarkDotNet v0.14.0** (`IterationCount=3, LaunchCount=1, WarmupCount=1`) on **.NET 8.0.15** (X64 RyuJIT AVX2), Intel Core i7-10700 (2.90GHz, 8 cores / 16 threads), Windows 11. Source: [`benchmarks/Jxls.Benchmarks/TemplateFillBenchmarks.cs`](benchmarks/Jxls.Benchmarks/TemplateFillBenchmarks.cs) (3 columns per row via `jx:each` over POCOs).

| Method             | RowCount | Mean        | StdDev    | Ratio | Allocated  | Alloc Ratio |
|------------------- |--------- |------------:|----------:|------:|-----------:|------------:|
| FillStandardXlsx   | 1000     |    537.9 ms |  41.39 ms |  1.00 |   82.81 MB |        1.00 |
| FillStreamingSxssf | 1000     |    574.0 ms |  48.49 ms |  1.07 |   82.68 MB |        1.00 |
| FillStandardXlsx   | 10000    |  4,411.2 ms |  70.58 ms |  1.00 |   815.8 MB |        1.00 |
| FillStreamingSxssf | 10000    |  4,300.9 ms |  55.80 ms |  0.98 |  787.52 MB |        0.97 |
| FillStandardXlsx   | 50000    | 21,942.0 ms | 310.04 ms |  1.00 | 4077.43 MB |        1.00 |
| FillStreamingSxssf | 50000    | 22,866.0 ms | 227.66 ms |  1.04 |  3921.1 MB |        0.96 |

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
