# Jxls.Net

**Jxls.Net** is a C# / .NET port of [JXLS 3.x](https://github.com/jxlsteam/jxls) for declarative Excel template-based report generation.

Instead of imperatively building rows, cells, styles, and formulas in code, you design your Excel `.xlsx` / `.xls` template visually in Microsoft Excel or LibreOffice Calc, annotate it with `jx:` cell comments (`jx:area`, `jx:each`, `jx:if`, `jx:grid`, `jx:updateCell`), and fill it with your .NET data models.

## Packages

- **`Jxls.Core`** — Core template engine, area/cell model, command system, formula processors, and sandboxed expression evaluator (`DynamicExpresso.Core`). Targets `netstandard2.0` and `net8.0`.
- **`Jxls.Npoi`** — NPOI-based Excel transformer, comment area builder, `JxlsNpoiTemplateFillerBuilder`, and `SimpleExporter`.

## Installation

```bash
dotnet add package Jxls.Npoi
```

## Quick Start

### 1. Declarative Template Filling (`JxlsNpoiTemplateFillerBuilder`)

In your Excel template, add a comment on cell `A1`:
```
jx:area(lastCell="C4")
```
And on row 4 (cell `A4`):
```
jx:each(items="employees", var="emp", lastCell="C4")
```
With cells `${emp.Name}`, `${emp.BirthDate}`, `${emp.Payment}`.

Then in C#:

```csharp
using System.Collections.Generic;
using Jxls.Npoi.Builder;

var data = new Dictionary<string, object?>
{
    ["employees"] = employees
};

JxlsNpoiTemplateFillerBuilder.NewInstance()
    .WithTemplate("employees_template.xlsx")
    .Build()
    .Fill(data, new JxlsOutputFile("employees_output.xlsx"));
```

### 2. Conditional Formatting / Sections (`jx:if`)

```
jx:if(condition="emp.Payment > 2000", lastCell="C4", areas=["A4:C4", "A5:C5"])
```

### 3. Dynamic Grids (`jx:grid`)

```
jx:grid(lastCell="A2", headers="headers", data="rows", areas=["A1:A1", "A2:A2"])
```

### 4. Simple Export without a Template (`SimpleExporter`)

```csharp
using Jxls.Npoi.Simple;

var headers = new[] { "Name", "Department", "Salary" };
new SimpleExporter().GridExport(headers, employees, "Name, Department, Salary", outputStream);
```

## Attribution & License

Jxls.Net is a C# / .NET port derived from [jxlsteam/jxls](https://github.com/jxlsteam/jxls).
Licensed under the **Apache License, Version 2.0**. See [LICENSE](LICENSE) and [NOTICE](NOTICE) for details.
