# Jxls.Net Samples

Runnable examples showcasing Excel report generation, pre-flight template validation (`JxlsTemplateValidator`), pure-managed PDF export (`Jxls.Npoi.Pdf`), ASP.NET Core DI (`Jxls.Extensions.DependencyInjection`), and CI/CD CLI tooling (`Jxls.Cli`).

## 1. Console Sample (`Jxls.Sample.Console`)

Demonstrates:
- Creating a JXLS `.xlsx` template with `jx:area` and `jx:each`
- Running `JxlsTemplateValidator.Validate(...)` with dry-run JSON data
- Filling to `.xlsx` via `JxlsNpoiTemplateFillerBuilder`
- Exporting directly to `.pdf` via `BuildAndFillToPdf(...)` (`Jxls.Npoi.Pdf`)

```bash
dotnet run --project samples/Jxls.Sample.Console/Jxls.Sample.Console.csproj
```

Generated files are written to your OS temp directory (`%TEMP%` on Windows, `/tmp` on Linux/macOS):
- `jxls-sample-template.xlsx`
- `jxls-sample-data.json`
- `jxls-sample-output.xlsx`
- `jxls-sample-output.pdf`

## 2. ASP.NET Core Minimal API (`Jxls.Sample.WebApi`)

Demonstrates `AddJxlsNpoi()` + `IJxlsReportService` with both Excel and PDF download endpoints:

```bash
dotnet run --project samples/Jxls.Sample.WebApi/Jxls.Sample.WebApi.csproj
```

Endpoints:
- `GET /reports/employees` — returns `employees-report.xlsx`
- `GET /reports/employees.pdf` — returns `employees-report.pdf` (`application/pdf`)

## 3. CLI Tool (`Jxls.Cli`)

Install globally from NuGet:

```bash
dotnet tool install -g Jxls.Cli
```

Or run directly from source in this repository:

```bash
# Validate a template statically + dry-run with sample JSON (exit 0 = valid, 1 = errors)
dotnet run --project src/Jxls.Cli/Jxls.Cli.csproj -- validate "$TMPDIR/jxls-sample-template.xlsx" --data "$TMPDIR/jxls-sample-data.json"

# Output machine-readable JSON for CI/CD pipelines
dotnet run --project src/Jxls.Cli/Jxls.Cli.csproj -- validate "$TMPDIR/jxls-sample-template.xlsx" --json

# Fill a template from JSON data
dotnet run --project src/Jxls.Cli/Jxls.Cli.csproj -- fill "$TMPDIR/jxls-sample-template.xlsx" --data "$TMPDIR/jxls-sample-data.json" --out "$TMPDIR/jxls-cli-output.xlsx"
```
