# Contributing to Jxls.Net

Thank you for your interest in contributing to **Jxls.Net**!

## Prerequisites
- [.NET 8 SDK](https://dotnet.microsoft.com/download/dotnet/8.0) or newer.

## Getting Started
```bash
git clone https://github.com/tadatrolai/jxls-net.git
cd jxls-net
dotnet restore Jxls.Net.sln
dotnet test Jxls.Net.sln -c Release
```

## Project Structure
- `src/Jxls.Core` — Core template engine, expression evaluator (`DynamicExpresso`), formula processors, commands (`Each`, `If`, `Grid`, `UpdateCell`).
- `src/Jxls.Npoi` — NPOI-based Excel transformer (`.xlsx` / `.xls` / `SXSSF` streaming) and `ImageCommand` / `MergeCellsCommand` / `SimpleExporter`.
- `src/Jxls.Extensions.DependencyInjection` — `IServiceCollection.AddJxlsNpoi()` integration.
- `tests/Jxls.Tests` — Unit and round-trip Excel integration tests.
- `samples/` — Console and ASP.NET Core Minimal API examples.
- `benchmarks/` — `BenchmarkDotNet` performance suite.

## Pull Request Guidelines
1. Fork the repository and create a feature branch from `main`.
2. Add or update unit/integration tests in `tests/Jxls.Tests` for any bug fix or feature.
3. Ensure `dotnet test Jxls.Net.sln -c Release` passes with zero warnings/errors.
4. Keep PRs focused and follow existing C# nullable/coding conventions.

## License
By contributing, you agree that your contributions will be licensed under the **Apache License 2.0**.
