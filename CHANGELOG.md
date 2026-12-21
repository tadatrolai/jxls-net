# Changelog

All notable changes to **Jxls.Net** will be documented in this file.

The format is based on [Keep a Changelog](https://keepachangelog.com/en/1.1.0/),
and this project adheres to [Semantic Versioning](https://semver.org/spec/v2.0.0.html).

## [3.1.0] - 2026-12-21

### Added
- `Jxls.Extensions.DependencyInjection` package (`AddJxlsNpoi()`, `IJxlsReportService`).
- Async API and `DataTable` support.
- `samples/Jxls.Sample.Console` and `samples/Jxls.Sample.WebApi` runnable samples.
- `benchmarks/Jxls.Benchmarks` (`BenchmarkDotNet`) suite.
- `CONTRIBUTING.md` and GitHub Issue Templates (Bug Report / Feature Request).
- Automated GitHub Release creation in `.github/workflows/publish.yml`.

### Fixed
- **Preserve Freeze Pane** state (`CreateFreezePane`) when cloning/creating sheets during `jx:each` (`jxlsteam/jxls#420`).
- **Preserve `cellStyle`** on target area cells when rendering `jx:image` (`jxlsteam/jxls#317`).
- **Adjust Pivot Table source range** (`worksheetSource.@ref`) when rows expand inside a Pivot Table cache source (`jxlsteam/jxls#419`).

## [3.0.1] - 2026-12-05

### Added
- `llms.txt` and AI-first `README.md` documentation.
- XML documentation generation (`<GenerateDocumentationFile>true</GenerateDocumentationFile>`) and expanded NuGet `PackageTags`.

## [3.0.0] - 2026-12-04

### Added
- Initial C#/.NET port of `jxlsteam/jxls` 3.x (`Jxls.Core` and `Jxls.Npoi`).
- Full command support: `jx:area`, `jx:each` (`select`, `orderBy`, `groupBy`, `direction="RIGHT"`, `multisheet`), `jx:if`, `jx:grid`, `jx:image`, `jx:mergeCells`, `jx:autoRowHeight`, `jx:updateCell`, `SimpleExporter`.
- Automatic Excel formula expansion, `.xlsx`/`.xls` support, and `SXSSF` streaming.
- Sandboxed expression evaluation via `DynamicExpresso.Core`.
- Multi-targeting `netstandard2.0` and `net8.0`.
