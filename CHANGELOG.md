# Changelog

All notable changes to **Jxls.Net** will be documented in this file.

The format is based on [Keep a Changelog](https://keepachangelog.com/en/1.1.0/),
and this project adheres to [Semantic Versioning](https://semver.org/spec/v2.0.0.html).

## [8.1.0] - 2027-01-02

### Added
- **Zero-DOM Forward-Only `.xlsx` Streaming Writer (`JxlsStreamingWriter`, `StreamingWriteOptions`, `StreamingFormula`)**:
  - Streams OOXML worksheets directly into `ZipArchive` via `XmlWriter` using `inlineStr` cells with `O(1)` memory for 1M+ rows (eliminating DOM/SharedStrings overhead).
  - Supports `WriteSheet<T>(IEnumerable<T>)`, `WriteSheet(IDataReader)`, `WriteSheetAsync<T>(IAsyncEnumerable<T>)` on .NET 8+, AutoFilter, frozen header rows, typed styles (Integer, Decimal, Date, DateTime, Header), formula cells, and CWE-1236 formula injection neutralization.
- **Pure-Managed TrueType Font Subsetting (`TrueTypeFontSubsetter`, `PdfExportOptions.EnableFontSubsetting`)**:
  - GID-preserving sparse TrueType (`glyf`/`loca`) subsetter in 100% managed C# that retains only used glyphs plus transitively referenced composite glyph components (preserving Vietnamese diacritics) and strips non-essential layout/bitmap tables, shrinking embedded Unicode PDFs by 70%–92% (enabled by default, with automatic fallback for CFF/OTF).
- **Pure-Managed Auto-Fit Column Width & Row Height Engine (`PureManagedAutoFitEngine`, `AutoFitOptions`, `.WithAutoFitColumns()`)**:
  - Cross-platform column width and wrapped/multi-line row height calculation in pure C# (Latin, Vietnamese diacritics, CJK full-width, bold, font scaling) — solves Linux/Docker `AutoSizeColumn` failures without `libgdiplus` or SkiaSharp.
- **Smart Sub-Templates (`jx:include`, `IncludeCommand`, `SubTemplateResolver`, `.WithSubTemplateResolver()`)**:
  - Composes reusable `.xlsx` partial templates (headers, footers, legal blocks, sub-reports) into master templates, preserving styles, merged regions, row heights, column widths, and evaluating `${expr}`, with recursion depth guard (`MaxIncludeDepth = 8`) and CWE-22 path-traversal protection.
- **Declarative Schema Validator & Annotated Error `.xlsx` (`ExcelSchemaContract`, `JxlsSchemaValidator`)**:
  - Fluent schema contract (`Required`, `Unique`, `Integer`/`Decimal`/`Boolean`/`Date`, `Range`, `Length`, `Regex`, `AllowedValues`, cross-sheet `ForeignKey`, `Custom`) in `Jxls.Npoi.Reader` returning cell-level `SchemaValidationReport` and exporting annotated `.xlsx` workbooks with red-highlighted invalid cells and explanatory Excel comments.

## [8.0.0] - 2027-01-02

### Added
- **PDF v5 Enterprise Security & Print (`Jxls.Npoi.Pdf`)**:
  - **PAdES / PKCS#7 Detached Digital Signatures (`PdfDigitalSigner`)**: 100% pure-managed DER ASN.1 CMS `SignedData` signing (`RSA-SHA256` / `ECDSA-SHA256`) embedding `/Type /Sig`, `/Filter /Adobe.PPKLite`, `/SubFilter /adbe.pkcs7.detached`, exact `/ByteRange`, `/Contents`, `/Reason`, `/Location`, `/ContactInfo`, and `/SigFlags 3` via `PdfExportOptions.SigningCertificate`.
  - **PDF 2.0 AES-256 Encryption (`PdfEncryptionAlgorithm.Aes256`)**: ISO 32000-2 Standard Security Handler (`V=5`, `R=6`, Algorithm 2.B SHA-256/384/512 + AES-256-CBC, `/CFM /AESV3`, `/O`, `/U`, `/OE`, `/UE`, `/Perms`), preserving RC4-128 backward compatibility.
  - **Fit-to-M×N Page Scaling & Horizontal Tiling**: `PdfExportOptions.FitToWidth` and `FitToHeight` with uniform scaling, multi-column band tiling, and `sheet.RepeatingColumns` support.
  - **Vector Shapes & Conditional Formatting DataBars**: Renders DrawingML `XSSFSimpleShape` (`jx:shape`) and `IDataBarFormatting` (`jx:format`) natively as PDF vectors (`IncludeShapes`, `IncludeDataBars`).
- **PDF/UA-1 Accessibility Tagging (`PdfUaTagWriter`, `PdfExportOptions.EnablePdfUa`)**:
  - Emits ISO 14289-1 `/MarkInfo << /Marked true >>`, `/Lang`, `/ViewerPreferences << /DisplayDocTitle true >>`, `/StructTreeRoot` (`Document -> Table -> TR -> TH/TD`, `Figure` with `/Alt`), marked content sequences (`BDC`/`EMC`), and `pdfuaid:part=1` XMP metadata.
- **Pure-Managed Spreadsheet-to-PNG Rasterizer (`NpoiPngRasterizer`, `PureManagedPngEncoder`, `BitmapFont5x7`, `.BuildAndFillToPng()`, `jxls render`)**:
  - Zero-native-dependency RGBA PNG rasterizer (no SkiaSharp, no `System.Drawing`, no `libgdiplus`) rendering worksheet cells, fills, borders, gridlines, merged regions, aligned text, and DataBars across Windows, Linux, macOS, and Docker.
  - Integrated into `JxlsPdfBuilderExtensions.BuildAndFillToPng(...)` and `jxls render <in.xlsx> --out <out.png> [--sheet Name] [--scale 1.0]`.
- **Interactive Form Controls (`jx:formControl`) & Fillable AcroForm PDF (`FormControlCommand`, `FormControlPreWriteAction`, `PdfAcroFormWriter`)**:
  - `jx:formControl(type="dropdown|checkbox|radio|spin|scroll|textbox|button" ...)` emits native OOXML `/xl/ctrlProps/ctrlPropN.xml` control properties + Excel list validations, registered in `JxlsNpoiTemplateFillerBuilder` and `JxlsTemplateValidator`.
  - `PdfExportOptions.EnableAcroForm = true` generates interactive PDF `/AcroForm` widget annotations (`/FT /Ch`, `/FT /Btn`, `/FT /Tx` with `/Opt`, `/NeedAppearances true`).

## [7.2.0] - 2027-01-02

### Added
- **Workbook Optimizer & File-Size Reducer (`JxlsWorkbookOptimizer`, `WorkbookOptimizationOptions`, `WorkbookOptimizationReport`, `.WithOptimization()`, `jxls optimize`)**:
  - Pure-managed OOXML optimizer that trims phantom empty/formatted rows and trailing blank cells (protecting merged regions & Excel Tables), deduplicates plain-text `xl/sharedStrings.xml` entries with worksheet remapping, prunes unreferenced `<cellXfs>` styles in `xl/styles.xml`, strips `xl/calcChain.xml` + package rels/overrides, and recompresses ZIP entries at maximum compression (`SmallestSize` on .NET 8+, `Optimal` on `netstandard2.0`).
  - Integrated into `JxlsNpoiTemplateFillerBuilder.WithOptimization(...)` and `jxls optimize <in.xlsx> --out <out.xlsx> [--json]`.
- **3-Way Workbook Merge & Revision Audit Trail (`JxlsWorkbookMerger`, `WorkbookMergeOptions`, `WorkbookMergeReport`, `jxls merge`)**:
  - Performs 3-way cell & formula merges (`base`, `ours`, `theirs`) across all sheets, auto-merging non-conflicting edits and newly added sheets.
  - Supports `MarkConflict` (orange highlight + cell comment showing Base/Ours/Theirs), `Ours`, and `Theirs` conflict strategies, optional `_MergeAudit` worksheet, Markdown & JSON reports, and `jxls merge` CLI command.
- **Excel-to-JXLS Template Reverse Engineer & C# Model Scaffolder (`JxlsTemplateReverseEngineer`, `ReverseEngineerOptions`, `ReverseEngineerResult`, `jxls reverse`)**:
  - Analyzes an existing sample `.xlsx` report to detect header rows, repeating data rows, row formulas, and `SUM`/`SUBTOTAL` total rows; emits a ready-to-use JXLS template (`jx:area`, `jx:each`, `${item.*}`, collapsed total range formulas, preserved styles), matching C# POCO model code, and extracted sample JSON payload.
  - Integrated into `jxls reverse <sample.xlsx> --out <template.xlsx> [--model <Model.cs>] [--json-out <sample.json>]`.
- **AI/LLM RAG Chunk Exporter, NDJSON Exporter & Type-Inferred CSV/TSV Importer (`NpoiRagChunkExporter`, `NpoiNdjsonExporter`, `CsvTypeInferredImporter`)**:
  - `NpoiRagChunkExporter` & `.BuildAndFillToRagChunks(...)` split worksheets into token-bounded Markdown chunks while repeating sheet context and table headers in every chunk and attaching formula & chart summaries.
  - `NpoiNdjsonExporter` & `.BuildAndFillToNdjson(...)` emit typed line-delimited JSON (`.jsonl`) for BigQuery, DuckDB, Snowflake, Spark, and LLM pipelines.
  - `CsvTypeInferredImporter` (in `Jxls.Npoi.Reader`) provides RFC-4180 CSV/TSV parsing with delimiter auto-detection (`,`, `;`, `\t`, `|`), strong type inference (`bool`, `long`, `decimal`, currency symbols, ISO/standard `DateTime`), CWE-1236 formula-injection protection, and direct `ImportToWorkbook(...)` conversion.

## [7.1.0] - 2027-01-02

### Added
- **Declarative Excel Tables (`jx:table`), Table Slicers (`jx:slicer`) & Structured Reference Evaluator (`TableCommand`, `TablePreWriteAction`, `SlicerCommand`, `SlicerPreWriteAction`, `StructuredReferenceResolver`)**:
  - `jx:table(tableName="SalesTable" style="TableStyleMedium9" showTotalRow="true" totals="Qty:SUM,Amount:SUM" lastCell="D2")` materializes native OOXML `XSSFTable` (`ListObject`) with AutoFilter, banded rows/columns, sanitized names, and native Total Row `SUBTOTAL(109/101/...)` formulas.
  - `jx:slicer(table="SalesTable" column="Region" caption="Filter Region" columns="2" lastCell="F1")` injects native OOXML `xl/slicerCaches/slicerCacheN.xml` and `xl/slicers/slicerN.xml` parts linked to `XSSFTable` columns.
  - `StructuredReferenceResolver` automatically translates Excel Table structured references (`SalesTable[Amount]`, `SalesTable[[#Totals],[Amount]]`, `[@Qty]*[@Price]`) into standard A1 ranges prior to formula evaluation.
- **Charts v2 (`jx:chart`, `ChartPreWriteAction`, `ChartDataExtractor`, `NpoiSvgExporter`, `PdfChartRenderer`)**:
  - Added **Combo Dual-Axis** charts (`type="combo"`, `secondarySeries`, `secondarySeriesTitles`, `secondaryType="line|area"` with right-side secondary Y-axis), **Doughnut** (`type="doughnut"`), **Radar** (`type="radar"`), **Stacking** (`stacking="clustered|stacked|percentStacked"`), **Data Labels** (`showDataLabels="value|percent"`), and **Trendlines** (`trendline="linear|movingAvg"`).
  - Full vector rendering parity in both SVG (`NpoiSvgExporter`) and PDF (`PdfChartRenderer`).
- **Excel 365 `LAMBDA`, Functional Array Engine, `REGEX*` & Financial/Statistical Functions (`LambdaAndFunctionalEvaluator`, `FinancialAndStatFunctions`, `DynamicArrayEvaluator`, `ModernExcelFunctions`)**:
  - Added pure-managed `LAMBDA`, `MAP`, `REDUCE`, `SCAN`, `BYROW`, `BYCOL`, `MAKEARRAY` (with recursion depth guard `<= 64` returning `#CALC!`) and `IF` inside lambdas.
  - Added `REGEXMATCH`, `REGEXEXTRACT`, `REGEXREPLACE` (with ReDoS timeout protection) and Financial/Statistical functions: `XIRR`, `XNPV`, `IRR`, `MIRR`, `PMT`, `IPMT`, `PPMT`, `RATE`, `NPER`, `FORECAST.LINEAR`, `PERCENTILE.INC`, `STDEV.S`, and `CORREL`.
- **2D & Retail Barcodes v2 (`Jxls.Npoi.Barcodes`)**:
  - Added 100% pure-managed encoders for **DataMatrix (ECC200)**, **PDF417 (GF(929) Reed-Solomon)**, **EAN-13**, **UPC-A** (with Modulo-10 check-digit validation/auto-generation), and **GS1-128** (`FNC1`).
- **Validator**:
  - Registered `table` and `slicer` in `JxlsTemplateValidator.BuiltInCommands`.

## [7.0.0] - 2027-01-02

### Added
- **Vector Chart Rendering in PDF & SVG (`ChartDataExtractor`, `NpoiSvgExporter`, `PdfChartRenderer`, `NpoiPdfExporter`)**:
  - Pure-managed OOXML chart extraction (`ChartDataExtractor`) supporting Column, Bar, Line, Area, Pie, and Scatter charts directly from live `XSSFChart` models or `xl/charts/chartN.xml`, resolving live formula cell values and anchors.
  - Renders crisp vector charts in both SVG (`SvgExportOptions.IncludeCharts = true`) and PDF (`PdfExportOptions.IncludeCharts = true`) with axes, gridlines, titles, legends, and zero native dependencies.
- **PDF/A-2b Archival, PDF Encryption & Clickable Hyperlinks (`PdfAComplianceWriter`, `PdfEncryption`, `PdfExportOptions`, `NpoiPdfExporter`)**:
  - **PDF/A-2b (`PdfCompliance.PdfA2b`)**: emits `%PDF-1.7`, ISO 19005-2 XMP metadata (`pdfaid:part=2`, `pdfaid:conformance=B`), embedded sRGB IEC61966-2.1 ICC OutputIntent profile, and trailer `/ID`, while enforcing ISO 19005-2 non-encryption rules.
  - **PDF Encryption (`UserPassword`, `OwnerPassword`, `AllowPrint`, `AllowCopy`, `AllowModify`)**: pure-managed PDF Standard Security Handler (V=2, R=3, RC4-128) encrypting all content streams, images, fonts, and metadata strings.
  - **Clickable PDF Hyperlinks (`IncludeHyperlinks = true`)**: converts Excel external URLs/emails (`/S /URI`) and internal sheet links (`/Dest [ pageObj 0 R /Fit ]`) into clickable PDF `/Subtype /Link` annotations.
- **Excel 365 Threaded Comments (`jx:threadComment`) + GDPR Privacy Scrubber & Sensitivity Labels (`ThreadedCommentCommand`, `DocumentPrivacyScrubber`, `SensitivityLabelOptions`)**:
  - `jx:threadComment(author="..." text="${...}" replies="Bob: Approved|Carol: Signed" resolved="true|false" lastCell="A1")` injects native OOXML `xl/persons/person.xml` and `xl/threadedComments/threadedCommentN.xml` parts.
  - `.WithPrivacyScrubber(...)` scrubs PII metadata (`docProps/core.xml`, `app.xml`), custom XML, comments, hidden sheets, and hidden rows/columns.
  - `.WithSensitivityLabel(...)` writes Microsoft Purview / Azure Information Protection (`MSIP_Label_*`) properties into `docProps/custom.xml`.
- **Interactive Self-Contained HTML5 Viewer, OpenDocument (`.ods`) Export & CLI Power Tools (`NpoiHtmlExporter`, `NpoiOdsExporter`, `Jxls.Cli`)**:
  - `HtmlExportOptions.Interactive = true`: zero-CDN self-contained HTML5 spreadsheet viewer with sheet tabs, sticky sortable headers, live search filter, Print, client-side CSV download, and strict XSS escaping.
  - `NpoiOdsExporter` & `.BuildAndFillToOds(...)`: OASIS OpenDocument 1.2 (`.ods`) exporter with uncompressed first `mimetype` entry, `META-INF/manifest.xml`, formulas, typed numbers/dates/booleans, merged regions, and styles.
  - `Jxls.Cli`: added `jxls audit <file.xlsx> [--json]`, `jxls scrub <in.xlsx> --out <out.xlsx> [--label Confidential]`, `jxls batch <template.xlsx> --data <array.json> --out <bundle.zip> [--parallel 4]`, plus `--format ods` and `--interactive` in `jxls fill`.
- **Validator**:
  - Registered `threadComment` in `JxlsTemplateValidator.BuiltInCommands`.

## [6.2.0] - 2027-01-02

### Added
- **Excel 365 Dynamic Arrays & Formula Dependency Auditor (`DynamicArrayEvaluator`, `JxlsFormulaAuditor`, `ModernExcelFunctions`)**:
  - Pure-managed evaluation for Excel 365 dynamic array functions: `UNIQUE`, `SORT`, `FILTER`, `SEQUENCE`, `TEXTSPLIT`, `VSTACK`, `HSTACK`, `LET`, and `XMATCH` (with `_xlfn.` support, nested composition like `=LET(hi, FILTER(...), SORT(hi, 2, -1))`, automatic 2D spill, and `#SPILL!` collision detection).
  - Added `XMATCH` polyfill to `ModernExcelFunctions` and wired `DynamicArrayEvaluator` into `FormulaEvaluationPreWriteAction`.
  - `JxlsFormulaAuditor.Audit(IWorkbook)`: constructs Precedents/Dependents graphs, detects Circular References via 3-color DFS, and reports formula errors (`#DIV/0!`, `#REF!`, `#NAME?`, `#VALUE!`, `#N/A`, `#SPILL!`, `#CALC!`).
- **Goal Seek & What-If Sensitivity Data Tables (`JxlsGoalSeek`, `JxlsWhatIfSolver`)**:
  - `JxlsGoalSeek.Solve(...)`: hybrid Secant + Brent's method solver supporting linear and non-linear financial models (e.g., `PMT`/`NPV` rate solving) with `MaxIterations`, `Tolerance`, optional `[MinValue, MaxValue]` bounds, and automatic rollback on failure.
  - `JxlsWhatIfSolver.RunOneVariableTable(...)`, `RunTwoVariableTable(...)`, and `WriteTwoVariableTableToSheet(...)`: computes 1D and 2D sensitivity matrices while restoring original workbook input cells intact.
- **Declarative Shapes, Callouts & KPI Cards (`jx:shape`)**:
  - `ShapeCommand` (`jx:shape(type="roundRect|rect|callout|arrowRight|arrowLeft|ellipse|banner|diamond|star5" text="${...}" fill="#1E3A8A" textColor="#FFFFFF" borderColor="#0F172A" fontSize="14" bold="true" lastCell="D4")`) + `ShapePreWriteAction` generating native OOXML `XSSFSimpleShape` DrawingML objects.
- **Declarative Subtotals & Multi-Level Outlining (`jx:subtotal`)**:
  - `SubtotalCommand` (`jx:subtotal(function="SUM|AVERAGE|COUNT|COUNTA|MAX|MIN" range="B2:B2" label="Subtotal" ignoreHidden="false" groupOutline="true" collapse="false" lastCell="C3")`) + `SubtotalPreWriteAction` generating native Excel `SUBTOTAL(9/109, ...)` formulas across dynamically expanded `jx:each` ranges and collapsible Excel row outline groups.
- **Validator**:
  - Registered `shape` and `subtotal` in `JxlsTemplateValidator.BuiltInCommands`.

## [6.1.0] - 2027-01-02

### Added
- **Forward-Only SAX Streaming Excel Reader (`JxlsStreamingReader`)** in `Jxls.Npoi.Reader`:
  - Streams `.xlsx` worksheets row-by-row via `XmlReader` + `ZipArchive` in `O(1)` row memory without constructing an NPOI DOM workbook (`ReadRows`, `Read<T>`, `ReadAsync<T>` with cooperative `CancellationToken`, `GetSheetNames`).
  - Supports shared strings (including rich text), inline strings, booleans, Excel date serial detection from `styles.xml`, sparse columns, and `[ExcelColumn]` attribute mapping with XXE protection (`DtdProcessing.Prohibit`).
- **Parallel Batch / Mail-Merge to ZIP & Directory (`JxlsBatchProcessor`)**:
  - Added `GenerateToZipAsync(...)` and `GenerateToDirectoryAsync(...)` alongside existing `FillBatchAsync(...)` for generating hundreds/thousands of personalized `.xlsx` (or post-processed `.pdf`) files concurrently with `BatchOptions`, `IProgress<BatchProgress>`, `CancellationToken`, duplicate filename deduplication, and path-traversal sanitization.
- **Corporate Brand Theme & Palette Injection (`.WithTheme(...)`)**:
  - Pure-managed OOXML `xl/theme/theme1.xml` injector (`WorkbookThemeHelper` & `WorkbookThemeOptions`) with built-in corporate presets (`CorporateBlue`, `EmeraldFinance`, `SlateExecutive`, `CrimsonAudit`) and custom hex color/font schemes, composable with `.WithDigitalSignature(...)` and `.WithEncryption(...)`.
- **Declarative `jx:hyperlink` & Auto Table-of-Contents (`.WithTableOfContents(...)`)**:
  - `HyperlinkCommand` (`jx:hyperlink(url="..." | sheet="Summary!A1" | email="...", label="${...}", lastCell="...")`) supporting dynamic `${expr}` interpolation and per-workbook link style caching.
  - `TableOfContentsPreWriteAction` (`.WithTableOfContents(...)`) automatically inserts a styled `Contents` index sheet at index 0 with clickable sheet navigation links and optional back-to-TOC links on every visible target sheet.
- **Validator**:
  - Registered `hyperlink` in `JxlsTemplateValidator.BuiltInCommands`.

## [6.0.0] - 2027-01-02

### Added
- **Declarative Native Excel PivotTables (`jx:pivot`)**:
  - `PivotCommand` (`jx:pivot(sourceRange="Data!A1:D2" rows="Region" columns="Quarter" values="Amount:sum,Qty:count" filters="Category" styleName="PivotStyleMedium9" lastCell="A3")`) + `PivotPreWriteAction`.
  - Dynamically expands `sourceRange` after `jx:each` row/column expansion via `NpoiTransformer.GetTargetCellRef` and generates native OOXML `XSSFPivotTable` definitions with row labels, column labels, aggregated value columns (`sum`, `count`, `avg`, `min`, `max`, `product`), and report filters.
- **OOXML XML-DSig Digital Signatures & Cell-Level Locking (`WorkbookDigitalSigner` & `jx:lock`)**:
  - `WorkbookDigitalSigner.Sign(...)`, `WorkbookDigitalSigner.SignBytes(...)`, `WorkbookDigitalSigner.Verify(...)`, and `.WithDigitalSignature(X509Certificate2)` — pure-managed RSA-SHA256 / ECDSA-SHA256 OOXML OPC digital signing (`/_xmlsignatures/sig1.xml`) with per-part SHA-256 digest verification and tamper detection.
  - `LockCommand` (`jx:lock(locked="false" hidden="true" lastCell="B2")`) with per-workbook style caching so specific editable input cells stay unlocked when `.WithSheetProtection(...)` is enabled.
- **`.xlsm` Macro Policy & Workbook Structure Protection**:
  - `.WithMacroPolicy(MacroPolicy.Preserve | Strip | Reject)` + `WorkbookMacroHelper` — detects `xl/vbaProject.bin`, blocks untrusted macro-enabled templates (`Reject`), or strips VBA projects and relationships cleanly to produce a macro-free `.xlsx` (`Strip`).
  - `.WithWorkbookProtection(password, lockStructure: true, lockWindows: false)` (`WorkbookProtectionPreWriteAction`) — locks workbook structure/windows with standard ECMA-376 XOR password hash.
- **PDF v3 (`Jxls.Npoi.Pdf`)**:
  - **PDF Bookmarks / Outlines** (`/Outlines` + `/PageMode /UseOutlines`): automatic per-worksheet navigation bookmarks (`IncludeBookmarks = true`).
  - **Vector Sparklines** (`IncludeSparklines = true`): parses `<x14:sparklineGroups>` (`jx:sparkline`) and draws crisp vector line, column, and stacked (win/loss) sparklines inline inside cells.
  - **PDF Document Metadata** (`/Info`): auto-populates `/Title`, `/Author`, `/Subject`, `/Keywords` from `XSSFWorkbook` CoreProperties with overridable options on `PdfExportOptions` (supports both ASCII and UTF-16BE Unicode metadata/bookmark titles).
- **Validator**:
  - Registered `pivot` and `lock` in `JxlsTemplateValidator.BuiltInCommands`.

## [5.2.0] - 2027-01-02

### Added
- **Declarative Native Excel Charts (`jx:chart`)**:
  - `ChartCommand` (`jx:chart(type="column|bar|bar3d|line|line3d|pie|pie3d|area|area3d|scatter" categories="A2:A2" series="B2:B2,C2:C2" seriesTitles="..." title="..." width="8" height="14" legend="bottom" lastCell="...")`) + `ChartPreWriteAction`.
  - Automatically resolves expanded `jx:each` target ranges via `NpoiTransformer.GetTargetCellRef` and supports both string and numeric category axes natively in OOXML `XSSFChart`.
- **Rich Conditional Formatting (`jx:format`)**:
  - `FormatCommand` (`jx:format(type="dataBar|colorScale|iconSet|cellIs|expression|top10|duplicate" ...)`) + `FormatPreWriteAction`.
  - Consolidates repeated `jx:format` invocations inside `jx:each` loops into a single contiguous worksheet conditional formatting rule so DataBars, 2/3-Color Scales, IconSets, Top10, and Duplicate rules evaluate across the entire expanded column.
- **Pure-Managed Sheet/Range → Vector SVG Export (`NpoiSvgExporter`)**:
  - `NpoiSvgExporter.ExportToString(...)`, `NpoiSvgExporter.ExportAllSheets(...)`, `builder.BuildAndFillToSvg(...)`, and `jxls fill --format svg`.
  - Zero native binaries (no SkiaSharp/GDI+): renders column widths, row heights, merged cells, fills, borders, gridlines, XML-escaped aligned text, range cropping (`Range = "A1:F20"`), and base64-embedded PNG/JPEG worksheet pictures.
- **Excel 365 Sheet Views & Cell Checkboxes (`jx:checkbox` & `.WithSheetView(...)`)**:
  - `CheckboxCommand` (`jx:checkbox(value="${item.Done}" checkedText="☑" uncheckedText="☐" checkedColor="#16A34A" uncheckedColor="#9CA3AF" nativeBoolean="false" lastCell="...")`) with per-workbook style caching to stay well under Excel's 64K style limit.
  - `.WithSheetView(...)` & `.WithSheetView(sheetName, ...)` (`SheetViewOptions` + `SheetViewPreWriteAction`) for worksheet tab hex color, gridlines, zoom percentage (10–400%), visibility (`Visible` / `Hidden` / `VeryHidden`), `DisplayFormulas`, `RightToLeft`, and `IsActiveSheet`.
- **Validator & CLI**:
  - Registered `chart`, `format`, and `checkbox` in `JxlsTemplateValidator.BuiltInCommands` (zero false warnings in `jxls validate`).

## [5.1.0] - 2027-01-02

### Added
- **In-Process Formula Calculation & Custom UDF Engine (`Jxls.Npoi.Calculation`)**:
  - `.WithFormulaEvaluation(...)` evaluates workbook formulas in-process via NPOI `IFormulaEvaluator` so cached values are accurate in headless microservices and PDF/HTML/CSV/JSON exports without Microsoft Excel installed.
  - Pure-managed polyfills for modern Excel functions: `IFNA`, `IFS`, `SWITCH`, `TEXTJOIN`, `XLOOKUP`, `MAXIFS`, `MINIFS`.
  - `.WithCustomFunction("NAME", args => ...)` registers arbitrary C# User-Defined Functions (UDFs) callable directly from Excel formulas.
- **Formula Injection (CWE-1236) & PII Redaction Guard (`Jxls.Npoi.Security`)**:
  - `.WithFormulaInjectionProtection(FormulaInjectionMode.EscapeWithSingleQuote | StripLeadingTriggers | ThrowOnDetection)` neutralizes DDE/formula injection payloads in string cells while leaving legitimate template formula cells untouched, plus CSV export guard via `CsvExportOptions.FormulaInjectionMode`.
  - `.WithPiiRedaction(...)` masks emails, phone numbers, credit cards, national IDs, and custom ReDoS-safe timeout-guarded regex rules with structured `SecurityAuditEvent` callbacks.
- **Compiled Template Cache & Parallel Batch Engine (`Jxls.Npoi.Batch`)**:
  - `JxlsTemplateCache` provides thread-safe O(1) bounded LRU caching of raw template bytes with hit/miss metrics.
  - `JxlsBatchProcessor.FillBatchAsync` generates individualized workbooks in parallel with bounded concurrency (`MaxDegreeOfParallelism`), `IProgress<JxlsBatchProgress>`, `CancellationToken`, and OpenTelemetry `ActivitySource("Jxls.Net")` instrumentation on .NET 8+.
- **Code-First Fluent Template Builder & `jxls scaffold` CLI (`Jxls.Npoi.Template` & `Jxls.Cli`)**:
  - `JxlsTemplateBuilder` creates valid, styled JXLS `.xlsx` templates 100% in C# fluent code (`Title`, `HeaderRow`, `Each`, `TotalRow`, `Command`, `ColumnWidths`) without opening Excel.
  - `TemplateScaffolder` & `jxls scaffold <template.xlsx> --lang csharp|json-schema|sample-json` reverse-engineer any JXLS template into strongly-typed C# DTOs, JSON Schema (draft 2020-12), or valid sample JSON payloads.

## [5.0.0] - 2027-01-02

### Added
- **Reverse Excel Data Reader (`Jxls.Npoi.Reader` — New NuGet Package #7)**:
  - `ExcelReader.FromTemplate<T>(templateStream)` auto-infers column mappings and footer stop markers directly from JXLS templates (`jx:each` + `${var.Prop}`), enabling 100% lossless round-trip export & import without separate XML configs.
  - `ExcelReader.For<T>()` supports `[ExcelColumn("Header", Required = true)]` attributes, fluent `.Map(...)` / `.MapColumn(...)` overrides, custom validators, and encrypted `.xlsx` input (`.WithPassword(...)`).
  - `ExcelReadResult<T>` returns strongly-typed `Data` alongside detailed per-cell `ExcelReadError` entries (`SheetName`, `RowNumber`, `ColumnLetter`, `PropertyName`, `RawValue`, `Message`).
- **Dynamic Native Excel Sparklines (`jx:sparkline`)**:
  - `SparklineCommand` (`jx:sparkline`) and automatic `SparklinePreWriteAction` inject standard Excel 2010+ OOXML `<x14:sparklineGroups>` (`line`, `column`, `stacked` with custom series/negative/high/low/marker colors) and automatically shift `dataRange` per expanded row inside `jx:each`.
- **Rich Text & HTML-to-Cell (`jx:html`)**:
  - `HtmlCommand` (`jx:html`) and pure-managed `HtmlRichTextParser` convert HTML (`<b>`, `<strong>`, `<i>`, `<em>`, `<u>`, `<s>`, `<br>`, `<p>`, `<ul><li>`, `<span style="color:#...; font-size:...; font-family:...">`) into `XSSFRichTextString` / `HSSFRichTextString` with per-workbook font caching and automatic `WrapText`.
  - Built-in XSS/HTML-bomb guard strips `<script>`, `<style>`, `<iframe>`, `<object>` blocks and enforces `MaxNestingDepth = 16` and Excel's 32,767-char cell limit.
- **Workbook Diff & Snapshot Regression (`JxlsWorkbookDiff` + `jxls diff` CLI)**:
  - `JxlsWorkbookDiff.Compare` / `CompareFiles` compares two `.xlsx`/`.xls` workbooks cell-by-cell (added/removed sheets, values with `NumericTolerance`, formulas, styles, merged regions) with Console, JSON, and Markdown PR-comment formatters.
  - Added `jxls diff <expected.xlsx> <actual.xlsx> [--ignore-styles] [--tolerance 0.001] [--json|--markdown]` CLI command with CI exit codes (`0` identical, `1` differences, `2` usage/IO error).

## [4.2.0] - 2027-01-02

### Added
- **Multi-Format Export Engine (`Jxls.Npoi.Export` & `Jxls.Cli`)**:
  - `NpoiHtmlExporter` (`BuildAndFillToHtml`) exporting styled HTML5 tables preserving merged cells (`colspan`/`rowspan`), fill colors, fonts, alignment, and XSS-safe HTML encoding.
  - `NpoiCsvExporter` (`BuildAndFillToCsv`) with RFC 4180 quoting, custom delimiter, and UTF-8 BOM support.
  - `NpoiJsonExporter` (`BuildAndFillToJson`) exporting header-mapped typed JSON arrays (numbers, booleans, ISO-8601 dates, strings).
  - `NpoiMarkdownExporter` (`BuildAndFillToMarkdown`) exporting GFM Markdown tables with alignment hints and pipe escaping.
  - Added `--format xlsx|html|csv|json|md` (and extension auto-detection) to `jxls fill` CLI.
- **Workbook Merge, Split & Batch-to-ZIP (`JxlsWorkbookComposer` in `Jxls.Npoi.Composition`)**:
  - `Merge` / `MergeToBytes`: combines multiple `.xlsx`/`.xls` workbooks into one master workbook with sheet-name deduplication, style caching, merged regions, and column/row dimensions.
  - `SplitBySheet` & `SplitToZip`: splits multi-sheet workbooks into individual `.xlsx` files or streams directly into a `.zip` archive.
- **Zero-Buffering Streaming Data Binding (`DataReaderContextExtensions` & `JxlsTemplateFillerAsyncExtensions`)**:
  - `IDataReader.AsJxlsEnumerable()` / `PutDataReader(...)` and `FillFromDataReaderAsync(...)` stream `DbDataReader` rows directly into `SXSSF` without materializing a `DataTable`.
  - `IAsyncEnumerable<T>.AsJxlsStreamingEnumerable()` / `PutAsyncEnumerable(...)` and `FillStreamingAsync(...)` stream async sequences with cooperative `CancellationToken` checks on every item.
- **Dynamic Data Validation (`jx:validation`) & Document Properties (`.WithDocumentProperties(...)`)**:
  - `ValidationCommand` (`jx:validation`) registered by default in `JxlsNpoiTemplateFillerBuilder` and `JxlsTemplateValidator`: supports `list`, `whole`, `decimal`, `date`, `textLength`, `custom`, auto-spills long dropdown lists (> 255 chars) to a hidden `_jxls_dv` sheet with per-workbook deduplication, and auto-adjusts relative row refs in formulas (`=INDIRECT(A2)` -> `=INDIRECT(A3)`...).
  - `DocumentPropertiesPreWriteAction` (`.WithDocumentProperties(...)`) populates OOXML Core, Extended, and Custom properties (`Title`, `Author`, `Subject`, `Company`, `CustomProperties`).

## [4.1.0] - 2027-01-02

### Added
- **PDF v2 — Unicode TrueType Fonts, Embedded Images, Watermarks & Print Headers/Footers (`Jxls.Npoi.Pdf`)**:
  - Pure-managed TrueType (`TTF`) parser (`TrueTypeFontParser`) embedding Type0 `CIDFontType2` + `/Identity-H` + `/ToUnicode` CMap for full Vietnamese, CJK, Cyrillic, and Unicode text without `System.Drawing` or SkiaSharp. Auto-discovers system Unicode fonts (`AutoDiscoverSystemUnicodeFont = true`) or accepts custom `FontFilePath` / `FontStream`, while keeping pure-ASCII reports compact.
  - Pure-managed JPEG (`/DCTDecode`) and PNG (`/FlateDecode` + `/SMask` alpha) XObject image renderer (`PdfImageEncoder`) drawing Excel pictures, `jx:image`, `jx:qr`, and `jx:barcode` at their sheet anchor coordinates.
  - Diagonal PDF page watermarks (`PdfExportOptions.WatermarkText`) and Excel print header/footer rendering (`&P`, `&N`, `&D`).
- **Workbook AES Encryption & Password-Protected `.xlsx` Open/Save (`WorkbookEncryptionHelper` in `Jxls.Npoi`)**:
  - `.WithTemplatePassword(string password)` decrypts password-protected `.xlsx` templates (Agile/Standard OOXML encryption).
  - `.WithEncryption(string password, bool useAgileEncryption = true)` encrypts output `.xlsx` workbooks (compatible with both standard `XSSF` and streaming `SXSSF`).
- **Excel Table (`ListObject` / `XSSFTable`) Auto-Expansion (`TableRangeAdjuster`)**:
  - Automatically expands both `CT_Table.@ref` and `CT_Table.autoFilter.@ref` vertically and horizontally when `jx:each` grows rows/columns, accounts for `totalsRowCount`, and preserves at least 1 valid data row when `jx:each` renders 0 items so Excel never triggers a repair dialog.
- **Dynamic Conditional Styling (`jx:style`) & Pure-Managed `.WithAutoFitColumns()`**:
  - `StyleCommand` (`jx:style`) registered by default in `JxlsNpoiTemplateFillerBuilder` and `JxlsTemplateValidator`, supporting expression-evaluated `bg`, `fontColor`, `bold`, `italic`, `underline`, `dataFormat`, and `condition` with per-workbook style & font deduplication caching (avoiding Excel's 64,000 style limit).
  - `.WithAutoFitColumns(minWidthChars, maxWidthChars, paddingChars, sheetNames)` (`AutoFitColumnsPreWriteAction`) estimates column widths using pure-managed character metrics (including CJK wide chars and bold/font-size scaling) with zero `System.Drawing` dependency.

## [4.0.1] - 2027-01-02

### Changed
- **96% Smaller `Jxls.Cli` Global Tool Package (`149.16 MB` → `5.94 MB`)**:
  - Excluded transitive `SkiaSharp.NativeAssets.*` runtime binaries and `.pdb` symbols from `Jxls.Cli.csproj` (the CLI only uses NPOI spreadsheet parsing/writing and never invokes SkiaSharp native rendering).
  - `Jxls.Npoi` library consumers remain unaffected.

### Added
- **PDF & CLI Demos in `samples/`**:
  - Updated `samples/Jxls.Sample.Console` to demonstrate pure-managed Excel-to-PDF export (`BuildAndFillToPdf`).
  - Added `GET /reports/employees.pdf` endpoint to `samples/Jxls.Sample.WebApi`.
  - Documented `jxls validate` and `jxls fill` CLI workflows in `samples/README.md`.

## [4.0.0] - 2027-01-02

### Added
- **Static & Dry-Run Template Validator (`JxlsTemplateValidator` in `Jxls.Npoi`)**:
  - Pre-flight CI/CD linter (`JxlsTemplateValidator.Validate` / `ValidateFile`) detecting corrupted workbooks (`JX001`), missing `jx:area` (`JX002`), malformed command syntax/unclosed quotes (`JX003`), unknown `jx:*` commands (`JX004`), missing/backwards/invalid `lastCell` (`JX005`), unclosed `${...}` expressions (`JX006`), empty `${}` placeholders (`JX007`), and optional dry-run JSON fill failures (`JX008`).
- **`Jxls.Cli` (.NET Global Tool `jxls`)**:
  - Install via `dotnet tool install -g Jxls.Cli`.
  - `jxls validate <template.xlsx> [--data sample.json] [--extra-commands qr,barcode] [--json]` with CI-friendly exit codes (`0` valid, `1` validation errors, `2` usage/IO error).
  - `jxls fill <template.xlsx> --data <data.json> --out <output.xlsx>` for zero-code CLI report generation.
- **Pure-Managed Cross-Platform Excel-to-PDF Export (`Jxls.Npoi.Pdf`)**:
  - New Apache-2.0 package (`netstandard2.0;net8.0`) with **zero native or `System.Drawing` dependencies** and **zero third-party PDF licensing restrictions**.
  - `NpoiPdfExporter.Export` / `ExportToBytes` and fluent `JxlsNpoiTemplateFillerBuilder.BuildAndFillToPdf(...)` supporting cell styles (bold/italic/colors/fills/borders/alignment), merged cells, evaluated formulas, proportional column fit-to-page scaling, landscape/portrait detection, manual row page breaks, repeating header rows, page numbers, and RFC 1950 zlib (`FlateDecode`) compression.

## [3.5.0] - 2027-01-02

### Added
- **Cross-Platform Sheet Watermark (`WatermarkPreWriteAction`)**:
  - `.WithWatermark(string text, byte opacity = 48, params string[] sheetNames)` renders a pure-managed diagonal PNG text watermark (zero `System.Drawing` dependency, supports `${expr}` interpolation) and attaches it as an OOXML sheet background picture (`<picture r:id="..."/>`).
  - `.WithWatermark(byte[] pngImageBytes, params string[] sheetNames)` attaches custom PNG logo/image watermarks with optional sheet filtering.
- **Dynamic Excel Comments (`jx:comment`) & Internal Sheet Hyperlinks (`SheetLink`)**:
  - `CommentCommand` (`jx:comment`) registered by default in `JxlsNpoiTemplateFillerBuilder` supporting `text`, `author`, `condition`, `visible`, `width`, and `height`.
  - `WritableHyperlink.SheetLink(sheetName, cellRef, title)` and `NpoiUtil.SheetLink(...)` create internal workbook hyperlinks (`HyperlinkType.Document`) with automatic sheet-name quoting (`'Sales Summary'!B5`).
- **AutoFilter Auto-Expansion & Fluent `.WithAutoFilter(...)`**:
  - Existing template `CT_AutoFilter` ranges automatically expand when rows grow via `jx:each`.
  - `.WithAutoFilter(int headerRowIndex = 0, params string[] sheetNames)` and `.WithAutoFilter(string rangeRef, params string[] sheetNames)` via `AutoFilterPreWriteAction`.
- **Excel Outline Row Grouping (`groupOutline` & `collapseOutline`)**:
  - Added `ITransformer.GroupRows(sheetName, fromRow, toRow, collapse)` and `groupOutline="true"` / `collapseOutline="true"` attributes on `jx:each` (supporting both `groupBy` and nested `jx:each` layouts with `RowSumsBelow = false`).

### Fixed & Improved
- **Conditional Formatting Auto-Expansion (`NpoiSheetData.FlushConditionalFormatting`)**:
  - Consolidates expanded `jx:each` target cells into contiguous rectangular `CellRangeAddress` ranges per conditional formatting rule instead of emitting fragmented single-cell rules — preserving DataBars, ColorScales, IconSets, and drastically reducing output `.xlsx` XML size.
  - Fixed `NpoiTransformer.RemoveConditionalFormatting` to remove emptied conditional formatting entries cleanly via `RemoveConditionalFormatting(index)` instead of leaving empty `sqref` nodes that caused `NullReferenceException` on reload.

## [3.4.0] - 2026-12-27

### Added
- **Smart Ranges (`ChartAndNameRangeAdjuster`)**:
  - Automatically expands workbook **Named Ranges (`IName`)** when rows grow during `jx:each`.
  - Automatically expands OOXML **Chart series formulas (`<c:f>`)** across Bar, Line, Pie, Area, Scatter, and Combo charts via `XSSFDrawing.GetCharts()` XML updating (preserving `$` anchors and quoted sheet names).
- **Dynamic Print Setup (`PrintSetupPreWriteAction`)**:
  - `.WithAutoPrintArea(fitToOnePageWide)` automatically computes each sheet's populated bounds and calls `SetPrintArea(...)`.
  - `.WithRepeatingRows(firstRow, lastRow, autoPrintArea)` repeats header rows on every printed page.
- **Sheet Protection (`ProtectionPreWriteAction`)**:
  - `.WithSheetProtection(password, params string[] sheetNames)` applies password protection to all or selected output sheets.
- **1D Barcode command (`jx:barcode`) in `Jxls.Npoi.Barcodes`**:
  - Pure-managed, cross-platform PNG renderer for **`Code128`** and **`Code39`** with **zero `System.Drawing` dependency** and zero new NuGet dependencies.
  - Register via `.WithBarcode()` on `JxlsNpoiTemplateFillerBuilder`.

## [3.3.0] - 2026-12-27

### Added
- **`Jxls.Npoi.Barcodes` package** (powered by `QRCoder 1.6.0`, MIT, cross-platform with zero `System.Drawing` dependency):
  - `jx:qr` command (`QrCodeCommand`) supporting `value`, `pixelsPerModule`, `ecc` (`L`/`M`/`Q`/`H`), `scaleX`/`scaleY`, and cell style preservation.
  - Register via `.WithQrCode()` extension method on `JxlsNpoiTemplateFillerBuilder`.
- **`jx:pageBreak` command** (`PageBreakCommand`) registered by default in `JxlsNpoiTemplateFillerBuilder` supporting `type="row"|"col"|"both"`, `position="after"|"before"`, and optional `condition`.
- **Print Header/Footer variable substitution** (`HeaderFooterPreWriteAction`), enabled via `.WithHeaderFooterEvaluation()`, evaluating `${...}` across Left/Center/Right while preserving native Excel print tokens (`&P`, `&N`, `&D`).

## [3.2.0] - 2026-12-22

### Performance
- **Cached compiled `DynamicExpresso` lambdas** and normalized expressions in `DynamicExpressoEvaluator` (thread-safe, bounded `ConcurrentDictionary`, max 4,096 entries):
  - `FillStreamingSxssf` (50,000 rows): **22,866.0 ms → 768.76 ms (29.7x faster)**, **3,921.10 MB → 548.63 MB (-86.0% RAM)**.
  - `FillStandardXlsx` (50,000 rows): **21,942.0 ms → 1,148.42 ms (19.1x faster)**, **4,077.43 MB → 705.73 MB (-82.7% RAM)**.
  - `FillStandardXlsx` (1,000 rows): **537.9 ms → 86.74 ms (6.2x faster)**, **82.81 MB → 15.41 MB (-81.4% RAM)**.
  - Closes [#2](https://github.com/tadatrolai/jxls-net/issues/2).

### Added
- **Direct JSON data binding** (`JsonContextExtensions`: `ToJxlsValue`, `ParseJsonObject`, `ParseJsonArray`, `PutJson` for strings and streams) with case-insensitive lookup. Zero extra dependencies on `net8.0`; conditional `System.Text.Json 8.0.5` on `netstandard2.0`.
- **GitHub Pages documentation site** (`docs/`) with `sitemap.xml`, `robots.txt`, and structured JSON-LD metadata at https://tadatrolai.github.io/jxls-net/.
- Real **BenchmarkDotNet v0.14.0** comparison table in `README.md` and docs site.

### Fixed
- Fixed duplicate default cell comment anchor (`A1`) in `TemplateFillBenchmarks.Setup()`.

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
