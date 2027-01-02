using System;
using System.Collections.Concurrent;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.IO.Compression;
using System.Linq;
using System.Reflection;
using System.Text.Json;
using System.Threading.Tasks;
using Jxls.Builder;
using Jxls.Common;
using Jxls.Npoi.Calculation;
using Jxls.Npoi.Diff;
using Jxls.Npoi.Export;
using Jxls.Npoi.Optimization;
using Jxls.Npoi.Pdf.Raster;
using Jxls.Npoi.Security;
using Jxls.Npoi.Template;
using Jxls.Transform.Npoi;
using Jxls.Validation.Npoi;
using NPOI.SS.UserModel;

namespace Jxls.Cli
{
    public static class Program
    {
        public static int Main(string[] args)
            => CliRunner.Run(args, Console.Out, Console.Error);
    }

    /// <summary>
    /// Testable entry point for the <c>jxls</c> CLI tool.
    /// </summary>
    public static class CliRunner
    {
        public static int Run(string[] args, TextWriter stdout, TextWriter stderr)
        {
            if (args == null || args.Length == 0 || args[0] is "-h" or "--help" or "help")
            {
                PrintUsage(stdout);
                return 0;
            }

            if (args[0] is "-v" or "--version")
            {
                var ver = Assembly.GetExecutingAssembly().GetName().Version?.ToString(3) ?? "4.0.0";
                stdout.WriteLine($"jxls-cli {ver}");
                return 0;
            }

            string command = args[0].ToLowerInvariant();
            return command switch
            {
                "validate" => RunValidate(args.Skip(1).ToArray(), stdout, stderr),
                "fill" => RunFill(args.Skip(1).ToArray(), stdout, stderr),
                "diff" => RunDiff(args.Skip(1).ToArray(), stdout, stderr),
                "scaffold" => RunScaffold(args.Skip(1).ToArray(), stdout, stderr),
                "audit" => RunAudit(args.Skip(1).ToArray(), stdout, stderr),
                "scrub" => RunScrub(args.Skip(1).ToArray(), stdout, stderr),
                "batch" => RunBatch(args.Skip(1).ToArray(), stdout, stderr),
                "optimize" => RunOptimize(args.Skip(1).ToArray(), stdout, stderr),
                "merge" => RunMerge(args.Skip(1).ToArray(), stdout, stderr),
                "reverse" => RunReverse(args.Skip(1).ToArray(), stdout, stderr),
                "render" => RunRender(args.Skip(1).ToArray(), stdout, stderr),
                _ => Fail(stderr, $"Unknown command '{args[0]}'. Run 'jxls --help' for usage.", 2)
            };
        }

        private static int RunValidate(string[] args, TextWriter stdout, TextWriter stderr)
        {
            if (args.Length == 0)
            {
                return Fail(stderr, "Missing template file path. Usage: jxls validate <template.xlsx> [--data sample.json] [--extra-commands qr,barcode] [--json]", 2);
            }

            string templatePath = args[0];
            string? dataPath = null;
            bool outputJson = false;
            var options = new TemplateValidationOptions();

            for (int i = 1; i < args.Length; i++)
            {
                switch (args[i])
                {
                    case "--data" when i + 1 < args.Length:
                        dataPath = args[++i];
                        break;
                    case "--extra-commands" when i + 1 < args.Length:
                        foreach (var cmd in args[++i].Split(',', StringSplitOptions.RemoveEmptyEntries))
                        {
                            options.AdditionalKnownCommands.Add(cmd.Trim());
                        }
                        break;
                    case "--json":
                        outputJson = true;
                        break;
                    case "--allow-no-area":
                        options.RequireAtLeastOneArea = false;
                        break;
                    default:
                        return Fail(stderr, $"Unknown option '{args[i]}'.", 2);
                }
            }

            if (!File.Exists(templatePath))
            {
                return Fail(stderr, $"Template file not found: {templatePath}", 2);
            }

            if (dataPath != null)
            {
                if (!File.Exists(dataPath))
                {
                    return Fail(stderr, $"Sample JSON data file not found: {dataPath}", 2);
                }
                options.SampleJsonData = File.ReadAllText(dataPath);
            }

            var result = JxlsTemplateValidator.ValidateFile(templatePath, options);

            if (outputJson)
            {
                var payload = new
                {
                    template = templatePath,
                    isValid = result.IsValid,
                    errorCount = result.ErrorCount,
                    warningCount = result.WarningCount,
                    issues = result.Issues.Select(i => new
                    {
                        severity = i.Severity.ToString(),
                        code = i.Code,
                        sheet = i.SheetName,
                        cell = i.CellRef,
                        message = i.Message
                    })
                };
                stdout.WriteLine(JsonSerializer.Serialize(payload, new JsonSerializerOptions { WriteIndented = true }));
            }
            else
            {
                stdout.WriteLine(result.ToString());
            }

            return result.IsValid ? 0 : 1;
        }

        private static int RunFill(string[] args, TextWriter stdout, TextWriter stderr)
        {
            if (args.Length == 0)
            {
                return Fail(stderr, "Missing template file path. Usage: jxls fill <template.xlsx> --data <data.json> --out <output.xlsx>", 2);
            }

            string templatePath = args[0];
            string? dataPath = null;
            string? outputPath = null;
            string? format = null;
            bool interactiveHtml = false;

            for (int i = 1; i < args.Length; i++)
            {
                switch (args[i])
                {
                    case "--data" when i + 1 < args.Length:
                        dataPath = args[++i];
                        break;
                    case "--out" or "-o" when i + 1 < args.Length:
                        outputPath = args[++i];
                        break;
                    case "--format" or "-f" when i + 1 < args.Length:
                        format = args[++i].Trim().ToLowerInvariant();
                        break;
                    case "--interactive":
                        interactiveHtml = true;
                        break;
                    default:
                        return Fail(stderr, $"Unknown option '{args[i]}'.", 2);
                }
            }

            if (!File.Exists(templatePath))
            {
                return Fail(stderr, $"Template file not found: {templatePath}", 2);
            }
            if (string.IsNullOrWhiteSpace(dataPath) || !File.Exists(dataPath))
            {
                return Fail(stderr, "Missing or invalid --data <data.json> file.", 2);
            }
            if (string.IsNullOrWhiteSpace(outputPath))
            {
                return Fail(stderr, "Missing required --out <output.xlsx> argument.", 2);
            }

            try
            {
                string json = File.ReadAllText(dataPath);
                var data = JsonContextExtensions.ParseJsonObject(json);

                string resolvedFormat = format ?? Path.GetExtension(outputPath).TrimStart('.').ToLowerInvariant();
                var builder = JxlsNpoiTemplateFillerBuilder.NewInstance().WithTemplate(templatePath);

                switch (resolvedFormat)
                {
                    case "html" or "htm":
                        File.WriteAllText(outputPath, builder.BuildAndFillToHtml(data, new HtmlExportOptions { Interactive = interactiveHtml }), System.Text.Encoding.UTF8);
                        break;
                    case "csv":
                        File.WriteAllText(outputPath, builder.BuildAndFillToCsv(data), new System.Text.UTF8Encoding(true));
                        break;
                    case "json":
                        File.WriteAllText(outputPath, builder.BuildAndFillToJson(data), System.Text.Encoding.UTF8);
                        break;
                    case "md" or "markdown":
                        File.WriteAllText(outputPath, builder.BuildAndFillToMarkdown(data), System.Text.Encoding.UTF8);
                        break;
                    case "svg":
                        File.WriteAllText(outputPath, builder.BuildAndFillToSvg(data), System.Text.Encoding.UTF8);
                        break;
                    case "ods":
                        File.WriteAllBytes(outputPath, builder.BuildAndFillToOds(data));
                        break;
                    case "xlsx" or "xls" or "":
                        builder.BuildAndFill(data, outputPath);
                        break;
                    default:
                        return Fail(stderr, $"Unsupported --format '{resolvedFormat}'. Supported: xlsx, html, csv, json, md, svg, ods.", 2);
                }

                stdout.WriteLine($"Generated: {outputPath}");
                return 0;
            }
            catch (Exception ex)
            {
                return Fail(stderr, $"Failed to fill template: {ex.Message}", 1);
            }
        }

        private static int RunDiff(string[] args, TextWriter stdout, TextWriter stderr)
        {
            if (args.Length < 2)
            {
                return Fail(stderr, "Missing file paths. Usage: jxls diff <expected.xlsx> <actual.xlsx> [--ignore-styles] [--ignore-formulas] [--ignore-merges] [--tolerance 0.001] [--json|--markdown]", 2);
            }

            string expectedPath = args[0];
            string actualPath = args[1];
            bool outputJson = false;
            bool outputMarkdown = false;
            var options = new WorkbookDiffOptions();

            for (int i = 2; i < args.Length; i++)
            {
                switch (args[i])
                {
                    case "--ignore-styles":
                        options.IgnoreStyles = true;
                        break;
                    case "--ignore-formulas":
                        options.IgnoreFormulas = true;
                        break;
                    case "--ignore-merges":
                        options.IgnoreMergedRegions = true;
                        break;
                    case "--tolerance" when i + 1 < args.Length:
                        if (!double.TryParse(args[++i], NumberStyles.Any, CultureInfo.InvariantCulture, out double tol) || tol < 0)
                        {
                            return Fail(stderr, "Invalid --tolerance value. Expected a non-negative number.", 2);
                        }
                        options.NumericTolerance = tol;
                        break;
                    case "--ignore-sheets" when i + 1 < args.Length:
                        foreach (var s in args[++i].Split(',', StringSplitOptions.RemoveEmptyEntries))
                        {
                            options.IgnoreSheetNames.Add(s.Trim());
                        }
                        break;
                    case "--json":
                        outputJson = true;
                        break;
                    case "--markdown" or "--md":
                        outputMarkdown = true;
                        break;
                    default:
                        return Fail(stderr, $"Unknown option '{args[i]}'.", 2);
                }
            }

            if (!File.Exists(expectedPath))
            {
                return Fail(stderr, $"Expected workbook not found: {expectedPath}", 2);
            }
            if (!File.Exists(actualPath))
            {
                return Fail(stderr, $"Actual workbook not found: {actualPath}", 2);
            }

            try
            {
                var result = JxlsWorkbookDiff.CompareFiles(expectedPath, actualPath, options);
                if (outputJson)
                {
                    stdout.WriteLine(result.ToJson(indented: true));
                }
                else if (outputMarkdown)
                {
                    stdout.WriteLine(result.ToMarkdown());
                }
                else
                {
                    stdout.WriteLine(result.ToConsoleTable());
                }

                return result.AreIdentical ? 0 : 1;
            }
            catch (Exception ex)
            {
                return Fail(stderr, $"Failed to compare workbooks: {ex.Message}", 2);
            }
        }

        private static int RunScaffold(string[] args, TextWriter stdout, TextWriter stderr)
        {
            if (args.Length == 0)
            {
                return Fail(stderr, "Missing template file path. Usage: jxls scaffold <template.xlsx> [--lang csharp|json-schema|sample-json] [--namespace MyApp.Models] [--root ReportContext] [--out path]", 2);
            }

            string templatePath = args[0];
            string lang = "csharp";
            string? outputPath = null;
            var options = new TemplateScaffoldOptions();

            for (int i = 1; i < args.Length; i++)
            {
                switch (args[i])
                {
                    case "--lang" or "-l" when i + 1 < args.Length:
                        lang = args[++i].Trim().ToLowerInvariant();
                        break;
                    case "--namespace" or "-n" when i + 1 < args.Length:
                        options.Namespace = args[++i];
                        break;
                    case "--root" or "-r" when i + 1 < args.Length:
                        options.RootClassName = args[++i];
                        break;
                    case "--out" or "-o" when i + 1 < args.Length:
                        outputPath = args[++i];
                        break;
                    default:
                        return Fail(stderr, $"Unknown option '{args[i]}'.", 2);
                }
            }

            if (!File.Exists(templatePath))
            {
                return Fail(stderr, $"Template file not found: {templatePath}", 2);
            }

            try
            {
                string generated = lang switch
                {
                    "csharp" or "cs" => TemplateScaffolder.GenerateCSharpFromFile(templatePath, options),
                    "json-schema" or "schema" => TemplateScaffolder.GenerateJsonSchemaFromFile(templatePath, options),
                    "sample-json" or "sample" or "json" => TemplateScaffolder.GenerateSampleJsonFromFile(templatePath, options),
                    _ => string.Empty
                };

                if (string.IsNullOrEmpty(generated))
                {
                    return Fail(stderr, $"Unsupported --lang '{lang}'. Supported: csharp, json-schema, sample-json.", 2);
                }

                if (!string.IsNullOrWhiteSpace(outputPath))
                {
                    File.WriteAllText(outputPath, generated, System.Text.Encoding.UTF8);
                    stdout.WriteLine($"Generated ({lang}): {outputPath}");
                }
                else
                {
                    stdout.Write(generated);
                }

                return 0;
            }
            catch (Exception ex)
            {
                return Fail(stderr, $"Failed to scaffold template: {ex.Message}", 1);
            }
        }

        private static int RunAudit(string[] args, TextWriter stdout, TextWriter stderr)
        {
            if (args.Length == 0)
            {
                return Fail(stderr, "Missing workbook path. Usage: jxls audit <file.xlsx> [--json]", 2);
            }

            string filePath = args[0];
            bool outputJson = false;
            for (int i = 1; i < args.Length; i++)
            {
                if (args[i] == "--json") outputJson = true;
                else return Fail(stderr, $"Unknown option '{args[i]}'.", 2);
            }

            if (!File.Exists(filePath))
            {
                return Fail(stderr, $"Workbook file not found: {filePath}", 2);
            }

            try
            {
                using var fs = File.OpenRead(filePath);
                using var wb = WorkbookFactory.Create(fs);
                var report = JxlsFormulaAuditor.Audit(wb);

                if (outputJson)
                {
                    var payload = new
                    {
                        file = filePath,
                        formulaCells = report.TotalFormulaCells,
                        errorCount = report.Errors.Count,
                        circularReferenceCount = report.CircularReferences.Count,
                        errors = report.Errors.Select(e => new { sheet = e.SheetName, cell = e.CellAddress, error = e.ErrorCode, formula = e.Formula }),
                        circularReferences = report.CircularReferences
                    };
                    stdout.WriteLine(JsonSerializer.Serialize(payload, new JsonSerializerOptions { WriteIndented = true }));
                }
                else
                {
                    stdout.WriteLine($"Formula Audit: {filePath}");
                    stdout.WriteLine($"  Formula cells: {report.TotalFormulaCells}");
                    stdout.WriteLine($"  Formula errors: {report.Errors.Count}");
                    stdout.WriteLine($"  Circular references: {report.CircularReferences.Count}");
                    foreach (var err in report.Errors)
                    {
                        stdout.WriteLine($"  [ERROR] {err.SheetName}!{err.CellAddress}: {err.ErrorCode} ({err.Formula})");
                    }
                    foreach (var cycle in report.CircularReferences)
                    {
                        stdout.WriteLine($"  [CYCLE] {string.Join(" -> ", cycle)}");
                    }
                }

                return (report.Errors.Count == 0 && report.CircularReferences.Count == 0) ? 0 : 1;
            }
            catch (Exception ex)
            {
                return Fail(stderr, $"Failed to audit workbook: {ex.Message}", 2);
            }
        }

        private static int RunScrub(string[] args, TextWriter stdout, TextWriter stderr)
        {
            if (args.Length == 0)
            {
                return Fail(stderr, "Missing input file. Usage: jxls scrub <in.xlsx> --out <out.xlsx> [--label Confidential] [--remove-comments] [--remove-hidden]", 2);
            }

            string inputPath = args[0];
            string? outputPath = null;
            string? labelName = null;
            var scrubOpt = new PrivacyScrubOptions();

            for (int i = 1; i < args.Length; i++)
            {
                switch (args[i])
                {
                    case "--out" or "-o" when i + 1 < args.Length:
                        outputPath = args[++i];
                        break;
                    case "--label" when i + 1 < args.Length:
                        labelName = args[++i];
                        break;
                    case "--remove-comments":
                        scrubOpt.RemoveComments = true;
                        scrubOpt.RemoveThreadedComments = true;
                        break;
                    case "--remove-hidden":
                        scrubOpt.RemoveHiddenSheets = true;
                        scrubOpt.RemoveHiddenRowsAndColumns = true;
                        break;
                    default:
                        return Fail(stderr, $"Unknown option '{args[i]}'.", 2);
                }
            }

            if (!File.Exists(inputPath))
            {
                return Fail(stderr, $"Input file not found: {inputPath}", 2);
            }
            if (string.IsNullOrWhiteSpace(outputPath))
            {
                return Fail(stderr, "Missing required --out <out.xlsx> argument.", 2);
            }

            try
            {
                SensitivityLabelOptions? labelOpt = !string.IsNullOrWhiteSpace(labelName)
                    ? new SensitivityLabelOptions { LabelName = labelName!.Trim() }
                    : null;

                DocumentPrivacyScrubber.ScrubFile(inputPath, outputPath!, scrubOpt, labelOpt);
                stdout.WriteLine($"Scrubbed: {outputPath}");
                return 0;
            }
            catch (Exception ex)
            {
                return Fail(stderr, $"Failed to scrub workbook: {ex.Message}", 1);
            }
        }

        private static int RunBatch(string[] args, TextWriter stdout, TextWriter stderr)
        {
            if (args.Length == 0)
            {
                return Fail(stderr, "Missing template path. Usage: jxls batch <template.xlsx> --data <array.json> --out <bundle.zip> [--parallel 4] [--name-field id]", 2);
            }

            string templatePath = args[0];
            string? dataPath = null;
            string? outputZip = null;
            string? nameField = null;
            int parallel = Math.Max(1, Environment.ProcessorCount);

            for (int i = 1; i < args.Length; i++)
            {
                switch (args[i])
                {
                    case "--data" when i + 1 < args.Length:
                        dataPath = args[++i];
                        break;
                    case "--out" or "-o" when i + 1 < args.Length:
                        outputZip = args[++i];
                        break;
                    case "--name-field" when i + 1 < args.Length:
                        nameField = args[++i];
                        break;
                    case "--parallel" or "-p" when i + 1 < args.Length:
                        if (!int.TryParse(args[++i], NumberStyles.Integer, CultureInfo.InvariantCulture, out parallel) || parallel < 1)
                        {
                            return Fail(stderr, "Invalid --parallel value. Expected a positive integer.", 2);
                        }
                        break;
                    default:
                        return Fail(stderr, $"Unknown option '{args[i]}'.", 2);
                }
            }

            if (!File.Exists(templatePath))
            {
                return Fail(stderr, $"Template file not found: {templatePath}", 2);
            }
            if (string.IsNullOrWhiteSpace(dataPath) || !File.Exists(dataPath))
            {
                return Fail(stderr, "Missing or invalid --data <array.json> file.", 2);
            }
            if (string.IsNullOrWhiteSpace(outputZip))
            {
                return Fail(stderr, "Missing required --out <bundle.zip> argument.", 2);
            }

            try
            {
                byte[] templateBytes = File.ReadAllBytes(templatePath);
                string rawJson = File.ReadAllText(dataPath);
                using var doc = JsonDocument.Parse(rawJson);
                if (doc.RootElement.ValueKind != JsonValueKind.Array)
                {
                    return Fail(stderr, "Batch --data JSON must be a top-level JSON array of record objects.", 2);
                }

                var records = new List<(int Index, string EntryName, string Json)>();
                var usedNames = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
                int idx = 0;
                foreach (var elem in doc.RootElement.EnumerateArray())
                {
                    idx++;
                    string entryName = $"item_{idx:D4}.xlsx";
                    if (!string.IsNullOrWhiteSpace(nameField) &&
                        elem.ValueKind == JsonValueKind.Object &&
                        elem.TryGetProperty(nameField!, out var prop))
                    {
                        string rawName = prop.ToString().Trim().Replace("..", "_");
                        if (!string.IsNullOrEmpty(rawName))
                        {
                            foreach (char bad in Path.GetInvalidFileNameChars()) rawName = rawName.Replace(bad, '_');
                            entryName = rawName.EndsWith(".xlsx", StringComparison.OrdinalIgnoreCase) ? rawName : rawName + ".xlsx";
                        }
                    }
                    if (!usedNames.Add(entryName))
                    {
                        string stem = Path.GetFileNameWithoutExtension(entryName);
                        int dup = 2;
                        while (!usedNames.Add($"{stem}_{dup}.xlsx")) dup++;
                        entryName = $"{stem}_{dup}.xlsx";
                    }
                    records.Add((idx, entryName, elem.GetRawText()));
                }

                var rendered = new ConcurrentDictionary<int, (string Name, byte[] Bytes)>();
                Parallel.ForEach(
                    records,
                    new ParallelOptions { MaxDegreeOfParallelism = parallel },
                    rec =>
                    {
                        var ctx = JsonContextExtensions.ParseJsonObject(rec.Json);
                        using var tplMs = new MemoryStream(templateBytes, writable: false);
                        using var outMs = new MemoryStream();
                        JxlsNpoiTemplateFillerBuilder.NewInstance()
                            .WithTemplate(tplMs)
                            .BuildAndFill(ctx, new JxlsOutputStream(outMs));
                        rendered[rec.Index] = (rec.EntryName, outMs.ToArray());
                    });

                using (var fs = File.Create(outputZip!))
                using (var zip = new ZipArchive(fs, ZipArchiveMode.Create))
                {
                    foreach (var kvp in rendered.OrderBy(k => k.Key))
                    {
                        var entry = zip.CreateEntry(kvp.Value.Name, CompressionLevel.Optimal);
                        using var es = entry.Open();
                        es.Write(kvp.Value.Bytes, 0, kvp.Value.Bytes.Length);
                    }
                }

                stdout.WriteLine($"Generated batch archive ({rendered.Count} files): {outputZip}");
                return 0;
            }
            catch (Exception ex)
            {
                return Fail(stderr, $"Failed to run batch generation: {ex.Message}", 1);
            }
        }

        private static int RunOptimize(string[] args, TextWriter stdout, TextWriter stderr)
        {
            if (args.Length == 0)
                return Fail(stderr, "Usage: jxls optimize <in.xlsx> --out <out.xlsx> [--json]", 2);

            string inputPath = args[0];
            string? outputPath = null;
            bool outputJson = false;

            for (int i = 1; i < args.Length; i++)
            {
                switch (args[i])
                {
                    case "--out" when i + 1 < args.Length:
                        outputPath = args[++i];
                        break;
                    case "--json":
                        outputJson = true;
                        break;
                    default:
                        return Fail(stderr, $"Unknown option '{args[i]}'.", 2);
                }
            }

            if (string.IsNullOrWhiteSpace(outputPath))
                return Fail(stderr, "Missing required --out <out.xlsx> option.", 2);
            if (!File.Exists(inputPath))
                return Fail(stderr, $"Input file not found: {inputPath}", 2);

            try
            {
                var report = JxlsWorkbookOptimizer.OptimizeFile(inputPath, outputPath!);
                if (outputJson)
                {
                    stdout.WriteLine(JsonSerializer.Serialize(new
                    {
                        originalBytes = report.OriginalBytes,
                        optimizedBytes = report.OptimizedBytes,
                        savedBytes = report.SavedBytes,
                        savedPercent = report.SavedPercent,
                        trimmedRows = report.TrimmedRows,
                        trimmedCells = report.TrimmedCells,
                        deduplicatedStrings = report.DeduplicatedStrings,
                        removedStyles = report.RemovedStyles,
                        removedParts = report.RemovedParts
                    }, new JsonSerializerOptions { WriteIndented = true }));
                }
                else
                {
                    stdout.WriteLine($"Optimized {inputPath} -> {outputPath}");
                    stdout.WriteLine($"Size: {report.OriginalBytes:N0} -> {report.OptimizedBytes:N0} bytes (saved {report.SavedPercent:F2}%)");
                    stdout.WriteLine($"Trimmed rows: {report.TrimmedRows}, cells: {report.TrimmedCells}, dedup strings: {report.DeduplicatedStrings}, pruned styles: {report.RemovedStyles}");
                }
                return 0;
            }
            catch (Exception ex)
            {
                return Fail(stderr, $"Failed to optimize workbook: {ex.Message}", 1);
            }
        }

        private static int RunMerge(string[] args, TextWriter stdout, TextWriter stderr)
        {
            if (args.Length < 3)
                return Fail(stderr, "Usage: jxls merge <base.xlsx> <ours.xlsx> <theirs.xlsx> --out <merged.xlsx> [--strategy mark|ours|theirs] [--no-audit] [--json|--markdown]", 2);

            string basePath = args[0];
            string oursPath = args[1];
            string theirsPath = args[2];
            string? outputPath = null;
            var options = new WorkbookMergeOptions();
            bool outputJson = false;
            bool outputMd = false;

            for (int i = 3; i < args.Length; i++)
            {
                switch (args[i])
                {
                    case "--out" when i + 1 < args.Length:
                        outputPath = args[++i];
                        break;
                    case "--strategy" when i + 1 < args.Length:
                        string s = args[++i].ToLowerInvariant();
                        options.ConflictStrategy = s switch
                        {
                            "ours" => MergeConflictStrategy.Ours,
                            "theirs" => MergeConflictStrategy.Theirs,
                            "mark" => MergeConflictStrategy.MarkConflict,
                            _ => throw new ArgumentException($"Unknown merge strategy '{s}'.")
                        };
                        break;
                    case "--no-audit":
                        options.IncludeAuditSheet = false;
                        break;
                    case "--json":
                        outputJson = true;
                        break;
                    case "--markdown":
                        outputMd = true;
                        break;
                    default:
                        return Fail(stderr, $"Unknown option '{args[i]}'.", 2);
                }
            }

            if (string.IsNullOrWhiteSpace(outputPath))
                return Fail(stderr, "Missing required --out <merged.xlsx> option.", 2);
            if (!File.Exists(basePath) || !File.Exists(oursPath) || !File.Exists(theirsPath))
                return Fail(stderr, "One or more input workbook files do not exist.", 2);

            try
            {
                var report = JxlsWorkbookMerger.MergeFiles(basePath, oursPath, theirsPath, outputPath!, options);
                if (outputJson) stdout.WriteLine(report.ToJson());
                else if (outputMd) stdout.WriteLine(report.ToMarkdown());
                else
                {
                    stdout.WriteLine($"Merged workbook written to: {outputPath}");
                    stdout.WriteLine($"Auto-merged (Ours): {report.AutoMergedFromOurs}, Auto-merged (Theirs): {report.AutoMergedFromTheirs}, Conflicts: {report.ConflictCount}");
                }
                return report.HasConflicts && options.ConflictStrategy == MergeConflictStrategy.MarkConflict ? 1 : 0;
            }
            catch (Exception ex)
            {
                return Fail(stderr, $"Failed to merge workbooks: {ex.Message}", 1);
            }
        }

        private static int RunReverse(string[] args, TextWriter stdout, TextWriter stderr)
        {
            if (args.Length == 0)
                return Fail(stderr, "Usage: jxls reverse <sample.xlsx> --out <template.xlsx> [--model <Model.cs>] [--json-out <sample.json>] [--items items] [--var item]", 2);

            string samplePath = args[0];
            string? outTemplate = null;
            string? modelPath = null;
            string? jsonOutPath = null;
            var options = new ReverseEngineerOptions();

            for (int i = 1; i < args.Length; i++)
            {
                switch (args[i])
                {
                    case "--out" when i + 1 < args.Length:
                        outTemplate = args[++i];
                        break;
                    case "--model" when i + 1 < args.Length:
                        modelPath = args[++i];
                        break;
                    case "--json-out" when i + 1 < args.Length:
                        jsonOutPath = args[++i];
                        break;
                    case "--items" when i + 1 < args.Length:
                        options.ItemsVariableName = args[++i];
                        break;
                    case "--var" when i + 1 < args.Length:
                        options.ItemVariableName = args[++i];
                        break;
                    default:
                        return Fail(stderr, $"Unknown option '{args[i]}'.", 2);
                }
            }

            if (string.IsNullOrWhiteSpace(outTemplate))
                return Fail(stderr, "Missing required --out <template.xlsx> option.", 2);
            if (!File.Exists(samplePath))
                return Fail(stderr, $"Sample file not found: {samplePath}", 2);

            try
            {
                var result = JxlsTemplateReverseEngineer.ReverseEngineerFile(samplePath, options);
                File.WriteAllBytes(outTemplate!, result.TemplateBytes);
                if (!string.IsNullOrWhiteSpace(modelPath))
                    File.WriteAllText(modelPath!, result.CSharpModelCode);
                if (!string.IsNullOrWhiteSpace(jsonOutPath))
                    File.WriteAllText(jsonOutPath!, result.SampleJson);

                stdout.WriteLine($"Reverse-engineered JXLS template written to: {outTemplate}");
                stdout.WriteLine($"Detected sheet '{result.SheetName}': header row {result.DetectedHeaderRow + 1}, data rows {result.DetectedDataStartRow + 1}..{result.DetectedDataEndRow + 1}, columns: {result.Columns.Count}");
                return 0;
            }
            catch (Exception ex)
            {
                return Fail(stderr, $"Failed to reverse-engineer template: {ex.Message}", 1);
            }
        }

        private static int RunRender(string[] args, TextWriter stdout, TextWriter stderr)
        {
            if (args.Length == 0)
            {
                return Fail(stderr, "Missing input file. Usage: jxls render <in.xlsx> --out <out.png> [--sheet Name] [--scale 1.0]", 2);
            }

            string inputPath = args[0];
            string? outPath = null;
            var options = new PngRasterOptions();

            for (int i = 1; i < args.Length; i++)
            {
                switch (args[i])
                {
                    case "--out" when i + 1 < args.Length:
                        outPath = args[++i];
                        break;
                    case "--sheet" when i + 1 < args.Length:
                        options.SheetName = args[++i];
                        break;
                    case "--scale" when i + 1 < args.Length:
                        if (float.TryParse(args[++i], NumberStyles.Float, CultureInfo.InvariantCulture, out float sc) && sc > 0f)
                            options.Scale = sc;
                        break;
                    case "--no-gridlines":
                        options.ShowGridlines = false;
                        break;
                    default:
                        return Fail(stderr, $"Unknown option '{args[i]}'.", 2);
                }
            }

            if (string.IsNullOrWhiteSpace(outPath))
                return Fail(stderr, "Missing required --out <out.png> option.", 2);
            if (!File.Exists(inputPath))
                return Fail(stderr, $"Input file not found: {inputPath}", 2);

            try
            {
                using var fs = File.OpenRead(inputPath);
                byte[] png = NpoiPngRasterizer.RenderToPng(fs, options);
                string? dir = Path.GetDirectoryName(outPath);
                if (!string.IsNullOrEmpty(dir) && !Directory.Exists(dir)) Directory.CreateDirectory(dir);
                File.WriteAllBytes(outPath!, png);
                stdout.WriteLine($"Rendered PNG ({png.Length:N0} bytes) written to: {outPath}");
                return 0;
            }
            catch (Exception ex)
            {
                return Fail(stderr, $"Failed to render PNG: {ex.Message}", 1);
            }
        }

        private static void PrintUsage(TextWriter stdout)
        {
            stdout.WriteLine("Jxls.Net CLI — Validate, fill, diff, merge, optimize, reverse, render, scaffold, audit, scrub, and batch-generate JXLS Excel templates.");
            stdout.WriteLine();
            stdout.WriteLine("Usage:");
            stdout.WriteLine("  jxls validate <template.xlsx> [--data sample.json] [--extra-commands qr,barcode] [--json] [--allow-no-area]");
            stdout.WriteLine("  jxls fill <template.xlsx> --data <data.json> --out <output.xlsx|html|csv|json|md|svg|ods> [--format ...] [--interactive]");
            stdout.WriteLine("  jxls diff <expected.xlsx> <actual.xlsx> [--ignore-styles] [--ignore-formulas] [--ignore-merges] [--tolerance 0.001] [--json|--markdown]");
            stdout.WriteLine("  jxls optimize <in.xlsx> --out <out.xlsx> [--json]");
            stdout.WriteLine("  jxls merge <base.xlsx> <ours.xlsx> <theirs.xlsx> --out <merged.xlsx> [--strategy mark|ours|theirs] [--no-audit] [--json|--markdown]");
            stdout.WriteLine("  jxls reverse <sample.xlsx> --out <template.xlsx> [--model <Model.cs>] [--json-out <sample.json>] [--items items] [--var item]");
            stdout.WriteLine("  jxls render <in.xlsx> --out <out.png> [--sheet Name] [--scale 1.0] [--no-gridlines]");
            stdout.WriteLine("  jxls scaffold <template.xlsx> [--lang csharp|json-schema|sample-json] [--namespace MyApp.Models] [--root ReportContext] [--out path]");
            stdout.WriteLine("  jxls audit <file.xlsx> [--json]");
            stdout.WriteLine("  jxls scrub <in.xlsx> --out <out.xlsx> [--label Confidential] [--remove-comments] [--remove-hidden]");
            stdout.WriteLine("  jxls batch <template.xlsx> --data <array.json> --out <bundle.zip> [--parallel 4] [--name-field id]");
            stdout.WriteLine("  jxls --version | --help");
        }

        private static int Fail(TextWriter stderr, string message, int exitCode)
        {
            stderr.WriteLine(message);
            return exitCode;
        }
    }
}
