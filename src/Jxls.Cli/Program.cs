using System;
using System.Globalization;
using System.IO;
using System.Linq;
using System.Reflection;
using System.Text.Json;
using Jxls.Common;
using Jxls.Npoi.Diff;
using Jxls.Npoi.Export;
using Jxls.Npoi.Template;
using Jxls.Transform.Npoi;
using Jxls.Validation.Npoi;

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
                        File.WriteAllText(outputPath, builder.BuildAndFillToHtml(data), System.Text.Encoding.UTF8);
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
                    case "xlsx" or "xls" or "":
                        builder.BuildAndFill(data, outputPath);
                        break;
                    default:
                        return Fail(stderr, $"Unsupported --format '{resolvedFormat}'. Supported: xlsx, html, csv, json, md, svg.", 2);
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

        private static void PrintUsage(TextWriter stdout)
        {
            stdout.WriteLine("Jxls.Net CLI — Validate, fill, diff, and scaffold JXLS Excel templates.");
            stdout.WriteLine();
            stdout.WriteLine("Usage:");
            stdout.WriteLine("  jxls validate <template.xlsx> [--data sample.json] [--extra-commands qr,barcode] [--json] [--allow-no-area]");
            stdout.WriteLine("  jxls fill <template.xlsx> --data <data.json> --out <output.xlsx|html|csv|json|md> [--format xlsx|html|csv|json|md]");
            stdout.WriteLine("  jxls diff <expected.xlsx> <actual.xlsx> [--ignore-styles] [--ignore-formulas] [--ignore-merges] [--tolerance 0.001] [--json|--markdown]");
            stdout.WriteLine("  jxls scaffold <template.xlsx> [--lang csharp|json-schema|sample-json] [--namespace MyApp.Models] [--root ReportContext] [--out path]");
            stdout.WriteLine("  jxls --version | --help");
        }

        private static int Fail(TextWriter stderr, string message, int exitCode)
        {
            stderr.WriteLine(message);
            return exitCode;
        }
    }
}
