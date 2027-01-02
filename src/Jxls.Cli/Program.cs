using System;
using System.IO;
using System.Linq;
using System.Reflection;
using System.Text.Json;
using Jxls.Common;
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

                JxlsNpoiTemplateFillerBuilder.NewInstance()
                    .WithTemplate(templatePath)
                    .BuildAndFill(data, outputPath);

                stdout.WriteLine($"Generated: {outputPath}");
                return 0;
            }
            catch (Exception ex)
            {
                return Fail(stderr, $"Failed to fill template: {ex.Message}", 1);
            }
        }

        private static void PrintUsage(TextWriter stdout)
        {
            stdout.WriteLine("Jxls.Net CLI — Validate and fill JXLS Excel templates.");
            stdout.WriteLine();
            stdout.WriteLine("Usage:");
            stdout.WriteLine("  jxls validate <template.xlsx> [--data sample.json] [--extra-commands qr,barcode] [--json] [--allow-no-area]");
            stdout.WriteLine("  jxls fill <template.xlsx> --data <data.json> --out <output.xlsx>");
            stdout.WriteLine("  jxls --version | --help");
        }

        private static int Fail(TextWriter stderr, string message, int exitCode)
        {
            stderr.WriteLine(message);
            return exitCode;
        }
    }
}
