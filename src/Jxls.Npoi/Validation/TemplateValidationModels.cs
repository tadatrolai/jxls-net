using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;

namespace Jxls.Validation.Npoi
{
    /// <summary>
    /// Severity level of a template validation diagnostic.
    /// </summary>
    public enum TemplateValidationSeverity
    {
        /// <summary>Non-fatal issue or best-practice warning.</summary>
        Warning,
        /// <summary>Fatal issue that will prevent or corrupt template processing.</summary>
        Error
    }

    /// <summary>
    /// Represents a single diagnostic issue discovered while validating a JXLS Excel template.
    /// </summary>
    public sealed class TemplateValidationIssue
    {
        public TemplateValidationSeverity Severity { get; }
        public string Code { get; }
        public string? SheetName { get; }
        public string? CellRef { get; }
        public string Message { get; }

        public TemplateValidationIssue(
            TemplateValidationSeverity severity,
            string code,
            string message,
            string? sheetName = null,
            string? cellRef = null)
        {
            Severity = severity;
            Code = code ?? throw new ArgumentNullException(nameof(code));
            Message = message ?? throw new ArgumentNullException(nameof(message));
            SheetName = sheetName;
            CellRef = cellRef;
        }

        public override string ToString()
        {
            string location = string.IsNullOrEmpty(SheetName)
                ? (CellRef ?? "Workbook")
                : (string.IsNullOrEmpty(CellRef) ? SheetName! : $"{SheetName}!{CellRef}");
            return $"[{Severity.ToString().ToUpperInvariant()}] {Code} ({location}): {Message}";
        }
    }

    /// <summary>
    /// Result of validating a JXLS Excel template via <see cref="JxlsTemplateValidator"/>.
    /// </summary>
    public sealed class TemplateValidationResult
    {
        public IReadOnlyList<TemplateValidationIssue> Issues { get; }

        public int ErrorCount => Issues.Count(i => i.Severity == TemplateValidationSeverity.Error);

        public int WarningCount => Issues.Count(i => i.Severity == TemplateValidationSeverity.Warning);

        public bool IsValid => ErrorCount == 0;

        public TemplateValidationResult(IReadOnlyList<TemplateValidationIssue> issues)
        {
            Issues = issues ?? throw new ArgumentNullException(nameof(issues));
        }

        public override string ToString()
        {
            if (Issues.Count == 0)
            {
                return "Template is valid (0 errors, 0 warnings).";
            }

            var sb = new StringBuilder();
            sb.AppendLine($"Template validation finished: {ErrorCount} error(s), {WarningCount} warning(s).");
            foreach (var issue in Issues)
            {
                sb.AppendLine("  " + issue);
            }
            return sb.ToString().TrimEnd();
        }
    }

    /// <summary>
    /// Configuration options for <see cref="JxlsTemplateValidator"/>.
    /// </summary>
    public sealed class TemplateValidationOptions
    {
        /// <summary>
        /// Additional custom command names (without the <c>jx:</c> prefix) considered valid,
        /// e.g. <c>"qr"</c>, <c>"barcode"</c>, or application-specific commands.
        /// </summary>
        public ISet<string> AdditionalKnownCommands { get; } = new HashSet<string>(StringComparer.Ordinal);

        /// <summary>
        /// Expression opening delimiter. Defaults to <c>"${"</c>.
        /// </summary>
        public string ExpressionNotationBegin { get; set; } = "${";

        /// <summary>
        /// Expression closing delimiter. Defaults to <c>"}"</c>.
        /// </summary>
        public string ExpressionNotationEnd { get; set; } = "}";

        /// <summary>
        /// When <c>true</c> (default), reports an error (<c>JX002</c>) if no <c>jx:area</c> command is found.
        /// </summary>
        public bool RequireAtLeastOneArea { get; set; } = true;

        /// <summary>
        /// Optional JSON object payload used to perform a full dry-run template fill and catch
        /// runtime expression or missing-property errors (<c>JX008</c>).
        /// </summary>
        public string? SampleJsonData { get; set; }
    }
}
