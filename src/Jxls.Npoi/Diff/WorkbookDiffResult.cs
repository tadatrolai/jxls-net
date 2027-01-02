using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;

namespace Jxls.Npoi.Diff
{
    public enum WorkbookDiffKind
    {
        SheetAdded,
        SheetRemoved,
        ValueChanged,
        FormulaChanged,
        StyleChanged,
        MergedRegionAdded,
        MergedRegionRemoved
    }

    public sealed class WorkbookDiffOptions
    {
        /// <summary>Maximum allowed absolute difference for numeric cell values (default: <c>0.0</c>).</summary>
        public double NumericTolerance { get; set; }

        /// <summary>When <c>true</c>, skips cell style/font/number-format comparison.</summary>
        public bool IgnoreStyles { get; set; }

        /// <summary>When <c>true</c>, skips formula string comparison (still compares cached values).</summary>
        public bool IgnoreFormulas { get; set; }

        /// <summary>When <c>true</c>, skips merged cell region comparison.</summary>
        public bool IgnoreMergedRegions { get; set; }

        /// <summary>Worksheet names to exclude from comparison (case-insensitive).</summary>
        public HashSet<string> IgnoreSheetNames { get; } = new(StringComparer.OrdinalIgnoreCase);
    }

    public sealed class WorkbookDiffEntry
    {
        public WorkbookDiffKind Kind { get; }
        public string SheetName { get; }
        public string? CellRef { get; }
        public string? Expected { get; }
        public string? Actual { get; }
        public string Message { get; }

        public WorkbookDiffEntry(
            WorkbookDiffKind kind,
            string sheetName,
            string? cellRef,
            string? expected,
            string? actual,
            string message)
        {
            Kind = kind;
            SheetName = sheetName ?? string.Empty;
            CellRef = cellRef;
            Expected = expected;
            Actual = actual;
            Message = message ?? string.Empty;
        }

        public override string ToString()
            => $"[{Kind}] {SheetName}" +
               (string.IsNullOrEmpty(CellRef) ? string.Empty : $"!{CellRef}") +
               $": {Message}";
    }

    public sealed class WorkbookDiffResult
    {
        public IReadOnlyList<WorkbookDiffEntry> Differences { get; }
        public bool AreIdentical => Differences.Count == 0;

        public WorkbookDiffResult(IReadOnlyList<WorkbookDiffEntry> differences)
        {
            Differences = differences ?? Array.Empty<WorkbookDiffEntry>();
        }

        /// <summary>Formats the diff as a human-readable console summary.</summary>
        public string ToConsoleTable()
        {
            if (AreIdentical)
            {
                return "Workbooks are identical (0 differences).";
            }

            var sb = new StringBuilder();
            sb.AppendLine($"Found {Differences.Count} difference(s):");
            foreach (var d in Differences)
            {
                string loc = string.IsNullOrEmpty(d.CellRef) ? d.SheetName : $"{d.SheetName}!{d.CellRef}";
                sb.AppendLine($"  [{d.Kind}] {loc} — {d.Message}");
            }
            return sb.ToString().TrimEnd();
        }

        /// <summary>Formats the diff as a GitHub-Flavored Markdown table suitable for PR comments.</summary>
        public string ToMarkdown()
        {
            if (AreIdentical)
            {
                return "✅ **Workbooks are identical** (0 differences).";
            }

            var sb = new StringBuilder();
            sb.AppendLine($"❌ **Found {Differences.Count} workbook difference(s):**");
            sb.AppendLine();
            sb.AppendLine("| Kind | Location | Expected | Actual |");
            sb.AppendLine("| :--- | :--- | :--- | :--- |");
            foreach (var d in Differences)
            {
                string loc = string.IsNullOrEmpty(d.CellRef) ? d.SheetName : $"{d.SheetName}!{d.CellRef}";
                sb.Append("| ").Append(EscapeMd(d.Kind.ToString()))
                  .Append(" | ").Append(EscapeMd(loc))
                  .Append(" | ").Append(EscapeMd(d.Expected ?? ""))
                  .Append(" | ").Append(EscapeMd(d.Actual ?? ""))
                  .AppendLine(" |");
            }
            return sb.ToString().TrimEnd();
        }

        /// <summary>Formats the diff as a JSON string (compatible with both netstandard2.0 and net8.0 without extra dependencies).</summary>
        public string ToJson(bool indented = true)
        {
            var sb = new StringBuilder();
            string nl = indented ? Environment.NewLine : string.Empty;
            string ind1 = indented ? "  " : string.Empty;
            string ind2 = indented ? "    " : string.Empty;
            string ind3 = indented ? "      " : string.Empty;

            sb.Append('{').Append(nl);
            sb.Append(ind1).Append("\"areIdentical\": ").Append(AreIdentical ? "true" : "false").Append(',').Append(nl);
            sb.Append(ind1).Append("\"differenceCount\": ").Append(Differences.Count).Append(',').Append(nl);
            sb.Append(ind1).Append("\"differences\": [");
            if (Differences.Count > 0) sb.Append(nl);

            for (int i = 0; i < Differences.Count; i++)
            {
                var d = Differences[i];
                sb.Append(ind2).Append('{').Append(nl);
                sb.Append(ind3).Append("\"kind\": \"").Append(EscapeJson(d.Kind.ToString())).Append("\",").Append(nl);
                sb.Append(ind3).Append("\"sheet\": \"").Append(EscapeJson(d.SheetName)).Append("\",").Append(nl);
                sb.Append(ind3).Append("\"cell\": ").Append(d.CellRef == null ? "null" : $"\"{EscapeJson(d.CellRef)}\"").Append(',').Append(nl);
                sb.Append(ind3).Append("\"expected\": ").Append(d.Expected == null ? "null" : $"\"{EscapeJson(d.Expected)}\"").Append(',').Append(nl);
                sb.Append(ind3).Append("\"actual\": ").Append(d.Actual == null ? "null" : $"\"{EscapeJson(d.Actual)}\"").Append(',').Append(nl);
                sb.Append(ind3).Append("\"message\": \"").Append(EscapeJson(d.Message)).Append('"').Append(nl);
                sb.Append(ind2).Append('}');
                if (i < Differences.Count - 1) sb.Append(',');
                sb.Append(nl);
            }

            if (Differences.Count > 0) sb.Append(ind1);
            sb.Append(']').Append(nl);
            sb.Append('}');
            return sb.ToString();
        }

        private static string EscapeMd(string value)
            => value.Replace("|", "\\|").Replace("\r\n", "<br>").Replace("\n", "<br>");

        private static string EscapeJson(string value)
        {
            var sb = new StringBuilder(value.Length);
            foreach (char ch in value)
            {
                switch (ch)
                {
                    case '"': sb.Append("\\\""); break;
                    case '\\': sb.Append("\\\\"); break;
                    case '\b': sb.Append("\\b"); break;
                    case '\f': sb.Append("\\f"); break;
                    case '\n': sb.Append("\\n"); break;
                    case '\r': sb.Append("\\r"); break;
                    case '\t': sb.Append("\\t"); break;
                    default:
                        if (ch < 0x20) sb.Append("\\u").Append(((int)ch).ToString("x4"));
                        else sb.Append(ch);
                        break;
                }
            }
            return sb.ToString();
        }
    }
}
