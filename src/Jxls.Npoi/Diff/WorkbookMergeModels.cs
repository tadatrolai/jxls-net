using System;
using System.Collections.Generic;
using System.Globalization;
using System.Text;

namespace Jxls.Npoi.Diff
{
    /// <summary>
    /// Strategy used when both <c>ours</c> and <c>theirs</c> modified the same cell differently relative to <c>base</c>.
    /// </summary>
    public enum MergeConflictStrategy
    {
        /// <summary>
        /// Keeps <c>ours</c> value, highlights the cell in orange, and attaches a comment showing Base, Ours, and Theirs values.
        /// </summary>
        MarkConflict,

        /// <summary>
        /// Automatically resolves conflicts in favor of <c>ours</c>.
        /// </summary>
        Ours,

        /// <summary>
        /// Automatically resolves conflicts in favor of <c>theirs</c>.
        /// </summary>
        Theirs
    }

    /// <summary>
    /// Configuration options for <see cref="JxlsWorkbookMerger"/>.
    /// </summary>
    public sealed class WorkbookMergeOptions
    {
        public MergeConflictStrategy ConflictStrategy { get; set; } = MergeConflictStrategy.MarkConflict;
        public bool IncludeAuditSheet { get; set; } = true;
        public string AuditSheetName { get; set; } = "_MergeAudit";
        public double NumericTolerance { get; set; } = 1e-9;
        public string ConflictAuthor { get; set; } = "Jxls.Net Merge";
    }

    /// <summary>
    /// Describes a single 3-way merge conflict on a worksheet cell.
    /// </summary>
    public sealed class MergeConflict
    {
        public string SheetName { get; }
        public string CellAddress { get; }
        public string? BaseValue { get; }
        public string? OursValue { get; }
        public string? TheirsValue { get; }
        public string Resolution { get; }

        public MergeConflict(
            string sheetName,
            string cellAddress,
            string? baseValue,
            string? oursValue,
            string? theirsValue,
            string resolution)
        {
            SheetName = sheetName;
            CellAddress = cellAddress;
            BaseValue = baseValue;
            OursValue = oursValue;
            TheirsValue = theirsValue;
            Resolution = resolution;
        }
    }

    /// <summary>
    /// Audit record of an auto-merged edit or conflict during a 3-way workbook merge.
    /// </summary>
    public sealed class MergeChangeEntry
    {
        public string SheetName { get; }
        public string CellAddress { get; }
        public string Status { get; }
        public string? BaseValue { get; }
        public string? OursValue { get; }
        public string? TheirsValue { get; }
        public string? FinalValue { get; }

        public MergeChangeEntry(
            string sheetName,
            string cellAddress,
            string status,
            string? baseValue,
            string? oursValue,
            string? theirsValue,
            string? finalValue)
        {
            SheetName = sheetName;
            CellAddress = cellAddress;
            Status = status;
            BaseValue = baseValue;
            OursValue = oursValue;
            TheirsValue = theirsValue;
            FinalValue = finalValue;
        }
    }

    /// <summary>
    /// Summary and audit trail produced by <see cref="JxlsWorkbookMerger"/>.
    /// </summary>
    public sealed class WorkbookMergeReport
    {
        public int AutoMergedFromOurs { get; set; }
        public int AutoMergedFromTheirs { get; set; }
        public List<MergeConflict> Conflicts { get; } = new List<MergeConflict>();
        public List<MergeChangeEntry> Changes { get; } = new List<MergeChangeEntry>();

        public int ConflictCount => Conflicts.Count;
        public bool HasConflicts => Conflicts.Count > 0;

        public string ToMarkdown()
        {
            var sb = new StringBuilder(1024);
            sb.AppendLine("# Workbook 3-Way Merge Report");
            sb.AppendLine();
            sb.AppendLine($"- **Auto-merged (Ours):** {AutoMergedFromOurs}");
            sb.AppendLine($"- **Auto-merged (Theirs):** {AutoMergedFromTheirs}");
            sb.AppendLine($"- **Conflicts:** {ConflictCount}");
            sb.AppendLine();

            if (Changes.Count > 0)
            {
                sb.AppendLine("| Sheet | Cell | Status | Base | Ours | Theirs | Final |");
                sb.AppendLine("|---|---|---|---|---|---|---|");
                foreach (var c in Changes)
                {
                    sb.Append("| ").Append(EscapeMd(c.SheetName))
                      .Append(" | ").Append(EscapeMd(c.CellAddress))
                      .Append(" | ").Append(EscapeMd(c.Status))
                      .Append(" | ").Append(EscapeMd(c.BaseValue))
                      .Append(" | ").Append(EscapeMd(c.OursValue))
                      .Append(" | ").Append(EscapeMd(c.TheirsValue))
                      .Append(" | ").Append(EscapeMd(c.FinalValue))
                      .AppendLine(" |");
                }
            }

            return sb.ToString();
        }

        public string ToJson()
        {
            var sb = new StringBuilder(1024);
            sb.Append('{');
            sb.Append("\"autoMergedFromOurs\":").Append(AutoMergedFromOurs.ToString(CultureInfo.InvariantCulture)).Append(',');
            sb.Append("\"autoMergedFromTheirs\":").Append(AutoMergedFromTheirs.ToString(CultureInfo.InvariantCulture)).Append(',');
            sb.Append("\"conflictCount\":").Append(ConflictCount.ToString(CultureInfo.InvariantCulture)).Append(',');
            sb.Append("\"hasConflicts\":").Append(HasConflicts ? "true" : "false").Append(',');
            sb.Append("\"conflicts\":[");
            for (int i = 0; i < Conflicts.Count; i++)
            {
                if (i > 0) sb.Append(',');
                var c = Conflicts[i];
                sb.Append('{');
                AppendJsonProp(sb, "sheet", c.SheetName, true);
                AppendJsonProp(sb, "cell", c.CellAddress, false);
                AppendJsonProp(sb, "base", c.BaseValue, false);
                AppendJsonProp(sb, "ours", c.OursValue, false);
                AppendJsonProp(sb, "theirs", c.TheirsValue, false);
                AppendJsonProp(sb, "resolution", c.Resolution, false);
                sb.Append('}');
            }
            sb.Append("]}");
            return sb.ToString();
        }

        private static string EscapeMd(string? value)
            => string.IsNullOrEmpty(value) ? "" : value!.Replace("|", "\\|").Replace("\r", " ").Replace("\n", " ");

        private static void AppendJsonProp(StringBuilder sb, string key, string? value, bool first)
        {
            if (!first) sb.Append(',');
            sb.Append('"').Append(key).Append("\":");
            if (value == null)
            {
                sb.Append("null");
                return;
            }
            sb.Append('"');
            foreach (char ch in value)
            {
                switch (ch)
                {
                    case '"': sb.Append("\\\""); break;
                    case '\\': sb.Append("\\\\"); break;
                    case '\r': sb.Append("\\r"); break;
                    case '\n': sb.Append("\\n"); break;
                    case '\t': sb.Append("\\t"); break;
                    default:
                        if (ch < 0x20) sb.Append("\\u").Append(((int)ch).ToString("x4", CultureInfo.InvariantCulture));
                        else sb.Append(ch);
                        break;
                }
            }
            sb.Append('"');
        }
    }
}
