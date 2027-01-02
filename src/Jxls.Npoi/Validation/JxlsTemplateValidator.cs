using System;
using System.Collections.Generic;
using System.IO;
using System.Text.RegularExpressions;
using Jxls.Builder;
using Jxls.Builder.Xls;
using Jxls.Command;
using Jxls.Command.Npoi;
using Jxls.Common;
using Jxls.Transform.Npoi;
using Jxls.Util;
using NPOI.SS.UserModel;
using NPOI.SS.Util;

namespace Jxls.Validation.Npoi
{
    /// <summary>
    /// Static and dry-run validator/linter for JXLS Excel templates (<c>.xlsx</c> / <c>.xls</c>).
    /// Designed for CI/CD pipelines, unit tests, and pre-flight validation before runtime filling.
    /// </summary>
    public static class JxlsTemplateValidator
    {
        private const string AttrRegex = "\\s*\\w+\\s*=\\s*([\"|'\u201C\u201D\u201E\u201F\u2033\u2036\u2018\u2019\u201A\u201B\u2032\u2035])(?:(?!\\1).)*\\1";
        private static readonly Regex AttrRegexPattern = new(AttrRegex, RegexOptions.Compiled);
        private static readonly Regex SimpleCellRefRegex = new(@"^('?[^'!]+'?!)?\$?[A-Za-z]{1,3}\$?[0-9]{1,7}$", RegexOptions.Compiled);

        private static readonly HashSet<string> BuiltInCommands = new(StringComparer.Ordinal)
        {
            EachCommand.CommandName,
            IfCommand.CommandName,
            AreaCommand.CommandName,
            GridCommand.CommandName,
            UpdateCellCommand.CommandName,
            ImageCommand.CommandName,
            MergeCellsCommand.CommandName,
            AutoRowHeightCommand.CommandName,
            AreaColumnMergeCommand.CommandName,
            PageBreakCommand.CommandName,
            CommentCommand.CommandName,
            StyleCommand.CommandName,
            ValidationCommand.CommandName,
            SparklineCommand.CommandName,
            HtmlCommand.CommandName,
            ChartCommand.CommandName,
            FormatCommand.CommandName,
            TableCommand.CommandName,
            SlicerCommand.CommandName,
            CheckboxCommand.CommandName,
            PivotCommand.CommandName,
            LockCommand.CommandName,
            HyperlinkCommand.CommandName,
            ShapeCommand.CommandName,
            SubtotalCommand.CommandName,
            ThreadedCommentCommand.CommandName,
            FormControlCommand.CommandName
        };

        /// <summary>
        /// Validates a JXLS Excel template from a file path.
        /// </summary>
        public static TemplateValidationResult ValidateFile(string templatePath, TemplateValidationOptions? options = null)
        {
            if (string.IsNullOrWhiteSpace(templatePath))
            {
                throw new ArgumentException("Template path must not be null or empty.", nameof(templatePath));
            }

            using var fs = File.OpenRead(templatePath);
            return Validate(fs, options);
        }

        /// <summary>
        /// Validates a JXLS Excel template from a readable stream. Does not dispose the caller's stream.
        /// </summary>
        public static TemplateValidationResult Validate(Stream templateStream, TemplateValidationOptions? options = null)
        {
            if (templateStream == null)
            {
                throw new ArgumentNullException(nameof(templateStream));
            }

            options ??= new TemplateValidationOptions();
            var issues = new List<TemplateValidationIssue>();

            byte[] templateBytes;
            try
            {
                using var copy = new MemoryStream();
                if (templateStream.CanSeek)
                {
                    templateStream.Position = 0;
                }
                templateStream.CopyTo(copy);
                templateBytes = copy.ToArray();
            }
            catch (Exception ex)
            {
                issues.Add(new TemplateValidationIssue(
                    TemplateValidationSeverity.Error,
                    "JX001",
                    $"Failed to read template stream: {ex.Message}"));
                return new TemplateValidationResult(issues);
            }

            IWorkbook workbook;
            try
            {
                using var ms = new MemoryStream(templateBytes, writable: false);
                workbook = WorkbookFactory.Create(ms);
            }
            catch (Exception ex)
            {
                issues.Add(new TemplateValidationIssue(
                    TemplateValidationSeverity.Error,
                    "JX001",
                    $"Invalid or corrupted Excel workbook: {ex.Message}"));
                return new TemplateValidationResult(issues);
            }

            using (workbook)
            {
                var knownCommands = new HashSet<string>(BuiltInCommands, StringComparer.Ordinal);
                foreach (var cmd in options.AdditionalKnownCommands)
                {
                    if (!string.IsNullOrWhiteSpace(cmd))
                    {
                        knownCommands.Add(cmd.Trim());
                    }
                }

                int areaCount = 0;

                for (int s = 0; s < workbook.NumberOfSheets; s++)
                {
                    var sheet = workbook.GetSheetAt(s);
                    if (sheet == null)
                    {
                        continue;
                    }

                    string sheetName = sheet.SheetName;
                    ValidateSheetComments(sheet, sheetName, knownCommands, issues, ref areaCount);
                    ValidateSheetExpressions(sheet, sheetName, options, issues);
                }

                if (options.RequireAtLeastOneArea && areaCount == 0)
                {
                    issues.Add(new TemplateValidationIssue(
                        TemplateValidationSeverity.Error,
                        "JX002",
                        "No 'jx:area' command found in any sheet. At least one root jx:area is required."));
                }
            }

            // Optional dry-run fill with sample JSON data
            if (!string.IsNullOrWhiteSpace(options.SampleJsonData) && !HasErrors(issues))
            {
                RunDryRunValidation(templateBytes, options, issues);
            }

            return new TemplateValidationResult(issues);
        }

        private static void ValidateSheetComments(
            ISheet sheet,
            string sheetName,
            HashSet<string> knownCommands,
            List<TemplateValidationIssue> issues,
            ref int areaCount)
        {
            var comments = sheet.GetCellComments();
            if (comments == null || comments.Count == 0)
            {
                return;
            }

            foreach (var kvp in comments)
            {
                var addr = kvp.Key;
                var comment = kvp.Value;
                string? rawText = comment?.String?.String;
                if (string.IsNullOrWhiteSpace(rawText))
                {
                    continue;
                }

                string cellRefStr = new CellReference(addr.Row, addr.Column).FormatAsString();
                var lines = XlsCommentAreaBuilder.MultiLineSqlFeature
                    ? new LiteralsExtractor().Extract(rawText!)
                    : new List<string>(rawText!.Split('\n'));

                foreach (var rawLine in lines)
                {
                    string line = rawLine.Trim();
                    if (XlsCommentAreaBuilder.MultiLineSqlFeature)
                    {
                        line = line.Replace("\r\n", XlsCommentAreaBuilder.LineSeparator)
                                   .Replace("\r", XlsCommentAreaBuilder.LineSeparator)
                                   .Replace("\n", XlsCommentAreaBuilder.LineSeparator);
                    }

                    if (!XlsCommentAreaBuilder.IsCommandString(line))
                    {
                        continue;
                    }

                    int nameEndIndex = line.IndexOf('(', XlsCommentAreaBuilder.CommandPrefix.Length);
                    if (nameEndIndex < 0)
                    {
                        issues.Add(new TemplateValidationIssue(
                            TemplateValidationSeverity.Error,
                            "JX003",
                            $"Malformed command '{line}': missing opening '('.",
                            sheetName,
                            cellRefStr));
                        continue;
                    }

                    int paramsEndIndex = line.LastIndexOf(')');
                    if (paramsEndIndex < nameEndIndex)
                    {
                        issues.Add(new TemplateValidationIssue(
                            TemplateValidationSeverity.Error,
                            "JX003",
                            $"Malformed command '{line}': missing closing ')'.",
                            sheetName,
                            cellRefStr));
                        continue;
                    }

                    string commandName = line.Substring(
                        XlsCommentAreaBuilder.CommandPrefix.Length,
                        nameEndIndex - XlsCommentAreaBuilder.CommandPrefix.Length).Trim();

                    if (string.IsNullOrEmpty(commandName) || !knownCommands.Contains(commandName))
                    {
                        issues.Add(new TemplateValidationIssue(
                            TemplateValidationSeverity.Error,
                            "JX004",
                            $"Unknown JXLS command 'jx:{commandName}'. Register custom commands via AdditionalKnownCommands if intentional.",
                            sheetName,
                            cellRefStr));
                        continue;
                    }

                    if (string.Equals(commandName, AreaCommand.CommandName, StringComparison.Ordinal))
                    {
                        areaCount++;
                    }

                    string attrString = line.Substring(nameEndIndex + 1, paramsEndIndex - nameEndIndex - 1).Trim();
                    if (HasUnclosedQuote(attrString))
                    {
                        issues.Add(new TemplateValidationIssue(
                            TemplateValidationSeverity.Error,
                            "JX003",
                            $"Malformed attributes in 'jx:{commandName}': unclosed quote detected.",
                            sheetName,
                            cellRefStr));
                        continue;
                    }

                    var attrMap = ParseAttributes(attrString);
                    if (!attrMap.TryGetValue("lastCell", out var lastCellStr) || string.IsNullOrWhiteSpace(lastCellStr))
                    {
                        issues.Add(new TemplateValidationIssue(
                            TemplateValidationSeverity.Error,
                            "JX005",
                            $"Command 'jx:{commandName}' is missing required attribute 'lastCell'.",
                            sheetName,
                            cellRefStr));
                        continue;
                    }

                    ValidateLastCell(commandName, lastCellStr.Trim(), addr.Row, addr.Column, sheetName, cellRefStr, issues);
                }
            }
        }

        private static void ValidateLastCell(
            string commandName,
            string lastCellStr,
            int startRow,
            int startCol,
            string sheetName,
            string startCellRef,
            List<TemplateValidationIssue> issues)
        {
            if (!SimpleCellRefRegex.IsMatch(lastCellStr))
            {
                issues.Add(new TemplateValidationIssue(
                    TemplateValidationSeverity.Error,
                    "JX005",
                    $"Command 'jx:{commandName}' has invalid lastCell reference '{lastCellStr}'.",
                    sheetName,
                    startCellRef));
                return;
            }

            try
            {
                var lastCell = new CellRef(lastCellStr);
                if (lastCell.Row < 0 || lastCell.Col < 0)
                {
                    issues.Add(new TemplateValidationIssue(
                        TemplateValidationSeverity.Error,
                        "JX005",
                        $"Command 'jx:{commandName}' has out-of-bounds lastCell '{lastCellStr}'.",
                        sheetName,
                        startCellRef));
                    return;
                }

                if (string.IsNullOrWhiteSpace(lastCell.SheetName) ||
                    string.Equals(lastCell.SheetName, sheetName, StringComparison.OrdinalIgnoreCase))
                {
                    if (lastCell.Row < startRow || lastCell.Col < startCol)
                    {
                        issues.Add(new TemplateValidationIssue(
                            TemplateValidationSeverity.Error,
                            "JX005",
                            $"Command 'jx:{commandName}' lastCell '{lastCellStr}' is before start cell '{startCellRef}'.",
                            sheetName,
                            startCellRef));
                    }
                }
            }
            catch (Exception ex)
            {
                issues.Add(new TemplateValidationIssue(
                    TemplateValidationSeverity.Error,
                    "JX005",
                    $"Command 'jx:{commandName}' has invalid lastCell '{lastCellStr}': {ex.Message}",
                    sheetName,
                    startCellRef));
            }
        }

        private static void ValidateSheetExpressions(
            ISheet sheet,
            string sheetName,
            TemplateValidationOptions options,
            List<TemplateValidationIssue> issues)
        {
            string begin = options.ExpressionNotationBegin;
            string end = options.ExpressionNotationEnd;
            if (string.IsNullOrEmpty(begin) || string.IsNullOrEmpty(end))
            {
                return;
            }

            for (int r = sheet.FirstRowNum; r <= sheet.LastRowNum; r++)
            {
                var row = sheet.GetRow(r);
                if (row == null)
                {
                    continue;
                }

                int firstCell = row.FirstCellNum;
                int lastCell = row.LastCellNum;
                if (firstCell < 0 || lastCell <= firstCell)
                {
                    continue;
                }

                for (int c = firstCell; c < lastCell; c++)
                {
                    var cell = row.GetCell(c);
                    if (cell == null || cell.CellType != CellType.String)
                    {
                        continue;
                    }

                    string text = cell.StringCellValue;
                    if (string.IsNullOrEmpty(text) || text.IndexOf(begin, StringComparison.Ordinal) < 0)
                    {
                        continue;
                    }

                    string cellRefStr = new CellReference(r, c).FormatAsString();
                    int pos = 0;
                    while (pos < text.Length)
                    {
                        int startIdx = text.IndexOf(begin, pos, StringComparison.Ordinal);
                        if (startIdx < 0)
                        {
                            break;
                        }

                        int exprStart = startIdx + begin.Length;
                        int endIdx = text.IndexOf(end, exprStart, StringComparison.Ordinal);
                        if (endIdx < 0)
                        {
                            issues.Add(new TemplateValidationIssue(
                                TemplateValidationSeverity.Error,
                                "JX006",
                                $"Unclosed expression starting with '{begin}' in cell text \"{text}\".",
                                sheetName,
                                cellRefStr));
                            break;
                        }

                        string exprBody = text.Substring(exprStart, endIdx - exprStart);
                        if (string.IsNullOrWhiteSpace(exprBody))
                        {
                            issues.Add(new TemplateValidationIssue(
                                TemplateValidationSeverity.Warning,
                                "JX007",
                                $"Empty expression '{begin}{end}' found in cell.",
                                sheetName,
                                cellRefStr));
                        }

                        pos = endIdx + end.Length;
                    }
                }
            }
        }

        private static void RunDryRunValidation(
            byte[] templateBytes,
            TemplateValidationOptions options,
            List<TemplateValidationIssue> issues)
        {
            IDictionary<string, object?> data;
            try
            {
                data = JsonContextExtensions.ParseJsonObject(options.SampleJsonData!);
            }
            catch (Exception ex)
            {
                issues.Add(new TemplateValidationIssue(
                    TemplateValidationSeverity.Error,
                    "JX008",
                    $"Invalid sample JSON data: {ex.Message}"));
                return;
            }

            try
            {
                using var templateMs = new MemoryStream(templateBytes, writable: false);
                using var outputMs = new MemoryStream();

                JxlsNpoiTemplateFillerBuilder.NewInstance()
                    .WithTemplate(templateMs)
                    .WithExpressionNotation(options.ExpressionNotationBegin, options.ExpressionNotationEnd)
                    .WithExceptionThrower()
                    .BuildAndFill(data, new JxlsOutputStream(outputMs));
            }
            catch (Exception ex)
            {
                issues.Add(new TemplateValidationIssue(
                    TemplateValidationSeverity.Error,
                    "JX008",
                    $"Dry-run template fill failed: {ex.Message}"));
            }
        }

        private static bool HasUnclosedQuote(string attrString)
        {
            char? openQuote = null;
            for (int i = 0; i < attrString.Length; i++)
            {
                char ch = attrString[i];
                if (openQuote == null)
                {
                    if (ch == '"' || ch == '\'')
                    {
                        openQuote = ch;
                    }
                }
                else if (ch == openQuote.Value)
                {
                    openQuote = null;
                }
            }
            return openQuote != null;
        }

        private static Dictionary<string, string> ParseAttributes(string attrString)
        {
            var map = new Dictionary<string, string>(StringComparer.Ordinal);
            foreach (Match match in AttrRegexPattern.Matches(attrString))
            {
                string raw = match.Value;
                int eqIdx = raw.IndexOf('=');
                if (eqIdx <= 0)
                {
                    continue;
                }
                string name = raw.Substring(0, eqIdx).Trim();
                string valPart = raw.Substring(eqIdx + 1).Trim();
                if (valPart.Length >= 2)
                {
                    map[name] = valPart.Substring(1, valPart.Length - 2);
                }
            }
            return map;
        }

        private static bool HasErrors(List<TemplateValidationIssue> issues)
        {
            for (int i = 0; i < issues.Count; i++)
            {
                if (issues[i].Severity == TemplateValidationSeverity.Error)
                {
                    return true;
                }
            }
            return false;
        }
    }
}
