using System;
using System.Text.RegularExpressions;
using Jxls.Builder;
using Jxls.Common;
using Jxls.Transform;
using Jxls.Transform.Npoi;
using NPOI.SS.UserModel;
using NPOI.SS.Util;

namespace Jxls.Npoi.Security
{
    /// <summary>
    /// Pre-write security sanitizer that enforces CWE-1236 Formula Injection protection
    /// and/or automatic PII redaction on string cells without disturbing legitimate formula cells.
    /// </summary>
    public sealed class SecuritySanitizationPreWriteAction : IPreWriteAction
    {
        private static readonly TimeSpan DefaultTimeout = TimeSpan.FromMilliseconds(200);

        private static readonly Regex EmailRegex = new(
            @"\b([A-Za-z0-9._%+-])([A-Za-z0-9._%+-]*)@([A-Za-z0-9.-]+\.[A-Za-z]{2,})\b",
            RegexOptions.Compiled, DefaultTimeout);

        private static readonly Regex CreditCardRegex = new(
            @"(?<!\d)(?:\d[ -]?){13,18}\d(?!\d)",
            RegexOptions.Compiled, DefaultTimeout);

        private static readonly Regex PhoneRegex = new(
            @"(?<!\d)(?:\+?\d{1,3}[\s.-]?)?(?:\(?\d{2,4}\)?[\s.-]?)?\d{3,4}[\s.-]?\d{3,4}(?!\d)",
            RegexOptions.Compiled, DefaultTimeout);

        private static readonly Regex NationalIdRegex = new(
            @"(?<!\d)(?:\d{3}-\d{2}-\d{4}|\d{12})(?!\d)",
            RegexOptions.Compiled, DefaultTimeout);

        private readonly FormulaInjectionOptions? _formulaOptions;
        private readonly PiiRedactionOptions? _piiOptions;

        public SecuritySanitizationPreWriteAction(
            FormulaInjectionOptions? formulaOptions = null,
            PiiRedactionOptions? piiOptions = null)
        {
            _formulaOptions = formulaOptions;
            _piiOptions = piiOptions;
        }

        public void PreWrite(ITransformer transformer, IPublicContext context)
        {
            if (transformer is not NpoiTransformer npoiTransformer || npoiTransformer.Workbook == null)
            {
                return;
            }

            SanitizeWorkbook(npoiTransformer.Workbook, _formulaOptions, _piiOptions);
        }

        public static void SanitizeWorkbook(
            IWorkbook workbook,
            FormulaInjectionOptions? formulaOptions = null,
            PiiRedactionOptions? piiOptions = null)
        {
            if (workbook == null) throw new ArgumentNullException(nameof(workbook));

            for (int s = 0; s < workbook.NumberOfSheets; s++)
            {
                ISheet sheet = workbook.GetSheetAt(s);
                bool applyFormula = formulaOptions != null &&
                                    formulaOptions.Mode != FormulaInjectionMode.None &&
                                    (formulaOptions.SheetNames.Count == 0 || formulaOptions.SheetNames.Contains(sheet.SheetName));
                bool applyPii = piiOptions != null &&
                                (piiOptions.SheetNames.Count == 0 || piiOptions.SheetNames.Contains(sheet.SheetName));

                if (!applyFormula && !applyPii) continue;

                int firstRow = Math.Max(0, sheet.FirstRowNum);
                int lastRow = sheet.LastRowNum;
                for (int r = firstRow; r <= lastRow; r++)
                {
                    IRow? row = sheet.GetRow(r);
                    if (row == null) continue;

                    int firstCol = Math.Max(0, (int)row.FirstCellNum);
                    int lastCol = row.LastCellNum;
                    for (int c = firstCol; c < lastCol; c++)
                    {
                        ICell? cell = row.GetCell(c);
                        // CRITICAL: Only inspect CellType.String. Never alter legitimate template CellType.Formula cells!
                        if (cell == null || cell.CellType != CellType.String) continue;

                        string original = cell.StringCellValue ?? string.Empty;
                        if (original.Length == 0) continue;

                        string updated = original;
                        string cellRef = new CellReference(r, c).FormatAsString();

                        if (applyPii && piiOptions != null)
                        {
                            updated = RedactPii(updated, piiOptions, sheet.SheetName, cellRef);
                        }

                        if (applyFormula && formulaOptions != null)
                        {
                            updated = SanitizeFormulaInjection(updated, formulaOptions, sheet.SheetName, cellRef);
                        }

                        if (!string.Equals(updated, original, StringComparison.Ordinal))
                        {
                            cell.SetCellValue(updated);
                        }
                    }
                }
            }
        }

        /// <summary>
        /// Sanitizes a single string value against CWE-1236 Formula Injection (reusable for Excel cells &amp; CSV/HTML exports).
        /// </summary>
        public static string SanitizeFormulaInjection(
            string value,
            FormulaInjectionOptions options,
            string sheetName = "",
            string cellRef = "")
        {
            if (string.IsNullOrEmpty(value) || options.Mode == FormulaInjectionMode.None)
            {
                return value;
            }

            if (!IsFormulaInjectionPayload(value, options))
            {
                return value;
            }

            options.OnDetection?.Invoke(new SecurityAuditEvent("FormulaInjection", options.Mode.ToString(), sheetName, cellRef));

            switch (options.Mode)
            {
                case FormulaInjectionMode.EscapeWithSingleQuote:
                    return "'" + value;

                case FormulaInjectionMode.StripLeadingTriggers:
                    int idx = 0;
                    while (idx < value.Length && (char.IsWhiteSpace(value[idx]) || options.TriggerCharacters.Contains(value[idx])))
                    {
                        if (options.TriggerCharacters.Contains(value[idx]) || value[idx] == '\t' || value[idx] == '\r')
                        {
                            idx++;
                        }
                        else if (char.IsWhiteSpace(value[idx]))
                        {
                            idx++;
                        }
                        else
                        {
                            break;
                        }
                    }
                    return idx >= value.Length ? string.Empty : value.Substring(idx);

                case FormulaInjectionMode.ThrowOnDetection:
                    throw new JxlsSecurityException(
                        sheetName,
                        cellRef,
                        $"Potential Excel/CSV formula injection detected at {sheetName}!{cellRef}.");

                default:
                    return value;
            }
        }

        public static bool IsFormulaInjectionPayload(string value, FormulaInjectionOptions options)
        {
            if (string.IsNullOrEmpty(value)) return false;

            // Check first char immediately (catches leading \t or \r)
            if (options.TriggerCharacters.Contains(value[0]))
            {
                return true;
            }

            // Also catch leading spaces followed by a formula trigger (e.g. "  =CMD|...")
            for (int i = 0; i < value.Length; i++)
            {
                char ch = value[i];
                if (ch == ' ') continue;
                return options.TriggerCharacters.Contains(ch);
            }

            return false;
        }

        public static string RedactPii(string value, PiiRedactionOptions options, string sheetName = "", string cellRef = "")
        {
            if (string.IsNullOrEmpty(value)) return value;
            string current = value;

            if (options.RedactEmails)
            {
                current = ApplyRegex(current, EmailRegex, m =>
                {
                    string first = m.Groups[1].Value;
                    string domain = m.Groups[3].Value;
                    return $"{first}{new string(options.MaskChar, 3)}@{domain}";
                }, "Email", options, sheetName, cellRef);
            }

            if (options.RedactCreditCards)
            {
                current = ApplyRegex(current, CreditCardRegex, m =>
                    MaskTokenPreservingLast(m.Value, options.MaskChar, options.PreserveLastChars),
                    "CreditCard", options, sheetName, cellRef);
            }

            if (options.RedactNationalIds)
            {
                current = ApplyRegex(current, NationalIdRegex, m =>
                    MaskTokenPreservingLast(m.Value, options.MaskChar, options.PreserveLastChars),
                    "NationalId", options, sheetName, cellRef);
            }

            if (options.RedactPhones)
            {
                current = ApplyRegex(current, PhoneRegex, m =>
                {
                    int digits = CountDigits(m.Value);
                    if (digits < 9 || digits > 15) return m.Value;
                    return MaskTokenPreservingLast(m.Value, options.MaskChar, options.PreserveLastChars);
                }, "Phone", options, sheetName, cellRef);
            }

            foreach (var kv in options.CustomRules)
            {
                current = ApplyRegex(current, kv.Value.Pattern, kv.Value.Replacer, kv.Key, options, sheetName, cellRef);
            }

            return current;
        }

        private static string ApplyRegex(
            string input,
            Regex regex,
            Func<Match, string> replacer,
            string ruleName,
            PiiRedactionOptions options,
            string sheetName,
            string cellRef)
        {
            try
            {
                bool matched = false;
                string result = regex.Replace(input, m =>
                {
                    string rep = replacer(m);
                    if (!string.Equals(rep, m.Value, StringComparison.Ordinal))
                    {
                        matched = true;
                    }
                    return rep;
                });

                if (matched)
                {
                    options.OnRedaction?.Invoke(new SecurityAuditEvent("PiiRedaction", ruleName, sheetName, cellRef));
                }
                return result;
            }
            catch (RegexMatchTimeoutException)
            {
                return input;
            }
        }

        private static string MaskTokenPreservingLast(string raw, char maskChar, int preserveLast)
        {
            int totalDigits = CountDigits(raw);
            int toMask = Math.Max(0, totalDigits - Math.Max(0, preserveLast));
            var chars = raw.ToCharArray();
            int masked = 0;
            for (int i = 0; i < chars.Length && masked < toMask; i++)
            {
                if (char.IsDigit(chars[i]))
                {
                    chars[i] = maskChar;
                    masked++;
                }
            }
            return new string(chars);
        }

        private static int CountDigits(string s)
        {
            int count = 0;
            for (int i = 0; i < s.Length; i++)
            {
                if (char.IsDigit(s[i])) count++;
            }
            return count;
        }
    }
}
