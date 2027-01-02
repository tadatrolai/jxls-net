using System;
using System.Collections.Generic;

namespace Jxls.Npoi.Security
{
    /// <summary>
    /// Strategy for neutralizing Excel/CSV Formula Injection (CWE-1236 / DDE payloads) in string cells.
    /// </summary>
    public enum FormulaInjectionMode
    {
        /// <summary>No formula injection sanitization.</summary>
        None = 0,
        /// <summary>Prefixes dangerous string values with a leading single quote (<c>'</c>).</summary>
        EscapeWithSingleQuote = 1,
        /// <summary>Strips leading formula trigger characters (<c>=</c>, <c>+</c>, <c>-</c>, <c>@</c>, tab, CR).</summary>
        StripLeadingTriggers = 2,
        /// <summary>Throws <see cref="JxlsSecurityException"/> when a potential formula injection payload is detected.</summary>
        ThrowOnDetection = 3
    }

    /// <summary>
    /// Configuration for CWE-1236 Excel/CSV Formula Injection protection.
    /// </summary>
    public sealed class FormulaInjectionOptions
    {
        public FormulaInjectionMode Mode { get; set; } = FormulaInjectionMode.EscapeWithSingleQuote;

        /// <summary>
        /// Characters considered dangerous when appearing at the start of a string cell (after optional leading whitespace).
        /// Defaults to OWASP CWE-1236 standard set: <c>=</c>, <c>+</c>, <c>-</c>, <c>@</c>, <c>\t</c>, <c>\r</c>.
        /// </summary>
        public HashSet<char> TriggerCharacters { get; } = new() { '=', '+', '-', '@', '\t', '\r' };

        /// <summary>
        /// Optional sheet filter. Empty means protect all sheets.
        /// </summary>
        public HashSet<string> SheetNames { get; } = new(StringComparer.OrdinalIgnoreCase);

        /// <summary>
        /// Optional audit callback invoked whenever a formula injection payload is detected and sanitized.
        /// </summary>
        public Action<SecurityAuditEvent>? OnDetection { get; set; }
    }

    /// <summary>
    /// Exception thrown when <see cref="FormulaInjectionMode.ThrowOnDetection"/> encounters a dangerous payload.
    /// </summary>
    public sealed class JxlsSecurityException : Exception
    {
        public string SheetName { get; }
        public string CellRef { get; }

        public JxlsSecurityException(string sheetName, string cellRef, string message)
            : base(message)
        {
            SheetName = sheetName;
            CellRef = cellRef;
        }
    }

    /// <summary>
    /// Audit record emitted when a cell is sanitized for Formula Injection or PII redaction.
    /// </summary>
    public sealed class SecurityAuditEvent
    {
        public string Category { get; }
        public string RuleName { get; }
        public string SheetName { get; }
        public string CellRef { get; }

        public SecurityAuditEvent(string category, string ruleName, string sheetName, string cellRef)
        {
            Category = category;
            RuleName = ruleName;
            SheetName = sheetName;
            CellRef = cellRef;
        }
    }
}
