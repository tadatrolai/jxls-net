using System;
using System.Collections.Generic;
using System.Text.RegularExpressions;

namespace Jxls.Npoi.Security
{
    /// <summary>
    /// Configuration for automatic PII (Personally Identifiable Information) redaction in string cells.
    /// </summary>
    public sealed class PiiRedactionOptions
    {
        /// <summary>Redact email addresses (e.g. <c>j***@bank.vn</c>).</summary>
        public bool RedactEmails { get; set; } = true;

        /// <summary>Redact phone numbers (VN/International 9–15 digit patterns).</summary>
        public bool RedactPhones { get; set; } = true;

        /// <summary>Redact 13–19 digit credit/debit card numbers (with optional spaces or hyphens).</summary>
        public bool RedactCreditCards { get; set; } = true;

        /// <summary>Redact 9-digit SSN-like (<c>123-45-6789</c>) or 12-digit national ID / CCCD numbers.</summary>
        public bool RedactNationalIds { get; set; } = false;

        /// <summary>Mask character used to replace redacted characters. Defaults to <c>*</c>.</summary>
        public char MaskChar { get; set; } = '*';

        /// <summary>Number of trailing characters to preserve on numeric/phone/card tokens. Defaults to <c>4</c>.</summary>
        public int PreserveLastChars { get; set; } = 4;

        /// <summary>Regex evaluation timeout to guarantee ReDoS immunity. Defaults to 200ms.</summary>
        public TimeSpan RegexTimeout { get; set; } = TimeSpan.FromMilliseconds(200);

        /// <summary>Optional custom named regex rules and replacement formatters.</summary>
        public Dictionary<string, (Regex Pattern, Func<Match, string> Replacer)> CustomRules { get; } =
            new(StringComparer.OrdinalIgnoreCase);

        /// <summary>Optional sheet filter. Empty means redact all sheets.</summary>
        public HashSet<string> SheetNames { get; } = new(StringComparer.OrdinalIgnoreCase);

        /// <summary>Optional audit callback invoked whenever a PII match is redacted.</summary>
        public Action<SecurityAuditEvent>? OnRedaction { get; set; }

        /// <summary>
        /// Adds a custom regex redaction rule with ReDoS timeout protection.
        /// </summary>
        public PiiRedactionOptions AddCustomRule(string ruleName, string pattern, string replacement = "***")
        {
            if (string.IsNullOrWhiteSpace(ruleName)) throw new ArgumentException("Rule name required.", nameof(ruleName));
            if (string.IsNullOrWhiteSpace(pattern)) throw new ArgumentException("Pattern required.", nameof(pattern));

            var regex = new Regex(pattern, RegexOptions.Compiled, RegexTimeout);
            CustomRules[ruleName] = (regex, _ => replacement);
            return this;
        }
    }
}
