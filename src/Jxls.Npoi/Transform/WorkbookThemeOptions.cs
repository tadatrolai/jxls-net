using System;

namespace Jxls.Transform.Npoi
{
    /// <summary>
    /// Defines an OOXML workbook color &amp; font theme (<c>xl/theme/theme1.xml</c>) to apply corporate brand
    /// identity across all worksheets, charts, tables, and conditional formatting in the generated <c>.xlsx</c>.
    /// </summary>
    public class WorkbookThemeOptions
    {
        public string Name { get; set; } = "Corporate";
        public string MajorFont { get; set; } = "Segoe UI";
        public string MinorFont { get; set; } = "Segoe UI";

        public string Dark1 { get; set; } = "0F172A";
        public string Light1 { get; set; } = "FFFFFF";
        public string Dark2 { get; set; } = "1E293B";
        public string Light2 { get; set; } = "F1F5F9";

        public string Accent1 { get; set; } = "1D4ED8";
        public string Accent2 { get; set; } = "0EA5E9";
        public string Accent3 { get; set; } = "10B981";
        public string Accent4 { get; set; } = "F59E0B";
        public string Accent5 { get; set; } = "6366F1";
        public string Accent6 { get; set; } = "EF4444";

        public string Hyperlink { get; set; } = "2563EB";
        public string FollowedHyperlink { get; set; } = "7C3AED";

        /// <summary>Modern navy &amp; cobalt corporate blue palette.</summary>
        public static WorkbookThemeOptions CorporateBlue => new()
        {
            Name = "Corporate Blue",
            MajorFont = "Segoe UI",
            MinorFont = "Calibri",
            Dark1 = "0F172A",
            Light1 = "FFFFFF",
            Dark2 = "1E3A8A",
            Light2 = "EFF6FF",
            Accent1 = "1D4ED8",
            Accent2 = "2563EB",
            Accent3 = "0EA5E9",
            Accent4 = "10B981",
            Accent5 = "F59E0B",
            Accent6 = "64748B",
            Hyperlink = "1D4ED8",
            FollowedHyperlink = "6D28D9"
        };

        /// <summary>Emerald &amp; forest green palette tailored for financial statements.</summary>
        public static WorkbookThemeOptions EmeraldFinance => new()
        {
            Name = "Emerald Finance",
            MajorFont = "Segoe UI",
            MinorFont = "Calibri",
            Dark1 = "064E3B",
            Light1 = "FFFFFF",
            Dark2 = "065F46",
            Light2 = "ECFDF5",
            Accent1 = "059669",
            Accent2 = "10B981",
            Accent3 = "0D9488",
            Accent4 = "D97706",
            Accent5 = "3B82F6",
            Accent6 = "DC2626",
            Hyperlink = "047857",
            FollowedHyperlink = "4338CA"
        };

        /// <summary>Minimalist charcoal &amp; slate executive dashboard theme.</summary>
        public static WorkbookThemeOptions SlateExecutive => new()
        {
            Name = "Slate Executive",
            MajorFont = "Arial",
            MinorFont = "Arial",
            Dark1 = "111827",
            Light1 = "FFFFFF",
            Dark2 = "374151",
            Light2 = "F3F4F6",
            Accent1 = "334155",
            Accent2 = "475569",
            Accent3 = "0284C7",
            Accent4 = "059669",
            Accent5 = "D97706",
            Accent6 = "E11D48",
            Hyperlink = "0369A1",
            FollowedHyperlink = "6B21A8"
        };

        /// <summary>High-contrast crimson &amp; charcoal theme for audit/risk reports.</summary>
        public static WorkbookThemeOptions CrimsonAudit => new()
        {
            Name = "Crimson Audit",
            MajorFont = "Segoe UI",
            MinorFont = "Calibri",
            Dark1 = "18181B",
            Light1 = "FFFFFF",
            Dark2 = "7F1D1D",
            Light2 = "FEF2F2",
            Accent1 = "B91C1C",
            Accent2 = "DC2626",
            Accent3 = "EA580C",
            Accent4 = "CA8A04",
            Accent5 = "2563EB",
            Accent6 = "52525B",
            Hyperlink = "B91C1C",
            FollowedHyperlink = "7E22CE"
        };

        internal static string NormalizeHex(string? hex, string fallback)
        {
            if (string.IsNullOrWhiteSpace(hex)) return fallback;
            string cleaned = hex!.Trim().TrimStart('#').ToUpperInvariant();
            if (cleaned.Length == 8) cleaned = cleaned.Substring(2); // strip ARGB alpha
            if (cleaned.Length != 6) return fallback;
            for (int i = 0; i < 6; i++)
            {
                char c = cleaned[i];
                bool isHex = (c >= '0' && c <= '9') || (c >= 'A' && c <= 'F');
                if (!isHex) return fallback;
            }
            return cleaned;
        }
    }
}
