using System;

namespace Jxls.Npoi.Security
{
    /// <summary>
    /// Options controlling GDPR / enterprise document privacy scrubbing before distribution.
    /// </summary>
    public sealed class PrivacyScrubOptions
    {
        /// <summary>Clears Author, LastModifiedBy, Company, Manager, Keywords, Description, and Revision in <c>docProps/core.xml</c> &amp; <c>docProps/app.xml</c>. Defaults to <c>true</c>.</summary>
        public bool ScrubMetadata { get; set; } = true;

        /// <summary>Removes legacy worksheet cell comments (<c>xl/commentsN.xml</c>). Defaults to <c>false</c>.</summary>
        public bool RemoveComments { get; set; } = false;

        /// <summary>Removes Excel 365 threaded comments and person lists (<c>xl/threadedComments/*</c>, <c>xl/persons/*</c>). Defaults to <c>false</c>.</summary>
        public bool RemoveThreadedComments { get; set; } = false;

        /// <summary>Removes all hidden and very-hidden worksheets. Defaults to <c>false</c>.</summary>
        public bool RemoveHiddenSheets { get; set; } = false;

        /// <summary>Removes hidden rows and clears values in hidden columns. Defaults to <c>false</c>.</summary>
        public bool RemoveHiddenRowsAndColumns { get; set; } = false;

        /// <summary>Removes custom XML parts (<c>customXml/*</c>). Defaults to <c>true</c>.</summary>
        public bool RemoveCustomXml { get; set; } = true;
    }

    /// <summary>
    /// Microsoft Purview / Azure Information Protection (MSIP) Sensitivity Label metadata
    /// written into <c>docProps/custom.xml</c> (<c>MSIP_Label_{LabelId}_*</c>).
    /// </summary>
    public sealed class SensitivityLabelOptions
    {
        /// <summary>Sensitivity label GUID (defaults to a deterministic or generated GUID).</summary>
        public string LabelId { get; set; } = "11111111-1111-1111-1111-111111111111";

        /// <summary>Display name of the label (e.g. <c>"Public"</c>, <c>"Internal"</c>, <c>"Confidential"</c>, <c>"Highly Confidential"</c>).</summary>
        public string LabelName { get; set; } = "Confidential";

        /// <summary>Optional Microsoft 365 tenant/site GUID.</summary>
        public string SiteId { get; set; } = "00000000-0000-0000-0000-000000000000";

        /// <summary>Whether the label is active. Defaults to <c>true</c>.</summary>
        public bool Enabled { get; set; } = true;

        /// <summary>Label assignment method (<c>"Standard"</c> or <c>"Privileged"</c>). Defaults to <c>"Privileged"</c>.</summary>
        public string Method { get; set; } = "Privileged";

        public static SensitivityLabelOptions Public(string? labelId = null) => new()
        {
            LabelName = "Public",
            LabelId = string.IsNullOrWhiteSpace(labelId) ? "00000000-0000-0000-0000-000000000001" : labelId!
        };

        public static SensitivityLabelOptions Internal(string? labelId = null) => new()
        {
            LabelName = "Internal",
            LabelId = string.IsNullOrWhiteSpace(labelId) ? "00000000-0000-0000-0000-000000000002" : labelId!
        };

        public static SensitivityLabelOptions Confidential(string? labelId = null) => new()
        {
            LabelName = "Confidential",
            LabelId = string.IsNullOrWhiteSpace(labelId) ? "00000000-0000-0000-0000-000000000003" : labelId!
        };

        public static SensitivityLabelOptions HighlyConfidential(string? labelId = null) => new()
        {
            LabelName = "Highly Confidential",
            LabelId = string.IsNullOrWhiteSpace(labelId) ? "00000000-0000-0000-0000-000000000004" : labelId!
        };
    }
}
