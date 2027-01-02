using System;

namespace Jxls.Transform.Npoi
{
    /// <summary>
    /// Worksheet visibility state for Excel workbooks.
    /// </summary>
    public enum JxlsSheetVisibility
    {
        Visible = 0,
        Hidden = 1,
        VeryHidden = 2
    }

    /// <summary>
    /// Configuration for Excel worksheet view settings applied via <c>WithSheetView(...)</c>.
    /// </summary>
    public sealed class SheetViewOptions
    {
        /// <summary>Optional sheet tab hex color (e.g. <c>"#2563EB"</c>, OOXML <c>.xlsx</c> only).</summary>
        public string? TabColorHex { get; set; }

        /// <summary>Controls whether worksheet gridlines are displayed.</summary>
        public bool? ShowGridLines { get; set; }

        /// <summary>Controls whether worksheet zoom scale is set (10..400 percent).</summary>
        public int? ZoomPercent { get; set; }

        /// <summary>Controls worksheet visibility (<see cref="JxlsSheetVisibility.Visible"/>, <see cref="JxlsSheetVisibility.Hidden"/>, or <see cref="JxlsSheetVisibility.VeryHidden"/>).</summary>
        public JxlsSheetVisibility? Visibility { get; set; }

        /// <summary>When <c>true</c>, displays formulas instead of calculated values in cells.</summary>
        public bool? DisplayFormulas { get; set; }

        /// <summary>When <c>true</c>, renders the sheet right-to-left (Arabic/Hebrew layouts).</summary>
        public bool? RightToLeft { get; set; }

        /// <summary>When <c>true</c>, sets this sheet as the active/selected tab when opened in Excel.</summary>
        public bool? IsActiveSheet { get; set; }
    }
}
