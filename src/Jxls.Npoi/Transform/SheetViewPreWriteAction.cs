using System;
using System.Collections.Generic;
using System.Globalization;
using Jxls.Common;
using NPOI.SS.UserModel;
using NPOI.XSSF.Streaming;
using NPOI.XSSF.UserModel;

namespace Jxls.Transform.Npoi
{
    /// <summary>
    /// Pre-write action that applies <see cref="SheetViewOptions"/> (tab color, gridlines, zoom,
    /// visibility, display formulas, RTL, active tab) to one or all output worksheets.
    /// </summary>
    public sealed class SheetViewPreWriteAction : IPreWriteAction
    {
        private readonly SheetViewOptions _options;
        private readonly HashSet<string>? _targetSheets;

        public SheetViewPreWriteAction(SheetViewOptions options, params string[] sheetNames)
        {
            _options = options ?? throw new ArgumentNullException(nameof(options));
            if (sheetNames is { Length: > 0 })
            {
                _targetSheets = new HashSet<string>(sheetNames, StringComparer.OrdinalIgnoreCase);
            }
        }

        public void PreWrite(ITransformer transformer, IPublicContext context)
        {
            if (transformer is not NpoiTransformer npoiTransformer)
            {
                return;
            }

            var workbook = npoiTransformer.Workbook;
            var targetWb = workbook is SXSSFWorkbook sxssf ? (IWorkbook)sxssf.XssfWorkbook : workbook;

            for (int i = 0; i < targetWb.NumberOfSheets; i++)
            {
                var sheet = targetWb.GetSheetAt(i);
                if (_targetSheets != null && !_targetSheets.Contains(sheet.SheetName))
                {
                    continue;
                }

                if (_options.ShowGridLines.HasValue)
                {
                    sheet.DisplayGridlines = _options.ShowGridLines.Value;
                }

                if (_options.DisplayFormulas.HasValue)
                {
                    sheet.DisplayFormulas = _options.DisplayFormulas.Value;
                }

                if (_options.RightToLeft.HasValue)
                {
                    sheet.IsRightToLeft = _options.RightToLeft.Value;
                }

                if (_options.ZoomPercent.HasValue)
                {
                    int zoom = Math.Max(10, Math.Min(400, _options.ZoomPercent.Value));
                    sheet.SetZoom(zoom);
                }

                if (!string.IsNullOrWhiteSpace(_options.TabColorHex) && sheet is XSSFSheet xssfSheet)
                {
                    if (TryParseRgb(_options.TabColorHex!, out var rgb))
                    {
                        xssfSheet.TabColor = new XSSFColor(rgb, null);
                    }
                }

                if (_options.Visibility.HasValue)
                {
                    var npoiVis = _options.Visibility.Value switch
                    {
                        JxlsSheetVisibility.Hidden => SheetVisibility.Hidden,
                        JxlsSheetVisibility.VeryHidden => SheetVisibility.VeryHidden,
                        _ => SheetVisibility.Visible
                    };
                    targetWb.SetSheetVisibility(i, npoiVis);
                }

                if (_options.IsActiveSheet == true)
                {
                    targetWb.SetActiveSheet(i);
                }
            }
        }

        private static bool TryParseRgb(string hex, out byte[] rgb)
        {
            rgb = Array.Empty<byte>();
            string clean = hex.Trim().TrimStart('#');
            if (clean.Length == 8) clean = clean.Substring(2);
            if (clean.Length != 6) return false;
            if (!byte.TryParse(clean.Substring(0, 2), NumberStyles.HexNumber, CultureInfo.InvariantCulture, out byte r) ||
                !byte.TryParse(clean.Substring(2, 2), NumberStyles.HexNumber, CultureInfo.InvariantCulture, out byte g) ||
                !byte.TryParse(clean.Substring(4, 2), NumberStyles.HexNumber, CultureInfo.InvariantCulture, out byte b))
            {
                return false;
            }
            rgb = new[] { r, g, b };
            return true;
        }
    }
}
