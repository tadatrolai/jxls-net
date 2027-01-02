using System;
using System.Collections.Generic;
using System.Linq;
using System.Security;
using System.Text;
using Jxls.Command.Npoi;
using Jxls.Common;
using NPOI.OpenXmlFormats.Spreadsheet;
using NPOI.SS.UserModel;
using NPOI.XSSF.Streaming;
using NPOI.XSSF.UserModel;

namespace Jxls.Transform.Npoi
{
    /// <summary>
    /// Pre-write action that serializes any <c>jx:sparkline</c> definitions collected during template filling
    /// into standard Excel 2010+ OOXML <c>&lt;x14:sparklineGroups&gt;</c> worksheet extensions.
    /// Automatically registered by <see cref="JxlsNpoiTemplateFillerBuilder"/>.
    /// </summary>
    public sealed class SparklinePreWriteAction : IPreWriteAction
    {
        private const string SparklineExtUri = "{05C60535-1F16-4fd2-B633-F4F36F0B64E0}";

        public void PreWrite(ITransformer transformer, IPublicContext context)
        {
            if (transformer is not NpoiTransformer npoiTransformer)
            {
                return;
            }

            var workbook = npoiTransformer.Workbook;
            var targetWb = workbook is SXSSFWorkbook sxssf ? (IWorkbook)sxssf.XssfWorkbook : workbook;

            if (!SparklineCommand.WorkbookSparklines.TryGetValue(targetWb, out var sparklines) || sparklines.Count == 0)
            {
                return;
            }

            if (targetWb is not XSSFWorkbook xssfWorkbook)
            {
                return; // Sparklines are an OOXML (.xlsx) 2010+ feature; skip silently on legacy .xls
            }

            List<SparklineDefinition> snapshot;
            lock (sparklines)
            {
                snapshot = sparklines.ToList();
                sparklines.Clear();
            }

            foreach (var bySheet in snapshot.GroupBy(s => s.SheetName, StringComparer.OrdinalIgnoreCase))
            {
                var sheet = xssfWorkbook.GetSheet(bySheet.Key) as XSSFSheet;
                if (sheet == null) continue;

                var ctSheet = sheet.GetCTWorksheet();
                if (ctSheet.extLst == null)
                {
                    ctSheet.extLst = new CT_ExtensionList();
                }

                // Remove any prior sparkline extension on this sheet while preserving other extensions
                ctSheet.extLst.ext.RemoveAll(e =>
                    string.Equals(e.uri, SparklineExtUri, StringComparison.OrdinalIgnoreCase));

                string innerXml = BuildSparklineGroupsXml(bySheet);
                ctSheet.extLst.ext.Add(new CT_Extension
                {
                    uri = SparklineExtUri,
                    Any = innerXml
                });
            }
        }

        private static string BuildSparklineGroupsXml(IEnumerable<SparklineDefinition> sheetSparklines)
        {
            var sb = new StringBuilder();
            sb.Append("<x14:sparklineGroups xmlns:x14=\"http://schemas.microsoft.com/office/spreadsheetml/2009/9/main\" xmlns:xm=\"http://schemas.microsoft.com/office/excel/2006/main\">");

            foreach (var group in sheetSparklines.GroupBy(s => s.GroupKey))
            {
                var first = group.First();
                sb.Append("<x14:sparklineGroup");
                if (!string.Equals(first.Type, "line", StringComparison.Ordinal))
                {
                    sb.Append(" type=\"").Append(first.Type).Append('"');
                }
                sb.Append(" displayEmptyCellsAs=\"").Append(first.DisplayEmptyCellsAs).Append('"');
                if (first.Markers) sb.Append(" markers=\"1\"");
                if (first.HighPoint) sb.Append(" high=\"1\"");
                if (first.LowPoint) sb.Append(" low=\"1\"");
                if (first.FirstPoint) sb.Append(" first=\"1\"");
                if (first.LastPoint) sb.Append(" last=\"1\"");
                if (first.NegativePoints) sb.Append(" negative=\"1\"");
                sb.Append('>');

                sb.Append("<x14:colorSeries rgb=\"").Append(first.SeriesColor).Append("\"/>");
                sb.Append("<x14:colorNegative rgb=\"").Append(first.NegativeColor).Append("\"/>");
                sb.Append("<x14:colorAxis rgb=\"FF000000\"/>");
                sb.Append("<x14:colorMarkers rgb=\"").Append(first.MarkersColor).Append("\"/>");
                sb.Append("<x14:colorFirst rgb=\"").Append(first.SeriesColor).Append("\"/>");
                sb.Append("<x14:colorLast rgb=\"").Append(first.SeriesColor).Append("\"/>");
                sb.Append("<x14:colorHigh rgb=\"").Append(first.HighColor).Append("\"/>");
                sb.Append("<x14:colorLow rgb=\"").Append(first.LowColor).Append("\"/>");

                sb.Append("<x14:sparklines>");
                foreach (var sp in group)
                {
                    sb.Append("<x14:sparkline>");
                    sb.Append("<xm:f>").Append(SecurityElement.Escape(sp.FormulaRange)).Append("</xm:f>");
                    sb.Append("<xm:sqref>").Append(SecurityElement.Escape(sp.LocationCellRef)).Append("</xm:sqref>");
                    sb.Append("</x14:sparkline>");
                }
                sb.Append("</x14:sparklines>");
                sb.Append("</x14:sparklineGroup>");
            }

            sb.Append("</x14:sparklineGroups>");
            return sb.ToString();
        }
    }
}
