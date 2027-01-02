using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.Linq;
using System.Xml.Linq;
using NPOI.OpenXmlFormats.Dml.Chart;
using NPOI.SS.UserModel;
using NPOI.SS.Util;
using NPOI.XSSF.UserModel;

namespace Jxls.Npoi.Export
{
    public enum ChartKind
    {
        Column,
        Bar,
        Line,
        Area,
        Pie,
        Doughnut,
        Radar,
        Combo,
        Scatter
    }

    public sealed class ExtractedChartSeries
    {
        public string Name { get; set; } = string.Empty;
        public List<string> Categories { get; set; } = new();
        public List<double> XValues { get; set; } = new();
        public List<double> Values { get; set; } = new();
        public bool IsSecondaryAxis { get; set; }
        public bool HasTrendline { get; set; }
    }

    public sealed class ExtractedChart
    {
        public ChartKind Kind { get; set; } = ChartKind.Column;
        public string Title { get; set; } = string.Empty;
        public bool HasLegend { get; set; } = true;
        public bool ShowDataLabels { get; set; }
        public bool ShowPercentLabels { get; set; }
        public string Stacking { get; set; } = "clustered";
        public int Col1 { get; set; }
        public int Row1 { get; set; }
        public int Col2 { get; set; } = 8;
        public int Row2 { get; set; } = 15;
        public List<ExtractedChartSeries> Series { get; set; } = new();
    }

    /// <summary>
    /// Pure-managed OOXML chart data and anchor extractor for <see cref="XSSFSheet"/>.
    /// Reads chart definitions from live NPOI <see cref="XSSFChart"/> models or underlying
    /// <c>xl/charts/chartN.xml</c> package parts, resolving series formulas against live worksheet cells.
    /// </summary>
    public static class ChartDataExtractor
    {
        private static readonly XNamespace ChartNs = "http://schemas.openxmlformats.org/drawingml/2006/chart";
        private static readonly XNamespace DrawingNs = "http://schemas.openxmlformats.org/drawingml/2006/main";
        private static readonly XNamespace RelNs = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";

        public static List<ExtractedChart> ExtractCharts(IWorkbook workbook, ISheet sheet)
        {
            var result = new List<ExtractedChart>();
            if (workbook == null || sheet is not XSSFSheet xssfSheet)
            {
                return result;
            }

            var drawings = new List<XSSFDrawing>();
            if (xssfSheet.DrawingPatriarch is XSSFDrawing mainDrawing)
            {
                drawings.Add(mainDrawing);
            }
            else
            {
                foreach (var rel in xssfSheet.GetRelations())
                {
                    if (rel is XSSFDrawing d)
                    {
                        drawings.Add(d);
                    }
                }
            }

            foreach (var drawing in drawings)
            {
                var charts = drawing.GetCharts();
                if (charts == null || charts.Count == 0) continue;

                var anchorsByRelId = ExtractChartAnchors(drawing);
                int fallbackIndex = 0;

                foreach (var chart in charts)
                {
                    var extracted = ExtractFromChart(workbook, xssfSheet, chart);
                    if (extracted == null || extracted.Series.Count == 0)
                    {
                        fallbackIndex++;
                        continue;
                    }

                    string? relId = drawing.GetRelationId(chart);
                    if (!string.IsNullOrEmpty(relId) && anchorsByRelId.TryGetValue(relId!, out var anchor))
                    {
                        extracted.Col1 = anchor.Col1;
                        extracted.Row1 = anchor.Row1;
                        extracted.Col2 = anchor.Col2;
                        extracted.Row2 = anchor.Row2;
                    }
                    else if (anchorsByRelId.Count > fallbackIndex)
                    {
                        var fallback = anchorsByRelId.Values.ElementAt(fallbackIndex);
                        extracted.Col1 = fallback.Col1;
                        extracted.Row1 = fallback.Row1;
                        extracted.Col2 = fallback.Col2;
                        extracted.Row2 = fallback.Row2;
                    }
                    else
                    {
                        extracted.Col1 = 0;
                        extracted.Row1 = Math.Max(0, xssfSheet.LastRowNum + 2);
                        extracted.Col2 = 8;
                        extracted.Row2 = extracted.Row1 + 14;
                    }

                    result.Add(extracted);
                    fallbackIndex++;
                }
            }

            return result;
        }

        private static Dictionary<string, (int Col1, int Row1, int Col2, int Row2)> ExtractChartAnchors(XSSFDrawing drawing)
        {
            var map = new Dictionary<string, (int Col1, int Row1, int Col2, int Row2)>(StringComparer.Ordinal);
            try
            {
                var ctDrawing = drawing.GetCTDrawing();
                if (ctDrawing?.CellAnchors != null)
                {
                    foreach (var anchor in ctDrawing.CellAnchors)
                    {
                        if (anchor is NPOI.OpenXmlFormats.Dml.Spreadsheet.CT_TwoCellAnchor tca &&
                            tca.from != null && tca.to != null && tca.graphicFrame != null)
                        {
                            string? relId = ExtractChartRelIdFromGraphicFrame(tca.graphicFrame);
                            if (!string.IsNullOrEmpty(relId))
                            {
                                map[relId!] = (
                                    Math.Max(0, tca.from.col),
                                    Math.Max(0, tca.from.row),
                                    Math.Max(tca.from.col + 1, tca.to.col),
                                    Math.Max(tca.from.row + 1, tca.to.row));
                            }
                        }
                        else if (anchor is NPOI.OpenXmlFormats.Dml.Spreadsheet.CT_OneCellAnchor oca &&
                                 oca.from != null && oca.graphicFrame != null)
                        {
                            string? relId = ExtractChartRelIdFromGraphicFrame(oca.graphicFrame);
                            if (!string.IsNullOrEmpty(relId))
                            {
                                int c1 = Math.Max(0, oca.from.col);
                                int r1 = Math.Max(0, oca.from.row);
                                map[relId!] = (c1, r1, c1 + 8, r1 + 14);
                            }
                        }
                    }
                }
            }
            catch
            {
                // Fallback to package part XML below if CT_Drawing inspection fails
            }

            if (map.Count == 0)
            {
                try
                {
                    var part = drawing.GetPackagePart();
                    if (part != null)
                    {
                        using var s = part.GetInputStream();
                        if (s != null && s.Length > 0)
                        {
                            var doc = XDocument.Load(s);
                            foreach (var anchorEl in doc.Descendants().Where(e => e.Name.LocalName == "twoCellAnchor" || e.Name.LocalName == "oneCellAnchor"))
                            {
                                var chartEl = anchorEl.Descendants(ChartNs + "chart").FirstOrDefault();
                                string? rid = chartEl?.Attribute(RelNs + "id")?.Value;
                                if (string.IsNullOrEmpty(rid)) continue;

                                var fromEl = anchorEl.Elements().FirstOrDefault(e => e.Name.LocalName == "from");
                                var toEl = anchorEl.Elements().FirstOrDefault(e => e.Name.LocalName == "to");
                                int c1 = ParseIntChild(fromEl, "col", 0);
                                int r1 = ParseIntChild(fromEl, "row", 0);
                                int c2 = toEl != null ? ParseIntChild(toEl, "col", c1 + 8) : c1 + 8;
                                int r2 = toEl != null ? ParseIntChild(toEl, "row", r1 + 14) : r1 + 14;
                                map[rid!] = (c1, r1, Math.Max(c1 + 1, c2), Math.Max(r1 + 1, r2));
                            }
                        }
                    }
                }
                catch
                {
                    // Best-effort anchor extraction
                }
            }

            return map;
        }

        private static string? ExtractChartRelIdFromGraphicFrame(NPOI.OpenXmlFormats.Dml.Spreadsheet.CT_GraphicalObjectFrame frame)
        {
            var data = frame.graphic?.graphicData;
            if (data == null || data.Any == null) return null;
            foreach (var raw in data.Any)
            {
                if (string.IsNullOrWhiteSpace(raw)) continue;
                try
                {
                    var el = XElement.Parse(raw);
                    string? rid = el.Attribute(RelNs + "id")?.Value
                                  ?? el.Attributes().FirstOrDefault(a => a.Name.LocalName == "id")?.Value;
                    if (!string.IsNullOrEmpty(rid)) return rid;
                }
                catch
                {
                    int idx = raw.IndexOf("id=\"", StringComparison.OrdinalIgnoreCase);
                    if (idx >= 0)
                    {
                        int end = raw.IndexOf('"', idx + 4);
                        if (end > idx + 4) return raw.Substring(idx + 4, end - idx - 4);
                    }
                }
            }
            return null;
        }

        private static ExtractedChart? ExtractFromChart(IWorkbook workbook, XSSFSheet sheet, XSSFChart chart)
        {
            // 1. Try live in-memory CT_Chart first (works for both unsaved and saved workbooks)
            try
            {
                var ctChart = chart.GetCTChart();
                if (ctChart?.plotArea != null)
                {
                    var fromCt = ExtractFromCtChart(workbook, sheet, ctChart);
                    if (fromCt != null && fromCt.Series.Count > 0)
                    {
                        return fromCt;
                    }
                }
            }
            catch
            {
                // Fall back to XML package part
            }

            // 2. Fallback: parse underlying xl/charts/chartN.xml
            try
            {
                var part = chart.GetPackagePart();
                if (part != null)
                {
                    using var stream = part.GetInputStream();
                    if (stream != null && stream.Length > 0)
                    {
                        var doc = XDocument.Load(stream);
                        return ExtractFromXml(workbook, sheet, doc);
                    }
                }
            }
            catch
            {
                // Best-effort chart extraction
            }

            return null;
        }

        private static ExtractedChart? ExtractFromCtChart(IWorkbook workbook, XSSFSheet sheet, CT_Chart ctChart)
        {
            var plot = ctChart.plotArea;
            if (plot == null) return null;

            var extracted = new ExtractedChart
            {
                Title = ExtractCtTitle(ctChart.title),
                HasLegend = ctChart.legend != null
            };

            // Combo chart: both barChart and lineChart/areaChart present in plotArea
            bool hasBar = plot.barChart != null && plot.barChart.Count > 0;
            bool hasLine = plot.lineChart != null && plot.lineChart.Count > 0;
            bool hasArea = plot.areaChart != null && plot.areaChart.Count > 0;

            if (hasBar && (hasLine || hasArea))
            {
                extracted.Kind = ChartKind.Combo;
                var bc = plot.barChart![0];
                ApplyBarMeta(extracted, bc);
                if (bc.ser != null)
                {
                    foreach (var s in bc.ser)
                    {
                        var ser = BuildSeries(workbook, sheet, s.tx, s.cat, s.val, extracted.Series.Count + 1);
                        ser.HasTrendline = s.trendline != null && s.trendline.Count > 0;
                        extracted.Series.Add(ser);
                    }
                }
                if (hasLine && plot.lineChart![0].ser != null)
                {
                    foreach (var s in plot.lineChart[0].ser)
                    {
                        var ser = BuildSeries(workbook, sheet, s.tx, s.cat, s.val, extracted.Series.Count + 1);
                        ser.IsSecondaryAxis = true;
                        ser.HasTrendline = s.trendline != null && s.trendline.Count > 0;
                        extracted.Series.Add(ser);
                    }
                }
                else if (hasArea && plot.areaChart![0].ser != null)
                {
                    foreach (var s in plot.areaChart[0].ser)
                    {
                        var ser = BuildSeries(workbook, sheet, s.tx, s.cat, s.val, extracted.Series.Count + 1);
                        ser.IsSecondaryAxis = true;
                        extracted.Series.Add(ser);
                    }
                }
                return extracted;
            }

            if (hasBar)
            {
                var bc = plot.barChart![0];
                extracted.Kind = bc.barDir?.val == ST_BarDir.bar ? ChartKind.Bar : ChartKind.Column;
                ApplyBarMeta(extracted, bc);
                if (bc.ser != null)
                {
                    foreach (var s in bc.ser)
                    {
                        var ser = BuildSeries(workbook, sheet, s.tx, s.cat, s.val, extracted.Series.Count + 1);
                        ser.HasTrendline = s.trendline != null && s.trendline.Count > 0;
                        extracted.Series.Add(ser);
                    }
                }
                return extracted;
            }

            if (plot.doughnutChart != null && plot.doughnutChart.Count > 0)
            {
                extracted.Kind = ChartKind.Doughnut;
                var dc = plot.doughnutChart[0];
                ApplyDataLabelsMeta(extracted, dc.dLbls);
                if (dc.ser != null)
                {
                    foreach (var s in dc.ser)
                    {
                        extracted.Series.Add(BuildSeries(workbook, sheet, s.tx, s.cat, s.val, extracted.Series.Count + 1));
                    }
                }
                return extracted;
            }

            if (plot.radarChart != null && plot.radarChart.Count > 0)
            {
                extracted.Kind = ChartKind.Radar;
                var rc = plot.radarChart[0];
                ApplyDataLabelsMeta(extracted, rc.dLbls);
                if (rc.ser != null)
                {
                    foreach (var s in rc.ser)
                    {
                        extracted.Series.Add(BuildSeries(workbook, sheet, s.tx, s.cat, s.val, extracted.Series.Count + 1));
                    }
                }
                return extracted;
            }

            if (plot.bar3DChart != null && plot.bar3DChart.Count > 0)
            {
                var bc = plot.bar3DChart[0];
                extracted.Kind = bc.barDir?.val == ST_BarDir.bar ? ChartKind.Bar : ChartKind.Column;
                if (bc.ser != null)
                {
                    foreach (var s in bc.ser)
                    {
                        extracted.Series.Add(BuildSeries(workbook, sheet, s.tx, s.cat, s.val, extracted.Series.Count + 1));
                    }
                }
                return extracted;
            }

            if (plot.lineChart != null && plot.lineChart.Count > 0)
            {
                extracted.Kind = ChartKind.Line;
                var lc = plot.lineChart[0];
                if (lc.ser != null)
                {
                    foreach (var s in lc.ser)
                    {
                        extracted.Series.Add(BuildSeries(workbook, sheet, s.tx, s.cat, s.val, extracted.Series.Count + 1));
                    }
                }
                return extracted;
            }

            if (plot.line3DChart != null && plot.line3DChart.Count > 0)
            {
                extracted.Kind = ChartKind.Line;
                var lc = plot.line3DChart[0];
                if (lc.ser != null)
                {
                    foreach (var s in lc.ser)
                    {
                        extracted.Series.Add(BuildSeries(workbook, sheet, s.tx, s.cat, s.val, extracted.Series.Count + 1));
                    }
                }
                return extracted;
            }

            if (plot.areaChart != null && plot.areaChart.Count > 0)
            {
                extracted.Kind = ChartKind.Area;
                var ac = plot.areaChart[0];
                if (ac.ser != null)
                {
                    foreach (var s in ac.ser)
                    {
                        extracted.Series.Add(BuildSeries(workbook, sheet, s.tx, s.cat, s.val, extracted.Series.Count + 1));
                    }
                }
                return extracted;
            }

            if (plot.area3DChart != null && plot.area3DChart.Count > 0)
            {
                extracted.Kind = ChartKind.Area;
                var ac = plot.area3DChart[0];
                if (ac.ser != null)
                {
                    foreach (var s in ac.ser)
                    {
                        extracted.Series.Add(BuildSeries(workbook, sheet, s.tx, s.cat, s.val, extracted.Series.Count + 1));
                    }
                }
                return extracted;
            }

            if (plot.pieChart != null && plot.pieChart.Count > 0)
            {
                extracted.Kind = ChartKind.Pie;
                var pc = plot.pieChart[0];
                if (pc.ser != null)
                {
                    foreach (var s in pc.ser)
                    {
                        extracted.Series.Add(BuildSeries(workbook, sheet, s.tx, s.cat, s.val, extracted.Series.Count + 1));
                    }
                }
                return extracted;
            }

            if (plot.pie3DChart != null && plot.pie3DChart.Count > 0)
            {
                extracted.Kind = ChartKind.Pie;
                var pc = plot.pie3DChart[0];
                if (pc.ser != null)
                {
                    foreach (var s in pc.ser)
                    {
                        extracted.Series.Add(BuildSeries(workbook, sheet, s.tx, s.cat, s.val, extracted.Series.Count + 1));
                    }
                }
                return extracted;
            }

            if (plot.scatterChart != null && plot.scatterChart.Count > 0)
            {
                extracted.Kind = ChartKind.Scatter;
                var sc = plot.scatterChart[0];
                if (sc.ser != null)
                {
                    foreach (var s in sc.ser)
                    {
                        var ser = new ExtractedChartSeries
                        {
                            Name = ExtractSeriesTitle(workbook, sheet, s.tx) ?? $"Series {extracted.Series.Count + 1}"
                        };
                        ser.XValues = ReadAxDataNumeric(workbook, sheet, s.xVal);
                        ser.Values = ReadNumData(workbook, sheet, s.yVal);
                        for (int i = 0; i < ser.XValues.Count; i++)
                        {
                            ser.Categories.Add(ser.XValues[i].ToString("0.##", CultureInfo.InvariantCulture));
                        }
                        extracted.Series.Add(ser);
                    }
                }
                return extracted;
            }

            return null;
        }

        private static ExtractedChartSeries BuildSeries(
            IWorkbook workbook,
            XSSFSheet sheet,
            CT_SerTx? tx,
            CT_AxDataSource? cat,
            CT_NumDataSource? val,
            int index)
        {
            var ser = new ExtractedChartSeries
            {
                Name = ExtractSeriesTitle(workbook, sheet, tx) ?? $"Series {index}",
                Categories = ReadAxDataStrings(workbook, sheet, cat),
                Values = ReadNumData(workbook, sheet, val)
            };
            if (ser.Categories.Count < ser.Values.Count)
            {
                for (int i = ser.Categories.Count; i < ser.Values.Count; i++)
                {
                    ser.Categories.Add((i + 1).ToString(CultureInfo.InvariantCulture));
                }
            }
            return ser;
        }

        private static string ExtractCtTitle(CT_Title? title)
        {
            if (title?.tx == null) return string.Empty;
            if (title.tx.rich?.p != null)
            {
                var parts = new List<string>();
                foreach (var p in title.tx.rich.p)
                {
                    if (p.r != null)
                    {
                        foreach (var r in p.r)
                        {
                            if (!string.IsNullOrEmpty(r.t)) parts.Add(r.t);
                        }
                    }
                }
                if (parts.Count > 0) return string.Concat(parts).Trim();
            }
            if (title.tx.strRef?.strCache?.pt != null && title.tx.strRef.strCache.pt.Count > 0)
            {
                return title.tx.strRef.strCache.pt[0].v ?? string.Empty;
            }
            return string.Empty;
        }

        private static string? ExtractSeriesTitle(IWorkbook workbook, XSSFSheet sheet, CT_SerTx? tx)
        {
            if (tx == null) return null;
            if (!string.IsNullOrWhiteSpace(tx.v)) return tx.v.Trim();
            if (tx.strRef != null)
            {
                if (!string.IsNullOrWhiteSpace(tx.strRef.f))
                {
                    var fromCells = ReadStringRange(workbook, sheet, tx.strRef.f);
                    if (fromCells.Count > 0 && !string.IsNullOrWhiteSpace(fromCells[0]))
                    {
                        return fromCells[0];
                    }
                }
                if (tx.strRef.strCache?.pt != null && tx.strRef.strCache.pt.Count > 0)
                {
                    return tx.strRef.strCache.pt[0].v;
                }
            }
            return null;
        }

        private static List<string> ReadAxDataStrings(IWorkbook workbook, XSSFSheet sheet, CT_AxDataSource? ax)
        {
            var list = new List<string>();
            if (ax == null) return list;

            if (ax.strRef != null)
            {
                if (!string.IsNullOrWhiteSpace(ax.strRef.f))
                {
                    list = ReadStringRange(workbook, sheet, ax.strRef.f);
                    if (list.Count > 0) return list;
                }
                if (ax.strRef.strCache?.pt != null)
                {
                    return ax.strRef.strCache.pt.OrderBy(p => p.idx).Select(p => p.v ?? string.Empty).ToList();
                }
            }
            if (ax.numRef != null)
            {
                if (!string.IsNullOrWhiteSpace(ax.numRef.f))
                {
                    list = ReadStringRange(workbook, sheet, ax.numRef.f);
                    if (list.Count > 0) return list;
                }
                if (ax.numRef.numCache?.pt != null)
                {
                    return ax.numRef.numCache.pt.OrderBy(p => p.idx).Select(p => p.v ?? string.Empty).ToList();
                }
            }
            if (ax.strLit?.pt != null)
            {
                return ax.strLit.pt.OrderBy(p => p.idx).Select(p => p.v ?? string.Empty).ToList();
            }
            if (ax.numLit?.pt != null)
            {
                return ax.numLit.pt.OrderBy(p => p.idx).Select(p => p.v ?? string.Empty).ToList();
            }
            return list;
        }

        private static List<double> ReadAxDataNumeric(IWorkbook workbook, XSSFSheet sheet, CT_AxDataSource? ax)
        {
            var list = new List<double>();
            if (ax == null) return list;
            if (ax.numRef != null)
            {
                if (!string.IsNullOrWhiteSpace(ax.numRef.f))
                {
                    list = ReadNumericRange(workbook, sheet, ax.numRef.f);
                    if (list.Count > 0) return list;
                }
                if (ax.numRef.numCache?.pt != null)
                {
                    return ax.numRef.numCache.pt.OrderBy(p => p.idx).Select(p => ParseDouble(p.v)).ToList();
                }
            }
            if (ax.numLit?.pt != null)
            {
                return ax.numLit.pt.OrderBy(p => p.idx).Select(p => ParseDouble(p.v)).ToList();
            }
            return list;
        }

        private static List<double> ReadNumData(IWorkbook workbook, XSSFSheet sheet, CT_NumDataSource? num)
        {
            var list = new List<double>();
            if (num == null) return list;

            if (num.numRef != null)
            {
                if (!string.IsNullOrWhiteSpace(num.numRef.f))
                {
                    list = ReadNumericRange(workbook, sheet, num.numRef.f);
                    if (list.Count > 0) return list;
                }
                if (num.numRef.numCache?.pt != null)
                {
                    return num.numRef.numCache.pt.OrderBy(p => p.idx).Select(p => ParseDouble(p.v)).ToList();
                }
            }
            if (num.numLit?.pt != null)
            {
                return num.numLit.pt.OrderBy(p => p.idx).Select(p => ParseDouble(p.v)).ToList();
            }
            return list;
        }

        private static void ApplyBarMeta(ExtractedChart extracted, CT_BarChart bc)
        {
            if (bc.grouping != null)
            {
                extracted.Stacking = bc.grouping.val switch
                {
                    ST_BarGrouping.stacked => "stacked",
                    ST_BarGrouping.percentStacked => "percentStacked",
                    _ => "clustered"
                };
            }
            ApplyDataLabelsMeta(extracted, bc.dLbls);
        }

        private static void ApplyDataLabelsMeta(ExtractedChart extracted, CT_DLbls? dLbls)
        {
            if (dLbls == null) return;
            if (dLbls.showVal?.val == 1) extracted.ShowDataLabels = true;
            if (dLbls.showPercent?.val == 1) extracted.ShowPercentLabels = true;
        }

        private static ExtractedChart? ExtractFromXml(IWorkbook workbook, XSSFSheet sheet, XDocument doc)
        {
            var plotArea = doc.Descendants(ChartNs + "plotArea").FirstOrDefault();
            if (plotArea == null) return null;

            var chartEl = plotArea.Elements().FirstOrDefault(e =>
                e.Name.LocalName.EndsWith("Chart", StringComparison.Ordinal));
            if (chartEl == null) return null;

            var extracted = new ExtractedChart
            {
                HasLegend = doc.Descendants(ChartNs + "legend").Any()
            };

            var titleEl = doc.Descendants(ChartNs + "title").FirstOrDefault();
            if (titleEl != null)
            {
                extracted.Title = string.Concat(titleEl.Descendants(DrawingNs + "t").Select(t => t.Value)).Trim();
            }

            string local = chartEl.Name.LocalName;
            if (local.StartsWith("bar", StringComparison.Ordinal))
            {
                string? dir = chartEl.Element(ChartNs + "barDir")?.Attribute("val")?.Value;
                extracted.Kind = string.Equals(dir, "bar", StringComparison.OrdinalIgnoreCase) ? ChartKind.Bar : ChartKind.Column;
            }
            else if (local.StartsWith("line", StringComparison.Ordinal)) extracted.Kind = ChartKind.Line;
            else if (local.StartsWith("area", StringComparison.Ordinal)) extracted.Kind = ChartKind.Area;
            else if (local.StartsWith("pie", StringComparison.Ordinal)) extracted.Kind = ChartKind.Pie;
            else if (local.StartsWith("scatter", StringComparison.Ordinal)) extracted.Kind = ChartKind.Scatter;

            int idx = 1;
            foreach (var serEl in chartEl.Elements(ChartNs + "ser"))
            {
                var ser = new ExtractedChartSeries();
                string? txV = serEl.Element(ChartNs + "tx")?.Element(ChartNs + "v")?.Value;
                string? txF = serEl.Element(ChartNs + "tx")?.Descendants(ChartNs + "f").FirstOrDefault()?.Value;
                if (!string.IsNullOrWhiteSpace(txV)) ser.Name = txV!.Trim();
                else if (!string.IsNullOrWhiteSpace(txF))
                {
                    var cells = ReadStringRange(workbook, sheet, txF!);
                    ser.Name = cells.FirstOrDefault() ?? $"Series {idx}";
                }
                else ser.Name = $"Series {idx}";

                if (extracted.Kind == ChartKind.Scatter)
                {
                    string? xf = serEl.Element(ChartNs + "xVal")?.Descendants(ChartNs + "f").FirstOrDefault()?.Value;
                    string? yf = serEl.Element(ChartNs + "yVal")?.Descendants(ChartNs + "f").FirstOrDefault()?.Value;
                    ser.XValues = !string.IsNullOrWhiteSpace(xf) ? ReadNumericRange(workbook, sheet, xf!) : ReadXmlNumCache(serEl.Element(ChartNs + "xVal"));
                    ser.Values = !string.IsNullOrWhiteSpace(yf) ? ReadNumericRange(workbook, sheet, yf!) : ReadXmlNumCache(serEl.Element(ChartNs + "yVal"));
                    ser.Categories = ser.XValues.Select(v => v.ToString("0.##", CultureInfo.InvariantCulture)).ToList();
                }
                else
                {
                    string? cf = serEl.Element(ChartNs + "cat")?.Descendants(ChartNs + "f").FirstOrDefault()?.Value;
                    string? vf = serEl.Element(ChartNs + "val")?.Descendants(ChartNs + "f").FirstOrDefault()?.Value;
                    ser.Categories = !string.IsNullOrWhiteSpace(cf) ? ReadStringRange(workbook, sheet, cf!) : ReadXmlStrCache(serEl.Element(ChartNs + "cat"));
                    ser.Values = !string.IsNullOrWhiteSpace(vf) ? ReadNumericRange(workbook, sheet, vf!) : ReadXmlNumCache(serEl.Element(ChartNs + "val"));
                }

                if (ser.Categories.Count < ser.Values.Count)
                {
                    for (int i = ser.Categories.Count; i < ser.Values.Count; i++)
                    {
                        ser.Categories.Add((i + 1).ToString(CultureInfo.InvariantCulture));
                    }
                }

                extracted.Series.Add(ser);
                idx++;
            }

            return extracted;
        }

        private static List<string> ReadXmlStrCache(XElement? container)
        {
            if (container == null) return new List<string>();
            return container.Descendants(ChartNs + "pt")
                .OrderBy(p => int.TryParse(p.Attribute("idx")?.Value, out int n) ? n : 0)
                .Select(p => p.Element(ChartNs + "v")?.Value ?? string.Empty)
                .ToList();
        }

        private static List<double> ReadXmlNumCache(XElement? container)
        {
            if (container == null) return new List<double>();
            return container.Descendants(ChartNs + "pt")
                .OrderBy(p => int.TryParse(p.Attribute("idx")?.Value, out int n) ? n : 0)
                .Select(p => ParseDouble(p.Element(ChartNs + "v")?.Value))
                .ToList();
        }

        private static List<string> ReadStringRange(IWorkbook workbook, ISheet defaultSheet, string formula)
        {
            var result = new List<string>();
            if (!TryParseFormulaRange(workbook, defaultSheet, formula, out var targetSheet, out var range))
            {
                return result;
            }

            var formatter = new DataFormatter(CultureInfo.InvariantCulture);
            for (int r = range.FirstRow; r <= range.LastRow; r++)
            {
                var row = targetSheet.GetRow(r);
                for (int c = range.FirstColumn; c <= range.LastColumn; c++)
                {
                    var cell = row?.GetCell(c);
                    if (cell == null)
                    {
                        result.Add(string.Empty);
                    }
                    else if (cell.CellType == CellType.Formula)
                    {
                        result.Add(cell.CachedFormulaResultType switch
                        {
                            CellType.Numeric => cell.NumericCellValue.ToString("G", CultureInfo.InvariantCulture),
                            CellType.String => cell.StringCellValue ?? string.Empty,
                            CellType.Boolean => cell.BooleanCellValue ? "TRUE" : "FALSE",
                            _ => string.Empty
                        });
                    }
                    else
                    {
                        result.Add(formatter.FormatCellValue(cell) ?? string.Empty);
                    }
                }
            }
            return result;
        }

        private static List<double> ReadNumericRange(IWorkbook workbook, ISheet defaultSheet, string formula)
        {
            var result = new List<double>();
            if (!TryParseFormulaRange(workbook, defaultSheet, formula, out var targetSheet, out var range))
            {
                return result;
            }

            for (int r = range.FirstRow; r <= range.LastRow; r++)
            {
                var row = targetSheet.GetRow(r);
                for (int c = range.FirstColumn; c <= range.LastColumn; c++)
                {
                    var cell = row?.GetCell(c);
                    if (cell == null)
                    {
                        result.Add(0.0);
                    }
                    else if (cell.CellType == CellType.Numeric ||
                             (cell.CellType == CellType.Formula && cell.CachedFormulaResultType == CellType.Numeric))
                    {
                        result.Add(cell.NumericCellValue);
                    }
                    else if (cell.CellType == CellType.String &&
                             double.TryParse(cell.StringCellValue, NumberStyles.Any, CultureInfo.InvariantCulture, out double parsed))
                    {
                        result.Add(parsed);
                    }
                    else
                    {
                        result.Add(0.0);
                    }
                }
            }
            return result;
        }

        private static bool TryParseFormulaRange(
            IWorkbook workbook,
            ISheet defaultSheet,
            string formula,
            out ISheet targetSheet,
            out CellRangeAddress range)
        {
            targetSheet = defaultSheet;
            range = new CellRangeAddress(0, 0, 0, 0);
            if (string.IsNullOrWhiteSpace(formula)) return false;

            string addr = formula.Trim();
            int bang = addr.LastIndexOf('!');
            if (bang > 0)
            {
                string sheetName = addr.Substring(0, bang).Trim();
                if (sheetName.Length >= 2 && sheetName[0] == '\'' && sheetName[sheetName.Length - 1] == '\'')
                {
                    sheetName = sheetName.Substring(1, sheetName.Length - 2).Replace("''", "'");
                }
                var found = workbook.GetSheet(sheetName);
                if (found != null) targetSheet = found;
                addr = addr.Substring(bang + 1).Trim();
            }

            try
            {
                range = CellRangeAddress.ValueOf(addr.Replace("$", string.Empty));
                return true;
            }
            catch
            {
                return false;
            }
        }

        private static int ParseIntChild(XElement? parent, string localName, int defaultValue)
        {
            if (parent == null) return defaultValue;
            var el = parent.Elements().FirstOrDefault(e => e.Name.LocalName == localName);
            return int.TryParse(el?.Value, NumberStyles.Integer, CultureInfo.InvariantCulture, out int v) ? v : defaultValue;
        }

        private static double ParseDouble(string? s)
            => double.TryParse(s, NumberStyles.Any, CultureInfo.InvariantCulture, out double v) ? v : 0.0;
    }
}
