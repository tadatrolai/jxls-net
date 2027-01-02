using System;
using System.Collections.Generic;
using System.Globalization;
using System.Linq;
using Jxls.Npoi.Export;
using Jxls.Npoi.Pdf.Internal;
using NPOI.SS.UserModel;

namespace Jxls.Npoi.Pdf
{
    /// <summary>
    /// Pure-managed PDF vector chart renderer supporting Column, Bar, Line, Area, Pie, and Scatter charts
    /// extracted from native OOXML <see cref="NPOI.XSSF.UserModel.XSSFChart"/> objects.
    /// </summary>
    internal static class PdfChartRenderer
    {
        private static readonly (float R, float G, float B)[] Palette =
        {
            (0.145f, 0.388f, 0.922f), // #2563EB
            (0.063f, 0.725f, 0.506f), // #10B981
            (0.961f, 0.620f, 0.043f), // #F59E0B
            (0.937f, 0.267f, 0.267f), // #EF4444
            (0.545f, 0.361f, 0.965f), // #8B5CF6
            (0.024f, 0.714f, 0.831f), // #06B6D4
            (0.925f, 0.286f, 0.600f), // #EC4899
            (0.392f, 0.455f, 0.545f)  // #64748B
        };

        public static void RenderSheetCharts(
            IWorkbook workbook,
            ISheet sheet,
            float[] colX,
            int maxCol,
            Dictionary<int, (PdfPage Page, float YTop, float RowH)> rowPlacements,
            int lastRow,
            PdfPage fallbackPage,
            float marginLeft,
            float printableW,
            float fallbackY)
        {
            var charts = ChartDataExtractor.ExtractCharts(workbook, sheet);
            if (charts.Count == 0) return;

            float extraY = fallbackY;
            foreach (var chart in charts)
            {
                if (chart.Series.Count == 0) continue;

                PdfPage targetPage = fallbackPage;
                float x, y, w, h;

                if (rowPlacements.TryGetValue(Math.Max(0, chart.Row1), out var startPlacement) &&
                    colX.Length > 1)
                {
                    targetPage = startPlacement.Page;
                    int c1 = Math.Max(0, Math.Min(chart.Col1, maxCol - 1));
                    int c2 = Math.Max(c1 + 1, Math.Min(chart.Col2, maxCol));
                    x = colX[c1];
                    w = Math.Max(150f, colX[c2] - colX[c1]);
                    if (x + w > targetPage.WidthPt - 18f)
                    {
                        w = Math.Max(140f, targetPage.WidthPt - 18f - x);
                    }

                    y = startPlacement.YTop;
                    float accH = startPlacement.RowH;
                    for (int r = chart.Row1 + 1; r < chart.Row2; r++)
                    {
                        if (rowPlacements.TryGetValue(r, out var rp) && ReferenceEquals(rp.Page, targetPage))
                        {
                            accH += rp.RowH;
                        }
                        else
                        {
                            accH += 14f;
                        }
                    }
                    h = Math.Max(110f, Math.Min(accH, targetPage.HeightPt - y - 24f));
                }
                else
                {
                    x = marginLeft;
                    y = Math.Min(extraY, fallbackPage.HeightPt - 160f);
                    w = Math.Min(360f, printableW);
                    h = 140f;
                    extraY += h + 12f;
                }

                DrawChart(targetPage, chart, x, y, w, h);
            }
        }

        private static void DrawChart(PdfPage page, ExtractedChart chart, float x, float y, float w, float h)
        {
            // White card + subtle border
            page.FillRect(x, y, w, h, 1f, 1f, 1f);
            page.DrawLine(x, y, x + w, y, 0.7f, 0.80f, 0.83f, 0.88f);
            page.DrawLine(x, y + h, x + w, y + h, 0.7f, 0.80f, 0.83f, 0.88f);
            page.DrawLine(x, y, x, y + h, 0.7f, 0.80f, 0.83f, 0.88f);
            page.DrawLine(x + w, y, x + w, y + h, 0.7f, 0.80f, 0.83f, 0.88f);

            float topPad = 12f;
            if (!string.IsNullOrWhiteSpace(chart.Title))
            {
                float tw = page.MeasureTextWidth(chart.Title, 9.5f, bold: true);
                page.DrawUnclippedText(chart.Title, x + Math.Max(6f, (w - tw) / 2f), y + 14f, isBold: true, isItalic: false, 9.5f, 0.06f, 0.09f, 0.16f);
                topPad = 24f;
            }

            float bottomPad = chart.HasLegend ? 28f : 18f;
            float leftPad = (chart.Kind == ChartKind.Pie || chart.Kind == ChartKind.Doughnut || chart.Kind == ChartKind.Radar) ? 12f : 34f;
            float rightPad = chart.Kind == ChartKind.Combo ? 34f : 12f;
            float plotX = x + leftPad;
            float plotY = y + topPad;
            float plotW = Math.Max(30f, w - leftPad - rightPad);
            float plotH = Math.Max(30f, h - topPad - bottomPad);

            if (chart.Kind == ChartKind.Pie || chart.Kind == ChartKind.Doughnut)
            {
                DrawPieChart(page, chart.Series[0], plotX, plotY, plotW, plotH, isDoughnut: chart.Kind == ChartKind.Doughnut);
            }
            else if (chart.Kind == ChartKind.Radar)
            {
                DrawRadarChart(page, chart, plotX, plotY, plotW, plotH);
            }
            else if (chart.Kind == ChartKind.Bar)
            {
                DrawHorizontalBarChart(page, chart, plotX, plotY, plotW, plotH);
            }
            else
            {
                DrawCartesianChart(page, chart, plotX, plotY, plotW, plotH);
            }

            if (chart.HasLegend)
            {
                float lx = x + 12f;
                float ly = y + h - 8f;
                var labels = (chart.Kind == ChartKind.Pie || chart.Kind == ChartKind.Doughnut)
                    ? chart.Series[0].Categories
                    : chart.Series.Select(s => s.Name).ToList();

                for (int i = 0; i < labels.Count; i++)
                {
                    var (cr, cg, cb) = Palette[i % Palette.Length];
                    string lbl = string.IsNullOrWhiteSpace(labels[i]) ? $"Item {i + 1}" : labels[i];
                    if (lx + 45f > x + w - 8f) break;
                    page.FillRect(lx, ly - 5.5f, 6f, 6f, cr, cg, cb);
                    page.DrawUnclippedText(lbl, lx + 8f, ly, isBold: false, isItalic: false, 6.5f, 0.28f, 0.33f, 0.41f);
                    lx += Math.Max(38f, page.MeasureTextWidth(lbl, 6.5f, false) + 18f);
                }
            }
        }

        private static void DrawPieChart(PdfPage page, ExtractedChartSeries series, float px, float py, float pw, float ph, bool isDoughnut = false)
        {
            double total = series.Values.Where(v => v > 0).Sum();
            if (total <= 0) return;

            float cx = px + (pw / 2f);
            float cy = py + (ph / 2f);
            float r = Math.Max(10f, (Math.Min(pw, ph) / 2f) - 4f);
            double angle = -Math.PI / 2.0;

            for (int i = 0; i < series.Values.Count; i++)
            {
                double val = series.Values[i];
                if (val <= 0) continue;
                double sweep = (val / total) * Math.PI * 2.0;
                var (cr, cg, cb) = Palette[i % Palette.Length];

                int steps = Math.Max(6, (int)Math.Ceiling(sweep / 0.15));
                var poly = new List<(float X, float YTop)>(steps + 2) { (cx, cy) };
                for (int k = 0; k <= steps; k++)
                {
                    double a = angle + (sweep * k / steps);
                    poly.Add((cx + (float)(r * Math.Cos(a)), cy + (float)(r * Math.Sin(a))));
                }
                page.FillPolygon(poly, cr, cg, cb);
                angle += sweep;
            }

            if (isDoughnut)
            {
                float innerR = r * 0.48f;
                var hole = new List<(float X, float YTop)>(24);
                for (int k = 0; k < 24; k++)
                {
                    double a = (Math.PI * 2.0 * k) / 24.0;
                    hole.Add((cx + (float)(innerR * Math.Cos(a)), cy + (float)(innerR * Math.Sin(a))));
                }
                page.FillPolygon(hole, 1f, 1f, 1f);
            }
        }

        private static void DrawRadarChart(PdfPage page, ExtractedChart chart, float px, float py, float pw, float ph)
        {
            int count = chart.Series.Max(s => s.Values.Count);
            if (count < 3) return;
            double maxVal = chart.Series.SelectMany(s => s.Values).DefaultIfEmpty(1).Max();
            if (maxVal <= 0) maxVal = 1.0;

            float cx = px + (pw / 2f);
            float cy = py + (ph / 2f);
            float r = Math.Max(12f, (Math.Min(pw, ph) / 2f) - 10f);

            // Grid rings + spokes
            for (int ring = 1; ring <= 3; ring++)
            {
                float rr = r * ring / 3f;
                var ringPts = new List<(float X, float YTop)>(count + 1);
                for (int i = 0; i <= count; i++)
                {
                    double a = -Math.PI / 2.0 + (Math.PI * 2.0 * (i % count) / count);
                    ringPts.Add((cx + (float)(rr * Math.Cos(a)), cy + (float)(rr * Math.Sin(a))));
                }
                page.DrawPolyline(ringPts, 0.45f, 0.85f, 0.88f, 0.91f);
            }

            for (int s = 0; s < chart.Series.Count; s++)
            {
                var ser = chart.Series[s];
                var (cr, cg, cb) = Palette[s % Palette.Length];
                var pts = new List<(float X, float YTop)>(count + 1);
                for (int i = 0; i <= count; i++)
                {
                    int idx = i % count;
                    double v = idx < ser.Values.Count ? Math.Max(0, ser.Values[idx]) : 0;
                    float rv = (float)(v / maxVal * r);
                    double a = -Math.PI / 2.0 + (Math.PI * 2.0 * idx / count);
                    pts.Add((cx + (float)(rv * Math.Cos(a)), cy + (float)(rv * Math.Sin(a))));
                }
                page.DrawPolyline(pts, 1.4f, cr, cg, cb);
            }
        }

        private static void DrawHorizontalBarChart(PdfPage page, ExtractedChart chart, float px, float py, float pw, float ph)
        {
            double maxVal = chart.Series.SelectMany(s => s.Values).DefaultIfEmpty(0).Max();
            if (maxVal <= 0) maxVal = 1.0;

            int catCount = chart.Series.Max(s => s.Values.Count);
            if (catCount == 0) return;

            page.DrawLine(px, py, px, py + ph, 0.7f, 0.58f, 0.64f, 0.72f);
            page.DrawLine(px, py + ph, px + pw, py + ph, 0.7f, 0.58f, 0.64f, 0.72f);

            float groupH = ph / catCount;
            float barH = Math.Max(2.5f, (groupH * 0.72f) / chart.Series.Count);
            var cats = chart.Series[0].Categories;

            for (int i = 0; i < catCount; i++)
            {
                float gy = py + (i * groupH) + (groupH * 0.14f);
                string lbl = i < cats.Count ? cats[i] : (i + 1).ToString(CultureInfo.InvariantCulture);
                float lw = page.MeasureTextWidth(lbl, 6.5f, false);
                page.DrawUnclippedText(lbl, Math.Max(px - 30f, px - 3f - lw), gy + (groupH * 0.45f), false, false, 6.5f, 0.28f, 0.33f, 0.41f);

                for (int s = 0; s < chart.Series.Count; s++)
                {
                    if (i >= chart.Series[s].Values.Count) continue;
                    double v = Math.Max(0, chart.Series[s].Values[i]);
                    float bw = (float)(v / maxVal * pw);
                    var (cr, cg, cb) = Palette[s % Palette.Length];
                    page.FillRect(px, gy + (s * barH), bw, Math.Max(1f, barH - 0.8f), cr, cg, cb);
                }
            }
        }

        private static void DrawCartesianChart(PdfPage page, ExtractedChart chart, float px, float py, float pw, float ph)
        {
            double minVal = Math.Min(0.0, chart.Series.SelectMany(s => s.Values).DefaultIfEmpty(0).Min());
            double maxVal = Math.Max(0.0, chart.Series.SelectMany(s => s.Values).DefaultIfEmpty(1).Max());
            double span = maxVal - minVal;
            if (span < 1e-9) span = 1.0;

            for (int t = 0; t <= 4; t++)
            {
                float frac = t / 4f;
                float gy = py + ph - (frac * ph);
                double tv = minVal + (frac * span);
                page.DrawLine(px, gy, px + pw, gy, 0.45f, 0.89f, 0.91f, 0.94f);
                string lbl = tv.ToString("0.##", CultureInfo.InvariantCulture);
                float lw = page.MeasureTextWidth(lbl, 6f, false);
                page.DrawUnclippedText(lbl, Math.Max(px - 30f, px - 3f - lw), gy + 2f, false, false, 6f, 0.39f, 0.45f, 0.55f);
            }

            page.DrawLine(px, py, px, py + ph, 0.7f, 0.58f, 0.64f, 0.72f);
            page.DrawLine(px, py + ph, px + pw, py + ph, 0.7f, 0.58f, 0.64f, 0.72f);

            int catCount = chart.Series.Max(s => s.Values.Count);
            if (catCount == 0) return;

            float zeroY = py + ph - (float)((0.0 - minVal) / span * ph);
            var cats = chart.Series[0].Categories;

            if (chart.Kind == ChartKind.Column || chart.Kind == ChartKind.Combo)
            {
                var primarySeries = chart.Series.Where(s => !s.IsSecondaryAxis).ToList();
                var secondarySeries = chart.Series.Where(s => s.IsSecondaryAxis).ToList();
                if (primarySeries.Count == 0) primarySeries = chart.Series;

                double pMin = Math.Min(0.0, primarySeries.SelectMany(s => s.Values).DefaultIfEmpty(0).Min());
                double pMax = Math.Max(0.0, primarySeries.SelectMany(s => s.Values).DefaultIfEmpty(1).Max());
                double pSpan = Math.Max(1e-9, pMax - pMin);
                float pZeroY = py + ph - (float)((0.0 - pMin) / pSpan * ph);

                float groupW = pw / catCount;
                float barW = Math.Max(2.5f, (groupW * 0.72f) / primarySeries.Count);
                for (int i = 0; i < catCount; i++)
                {
                    float gx = px + (i * groupW) + (groupW * 0.14f);
                    string lbl = i < cats.Count ? cats[i] : (i + 1).ToString(CultureInfo.InvariantCulture);
                    float lw = page.MeasureTextWidth(lbl, 6f, false);
                    page.DrawUnclippedText(lbl, px + ((i + 0.5f) * groupW) - (lw / 2f), py + ph + 8f, false, false, 6f, 0.28f, 0.33f, 0.41f);

                    for (int s = 0; s < primarySeries.Count; s++)
                    {
                        if (i >= primarySeries[s].Values.Count) continue;
                        double v = primarySeries[s].Values[i];
                        float vy = py + ph - (float)((v - pMin) / pSpan * ph);
                        float top = Math.Min(pZeroY, vy);
                        float bh = Math.Max(1f, Math.Abs(pZeroY - vy));
                        var (cr, cg, cb) = Palette[s % Palette.Length];
                        float bx = gx + (s * barW);
                        page.FillRect(bx, top, Math.Max(1.2f, barW - 0.8f), bh, cr, cg, cb);

                        if (chart.ShowDataLabels)
                        {
                            string dl = v.ToString("0.##", CultureInfo.InvariantCulture);
                            page.DrawUnclippedText(dl, bx, Math.Max(py + 6f, top - 2f), false, false, 5.5f, 0.15f, 0.20f, 0.28f);
                        }
                    }
                }

                // Draw secondary Y-axis + line overlay for Combo charts
                if (secondarySeries.Count > 0)
                {
                    double sMin = Math.Min(0.0, secondarySeries.SelectMany(s => s.Values).DefaultIfEmpty(0).Min());
                    double sMax = Math.Max(0.0, secondarySeries.SelectMany(s => s.Values).DefaultIfEmpty(1).Max());
                    double sSpan = Math.Max(1e-9, sMax - sMin);
                    page.DrawLine(px + pw, py, px + pw, py + ph, 0.7f, 0.58f, 0.64f, 0.72f);
                    for (int t = 0; t <= 4; t++)
                    {
                        float frac = t / 4f;
                        float gy = py + ph - (frac * ph);
                        double tv = sMin + (frac * sSpan);
                        page.DrawUnclippedText(tv.ToString("0.##", CultureInfo.InvariantCulture), px + pw + 3f, gy + 2f, false, false, 6f, 0.39f, 0.45f, 0.55f);
                    }

                    for (int s = 0; s < secondarySeries.Count; s++)
                    {
                        var ser = secondarySeries[s];
                        var (cr, cg, cb) = Palette[(primarySeries.Count + s) % Palette.Length];
                        var pts = new List<(float X, float YTop)>(ser.Values.Count);
                        for (int i = 0; i < ser.Values.Count; i++)
                        {
                            float cx = px + ((i + 0.5f) * groupW);
                            float cy = py + ph - (float)((ser.Values[i] - sMin) / sSpan * ph);
                            pts.Add((cx, cy));
                        }
                        if (pts.Count >= 2) page.DrawPolyline(pts, 1.6f, cr, cg, cb);
                    }
                }

                // Linear trendline overlay on first primary series if requested
                if (primarySeries.Count > 0 && primarySeries[0].HasTrendline && primarySeries[0].Values.Count >= 2)
                {
                    DrawLinearTrendline(page, primarySeries[0].Values, px, py, pw, ph, pMin, pSpan, groupW);
                }
            }
            else if (chart.Kind == ChartKind.Scatter)
            {
                double minX = chart.Series.SelectMany(s => s.XValues).DefaultIfEmpty(0).Min();
                double maxX = chart.Series.SelectMany(s => s.XValues).DefaultIfEmpty(1).Max();
                double spanX = maxX - minX;
                if (spanX < 1e-9) spanX = 1.0;

                for (int s = 0; s < chart.Series.Count; s++)
                {
                    var (cr, cg, cb) = Palette[s % Palette.Length];
                    var ser = chart.Series[s];
                    int count = Math.Min(ser.XValues.Count, ser.Values.Count);
                    for (int i = 0; i < count; i++)
                    {
                        float cx = px + (float)((ser.XValues[i] - minX) / spanX * pw);
                        float cy = py + ph - (float)((ser.Values[i] - minVal) / span * ph);
                        page.FillRect(cx - 2f, cy - 2f, 4f, 4f, cr, cg, cb);
                    }
                }
            }
            else
            {
                for (int i = 0; i < catCount; i++)
                {
                    float cx = catCount == 1 ? px + (pw / 2f) : px + (pw * i / (catCount - 1));
                    string lbl = i < cats.Count ? cats[i] : (i + 1).ToString(CultureInfo.InvariantCulture);
                    float lw = page.MeasureTextWidth(lbl, 6f, false);
                    page.DrawUnclippedText(lbl, cx - (lw / 2f), py + ph + 8f, false, false, 6f, 0.28f, 0.33f, 0.41f);
                }

                for (int s = 0; s < chart.Series.Count; s++)
                {
                    var ser = chart.Series[s];
                    if (ser.Values.Count == 0) continue;
                    var (cr, cg, cb) = Palette[s % Palette.Length];
                    var pts = new List<(float X, float YTop)>(ser.Values.Count);
                    for (int i = 0; i < ser.Values.Count; i++)
                    {
                        float cx = catCount == 1 ? px + (pw / 2f) : px + (pw * i / (catCount - 1));
                        float cy = py + ph - (float)((ser.Values[i] - minVal) / span * ph);
                        pts.Add((cx, cy));
                    }

                    if (chart.Kind == ChartKind.Area && pts.Count >= 2)
                    {
                        var poly = new List<(float X, float YTop)>(pts.Count + 2)
                        {
                            (pts[0].X, zeroY)
                        };
                        poly.AddRange(pts);
                        poly.Add((pts[pts.Count - 1].X, zeroY));
                        // Lighter tint for area fill
                        page.FillPolygon(poly, cr + ((1f - cr) * 0.65f), cg + ((1f - cg) * 0.65f), cb + ((1f - cb) * 0.65f));
                    }

                    if (pts.Count >= 2)
                    {
                        page.DrawPolyline(pts, 1.5f, cr, cg, cb);
                    }
                }
            }
        }

        private static void DrawLinearTrendline(
            PdfPage page,
            List<double> values,
            float px, float py, float pw, float ph,
            double minVal, double span, float groupW)
        {
            int n = values.Count;
            double sumX = 0, sumY = 0, sumXY = 0, sumXX = 0;
            for (int i = 0; i < n; i++)
            {
                sumX += i;
                sumY += values[i];
                sumXY += i * values[i];
                sumXX += i * i;
            }
            double denom = (n * sumXX) - (sumX * sumX);
            if (Math.Abs(denom) < 1e-12) return;
            double slope = ((n * sumXY) - (sumX * sumY)) / denom;
            double intercept = (sumY - (slope * sumX)) / n;

            float x1 = px + (0.5f * groupW);
            float y1 = py + ph - (float)((intercept - minVal) / span * ph);
            float x2 = px + (((n - 1) + 0.5f) * groupW);
            float y2 = py + ph - (float)(((intercept + (slope * (n - 1))) - minVal) / span * ph);
            page.DrawLine(x1, y1, x2, y2, 1.1f, 0.93f, 0.27f, 0.27f);
        }
    }
}
