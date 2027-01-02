using System;
using System.Collections.Generic;
using System.Globalization;
using System.Linq;
using Jxls.Command.Npoi;
using Jxls.Common;
using NPOI.OpenXmlFormats.Spreadsheet;
using NPOI.SS.UserModel;
using NPOI.SS.Util;
using NPOI.XSSF.Streaming;
using NPOI.XSSF.UserModel;

namespace Jxls.Transform.Npoi
{
    /// <summary>
    /// Pre-write action that consolidates and applies <c>jx:format</c> conditional formatting rules
    /// (<c>dataBar</c>, <c>colorScale</c>, <c>iconSet</c>, <c>cellIs</c>, <c>expression</c>, <c>top10</c>, <c>duplicate</c>)
    /// across expanded ranges after all <c>jx:each</c> iterations complete.
    /// Automatically registered by <see cref="JxlsNpoiTemplateFillerBuilder"/>.
    /// </summary>
    public sealed class FormatPreWriteAction : IPreWriteAction
    {
        public void PreWrite(ITransformer transformer, IPublicContext context)
        {
            if (transformer is not NpoiTransformer npoiTransformer)
            {
                return;
            }

            var workbook = npoiTransformer.Workbook;
            var targetWb = workbook is SXSSFWorkbook sxssf ? (IWorkbook)sxssf.XssfWorkbook : workbook;

            if (!FormatCommand.WorkbookFormatRules.TryGetValue(targetWb, out var entries) || entries.Count == 0)
            {
                return;
            }

            List<FormatRuleEntry> snapshot;
            lock (entries)
            {
                snapshot = entries.ToList();
                entries.Clear();
            }

            foreach (var group in snapshot.GroupBy(e => (Sheet: e.SheetName, Key: e.OriginKey)))
            {
                var first = group.First();
                var sheet = targetWb.GetSheet(first.SheetName);
                if (sheet == null) continue;

                int minRow = group.Min(e => e.FirstRow);
                int maxRow = group.Max(e => e.LastRow);
                int minCol = group.Min(e => e.FirstCol);
                int maxCol = group.Max(e => e.LastCol);
                var range = new CellRangeAddress(minRow, maxRow, minCol, maxCol);

                ApplyRule(targetWb, sheet, first, range);
            }
        }

        private static void ApplyRule(IWorkbook workbook, ISheet sheet, FormatRuleEntry def, CellRangeAddress range)
        {
            var cf = sheet.SheetConditionalFormatting;
            var regions = new[] { range };

            switch (def.RuleType)
            {
                case "databar":
                {
                    if (sheet is not XSSFSheet) return;
                    var barColor = ParseXssfColor(def.Color, "#3B82F6");
                    var rule = cf.CreateConditionalFormattingRule(barColor);
                    var dataBar = rule.DataBarFormatting;
                    if (dataBar != null)
                    {
                        dataBar.MinThreshold.RangeType = RangeType.MIN;
                        dataBar.MaxThreshold.RangeType = RangeType.MAX;
                    }
                    cf.AddConditionalFormatting(regions, rule);
                    break;
                }

                case "colorscale":
                {
                    if (sheet is not XSSFSheet) return;
                    var rule = cf.CreateConditionalFormattingColorScaleRule();
                    var scale = rule.ColorScaleFormatting;
                    if (scale != null)
                    {
                        bool hasExplicitMinOrMax = !string.IsNullOrWhiteSpace(def.MinColor) || !string.IsNullOrWhiteSpace(def.MaxColor);
                        bool twoColor = hasExplicitMinOrMax && string.IsNullOrWhiteSpace(def.MidColor);

                        if (twoColor)
                        {
                            scale.NumControlPoints = 2;
                            scale.Thresholds[0].RangeType = RangeType.MIN;
                            scale.Thresholds[1].RangeType = RangeType.MAX;
                            scale.Colors = new IColor[]
                            {
                                ParseXssfColor(def.MinColor, "#F8696B"),
                                ParseXssfColor(def.MaxColor, "#63BE7B")
                            };
                        }
                        else
                        {
                            scale.NumControlPoints = 3;
                            scale.Thresholds[0].RangeType = RangeType.MIN;
                            scale.Thresholds[1].RangeType = RangeType.PERCENTILE;
                            scale.Thresholds[1].Value = 50.0;
                            scale.Thresholds[2].RangeType = RangeType.MAX;
                            scale.Colors = new IColor[]
                            {
                                ParseXssfColor(def.MinColor, "#F8696B"),
                                ParseXssfColor(def.MidColor, "#FFEB84"),
                                ParseXssfColor(def.MaxColor, "#63BE7B")
                            };
                        }
                    }
                    cf.AddConditionalFormatting(regions, rule);
                    break;
                }

                case "iconset":
                {
                    if (sheet is not XSSFSheet) return;
                    var iconSet = ParseIconSet(def.IconSet);
                    var rule = cf.CreateConditionalFormattingRule(iconSet);
                    cf.AddConditionalFormatting(regions, rule);
                    break;
                }

                case "cellis":
                {
                    var op = ParseComparisonOperator(def.Operator);
                    string f1 = string.IsNullOrWhiteSpace(def.Formula) ? "0" : def.Formula;
                    var rule = (op == ComparisonOperator.Between || op == ComparisonOperator.NotBetween)
                        ? cf.CreateConditionalFormattingRule(op, f1, string.IsNullOrWhiteSpace(def.Formula2) ? f1 : def.Formula2)
                        : cf.CreateConditionalFormattingRule(op, f1);
                    ApplyVisualFormatting(rule, def.Color, def.FontColor);
                    cf.AddConditionalFormatting(regions, rule);
                    break;
                }

                case "expression":
                {
                    if (string.IsNullOrWhiteSpace(def.Formula)) return;
                    var rule = cf.CreateConditionalFormattingRule(def.Formula);
                    ApplyVisualFormatting(rule, def.Color, def.FontColor);
                    cf.AddConditionalFormatting(regions, rule);
                    break;
                }

                case "top10":
                {
                    if (sheet is XSSFSheet xssfSheet)
                    {
                        AddNativeOoxmlSpecialRule(
                            workbook,
                            xssfSheet,
                            range,
                            ST_CfType.top10,
                            def.Color,
                            def.FontColor,
                            rank: ParsePositiveUInt(def.Rank, 10),
                            bottom: ParseBool(def.Bottom),
                            percent: ParseBool(def.Percent));
                    }
                    break;
                }

                case "duplicate":
                {
                    if (sheet is XSSFSheet xssfSheet)
                    {
                        AddNativeOoxmlSpecialRule(
                            workbook,
                            xssfSheet,
                            range,
                            ST_CfType.duplicateValues,
                            def.Color,
                            def.FontColor);
                    }
                    break;
                }
            }
        }

        private static void AddNativeOoxmlSpecialRule(
            IWorkbook workbook,
            XSSFSheet xssfSheet,
            CellRangeAddress range,
            ST_CfType cfType,
            string? fillColorHex,
            string? fontColorHex,
            uint rank = 10,
            bool bottom = false,
            bool percent = false)
        {
            var xssfWb = (XSSFWorkbook)workbook;
            var stylesSource = xssfWb.GetStylesSource();

            var dxf = new CT_Dxf();
            if (!string.IsNullOrWhiteSpace(fillColorHex) || string.IsNullOrWhiteSpace(fontColorHex))
            {
                var bgRgb = ParseRgbBytes(fillColorHex, "#FEF08A");
                dxf.fill = new CT_Fill
                {
                    patternFill = new CT_PatternFill
                    {
                        patternType = ST_PatternType.solid,
                        bgColor = new CT_Color { rgb = bgRgb, rgbSpecified = true }
                    }
                };
            }

            if (!string.IsNullOrWhiteSpace(fontColorHex))
            {
                var fgRgb = ParseRgbBytes(fontColorHex, "#991B1B");
                dxf.font = new CT_Font
                {
                    color = new List<CT_Color> { new CT_Color { rgb = fgRgb, rgbSpecified = true } }
                };
            }

            int dxfId = stylesSource.PutDxf(dxf) - 1;

            var ctRule = new CT_CfRule
            {
                type = cfType,
                typeSpecified = true,
                dxfId = (uint)Math.Max(0, dxfId),
                dxfIdSpecified = true,
                priority = NextPriority(xssfSheet)
            };

            if (cfType == ST_CfType.top10)
            {
                ctRule.rank = rank;
                ctRule.bottom = bottom;
                ctRule.percent = percent;
            }

            var ctCf = new CT_ConditionalFormatting
            {
                sqref = range.FormatAsString(),
                cfRule = new List<CT_CfRule> { ctRule }
            };

            xssfSheet.GetCTWorksheet().conditionalFormatting.Add(ctCf);
        }

        private static int NextPriority(XSSFSheet sheet)
        {
            int max = 0;
            var list = sheet.GetCTWorksheet().conditionalFormatting;
            if (list != null)
            {
                foreach (var cf in list)
                {
                    if (cf.cfRule == null) continue;
                    foreach (var r in cf.cfRule)
                    {
                        if (r.priority > max) max = r.priority;
                    }
                }
            }
            return max + 1;
        }

        private static void ApplyVisualFormatting(IConditionalFormattingRule rule, string? fillHex, string? fontHex)
        {
            if (!string.IsNullOrWhiteSpace(fillHex))
            {
                var pattern = rule.CreatePatternFormatting();
                pattern.FillBackgroundColorColor = ParseXssfColor(fillHex, "#FEF08A");
                pattern.FillPattern = FillPattern.SolidForeground;
            }

            if (!string.IsNullOrWhiteSpace(fontHex))
            {
                var font = rule.CreateFontFormatting();
                font.FontColor = ParseXssfColor(fontHex, "#991B1B");
            }
        }

        private static XSSFColor ParseXssfColor(string? hex, string fallbackHex)
        {
            return new XSSFColor(ParseRgbBytes(hex, fallbackHex), null);
        }

        private static byte[] ParseRgbBytes(string? hex, string fallbackHex)
        {
            string clean = string.IsNullOrWhiteSpace(hex) ? fallbackHex : hex!.Trim();
            if (clean.StartsWith("#", StringComparison.Ordinal)) clean = clean.Substring(1);
            if (clean.Length == 8) clean = clean.Substring(2); // strip alpha
            if (clean.Length != 6 ||
                !byte.TryParse(clean.Substring(0, 2), NumberStyles.HexNumber, CultureInfo.InvariantCulture, out byte r) ||
                !byte.TryParse(clean.Substring(2, 2), NumberStyles.HexNumber, CultureInfo.InvariantCulture, out byte g) ||
                !byte.TryParse(clean.Substring(4, 2), NumberStyles.HexNumber, CultureInfo.InvariantCulture, out byte b))
            {
                string fb = fallbackHex.TrimStart('#');
                return new[]
                {
                    byte.Parse(fb.Substring(0, 2), NumberStyles.HexNumber, CultureInfo.InvariantCulture),
                    byte.Parse(fb.Substring(2, 2), NumberStyles.HexNumber, CultureInfo.InvariantCulture),
                    byte.Parse(fb.Substring(4, 2), NumberStyles.HexNumber, CultureInfo.InvariantCulture)
                };
            }
            return new[] { r, g, b };
        }

        private static IconSet ParseIconSet(string? raw)
        {
            string key = (raw ?? string.Empty).Trim().ToLowerInvariant();
            return key switch
            {
                "3arrows" => IconSet.GYR_3_ARROW,
                "3arrowsgray" => IconSet.GREY_3_ARROWS,
                "3flags" => IconSet.GYR_3_FLAGS,
                "3trafficlights1" or "3trafficlights" => IconSet.GYR_3_TRAFFIC_LIGHTS,
                "3trafficlights2" => IconSet.GYR_3_TRAFFIC_LIGHTS_BOX,
                "3signs" => IconSet.GYR_3_SHAPES,
                "3symbols" => IconSet.GYR_3_SYMBOLS_CIRCLE,
                "3symbols2" => IconSet.GYR_3_SYMBOLS,
                "4arrows" => IconSet.GYR_4_ARROWS,
                "4arrowsgray" => IconSet.GREY_4_ARROWS,
                "4rating" or "4ratings" => IconSet.RATINGS_4,
                "4trafficlights" => IconSet.GYRB_4_TRAFFIC_LIGHTS,
                "5arrows" => IconSet.GYYYR_5_ARROWS,
                "5arrowsgray" => IconSet.GREY_5_ARROWS,
                "5rating" or "5ratings" => IconSet.RATINGS_5,
                "5quarters" => IconSet.QUARTERS_5,
                _ => IconSet.GYR_3_TRAFFIC_LIGHTS
            };
        }

        private static ComparisonOperator ParseComparisonOperator(string? raw)
        {
            return (raw ?? string.Empty).Trim().ToLowerInvariant() switch
            {
                "gt" or ">" => ComparisonOperator.GreaterThan,
                "ge" or "gte" or ">=" => ComparisonOperator.GreaterThanOrEqual,
                "lt" or "<" => ComparisonOperator.LessThan,
                "le" or "lte" or "<=" => ComparisonOperator.LessThanOrEqual,
                "eq" or "=" or "==" => ComparisonOperator.Equal,
                "ne" or "!=" or "<>" => ComparisonOperator.NotEqual,
                "between" => ComparisonOperator.Between,
                "notbetween" => ComparisonOperator.NotBetween,
                _ => ComparisonOperator.GreaterThan
            };
        }

        private static uint ParsePositiveUInt(string? raw, uint fallback)
            => uint.TryParse(raw, NumberStyles.Integer, CultureInfo.InvariantCulture, out uint v) && v > 0 ? v : fallback;

        private static bool ParseBool(string? raw)
            => string.Equals(raw?.Trim(), "true", StringComparison.OrdinalIgnoreCase) || raw?.Trim() == "1";
    }
}
