using System;
using System.Collections.Generic;
using System.Globalization;
using System.Linq;
using Jxls.Command.Npoi;
using Jxls.Common;
using NPOI.SS.UserModel;
using NPOI.XSSF.Streaming;
using NPOI.XSSF.UserModel;

namespace Jxls.Transform.Npoi
{
    /// <summary>
    /// Pre-write action that materializes <c>jx:shape</c> definitions into native OOXML
    /// <see cref="XSSFSimpleShape"/> DrawingML objects after template expansion.
    /// Automatically registered by <see cref="JxlsNpoiTemplateFillerBuilder"/>.
    /// </summary>
    public sealed class ShapePreWriteAction : IPreWriteAction
    {
        public void PreWrite(ITransformer transformer, IPublicContext context)
        {
            if (transformer is not NpoiTransformer npoiTransformer)
            {
                return;
            }

            var workbook = npoiTransformer.Workbook;
            var targetWb = workbook is SXSSFWorkbook sxssf ? (IWorkbook)sxssf.XssfWorkbook : workbook;

            if (!ShapeCommand.WorkbookShapes.TryGetValue(targetWb, out var shapes) || shapes.Count == 0)
            {
                return;
            }

            if (targetWb is not XSSFWorkbook xssfWorkbook)
            {
                return; // OOXML DrawingML shapes require .xlsx
            }

            List<ShapeDefinition> snapshot;
            lock (shapes)
            {
                snapshot = shapes.ToList();
                shapes.Clear();
            }

            foreach (var def in snapshot)
            {
                var sheet = xssfWorkbook.GetSheet(def.SheetName) as XSSFSheet;
                if (sheet == null) continue;

                var drawing = (XSSFDrawing)sheet.CreateDrawingPatriarch();
                var anchor = (XSSFClientAnchor)drawing.CreateAnchor(
                    0, 0, 0, 0,
                    def.AnchorCol, def.AnchorRow,
                    def.AnchorCol + def.WidthCols, def.AnchorRow + def.HeightRows);

                var shape = drawing.CreateSimpleShape(anchor);
                shape.ShapeType = MapShapeType(def.ShapeType);

                if (TryParseHexRgb(def.FillHex, out byte fr, out byte fg, out byte fb))
                {
                    shape.SetFillColor(fr, fg, fb);
                }

                if (TryParseHexRgb(def.BorderColorHex, out byte br, out byte bg, out byte bb))
                {
                    shape.SetLineStyleColor(br, bg, bb);
                }

                if (!string.IsNullOrEmpty(def.Text))
                {
                    var richText = new XSSFRichTextString(def.Text);
                    var font = (XSSFFont)xssfWorkbook.CreateFont();
                    font.FontHeightInPoints = def.FontSize;
                    font.IsBold = def.Bold;
                    if (TryParseHexRgb(def.TextColorHex, out byte tr, out byte tg, out byte tb))
                    {
                        font.SetColor(new XSSFColor(new[] { tr, tg, tb }, null));
                    }
                    richText.ApplyFont(font);
                    shape.SetText(richText);
                }
            }
        }

        private static int MapShapeType(string rawType)
        {
            return rawType.Trim().ToLowerInvariant() switch
            {
                "rect" or "rectangle" => (int)ShapeTypes.Rectangle,
                "roundrect" or "roundedrect" or "roundrectangle" => (int)ShapeTypes.RoundedRectangle,
                "callout" or "wedgecallout" => (int)ShapeTypes.WedgeRoundRectangleCallout,
                "arrowright" or "rightarrow" => (int)ShapeTypes.RightArrow,
                "arrowleft" or "leftarrow" => (int)ShapeTypes.LeftArrow,
                "ellipse" or "oval" or "circle" => (int)ShapeTypes.Ellipse,
                "banner" or "ribbon" => (int)ShapeTypes.Ribbon,
                "diamond" => (int)ShapeTypes.Diamond,
                "star" or "star5" => (int)ShapeTypes.Star5,
                _ => (int)ShapeTypes.RoundedRectangle
            };
        }

        private static bool TryParseHexRgb(string? hex, out byte r, out byte g, out byte b)
        {
            r = g = b = 0;
            if (string.IsNullOrWhiteSpace(hex)) return false;
            string clean = hex!.Trim().TrimStart('#');
            if (clean.Length != 6) return false;
            return byte.TryParse(clean.Substring(0, 2), NumberStyles.HexNumber, CultureInfo.InvariantCulture, out r)
                && byte.TryParse(clean.Substring(2, 2), NumberStyles.HexNumber, CultureInfo.InvariantCulture, out g)
                && byte.TryParse(clean.Substring(4, 2), NumberStyles.HexNumber, CultureInfo.InvariantCulture, out b);
        }
    }
}
