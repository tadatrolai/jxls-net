using System;
using System.Globalization;
using Jxls.Area;
using Jxls.Command;
using Jxls.Common;
using Jxls.Transform.Npoi;
using NPOI.SS.UserModel;
using QRCoder;

namespace Jxls.Npoi.Barcodes
{
    /// <summary>
    /// Renders a cross-platform PNG QR code into the target area using <c>QRCoder</c> (no System.Drawing dependency).
    /// Usage in Excel cell comment:
    /// <c>jx:qr(value="invoice.QrPayload" lastCell="B4")</c>,
    /// <c>jx:qr(value="url" pixelsPerModule="12" ecc="Q" lastCell="C5")</c>.
    /// </summary>
    public class QrCodeCommand : AbstractCommand
    {
        public const string CommandName = "qr";

        private IArea? _area;

        /// <summary>Expression evaluating to the QR payload text (or <see langword="null"/> to skip rendering).</summary>
        public string? Value { get; set; }

        /// <summary>Error correction level: <c>L</c>, <c>M</c> (default), <c>Q</c>, or <c>H</c>.</summary>
        public string? Ecc { get; set; } = "M";

        /// <summary>Pixel width/height of each QR module (default <c>10</c>, minimum <c>1</c>).</summary>
        public int PixelsPerModule { get; set; } = 10;

        /// <summary>Optional horizontal resize scale factor.</summary>
        public double? ScaleXValue { get; private set; }

        /// <summary>Optional vertical resize scale factor.</summary>
        public double? ScaleYValue { get; private set; }

        public string? ScaleX
        {
            get => ScaleXValue?.ToString(CultureInfo.InvariantCulture);
            set => ScaleXValue = string.IsNullOrWhiteSpace(value)
                ? null
                : double.Parse(value, CultureInfo.InvariantCulture);
        }

        public string? ScaleY
        {
            get => ScaleYValue?.ToString(CultureInfo.InvariantCulture);
            set => ScaleYValue = string.IsNullOrWhiteSpace(value)
                ? null
                : double.Parse(value, CultureInfo.InvariantCulture);
        }

        public override string Name => CommandName;

        public override ICommand AddArea(IArea area)
        {
            if (area == null)
            {
                return this;
            }
            if (AreaList.Count >= 1)
            {
                throw new JxlsException("You can only add 1 area to 'qr' command.");
            }
            _area = area;
            return base.AddArea(area);
        }

        public override Size ApplyAt(CellRef cellRef, IContext context)
        {
            IArea area = _area ?? throw new InvalidOperationException("No area is defined for qr command.");

            if (string.IsNullOrWhiteSpace(Value))
            {
                return area.Size;
            }

            object? evaluated = context.Evaluate(Value!);
            string? payload = evaluated?.ToString();
            if (string.IsNullOrEmpty(payload))
            {
                return area.Size;
            }

            byte[] pngBytes = GenerateQrPng(payload!, ParseEccLevel(Ecc), Math.Max(1, PixelsPerModule));

            if (area.Transformer is not NpoiTransformer transformer)
            {
                return area.Size;
            }

            PreserveCellStyles(transformer, area.AreaRef, new AreaRef(cellRef, area.Size));

            var anchorAreaSize = new Size(area.Size.Width + 1, area.Size.Height + 1);
            var anchorArea = new AreaRef(cellRef, anchorAreaSize);
            EmbedPng(transformer.Workbook, anchorArea, pngBytes, ScaleXValue, ScaleYValue);

            return area.Size;
        }

        /// <summary>
        /// Generates a PNG QR code byte array for <paramref name="payload"/> using <see cref="PngByteQRCode"/>.
        /// </summary>
        public static byte[] GenerateQrPng(string payload, QRCodeGenerator.ECCLevel eccLevel = QRCodeGenerator.ECCLevel.M, int pixelsPerModule = 10)
        {
            if (payload == null) throw new ArgumentNullException(nameof(payload));
            using var generator = new QRCodeGenerator();
            using var qrData = generator.CreateQrCode(payload, eccLevel);
            using var qrCode = new PngByteQRCode(qrData);
            return qrCode.GetGraphic(Math.Max(1, pixelsPerModule));
        }

        private static QRCodeGenerator.ECCLevel ParseEccLevel(string? ecc)
        {
            return (ecc ?? "M").Trim().ToUpperInvariant() switch
            {
                "L" => QRCodeGenerator.ECCLevel.L,
                "M" => QRCodeGenerator.ECCLevel.M,
                "Q" => QRCodeGenerator.ECCLevel.Q,
                "H" => QRCodeGenerator.ECCLevel.H,
                _ => throw new JxlsException($"Unknown QR ECC level '{ecc}'. Expected L, M, Q, or H.")
            };
        }

        private static void PreserveCellStyles(NpoiTransformer transformer, AreaRef srcArea, AreaRef targetArea)
        {
            if (srcArea.SheetName == null || targetArea.SheetName == null)
            {
                return;
            }
            ISheet? targetSheet = transformer.Workbook.GetSheet(targetArea.SheetName);
            if (targetSheet == null)
            {
                return;
            }
            int height = Math.Max(1, targetArea.LastCellRef.Row - targetArea.FirstCellRef.Row + 1);
            int width = Math.Max(1, targetArea.LastCellRef.Col - targetArea.FirstCellRef.Col + 1);
            for (int r = 0; r < height; r++)
            {
                for (int c = 0; c < width; c++)
                {
                    var srcCellRef = new CellRef(srcArea.SheetName, srcArea.FirstCellRef.Row + r, srcArea.FirstCellRef.Col + c);
                    ICellStyle? srcStyle = transformer.GetCellStyle(srcCellRef);
                    if (srcStyle == null)
                    {
                        continue;
                    }
                    int destRowIdx = targetArea.FirstCellRef.Row + r;
                    int destColIdx = targetArea.FirstCellRef.Col + c;
                    IRow destRow = targetSheet.GetRow(destRowIdx) ?? targetSheet.CreateRow(destRowIdx);
                    ICell destCell = destRow.GetCell(destColIdx) ?? destRow.CreateCell(destColIdx);
                    destCell.CellStyle = srcStyle;
                }
            }
        }

        private static void EmbedPng(IWorkbook workbook, AreaRef areaRef, byte[] pngBytes, double? scaleX, double? scaleY)
        {
            int pictureIdx = workbook.AddPicture(pngBytes, PictureType.PNG);
            bool resize = scaleX.HasValue && scaleY.HasValue;
            ICreationHelper helper = workbook.GetCreationHelper();
            string sheetName = areaRef.SheetName!;
            ISheet sheet = workbook.GetSheet(sheetName) ?? workbook.CreateSheet(sheetName);
            IDrawing<IShape> drawing = sheet.CreateDrawingPatriarch();
            IClientAnchor anchor = helper.CreateClientAnchor();
            anchor.Col1 = areaRef.FirstCellRef.Col;
            anchor.Row1 = areaRef.FirstCellRef.Row;
            if (resize)
            {
                anchor.AnchorType = AnchorType.MoveDontResize;
                anchor.Col2 = -1;
                anchor.Row2 = -1;
            }
            else
            {
                anchor.Col2 = areaRef.LastCellRef.Col;
                anchor.Row2 = areaRef.LastCellRef.Row;
            }
            IPicture picture = drawing.CreatePicture(anchor, pictureIdx);
            if (resize)
            {
                picture.Resize(scaleX!.Value, scaleY!.Value);
            }
        }
    }
}
