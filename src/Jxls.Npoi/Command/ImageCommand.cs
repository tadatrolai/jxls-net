using System;
using System.Globalization;
using System.IO;
using Jxls.Area;
using Jxls.Common;
using Jxls.Transform.Npoi;
using NPOI.SS.UserModel;

namespace Jxls.Command.Npoi
{
    /// <summary>
    /// Implements image rendering (jx:image).
    /// </summary>
    public class ImageCommand : AbstractCommand
    {
        public const string CommandName = "image";

        private byte[]? _imageBytes;
        private IArea? _area;

        public ImageType ImageType { get; set; } = ImageType.PNG;
        public string? Src { get; set; }
        public double? ScaleXValue { get; private set; }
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

        public ImageCommand()
        {
        }

        public ImageCommand(string image, ImageType imageType)
        {
            Src = image;
            ImageType = imageType;
        }

        public ImageCommand(byte[] imageBytes, ImageType imageType)
        {
            _imageBytes = imageBytes;
            ImageType = imageType;
        }

        public void SetImageType(string strType)
        {
            if (Enum.TryParse<ImageType>(strType, ignoreCase: true, out var parsed))
            {
                ImageType = parsed;
            }
            else
            {
                throw new ArgumentException($"Unknown image type: {strType}", nameof(strType));
            }
        }

        private bool NeedResizePicture => ScaleXValue.HasValue && ScaleYValue.HasValue;

        public new bool? LockRange
        {
            get => NeedResizePicture ? false : base.LockRange;
            set => base.LockRange = value;
        }

        public override ICommand AddArea(IArea area)
        {
            if (AreaList.Count >= 1)
            {
                throw new ArgumentException("You can only add 1 area to 'image' command!");
            }
            _area = area;
            return base.AddArea(area);
        }

        public override string Name => CommandName;

        public override Size ApplyAt(CellRef cellRef, IContext context)
        {
            if (_area == null)
            {
                throw new ArgumentException("No area is defined for image command");
            }
            var imageAnchorAreaSize = new Size(_area.Size.Width + 1, _area.Size.Height + 1);
            var imageAnchorArea = new AreaRef(cellRef, imageAnchorAreaSize);
            byte[]? imgBytes = _imageBytes;
            if (Src != null)
            {
                object? imgObj = context.Evaluate(Src);
                if (imgObj == null)
                {
                    return _area.Size;
                }
                if (imgObj is not byte[] bytes)
                {
                    throw new ArgumentException("src value must contain image bytes (byte[])");
                }
                imgBytes = bytes;
            }
            if (imgBytes != null)
            {
                var transformer = (NpoiTransformer)GetTransformer()!;
                PreserveCellStyles(transformer, _area.AreaRef, new AreaRef(cellRef, _area.Size));
                AddImage(transformer.Workbook, imageAnchorArea, imgBytes, ImageType, ScaleXValue, ScaleYValue);
            }
            return _area.Size;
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

        private static void AddImage(IWorkbook workbook, AreaRef areaRef, byte[] imageBytes, ImageType imageType, double? scaleX, double? scaleY)
        {
            PictureType poiPictureType = FindPoiPictureTypeByImageType(imageType);
            int pictureIdx = workbook.AddPicture(imageBytes, poiPictureType);
            AddImage(workbook, areaRef, pictureIdx, scaleX, scaleY);
        }

        private static PictureType FindPoiPictureTypeByImageType(ImageType imageType)
        {
            return imageType switch
            {
                ImageType.PNG => PictureType.PNG,
                ImageType.JPEG => PictureType.JPEG,
                ImageType.EMF => PictureType.EMF,
                ImageType.WMF => PictureType.WMF,
                ImageType.DIB => PictureType.DIB,
                ImageType.PICT => PictureType.PICT,
                _ => PictureType.Unknown
            };
        }

        private static void AddImage(IWorkbook workbook, AreaRef areaRef, int imageIdx, double? scaleX, double? scaleY)
        {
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
            IPicture picture = drawing.CreatePicture(anchor, imageIdx);
            if (resize)
            {
                picture.Resize(scaleX!.Value, scaleY!.Value);
            }
        }

        public static byte[] ToByteArray(Stream inputStream)
        {
            using var ms = new MemoryStream();
            inputStream.CopyTo(ms);
            return ms.ToArray();
        }
    }
}
