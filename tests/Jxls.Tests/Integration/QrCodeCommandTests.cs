using System.Collections.Generic;
using System.IO;
using Jxls.Builder;
using Jxls.Npoi.Barcodes;
using Jxls.Transform.Npoi;
using NPOI.SS.UserModel;
using NPOI.XSSF.UserModel;
using Xunit;

namespace Jxls.Tests.Integration
{
    public class QrCodeCommandTests
    {
        [Fact]
        public void QrCodeCommand_RendersPngAndPreservesCellStyle()
        {
            using var templateMs = new MemoryStream();
            using (var wb = new XSSFWorkbook())
            {
                var sheet = wb.CreateSheet("Invoice");
                var drawing = sheet.CreateDrawingPatriarch();
                var factory = wb.GetCreationHelper();

                var style = wb.CreateCellStyle();
                style.BorderTop = BorderStyle.Thin;
                style.BorderBottom = BorderStyle.Thin;

                var c0 = sheet.CreateRow(0).CreateCell(0);
                c0.SetCellValue("Scan to pay");
                c0.CellStyle = style;

                var a1 = factory.CreateClientAnchor();
                a1.Col1 = 0; a1.Row1 = 0; a1.Col2 = 2; a1.Row2 = 1;
                var areaComment = drawing.CreateCellComment(a1);
                areaComment.String = factory.CreateRichTextString("jx:area(lastCell=\"B3\")");
                c0.CellComment = areaComment;

                var qrCell = sheet.CreateRow(1).CreateCell(0);
                qrCell.CellStyle = style;
                var a2 = factory.CreateClientAnchor();
                a2.Col1 = 0; a2.Row1 = 1; a2.Col2 = 2; a2.Row2 = 2;
                var qrComment = drawing.CreateCellComment(a2);
                qrComment.String = factory.CreateRichTextString("jx:qr(value=\"qrPayload\" pixelsPerModule=\"8\" ecc=\"Q\" lastCell=\"B3\")");
                qrCell.CellComment = qrComment;

                wb.Write(templateMs, leaveOpen: true);
            }

            templateMs.Position = 0;
            var data = new Dictionary<string, object?>
            {
                ["qrPayload"] = "https://github.com/tadatrolai/jxls-net"
            };

            using var outputMs = new MemoryStream();
            JxlsNpoiTemplateFillerBuilder.NewInstance()
                .WithTemplate(templateMs)
                .WithQrCode()
                .Build()
                .Fill(data, new JxlsOutputStream(outputMs));

            using var outWb = new XSSFWorkbook(new MemoryStream(outputMs.ToArray()));
            var pictures = outWb.GetAllPictures();
            Assert.Single(pictures);
            var pic = Assert.IsAssignableFrom<IPictureData>(pictures[0]);
            Assert.Equal(PictureType.PNG, pic.PictureType);

            var pngData = pic.Data;
            Assert.True(pngData.Length > 100);
            // Verify PNG signature (89 50 4E 47)
            Assert.Equal(0x89, pngData[0]);
            Assert.Equal(0x50, pngData[1]);
            Assert.Equal(0x4E, pngData[2]);
            Assert.Equal(0x47, pngData[3]);

            var outSheet = outWb.GetSheet("Invoice");
            Assert.Equal(BorderStyle.Thin, outSheet.GetRow(1).GetCell(0).CellStyle.BorderTop);
        }

        [Fact]
        public void QrCodeCommand_SkipsWhenPayloadIsNullOrEmpty()
        {
            using var templateMs = new MemoryStream();
            using (var wb = new XSSFWorkbook())
            {
                var sheet = wb.CreateSheet("Invoice");
                var drawing = sheet.CreateDrawingPatriarch();
                var factory = wb.GetCreationHelper();

                var c0 = sheet.CreateRow(0).CreateCell(0);
                var a1 = factory.CreateClientAnchor();
                a1.Col1 = 0; a1.Row1 = 0; a1.Col2 = 2; a1.Row2 = 1;
                var areaComment = drawing.CreateCellComment(a1);
                areaComment.String = factory.CreateRichTextString("jx:area(lastCell=\"B2\")");
                c0.CellComment = areaComment;

                var qrCell = sheet.CreateRow(1).CreateCell(0);
                var a2 = factory.CreateClientAnchor();
                a2.Col1 = 0; a2.Row1 = 1; a2.Col2 = 2; a2.Row2 = 2;
                var qrComment = drawing.CreateCellComment(a2);
                qrComment.String = factory.CreateRichTextString("jx:qr(value=\"qrPayload\" lastCell=\"B2\")");
                qrCell.CellComment = qrComment;

                wb.Write(templateMs, leaveOpen: true);
            }

            templateMs.Position = 0;
            var data = new Dictionary<string, object?> { ["qrPayload"] = "" };

            using var outputMs = new MemoryStream();
            JxlsNpoiTemplateFillerBuilder.NewInstance()
                .WithTemplate(templateMs)
                .WithQrCode()
                .Build()
                .Fill(data, new JxlsOutputStream(outputMs));

            using var outWb = new XSSFWorkbook(new MemoryStream(outputMs.ToArray()));
            Assert.Empty(outWb.GetAllPictures());
        }
    }
}
