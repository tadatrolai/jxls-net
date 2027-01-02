using System;
using System.Collections.Generic;
using System.IO;
using System.IO.Compression;
using System.Text;
using Jxls.Cli;
using Jxls.Npoi.Pdf;
using Jxls.Npoi.Pdf.Raster;
using Jxls.Transform.Npoi;
using Jxls.Validation.Npoi;
using NPOI.SS.UserModel;
using NPOI.XSSF.UserModel;
using Xunit;

namespace Jxls.Tests
{
    public class V80PngRasterizerAndFormControlsTests
    {
        private static byte[] BuildFormControlTemplate()
        {
            using var wb = new XSSFWorkbook();
            var sheet = (XSSFSheet)wb.CreateSheet("Form");
            var drawing = sheet.CreateDrawingPatriarch();
            var factory = wb.GetCreationHelper();

            void AddComment(ICell cell, string text)
            {
                var anchor = factory.CreateClientAnchor();
                anchor.Col1 = cell.ColumnIndex;
                anchor.Row1 = cell.RowIndex;
                anchor.Col2 = cell.ColumnIndex + 3;
                anchor.Row2 = cell.RowIndex + 2;
                var cmt = drawing.CreateCellComment(anchor);
                cmt.String = factory.CreateRichTextString(text);
                cell.CellComment = cmt;
            }

            var r0 = sheet.CreateRow(0);
            var a1 = r0.CreateCell(0);
            a1.SetCellValue("Field");
            AddComment(a1, "jx:area(lastCell=\"C4\")");
            r0.CreateCell(1).SetCellValue("Value");
            r0.CreateCell(2).SetCellValue("Notes");

            var r1 = sheet.CreateRow(1);
            r1.CreateCell(0).SetCellValue("Status");
            var b2 = r1.CreateCell(1);
            b2.SetCellValue("");
            AddComment(b2, "jx:formControl(type=\"dropdown\" controlName=\"OrderStatus\" options=\"Open,InProgress,Closed\" value=\"${status}\" lastCell=\"B2\")");
            r1.CreateCell(2).SetCellValue("Select status");

            var r2 = sheet.CreateRow(2);
            r2.CreateCell(0).SetCellValue("Approved");
            var b3 = r2.CreateCell(1);
            b3.SetCellValue("");
            AddComment(b3, "jx:formControl(type=\"checkbox\" controlName=\"IsApproved\" value=\"${approved}\" lastCell=\"B3\")");

            var r3 = sheet.CreateRow(3);
            r3.CreateCell(0).SetCellValue("Quantity");
            var b4 = r3.CreateCell(1);
            b4.SetCellValue("10");
            AddComment(b4, "jx:formControl(type=\"spin\" controlName=\"QtySpin\" min=\"1\" max=\"50\" step=\"5\" value=\"${qty}\" lastCell=\"B4\")");

            using var ms = new MemoryStream();
            wb.Write(ms, leaveOpen: true);
            return ms.ToArray();
        }

        [Fact]
        public void TC12_FormControlCommand_ValidatesEmitsOoxmlCtrlPropAndAcroFormPdf()
        {
            byte[] templateBytes = BuildFormControlTemplate();

            // 1. Static validator must recognize jx:formControl with zero errors
            using (var valMs = new MemoryStream(templateBytes, writable: false))
            {
                var valResult = JxlsTemplateValidator.Validate(valMs);
                Assert.True(valResult.IsValid, string.Join("; ", valResult.Issues));
            }

            // 2. Fill template
            var data = new Dictionary<string, object?>
            {
                ["status"] = "InProgress",
                ["approved"] = true,
                ["qty"] = 25
            };

            byte[] filledBytes = JxlsNpoiTemplateFillerBuilder.NewInstance()
                .WithTemplate(new MemoryStream(templateBytes, writable: false))
                .BuildAndFill(data);

            // 3. Verify OOXML /xl/ctrlProps/ctrlProp*.xml parts & DataValidation
            int ctrlPropCount = 0;
            bool sawDrop = false;
            bool sawCheckBox = false;
            bool sawSpin = false;
            using (var zip = new ZipArchive(new MemoryStream(filledBytes, writable: false), ZipArchiveMode.Read))
            {
                foreach (var entry in zip.Entries)
                {
                    if (entry.FullName.StartsWith("xl/ctrlProps/ctrlProp", StringComparison.OrdinalIgnoreCase))
                    {
                        ctrlPropCount++;
                        using var reader = new StreamReader(entry.Open(), Encoding.UTF8);
                        string xml = reader.ReadToEnd();
                        if (xml.Contains("objectType=\"Drop\"")) sawDrop = true;
                        if (xml.Contains("objectType=\"CheckBox\"") && xml.Contains("checked=\"Checked\"")) sawCheckBox = true;
                        if (xml.Contains("objectType=\"Spin\"") && xml.Contains("min=\"1\"") && xml.Contains("max=\"50\"")) sawSpin = true;
                    }
                }
            }

            Assert.Equal(3, ctrlPropCount);
            Assert.True(sawDrop);
            Assert.True(sawCheckBox);
            Assert.True(sawSpin);

            // 4. Export to PDF with EnableAcroForm = true and verify interactive AcroForm widgets
            byte[] pdfBytes = NpoiPdfExporter.ExportToBytes(
                new MemoryStream(filledBytes, writable: false),
                new PdfExportOptions
                {
                    CompressStreams = false,
                    AutoDiscoverSystemUnicodeFont = false,
                    EnableAcroForm = true
                });

            string pdfText = Encoding.ASCII.GetString(pdfBytes);
            Assert.Contains("/AcroForm << /Fields [", pdfText);
            Assert.Contains("/NeedAppearances true", pdfText);
            Assert.Contains("/Subtype /Widget", pdfText);
            Assert.Contains("/FT /Ch", pdfText);  // Dropdown
            Assert.Contains("/FT /Btn", pdfText); // Checkbox
            Assert.Contains("/FT /Tx", pdfText);  // Spin/Text
            Assert.Contains("/T (OrderStatus)", pdfText);
            Assert.Contains("/T (IsApproved)", pdfText);
            Assert.Contains("/V /Yes", pdfText);
        }

        [Fact]
        public void TC12_PureManagedPngRasterizer_And_CliRender_ProduceValidPng()
        {
            byte[] templateBytes = BuildFormControlTemplate();
            var data = new Dictionary<string, object?>
            {
                ["status"] = "Open",
                ["approved"] = true,
                ["qty"] = 15
            };

            // 1. Fluent BuildAndFillToPng
            byte[] pngBytes = JxlsNpoiTemplateFillerBuilder.NewInstance()
                .WithTemplate(new MemoryStream(templateBytes, writable: false))
                .BuildAndFillToPng(data, new PngRasterOptions { Scale = 1.5f, ShowGridlines = true });

            AssertValidPng(pngBytes, out int width, out int height);
            Assert.True(width >= 100, $"Expected PNG width >= 100, got {width}");
            Assert.True(height >= 60, $"Expected PNG height >= 60, got {height}");

            // 2. CLI `jxls render`
            string tempDir = Path.Combine(Path.GetTempPath(), "jxls_v80_render_" + Guid.NewGuid().ToString("N"));
            Directory.CreateDirectory(tempDir);
            try
            {
                string inXlsx = Path.Combine(tempDir, "in.xlsx");
                string outPng = Path.Combine(tempDir, "out.png");
                File.WriteAllBytes(inXlsx, templateBytes);

                using var stdout = new StringWriter();
                using var stderr = new StringWriter();
                int exitCode = CliRunner.Run(new[] { "render", inXlsx, "--out", outPng, "--scale", "1.0" }, stdout, stderr);

                Assert.Equal(0, exitCode);
                Assert.True(File.Exists(outPng));
                AssertValidPng(File.ReadAllBytes(outPng), out int cw, out int ch);
                Assert.True(cw > 0 && ch > 0);
            }
            finally
            {
                if (Directory.Exists(tempDir)) Directory.Delete(tempDir, recursive: true);
            }
        }

        private static void AssertValidPng(byte[] bytes, out int width, out int height)
        {
            Assert.NotNull(bytes);
            Assert.True(bytes.Length > 45);
            // PNG signature: 89 50 4E 47 0D 0A 1A 0A
            Assert.Equal(0x89, bytes[0]);
            Assert.Equal((byte)'P', bytes[1]);
            Assert.Equal((byte)'N', bytes[2]);
            Assert.Equal((byte)'G', bytes[3]);
            Assert.Equal(0x0D, bytes[4]);
            Assert.Equal(0x0A, bytes[5]);
            Assert.Equal(0x1A, bytes[6]);
            Assert.Equal(0x0A, bytes[7]);

            // IHDR chunk at offset 12..15
            Assert.Equal("IHDR", Encoding.ASCII.GetString(bytes, 12, 4));
            width = (bytes[16] << 24) | (bytes[17] << 16) | (bytes[18] << 8) | bytes[19];
            height = (bytes[20] << 24) | (bytes[21] << 16) | (bytes[22] << 8) | bytes[23];

            string ascii = Encoding.ASCII.GetString(bytes);
            Assert.Contains("IDAT", ascii);
            Assert.Contains("IEND", ascii);
        }
    }
}
