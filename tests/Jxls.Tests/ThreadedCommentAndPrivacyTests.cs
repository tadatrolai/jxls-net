using System.Collections.Generic;
using System.IO;
using System.IO.Compression;
using System.Text;
using Jxls.Builder;
using Jxls.Npoi.Security;
using Jxls.Transform.Npoi;
using NPOI.SS.UserModel;
using NPOI.XSSF.UserModel;
using Xunit;

namespace Jxls.Tests
{
    public class ThreadedCommentAndPrivacyTests
    {
        [Fact]
        public void TC19_ThreadedCommentCommand_InjectsOoxmlPersonAndThreadedCommentParts()
        {
            using var tplMs = new MemoryStream();
            using (var wb = new XSSFWorkbook())
            {
                var sheet = wb.CreateSheet("Review");
                var row = sheet.CreateRow(0);
                var cell = row.CreateCell(0);
                cell.SetCellValue("${amount}");

                var patriarch = sheet.CreateDrawingPatriarch();
                var comment = patriarch.CreateCellComment(wb.GetCreationHelper().CreateClientAnchor());
                comment.String = wb.GetCreationHelper().CreateRichTextString(
                    "jx:area(lastCell=\"A1\")\n" +
                    "jx:threadComment(author=\"Alice\" text=\"Verify ${amount}\" replies=\"Bob: Approved|Carol: Signed\" resolved=\"true\" lastCell=\"A1\")");
                cell.CellComment = comment;

                wb.Write(tplMs, leaveOpen: true);
            }

            tplMs.Position = 0;
            using var outMs = new MemoryStream();
            JxlsNpoiTemplateFillerBuilder.NewInstance()
                .WithTemplate(tplMs)
                .BuildAndFill(new Dictionary<string, object?> { ["amount"] = 12500 }, new JxlsOutputStream(outMs));

            byte[] outBytes = outMs.ToArray();
            using var readMs = new MemoryStream(outBytes, writable: false);
            using var zip = new ZipArchive(readMs, ZipArchiveMode.Read, leaveOpen: true);

            var personEntry = zip.GetEntry("xl/persons/person.xml");
            var tcEntry = zip.GetEntry("xl/threadedComments/threadedComment1.xml");
            Assert.NotNull(personEntry);
            Assert.NotNull(tcEntry);

            string personXml = ReadEntry(personEntry!);
            string tcXml = ReadEntry(tcEntry!);

            Assert.Contains("displayName=\"Alice\"", personXml);
            Assert.Contains("displayName=\"Bob\"", personXml);
            Assert.Contains("displayName=\"Carol\"", personXml);

            Assert.Contains("Verify 12500", tcXml);
            Assert.Contains("Approved", tcXml);
            Assert.Contains("Signed", tcXml);
            Assert.Contains("done=\"1\"", tcXml);
            Assert.Contains("parentId=", tcXml);
        }

        [Fact]
        public void TC20_PrivacyScrubber_AndSensitivityLabel_ScrubMetadataHiddenSheetsAndWriteMsipProps()
        {
            using var tplMs = new MemoryStream();
            using (var wb = new XSSFWorkbook())
            {
                var props = wb.GetProperties();
                props.CoreProperties.Creator = "Internal Employee John";
                props.CoreProperties.Title = "Q4 Board Deck";
                props.ExtendedProperties.GetUnderlyingProperties().Company = "Acme Secret Corp";

                var pub = wb.CreateSheet("Public");
                pub.CreateRow(0).CreateCell(0).SetCellValue("${msg}");
                var patriarch = pub.CreateDrawingPatriarch();
                var areaCmt = patriarch.CreateCellComment(wb.GetCreationHelper().CreateClientAnchor());
                areaCmt.String = wb.GetCreationHelper().CreateRichTextString("jx:area(lastCell=\"A1\")");
                pub.GetRow(0).GetCell(0).CellComment = areaCmt;

                var secret = wb.CreateSheet("HiddenScratch");
                secret.CreateRow(0).CreateCell(0).SetCellValue("Secret Draft");
                wb.SetSheetVisibility(1, SheetVisibility.Hidden);

                wb.Write(tplMs, leaveOpen: true);
            }

            tplMs.Position = 0;
            using var outMs = new MemoryStream();
            JxlsNpoiTemplateFillerBuilder.NewInstance()
                .WithTemplate(tplMs)
                .WithPrivacyScrubber(opt =>
                {
                    opt.ScrubMetadata = true;
                    opt.RemoveHiddenSheets = true;
                })
                .WithSensitivityLabel(SensitivityLabelOptions.Confidential())
                .BuildAndFill(new Dictionary<string, object?> { ["msg"] = "Clean Report" }, new JxlsOutputStream(outMs));

            byte[] outBytes = outMs.ToArray();
            using (var readMs = new MemoryStream(outBytes, writable: false))
            using (var zip = new ZipArchive(readMs, ZipArchiveMode.Read, leaveOpen: true))
            {
                var coreEntry = zip.GetEntry("docProps/core.xml");
                if (coreEntry != null)
                {
                    string coreXml = ReadEntry(coreEntry);
                    Assert.DoesNotContain("Internal Employee John", coreXml);
                }

                var appEntry = zip.GetEntry("docProps/app.xml");
                if (appEntry != null)
                {
                    string appXml = ReadEntry(appEntry);
                    Assert.DoesNotContain("Acme Secret Corp", appXml);
                }

                var customEntry = zip.GetEntry("docProps/custom.xml");
                Assert.NotNull(customEntry);
                string customXml = ReadEntry(customEntry!);
                Assert.Contains("MSIP_Label_", customXml);
                Assert.Contains("Confidential", customXml);
            }

            using var verifyMs = new MemoryStream(outBytes, writable: false);
            using var verifyWb = new XSSFWorkbook(verifyMs);
            Assert.Equal(1, verifyWb.NumberOfSheets);
            Assert.Equal("Public", verifyWb.GetSheetAt(0).SheetName);
        }

        private static string ReadEntry(ZipArchiveEntry entry)
        {
            using var s = entry.Open();
            using var sr = new StreamReader(s, Encoding.UTF8, detectEncodingFromByteOrderMarks: true);
            return sr.ReadToEnd();
        }
    }
}
