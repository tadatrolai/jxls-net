using System;
using System.IO;
using System.IO.Compression;
using System.Linq;
using System.Text;
using System.Xml.Linq;
using Jxls.Common;

namespace Jxls.Npoi.Security
{
    /// <summary>
    /// Controls how <c>Jxls.Npoi</c> handles VBA macros (<c>xl/vbaProject.bin</c>) in <c>.xlsm</c> templates.
    /// </summary>
    public enum MacroPolicy
    {
        /// <summary>Preserve VBA macros as-is (default backward-compatible behavior).</summary>
        Preserve = 0,

        /// <summary>
        /// Strip <c>xl/vbaProject.bin</c> and macro relationships from the template before processing,
        /// producing a clean macro-free <c>.xlsx</c> output workbook.
        /// </summary>
        Strip = 1,

        /// <summary>
        /// Reject any template containing VBA macros (<c>xl/vbaProject.bin</c>) by throwing <see cref="JxlsException"/>.
        /// Recommended for zero-trust / untrusted user-uploaded templates.
        /// </summary>
        Reject = 2
    }

    /// <summary>
    /// Pure-managed helper to inspect, reject, or strip VBA macros (<c>xl/vbaProject.bin</c>) from OOXML workbooks.
    /// </summary>
    public static class WorkbookMacroHelper
    {
        private const string ContentTypesNs = "http://schemas.openxmlformats.org/package/2006/content-types";
        private const string RelNs = "http://schemas.openxmlformats.org/package/2006/relationships";
        private const string MacroEnabledWorkbookContentType = "application/vnd.ms-excel.sheet.macroEnabled.main+xml";
        private const string StandardWorkbookContentType = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml";
        private const string VbaProjectRelType = "http://schemas.microsoft.com/office/2006/relationships/vbaProject";

        /// <summary>
        /// Returns <c>true</c> if the OOXML ZIP stream contains a VBA macro project (<c>xl/vbaProject.bin</c>).
        /// </summary>
        public static bool ContainsMacros(Stream workbookStream)
        {
            if (workbookStream == null) throw new ArgumentNullException(nameof(workbookStream));

            long pos = workbookStream.CanSeek ? workbookStream.Position : 0;
            try
            {
                using var zip = new ZipArchive(workbookStream, ZipArchiveMode.Read, leaveOpen: true);
                return zip.Entries.Any(e =>
                    e.FullName.Equals("xl/vbaProject.bin", StringComparison.OrdinalIgnoreCase)
                    || e.FullName.EndsWith("/vbaProject.bin", StringComparison.OrdinalIgnoreCase));
            }
            catch
            {
                return false; // Not a ZIP (e.g. legacy .xls or encrypted OLE2)
            }
            finally
            {
                if (workbookStream.CanSeek)
                {
                    workbookStream.Position = pos;
                }
            }
        }

        /// <summary>
        /// Applies <paramref name="policy"/> to <paramref name="inputStream"/>.
        /// Returns either the original stream (when <see cref="MacroPolicy.Preserve"/> or no macros found)
        /// or a new cleaned <see cref="MemoryStream"/> with <c>vbaProject.bin</c> stripped.
        /// Throws <see cref="JxlsException"/> when <see cref="MacroPolicy.Reject"/> encounters macros.
        /// </summary>
        public static Stream ApplyMacroPolicy(Stream inputStream, MacroPolicy policy)
        {
            if (inputStream == null) throw new ArgumentNullException(nameof(inputStream));
            if (policy == MacroPolicy.Preserve)
            {
                return inputStream;
            }

            // Copy to a seekable MemoryStream so we can inspect/modify ZIP safely
            var buffer = new MemoryStream();
            inputStream.CopyTo(buffer);
            buffer.Position = 0;

            if (!ContainsMacros(buffer))
            {
                buffer.Position = 0;
                return buffer;
            }

            if (policy == MacroPolicy.Reject)
            {
                buffer.Dispose();
                throw new JxlsException("Template contains VBA macros (xl/vbaProject.bin), which are blocked by MacroPolicy.Reject.");
            }

            // MacroPolicy.Strip: remove vbaProject.bin, remove VBA relationship, downgrade content type to standard .xlsx
            buffer.Position = 0;
            using (var zip = new ZipArchive(buffer, ZipArchiveMode.Update, leaveOpen: true))
            {
                var vbaEntries = zip.Entries
                    .Where(e => e.FullName.EndsWith("vbaProject.bin", StringComparison.OrdinalIgnoreCase))
                    .ToList();
                foreach (var entry in vbaEntries)
                {
                    entry.Delete();
                }

                // Remove vbaProject relationship from xl/_rels/workbook.xml.rels
                var wbRels = zip.GetEntry("xl/_rels/workbook.xml.rels");
                if (wbRels != null)
                {
                    string relsXml = ReadEntryText(wbRels);
                    wbRels.Delete();

                    XNamespace rns = RelNs;
                    var relDoc = XDocument.Parse(relsXml);
                    relDoc.Root?.Elements(rns + "Relationship")
                        .Where(e => string.Equals(e.Attribute("Type")?.Value, VbaProjectRelType, StringComparison.OrdinalIgnoreCase)
                            || (e.Attribute("Target")?.Value?.IndexOf("vbaProject.bin", StringComparison.OrdinalIgnoreCase) ?? -1) >= 0)
                        .Remove();

                    WriteEntryText(zip, "xl/_rels/workbook.xml.rels", relDoc.ToString(SaveOptions.DisableFormatting));
                }

                // Update [Content_Types].xml
                var ctEntry = zip.GetEntry("[Content_Types].xml");
                if (ctEntry != null)
                {
                    string ctXml = ReadEntryText(ctEntry);
                    ctEntry.Delete();

                    XNamespace cns = ContentTypesNs;
                    var ctDoc = XDocument.Parse(ctXml);
                    if (ctDoc.Root != null)
                    {
                        foreach (var ov in ctDoc.Root.Elements(cns + "Override").ToList())
                        {
                            string? partName = ov.Attribute("PartName")?.Value;
                            string? contentType = ov.Attribute("ContentType")?.Value;
                            if (partName != null && partName.IndexOf("vbaProject.bin", StringComparison.OrdinalIgnoreCase) >= 0)
                            {
                                ov.Remove();
                            }
                            else if (string.Equals(contentType, MacroEnabledWorkbookContentType, StringComparison.OrdinalIgnoreCase))
                            {
                                ov.SetAttributeValue("ContentType", StandardWorkbookContentType);
                            }
                        }
                    }

                    WriteEntryText(zip, "[Content_Types].xml", ctDoc.ToString(SaveOptions.DisableFormatting));
                }
            }

            buffer.Position = 0;
            return buffer;
        }

        private static string ReadEntryText(ZipArchiveEntry entry)
        {
            using var sr = new StreamReader(entry.Open(), Encoding.UTF8, detectEncodingFromByteOrderMarks: true);
            return sr.ReadToEnd().TrimStart('\uFEFF');
        }

        private static void WriteEntryText(ZipArchive zip, string path, string text)
        {
            var entry = zip.CreateEntry(path, CompressionLevel.Optimal);
            using var s = entry.Open();
            byte[] bytes = Encoding.UTF8.GetBytes(text);
            s.Write(bytes, 0, bytes.Length);
        }
    }
}
