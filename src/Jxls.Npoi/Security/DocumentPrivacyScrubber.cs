using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.IO.Compression;
using System.Linq;
using System.Text;
using System.Xml.Linq;
using NPOI.SS.UserModel;
using NPOI.XSSF.UserModel;

namespace Jxls.Npoi.Security
{
    /// <summary>
    /// Pure-managed GDPR / enterprise Document Privacy Scrubber &amp; Microsoft Purview (MSIP)
    /// Sensitivity Label writer for <c>.xlsx</c> workbooks.
    /// </summary>
    public static class DocumentPrivacyScrubber
    {
        private static readonly XNamespace CustomPropsNs = "http://schemas.openxmlformats.org/officeDocument/2006/custom-properties";
        private static readonly XNamespace VtNs = "http://schemas.openxmlformats.org/officeDocument/2006/docPropsVTypes";
        private static readonly XNamespace RelNs = "http://schemas.openxmlformats.org/package/2006/relationships";
        private static readonly XNamespace CtNs = "http://schemas.openxmlformats.org/package/2006/content-types";
        private const string CustomPropsFmtId = "{D5CDD505-2E9C-101B-9397-08002B2CF9AE}";
        private const string CustomPropsRelType = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/custom-properties";
        private const string CustomPropsContentType = "application/vnd.openxmlformats-officedocument.custom-properties+xml";

        public static void ScrubFile(
            string inputPath,
            string outputPath,
            PrivacyScrubOptions? scrubOptions = null,
            SensitivityLabelOptions? sensitivityLabel = null)
        {
            if (string.IsNullOrWhiteSpace(inputPath)) throw new ArgumentException("Input path must not be empty.", nameof(inputPath));
            if (string.IsNullOrWhiteSpace(outputPath)) throw new ArgumentException("Output path must not be empty.", nameof(outputPath));

            byte[] inputBytes = File.ReadAllBytes(inputPath);
            using var inMs = new MemoryStream(inputBytes, writable: false);
            using var outMs = new MemoryStream();
            Scrub(inMs, outMs, scrubOptions, sensitivityLabel);
            File.WriteAllBytes(outputPath, outMs.ToArray());
        }

        public static void Scrub(
            Stream inputXlsx,
            Stream outputXlsx,
            PrivacyScrubOptions? scrubOptions = null,
            SensitivityLabelOptions? sensitivityLabel = null)
        {
            if (inputXlsx == null) throw new ArgumentNullException(nameof(inputXlsx));
            if (outputXlsx == null) throw new ArgumentNullException(nameof(outputXlsx));

            scrubOptions ??= new PrivacyScrubOptions();

            using var stageMs = new MemoryStream();
            if (scrubOptions.RemoveHiddenSheets || scrubOptions.RemoveHiddenRowsAndColumns || scrubOptions.RemoveComments)
            {
                using var wb = new XSSFWorkbook(inputXlsx);
                ScrubWorkbookStructure(wb, scrubOptions);
                wb.Write(stageMs, leaveOpen: true);
            }
            else
            {
                inputXlsx.CopyTo(stageMs);
            }

            stageMs.Position = 0;

            using (var zip = new ZipArchive(stageMs, ZipArchiveMode.Update, leaveOpen: true))
            {
                if (scrubOptions.ScrubMetadata)
                {
                    ScrubCoreProperties(zip);
                    ScrubAppProperties(zip);
                }

                if (scrubOptions.RemoveCustomXml)
                {
                    RemoveEntriesByPrefix(zip, "customXml/");
                }

                if (scrubOptions.RemoveThreadedComments)
                {
                    RemoveEntriesByPrefix(zip, "xl/threadedComments/");
                    RemoveEntriesByPrefix(zip, "xl/persons/");
                }

                if (sensitivityLabel != null)
                {
                    WriteSensitivityLabel(zip, sensitivityLabel);
                }
            }

            stageMs.Position = 0;
            stageMs.CopyTo(outputXlsx);
        }

        private static void ScrubWorkbookStructure(XSSFWorkbook wb, PrivacyScrubOptions options)
        {
            if (options.RemoveHiddenSheets)
            {
                for (int i = wb.NumberOfSheets - 1; i >= 0; i--)
                {
                    if ((wb.IsSheetHidden(i) || wb.IsSheetVeryHidden(i)) && wb.NumberOfSheets > 1)
                    {
                        wb.RemoveSheetAt(i);
                    }
                }
            }

            for (int s = 0; s < wb.NumberOfSheets; s++)
            {
                var sheet = wb.GetSheetAt(s);
                if (sheet == null) continue;

                if (options.RemoveComments)
                {
                    var comments = sheet.GetCellComments();
                    if (comments != null)
                    {
                        foreach (var addr in comments.Keys.ToList())
                        {
                            var cell = sheet.GetRow(addr.Row)?.GetCell(addr.Column);
                            cell?.RemoveCellComment();
                        }
                    }
                }

                if (options.RemoveHiddenRowsAndColumns)
                {
                    for (int r = sheet.LastRowNum; r >= sheet.FirstRowNum; r--)
                    {
                        var row = sheet.GetRow(r);
                        if (row == null) continue;
                        if (row.ZeroHeight)
                        {
                            sheet.RemoveRow(row);
                            continue;
                        }

                        for (int c = row.FirstCellNum; c >= 0 && c < row.LastCellNum; c++)
                        {
                            if (sheet.IsColumnHidden(c))
                            {
                                var cell = row.GetCell(c);
                                cell?.SetBlank();
                            }
                        }
                    }
                }
            }
        }

        private static void ScrubCoreProperties(ZipArchive zip)
        {
            var entry = zip.GetEntry("docProps/core.xml");
            if (entry == null) return;

            XDocument doc;
            using (var s = entry.Open())
            using (var sr = new StreamReader(s, Encoding.UTF8, detectEncodingFromByteOrderMarks: true))
            {
                doc = XDocument.Parse(sr.ReadToEnd().TrimStart('\uFEFF'));
            }

            var fieldsToClear = new HashSet<string>(StringComparer.OrdinalIgnoreCase)
            {
                "creator", "lastModifiedBy", "keywords", "description", "subject", "category", "revision"
            };

            if (doc.Root != null)
            {
                foreach (var el in doc.Root.Elements().ToList())
                {
                    if (fieldsToClear.Contains(el.Name.LocalName))
                    {
                        el.Remove();
                    }
                }
            }

            WriteXmlEntry(zip, "docProps/core.xml", doc);
        }

        private static void ScrubAppProperties(ZipArchive zip)
        {
            var entry = zip.GetEntry("docProps/app.xml");
            if (entry == null) return;

            XDocument doc;
            using (var s = entry.Open())
            using (var sr = new StreamReader(s, Encoding.UTF8, detectEncodingFromByteOrderMarks: true))
            {
                doc = XDocument.Parse(sr.ReadToEnd().TrimStart('\uFEFF'));
            }

            var fieldsToClear = new HashSet<string>(StringComparer.OrdinalIgnoreCase)
            {
                "Company", "Manager", "HyperlinkBase", "Template"
            };

            if (doc.Root != null)
            {
                foreach (var el in doc.Root.Elements().ToList())
                {
                    if (fieldsToClear.Contains(el.Name.LocalName))
                    {
                        el.Remove();
                    }
                }
            }

            WriteXmlEntry(zip, "docProps/app.xml", doc);
        }

        private static void WriteSensitivityLabel(ZipArchive zip, SensitivityLabelOptions label)
        {
            string prefix = $"MSIP_Label_{label.LabelId}_";
            string setDate = DateTime.UtcNow.ToString("yyyy-MM-ddTHH:mm:ssZ", CultureInfo.InvariantCulture);

            var propsToWrite = new Dictionary<string, string>(StringComparer.Ordinal)
            {
                [prefix + "Enabled"] = label.Enabled ? "true" : "false",
                [prefix + "SetDate"] = setDate,
                [prefix + "Method"] = string.IsNullOrWhiteSpace(label.Method) ? "Privileged" : label.Method,
                [prefix + "Name"] = string.IsNullOrWhiteSpace(label.LabelName) ? "Confidential" : label.LabelName,
                [prefix + "SiteId"] = string.IsNullOrWhiteSpace(label.SiteId) ? "00000000-0000-0000-0000-000000000000" : label.SiteId,
                [prefix + "ContentBits"] = "0"
            };

            XDocument doc;
            var existing = zip.GetEntry("docProps/custom.xml");
            if (existing != null)
            {
                using var s = existing.Open();
                using var sr = new StreamReader(s, Encoding.UTF8, detectEncodingFromByteOrderMarks: true);
                doc = XDocument.Parse(sr.ReadToEnd().TrimStart('\uFEFF'));
            }
            else
            {
                doc = new XDocument(
                    new XDeclaration("1.0", "UTF-8", "yes"),
                    new XElement(CustomPropsNs + "Properties",
                        new XAttribute(XNamespace.Xmlns + "vt", VtNs.NamespaceName)));
            }

            var root = doc.Root!;
            int maxPid = 1;
            foreach (var p in root.Elements(CustomPropsNs + "property").ToList())
            {
                string? name = p.Attribute("name")?.Value;
                if (name != null && propsToWrite.ContainsKey(name))
                {
                    p.Remove();
                    continue;
                }
                if (int.TryParse(p.Attribute("pid")?.Value, NumberStyles.Integer, CultureInfo.InvariantCulture, out int pid) && pid > maxPid)
                {
                    maxPid = pid;
                }
            }

            foreach (var kvp in propsToWrite)
            {
                maxPid++;
                root.Add(new XElement(CustomPropsNs + "property",
                    new XAttribute("fmtid", CustomPropsFmtId),
                    new XAttribute("pid", maxPid.ToString(CultureInfo.InvariantCulture)),
                    new XAttribute("name", kvp.Key),
                    new XElement(VtNs + "lpwstr", kvp.Value)));
            }

            WriteXmlEntry(zip, "docProps/custom.xml", doc);
            EnsureRootRelationship(zip, CustomPropsRelType, "docProps/custom.xml");
            EnsureContentTypeOverride(zip, "/docProps/custom.xml", CustomPropsContentType);
        }

        private static void RemoveEntriesByPrefix(ZipArchive zip, string prefix)
        {
            var toDelete = zip.Entries
                .Where(e => e.FullName.StartsWith(prefix, StringComparison.OrdinalIgnoreCase))
                .ToList();
            foreach (var e in toDelete)
            {
                e.Delete();
            }
        }

        private static void WriteXmlEntry(ZipArchive zip, string entryName, XDocument doc)
        {
            zip.GetEntry(entryName)?.Delete();
            var entry = zip.CreateEntry(entryName, CompressionLevel.Optimal);
            using var s = entry.Open();
            using var sw = new StreamWriter(s, new UTF8Encoding(encoderShouldEmitUTF8Identifier: false));
            doc.Save(sw, SaveOptions.DisableFormatting);
        }

        private static void EnsureRootRelationship(ZipArchive zip, string relType, string target)
        {
            var entry = zip.GetEntry("_rels/.rels");
            if (entry == null) return;

            XDocument doc;
            using (var s = entry.Open())
            using (var sr = new StreamReader(s, Encoding.UTF8, detectEncodingFromByteOrderMarks: true))
            {
                doc = XDocument.Parse(sr.ReadToEnd().TrimStart('\uFEFF'));
            }

            var root = doc.Root!;
            bool exists = root.Elements(RelNs + "Relationship")
                .Any(e => string.Equals(e.Attribute("Target")?.Value, target, StringComparison.OrdinalIgnoreCase));
            if (exists) return;

            int maxNum = 0;
            foreach (var rel in root.Elements(RelNs + "Relationship"))
            {
                string? id = rel.Attribute("Id")?.Value;
                if (id != null && id.StartsWith("rId", StringComparison.OrdinalIgnoreCase) &&
                    int.TryParse(id.Substring(3), NumberStyles.Integer, CultureInfo.InvariantCulture, out int n) && n > maxNum)
                {
                    maxNum = n;
                }
            }

            root.Add(new XElement(RelNs + "Relationship",
                new XAttribute("Id", $"rId{maxNum + 1}"),
                new XAttribute("Type", relType),
                new XAttribute("Target", target)));
            WriteXmlEntry(zip, "_rels/.rels", doc);
        }

        private static void EnsureContentTypeOverride(ZipArchive zip, string partName, string contentType)
        {
            var entry = zip.GetEntry("[Content_Types].xml");
            if (entry == null) return;

            XDocument doc;
            using (var s = entry.Open())
            using (var sr = new StreamReader(s, Encoding.UTF8, detectEncodingFromByteOrderMarks: true))
            {
                doc = XDocument.Parse(sr.ReadToEnd().TrimStart('\uFEFF'));
            }

            var root = doc.Root!;
            bool exists = root.Elements(CtNs + "Override")
                .Any(e => string.Equals(e.Attribute("PartName")?.Value, partName, StringComparison.OrdinalIgnoreCase));
            if (!exists)
            {
                root.Add(new XElement(CtNs + "Override",
                    new XAttribute("PartName", partName),
                    new XAttribute("ContentType", contentType)));
                WriteXmlEntry(zip, "[Content_Types].xml", doc);
            }
        }
    }
}
