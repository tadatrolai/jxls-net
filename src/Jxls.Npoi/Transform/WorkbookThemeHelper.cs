using System;
using System.IO;
using System.IO.Compression;
using System.Linq;
using System.Text;
using System.Xml.Linq;

namespace Jxls.Transform.Npoi
{
    /// <summary>
    /// Injects or replaces the OOXML workbook theme part (<c>xl/theme/theme1.xml</c>) inside an <c>.xlsx</c> stream,
    /// ensuring valid <c>[Content_Types].xml</c> override and <c>xl/_rels/workbook.xml.rels</c> relationship entries.
    /// </summary>
    public static class WorkbookThemeHelper
    {
        private const string ThemePartPath = "xl/theme/theme1.xml";
        private const string ThemeContentType = "application/vnd.openxmlformats-officedocument.theme+xml";
        private const string ThemeRelType = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/theme";
        private static readonly Encoding Utf8NoBom = new UTF8Encoding(encoderShouldEmitUTF8Identifier: false);

        /// <summary>
        /// Reads an <c>.xlsx</c> stream, injects <paramref name="theme"/> into <c>xl/theme/theme1.xml</c>,
        /// and writes the updated package to <paramref name="destinationXlsx"/>.
        /// </summary>
        public static void ApplyTheme(Stream sourceXlsx, Stream destinationXlsx, WorkbookThemeOptions theme)
        {
            if (sourceXlsx == null) throw new ArgumentNullException(nameof(sourceXlsx));
            if (destinationXlsx == null) throw new ArgumentNullException(nameof(destinationXlsx));
            if (theme == null) throw new ArgumentNullException(nameof(theme));

            using var workBuffer = new MemoryStream();
            sourceXlsx.CopyTo(workBuffer);
            workBuffer.Position = 0;

            using (var archive = new ZipArchive(workBuffer, ZipArchiveMode.Update, leaveOpen: true))
            {
                // 1. Replace or create xl/theme/theme1.xml
                ReplaceEntryText(archive, ThemePartPath, BuildThemeXml(theme));

                // 2. Ensure [Content_Types].xml contains Override for /xl/theme/theme1.xml
                EnsureContentTypeOverride(archive);

                // 3. Ensure xl/_rels/workbook.xml.rels has theme relationship
                EnsureWorkbookThemeRelationship(archive);
            }

            workBuffer.Position = 0;
            workBuffer.CopyTo(destinationXlsx);
        }

        private static void EnsureContentTypeOverride(ZipArchive archive)
        {
            var entry = FindEntry(archive, "[Content_Types].xml");
            if (entry == null) return;

            XDocument doc = ReadXDocument(entry);
            XNamespace ns = doc.Root!.Name.Namespace;
            bool exists = doc.Root.Elements(ns + "Override")
                .Any(e => string.Equals((string?)e.Attribute("PartName"), "/" + ThemePartPath, StringComparison.OrdinalIgnoreCase));

            if (!exists)
            {
                doc.Root.Add(new XElement(ns + "Override",
                    new XAttribute("PartName", "/" + ThemePartPath),
                    new XAttribute("ContentType", ThemeContentType)));
                ReplaceEntryText(archive, entry.FullName, doc.ToString(SaveOptions.DisableFormatting));
            }
        }

        private static void EnsureWorkbookThemeRelationship(ZipArchive archive)
        {
            var entry = FindEntry(archive, "xl/_rels/workbook.xml.rels");
            if (entry == null) return;

            XDocument doc = ReadXDocument(entry);
            XNamespace ns = doc.Root!.Name.Namespace;
            var existing = doc.Root.Elements(ns + "Relationship")
                .FirstOrDefault(e => string.Equals((string?)e.Attribute("Type"), ThemeRelType, StringComparison.OrdinalIgnoreCase));

            if (existing != null)
            {
                existing.SetAttributeValue("Target", "theme/theme1.xml");
            }
            else
            {
                int maxId = 0;
                foreach (var rel in doc.Root.Elements(ns + "Relationship"))
                {
                    string? id = (string?)rel.Attribute("Id");
                    if (id != null && id.StartsWith("rId", StringComparison.OrdinalIgnoreCase)
                        && int.TryParse(id.Substring(3), out int num) && num > maxId)
                    {
                        maxId = num;
                    }
                }
                doc.Root.Add(new XElement(ns + "Relationship",
                    new XAttribute("Id", $"rId{maxId + 1}"),
                    new XAttribute("Type", ThemeRelType),
                    new XAttribute("Target", "theme/theme1.xml")));
            }

            ReplaceEntryText(archive, entry.FullName, doc.ToString(SaveOptions.DisableFormatting));
        }

        internal static string BuildThemeXml(WorkbookThemeOptions t)
        {
            string name = EscapeXml(string.IsNullOrWhiteSpace(t.Name) ? "Corporate" : t.Name);
            string major = EscapeXml(string.IsNullOrWhiteSpace(t.MajorFont) ? "Segoe UI" : t.MajorFont);
            string minor = EscapeXml(string.IsNullOrWhiteSpace(t.MinorFont) ? "Calibri" : t.MinorFont);

            string dk1 = WorkbookThemeOptions.NormalizeHex(t.Dark1, "0F172A");
            string lt1 = WorkbookThemeOptions.NormalizeHex(t.Light1, "FFFFFF");
            string dk2 = WorkbookThemeOptions.NormalizeHex(t.Dark2, "1E293B");
            string lt2 = WorkbookThemeOptions.NormalizeHex(t.Light2, "F1F5F9");
            string a1 = WorkbookThemeOptions.NormalizeHex(t.Accent1, "1D4ED8");
            string a2 = WorkbookThemeOptions.NormalizeHex(t.Accent2, "0EA5E9");
            string a3 = WorkbookThemeOptions.NormalizeHex(t.Accent3, "10B981");
            string a4 = WorkbookThemeOptions.NormalizeHex(t.Accent4, "F59E0B");
            string a5 = WorkbookThemeOptions.NormalizeHex(t.Accent5, "6366F1");
            string a6 = WorkbookThemeOptions.NormalizeHex(t.Accent6, "EF4444");
            string hlink = WorkbookThemeOptions.NormalizeHex(t.Hyperlink, "2563EB");
            string folHlink = WorkbookThemeOptions.NormalizeHex(t.FollowedHyperlink, "7C3AED");

            return $@"<?xml version=""1.0"" encoding=""UTF-8"" standalone=""yes""?>
<a:theme xmlns:a=""http://schemas.openxmlformats.org/drawingml/2006/main"" name=""{name}"">
  <a:themeElements>
    <a:clrScheme name=""{name}"">
      <a:dk1><a:srgbClr val=""{dk1}""/></a:dk1>
      <a:lt1><a:srgbClr val=""{lt1}""/></a:lt1>
      <a:dk2><a:srgbClr val=""{dk2}""/></a:dk2>
      <a:lt2><a:srgbClr val=""{lt2}""/></a:lt2>
      <a:accent1><a:srgbClr val=""{a1}""/></a:accent1>
      <a:accent2><a:srgbClr val=""{a2}""/></a:accent2>
      <a:accent3><a:srgbClr val=""{a3}""/></a:accent3>
      <a:accent4><a:srgbClr val=""{a4}""/></a:accent4>
      <a:accent5><a:srgbClr val=""{a5}""/></a:accent5>
      <a:accent6><a:srgbClr val=""{a6}""/></a:accent6>
      <a:hlink><a:srgbClr val=""{hlink}""/></a:hlink>
      <a:folHlink><a:srgbClr val=""{folHlink}""/></a:folHlink>
    </a:clrScheme>
    <a:fontScheme name=""{name}"">
      <a:majorFont>
        <a:latin typeface=""{major}""/>
        <a:ea typeface=""""/>
        <a:cs typeface=""""/>
      </a:majorFont>
      <a:minorFont>
        <a:latin typeface=""{minor}""/>
        <a:ea typeface=""""/>
        <a:cs typeface=""""/>
      </a:minorFont>
    </a:fontScheme>
    <a:fmtScheme name=""{name}"">
      <a:fillStyleLst>
        <a:solidFill><a:schemeClr val=""phClr""/></a:solidFill>
        <a:solidFill><a:schemeClr val=""phClr""/></a:solidFill>
        <a:solidFill><a:schemeClr val=""phClr""/></a:solidFill>
      </a:fillStyleLst>
      <a:lnStyleLst>
        <a:ln w=""6350""><a:solidFill><a:schemeClr val=""phClr""/></a:solidFill></a:ln>
        <a:ln w=""12700""><a:solidFill><a:schemeClr val=""phClr""/></a:solidFill></a:ln>
        <a:ln w=""19050""><a:solidFill><a:schemeClr val=""phClr""/></a:solidFill></a:ln>
      </a:lnStyleLst>
      <a:effectStyleLst>
        <a:effectStyle><a:effectLst/></a:effectStyle>
        <a:effectStyle><a:effectLst/></a:effectStyle>
        <a:effectStyle><a:effectLst/></a:effectStyle>
      </a:effectStyleLst>
      <a:bgFillStyleLst>
        <a:solidFill><a:schemeClr val=""phClr""/></a:solidFill>
        <a:solidFill><a:schemeClr val=""phClr""/></a:solidFill>
        <a:solidFill><a:schemeClr val=""phClr""/></a:solidFill>
      </a:bgFillStyleLst>
    </a:fmtScheme>
  </a:themeElements>
</a:theme>";
        }

        private static XDocument ReadXDocument(ZipArchiveEntry entry)
        {
            using var s = entry.Open();
            using var sr = new StreamReader(s, Encoding.UTF8, detectEncodingFromByteOrderMarks: true);
            string xml = sr.ReadToEnd().TrimStart('\uFEFF');
            return XDocument.Parse(xml);
        }

        private static void ReplaceEntryText(ZipArchive archive, string path, string content)
        {
            var existing = FindEntry(archive, path);
            existing?.Delete();
            var created = archive.CreateEntry(path, CompressionLevel.Optimal);
            using var es = created.Open();
            byte[] bytes = Utf8NoBom.GetBytes(content);
            es.Write(bytes, 0, bytes.Length);
        }

        private static ZipArchiveEntry? FindEntry(ZipArchive archive, string path)
        {
            foreach (var e in archive.Entries)
            {
                if (string.Equals(e.FullName.Replace('\\', '/'), path, StringComparison.OrdinalIgnoreCase))
                {
                    return e;
                }
            }
            return null;
        }

        private static string EscapeXml(string value)
            => value.Replace("&", "&amp;").Replace("<", "&lt;").Replace(">", "&gt;").Replace("\"", "&quot;");
    }
}
