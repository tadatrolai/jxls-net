using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.IO.Compression;
using System.Linq;
using System.Runtime.CompilerServices;
using System.Text;
using System.Xml.Linq;
using Jxls.Area;
using Jxls.Common;
using Jxls.Transform.Npoi;
using NPOI.SS.UserModel;
using NPOI.SS.Util;
using NPOI.XSSF.Streaming;

namespace Jxls.Command.Npoi
{
    public sealed class ThreadedCommentEntry
    {
        public string SheetName { get; set; } = string.Empty;
        public string CellRef { get; set; } = "A1";
        public string Author { get; set; } = "Author";
        public string Text { get; set; } = string.Empty;
        public bool Resolved { get; set; }
        public List<(string Author, string Text)> Replies { get; set; } = new();
    }

    /// <summary>
    /// Declarative Excel 365 Threaded Comments command (<c>jx:threadComment</c>).
    /// Syntax: <c>jx:threadComment(author="Finance Lead" text="${reviewNote}" replies="Bob: Approved|Carol: Verified" resolved="false" lastCell="B2")</c>.
    /// Emits native OOXML <c>xl/persons/person.xml</c> and <c>xl/threadedComments/threadedCommentN.xml</c> parts.
    /// </summary>
    public class ThreadedCommentCommand : AbstractCommand
    {
        public const string CommandName = "threadComment";

        internal static readonly ConditionalWeakTable<IWorkbook, List<ThreadedCommentEntry>> WorkbookComments = new();

        public override string Name => CommandName;

        public string? Author { get; set; }
        public string? Text { get; set; }
        public string? Replies { get; set; }
        public string? Resolved { get; set; }

        private IArea? _area;

        public override ICommand AddArea(IArea area)
        {
            if (area == null) throw new ArgumentNullException(nameof(area));
            if (AreaList.Count >= 1)
            {
                throw new ArgumentException("You can only add 1 area to 'threadComment' command");
            }
            _area = area;
            return base.AddArea(area);
        }

        public override Size ApplyAt(CellRef cellRef, IContext context)
        {
            if (_area == null)
            {
                throw new ArgumentException("No area is defined for 'threadComment' command");
            }

            Size size = _area.ApplyAt(cellRef, context);

            var transformer = GetTransformer();
            if (transformer is NpoiTransformer npoiTransformer && !string.IsNullOrEmpty(cellRef.SheetName))
            {
                var targetWb = npoiTransformer.Workbook is SXSSFWorkbook sxssf
                    ? (IWorkbook)sxssf.XssfWorkbook
                    : npoiTransformer.Workbook;

                string author = ShapeCommand.Interpolate(Author, context);
                if (string.IsNullOrWhiteSpace(author)) author = "Jxls.Net";

                string text = ShapeCommand.Interpolate(Text, context);
                string resolvedRaw = ShapeCommand.Interpolate(Resolved, context);
                bool isResolved = string.Equals(resolvedRaw, "true", StringComparison.OrdinalIgnoreCase) || resolvedRaw == "1";

                var replyList = new List<(string Author, string Text)>();
                string repliesRaw = ShapeCommand.Interpolate(Replies, context);
                if (!string.IsNullOrWhiteSpace(repliesRaw))
                {
                    foreach (var part in repliesRaw.Split(new[] { '|' }, StringSplitOptions.RemoveEmptyEntries))
                    {
                        string trimmed = part.Trim();
                        if (trimmed.Length == 0) continue;
                        int colon = trimmed.IndexOf(':');
                        if (colon > 0 && colon < trimmed.Length - 1)
                        {
                            replyList.Add((trimmed.Substring(0, colon).Trim(), trimmed.Substring(colon + 1).Trim()));
                        }
                        else
                        {
                            replyList.Add((author, trimmed));
                        }
                    }
                }

                if (!string.IsNullOrWhiteSpace(text))
                {
                    var entry = new ThreadedCommentEntry
                    {
                        SheetName = cellRef.SheetName!,
                        CellRef = new CellReference(cellRef.Row, cellRef.Col).FormatAsString(),
                        Author = author,
                        Text = text,
                        Resolved = isResolved,
                        Replies = replyList
                    };

                    var list = WorkbookComments.GetOrCreateValue(targetWb);
                    lock (list)
                    {
                        list.Add(entry);
                    }
                }
            }

            return size;
        }

        internal static bool HasPendingComments(IWorkbook workbook)
        {
            var targetWb = workbook is SXSSFWorkbook sxssf ? (IWorkbook)sxssf.XssfWorkbook : workbook;
            if (!WorkbookComments.TryGetValue(targetWb, out var list)) return false;
            lock (list)
            {
                return list.Count > 0;
            }
        }

        internal static List<ThreadedCommentEntry> TakePendingComments(IWorkbook workbook)
        {
            var targetWb = workbook is SXSSFWorkbook sxssf ? (IWorkbook)sxssf.XssfWorkbook : workbook;
            if (!WorkbookComments.TryGetValue(targetWb, out var list)) return new List<ThreadedCommentEntry>();
            lock (list)
            {
                var snapshot = list.ToList();
                list.Clear();
                return snapshot;
            }
        }
    }

    /// <summary>
    /// Pure-managed OOXML post-processor that injects Excel 365 threaded comments
    /// (<c>xl/persons/person.xml</c> + <c>xl/threadedComments/threadedCommentN.xml</c>) into an <c>.xlsx</c> stream.
    /// </summary>
    public static class ThreadedCommentInjector
    {
        private static readonly XNamespace TcNs = "http://schemas.microsoft.com/office/spreadsheetml/2018/threadedcomments";
        private static readonly XNamespace RelNs = "http://schemas.openxmlformats.org/package/2006/relationships";
        private static readonly XNamespace CtNs = "http://schemas.openxmlformats.org/package/2006/content-types";
        private static readonly XNamespace MainNs = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
        private static readonly XNamespace OfficeRelNs = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";

        private const string PersonRelType = "http://schemas.microsoft.com/office/2017/10/relationships/person";
        private const string TcRelType = "http://schemas.microsoft.com/office/2017/10/relationships/threadedComment";
        private const string PersonContentType = "application/vnd.ms-excel.person+xml";
        private const string TcContentType = "application/vnd.ms-excel.threadedcomments+xml";

        public static void Inject(Stream inputXlsx, Stream outputXlsx, IReadOnlyList<ThreadedCommentEntry> comments)
        {
            if (inputXlsx == null) throw new ArgumentNullException(nameof(inputXlsx));
            if (outputXlsx == null) throw new ArgumentNullException(nameof(outputXlsx));

            if (comments == null || comments.Count == 0)
            {
                inputXlsx.CopyTo(outputXlsx);
                return;
            }

            using var workMs = new MemoryStream();
            inputXlsx.CopyTo(workMs);
            workMs.Position = 0;

            using (var zip = new ZipArchive(workMs, ZipArchiveMode.Update, leaveOpen: true))
            {
                // 1. Collect unique authors -> GUID
                var persons = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);
                foreach (var c in comments)
                {
                    string a = string.IsNullOrWhiteSpace(c.Author) ? "Jxls.Net" : c.Author.Trim();
                    if (!persons.ContainsKey(a)) persons[a] = "{" + Guid.NewGuid().ToString().ToUpperInvariant() + "}";
                    foreach (var r in c.Replies)
                    {
                        string ra = string.IsNullOrWhiteSpace(r.Author) ? a : r.Author.Trim();
                        if (!persons.ContainsKey(ra)) persons[ra] = "{" + Guid.NewGuid().ToString().ToUpperInvariant() + "}";
                    }
                }

                // 2. Write xl/persons/person.xml
                var personDoc = new XDocument(
                    new XDeclaration("1.0", "UTF-8", "yes"),
                    new XElement(TcNs + "personList",
                        persons.Select(kvp => new XElement(TcNs + "person",
                            new XAttribute("displayName", kvp.Key),
                            new XAttribute("id", kvp.Value),
                            new XAttribute("userId", kvp.Key),
                            new XAttribute("providerId", "None")))));
                WriteXmlEntry(zip, "xl/persons/person.xml", personDoc);

                // 3. Register person.xml relationship in xl/_rels/workbook.xml.rels
                EnsureRelationship(zip, "xl/_rels/workbook.xml.rels", PersonRelType, "persons/person.xml");

                // 4. Map sheet names -> worksheet paths (e.g. xl/worksheets/sheet1.xml)
                var sheetPathMap = ResolveSheetPaths(zip);

                // 5. Write threadedCommentN.xml per sheet
                var ctDoc = ReadXmlEntry(zip, "[Content_Types].xml");
                EnsureContentTypeOverride(ctDoc, "/xl/persons/person.xml", PersonContentType);

                int tcFileIdx = 1;
                string timestamp = DateTime.UtcNow.ToString("yyyy-MM-ddTHH:mm:ss.ff", CultureInfo.InvariantCulture);

                foreach (var group in comments.GroupBy(c => c.SheetName, StringComparer.OrdinalIgnoreCase))
                {
                    if (!sheetPathMap.TryGetValue(group.Key, out string? sheetPath) || string.IsNullOrEmpty(sheetPath))
                    {
                        continue;
                    }

                    var tcElements = new List<XElement>();
                    foreach (var c in group)
                    {
                        string rootId = "{" + Guid.NewGuid().ToString().ToUpperInvariant() + "}";
                        string authorName = string.IsNullOrWhiteSpace(c.Author) ? "Jxls.Net" : c.Author.Trim();
                        var rootEl = new XElement(TcNs + "threadedComment",
                            new XAttribute("ref", c.CellRef),
                            new XAttribute("dT", timestamp),
                            new XAttribute("personId", persons[authorName]),
                            new XAttribute("id", rootId));
                        if (c.Resolved)
                        {
                            rootEl.Add(new XAttribute("done", "1"));
                        }
                        rootEl.Add(new XElement(TcNs + "text", c.Text));
                        tcElements.Add(rootEl);

                        foreach (var reply in c.Replies)
                        {
                            string replyAuthor = string.IsNullOrWhiteSpace(reply.Author) ? authorName : reply.Author.Trim();
                            string replyId = "{" + Guid.NewGuid().ToString().ToUpperInvariant() + "}";
                            tcElements.Add(new XElement(TcNs + "threadedComment",
                                new XAttribute("ref", c.CellRef),
                                new XAttribute("dT", timestamp),
                                new XAttribute("personId", persons[replyAuthor]),
                                new XAttribute("id", replyId),
                                new XAttribute("parentId", rootId),
                                new XElement(TcNs + "text", reply.Text)));
                        }
                    }

                    string tcEntryPath = $"xl/threadedComments/threadedComment{tcFileIdx}.xml";
                    var tcDoc = new XDocument(
                        new XDeclaration("1.0", "UTF-8", "yes"),
                        new XElement(TcNs + "threadedComments", tcElements));
                    WriteXmlEntry(zip, tcEntryPath, tcDoc);

                    // Register sheet rel -> ../threadedComments/threadedCommentN.xml
                    string sheetFileName = Path.GetFileName(sheetPath);
                    string sheetRelsPath = $"xl/worksheets/_rels/{sheetFileName}.rels";
                    EnsureRelationship(zip, sheetRelsPath, TcRelType, $"../threadedComments/threadedComment{tcFileIdx}.xml");
                    EnsureContentTypeOverride(ctDoc, "/" + tcEntryPath, TcContentType);

                    tcFileIdx++;
                }

                WriteXmlEntry(zip, "[Content_Types].xml", ctDoc);
            }

            workMs.Position = 0;
            workMs.CopyTo(outputXlsx);
        }

        private static Dictionary<string, string> ResolveSheetPaths(ZipArchive zip)
        {
            var result = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);
            var wbDoc = ReadXmlEntry(zip, "xl/workbook.xml");
            var relsDoc = ReadXmlEntry(zip, "xl/_rels/workbook.xml.rels");

            var relMap = new Dictionary<string, string>(StringComparer.Ordinal);
            foreach (var rel in relsDoc.Descendants(RelNs + "Relationship"))
            {
                string? id = rel.Attribute("Id")?.Value;
                string? target = rel.Attribute("Target")?.Value;
                if (!string.IsNullOrEmpty(id) && !string.IsNullOrEmpty(target))
                {
                    relMap[id!] = target!.TrimStart('/');
                }
            }

            foreach (var sheetEl in wbDoc.Descendants(MainNs + "sheet"))
            {
                string? name = sheetEl.Attribute("name")?.Value;
                string? rid = sheetEl.Attribute(OfficeRelNs + "id")?.Value;
                if (!string.IsNullOrEmpty(name) && !string.IsNullOrEmpty(rid) && relMap.TryGetValue(rid!, out string? target))
                {
                    string fullPath = target.StartsWith("xl/", StringComparison.OrdinalIgnoreCase) ? target : "xl/" + target;
                    result[name!] = fullPath;
                }
            }

            return result;
        }

        private static XDocument ReadXmlEntry(ZipArchive zip, string entryName)
        {
            var entry = zip.GetEntry(entryName);
            if (entry == null)
            {
                if (entryName.EndsWith(".rels", StringComparison.OrdinalIgnoreCase))
                {
                    return new XDocument(new XDeclaration("1.0", "UTF-8", "yes"), new XElement(RelNs + "Relationships"));
                }
                return new XDocument(new XDeclaration("1.0", "UTF-8", "yes"), new XElement(CtNs + "Types"));
            }

            using var s = entry.Open();
            using var sr = new StreamReader(s, Encoding.UTF8, detectEncodingFromByteOrderMarks: true);
            string xml = sr.ReadToEnd().TrimStart('\uFEFF');
            return XDocument.Parse(xml);
        }

        private static void WriteXmlEntry(ZipArchive zip, string entryName, XDocument doc)
        {
            zip.GetEntry(entryName)?.Delete();
            var entry = zip.CreateEntry(entryName, CompressionLevel.Optimal);
            using var s = entry.Open();
            using var sw = new StreamWriter(s, new UTF8Encoding(encoderShouldEmitUTF8Identifier: false));
            doc.Save(sw, SaveOptions.DisableFormatting);
        }

        private static void EnsureRelationship(ZipArchive zip, string relsPath, string relType, string target)
        {
            var doc = ReadXmlEntry(zip, relsPath);
            var root = doc.Root!;
            bool exists = root.Elements(RelNs + "Relationship")
                .Any(e => string.Equals(e.Attribute("Target")?.Value, target, StringComparison.OrdinalIgnoreCase));
            if (exists) return;

            int maxNum = 0;
            foreach (var rel in root.Elements(RelNs + "Relationship"))
            {
                string? id = rel.Attribute("Id")?.Value;
                if (id != null && id.StartsWith("rId", StringComparison.OrdinalIgnoreCase) &&
                    int.TryParse(id.Substring(3), NumberStyles.Integer, CultureInfo.InvariantCulture, out int n))
                {
                    if (n > maxNum) maxNum = n;
                }
            }

            root.Add(new XElement(RelNs + "Relationship",
                new XAttribute("Id", $"rId{maxNum + 1}"),
                new XAttribute("Type", relType),
                new XAttribute("Target", target)));
            WriteXmlEntry(zip, relsPath, doc);
        }

        private static void EnsureContentTypeOverride(XDocument ctDoc, string partName, string contentType)
        {
            var root = ctDoc.Root!;
            bool exists = root.Elements(CtNs + "Override")
                .Any(e => string.Equals(e.Attribute("PartName")?.Value, partName, StringComparison.OrdinalIgnoreCase));
            if (!exists)
            {
                root.Add(new XElement(CtNs + "Override",
                    new XAttribute("PartName", partName),
                    new XAttribute("ContentType", contentType)));
            }
        }
    }
}
