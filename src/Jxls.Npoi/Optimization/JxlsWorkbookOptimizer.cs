using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.IO.Compression;
using System.Linq;
using System.Text;
using System.Xml;
using System.Xml.Linq;
using NPOI.SS.UserModel;
using NPOI.SS.Util;
using NPOI.XSSF.UserModel;

namespace Jxls.Npoi.Optimization
{
    /// <summary>
    /// Pure-managed OOXML (<c>.xlsx</c>) workbook optimizer and file-size reducer.
    /// Trims phantom empty/formatted rows and trailing cells, deduplicates <c>xl/sharedStrings.xml</c>,
    /// prunes unreferenced <c>&lt;cellXfs&gt;</c> styles in <c>xl/styles.xml</c>, removes <c>xl/calcChain.xml</c>,
    /// and recompresses the ZIP package cleanly without losing data, formulas, charts, or active styles.
    /// </summary>
    public static class JxlsWorkbookOptimizer
    {
        private static readonly XNamespace MainNs = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
        private static readonly XNamespace ContentTypesNs = "http://schemas.openxmlformats.org/package/2006/content-types";
        private static readonly XNamespace PackageRelsNs = "http://schemas.openxmlformats.org/package/2006/relationships";

        /// <summary>
        /// Optimizes an <c>.xlsx</c> file on disk and writes the optimized workbook to <paramref name="outputPath"/>.
        /// </summary>
        public static WorkbookOptimizationReport OptimizeFile(
            string inputPath,
            string outputPath,
            WorkbookOptimizationOptions? options = null)
        {
            if (string.IsNullOrWhiteSpace(inputPath)) throw new ArgumentException("Input path must not be empty.", nameof(inputPath));
            if (string.IsNullOrWhiteSpace(outputPath)) throw new ArgumentException("Output path must not be empty.", nameof(outputPath));

            byte[] inputBytes = File.ReadAllBytes(inputPath);
            using var inMs = new MemoryStream(inputBytes, writable: false);
            using var outMs = new MemoryStream();
            var report = Optimize(inMs, outMs, options);
            string? dir = Path.GetDirectoryName(outputPath);
            if (!string.IsNullOrEmpty(dir) && !Directory.Exists(dir)) Directory.CreateDirectory(dir);
            File.WriteAllBytes(outputPath, outMs.ToArray());
            return report;
        }

        /// <summary>
        /// Optimizes an <c>.xlsx</c> workbook stream and returns the optimized bytes plus report.
        /// </summary>
        public static (byte[] Bytes, WorkbookOptimizationReport Report) OptimizeToBytes(
            Stream inputStream,
            WorkbookOptimizationOptions? options = null)
        {
            if (inputStream == null) throw new ArgumentNullException(nameof(inputStream));
            using var outMs = new MemoryStream();
            var report = Optimize(inputStream, outMs, options);
            return (outMs.ToArray(), report);
        }

        /// <summary>
        /// Optimizes an <c>.xlsx</c> workbook from <paramref name="inputStream"/> into <paramref name="outputStream"/>.
        /// </summary>
        public static WorkbookOptimizationReport Optimize(
            Stream inputStream,
            Stream outputStream,
            WorkbookOptimizationOptions? options = null)
        {
            if (inputStream == null) throw new ArgumentNullException(nameof(inputStream));
            if (outputStream == null) throw new ArgumentNullException(nameof(outputStream));

            options ??= new WorkbookOptimizationOptions();
            var report = new WorkbookOptimizationReport();

            byte[] originalBytes = ReadAllBytesNonClosing(inputStream);
            report.OriginalBytes = originalBytes.Length;

            byte[] workingBytes = originalBytes;

            // Phase 1: NPOI structural pass — trim phantom rows & trailing blank cells
            if (options.TrimPhantomRowsAndColumns)
            {
                workingBytes = TrimPhantomRowsAndCells(workingBytes, report);
            }

            // Phase 2: OOXML package pass — calcChain, sharedStrings dedup, unused style pruning, ZIP recompression
            byte[] finalBytes = OptimizeOoxmlPackage(workingBytes, options, report);

            outputStream.Write(finalBytes, 0, finalBytes.Length);
            report.OptimizedBytes = finalBytes.Length;
            return report;
        }

        private static byte[] TrimPhantomRowsAndCells(byte[] xlsxBytes, WorkbookOptimizationReport report)
        {
            using var inMs = new MemoryStream(xlsxBytes, writable: false);
            using var wb = new XSSFWorkbook(inMs);
            bool modified = false;

            for (int s = 0; s < wb.NumberOfSheets; s++)
            {
                if (wb.GetSheetAt(s) is not XSSFSheet sheet) continue;

                // Protect cells inside merged regions from trimming
                var mergedRanges = new List<CellRangeAddress>();
                for (int m = 0; m < sheet.NumMergedRegions; m++)
                {
                    var region = sheet.GetMergedRegion(m);
                    if (region != null) mergedRanges.Add(region);
                }

                // Protect cells inside Excel Tables
                var tableRanges = new List<CellRangeAddress>();
                foreach (var table in sheet.GetTables())
                {
                    string? refStr = table.GetCTTable()?.@ref;
                    if (!string.IsNullOrWhiteSpace(refStr))
                    {
                        try { tableRanges.Add(CellRangeAddress.ValueOf(refStr)); }
                        catch { /* ignore malformed ref */ }
                    }
                }

                bool IsProtected(int r, int c)
                {
                    for (int i = 0; i < mergedRanges.Count; i++)
                    {
                        if (mergedRanges[i].IsInRange(r, c)) return true;
                    }
                    for (int i = 0; i < tableRanges.Count; i++)
                    {
                        if (tableRanges[i].IsInRange(r, c)) return true;
                    }
                    return false;
                }

                var rowsToRemove = new List<IRow>();

                for (int r = sheet.LastRowNum; r >= sheet.FirstRowNum && r >= 0; r--)
                {
                    var row = sheet.GetRow(r);
                    if (row == null) continue;

                    int lastMeaningfulCol = -1;
                    int cellCountInRow = 0;
                    var trailingBlankCells = new List<ICell>();

                    for (int c = row.LastCellNum - 1; c >= 0; c--)
                    {
                        var cell = row.GetCell(c);
                        if (cell == null) continue;
                        cellCountInRow++;

                        bool meaningful = IsMeaningfulCell(cell) || IsProtected(r, c);
                        if (meaningful)
                        {
                            if (lastMeaningfulCol < 0) lastMeaningfulCol = c;
                        }
                        else if (lastMeaningfulCol < 0)
                        {
                            trailingBlankCells.Add(cell);
                        }
                    }

                    if (lastMeaningfulCol < 0)
                    {
                        // Entire row is phantom (blank cells / only formatting / empty row)
                        rowsToRemove.Add(row);
                        report.TrimmedCells += cellCountInRow;
                    }
                    else if (trailingBlankCells.Count > 0)
                    {
                        foreach (var blankCell in trailingBlankCells)
                        {
                            row.RemoveCell(blankCell);
                            report.TrimmedCells++;
                            modified = true;
                        }
                    }
                }

                foreach (var row in rowsToRemove)
                {
                    sheet.RemoveRow(row);
                    report.TrimmedRows++;
                    modified = true;
                }
            }

            if (!modified) return xlsxBytes;

            using var outMs = new MemoryStream();
            wb.Write(outMs, leaveOpen: true);
            return outMs.ToArray();
        }

        private static bool IsMeaningfulCell(ICell cell)
        {
            if (cell.CellComment != null || cell.Hyperlink != null) return true;
            return cell.CellType switch
            {
                CellType.Blank => false,
                CellType.String => !string.IsNullOrEmpty(cell.StringCellValue),
                CellType.Numeric => true,
                CellType.Boolean => true,
                CellType.Formula => !string.IsNullOrWhiteSpace(cell.CellFormula),
                CellType.Error => true,
                _ => false
            };
        }

        private static byte[] OptimizeOoxmlPackage(
            byte[] xlsxBytes,
            WorkbookOptimizationOptions options,
            WorkbookOptimizationReport report)
        {
            var entries = new Dictionary<string, byte[]>(StringComparer.OrdinalIgnoreCase);
            var entryOrder = new List<string>();

            using (var inMs = new MemoryStream(xlsxBytes, writable: false))
            using (var zip = new ZipArchive(inMs, ZipArchiveMode.Read, leaveOpen: true))
            {
                if (zip.Entries.Count > options.MaxZipEntries)
                {
                    throw new InvalidOperationException(
                        $"Workbook archive contains {zip.Entries.Count} entries, exceeding MaxZipEntries ({options.MaxZipEntries}).");
                }

                foreach (var entry in zip.Entries)
                {
                    using var es = entry.Open();
                    using var copyMs = new MemoryStream();
                    es.CopyTo(copyMs);
                    entries[entry.FullName] = copyMs.ToArray();
                    entryOrder.Add(entry.FullName);
                }
            }

            // 1. Remove xl/calcChain.xml if requested
            if (options.RemoveCalcChain && entries.Remove("xl/calcChain.xml"))
            {
                report.RemovedParts.Add("xl/calcChain.xml");
                entryOrder.RemoveAll(n => string.Equals(n, "xl/calcChain.xml", StringComparison.OrdinalIgnoreCase));
                RemoveCalcChainReferences(entries);
            }

            // Identify worksheet XML parts
            var sheetParts = entryOrder
                .Where(n => n.StartsWith("xl/worksheets/sheet", StringComparison.OrdinalIgnoreCase) &&
                            n.EndsWith(".xml", StringComparison.OrdinalIgnoreCase))
                .ToList();

            // Parse worksheet XMLs once if needed for sharedStrings or styles
            Dictionary<string, XDocument>? sheetDocs = null;
            if ((options.DeduplicateSharedStrings && entries.ContainsKey("xl/sharedStrings.xml")) ||
                (options.PruneUnusedStyles && entries.ContainsKey("xl/styles.xml")))
            {
                sheetDocs = new Dictionary<string, XDocument>(StringComparer.OrdinalIgnoreCase);
                foreach (var sp in sheetParts)
                {
                    if (entries.TryGetValue(sp, out var bytes))
                    {
                        sheetDocs[sp] = ParseXmlSafe(bytes);
                    }
                }
            }

            // 2. Deduplicate sharedStrings.xml
            if (options.DeduplicateSharedStrings &&
                sheetDocs != null &&
                entries.TryGetValue("xl/sharedStrings.xml", out var sstBytes))
            {
                DeduplicateSharedStrings(sstBytes, entries, sheetDocs, report);
            }

            // 3. Prune unused cellXfs in styles.xml
            if (options.PruneUnusedStyles &&
                sheetDocs != null &&
                entries.TryGetValue("xl/styles.xml", out var stylesBytes))
            {
                PruneUnusedStyles(stylesBytes, entries, sheetDocs, report);
            }

            // Serialize modified sheet XMLs back to entries
            if (sheetDocs != null)
            {
                foreach (var kv in sheetDocs)
                {
                    entries[kv.Key] = SaveXmlCompact(kv.Value);
                }
            }

            // 4. Repack ZIP with configured compression level
            CompressionLevel level = CompressionLevel.Optimal;
#if NET8_0_OR_GREATER
            if (options.RecompressZipSmallest)
            {
                level = CompressionLevel.SmallestSize;
            }
#endif
            if (!options.RecompressZipSmallest)
            {
                level = CompressionLevel.Fastest;
            }

            using var outMs = new MemoryStream();
            using (var outZip = new ZipArchive(outMs, ZipArchiveMode.Create, leaveOpen: true))
            {
                foreach (var name in entryOrder)
                {
                    if (!entries.TryGetValue(name, out var data)) continue;
                    var outEntry = outZip.CreateEntry(name, level);
                    using var es = outEntry.Open();
                    es.Write(data, 0, data.Length);
                }
            }

            return outMs.ToArray();
        }

        private static void RemoveCalcChainReferences(Dictionary<string, byte[]> entries)
        {
            if (entries.TryGetValue("[Content_Types].xml", out var ctBytes))
            {
                var doc = ParseXmlSafe(ctBytes);
                bool changed = false;
                foreach (var ov in doc.Root?.Elements(ContentTypesNs + "Override").ToList() ?? new List<XElement>())
                {
                    string? partName = (string?)ov.Attribute("PartName");
                    if (string.Equals(partName, "/xl/calcChain.xml", StringComparison.OrdinalIgnoreCase))
                    {
                        ov.Remove();
                        changed = true;
                    }
                }
                if (changed) entries["[Content_Types].xml"] = SaveXmlCompact(doc);
            }

            if (entries.TryGetValue("xl/_rels/workbook.xml.rels", out var relsBytes))
            {
                var doc = ParseXmlSafe(relsBytes);
                bool changed = false;
                foreach (var rel in doc.Root?.Elements(PackageRelsNs + "Relationship").ToList() ?? new List<XElement>())
                {
                    string? target = (string?)rel.Attribute("Target");
                    if (target != null && target.EndsWith("calcChain.xml", StringComparison.OrdinalIgnoreCase))
                    {
                        rel.Remove();
                        changed = true;
                    }
                }
                if (changed) entries["xl/_rels/workbook.xml.rels"] = SaveXmlCompact(doc);
            }
        }

        private static void DeduplicateSharedStrings(
            byte[] sstBytes,
            Dictionary<string, byte[]> entries,
            Dictionary<string, XDocument> sheetDocs,
            WorkbookOptimizationReport report)
        {
            var sstDoc = ParseXmlSafe(sstBytes);
            var root = sstDoc.Root;
            if (root == null) return;

            var siElements = root.Elements(MainNs + "si").ToList();
            if (siElements.Count <= 1) return;

            var newSiList = new List<XElement>(siElements.Count);
            var indexMap = new int[siElements.Count];
            var plainTextToNewIndex = new Dictionary<string, int>(StringComparer.Ordinal);
            int duplicatesRemoved = 0;

            for (int i = 0; i < siElements.Count; i++)
            {
                var si = siElements[i];
                var children = si.Elements().ToList();
                // Only deduplicate plain <si><t>...</t></si> entries (preserve rich text <r> & phonetic <rPh> verbatim)
                if (children.Count == 1 && children[0].Name == MainNs + "t")
                {
                    string text = children[0].Value;
                    if (plainTextToNewIndex.TryGetValue(text, out int existingIdx))
                    {
                        indexMap[i] = existingIdx;
                        duplicatesRemoved++;
                        continue;
                    }

                    int newIdx = newSiList.Count;
                    plainTextToNewIndex[text] = newIdx;
                    newSiList.Add(si);
                    indexMap[i] = newIdx;
                }
                else
                {
                    int newIdx = newSiList.Count;
                    newSiList.Add(si);
                    indexMap[i] = newIdx;
                }
            }

            if (duplicatesRemoved == 0) return;

            // Rebuild sst root
            root.RemoveNodes();
            foreach (var si in newSiList)
            {
                root.Add(si);
            }
            root.SetAttributeValue("uniqueCount", newSiList.Count.ToString(CultureInfo.InvariantCulture));
            entries["xl/sharedStrings.xml"] = SaveXmlCompact(sstDoc);
            report.DeduplicatedStrings = duplicatesRemoved;

            // Remap t="s" cell values across all sheets
            foreach (var sheetDoc in sheetDocs.Values)
            {
                foreach (var c in sheetDoc.Descendants(MainNs + "c"))
                {
                    if (!string.Equals((string?)c.Attribute("t"), "s", StringComparison.Ordinal)) continue;
                    var v = c.Element(MainNs + "v");
                    if (v == null) continue;
                    if (int.TryParse(v.Value, NumberStyles.Integer, CultureInfo.InvariantCulture, out int oldIdx) &&
                        oldIdx >= 0 && oldIdx < indexMap.Length)
                    {
                        int newIdx = indexMap[oldIdx];
                        if (newIdx != oldIdx)
                        {
                            v.Value = newIdx.ToString(CultureInfo.InvariantCulture);
                        }
                    }
                }
            }
        }

        private static void PruneUnusedStyles(
            byte[] stylesBytes,
            Dictionary<string, byte[]> entries,
            Dictionary<string, XDocument> sheetDocs,
            WorkbookOptimizationReport report)
        {
            var stylesDoc = ParseXmlSafe(stylesBytes);
            var cellXfs = stylesDoc.Root?.Element(MainNs + "cellXfs");
            if (cellXfs == null) return;

            var xfList = cellXfs.Elements(MainNs + "xf").ToList();
            if (xfList.Count <= 1) return;

            // Always retain index 0 (default workbook style)
            var usedIndices = new HashSet<int> { 0 };

            foreach (var sheetDoc in sheetDocs.Values)
            {
                foreach (var elem in sheetDoc.Descendants())
                {
                    var name = elem.Name;
                    if (name != MainNs + "c" && name != MainNs + "row" && name != MainNs + "col") continue;

                    var sAttr = elem.Attribute("s");
                    if (sAttr != null &&
                        int.TryParse(sAttr.Value, NumberStyles.Integer, CultureInfo.InvariantCulture, out int idx) &&
                        idx >= 0 && idx < xfList.Count)
                    {
                        usedIndices.Add(idx);
                    }
                }
            }

            if (usedIndices.Count >= xfList.Count) return;

            var indexMap = new int[xfList.Count];
            var keptXfs = new List<XElement>(usedIndices.Count);
            for (int i = 0; i < xfList.Count; i++)
            {
                if (usedIndices.Contains(i))
                {
                    indexMap[i] = keptXfs.Count;
                    keptXfs.Add(xfList[i]);
                }
                else
                {
                    indexMap[i] = 0;
                }
            }

            int removed = xfList.Count - keptXfs.Count;
            if (removed <= 0) return;

            cellXfs.RemoveNodes();
            foreach (var xf in keptXfs)
            {
                cellXfs.Add(xf);
            }
            cellXfs.SetAttributeValue("count", keptXfs.Count.ToString(CultureInfo.InvariantCulture));
            entries["xl/styles.xml"] = SaveXmlCompact(stylesDoc);
            report.RemovedStyles = removed;

            // Remap all s="..." attributes in sheet XMLs
            foreach (var sheetDoc in sheetDocs.Values)
            {
                foreach (var elem in sheetDoc.Descendants())
                {
                    var name = elem.Name;
                    if (name != MainNs + "c" && name != MainNs + "row" && name != MainNs + "col") continue;

                    var sAttr = elem.Attribute("s");
                    if (sAttr != null &&
                        int.TryParse(sAttr.Value, NumberStyles.Integer, CultureInfo.InvariantCulture, out int oldIdx) &&
                        oldIdx >= 0 && oldIdx < indexMap.Length)
                    {
                        int newIdx = indexMap[oldIdx];
                        if (newIdx != oldIdx)
                        {
                            sAttr.Value = newIdx.ToString(CultureInfo.InvariantCulture);
                        }
                    }
                }
            }
        }

        private static XDocument ParseXmlSafe(byte[] bytes)
        {
            var settings = new XmlReaderSettings
            {
                DtdProcessing = DtdProcessing.Prohibit,
                XmlResolver = null
            };
            using var ms = new MemoryStream(bytes, writable: false);
            using var reader = XmlReader.Create(ms, settings);
            return XDocument.Load(reader, LoadOptions.PreserveWhitespace);
        }

        private static byte[] SaveXmlCompact(XDocument doc)
        {
            using var ms = new MemoryStream();
            var settings = new XmlWriterSettings
            {
                Encoding = new UTF8Encoding(encoderShouldEmitUTF8Identifier: false),
                Indent = false,
                OmitXmlDeclaration = false
            };
            using (var writer = XmlWriter.Create(ms, settings))
            {
                doc.Save(writer);
            }
            return ms.ToArray();
        }

        private static byte[] ReadAllBytesNonClosing(Stream stream)
        {
            if (stream.CanSeek) stream.Position = 0;
            using var ms = new MemoryStream();
            stream.CopyTo(ms);
            return ms.ToArray();
        }
    }
}
