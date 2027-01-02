using System;
using System.Collections.Generic;
using System.Linq;
using System.Security;
using System.Text;
using Jxls.Command.Npoi;
using Jxls.Common;
using NPOI.OpenXml4Net.OPC;
using NPOI.OpenXmlFormats.Spreadsheet;
using NPOI.SS.UserModel;
using NPOI.XSSF.Streaming;
using NPOI.XSSF.UserModel;

namespace Jxls.Transform.Npoi
{
    /// <summary>
    /// Pre-write action that materializes <c>jx:slicer</c> definitions into native OOXML
    /// <c>xl/slicerCaches/slicerCacheN.xml</c> and <c>xl/slicers/slicerN.xml</c> parts linked to
    /// <see cref="XSSFTable"/> columns via <c>x14:slicerCaches</c> and <c>x14:slicerList</c> extensions.
    /// Automatically registered by <see cref="JxlsNpoiTemplateFillerBuilder"/>.
    /// </summary>
    public sealed class SlicerPreWriteAction : IPreWriteAction
    {
        private const string SlicerCacheContentType = "application/vnd.ms-excel.slicerCache+xml";
        private const string SlicerContentType = "application/vnd.ms-excel.slicer+xml";
        private const string SlicerCacheRelType = "http://schemas.microsoft.com/office/2007/relationships/slicerCache";
        private const string SlicerRelType = "http://schemas.microsoft.com/office/2007/relationships/slicer";
        private const string WorkbookSlicerCachesExtUri = "{B58B0392-4F1F-4190-BB64-5DF3571DCE5F}";
        private const string SheetSlicerListExtUri = "{A8765BA9-456A-4dab-B4F3-ACF838C121DE}";

        private static readonly Encoding Utf8NoBom = new UTF8Encoding(encoderShouldEmitUTF8Identifier: false);

        public void PreWrite(ITransformer transformer, IPublicContext context)
        {
            if (transformer is not NpoiTransformer npoiTransformer)
            {
                return;
            }

            var workbook = npoiTransformer.Workbook;
            var targetWb = workbook is SXSSFWorkbook sxssf ? (IWorkbook)sxssf.XssfWorkbook : workbook;

            if (!SlicerCommand.WorkbookSlicers.TryGetValue(targetWb, out var slicers) || slicers.Count == 0)
            {
                return;
            }

            if (targetWb is not XSSFWorkbook xssfWorkbook)
            {
                return;
            }

            List<SlicerDefinition> snapshot;
            lock (slicers)
            {
                snapshot = slicers.ToList();
                slicers.Clear();
            }

            var opcPackage = xssfWorkbook.Package;
            if (opcPackage == null)
            {
                return;
            }

            var wbPart = xssfWorkbook.GetPackagePart();
            var ctWorkbook = xssfWorkbook.GetCTWorkbook();
            var wbCacheRelIds = new List<string>();
            var slicersBySheet = new Dictionary<XSSFSheet, List<(SlicerDefinition Def, string CacheName)>>();

            int slicerIndex = 1;
            foreach (var def in snapshot)
            {
                var anchorSheet = xssfWorkbook.GetSheet(def.AnchorSheetName) as XSSFSheet;
                if (anchorSheet == null) continue;

                var (table, colId) = FindTableAndColumnId(xssfWorkbook, def.TableName, def.ColumnName);
                if (table == null || colId <= 0) continue;

                uint tableId = table.GetCTTable().id;
                string cacheName = $"Slicer_{SanitizeIdentifier(def.TableName)}_{SanitizeIdentifier(def.ColumnName)}_{slicerIndex}";
                string cachePartUriStr = $"/xl/slicerCaches/slicerCache{slicerIndex}.xml";
                string cacheXml = BuildSlicerCacheXml(cacheName, tableId, colId, def.ColumnName);

                var cachePartName = PackagingUriHelper.CreatePartName(cachePartUriStr);
                if (!opcPackage.ContainPart(cachePartName))
                {
                    var cachePart = opcPackage.CreatePart(cachePartName, SlicerCacheContentType);
                    using var stream = cachePart.GetOutputStream();
                    byte[] bytes = Utf8NoBom.GetBytes(cacheXml);
                    stream.Write(bytes, 0, bytes.Length);

                    var rel = wbPart.AddRelationship(cachePartName, TargetMode.Internal, SlicerCacheRelType);
                    wbCacheRelIds.Add(rel.Id);
                }

                if (!slicersBySheet.TryGetValue(anchorSheet, out var sheetList))
                {
                    sheetList = new List<(SlicerDefinition, string)>();
                    slicersBySheet[anchorSheet] = sheetList;
                }
                sheetList.Add((def, cacheName));
                slicerIndex++;
            }

            if (wbCacheRelIds.Count == 0)
            {
                return;
            }

            // Attach <x14:slicerCaches> extension to workbook.xml
            if (ctWorkbook.extLst == null)
            {
                ctWorkbook.extLst = new CT_ExtensionList();
            }
            ctWorkbook.extLst.ext.RemoveAll(e => string.Equals(e.uri, WorkbookSlicerCachesExtUri, StringComparison.OrdinalIgnoreCase));
            var wbExtSb = new StringBuilder();
            wbExtSb.Append("<x14:slicerCaches xmlns:x14=\"http://schemas.microsoft.com/office/spreadsheetml/2009/9/main\" xmlns:r=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships\">");
            foreach (var rId in wbCacheRelIds)
            {
                wbExtSb.Append("<x14:slicerCache r:id=\"").Append(SecurityElement.Escape(rId)).Append("\"/>");
            }
            wbExtSb.Append("</x14:slicerCaches>");
            ctWorkbook.extLst.ext.Add(new CT_Extension
            {
                uri = WorkbookSlicerCachesExtUri,
                Any = wbExtSb.ToString()
            });

            // Create xl/slicers/slicerN.xml per sheet and attach <x14:slicerList> to worksheet extLst
            int sheetSlicerPartIdx = 1;
            foreach (var kv in slicersBySheet)
            {
                var sheet = kv.Key;
                var sheetPart = sheet.GetPackagePart();
                string slicerPartUriStr = $"/xl/slicers/slicer{sheetSlicerPartIdx++}.xml";
                var slicerPartName = PackagingUriHelper.CreatePartName(slicerPartUriStr);

                string slicerXml = BuildSlicerPartXml(kv.Value);
                if (!opcPackage.ContainPart(slicerPartName))
                {
                    var slicerPart = opcPackage.CreatePart(slicerPartName, SlicerContentType);
                    using var stream = slicerPart.GetOutputStream();
                    byte[] bytes = Utf8NoBom.GetBytes(slicerXml);
                    stream.Write(bytes, 0, bytes.Length);
                }

                var rel = sheetPart.AddRelationship(slicerPartName, TargetMode.Internal, SlicerRelType);
                var ctSheet = sheet.GetCTWorksheet();
                if (ctSheet.extLst == null)
                {
                    ctSheet.extLst = new CT_ExtensionList();
                }
                ctSheet.extLst.ext.RemoveAll(e => string.Equals(e.uri, SheetSlicerListExtUri, StringComparison.OrdinalIgnoreCase));
                string sheetExtXml =
                    "<x14:slicerList xmlns:x14=\"http://schemas.microsoft.com/office/spreadsheetml/2009/9/main\" xmlns:r=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships\">" +
                    $"<x14:slicer r:id=\"{SecurityElement.Escape(rel.Id)}\"/>" +
                    "</x14:slicerList>";
                ctSheet.extLst.ext.Add(new CT_Extension
                {
                    uri = SheetSlicerListExtUri,
                    Any = sheetExtXml
                });
            }
        }

        private static (XSSFTable? Table, uint ColumnId) FindTableAndColumnId(XSSFWorkbook wb, string tableName, string columnName)
        {
            for (int i = 0; i < wb.NumberOfSheets; i++)
            {
                if (wb.GetSheetAt(i) is not XSSFSheet sheet) continue;
                var tables = sheet.GetTables();
                if (tables == null) continue;
                foreach (var table in tables)
                {
                    var ct = table.GetCTTable();
                    if (ct == null) continue;
                    if (!string.Equals(ct.name, tableName, StringComparison.OrdinalIgnoreCase) &&
                        !string.Equals(table.Name, tableName, StringComparison.OrdinalIgnoreCase))
                    {
                        continue;
                    }

                    if (ct.tableColumns?.tableColumn != null)
                    {
                        foreach (var col in ct.tableColumns.tableColumn)
                        {
                            if (string.Equals(col.name, columnName, StringComparison.OrdinalIgnoreCase))
                            {
                                return (table, col.id);
                            }
                        }
                    }
                    return (table, 1);
                }
            }
            return (null, 0);
        }

        private static string BuildSlicerCacheXml(string cacheName, uint tableId, uint columnId, string sourceName)
        {
            return "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>" +
                   "<slicerCacheDefinition xmlns=\"http://schemas.microsoft.com/office/spreadsheetml/2009/9/main\" " +
                   "xmlns:mc=\"http://schemas.openxmlformats.org/markup-compatibility/2006\" " +
                   "xmlns:x15=\"http://schemas.microsoft.com/office/spreadsheetml/2010/11/main\" " +
                   $"name=\"{SecurityElement.Escape(cacheName)}\" sourceName=\"{SecurityElement.Escape(sourceName)}\">" +
                   "<extLst>" +
                   "<ext uri=\"{2F2917AC-EB37-4324-AD4E-5DD8C200BD13}\">" +
                   $"<x15:tableSlicerCache tableId=\"{tableId}\" column=\"{columnId}\"/>" +
                   "</ext>" +
                   "</extLst>" +
                   "</slicerCacheDefinition>";
        }

        private static string BuildSlicerPartXml(List<(SlicerDefinition Def, string CacheName)> items)
        {
            var sb = new StringBuilder();
            sb.Append("<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>");
            sb.Append("<slicers xmlns=\"http://schemas.microsoft.com/office/spreadsheetml/2009/9/main\">");
            int idx = 1;
            foreach (var (def, cacheName) in items)
            {
                string name = $"{SanitizeIdentifier(def.Caption)}_{idx++}";
                sb.Append("<slicer name=\"").Append(SecurityElement.Escape(name)).Append('"');
                sb.Append(" cache=\"").Append(SecurityElement.Escape(cacheName)).Append('"');
                sb.Append(" caption=\"").Append(SecurityElement.Escape(def.Caption)).Append('"');
                sb.Append(" columnCount=\"").Append(def.ColumnCount).Append('"');
                sb.Append(" rowHeight=\"241300\"");
                sb.Append(" style=\"").Append(SecurityElement.Escape(def.StyleName)).Append("\"/>");
            }
            sb.Append("</slicers>");
            return sb.ToString();
        }

        private static string SanitizeIdentifier(string raw)
        {
            var sb = new StringBuilder(raw.Length);
            foreach (char ch in raw)
            {
                sb.Append(char.IsLetterOrDigit(ch) || ch == '_' ? ch : '_');
            }
            return sb.Length > 0 ? sb.ToString() : "Slicer";
        }
    }
}
