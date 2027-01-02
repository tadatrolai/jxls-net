using System;
using System.Collections.Generic;
using System.Text;

namespace Jxls.Npoi.Pdf.Internal
{
    /// <summary>
    /// Collects and serializes ISO 14289-1 (PDF/UA-1) logical structure elements
    /// (<c>/StructTreeRoot</c> -> <c>/Document</c> -> <c>/Table</c> -> <c>/TR</c> -> <c>/TH</c>/<c>/TD</c>
    /// and <c>/Figure</c> with <c>/Alt</c> descriptions).
    /// </summary>
    internal sealed class PdfUaStructureCollector
    {
        internal sealed class StructRow
        {
            public List<StructCell> Cells { get; } = new();
        }

        internal sealed class StructCell
        {
            public string Role { get; set; } = "TD"; // TH or TD
            public int PageIndex { get; set; }
            public int Mcid { get; set; }
            public string? AltText { get; set; }
        }

        internal sealed class StructTable
        {
            public string SheetName { get; set; } = string.Empty;
            public List<StructRow> Rows { get; } = new();
        }

        internal sealed class StructFigure
        {
            public int PageIndex { get; set; }
            public int Mcid { get; set; }
            public string AltText { get; set; } = "Graphic";
        }

        public List<StructTable> Tables { get; } = new();
        public List<StructFigure> Figures { get; } = new();

        public StructTable BeginTable(string sheetName)
        {
            var t = new StructTable { SheetName = sheetName ?? string.Empty };
            Tables.Add(t);
            return t;
        }

        public StructRow BeginRow(StructTable table)
        {
            var r = new StructRow();
            table.Rows.Add(r);
            return r;
        }

        public void AddCell(StructRow row, bool isHeader, int pageIndex, int mcid)
        {
            row.Cells.Add(new StructCell
            {
                Role = isHeader ? "TH" : "TD",
                PageIndex = pageIndex,
                Mcid = mcid
            });
        }

        public void AddFigure(int pageIndex, int mcid, string altText)
        {
            Figures.Add(new StructFigure
            {
                PageIndex = pageIndex,
                Mcid = mcid,
                AltText = string.IsNullOrWhiteSpace(altText) ? "Embedded graphic" : altText.Trim()
            });
        }

        public bool HasContent => Tables.Count > 0 || Figures.Count > 0;
    }

    internal static class PdfUaTagWriter
    {
        /// <summary>
        /// Allocates object IDs for the entire <c>/StructTreeRoot</c> hierarchy and returns
        /// a plan that <see cref="PdfDocumentWriter"/> serializes directly into the PDF buffer.
        /// </summary>
        internal sealed class StructureLayout
        {
            public int StructTreeRootId { get; set; }
            public int DocumentElemId { get; set; }
            public List<(int TableId, List<(int RowId, List<(int CellId, PdfUaStructureCollector.StructCell Cell)> Cells)> Rows)> Tables { get; } = new();
            public List<(int FigureId, PdfUaStructureCollector.StructFigure Figure)> Figures { get; } = new();
        }

        public static StructureLayout AllocateIds(PdfUaStructureCollector collector, ref int nextObjId)
        {
            var layout = new StructureLayout
            {
                StructTreeRootId = nextObjId++,
                DocumentElemId = nextObjId++
            };

            foreach (var table in collector.Tables)
            {
                int tableId = nextObjId++;
                var rowEntries = new List<(int RowId, List<(int CellId, PdfUaStructureCollector.StructCell Cell)> Cells)>();
                foreach (var row in table.Rows)
                {
                    if (row.Cells.Count == 0) continue;
                    int rowId = nextObjId++;
                    var cellEntries = new List<(int CellId, PdfUaStructureCollector.StructCell Cell)>();
                    foreach (var cell in row.Cells)
                    {
                        cellEntries.Add((nextObjId++, cell));
                    }
                    rowEntries.Add((rowId, cellEntries));
                }
                layout.Tables.Add((tableId, rowEntries));
            }

            foreach (var fig in collector.Figures)
            {
                layout.Figures.Add((nextObjId++, fig));
            }

            return layout;
        }

        public static void WriteObjects(
            StructureLayout layout,
            IReadOnlyList<int> pageObjIds,
            Func<int, string, string> encodeMeta,
            Action<int, string> writeObj)
        {
            // 1. StructTreeRoot
            writeObj(
                layout.StructTreeRootId,
                $"<< /Type /StructTreeRoot /K [ {layout.DocumentElemId} 0 R ] /RoleMap << >> >>");

            // 2. Document element
            var docKids = new StringBuilder();
            foreach (var t in layout.Tables)
            {
                docKids.Append(t.TableId).Append(" 0 R ");
            }
            foreach (var f in layout.Figures)
            {
                docKids.Append(f.FigureId).Append(" 0 R ");
            }
            writeObj(
                layout.DocumentElemId,
                $"<< /Type /StructElem /S /Document /P {layout.StructTreeRootId} 0 R /K [ {docKids}] >>");

            // 3. Tables -> TR -> TH/TD
            foreach (var t in layout.Tables)
            {
                var trKids = new StringBuilder();
                foreach (var r in t.Rows)
                {
                    trKids.Append(r.RowId).Append(" 0 R ");
                }
                writeObj(
                    t.TableId,
                    $"<< /Type /StructElem /S /Table /P {layout.DocumentElemId} 0 R /K [ {trKids}] >>");

                foreach (var r in t.Rows)
                {
                    var cellKids = new StringBuilder();
                    foreach (var c in r.Cells)
                    {
                        cellKids.Append(c.CellId).Append(" 0 R ");
                    }
                    writeObj(
                        r.RowId,
                        $"<< /Type /StructElem /S /TR /P {t.TableId} 0 R /K [ {cellKids}] >>");

                    foreach (var c in r.Cells)
                    {
                        int pgId = c.Cell.PageIndex >= 0 && c.Cell.PageIndex < pageObjIds.Count
                            ? pageObjIds[c.Cell.PageIndex]
                            : pageObjIds[0];
                        writeObj(
                            c.CellId,
                            $"<< /Type /StructElem /S /{c.Cell.Role} /P {r.RowId} 0 R /Pg {pgId} 0 R /K {c.Cell.Mcid} >>");
                    }
                }
            }

            // 4. Figures with /Alt text
            foreach (var f in layout.Figures)
            {
                int pgId = f.Figure.PageIndex >= 0 && f.Figure.PageIndex < pageObjIds.Count
                    ? pageObjIds[f.Figure.PageIndex]
                    : pageObjIds[0];
                string altEncoded = encodeMeta(f.FigureId, f.Figure.AltText);
                writeObj(
                    f.FigureId,
                    $"<< /Type /StructElem /S /Figure /P {layout.DocumentElemId} 0 R /Pg {pgId} 0 R /K {f.Figure.Mcid} /Alt {altEncoded} >>");
            }
        }
    }
}
