using System;
using System.Collections.Generic;
using System.IO;
using System.Text;
using NPOI.SS.UserModel;
using NPOI.SS.Util;
using NPOI.XSSF.UserModel;

namespace Jxls.Npoi.Template
{
    /// <summary>
    /// Code-First Fluent Builder that generates valid JXLS <c>.xlsx</c> templates 100% in C#
    /// without needing Microsoft Excel installed.
    /// </summary>
    public sealed class JxlsTemplateBuilder
    {
        private readonly XSSFWorkbook _workbook = new();
        private readonly List<JxlsSheetTemplateBuilder> _sheets = new();

        private JxlsTemplateBuilder() { }

        public static JxlsTemplateBuilder Create() => new();

        public JxlsTemplateBuilder Sheet(string sheetName, Action<JxlsSheetTemplateBuilder> configure)
        {
            if (string.IsNullOrWhiteSpace(sheetName))
                throw new ArgumentException("Sheet name must not be empty.", nameof(sheetName));
            if (configure == null)
                throw new ArgumentNullException(nameof(configure));

            var sheet = _workbook.CreateSheet(sheetName);
            var sheetBuilder = new JxlsSheetTemplateBuilder(_workbook, sheet);
            configure(sheetBuilder);
            sheetBuilder.FinalizeArea();
            _sheets.Add(sheetBuilder);
            return this;
        }

        public byte[] BuildToBytes()
        {
            using var ms = new MemoryStream();
            BuildToStream(ms);
            return ms.ToArray();
        }

        public void BuildToStream(Stream outputStream)
        {
            if (outputStream == null) throw new ArgumentNullException(nameof(outputStream));
            if (_sheets.Count == 0)
            {
                throw new InvalidOperationException("Template must contain at least one sheet. Call .Sheet(...) before building.");
            }
            _workbook.Write(outputStream, leaveOpen: true);
        }

        public void BuildToFile(string path)
        {
            if (string.IsNullOrWhiteSpace(path)) throw new ArgumentException("Output path required.", nameof(path));
            using var fs = File.Create(path);
            BuildToStream(fs);
        }
    }

    public sealed class JxlsEachRowBuilder
    {
        internal sealed class ColumnSpec
        {
            public string Expression { get; }
            public string? NumberFormat { get; }
            public HorizontalAlignment Alignment { get; }

            public ColumnSpec(string expression, string? numberFormat, HorizontalAlignment alignment)
            {
                Expression = expression;
                NumberFormat = numberFormat;
                Alignment = alignment;
            }
        }

        internal List<ColumnSpec> Columns { get; } = new();

        /// <summary>
        /// Adds a data column cell (e.g. <c>"${item.Name}"</c> or a formula <c>"=B3*C3"</c>).
        /// </summary>
        public JxlsEachRowBuilder Column(
            string expressionOrFormula,
            string? numberFormat = null,
            HorizontalAlignment alignment = HorizontalAlignment.General)
        {
            Columns.Add(new ColumnSpec(expressionOrFormula ?? string.Empty, numberFormat, alignment));
            return this;
        }
    }

    public sealed class JxlsSheetTemplateBuilder
    {
        private readonly XSSFWorkbook _workbook;
        private readonly ISheet _sheet;
        private readonly ICreationHelper _helper;
        private readonly IDrawing<IShape> _drawing;
        private readonly IDataFormat _dataFormat;
        private int _currentRow;
        private int _maxColIndex;
        private bool _hasExplicitArea;

        private readonly ICellStyle _titleStyle;
        private readonly ICellStyle _headerStyle;
        private readonly ICellStyle _totalStyle;

        internal JxlsSheetTemplateBuilder(XSSFWorkbook workbook, ISheet sheet)
        {
            _workbook = workbook;
            _sheet = sheet;
            _helper = workbook.GetCreationHelper();
            _drawing = sheet.CreateDrawingPatriarch();
            _dataFormat = workbook.CreateDataFormat();

            _titleStyle = workbook.CreateCellStyle();
            var titleFont = workbook.CreateFont();
            titleFont.IsBold = true;
            titleFont.FontHeightInPoints = 14;
            _titleStyle.SetFont(titleFont);

            _headerStyle = workbook.CreateCellStyle();
            var headerFont = workbook.CreateFont();
            headerFont.IsBold = true;
            headerFont.Color = IndexedColors.White.Index;
            _headerStyle.SetFont(headerFont);
            _headerStyle.FillForegroundColor = IndexedColors.DarkBlue.Index;
            _headerStyle.FillPattern = FillPattern.SolidForeground;
            _headerStyle.BorderBottom = BorderStyle.Thin;
            _headerStyle.BorderTop = BorderStyle.Thin;
            _headerStyle.BorderLeft = BorderStyle.Thin;
            _headerStyle.BorderRight = BorderStyle.Thin;

            _totalStyle = workbook.CreateCellStyle();
            var totalFont = workbook.CreateFont();
            totalFont.IsBold = true;
            _totalStyle.SetFont(totalFont);
            _totalStyle.BorderTop = BorderStyle.Thin;
            _totalStyle.BorderBottom = BorderStyle.Double;
        }

        public JxlsSheetTemplateBuilder Title(string text, int mergeColumns = 1)
        {
            var row = GetOrCreateRow(_currentRow);
            var cell = row.CreateCell(0);
            cell.SetCellValue(text ?? string.Empty);
            cell.CellStyle = _titleStyle;

            if (mergeColumns > 1)
            {
                _sheet.AddMergedRegion(new CellRangeAddress(_currentRow, _currentRow, 0, mergeColumns - 1));
                TrackCol(mergeColumns - 1);
            }
            else
            {
                TrackCol(0);
            }

            _currentRow++;
            return this;
        }

        public JxlsSheetTemplateBuilder BlankRow()
        {
            _currentRow++;
            return this;
        }

        public JxlsSheetTemplateBuilder Row(params string[] values)
        {
            var row = GetOrCreateRow(_currentRow);
            for (int c = 0; c < values.Length; c++)
            {
                WriteCellValue(row.CreateCell(c), values[c]);
                TrackCol(c);
            }
            _currentRow++;
            return this;
        }

        public JxlsSheetTemplateBuilder HeaderRow(params string[] headers)
        {
            var row = GetOrCreateRow(_currentRow);
            for (int c = 0; c < headers.Length; c++)
            {
                var cell = row.CreateCell(c);
                cell.SetCellValue(headers[c] ?? string.Empty);
                cell.CellStyle = _headerStyle;
                TrackCol(c);
            }
            _currentRow++;
            return this;
        }

        public JxlsSheetTemplateBuilder Each(
            string items,
            string varName,
            Action<JxlsEachRowBuilder> configureColumns,
            string? select = null,
            string? orderBy = null,
            string? groupBy = null)
        {
            if (string.IsNullOrWhiteSpace(items)) throw new ArgumentException("items required.", nameof(items));
            if (string.IsNullOrWhiteSpace(varName)) throw new ArgumentException("varName required.", nameof(varName));
            if (configureColumns == null) throw new ArgumentNullException(nameof(configureColumns));

            var eachBuilder = new JxlsEachRowBuilder();
            configureColumns(eachBuilder);
            if (eachBuilder.Columns.Count == 0)
            {
                throw new InvalidOperationException("jx:each requires at least one column.");
            }

            int rowIdx = _currentRow;
            var row = GetOrCreateRow(rowIdx);
            for (int c = 0; c < eachBuilder.Columns.Count; c++)
            {
                var spec = eachBuilder.Columns[c];
                var cell = row.CreateCell(c);
                WriteCellValue(cell, spec.Expression);

                var style = _workbook.CreateCellStyle();
                style.BorderBottom = BorderStyle.Thin;
                style.BorderTop = BorderStyle.Thin;
                style.BorderLeft = BorderStyle.Thin;
                style.BorderRight = BorderStyle.Thin;
                if (spec.Alignment != HorizontalAlignment.General)
                {
                    style.Alignment = spec.Alignment;
                }
                if (!string.IsNullOrWhiteSpace(spec.NumberFormat))
                {
                    style.DataFormat = _dataFormat.GetFormat(spec.NumberFormat);
                }
                cell.CellStyle = style;
                TrackCol(c);
            }

            string lastCell = new CellReference(rowIdx, eachBuilder.Columns.Count - 1).FormatAsString();
            var sb = new StringBuilder();
            sb.Append($"jx:each(items=\"{items}\" var=\"{varName}\" lastCell=\"{lastCell}\"");
            if (!string.IsNullOrWhiteSpace(select)) sb.Append($" select=\"{select}\"");
            if (!string.IsNullOrWhiteSpace(orderBy)) sb.Append($" orderBy=\"{orderBy}\"");
            if (!string.IsNullOrWhiteSpace(groupBy)) sb.Append($" groupBy=\"{groupBy}\"");
            sb.Append(')');

            AppendComment(rowIdx, 0, sb.ToString());
            _currentRow++;
            return this;
        }

        public JxlsSheetTemplateBuilder TotalRow(params string[] valuesOrFormulas)
        {
            var row = GetOrCreateRow(_currentRow);
            for (int c = 0; c < valuesOrFormulas.Length; c++)
            {
                var cell = row.CreateCell(c);
                WriteCellValue(cell, valuesOrFormulas[c]);
                cell.CellStyle = _totalStyle;
                TrackCol(c);
            }
            _currentRow++;
            return this;
        }

        public JxlsSheetTemplateBuilder ColumnWidths(params double[] widthsInChars)
        {
            for (int c = 0; c < widthsInChars.Length; c++)
            {
                int width = (int)Math.Min(255 * 256, Math.Max(0, widthsInChars[c] * 256));
                _sheet.SetColumnWidth(c, width);
            }
            return this;
        }

        public JxlsSheetTemplateBuilder Command(string cellRef, string jxCommandText)
        {
            if (string.IsNullOrWhiteSpace(cellRef)) throw new ArgumentException("cellRef required.", nameof(cellRef));
            if (string.IsNullOrWhiteSpace(jxCommandText)) throw new ArgumentException("jxCommandText required.", nameof(jxCommandText));

            var cr = new CellReference(cellRef);
            if (jxCommandText.IndexOf("jx:area(", StringComparison.OrdinalIgnoreCase) >= 0)
            {
                _hasExplicitArea = true;
            }
            AppendComment(cr.Row, cr.Col, jxCommandText);
            return this;
        }

        internal void FinalizeArea()
        {
            if (_hasExplicitArea) return;
            int lastRow = Math.Max(0, _currentRow - 1);
            int lastCol = Math.Max(0, _maxColIndex);
            string lastCell = new CellReference(lastRow, lastCol).FormatAsString();
            PrependComment(0, 0, $"jx:area(lastCell=\"{lastCell}\")");
        }

        private IRow GetOrCreateRow(int rowIdx)
            => _sheet.GetRow(rowIdx) ?? _sheet.CreateRow(rowIdx);

        private void TrackCol(int colIdx)
        {
            if (colIdx > _maxColIndex) _maxColIndex = colIdx;
        }

        private static void WriteCellValue(ICell cell, string? raw)
        {
            string val = raw ?? string.Empty;
            if (val.StartsWith("=", StringComparison.Ordinal) && val.Length > 1)
            {
                cell.SetCellFormula(val.Substring(1));
            }
            else
            {
                cell.SetCellValue(val);
            }
        }

        private void AppendComment(int rowIdx, int colIdx, string text)
        {
            var row = GetOrCreateRow(rowIdx);
            var cell = row.GetCell(colIdx) ?? row.CreateCell(colIdx);
            if (cell.CellComment != null)
            {
                string existing = cell.CellComment.String?.String ?? string.Empty;
                cell.CellComment.String = _helper.CreateRichTextString(
                    string.IsNullOrEmpty(existing) ? text : existing + "\n" + text);
                return;
            }

            CreateComment(cell, rowIdx, colIdx, text);
        }

        private void PrependComment(int rowIdx, int colIdx, string text)
        {
            var row = GetOrCreateRow(rowIdx);
            var cell = row.GetCell(colIdx) ?? row.CreateCell(colIdx);
            if (cell.CellComment != null)
            {
                string existing = cell.CellComment.String?.String ?? string.Empty;
                cell.CellComment.String = _helper.CreateRichTextString(
                    string.IsNullOrEmpty(existing) ? text : text + "\n" + existing);
                return;
            }

            CreateComment(cell, rowIdx, colIdx, text);
        }

        private void CreateComment(ICell cell, int rowIdx, int colIdx, string text)
        {
            var anchor = _helper.CreateClientAnchor();
            anchor.Col1 = colIdx;
            anchor.Col2 = colIdx + 3;
            anchor.Row1 = rowIdx;
            anchor.Row2 = rowIdx + 3;
            var comment = _drawing.CreateCellComment(anchor);
            comment.String = _helper.CreateRichTextString(text);
            cell.CellComment = comment;
        }
    }
}
