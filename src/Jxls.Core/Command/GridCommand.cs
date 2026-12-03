using System;
using System.Collections;
using System.Collections.Generic;
using System.Linq;
using System.Text.RegularExpressions;
using Jxls.Area;
using Jxls.Common;

namespace Jxls.Command
{
    public class GridCommand : AbstractCommand
    {
        public const string CommandName = "grid";
        public const string HeaderVar = "header";
        public const string DataVar = "cell";

        public string? Headers { get; set; }
        public string? Data { get; set; }

        private string? _props;
        private string? _formatCells;
        private Dictionary<string, string> _cellStyleMap = new(StringComparer.Ordinal);
        private List<string> _rowObjectProps = new();
        private IArea? _headerArea;
        private IArea? _bodyArea;

        public GridCommand() { }

        public GridCommand(string headers, string data)
        {
            Headers = headers;
            Data = data;
        }

        public GridCommand(string headers, string data, string props, IArea headerArea, IArea bodyArea)
            : this(headers, data, headerArea, bodyArea)
        {
            Props = props;
        }

        public GridCommand(string headers, string data, IArea headerArea, IArea bodyArea)
        {
            Headers = headers;
            Data = data;
            _headerArea = headerArea;
            _bodyArea = bodyArea;
            AddArea(headerArea);
            AddArea(bodyArea);
        }

        public override string Name => CommandName;

        public string? Props
        {
            get => _props;
            set
            {
                _props = value;
                _rowObjectProps = value != null
                    ? Regex.Replace(value, @"\s+", string.Empty).Split(',').ToList()
                    : new List<string>();
            }
        }

        public string? FormatCells
        {
            get => _formatCells;
            set
            {
                _formatCells = value;
                _cellStyleMap = new Dictionary<string, string>(StringComparer.Ordinal);
                if (value == null) return;
                foreach (var cellStyleString in value.Split(','))
                {
                    var styleCell = cellStyleString.Split(':');
                    if (styleCell.Length >= 2)
                    {
                        _cellStyleMap[styleCell[0].Trim()] = styleCell[1].Trim();
                    }
                }
            }
        }

        public override ICommand AddArea(IArea area)
        {
            if (AreaList.Count >= 2)
            {
                throw new JxlsException("Cannot add any more areas to GridCommand. You can add only 1 area as a 'header' and 1 area as a 'body'.");
            }
            if (AreaList.Count == 0)
            {
                _headerArea = area;
            }
            else
            {
                _bodyArea = area;
            }
            return base.AddArea(area);
        }

        public override Size ApplyAt(CellRef cellRef, IContext context)
        {
            var headerAreaSize = ProcessHeaders(cellRef, context);
            var bodyCellRef = new CellRef(cellRef.SheetName, cellRef.Row + headerAreaSize.Height, cellRef.Col);
            var bodyAreaSize = ProcessBody(bodyCellRef, context);
            int gridHeight = headerAreaSize.Height + bodyAreaSize.Height;
            int gridWidth = Math.Max(headerAreaSize.Width, bodyAreaSize.Width);
            return new Size(gridWidth, gridHeight);
        }

        private Size ProcessHeaders(CellRef cellRef, IContext context)
        {
            if (_headerArea == null || Headers == null)
            {
                return Size.ZeroSize;
            }
            var headers = TransformToIterableObject(Headers, context);
            var currentCell = cellRef;
            int width = 0;
            int height = 0;
            using var runVar = new RunVar(HeaderVar, context);
            foreach (var header in headers)
            {
                runVar.Put(header);
                var size = _headerArea.ApplyAt(currentCell, context);
                currentCell = new CellRef(currentCell.SheetName, currentCell.Row, currentCell.Col + size.Width);
                width += size.Width;
                height = Math.Max(height, size.Height);
            }
            return new Size(width, height);
        }

        private Size ProcessBody(CellRef cellRef, IContext context)
        {
            if (_bodyArea == null || Data == null)
            {
                return Size.ZeroSize;
            }
            var dataCollection = TransformToIterableObject(Data, context);
            var gcc = new GridCommandContext { CurrentCell = cellRef };
            bool oldIgnoreSourceCellStyle = context.IsIgnoreSourceCellStyle;
            context.IsIgnoreSourceCellStyle = true;
            var oldCellStyleMap = context.CellStyleMap;
            context.CellStyleMap = _cellStyleMap;

            try
            {
                using var runVar = new RunVar(DataVar, context);
                foreach (var rowObject in dataCollection)
                {
                    IEnumerable cellCollection = rowObject is IEnumerable enumerable && rowObject is not string && rowObject is not IDictionary
                        ? enumerable
                        : ObjectsToIterable(rowObject);
                    ProcessCellCollection(cellCollection, runVar, cellRef, gcc, context);
                }
            }
            finally
            {
                context.IsIgnoreSourceCellStyle = oldIgnoreSourceCellStyle;
                context.CellStyleMap = oldCellStyleMap;
            }
            return new Size(gcc.TotalWidth, gcc.TotalHeight);
        }

        private IEnumerable<object?> ObjectsToIterable(object? rowObject)
        {
            if (_rowObjectProps.Count == 0)
            {
                throw new JxlsException("Got a non-collection object type for a Grid row but object properties list is empty");
            }
            var list = new List<object?>(_rowObjectProps.Count);
            foreach (var prop in _rowObjectProps)
            {
                try
                {
                    list.Add(ObjectPropertyAccess.GetObjectProperty(rowObject, prop));
                }
                catch (Exception e)
                {
                    throw new JxlsException($"Failed to evaluate property {prop} of row object of class {rowObject?.GetType().Name}", e);
                }
            }
            return list;
        }

        private void ProcessCellCollection(IEnumerable cellCollection, RunVar runVar, CellRef cellRef, GridCommandContext ctx, IContext context)
        {
            int width = 0;
            int height = 0;
            foreach (var value in cellCollection)
            {
                runVar.Put(value);
                var size = _bodyArea!.ApplyAt(ctx.CurrentCell, context);
                ctx.CurrentCell = new CellRef(ctx.CurrentCell.SheetName, ctx.CurrentCell.Row, ctx.CurrentCell.Col + size.Width);
                width += size.Width;
                height = Math.Max(height, size.Height);
            }
            ctx.TotalWidth = Math.Max(width, ctx.TotalWidth);
            ctx.TotalHeight += height;
            ctx.CurrentCell = new CellRef(cellRef.SheetName, ctx.CurrentCell.Row + height, cellRef.Col);
        }

        private sealed class GridCommandContext
        {
            public CellRef CurrentCell { get; set; } = null!;
            public int TotalWidth { get; set; }
            public int TotalHeight { get; set; }
        }
    }
}
