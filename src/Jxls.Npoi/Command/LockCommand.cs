using System;
using System.Collections.Generic;
using System.Runtime.CompilerServices;
using Jxls.Area;
using Jxls.Command;
using Jxls.Common;
using Jxls.Transform.Npoi;
using NPOI.SS.UserModel;

namespace Jxls.Command.Npoi
{
    /// <summary>
    /// Implements the <c>jx:lock</c> command to control cell-level <c>IsLocked</c> and <c>IsHidden</c>
    /// protection flags (typically combined with <c>.WithSheetProtection(...)</c> so specific input cells
    /// remain editable while the rest of the worksheet is locked).
    /// <para>
    /// Usage in Excel cell comment:<br/>
    /// <c>jx:lock(locked="false" lastCell="B2")</c><br/>
    /// <c>jx:lock(locked="${!item.isEditable}" hidden="true" lastCell="C2")</c>
    /// </para>
    /// </summary>
    public class LockCommand : AbstractCommand
    {
        public const string CommandName = "lock";

        // Cache cloned styles per workbook by (baseStyleIndex, locked, hidden) to prevent hitting Excel's 64k style limit.
        private static readonly ConditionalWeakTable<IWorkbook, Dictionary<(short BaseIdx, bool Locked, bool Hidden), ICellStyle>> StyleCache = new();

        private IArea? _area;

        /// <summary>
        /// Whether cells in this area are locked when sheet protection is enabled.
        /// Accepts <c>"true"</c>, <c>"false"</c>, or a <c>${...}</c> expression. Defaults to <c>"false"</c>.
        /// </summary>
        public string Locked { get; set; } = "false";

        /// <summary>
        /// Optional flag controlling whether formulas in this area are hidden when sheet protection is enabled.
        /// Accepts <c>"true"</c>, <c>"false"</c>, or a <c>${...}</c> expression. When omitted, preserves existing style.
        /// </summary>
        public string? Hidden { get; set; }

        public override string Name => CommandName;

        public override ICommand AddArea(IArea area)
        {
            if (AreaList.Count >= 1)
            {
                throw new ArgumentException("You can only add 1 area to 'lock' command!");
            }
            _area = area;
            return base.AddArea(area);
        }

        public override Size ApplyAt(CellRef cellRef, IContext context)
        {
            if (_area == null)
            {
                throw new ArgumentException("No area is defined for lock command");
            }

            Size resultSize = _area.ApplyAt(cellRef, context);

            if (_area.Transformer is not NpoiTransformer npoiTransformer || string.IsNullOrEmpty(cellRef.SheetName))
            {
                return resultSize;
            }

            var workbook = npoiTransformer.Workbook;
            var sheet = workbook.GetSheet(cellRef.SheetName);
            if (sheet == null)
            {
                return resultSize;
            }

            bool isLocked = EvaluateBool(Locked, context, defaultValue: false);
            bool? isHidden = string.IsNullOrWhiteSpace(Hidden)
                ? null
                : EvaluateBool(Hidden!, context, defaultValue: false);

            var cache = StyleCache.GetOrCreateValue(workbook);
            int width = Math.Max(1, resultSize.Width);
            int height = Math.Max(1, resultSize.Height);

            for (int r = cellRef.Row; r < cellRef.Row + height; r++)
            {
                var row = sheet.GetRow(r) ?? sheet.CreateRow(r);
                for (int c = cellRef.Col; c < cellRef.Col + width; c++)
                {
                    var cell = row.GetCell(c) ?? row.CreateCell(c);
                    var currentStyle = cell.CellStyle ?? workbook.GetCellStyleAt(0);
                    bool targetHidden = isHidden ?? currentStyle.IsHidden;

                    if (currentStyle.IsLocked == isLocked && currentStyle.IsHidden == targetHidden)
                    {
                        continue;
                    }

                    var key = (currentStyle.Index, isLocked, targetHidden);
                    ICellStyle styled;
                    lock (cache)
                    {
                        if (!cache.TryGetValue(key, out styled!))
                        {
                            styled = workbook.CreateCellStyle();
                            styled.CloneStyleFrom(currentStyle);
                            styled.IsLocked = isLocked;
                            styled.IsHidden = targetHidden;
                            cache[key] = styled;
                        }
                    }

                    cell.CellStyle = styled;
                }
            }

            return resultSize;
        }

        private static bool EvaluateBool(string raw, IContext context, bool defaultValue)
        {
            string trimmed = raw.Trim();
            if (bool.TryParse(trimmed, out bool literal))
            {
                return literal;
            }

            string expr = trimmed;
            if (expr.StartsWith("${", StringComparison.Ordinal) && expr.EndsWith("}", StringComparison.Ordinal))
            {
                expr = expr.Substring(2, expr.Length - 3).Trim();
            }

            try
            {
                object? val = context.Evaluate(expr);
                if (val is bool b) return b;
                if (val != null && bool.TryParse(val.ToString(), out bool parsed)) return parsed;
            }
            catch
            {
                // Fall back to default
            }

            return defaultValue;
        }
    }
}
