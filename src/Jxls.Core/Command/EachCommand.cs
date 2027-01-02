using System;
using System.Collections;
using System.Collections.Generic;
using System.Linq;
using Jxls.Area;
using Jxls.Common;
using Jxls.Expression;
using Jxls.Logging;
using Jxls.Util;

namespace Jxls.Command
{
    public class EachCommand : AbstractCommand
    {
        public const string CommandName = "each";
        internal const string GroupDataKey = "_group";

        public enum Direction
        {
            RIGHT,
            DOWN
        }

        public string? Items { get; set; }
        public string? Var { get; set; }
        public string? VarIndex { get; set; }
        public Direction EachDirection { get; set; } = Direction.DOWN;
        public string? Select { get; set; }
        public string? GroupBy { get; set; }
        public string? GroupOrder { get; set; }
        public string? OrderBy { get; set; }
        public string? Multisheet { get; set; }
        public ICellRefGenerator? CellRefGenerator { get; set; }
        public bool OldSelectBehavior { get; set; }
        public bool GroupOutline { get; set; }
        public bool CollapseOutline { get; set; }

        private IArea? _area;

        public EachCommand() { }

        public EachCommand(string? var, string? items, Direction direction)
        {
            Var = var;
            Items = items;
            EachDirection = direction;
        }

        public EachCommand(string? items, IArea area) : this(null, items, area) { }

        public EachCommand(string? var, string? items, IArea area)
            : this(var, items, area, Direction.DOWN) { }

        public EachCommand(string? var, string? items, IArea? area, Direction direction)
            : this(var, items, direction)
        {
            if (area != null)
            {
                _area = area;
                AddArea(area);
            }
        }

        public EachCommand(string? var, string? items, IArea? area, ICellRefGenerator cellRefGenerator)
            : this(var, items, area, Direction.DOWN)
        {
            CellRefGenerator = cellRefGenerator;
        }

        public override string Name => CommandName;

        public void SetDirection(string direction)
        {
            if (Enum.TryParse<Direction>(direction, ignoreCase: true, out var parsed))
            {
                EachDirection = parsed;
            }
            else
            {
                throw new ArgumentException($"Invalid direction '{direction}'. Expected 'DOWN' or 'RIGHT'.");
            }
        }

        public void SetDirection(Direction direction) => EachDirection = direction;

        public void SetOldSelectBehavior(string oldSelectBehavior)
            => OldSelectBehavior = string.Equals("true", oldSelectBehavior, StringComparison.OrdinalIgnoreCase);

        public void SetGroupOutline(string groupOutline)
            => GroupOutline = string.Equals("true", groupOutline, StringComparison.OrdinalIgnoreCase);

        public void SetCollapseOutline(string collapseOutline)
            => CollapseOutline = string.Equals("true", collapseOutline, StringComparison.OrdinalIgnoreCase);

        public override ICommand AddArea(IArea area)
        {
            if (area == null)
            {
                return this;
            }
            if (AreaList.Count >= 1)
            {
                throw new JxlsException("You can add only a single area to 'each' command");
            }
            _area = area;
            return base.AddArea(area);
        }

        public override Size ApplyAt(CellRef cellRef, IContext context)
        {
            IEnumerable<object?> itemsCollection;
            try
            {
                itemsCollection = TransformToIterableObject(Items ?? string.Empty, context);
                itemsCollection = OrderCollection(itemsCollection);
            }
            catch (Exception e)
            {
                GetLogger().HandleEvaluationException(e, cellRef.ToString(), Items ?? string.Empty);
                itemsCollection = Array.Empty<object?>();
            }

            Size size;
            if (string.IsNullOrEmpty(GroupBy))
            {
                size = ProcessCollection(context, itemsCollection, cellRef, Var, Select, outlinePerIteration: false);
            }
            else
            {
                string? selectExpression = Select;
                if (!string.IsNullOrEmpty(selectExpression) && !OldSelectBehavior)
                {
                    itemsCollection = Filter(context, itemsCollection, selectExpression!);
                    selectExpression = null;
                }
                var groupedData = GroupIterable(itemsCollection, GroupBy!, GroupOrder, Var, GetLogger());
                string groupVar = Var ?? GroupDataKey;
                size = ProcessCollection(context, groupedData, cellRef, groupVar, selectExpression, outlinePerIteration: GroupOutline);
            }

            var transformer = GetTransformer();
            if (transformer != null)
            {
                if (EachDirection == Direction.DOWN)
                {
                    if (GroupOutline && string.IsNullOrEmpty(GroupBy) && size.Height > 0 && cellRef.SheetName != null)
                    {
                        transformer.GroupRows(cellRef.SheetName, cellRef.Row, cellRef.Row + size.Height - 1, CollapseOutline);
                    }
                    transformer.AdjustTableSize(cellRef, size);
                }
                if (_area != null)
                {
                    transformer.DataValidation(_area, size, EachDirection);
                }
            }
            return size;
        }

        private IEnumerable<object?> OrderCollection(IEnumerable<object?> itemsCollection)
        {
            if (!string.IsNullOrWhiteSpace(OrderBy))
            {
                var list = itemsCollection as List<object?> ?? itemsCollection.ToList();
                var orderByProps = OrderBy!.Split(',')
                    .Select(f => RemoveVarPrefix(f, Var))
                    .ToList();
                list.Sort(new OrderByComparator<object?>(orderByProps));
                return list;
            }
            return itemsCollection;
        }

        private IEnumerable<object?> Filter(IContext context, IEnumerable<object?> itemsCollection, string selectExpression)
        {
            var filteredList = new List<object?>();
            var selectEvaluator = context.GetExpressionEvaluator(selectExpression);
            int currentIndex = 0;
            using var runVar = new RunVar(Var ?? "_item", VarIndex, context);
            foreach (var obj in itemsCollection)
            {
                runVar.Put(obj, currentIndex);
                if (selectEvaluator.IsConditionTrue(context))
                {
                    filteredList.Add(obj);
                }
                currentIndex++;
            }
            return filteredList;
        }

        private Size ProcessCollection(
            IContext context,
            IEnumerable itemsCollection,
            CellRef cellRef,
            string? varName,
            string? selectExpression,
            bool outlinePerIteration)
        {
            if (_area == null)
            {
                return Size.ZeroSize;
            }

            int index = 0;
            int newWidth = 0;
            int newHeight = 0;

            var cellRefGenerator = CellRefGenerator;
            if (cellRefGenerator == null && Multisheet != null)
            {
                var sheetNameList = ExtractSheetNameList(context);
                cellRefGenerator = sheetNameList == null
                    ? new DynamicSheetNameGenerator(Multisheet, cellRef)
                    : new SheetNameGenerator(sheetNameList, cellRef);
            }

            IExpressionEvaluator? selectEvaluator = selectExpression != null
                ? context.getExpressionEvaluatorOrDefault(selectExpression)
                : null;

            var currentCell = cellRef;
            int currentIndex = 0;
            using var runVar = new RunVar(varName ?? "_item", VarIndex, context);
            foreach (var obj in itemsCollection)
            {
                runVar.Put(obj, currentIndex);
                if (selectEvaluator != null && !selectEvaluator.IsConditionTrue(context))
                {
                    continue;
                }
                if (cellRefGenerator != null)
                {
                    currentCell = cellRefGenerator.GenerateCellRef(index++, context, GetLogger());
                }
                if (currentCell == null)
                {
                    break;
                }
                int iterationStartRow = currentCell.Row;
                string? iterationSheetName = currentCell.SheetName;
                Size size = _area.ApplyAt(currentCell, context);
                if (cellRefGenerator != null)
                {
                    newWidth = Math.Max(newWidth, size.Width);
                    newHeight = Math.Max(newHeight, size.Height);
                }
                else if (EachDirection == Direction.DOWN)
                {
                    if (outlinePerIteration && size.Height > 1 && iterationSheetName != null)
                    {
                        GetTransformer()?.GroupRows(iterationSheetName, iterationStartRow + 1, iterationStartRow + size.Height - 1, CollapseOutline);
                    }
                    currentCell = new CellRef(currentCell.SheetName, currentCell.Row + size.Height, currentCell.Col);
                    newWidth = Math.Max(newWidth, size.Width);
                    newHeight += size.Height;
                }
                else
                {
                    currentCell = new CellRef(currentCell.SheetName, currentCell.Row, currentCell.Col + size.Width);
                    newWidth += size.Width;
                    newHeight = Math.Max(newHeight, size.Height);
                }
                currentIndex++;
            }
            return new Size(newWidth, newHeight);
        }

        private IList<string>? ExtractSheetNameList(IContext context)
        {
            if (Multisheet == null) return null;
            object? sheetNames = context.GetVar(Multisheet);
            if (sheetNames == null) return null;
            if (sheetNames is IList<string> list) return list;
            if (sheetNames is IEnumerable<string> enumerable) return enumerable.ToList();
            throw new JxlsException($"The sheet names var '{Multisheet}' must be of type IList<string>.");
        }

        private static string RemoveVarPrefix(string variable, string? varName)
        {
            variable = variable.Trim();
            int o = variable.IndexOf('.');
            if (o >= 0)
            {
                string pre = variable.Substring(0, o).Trim();
                if (string.Equals(pre, varName, StringComparison.Ordinal))
                {
                    return variable.Substring(o + 1).Trim();
                }
            }
            return variable;
        }

        internal static ICollection<GroupData> GroupIterable(
            IEnumerable<object?>? iterable,
            string groupProperty,
            string? groupOrder,
            string? varName,
            IJxlsLogger logger)
        {
            var result = new List<GroupData>();
            if (iterable == null)
            {
                return result;
            }

            var itemList = iterable as IList<object?> ?? iterable.ToList();
            bool ignoreCase = groupOrder != null && groupOrder.EndsWith("_ignorecase", StringComparison.OrdinalIgnoreCase);

            var uniqueKeys = new List<object>();
            var seen = new HashSet<object>(ignoreCase ? new IgnoreCaseObjectEqualityComparer() : EqualityComparer<object>.Default);

            foreach (var bean in itemList)
            {
                object groupKey = GetGroupKey(bean, groupProperty, varName, logger);
                if (ignoreCase && groupKey is string s)
                {
                    groupKey = s.ToLowerInvariant();
                }
                if (seen.Add(groupKey))
                {
                    uniqueKeys.Add(groupKey);
                }
            }

            if (groupOrder != null)
            {
                bool desc = string.Equals("desc", groupOrder, StringComparison.OrdinalIgnoreCase)
                            || string.Equals("desc_ignoreCase", groupOrder, StringComparison.OrdinalIgnoreCase);
                uniqueKeys.Sort((a, b) =>
                {
                    int cmp = Comparer<object>.Default.Compare(a, b);
                    return desc ? -cmp : cmp;
                });
            }

            foreach (var groupValue in uniqueKeys)
            {
                var groupItems = new List<object?>();
                foreach (var bean in itemList)
                {
                    object groupKey = GetGroupKey(bean, groupProperty, varName, logger);
                    bool eq = ignoreCase && groupValue is string a && groupKey is string b
                        ? string.Equals(a, b, StringComparison.OrdinalIgnoreCase)
                        : Equals(groupValue, groupKey);
                    if (eq)
                    {
                        groupItems.Add(bean);
                    }
                }
                if (groupItems.Count > 0)
                {
                    result.Add(new GroupData(groupItems[0], groupItems));
                }
            }
            return result;
        }

        private static object GetGroupKey(object? bean, string propertyName, string? varName, IJxlsLogger logger)
        {
            object? ret = ObjectPropertyAccess.GetObjectProperty(bean, RemoveVarPrefix(propertyName, varName), logger);
            return ret ?? "null";
        }

        private sealed class IgnoreCaseObjectEqualityComparer : IEqualityComparer<object>
        {
            public new bool Equals(object? x, object? y)
            {
                if (x is string sx && y is string sy)
                {
                    return string.Equals(sx, sy, StringComparison.OrdinalIgnoreCase);
                }
                return object.Equals(x, y);
            }

            public int GetHashCode(object obj)
                => obj is string s ? StringComparer.OrdinalIgnoreCase.GetHashCode(s) : obj.GetHashCode();
        }
    }

    internal static class ContextExtensions
    {
        public static IExpressionEvaluator getExpressionEvaluatorOrDefault(this IContext context, string expr)
            => context.GetExpressionEvaluator(expr);
    }
}
