using System;
using System.Collections;
using System.Collections.Generic;
using Jxls.Area;
using Jxls.Common;
using Jxls.Logging;
using Jxls.Transform;

namespace Jxls.Command
{
    public abstract class AbstractCommand : ICommand
    {
        public const string InnerShiftMode = "inner";
        public const string AdjacentShiftMode = "adjacent";

        public List<IArea> AreaList { get; } = new();
        private string? _shiftMode;

        public bool? LockRange { get; set; } = true;

        public abstract string Name { get; }

        public virtual ICommand AddArea(IArea area)
        {
            AreaList.Add(area);
            area.ParentCommand = this;
            return this;
        }

        public virtual void Reset()
        {
            foreach (var area in AreaList)
            {
                area.Reset();
            }
        }

        public virtual string? ShiftMode
        {
            get => _shiftMode;
            set
            {
                if (string.Equals(InnerShiftMode, value, StringComparison.Ordinal) ||
                    string.Equals(AdjacentShiftMode, value, StringComparison.Ordinal))
                {
                    _shiftMode = value;
                }
                else
                {
                    throw new ArgumentException($"Use \"{InnerShiftMode}\" or \"{AdjacentShiftMode}\" for ShiftMode.");
                }
            }
        }

        public virtual void SetShiftMode(string mode) => ShiftMode = mode;

        public virtual void SetLockRange(string? isLock)
        {
            if (!string.IsNullOrEmpty(isLock))
            {
                LockRange = bool.Parse(isLock);
            }
        }

        protected ITransformer? GetTransformer()
            => AreaList.Count == 0 ? null : AreaList[0].Transformer;

        protected IJxlsLogger GetLogger()
        {
            var transformer = GetTransformer();
            if (transformer == null)
            {
                throw new JxlsException("Command has no transformer and can not write to log");
            }
            return transformer.Logger;
        }

        public abstract Size ApplyAt(CellRef cellRef, IContext context);

        protected IEnumerable<object?> TransformToIterableObject(string collectionName, IContext context)
        {
            object? collectionObject = context.Evaluate(collectionName);
            if (collectionObject == null)
            {
                return Array.Empty<object?>();
            }
            if (collectionObject is string)
            {
                throw new JxlsException($"{collectionName} expression is a string, not an IEnumerable or an array");
            }
            if (collectionObject is IEnumerable enumerable)
            {
                var list = new List<object?>();
                foreach (var item in enumerable)
                {
                    list.Add(item);
                }
                return list;
            }
            throw new JxlsException($"{collectionName} expression is not an IEnumerable or an array");
        }
    }
}
