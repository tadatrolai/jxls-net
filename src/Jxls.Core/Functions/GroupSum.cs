using System;
using System.Collections;
using System.Collections.Generic;
using Jxls.Command;
using Jxls.Common;

namespace Jxls.Functions
{
    /// <summary>
    /// Group sum function for calculating a sum over a collection of items or dictionaries.
    /// Example: ${G.sum("salary", employees.items)}
    /// </summary>
    public class GroupSum<T> : INeedsPublicContext
    {
        private IPublicContext? _context;
        private readonly ISummarizerBuilder<T> _sumBuilder;

        public string ObjectVarName { get; set; } = "i";

        public GroupSum(ISummarizerBuilder<T> sumBuilder)
        {
            _sumBuilder = sumBuilder ?? throw new ArgumentNullException(nameof(sumBuilder));
        }

        public void SetPublicContext(IPublicContext publicContext)
        {
            _context = publicContext;
        }

        public T Sum(string fieldName, string expression) => Sum(fieldName, GetItems(expression));

        public T Sum(string fieldName, IEnumerable collection)
        {
            var sum = _sumBuilder.Build();
            foreach (var item in collection)
            {
                sum.Add(GetValue(item, fieldName));
            }
            return sum.GetSum();
        }

        public T Sum(string fieldName, string expression, string filter) => Sum(fieldName, GetItems(expression), filter);

        public T Sum(string fieldName, IEnumerable collection, string filter)
        {
            if (_context == null)
            {
                throw new JxlsException("PublicContext has not been set on GroupSum.");
            }
            var sum = _sumBuilder.Build();
            using var runVar = new RunVar(ObjectVarName, _context);
            foreach (var obj in collection)
            {
                runVar.Put(obj);
                if (_context.IsConditionTrue(filter))
                {
                    sum.Add(GetValue(obj, fieldName));
                }
            }
            return sum.GetSum();
        }

        private static object? GetValue(object? item, string fieldName)
        {
            if (item == null)
            {
                return null;
            }
            if (item is IDictionary dict)
            {
                if (!dict.Contains(fieldName))
                {
                    throw new JxlsException($"Attribute {fieldName} does not exist in collection element!");
                }
                return dict[fieldName];
            }
            return ObjectPropertyAccess.GetObjectProperty(item, fieldName);
        }

        private IEnumerable GetItems(string expression)
        {
            if (_context == null)
            {
                throw new JxlsException("PublicContext has not been set on GroupSum.");
            }
            var result = _context.Evaluate(expression);
            if (result == null)
            {
                throw new NullReferenceException($"\"{expression}\" is null!");
            }
            if (result is not IEnumerable enumerable)
            {
                throw new InvalidCastException($"{expression} is not an IEnumerable!");
            }
            return enumerable;
        }
    }
}
