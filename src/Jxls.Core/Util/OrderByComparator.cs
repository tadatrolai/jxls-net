using System;
using System.Collections.Generic;
using System.Text.RegularExpressions;
using Jxls.Builder.Xls;
using Jxls.Common;

namespace Jxls.Util
{
    public class OrderByComparator<T> : IComparer<T>
    {
        public const string Asc = "ASC";
        public const string AscIgnoreCase = "ASC_IGNORECASE";
        public const string Desc = "DESC";
        public const string DescIgnoreCase = "DESC_IGNORECASE";

        private const int OrderAsc = 1;
        private const int OrderDesc = -1;

        private readonly List<string> _properties = new();
        private readonly List<int> _orderings = new();
        private readonly List<bool> _ignoreCase = new();

        public OrderByComparator(IReadOnlyList<string> expressions)
        {
            if (expressions == null || expressions.Count == 0)
            {
                throw new JxlsException("No order by expressions found.");
            }

            foreach (var expr in expressions)
            {
                var parts = Regex.Split(expr.Trim(), @"\s+");
                if (parts.Length == 0 || parts.Length >= 5)
                {
                    throw new JxlsCommentException($"Expected \"property\" [{Asc}|{Desc}|{AscIgnoreCase}|{DescIgnoreCase}] : {expr}");
                }

                string property = parts[0];
                int ordering = OrderAsc;
                bool ignoreCase = false;

                if (parts.Length == 2 || parts.Length == 4)
                {
                    if (string.Equals(Asc, parts[1], StringComparison.OrdinalIgnoreCase))
                    {
                        ordering = OrderAsc;
                    }
                    else if (string.Equals(AscIgnoreCase, parts[1], StringComparison.OrdinalIgnoreCase))
                    {
                        ordering = OrderAsc;
                        ignoreCase = true;
                    }
                    else if (string.Equals(Desc, parts[1], StringComparison.OrdinalIgnoreCase))
                    {
                        ordering = OrderDesc;
                    }
                    else if (string.Equals(DescIgnoreCase, parts[1], StringComparison.OrdinalIgnoreCase))
                    {
                        ordering = OrderDesc;
                        ignoreCase = true;
                    }
                    else
                    {
                        throw new JxlsCommentException($"Expected \"{Asc}\", \"{Desc}\", \"{AscIgnoreCase}\" or \"{DescIgnoreCase}\": {expr}");
                    }
                }

                _properties.Add(property);
                _orderings.Add(ordering);
                _ignoreCase.Add(ignoreCase);
            }
        }

        public int Compare(T? o1, T? o2)
        {
            for (int i = 0; i < _properties.Count; i++)
            {
                string property = _properties[i];
                int ordering = _orderings[i];
                bool ignoreCase = _ignoreCase[i];

                object? raw1;
                object? raw2;
                try
                {
                    raw1 = o1 == null ? null : ObjectPropertyAccess.GetObjectProperty(o1, property);
                    raw2 = o2 == null ? null : ObjectPropertyAccess.GetObjectProperty(o2, property);
                }
                catch (Exception e)
                {
                    throw new JxlsException($"Error accessing property \"{property}\".", e);
                }

                if (raw1 != null && raw2 != null)
                {
                    int comp;
                    if (ignoreCase)
                    {
                        if (raw1 is string s1 && raw2 is string s2)
                        {
                            comp = string.Compare(s1, s2, StringComparison.OrdinalIgnoreCase) * ordering;
                        }
                        else
                        {
                            throw new JxlsException($"Property \"{property}\" must be a String if you use {AscIgnoreCase} or {DescIgnoreCase}.");
                        }
                    }
                    else if (raw1 is IComparable c1)
                    {
                        comp = c1.CompareTo(raw2) * ordering;
                    }
                    else
                    {
                        throw new JxlsException($"Property \"{property}\" must implement IComparable.");
                    }

                    if (comp != 0)
                    {
                        return comp;
                    }
                }
                else if (raw1 == null && raw2 != null)
                {
                    return 1 * ordering;
                }
                else if (raw1 != null && raw2 == null)
                {
                    return -1 * ordering;
                }
            }
            return 0;
        }
    }
}
