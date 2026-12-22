using System;
using System.Collections;
using System.Collections.Concurrent;
using System.Collections.Generic;
using System.Dynamic;
using System.Text;
using DynamicExpresso;
using Jxls.Common;

namespace Jxls.Expression
{
    /// <summary>
    /// Thread-safe, sandboxed expression evaluator powered by DynamicExpresso.Core.
    /// Supports POCOs, IDictionary, ExpandoObject, case-insensitive property/key lookup,
    /// nested properties, and context-registered functions.
    /// </summary>
    public class DynamicExpressoEvaluator : IExpressionEvaluator
    {
        private static readonly string[] BlockedTokens =
        {
            "System.Diagnostics",
            "System.IO",
            "System.Reflection",
            "System.Environment",
            "System.AppDomain",
            "System.Runtime",
            "System.Net",
            "System.Activator",
            "GetType(",
            ".GetType",
            "Assembly",
            "typeof("
        };

        private const int MaxCacheEntries = 4096;

        private static readonly ConcurrentDictionary<string, string> NormalizedCache =
            new(StringComparer.Ordinal);

        private static readonly ConcurrentDictionary<string, Lambda> CompiledLambdaCache =
            new(StringComparer.Ordinal);

        private readonly string? _expression;

        public DynamicExpressoEvaluator() : this(null) { }

        public DynamicExpressoEvaluator(string? expression)
        {
            _expression = expression;
        }

        public string? GetExpression() => _expression;

        public object? Evaluate(IDictionary<string, object?> data)
        {
            if (string.IsNullOrEmpty(_expression))
            {
                return null;
            }
            return Evaluate(_expression!, data);
        }

        public object? Evaluate(string expression, IDictionary<string, object?> data)
        {
            if (string.IsNullOrWhiteSpace(expression))
            {
                return null;
            }

            if (!NormalizedCache.TryGetValue(expression, out string? normalized))
            {
                normalized = NormalizeExpression(expression);
                ValidateSecurity(normalized);
                if (NormalizedCache.Count < MaxCacheEntries)
                {
                    NormalizedCache.TryAdd(expression, normalized);
                }
            }

            try
            {
                // Fast path: no context variables
                if (data == null || data.Count == 0)
                {
                    if (!CompiledLambdaCache.TryGetValue(normalized, out var emptyLambda))
                    {
                        emptyLambda = CompileLambda(normalized, Array.Empty<Parameter>());
                        if (CompiledLambdaCache.Count < MaxCacheEntries)
                        {
                            CompiledLambdaCache.TryAdd(normalized, emptyLambda);
                        }
                    }
                    return emptyLambda.Invoke();
                }

                // Collect & sort non-empty entries by key so cache keys are order-independent
                var entries = new List<KeyValuePair<string, object?>>(data.Count);
                foreach (var kvp in data)
                {
                    if (!string.IsNullOrWhiteSpace(kvp.Key))
                    {
                        entries.Add(new KeyValuePair<string, object?>(kvp.Key, WrapValue(kvp.Value)));
                    }
                }

                if (entries.Count > 1)
                {
                    entries.Sort((a, b) => StringComparer.OrdinalIgnoreCase.Compare(a.Key, b.Key));
                }

                var keyBuilder = new StringBuilder(normalized.Length + entries.Count * 32);
                keyBuilder.Append(normalized);
                var args = new object?[entries.Count];
                for (int i = 0; i < entries.Count; i++)
                {
                    var val = entries[i].Value;
                    args[i] = val;
                    keyBuilder.Append('|');
                    keyBuilder.Append(entries[i].Key.ToLowerInvariant());
                    keyBuilder.Append(':');
                    keyBuilder.Append(val?.GetType().FullName ?? "System.Object");
                }

                string cacheKey = keyBuilder.ToString();
                if (!CompiledLambdaCache.TryGetValue(cacheKey, out var lambda))
                {
                    var parameters = new Parameter[entries.Count];
                    for (int i = 0; i < entries.Count; i++)
                    {
                        parameters[i] = new Parameter(entries[i].Key, args[i]?.GetType() ?? typeof(object));
                    }

                    lambda = CompileLambda(normalized, parameters);
                    if (CompiledLambdaCache.Count < MaxCacheEntries)
                    {
                        CompiledLambdaCache.TryAdd(cacheKey, lambda);
                    }
                }

                return lambda.Invoke(args);
            }
            catch (EvaluationException)
            {
                throw;
            }
            catch (Exception ex)
            {
                throw new EvaluationException($"Failed to evaluate expression '{expression}': {ex.Message}", ex);
            }
        }

        private static Lambda CompileLambda(string normalizedExpression, Parameter[] parameters)
        {
            var interpreter = new Interpreter(InterpreterOptions.DefaultCaseInsensitive);
            interpreter.EnableAssignment(AssignmentOperators.None);
            interpreter.SetFunction("empty", (Func<object?, bool>)IsEmpty);
            return interpreter.Parse(normalizedExpression, parameters);
        }

        public bool IsConditionTrue(IContext context)
        {
            if (_expression == null)
            {
                throw new JxlsException("Condition expression is null.");
            }
            return IsConditionTrue(_expression, context.ToMap());
        }

        public bool IsConditionTrue(string condition, IDictionary<string, object?> data)
        {
            object? result = Evaluate(condition, data);
            if (result is bool b)
            {
                return b;
            }
            if (result == null)
            {
                throw new JxlsException($"Result of condition \"{condition}\" is null");
            }
            throw new JxlsException($"Result of condition \"{condition}\" is not a Boolean");
        }

        private static object? WrapValue(object? value)
        {
            if (value is IDictionary dict)
            {
                return new CaseInsensitiveDynamicDictionary(dict);
            }
            if (value is GroupData groupData)
            {
                return new DynamicGroupData(groupData);
            }
            return value;
        }

        private sealed class DynamicGroupData : DynamicObject
        {
            private readonly GroupData _groupData;

            public DynamicGroupData(GroupData groupData)
            {
                _groupData = groupData;
            }

            public override bool TryGetMember(GetMemberBinder binder, out object? result)
            {
                if (string.Equals(binder.Name, nameof(GroupData.Item), StringComparison.OrdinalIgnoreCase))
                {
                    result = WrapValue(_groupData.Item);
                    return true;
                }
                if (string.Equals(binder.Name, nameof(GroupData.Items), StringComparison.OrdinalIgnoreCase))
                {
                    result = _groupData.Items;
                    return true;
                }
                result = null;
                return false;
            }

            public override string ToString() => _groupData.ToString();
        }

        private static bool IsEmpty(object? value)
        {
            return value switch
            {
                null => true,
                string s => s.Length == 0,
                ICollection c => c.Count == 0,
                IEnumerable e => !e.GetEnumerator().MoveNext(),
                _ => false
            };
        }

        private static void ValidateSecurity(string expression)
        {
            foreach (var token in BlockedTokens)
            {
                if (expression.IndexOf(token, StringComparison.OrdinalIgnoreCase) >= 0)
                {
                    throw new EvaluationException($"Expression contains disallowed token '{token}'.");
                }
            }
        }

        private static string NormalizeExpression(string expression)
        {
            string trimmed = expression.Trim();
            if (trimmed.StartsWith("${", StringComparison.Ordinal) &&
                trimmed.EndsWith("}", StringComparison.Ordinal) &&
                trimmed.IndexOf("${", 2, StringComparison.Ordinal) < 0)
            {
                trimmed = trimmed.Substring(2, trimmed.Length - 3).Trim();
            }
            return ReplaceJexlOperatorsOutsideStrings(trimmed);
        }

        private static string ReplaceJexlOperatorsOutsideStrings(string expr)
        {
            // Convert common JEXL keyword operators (and, or, eq, ne, lt, le, gt, ge) outside string literals
            var sb = new StringBuilder(expr.Length);
            bool inSingle = false;
            bool inDouble = false;
            int i = 0;

            while (i < expr.Length)
            {
                char ch = expr[i];
                if (ch == '\'' && !inDouble)
                {
                    inSingle = !inSingle;
                    sb.Append(ch);
                    i++;
                    continue;
                }
                if (ch == '"' && !inSingle)
                {
                    inDouble = !inDouble;
                    sb.Append(ch);
                    i++;
                    continue;
                }

                if (!inSingle && !inDouble && char.IsLetter(ch) && (i == 0 || !IsIdentChar(expr[i - 1])))
                {
                    int start = i;
                    while (i < expr.Length && IsIdentChar(expr[i]))
                    {
                        i++;
                    }
                    string word = expr.Substring(start, i - start);
                    bool followedByIdent = i < expr.Length && IsIdentChar(expr[i]);
                    if (!followedByIdent)
                    {
                        string? replacement = word.ToLowerInvariant() switch
                        {
                            "and" => "&&",
                            "or" => "||",
                            "eq" => "==",
                            "ne" => "!=",
                            "lt" => "<",
                            "le" => "<=",
                            "gt" => ">",
                            "ge" => ">=",
                            _ => null
                        };
                        if (replacement != null)
                        {
                            sb.Append(replacement);
                            continue;
                        }
                    }
                    sb.Append(word);
                    continue;
                }

                sb.Append(ch);
                i++;
            }

            return sb.ToString();
        }

        private static bool IsIdentChar(char c) => char.IsLetterOrDigit(c) || c == '_';

        private sealed class CaseInsensitiveDynamicDictionary : DynamicObject, IDictionary<string, object?>
        {
            private readonly IDictionary _inner;

            public CaseInsensitiveDynamicDictionary(IDictionary inner)
            {
                _inner = inner;
            }

            private bool TryLookup(string key, out object? value)
            {
                if (_inner.Contains(key))
                {
                    value = WrapValue(_inner[key]);
                    return true;
                }
                foreach (DictionaryEntry entry in _inner)
                {
                    if (entry.Key is string s && string.Equals(s, key, StringComparison.OrdinalIgnoreCase))
                    {
                        value = WrapValue(entry.Value);
                        return true;
                    }
                }
                value = null;
                return false;
            }

            public override bool TryGetMember(GetMemberBinder binder, out object? result)
                => TryLookup(binder.Name, out result) || (result = null) == null;

            public override bool TryGetIndex(GetIndexBinder binder, object[] indexes, out object? result)
            {
                if (indexes.Length == 1 && indexes[0] is string key)
                {
                    return TryLookup(key, out result) || (result = null) == null;
                }
                result = null;
                return false;
            }

            public object? this[string key]
            {
                get => TryLookup(key, out var v) ? v : null;
                set => _inner[key] = value;
            }

            public ICollection<string> Keys
            {
                get
                {
                    var list = new List<string>();
                    foreach (var k in _inner.Keys)
                    {
                        if (k != null) list.Add(k.ToString()!);
                    }
                    return list;
                }
            }

            public ICollection<object?> Values
            {
                get
                {
                    var list = new List<object?>();
                    foreach (var v in _inner.Values)
                    {
                        list.Add(WrapValue(v));
                    }
                    return list;
                }
            }

            public int Count => _inner.Count;
            public bool IsReadOnly => _inner.IsReadOnly;
            public void Add(string key, object? value) => _inner.Add(key, value);
            public void Add(KeyValuePair<string, object?> item) => _inner.Add(item.Key, item.Value);
            public void Clear() => _inner.Clear();
            public bool Contains(KeyValuePair<string, object?> item) => ContainsKey(item.Key);
            public bool ContainsKey(string key) => TryLookup(key, out _);

            public void CopyTo(KeyValuePair<string, object?>[] array, int arrayIndex)
            {
                int idx = arrayIndex;
                foreach (DictionaryEntry entry in _inner)
                {
                    array[idx++] = new KeyValuePair<string, object?>(entry.Key?.ToString() ?? string.Empty, WrapValue(entry.Value));
                }
            }

            public IEnumerator<KeyValuePair<string, object?>> GetEnumerator()
            {
                foreach (DictionaryEntry entry in _inner)
                {
                    yield return new KeyValuePair<string, object?>(entry.Key?.ToString() ?? string.Empty, WrapValue(entry.Value));
                }
            }

            public bool Remove(string key)
            {
                if (_inner.Contains(key))
                {
                    _inner.Remove(key);
                    return true;
                }
                return false;
            }

            public bool Remove(KeyValuePair<string, object?> item) => Remove(item.Key);
            public bool TryGetValue(string key, out object? value) => TryLookup(key, out value);
            IEnumerator IEnumerable.GetEnumerator() => GetEnumerator();
        }
    }
}
