using System;
using System.Collections;
using System.Collections.Generic;

namespace Jxls.Common
{
    public class MapDelegator<TKey, TValue> : IDictionary<TKey, TValue> where TKey : notnull
    {
        private readonly IDictionary<TKey, TValue> _map;

        public MapDelegator(IDictionary<TKey, TValue> map)
        {
            _map = map ?? throw new ArgumentNullException(nameof(map));
        }

        public TValue this[TKey key]
        {
            get => _map[key];
            set => _map[key] = value;
        }

        public ICollection<TKey> Keys => _map.Keys;
        public ICollection<TValue> Values => _map.Values;
        public int Count => _map.Count;
        public bool IsReadOnly => _map.IsReadOnly;

        public void Add(TKey key, TValue value) => _map.Add(key, value);
        public void Add(KeyValuePair<TKey, TValue> item) => _map.Add(item);
        public void Clear() => _map.Clear();
        public bool Contains(KeyValuePair<TKey, TValue> item) => _map.Contains(item);
        public bool ContainsKey(TKey key) => _map.ContainsKey(key);
        public void CopyTo(KeyValuePair<TKey, TValue>[] array, int arrayIndex) => _map.CopyTo(array, arrayIndex);
        public IEnumerator<KeyValuePair<TKey, TValue>> GetEnumerator() => _map.GetEnumerator();
        public bool Remove(TKey key) => _map.Remove(key);
        public bool Remove(KeyValuePair<TKey, TValue> item) => _map.Remove(item);
        public bool TryGetValue(TKey key, out TValue value) => _map.TryGetValue(key, out value!);
        IEnumerator IEnumerable.GetEnumerator() => ((IEnumerable)_map).GetEnumerator();

        public override string? ToString() => _map.ToString();
        public override bool Equals(object? obj) => ReferenceEquals(obj, this) || _map.Equals(obj);
        public override int GetHashCode() => _map.GetHashCode();
    }
}
