using System;
using System.Collections.Generic;
using System.IO;
using System.Threading;

namespace Jxls.Npoi.Batch
{
    /// <summary>
    /// Thread-safe, bounded LRU in-memory cache of raw JXLS Excel template bytes.
    /// Eliminates repeated disk I/O when generating hundreds or thousands of reports from the same template.
    /// </summary>
    public sealed class JxlsTemplateCache
    {
        private sealed class CacheEntry
        {
            public string Key { get; }
            public byte[] Bytes { get; }

            public CacheEntry(string key, byte[] bytes)
            {
                Key = key;
                Bytes = bytes;
            }
        }

        private readonly object _sync = new();
        private readonly Dictionary<string, LinkedListNode<CacheEntry>> _map;
        private readonly LinkedList<CacheEntry> _lru = new();
        private long _hits;
        private long _misses;

        /// <summary>
        /// Maximum number of templates retained in memory before LRU eviction occurs.
        /// </summary>
        public int MaxEntries { get; }

        public long CacheHits => Interlocked.Read(ref _hits);
        public long CacheMisses => Interlocked.Read(ref _misses);

        public int Count
        {
            get
            {
                lock (_sync) return _map.Count;
            }
        }

        public JxlsTemplateCache(int maxEntries = 128)
        {
            if (maxEntries <= 0) throw new ArgumentOutOfRangeException(nameof(maxEntries), "MaxEntries must be positive.");
            MaxEntries = maxEntries;
            _map = new Dictionary<string, LinkedListNode<CacheEntry>>(StringComparer.Ordinal);
        }

        /// <summary>
        /// Retrieves cached template bytes for <paramref name="key"/> or invokes <paramref name="loader"/> once.
        /// </summary>
        public byte[] GetOrAdd(string key, Func<byte[]> loader)
        {
            if (string.IsNullOrWhiteSpace(key)) throw new ArgumentException("Cache key must not be empty.", nameof(key));
            if (loader == null) throw new ArgumentNullException(nameof(loader));

            lock (_sync)
            {
                if (_map.TryGetValue(key, out var existing))
                {
                    _lru.Remove(existing);
                    _lru.AddFirst(existing);
                    Interlocked.Increment(ref _hits);
                    return existing.Value.Bytes;
                }
            }

            byte[] loaded = loader() ?? throw new InvalidOperationException($"Template loader for '{key}' returned null.");
            byte[] copy = new byte[loaded.Length];
            Buffer.BlockCopy(loaded, 0, copy, 0, loaded.Length);

            lock (_sync)
            {
                if (_map.TryGetValue(key, out var existing))
                {
                    _lru.Remove(existing);
                    _lru.AddFirst(existing);
                    Interlocked.Increment(ref _hits);
                    return existing.Value.Bytes;
                }

                Interlocked.Increment(ref _misses);
                var node = new LinkedListNode<CacheEntry>(new CacheEntry(key, copy));
                _lru.AddFirst(node);
                _map[key] = node;

                while (_map.Count > MaxEntries && _lru.Last != null)
                {
                    var tail = _lru.Last;
                    _lru.RemoveLast();
                    _map.Remove(tail.Value.Key);
                }

                return copy;
            }
        }

        /// <summary>
        /// Loads and caches a template from disk using its canonical full path as cache key.
        /// </summary>
        public byte[] GetOrAddFromFile(string templatePath)
        {
            if (string.IsNullOrWhiteSpace(templatePath)) throw new ArgumentException("Template path required.", nameof(templatePath));
            string fullPath = Path.GetFullPath(templatePath);
            return GetOrAdd(fullPath, () => File.ReadAllBytes(fullPath));
        }

        /// <summary>
        /// Loads and caches a template from a readable stream under <paramref name="key"/>.
        /// </summary>
        public byte[] GetOrAddFromStream(string key, Stream templateStream)
        {
            if (templateStream == null) throw new ArgumentNullException(nameof(templateStream));
            return GetOrAdd(key, () =>
            {
                using var ms = new MemoryStream();
                if (templateStream.CanSeek) templateStream.Position = 0;
                templateStream.CopyTo(ms);
                return ms.ToArray();
            });
        }

        /// <summary>
        /// Opens a fresh, independent read-only <see cref="MemoryStream"/> backed by cached bytes.
        /// Safe to call concurrently across threads.
        /// </summary>
        public MemoryStream OpenStream(string key, Func<byte[]> loader)
            => new(GetOrAdd(key, loader), writable: false);

        public bool Remove(string key)
        {
            lock (_sync)
            {
                if (_map.TryGetValue(key, out var node))
                {
                    _lru.Remove(node);
                    _map.Remove(key);
                    return true;
                }
                return false;
            }
        }

        public void Clear()
        {
            lock (_sync)
            {
                _map.Clear();
                _lru.Clear();
            }
        }
    }
}
