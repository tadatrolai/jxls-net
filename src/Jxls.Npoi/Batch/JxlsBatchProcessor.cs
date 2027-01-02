using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.IO;
using System.IO.Compression;
using System.Linq;
using System.Text;
using System.Threading;
using System.Threading.Tasks;
using Jxls.Builder;
using Jxls.Transform.Npoi;

namespace Jxls.Npoi.Batch
{
    public sealed class JxlsBatchOptions
    {
        /// <summary>
        /// Maximum number of concurrent report fills. Defaults to <see cref="Environment.ProcessorCount"/>.
        /// </summary>
        public int MaxDegreeOfParallelism { get; set; } = Math.Max(1, Environment.ProcessorCount);

        /// <summary>
        /// Optional callback to customize each worker's <see cref="JxlsNpoiTemplateFillerBuilder"/>
        /// (e.g., <c>.WithFormulaEvaluation()</c>, <c>.WithAutoFitColumns()</c>, <c>.WithEncryption(...)</c>).
        /// </summary>
        public Action<JxlsNpoiTemplateFillerBuilder>? ConfigureBuilder { get; set; }

        /// <summary>
        /// Optional progress reporter invoked as each batch item completes.
        /// </summary>
        public IProgress<JxlsBatchProgress>? Progress { get; set; }
    }

    public sealed class JxlsBatchProgress
    {
        public int CompletedCount { get; }
        public int TotalCount { get; }
        public int Index { get; }
        public double PercentComplete => TotalCount == 0 ? 100.0 : (CompletedCount * 100.0 / TotalCount);

        public JxlsBatchProgress(int completedCount, int totalCount, int index)
        {
            CompletedCount = completedCount;
            TotalCount = totalCount;
            Index = index;
        }
    }

    public sealed class JxlsBatchItemResult<TItem>
    {
        public int Index { get; }
        public TItem Item { get; }
        public byte[] OutputBytes { get; }
        public TimeSpan Elapsed { get; }

        public JxlsBatchItemResult(int index, TItem item, byte[] outputBytes, TimeSpan elapsed)
        {
            Index = index;
            Item = item;
            OutputBytes = outputBytes;
            Elapsed = elapsed;
        }
    }

    /// <summary>
    /// High-throughput parallel batch &amp; mail-merge report generator that reuses cached template bytes across
    /// independent thread-safe <see cref="MemoryStream"/> instances with bounded concurrency, cancellation,
    /// and direct output to in-memory results, ZIP archives, or directories.
    /// </summary>
    public static class JxlsBatchProcessor
    {
        public static Task<IReadOnlyList<JxlsBatchItemResult<TItem>>> FillBatchAsync<TItem>(
            string templatePath,
            IEnumerable<TItem> items,
            Func<TItem, IDictionary<string, object?>> contextFactory,
            JxlsTemplateCache? cache = null,
            JxlsBatchOptions? options = null,
            CancellationToken cancellationToken = default)
        {
            if (string.IsNullOrWhiteSpace(templatePath)) throw new ArgumentException("Template path required.", nameof(templatePath));
            byte[] templateBytes = cache != null
                ? cache.GetOrAddFromFile(templatePath)
                : File.ReadAllBytes(templatePath);

            return FillBatchAsync(templateBytes, items, contextFactory, options, cancellationToken);
        }

        public static async Task<IReadOnlyList<JxlsBatchItemResult<TItem>>> FillBatchAsync<TItem>(
            byte[] templateBytes,
            IEnumerable<TItem> items,
            Func<TItem, IDictionary<string, object?>> contextFactory,
            JxlsBatchOptions? options = null,
            CancellationToken cancellationToken = default)
        {
            if (templateBytes == null || templateBytes.Length == 0)
                throw new ArgumentException("Template bytes must not be null or empty.", nameof(templateBytes));
            if (items == null) throw new ArgumentNullException(nameof(items));
            if (contextFactory == null) throw new ArgumentNullException(nameof(contextFactory));

            options ??= new JxlsBatchOptions();
            int maxDop = Math.Max(1, options.MaxDegreeOfParallelism);

            var itemList = items as IList<TItem> ?? items.ToList();
            int total = itemList.Count;
            if (total == 0)
            {
                return Array.Empty<JxlsBatchItemResult<TItem>>();
            }

            using var activity = JxlsTelemetry.StartBatchActivity("jxls.batch.fill", total);
            var results = new JxlsBatchItemResult<TItem>[total];
            int completed = 0;

            using var gate = new SemaphoreSlim(maxDop, maxDop);
            var tasks = new Task[total];

            for (int i = 0; i < total; i++)
            {
                int index = i;
                TItem item = itemList[index];
                tasks[index] = Task.Run(async () =>
                {
                    await gate.WaitAsync(cancellationToken).ConfigureAwait(false);
                    try
                    {
                        cancellationToken.ThrowIfCancellationRequested();
                        var sw = Stopwatch.StartNew();
                        var data = contextFactory(item) ?? new Dictionary<string, object?>();

                        using var templateStream = new MemoryStream(templateBytes, writable: false);
                        using var outputStream = new MemoryStream();
                        var builder = JxlsNpoiTemplateFillerBuilder.NewInstance().WithTemplate(templateStream);
                        options.ConfigureBuilder?.Invoke(builder);
                        builder.BuildAndFill(data, new JxlsOutputStream(outputStream));

                        sw.Stop();
                        results[index] = new JxlsBatchItemResult<TItem>(index, item, outputStream.ToArray(), sw.Elapsed);

                        int done = Interlocked.Increment(ref completed);
                        options.Progress?.Report(new JxlsBatchProgress(done, total, index));
                    }
                    finally
                    {
                        gate.Release();
                    }
                }, cancellationToken);
            }

            await Task.WhenAll(tasks).ConfigureAwait(false);
            return results;
        }

        /// <summary>
        /// Generates one workbook per item in <paramref name="items"/> in parallel and writes all outputs
        /// (or post-processed PDF/custom bytes) directly into a single ZIP archive on <paramref name="outputZipStream"/>.
        /// </summary>
        public static async Task<BatchResult> GenerateToZipAsync<T>(
            byte[] templateBytes,
            IEnumerable<T> items,
            Func<T, IDictionary<string, object?>> dataSelector,
            Func<T, int, string> entryNameSelector,
            Stream outputZipStream,
            BatchOptions? options = null,
            IProgress<BatchProgress>? progress = null,
            CancellationToken cancellationToken = default)
        {
            if (templateBytes == null || templateBytes.Length == 0)
                throw new ArgumentException("Template bytes must not be null or empty.", nameof(templateBytes));
            if (items == null) throw new ArgumentNullException(nameof(items));
            if (dataSelector == null) throw new ArgumentNullException(nameof(dataSelector));
            if (entryNameSelector == null) throw new ArgumentNullException(nameof(entryNameSelector));
            if (outputZipStream == null) throw new ArgumentNullException(nameof(outputZipStream));

            options ??= new BatchOptions();
            var itemList = items as IList<T> ?? items.ToList();
            var sw = Stopwatch.StartNew();

            var generatedNames = new string[itemList.Count];
            var usedNames = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            var zipLock = new object();
            int completed = 0;

            using var archive = new ZipArchive(outputZipStream, ZipArchiveMode.Create, leaveOpen: true);
            using var semaphore = new SemaphoreSlim(Math.Max(1, options.MaxDegreeOfParallelism));
            var tasks = new List<Task>(itemList.Count);

            for (int i = 0; i < itemList.Count; i++)
            {
                cancellationToken.ThrowIfCancellationRequested();
                int index = i;
                T item = itemList[index];

                await semaphore.WaitAsync(cancellationToken).ConfigureAwait(false);
                tasks.Add(Task.Run(() =>
                {
                    try
                    {
                        cancellationToken.ThrowIfCancellationRequested();
                        var data = dataSelector(item) ?? new Dictionary<string, object?>();
                        string rawName = entryNameSelector(item, index);
                        string safeName = options.SanitizeFileNames ? SanitizeEntryName(rawName, index) : rawName;

                        byte[] outputBytes = RenderSingle(templateBytes, data, options);
                        cancellationToken.ThrowIfCancellationRequested();

                        lock (zipLock)
                        {
                            string uniqueName = EnsureUniqueName(safeName, usedNames);
                            var entry = archive.CreateEntry(uniqueName, options.ZipCompressionLevel);
                            using var entryStream = entry.Open();
                            entryStream.Write(outputBytes, 0, outputBytes.Length);
                            generatedNames[index] = uniqueName;
                        }

                        int done = Interlocked.Increment(ref completed);
                        progress?.Report(new BatchProgress(done, itemList.Count, generatedNames[index]));
                    }
                    finally
                    {
                        semaphore.Release();
                    }
                }, cancellationToken));
            }

            await Task.WhenAll(tasks).ConfigureAwait(false);
            sw.Stop();

            return new BatchResult(itemList.Count, sw.Elapsed, generatedNames);
        }

        /// <summary>
        /// Generates one workbook per item in <paramref name="items"/> in parallel and writes all outputs
        /// directly to <paramref name="outputDirectory"/> with path-traversal protection.
        /// </summary>
        public static async Task<BatchResult> GenerateToDirectoryAsync<T>(
            byte[] templateBytes,
            IEnumerable<T> items,
            Func<T, IDictionary<string, object?>> dataSelector,
            Func<T, int, string> fileNameSelector,
            string outputDirectory,
            BatchOptions? options = null,
            IProgress<BatchProgress>? progress = null,
            CancellationToken cancellationToken = default)
        {
            if (templateBytes == null || templateBytes.Length == 0)
                throw new ArgumentException("Template bytes must not be null or empty.", nameof(templateBytes));
            if (items == null) throw new ArgumentNullException(nameof(items));
            if (dataSelector == null) throw new ArgumentNullException(nameof(dataSelector));
            if (fileNameSelector == null) throw new ArgumentNullException(nameof(fileNameSelector));
            if (string.IsNullOrWhiteSpace(outputDirectory))
                throw new ArgumentException("Output directory must not be empty.", nameof(outputDirectory));

            options ??= new BatchOptions();
            Directory.CreateDirectory(outputDirectory);
            string fullRoot = Path.GetFullPath(outputDirectory);
            if (!fullRoot.EndsWith(Path.DirectorySeparatorChar.ToString(), StringComparison.Ordinal))
            {
                fullRoot += Path.DirectorySeparatorChar;
            }

            var itemList = items as IList<T> ?? items.ToList();
            var sw = Stopwatch.StartNew();

            var generatedPaths = new string[itemList.Count];
            var usedNames = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            var nameLock = new object();
            int completed = 0;

            using var semaphore = new SemaphoreSlim(Math.Max(1, options.MaxDegreeOfParallelism));
            var tasks = new List<Task>(itemList.Count);

            for (int i = 0; i < itemList.Count; i++)
            {
                cancellationToken.ThrowIfCancellationRequested();
                int index = i;
                T item = itemList[index];

                await semaphore.WaitAsync(cancellationToken).ConfigureAwait(false);
                tasks.Add(Task.Run(() =>
                {
                    try
                    {
                        cancellationToken.ThrowIfCancellationRequested();
                        var data = dataSelector(item) ?? new Dictionary<string, object?>();
                        string rawName = fileNameSelector(item, index);
                        string safeName = options.SanitizeFileNames ? SanitizeEntryName(rawName, index) : rawName;

                        string uniqueName;
                        lock (nameLock)
                        {
                            uniqueName = EnsureUniqueName(safeName, usedNames);
                        }

                        string targetPath = Path.GetFullPath(Path.Combine(fullRoot, uniqueName));
                        if (!targetPath.StartsWith(fullRoot, StringComparison.OrdinalIgnoreCase))
                        {
                            throw new InvalidOperationException($"Resolved path '{targetPath}' escapes output directory.");
                        }

                        byte[] outputBytes = RenderSingle(templateBytes, data, options);
                        cancellationToken.ThrowIfCancellationRequested();

                        File.WriteAllBytes(targetPath, outputBytes);
                        generatedPaths[index] = targetPath;

                        int done = Interlocked.Increment(ref completed);
                        progress?.Report(new BatchProgress(done, itemList.Count, uniqueName));
                    }
                    finally
                    {
                        semaphore.Release();
                    }
                }, cancellationToken));
            }

            await Task.WhenAll(tasks).ConfigureAwait(false);
            sw.Stop();

            return new BatchResult(itemList.Count, sw.Elapsed, generatedPaths);
        }

        private static byte[] RenderSingle(byte[] templateBytes, IDictionary<string, object?> data, BatchOptions options)
        {
            var builder = JxlsNpoiTemplateFillerBuilder.NewInstance();
            options.ConfigureBuilder?.Invoke(builder);

            using var templateStream = new MemoryStream(templateBytes, writable: false);
            using var outputStream = new MemoryStream();

            builder.WithTemplate(templateStream)
                   .Build()
                   .Fill(data, new JxlsOutputStream(outputStream));

            byte[] result = outputStream.ToArray();
            if (options.PostProcessOutput != null)
            {
                result = options.PostProcessOutput(result);
            }
            return result;
        }

        private static string SanitizeEntryName(string rawName, int index)
        {
            if (string.IsNullOrWhiteSpace(rawName))
            {
                return $"report_{index + 1}.xlsx";
            }

            string fileName = Path.GetFileName(rawName.Replace('\\', '/'));
            if (string.IsNullOrWhiteSpace(fileName))
            {
                fileName = $"report_{index + 1}.xlsx";
            }

            var invalid = Path.GetInvalidFileNameChars();
            var sb = new StringBuilder(fileName.Length);
            for (int i = 0; i < fileName.Length; i++)
            {
                char c = fileName[i];
                sb.Append(Array.IndexOf(invalid, c) >= 0 ? '_' : c);
            }

            string cleaned = sb.ToString().Trim('.');
            if (cleaned.Length == 0)
            {
                cleaned = $"report_{index + 1}.xlsx";
            }
            return cleaned;
        }

        private static string EnsureUniqueName(string name, HashSet<string> usedNames)
        {
            if (usedNames.Add(name))
            {
                return name;
            }

            string baseName = Path.GetFileNameWithoutExtension(name);
            string ext = Path.GetExtension(name);
            int suffix = 2;
            while (true)
            {
                string candidate = $"{baseName}_{suffix}{ext}";
                if (usedNames.Add(candidate))
                {
                    return candidate;
                }
                suffix++;
            }
        }
    }
}
