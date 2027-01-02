using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.IO;
using System.Linq;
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
    /// High-throughput parallel batch report generator that reuses cached template bytes across
    /// independent thread-safe <see cref="MemoryStream"/> instances with bounded concurrency and cancellation.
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
    }
}
