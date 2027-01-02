using System;
using System.IO.Compression;
using Jxls.Transform.Npoi;

namespace Jxls.Npoi.Batch
{
    /// <summary>
    /// Configuration options for <see cref="JxlsBatchProcessor"/> parallel mail-merge / batch report generation.
    /// </summary>
    public class BatchOptions
    {
        /// <summary>
        /// Maximum number of concurrent report fill workers. Defaults to <see cref="Environment.ProcessorCount"/>.
        /// </summary>
        public int MaxDegreeOfParallelism { get; set; } = Math.Max(1, Environment.ProcessorCount);

        /// <summary>
        /// Optional callback to customize each worker's <see cref="JxlsNpoiTemplateFillerBuilder"/>
        /// (e.g., <c>.WithFormulaEvaluation()</c>, <c>.WithWatermark(...)</c>, <c>.WithTheme(...)</c>, <c>.WithAutoFitColumns()</c>).
        /// Note: Invoked concurrently across workers; keep the callback thread-safe.
        /// </summary>
        public Action<JxlsNpoiTemplateFillerBuilder>? ConfigureBuilder { get; set; }

        /// <summary>
        /// Optional post-processor that transforms the filled <c>.xlsx</c> bytes before writing to ZIP/disk
        /// (for example, converting each generated workbook to PDF via <c>NpoiPdfExporter</c>).
        /// </summary>
        public Func<byte[], byte[]>? PostProcessOutput { get; set; }

        /// <summary>
        /// ZIP compression level when generating a batch archive. Defaults to <see cref="CompressionLevel.Optimal"/>.
        /// </summary>
        public CompressionLevel ZipCompressionLevel { get; set; } = CompressionLevel.Optimal;

        /// <summary>
        /// Whether to sanitize entry/file names against path traversal (<c>..</c>, invalid characters). Defaults to <c>true</c>.
        /// </summary>
        public bool SanitizeFileNames { get; set; } = true;
    }

    /// <summary>
    /// Progress snapshot reported by <see cref="JxlsBatchProcessor"/>.
    /// </summary>
    public sealed class BatchProgress
    {
        public int CompletedCount { get; }
        public int TotalCount { get; }
        public string LastEntryName { get; }
        public double PercentComplete => TotalCount > 0 ? (CompletedCount * 100.0) / TotalCount : 100.0;

        public BatchProgress(int completedCount, int totalCount, string lastEntryName)
        {
            CompletedCount = completedCount;
            TotalCount = totalCount;
            LastEntryName = lastEntryName;
        }
    }

    /// <summary>
    /// Summary result returned after a batch generation run completes.
    /// </summary>
    public sealed class BatchResult
    {
        public int TotalProcessed { get; }
        public TimeSpan Elapsed { get; }
        public System.Collections.Generic.IReadOnlyList<string> GeneratedEntries { get; }

        public BatchResult(int totalProcessed, TimeSpan elapsed, System.Collections.Generic.IReadOnlyList<string> generatedEntries)
        {
            TotalProcessed = totalProcessed;
            Elapsed = elapsed;
            GeneratedEntries = generatedEntries;
        }
    }
}
