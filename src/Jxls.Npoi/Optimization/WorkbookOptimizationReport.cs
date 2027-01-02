using System;
using System.Collections.Generic;

namespace Jxls.Npoi.Optimization
{
    /// <summary>
    /// Detailed metrics produced by <see cref="JxlsWorkbookOptimizer"/>.
    /// </summary>
    public sealed class WorkbookOptimizationReport
    {
        public long OriginalBytes { get; set; }
        public long OptimizedBytes { get; set; }
        public long SavedBytes => OriginalBytes - OptimizedBytes;
        public double SavedPercent => OriginalBytes > 0
            ? Math.Round(100.0 * SavedBytes / OriginalBytes, 2)
            : 0.0;

        public int TrimmedRows { get; set; }
        public int TrimmedCells { get; set; }
        public int DeduplicatedStrings { get; set; }
        public int RemovedStyles { get; set; }
        public List<string> RemovedParts { get; } = new List<string>();
    }
}
