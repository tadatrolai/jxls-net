namespace Jxls.Npoi.Optimization
{
    /// <summary>
    /// Configuration options for <see cref="JxlsWorkbookOptimizer"/>.
    /// </summary>
    public sealed class WorkbookOptimizationOptions
    {
        /// <summary>
        /// Removes phantom empty rows and trailing blank cells (including formatted-but-empty cells)
        /// that are outside merged regions and have no values, formulas, or comments. Default: <c>true</c>.
        /// </summary>
        public bool TrimPhantomRowsAndColumns { get; set; } = true;

        /// <summary>
        /// Deduplicates identical plain-text entries in <c>xl/sharedStrings.xml</c> and remaps
        /// worksheet cell references accordingly. Default: <c>true</c>.
        /// </summary>
        public bool DeduplicateSharedStrings { get; set; } = true;

        /// <summary>
        /// Prunes unreferenced <c>&lt;xf&gt;</c> entries from <c>xl/styles.xml</c> (<c>&lt;cellXfs&gt;</c>)
        /// and remaps <c>s="..."</c> style indices across all worksheets. Default: <c>true</c>.
        /// </summary>
        public bool PruneUnusedStyles { get; set; } = true;

        /// <summary>
        /// Removes <c>xl/calcChain.xml</c> and its package relationships/content-type override.
        /// Excel automatically regenerates the calculation chain on open. Default: <c>true</c>.
        /// </summary>
        public bool RemoveCalcChain { get; set; } = true;

        /// <summary>
        /// Re-compresses all OOXML ZIP entries using maximum compression (<c>SmallestSize</c> on .NET 8+,
        /// <c>Optimal</c> on netstandard2.0). Default: <c>true</c>.
        /// </summary>
        public bool RecompressZipSmallest { get; set; } = true;

        /// <summary>
        /// Maximum number of ZIP entries permitted (ZIP-bomb protection). Default: 10,000.
        /// </summary>
        public int MaxZipEntries { get; set; } = 10_000;
    }
}
