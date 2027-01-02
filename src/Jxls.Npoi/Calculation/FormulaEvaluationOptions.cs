using System;
using System.Collections.Generic;

namespace Jxls.Npoi.Calculation
{
    /// <summary>
    /// Options controlling in-process Excel formula evaluation and custom UDF registration
    /// before saving the generated workbook.
    /// </summary>
    public sealed class FormulaEvaluationOptions
    {
        /// <summary>
        /// When <c>true</c> (default), formulas referencing unsupported/exotic Excel functions are
        /// skipped gracefully instead of throwing an exception.
        /// </summary>
        public bool IgnoreMissingFunctions { get; set; } = true;

        /// <summary>
        /// When <c>true</c> (default), registers pure-managed polyfills for modern Excel functions
        /// (<c>IFNA</c>, <c>IFS</c>, <c>SWITCH</c>, <c>TEXTJOIN</c>, <c>XLOOKUP</c>, <c>MAXIFS</c>, <c>MINIFS</c>).
        /// </summary>
        public bool RegisterModernPolyfills { get; set; } = true;

        /// <summary>
        /// When <c>true</c>, forces Excel to recalculate formulas on open as well (<c>ForceFormulaRecalculation = true</c>).
        /// Defaults to <c>false</c> because values are already cached in-process.
        /// </summary>
        public bool ForceRecalculationOnOpen { get; set; } = false;

        /// <summary>
        /// Optional sheet names to restrict formula evaluation to. Empty means evaluate all sheets.
        /// </summary>
        public HashSet<string> SheetNames { get; } = new(StringComparer.OrdinalIgnoreCase);

        /// <summary>
        /// Custom user-defined functions (UDFs) keyed by case-insensitive Excel function name.
        /// </summary>
        public Dictionary<string, Func<object?[], object?>> CustomFunctions { get; } =
            new(StringComparer.OrdinalIgnoreCase);

        /// <summary>
        /// Registers a custom Excel function that can be called from workbook formulas (e.g. <c>=TAX_VN(B2)</c>).
        /// </summary>
        public FormulaEvaluationOptions RegisterFunction(string name, Func<object?[], object?> implementation)
        {
            if (string.IsNullOrWhiteSpace(name))
            {
                throw new ArgumentException("Function name must not be null or whitespace.", nameof(name));
            }
            if (implementation == null)
            {
                throw new ArgumentNullException(nameof(implementation));
            }

            CustomFunctions[name.Trim().ToUpperInvariant()] = implementation;
            return this;
        }
    }
}
