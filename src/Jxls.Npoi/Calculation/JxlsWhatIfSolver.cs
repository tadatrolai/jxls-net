using System;
using System.Collections.Generic;
using System.Linq;
using NPOI.SS.Formula.UDF;
using NPOI.SS.UserModel;

namespace Jxls.Npoi.Calculation
{
    /// <summary>
    /// Result of a 1-variable What-If sensitivity analysis.
    /// </summary>
    public sealed class OneVariableTableResult
    {
        public double[] InputValues { get; set; } = Array.Empty<double>();
        public Dictionary<string, double[]> OutputSeries { get; set; } = new(StringComparer.OrdinalIgnoreCase);

        /// <summary>Output values for the first configured output cell.</summary>
        public double[] PrimaryOutputs => OutputSeries.Count > 0 ? OutputSeries.Values.First() : Array.Empty<double>();
    }

    /// <summary>
    /// Result of a 2-variable What-If sensitivity matrix (Row Input × Column Input → Output).
    /// </summary>
    public sealed class TwoVariableTableResult
    {
        public double[] RowInputs { get; set; } = Array.Empty<double>();
        public double[] ColumnInputs { get; set; } = Array.Empty<double>();

        /// <summary>2D matrix indexed by <c>[rowInputIndex, colInputIndex]</c>.</summary>
        public double[,] Results { get; set; } = new double[0, 0];
    }

    /// <summary>
    /// Pure-managed Excel What-If Sensitivity Data Table engine (1-variable and 2-variable scenarios).
    /// Always restores the original workbook input cell values after evaluation.
    /// </summary>
    public static class JxlsWhatIfSolver
    {
        /// <summary>
        /// Evaluates a 1-variable sensitivity table for a single output formula cell.
        /// </summary>
        public static OneVariableTableResult RunOneVariableTable(
            IWorkbook workbook,
            string inputCellRef,
            IReadOnlyList<double> inputValues,
            string outputCellRef,
            bool registerModernPolyfills = true)
            => RunOneVariableTable(workbook, inputCellRef, inputValues, new[] { outputCellRef }, registerModernPolyfills);

        /// <summary>
        /// Evaluates a 1-variable sensitivity table across one or more output formula cells.
        /// Restores <paramref name="inputCellRef"/> to its original value upon completion.
        /// </summary>
        public static OneVariableTableResult RunOneVariableTable(
            IWorkbook workbook,
            string inputCellRef,
            IReadOnlyList<double> inputValues,
            IReadOnlyList<string> outputCellRefs,
            bool registerModernPolyfills = true)
        {
            if (workbook == null) throw new ArgumentNullException(nameof(workbook));
            if (string.IsNullOrWhiteSpace(inputCellRef)) throw new ArgumentException("Input cell reference is required.", nameof(inputCellRef));
            if (inputValues == null) throw new ArgumentNullException(nameof(inputValues));
            if (outputCellRefs == null || outputCellRefs.Count == 0) throw new ArgumentException("At least one output cell reference is required.", nameof(outputCellRefs));

            var inputCell = JxlsGoalSeek.ResolveCell(workbook, inputCellRef, createIfMissing: true)
                ?? throw new ArgumentException($"Input cell '{inputCellRef}' could not be resolved.", nameof(inputCellRef));

            var outputCells = new List<(string Ref, ICell Cell)>(outputCellRefs.Count);
            foreach (var outRef in outputCellRefs)
            {
                var cell = JxlsGoalSeek.ResolveCell(workbook, outRef, createIfMissing: false)
                    ?? throw new ArgumentException($"Output cell '{outRef}' was not found.", nameof(outputCellRefs));
                outputCells.Add((outRef, cell));
            }

            if (registerModernPolyfills)
            {
                workbook.AddToolPack(new AggregatingUDFFinder(ModernExcelFunctions.CreateModernPolyfillFinder()));
            }

            var evaluator = workbook.GetCreationHelper().CreateFormulaEvaluator();
            var snapshot = JxlsGoalSeek.CellSnapshot.Capture(inputCell);

            var inputs = inputValues.ToArray();
            var series = new Dictionary<string, double[]>(StringComparer.OrdinalIgnoreCase);
            foreach (var (refKey, _) in outputCells)
            {
                series[refKey] = new double[inputs.Length];
            }

            try
            {
                for (int i = 0; i < inputs.Length; i++)
                {
                    inputCell.SetCellValue(inputs[i]);
                    evaluator.ClearAllCachedResultValues();

                    foreach (var (refKey, cell) in outputCells)
                    {
                        var cv = evaluator.Evaluate(cell);
                        series[refKey][i] = (cv != null && cv.CellType == CellType.Numeric) ? cv.NumberValue : double.NaN;
                    }
                }
            }
            finally
            {
                snapshot.Restore(inputCell);
                evaluator.ClearAllCachedResultValues();
                foreach (var (_, cell) in outputCells)
                {
                    if (cell.CellType == CellType.Formula)
                    {
                        evaluator.EvaluateFormulaCell(cell);
                    }
                }
            }

            return new OneVariableTableResult
            {
                InputValues = inputs,
                OutputSeries = series
            };
        }

        /// <summary>
        /// Evaluates a 2-variable sensitivity matrix (<paramref name="rowValues"/> × <paramref name="colValues"/> → <paramref name="outputCellRef"/>).
        /// Restores both input cells to their original values upon completion.
        /// </summary>
        public static TwoVariableTableResult RunTwoVariableTable(
            IWorkbook workbook,
            string rowInputCellRef,
            IReadOnlyList<double> rowValues,
            string colInputCellRef,
            IReadOnlyList<double> colValues,
            string outputCellRef,
            bool registerModernPolyfills = true)
        {
            if (workbook == null) throw new ArgumentNullException(nameof(workbook));
            if (string.IsNullOrWhiteSpace(rowInputCellRef)) throw new ArgumentException("Row input cell reference is required.", nameof(rowInputCellRef));
            if (string.IsNullOrWhiteSpace(colInputCellRef)) throw new ArgumentException("Column input cell reference is required.", nameof(colInputCellRef));
            if (string.IsNullOrWhiteSpace(outputCellRef)) throw new ArgumentException("Output cell reference is required.", nameof(outputCellRef));
            if (rowValues == null) throw new ArgumentNullException(nameof(rowValues));
            if (colValues == null) throw new ArgumentNullException(nameof(colValues));

            var rowInputCell = JxlsGoalSeek.ResolveCell(workbook, rowInputCellRef, createIfMissing: true)
                ?? throw new ArgumentException($"Row input cell '{rowInputCellRef}' could not be resolved.", nameof(rowInputCellRef));
            var colInputCell = JxlsGoalSeek.ResolveCell(workbook, colInputCellRef, createIfMissing: true)
                ?? throw new ArgumentException($"Column input cell '{colInputCellRef}' could not be resolved.", nameof(colInputCellRef));
            var outputCell = JxlsGoalSeek.ResolveCell(workbook, outputCellRef, createIfMissing: false)
                ?? throw new ArgumentException($"Output cell '{outputCellRef}' was not found.", nameof(outputCellRef));

            if (registerModernPolyfills)
            {
                workbook.AddToolPack(new AggregatingUDFFinder(ModernExcelFunctions.CreateModernPolyfillFinder()));
            }

            var evaluator = workbook.GetCreationHelper().CreateFormulaEvaluator();
            var rowSnapshot = JxlsGoalSeek.CellSnapshot.Capture(rowInputCell);
            var colSnapshot = JxlsGoalSeek.CellSnapshot.Capture(colInputCell);

            var rVals = rowValues.ToArray();
            var cVals = colValues.ToArray();
            var matrix = new double[rVals.Length, cVals.Length];

            try
            {
                for (int r = 0; r < rVals.Length; r++)
                {
                    rowInputCell.SetCellValue(rVals[r]);
                    for (int c = 0; c < cVals.Length; c++)
                    {
                        colInputCell.SetCellValue(cVals[c]);
                        evaluator.ClearAllCachedResultValues();
                        var cv = evaluator.Evaluate(outputCell);
                        matrix[r, c] = (cv != null && cv.CellType == CellType.Numeric) ? cv.NumberValue : double.NaN;
                    }
                }
            }
            finally
            {
                rowSnapshot.Restore(rowInputCell);
                colSnapshot.Restore(colInputCell);
                evaluator.ClearAllCachedResultValues();
                if (outputCell.CellType == CellType.Formula)
                {
                    evaluator.EvaluateFormulaCell(outputCell);
                }
            }

            return new TwoVariableTableResult
            {
                RowInputs = rVals,
                ColumnInputs = cVals,
                Results = matrix
            };
        }

        /// <summary>
        /// Writes a <see cref="TwoVariableTableResult"/> matrix (with row/column headers) directly onto <paramref name="sheet"/>
        /// starting at (<paramref name="startRow"/>, <paramref name="startCol"/>).
        /// </summary>
        public static void WriteTwoVariableTableToSheet(
            ISheet sheet,
            int startRow,
            int startCol,
            TwoVariableTableResult table,
            string? cornerHeader = null)
        {
            if (sheet == null) throw new ArgumentNullException(nameof(sheet));
            if (table == null) throw new ArgumentNullException(nameof(table));

            var headerRow = sheet.GetRow(startRow) ?? sheet.CreateRow(startRow);
            if (!string.IsNullOrEmpty(cornerHeader))
            {
                (headerRow.GetCell(startCol) ?? headerRow.CreateCell(startCol)).SetCellValue(cornerHeader);
            }

            for (int c = 0; c < table.ColumnInputs.Length; c++)
            {
                (headerRow.GetCell(startCol + 1 + c) ?? headerRow.CreateCell(startCol + 1 + c))
                    .SetCellValue(table.ColumnInputs[c]);
            }

            for (int r = 0; r < table.RowInputs.Length; r++)
            {
                var row = sheet.GetRow(startRow + 1 + r) ?? sheet.CreateRow(startRow + 1 + r);
                (row.GetCell(startCol) ?? row.CreateCell(startCol)).SetCellValue(table.RowInputs[r]);
                for (int c = 0; c < table.ColumnInputs.Length; c++)
                {
                    var cell = row.GetCell(startCol + 1 + c) ?? row.CreateCell(startCol + 1 + c);
                    double val = table.Results[r, c];
                    if (double.IsNaN(val) || double.IsInfinity(val))
                    {
                        cell.SetCellValue("#NUM!");
                    }
                    else
                    {
                        cell.SetCellValue(val);
                    }
                }
            }
        }
    }
}
