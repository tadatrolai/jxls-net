using System;
using System.Collections.Generic;
using Jxls.Builder;
using Jxls.Common;
using Jxls.Transform;
using Jxls.Transform.Npoi;
using NPOI.SS.Formula.UDF;
using NPOI.SS.UserModel;
using NPOI.XSSF.Streaming;

namespace Jxls.Npoi.Calculation
{
    /// <summary>
    /// Evaluates Excel formulas in-process (including modern polyfills and custom C# UDFs)
    /// so cached cell values are accurate even without Microsoft Excel installed.
    /// </summary>
    public sealed class FormulaEvaluationPreWriteAction : IPreWriteAction
    {
        private readonly FormulaEvaluationOptions _options;

        public FormulaEvaluationPreWriteAction(FormulaEvaluationOptions? options = null)
        {
            _options = options ?? new FormulaEvaluationOptions();
        }

        public void PreWrite(ITransformer transformer, IPublicContext context)
        {
            if (transformer is not NpoiTransformer npoiTransformer || npoiTransformer.Workbook == null)
            {
                return;
            }

            EvaluateWorkbook(npoiTransformer.Workbook, _options);
        }

        /// <summary>
        /// Evaluates all formulas in <paramref name="workbook"/> according to <paramref name="options"/>.
        /// </summary>
        public static void EvaluateWorkbook(IWorkbook workbook, FormulaEvaluationOptions? options = null)
        {
            if (workbook == null) throw new ArgumentNullException(nameof(workbook));
            options ??= new FormulaEvaluationOptions();

            if (workbook is SXSSFWorkbook)
            {
                // Streaming SXSSFWorkbook flushes rows to disk and cannot evaluate formulas across flushed rows.
                SetForceRecalcOnAllSheets(workbook);
                return;
            }

            var finders = new List<UDFFinder>();
            if (options.CustomFunctions.Count > 0)
            {
                finders.Add(ModernExcelFunctions.CreateCustomUdfFinder(options.CustomFunctions));
            }
            if (options.RegisterModernPolyfills)
            {
                finders.Add(ModernExcelFunctions.CreateModernPolyfillFinder());
            }

            if (finders.Count > 0)
            {
                workbook.AddToolPack(new AggregatingUDFFinder(finders.ToArray()));
            }

            var evaluator = workbook.GetCreationHelper().CreateFormulaEvaluator();
            evaluator.ClearAllCachedResultValues();

            // Resolve Excel Table structured references (e.g. SalesTable[Amount], [@Qty]) into A1 ranges
            StructuredReferenceResolver.ResolveWorkbook(workbook);

            if (options.RegisterModernPolyfills)
            {
                DynamicArrayEvaluator.EvaluateWorkbook(workbook, options);
                evaluator.ClearAllCachedResultValues();
            }

            for (int s = 0; s < workbook.NumberOfSheets; s++)
            {
                ISheet sheet = workbook.GetSheetAt(s);
                if (options.SheetNames.Count > 0 && !options.SheetNames.Contains(sheet.SheetName))
                {
                    continue;
                }

                int firstRow = Math.Max(0, sheet.FirstRowNum);
                int lastRow = sheet.LastRowNum;
                for (int r = firstRow; r <= lastRow; r++)
                {
                    IRow? row = sheet.GetRow(r);
                    if (row == null) continue;

                    int firstCol = Math.Max(0, (int)row.FirstCellNum);
                    int lastCol = row.LastCellNum;
                    for (int c = firstCol; c < lastCol; c++)
                    {
                        ICell? cell = row.GetCell(c);
                        if (cell == null || cell.CellType != CellType.Formula) continue;

                        try
                        {
                            evaluator.EvaluateFormulaCell(cell);
                        }
                        catch when (options.IgnoreMissingFunctions)
                        {
                            // Keep formula text intact and skip unsupported/exotic Excel 365 functions.
                        }
                    }
                }
            }

            if (options.ForceRecalculationOnOpen)
            {
                SetForceRecalcOnAllSheets(workbook);
            }
        }

        private static void SetForceRecalcOnAllSheets(IWorkbook workbook)
        {
            for (int i = 0; i < workbook.NumberOfSheets; i++)
            {
                workbook.GetSheetAt(i).ForceFormulaRecalculation = true;
            }
        }
    }
}
