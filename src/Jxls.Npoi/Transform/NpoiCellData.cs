using System;
using System.Collections.Generic;
using System.Reflection;
using Jxls.Common;
using NPOI.OpenXmlFormats.Spreadsheet;
using NPOI.SS.Formula;
using NPOI.SS.UserModel;
using NPOI.SS.Util;
using NPOI.XSSF.UserModel;
using NpoiCellType = NPOI.SS.UserModel.CellType;

namespace Jxls.Transform.Npoi
{
    /// <summary>
    /// Cell data wrapper for NPOI cell.
    /// </summary>
    public class NpoiCellData : CellData
    {
        private NpoiRowData? _npoiRowData;
        private IRichTextString? _richTextString;
        public ICellStyle? CellStyle { get; set; }
        private IHyperlink? _hyperlink;
        private IComment? _comment;
        private string? _commentAuthor;
        private ICell? _cell;

        public NpoiCellData(CellRef cellRef) : base(cellRef)
        {
        }

        public NpoiCellData(CellRef cellRef, ICell cell) : base(cellRef)
        {
            _cell = cell;
        }

        public static NpoiCellData CreateCellData(NpoiRowData rowData, CellRef cellRef, ICell cell)
        {
            var cellData = new NpoiCellData(cellRef, cell)
            {
                _npoiRowData = rowData
            };
            cellData.ReadCell(cell);
            cellData.UpdateFormulaValue();
            return cellData;
        }

        public void ReadCell(ICell cell)
        {
            ReadCellGeneralInfo(cell);
            ReadCellContents(cell);
            ReadCellStyle(cell);
        }

        private void ReadCellGeneralInfo(ICell cell)
        {
            _hyperlink = cell.Hyperlink;
            try
            {
                _comment = cell.CellComment;
            }
            catch (Exception e)
            {
                throw new JxlsException($"Failed to read cell comment at {new CellReference(cell).FormatAsString()}", e);
            }
            if (_comment != null)
            {
                _commentAuthor = _comment.Author;
            }
            if (_comment != null && _comment.String != null && _comment.String.String != null)
            {
                string commentString = _comment.String.String;
                string[] commentLines = commentString.Split('\n');
                foreach (string commentLine in commentLines)
                {
                    if (IsJxlsParamsComment(commentLine))
                    {
                        ProcessJxlsParams(commentLine);
                        _comment = null;
                        return;
                    }
                }
                CellComment = commentString;
            }
        }

        private void ReadCellContents(ICell cell)
        {
            switch (cell.CellType)
            {
                case NpoiCellType.String:
                    _richTextString = cell.RichStringCellValue;
                    CellValue = _richTextString.String;
                    Type = CellType.STRING;
                    break;
                case NpoiCellType.Boolean:
                    CellValue = cell.BooleanCellValue;
                    Type = CellType.BOOLEAN;
                    break;
                case NpoiCellType.Numeric:
                    ReadNumericCellContents(cell);
                    break;
                case NpoiCellType.Formula:
                    Formula = cell.CellFormula;
                    CellValue = Formula;
                    Type = CellType.FORMULA;
                    break;
                case NpoiCellType.Error:
                    CellValue = cell.ErrorCellValue;
                    Type = CellType.ERROR;
                    break;
                case NpoiCellType.Blank:
                case NpoiCellType._None:
                    CellValue = null;
                    Type = CellType.BLANK;
                    break;
            }
            EvaluationResult = CellValue;
        }

        private void ReadNumericCellContents(ICell cell)
        {
            if (DateUtil.IsCellDateFormatted(cell))
            {
                CellValue = cell.DateCellValue;
                Type = CellType.DATE;
            }
            else
            {
                CellValue = cell.NumericCellValue;
                Type = CellType.NUMBER;
            }
        }

        private void ReadCellStyle(ICell cell)
        {
            CellStyle = cell.CellStyle;
        }

        public void WriteToCell(ICell cell, IContext context, NpoiTransformer transformer)
        {
            Evaluate(context);
            if (EvaluationResult is IWritableCellValue writable)
            {
                cell.CellStyle = CellStyle;
                writable.WriteToCell(cell, context);
            }
            else
            {
                UpdateCellGeneralInfo(cell);
                UpdateCellContents(cell);
                ICellStyle? targetCellStyle = CellStyle;
                if (context.IsIgnoreSourceCellStyle)
                {
                    ICellStyle? dataFormatCellStyle = FindCellStyle(EvaluationResult, context.CellStyleMap, transformer);
                    if (dataFormatCellStyle != null)
                    {
                        targetCellStyle = dataFormatCellStyle;
                    }
                }
                UpdateCellStyle(cell, targetCellStyle);
                _npoiRowData?.NpoiSheetData?.UpdateConditionalFormatting(this, cell);
            }
        }

        private static ICellStyle? FindCellStyle(object? evaluationResult, IDictionary<string, string>? cellStyleMap, NpoiTransformer transformer)
        {
            if (evaluationResult == null || cellStyleMap == null)
            {
                return null;
            }
            if (!cellStyleMap.TryGetValue(evaluationResult.GetType().Name, out string? cellName) || cellName == null)
            {
                return null;
            }
            ISheet sheet = transformer.Workbook.GetSheetAt(0);
            var cellRef = new CellRef(cellName);
            if (cellRef.SheetName == null)
            {
                cellRef.SheetName = sheet.SheetName;
            }
            return transformer.GetCellStyle(cellRef);
        }

        private void UpdateCellGeneralInfo(ICell cell)
        {
            if (_hyperlink != null)
            {
                cell.Hyperlink = _hyperlink;
            }
            if (_comment != null && !NpoiUtil.IsJxComment(CellComment))
            {
                NpoiUtil.SetCellComment(cell, CellComment, _commentAuthor, null);
            }
        }

        private void UpdateCellContents(ICell cell)
        {
            switch (TargetCellType)
            {
                case CellType.STRING:
                    UpdateStringCellContents(cell);
                    break;
                case CellType.BOOLEAN:
                    cell.SetCellValue(Convert.ToBoolean(EvaluationResult));
                    break;
                case CellType.DATE:
                    if (EvaluationResult is DateTime dt)
                    {
                        cell.SetCellValue(dt);
                    }
                    break;
                case CellType.LOCAL_DATE:
#if NET8_0_OR_GREATER
                    if (EvaluationResult is DateOnly dOnly)
                    {
                        cell.SetCellValue(dOnly.ToDateTime(TimeOnly.MinValue));
                    }
                    else
#endif
                    if (EvaluationResult is DateTime ldt)
                    {
                        cell.SetCellValue(ldt);
                    }
                    break;
                case CellType.LOCAL_TIME:
                    if (EvaluationResult is TimeSpan ts)
                    {
                        cell.SetCellValue(DateTime.Today.Add(ts));
                    }
#if NET8_0_OR_GREATER
                    else if (EvaluationResult is TimeOnly tOnly)
                    {
                        cell.SetCellValue(DateTime.Today.Add(tOnly.ToTimeSpan()));
                    }
#endif
                    break;
                case CellType.LOCAL_DATETIME:
                    if (EvaluationResult is DateTime localDt)
                    {
                        cell.SetCellValue(localDt);
                    }
                    break;
                case CellType.ZONED_DATETIME:
                    if (EvaluationResult is DateTimeOffset dto)
                    {
                        cell.SetCellValue(dto.LocalDateTime);
                    }
                    break;
                case CellType.INSTANT:
                    if (EvaluationResult is DateTimeOffset inst)
                    {
                        cell.SetCellValue(inst.LocalDateTime);
                    }
                    break;
                case CellType.NUMBER:
                    cell.SetCellValue(Convert.ToDouble(EvaluationResult));
                    break;
                case CellType.FORMULA:
                    UpdateFormulaCellContents(cell);
                    break;
                case CellType.ERROR:
                    cell.SetCellErrorValue(Convert.ToByte(EvaluationResult));
                    break;
                case CellType.BLANK:
                    cell.SetBlank();
                    break;
            }
        }

        private void UpdateStringCellContents(ICell cell)
        {
            if (EvaluationResult is byte[])
            {
                return;
            }
            string result = EvaluationResult?.ToString() ?? string.Empty;
            if (CellValue != null && CellValue.Equals(result) && _richTextString != null &&
                string.Equals(_richTextString.String, result, StringComparison.Ordinal))
            {
                cell.SetCellValue(_richTextString);
            }
            else
            {
                cell.SetCellValue(result);
            }
        }

        private void UpdateFormulaCellContents(ICell cell)
        {
            string? formulaStr = EvaluationResult?.ToString();
            if (formulaStr == null) return;
            try
            {
                if (FormulaContainsJointedCellRef(formulaStr))
                {
                    cell.SetCellValue(formulaStr);
                }
                else
                {
                    cell.SetCellFormula(formulaStr);
                    ClearCellValue(cell);
                }
            }
            catch (FormulaParseException e)
            {
                try
                {
                    Transformer?.Logger.Warn(e, $"Failed to set cell formula {formulaStr} for cell {this}");
                    cell.SetCellValue(formulaStr);
                }
                catch (Exception ex)
                {
                    Transformer?.Logger.Error(ex, $"Failed to convert formula to string for cell {this}");
                }
            }
        }

        private static readonly MethodInfo? GetCtCellMethod =
            typeof(XSSFCell).GetMethod("GetCTCell", BindingFlags.Instance | BindingFlags.NonPublic | BindingFlags.Public);

        protected virtual void ClearCellValue(ICell poiCell)
        {
            if (poiCell is XSSFCell xcell && GetCtCellMethod?.Invoke(xcell, null) is CT_Cell cell && cell.IsSetV())
            {
                cell.unsetV();
            }
        }

        private static void UpdateCellStyle(ICell cell, ICellStyle? cellStyle)
        {
            if (cellStyle != null)
            {
                cell.CellStyle = cellStyle;
            }
        }
    }
}
