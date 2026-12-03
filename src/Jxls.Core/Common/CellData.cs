using System;
using System.Collections.Generic;
using System.Text.RegularExpressions;
using Jxls.Area;
using Jxls.Builder.Xls;
using Jxls.Formula;
using Jxls.Transform;

namespace Jxls.Common
{
    public class CellData : IEquatable<CellData>
    {
        private const string UserFormulaPrefix = "$[";
        private const string UserFormulaSuffix = "]";
        private const string AttrPrefix = "(";
        private const string AttrSuffix = ")";
        public static readonly string JxParamsPrefix = XlsCommentAreaBuilder.CommandPrefix + "params";

        private const string AttrRegex = "\\s*\\w+\\s*=\\s*([\"|'\u201C\u201D\u201E\u201F\u2033\u2036\u2018\u2019\u201A\u201B\u2032\u2035])(?:(?!\\1).)*\\1";
        private static readonly Regex AttrRegexPattern = new(AttrRegex, RegexOptions.Compiled);
        private const string FormulaStrategyParam = "formulaStrategy";
        private const string DefaultValueParam = "defaultValue";

        public enum CellType
        {
            STRING,
            NUMBER,
            BOOLEAN,
            DATE,
            LOCAL_DATE,
            LOCAL_TIME,
            LOCAL_DATETIME,
            ZONED_DATETIME,
            INSTANT,
            FORMULA,
            BLANK,
            ERROR
        }

        public enum FormulaStrategy
        {
            DEFAULT,
            BY_COLUMN,
            BY_ROW
        }

        public IDictionary<string, string>? AttrMap { get; set; }
        public CellRef CellRef { get; protected set; }
        public object? CellValue { get; set; }
        public CellType Type { get; set; }
        public string? CellComment { get; set; }
        public string? Formula { get; set; }
        public object? EvaluationResult { get; set; }
        public CellType TargetCellType { get; protected set; }
        public FormulaStrategy Strategy { get; set; } = FormulaStrategy.DEFAULT;
        public string? DefaultValue { get; set; }
        public XlsArea? Area { get; set; }
        public List<CellRef> TargetPos { get; } = new();
        public List<AreaRef> TargetParentAreaRef { get; } = new();
        public ITransformer? Transformer { get; set; }
        public List<string> EvaluatedFormulas { get; set; } = new();

        public CellData(CellRef cellRef)
        {
            CellRef = cellRef;
        }

        public CellData(string? sheetName, int row, int col, CellType cellType, object? cellValue)
            : this(new CellRef(sheetName, row, col), cellType, cellValue)
        {
        }

        public CellData(CellRef cellRef, CellType cellType, object? cellValue)
        {
            CellRef = cellRef;
            Type = cellType;
            CellValue = cellValue;
            UpdateFormulaValue();
        }

        public CellData(string? sheetName, int row, int col)
            : this(sheetName, row, col, CellType.BLANK, null)
        {
        }

        protected void UpdateFormulaValue()
        {
            if (Type == CellType.FORMULA)
            {
                Formula = CellValue != null ? CellValue.ToString() : string.Empty;
            }
            else if (Type == CellType.STRING && CellValue != null && IsUserFormula(CellValue.ToString()!))
            {
                string s = CellValue.ToString()!;
                Formula = s.Substring(2, s.Length - 3);
            }
        }

        protected bool IsJxlsParamsComment(string cellComment)
            => cellComment.Trim().StartsWith(JxParamsPrefix, StringComparison.Ordinal);

        public string? SheetName => CellRef.SheetName;
        public int Row => CellRef.Row;
        public int Col => CellRef.Col;

        public bool IsFormulaCell => Formula != null;

        public bool IsParameterizedFormulaCell
            => IsFormulaCell && CellValue != null && IsUserFormula(CellValue.ToString()!);

        public bool IsJointedFormulaCell
            => IsParameterizedFormulaCell && CellValue != null && FormulaContainsJointedCellRef(CellValue.ToString()!);

        protected bool FormulaContainsJointedCellRef(string formula)
            => AbstractFormulaProcessor.RegexJointedCellRefPattern.IsMatch(formula);

        public bool AddTargetPos(CellRef cellRef)
        {
            TargetPos.Add(cellRef);
            return true;
        }

        public void AddTargetParentAreaRef(AreaRef areaRef)
            => TargetParentAreaRef.Add(areaRef);

        public void ResetTargetPos()
        {
            TargetPos.Clear();
            TargetParentAreaRef.Clear();
        }

        public virtual object? Evaluate(IContext context)
        {
            TargetCellType = Type;
            if (Type == CellType.STRING && CellValue != null)
            {
                string strValue = CellValue.ToString() ?? string.Empty;
                if (IsUserFormula(strValue))
                {
                    string formulaStr = strValue.Substring(
                        UserFormulaPrefix.Length,
                        strValue.Length - UserFormulaPrefix.Length - UserFormulaSuffix.Length);
                    EvaluateExpression(formulaStr, context);
                    if (EvaluationResult != null)
                    {
                        TargetCellType = CellType.FORMULA;
                        Formula = EvaluationResult.ToString();
                        if (Formula != null)
                        {
                            EvaluatedFormulas.Add(Formula);
                        }
                    }
                }
                else
                {
                    EvaluateExpression(strValue, context);
                }
                if (EvaluationResult == null)
                {
                    TargetCellType = CellType.BLANK;
                }
            }
            return EvaluationResult;
        }

        private static bool IsUserFormula(string str)
            => str.StartsWith(UserFormulaPrefix, StringComparison.Ordinal)
               && str.EndsWith(UserFormulaSuffix, StringComparison.Ordinal);

        private void EvaluateExpression(string expression, IContext context)
        {
            var er = context.EvaluateRawExpression(expression);
            if (er != null)
            {
                EvaluationResult = er.Result;
                if (er.IsSetTargetCellType)
                {
                    SetTargetCellType();
                }
            }
        }

        private void SetTargetCellType()
        {
            switch (EvaluationResult)
            {
                case sbyte or byte or short or ushort or int or uint or long or ulong or float or double or decimal:
                    TargetCellType = CellType.NUMBER;
                    break;
                case bool:
                    TargetCellType = CellType.BOOLEAN;
                    break;
                case DateTime:
                    TargetCellType = CellType.DATE;
                    break;
                case DateTimeOffset:
                    TargetCellType = CellType.ZONED_DATETIME;
                    break;
                case TimeSpan:
                    TargetCellType = CellType.LOCAL_TIME;
                    break;
#if NET8_0_OR_GREATER
                case DateOnly:
                    TargetCellType = CellType.LOCAL_DATE;
                    break;
                case TimeOnly:
                    TargetCellType = CellType.LOCAL_TIME;
                    break;
#endif
            }
        }

        public void ProcessJxlsParams(string cellComment)
        {
            int nameEndIndex = cellComment.IndexOf(AttrPrefix, JxParamsPrefix.Length, StringComparison.Ordinal);
            if (nameEndIndex < 0)
            {
                throw new JxlsCommentException($"Failed to parse jxls params '{cellComment}' at {CellRef.CellName}. Expected '{AttrPrefix}' symbol.");
            }
            AttrMap = BuildAttrMap(cellComment, nameEndIndex);
            if (AttrMap.TryGetValue(FormulaStrategyParam, out var strategyVal))
            {
                InitFormulaStrategy(strategyVal);
            }
            if (AttrMap.TryGetValue(DefaultValueParam, out var defaultVal))
            {
                DefaultValue = defaultVal;
            }
        }

        private IDictionary<string, string> BuildAttrMap(string paramsLine, int nameEndIndex)
        {
            int paramsEndIndex = paramsLine.LastIndexOf(AttrSuffix, StringComparison.Ordinal);
            if (paramsEndIndex < 0)
            {
                throw new JxlsCommentException($"Failed to parse params line '{paramsLine}' at {CellRef.CellName}. Expected '{AttrSuffix}' symbol.");
            }
            string attrString = paramsLine.Substring(nameEndIndex + 1, paramsEndIndex - nameEndIndex - 1).Trim();
            return ParseCommandAttributes(attrString);
        }

        private static IDictionary<string, string> ParseCommandAttributes(string attrString)
        {
            var attrMap = new Dictionary<string, string>(StringComparer.Ordinal);
            foreach (Match match in AttrRegexPattern.Matches(attrString))
            {
                string attrData = match.Value;
                int attrNameEndIndex = attrData.IndexOf('=');
                string attrName = attrData.Substring(0, attrNameEndIndex).Trim();
                string attrValuePart = attrData.Substring(attrNameEndIndex + 1).Trim();
                string attrValue = attrValuePart.Substring(1, attrValuePart.Length - 2);
                attrMap[attrName] = attrValue;
            }
            return attrMap;
        }

        private void InitFormulaStrategy(string formulaStrategyValue)
        {
            if (Enum.TryParse<FormulaStrategy>(formulaStrategyValue, ignoreCase: false, out var parsed))
            {
                Strategy = parsed;
            }
            else
            {
                throw new JxlsException($"Cannot parse formula strategy value at {CellRef.CellName}");
            }
        }

        public override string ToString()
            => $"CellData{{{CellRef}, cellType={Type}, cellValue={CellValue}}}";

        public bool Equals(CellData? other)
        {
            if (other is null) return false;
            if (ReferenceEquals(this, other)) return true;
            return Type == other.Type && Equals(CellValue, other.CellValue) && Equals(CellRef, other.CellRef);
        }

        public override bool Equals(object? obj) => obj is CellData other && Equals(other);

        public override int GetHashCode()
        {
            unchecked
            {
                int result = CellRef != null ? CellRef.GetHashCode() : 0;
                result = 31 * result + (CellValue != null ? CellValue.GetHashCode() : 0);
                result = 31 * result + Type.GetHashCode();
                return result;
            }
        }
    }
}
