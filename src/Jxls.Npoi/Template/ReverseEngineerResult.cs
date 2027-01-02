using System.Collections.Generic;

namespace Jxls.Npoi.Template
{
    /// <summary>
    /// Configuration options for <see cref="JxlsTemplateReverseEngineer"/>.
    /// </summary>
    public sealed class ReverseEngineerOptions
    {
        /// <summary>
        /// Target worksheet name. If null or empty, the first worksheet is analyzed.
        /// </summary>
        public string? SheetName { get; set; }

        /// <summary>
        /// Collection variable name used in <c>jx:each(items="...")</c>. Default: <c>"items"</c>.
        /// </summary>
        public string ItemsVariableName { get; set; } = "items";

        /// <summary>
        /// Loop variable name used in <c>jx:each(var="...")</c> and <c>${var.Prop}</c>. Default: <c>"item"</c>.
        /// </summary>
        public string ItemVariableName { get; set; } = "item";

        /// <summary>
        /// Namespace for the generated C# model code. Default: <c>"Generated.Models"</c>.
        /// </summary>
        public string Namespace { get; set; } = "Generated.Models";

        /// <summary>
        /// Class name for each row item in the generated C# model. Default: <c>"ReportItem"</c>.
        /// </summary>
        public string ItemClassName { get; set; } = "ReportItem";
    }

    /// <summary>
    /// Metadata for a single detected table column during reverse-engineering.
    /// </summary>
    public sealed class ReverseEngineeredColumn
    {
        public int ColumnIndex { get; }
        public string HeaderText { get; }
        public string PropertyName { get; }
        public string CSharpType { get; }
        public bool IsFormulaColumn { get; }
        public string? FormulaTemplate { get; }

        public ReverseEngineeredColumn(
            int columnIndex,
            string headerText,
            string propertyName,
            string csharpType,
            bool isFormulaColumn,
            string? formulaTemplate)
        {
            ColumnIndex = columnIndex;
            HeaderText = headerText;
            PropertyName = propertyName;
            CSharpType = csharpType;
            IsFormulaColumn = isFormulaColumn;
            FormulaTemplate = formulaTemplate;
        }
    }

    /// <summary>
    /// Output of <see cref="JxlsTemplateReverseEngineer"/>: a ready-to-use JXLS template (<c>.xlsx</c>),
    /// matching C# POCO model source code, and extracted sample JSON payload.
    /// </summary>
    public sealed class ReverseEngineerResult
    {
        public byte[] TemplateBytes { get; }
        public string CSharpModelCode { get; }
        public string SampleJson { get; }
        public string SheetName { get; }
        public int DetectedHeaderRow { get; }
        public int DetectedDataStartRow { get; }
        public int DetectedDataEndRow { get; }
        public int? DetectedTotalRow { get; }
        public IReadOnlyList<ReverseEngineeredColumn> Columns { get; }

        public ReverseEngineerResult(
            byte[] templateBytes,
            string cSharpModelCode,
            string sampleJson,
            string sheetName,
            int detectedHeaderRow,
            int detectedDataStartRow,
            int detectedDataEndRow,
            int? detectedTotalRow,
            IReadOnlyList<ReverseEngineeredColumn> columns)
        {
            TemplateBytes = templateBytes;
            CSharpModelCode = cSharpModelCode;
            SampleJson = sampleJson;
            SheetName = sheetName;
            DetectedHeaderRow = detectedHeaderRow;
            DetectedDataStartRow = detectedDataStartRow;
            DetectedDataEndRow = detectedDataEndRow;
            DetectedTotalRow = detectedTotalRow;
            Columns = columns;
        }
    }
}
