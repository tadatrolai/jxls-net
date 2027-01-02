using System;
using System.Collections.Generic;
using System.Text.RegularExpressions;

namespace Jxls.Npoi.Reader.Validation
{
    /// <summary>
    /// Expected logical data type for an Excel column in an <see cref="ExcelSchemaContract"/>.
    /// </summary>
    public enum SchemaColumnType
    {
        Any,
        String,
        Integer,
        Decimal,
        Boolean,
        Date
    }

    /// <summary>
    /// Declarative validation contract for an Excel worksheet (similar to commercial ETL schema validators).
    /// Supports required checks, type enforcement, regex patterns, numeric ranges, allowed value lists,
    /// uniqueness constraints, cross-sheet foreign key lookups, and custom predicates.
    /// </summary>
    public sealed class ExcelSchemaContract
    {
        private readonly List<SchemaColumnRuleBuilder> _columns = new();

        /// <summary>Target worksheet name (when null/empty, validates the first worksheet).</summary>
        public string? SheetName { get; }

        /// <summary>0-based row index containing column headers. Defaults to <c>0</c>.</summary>
        public int HeaderRowIndex { get; }

        /// <summary>When <c>true</c>, fails validation if a declared column header is missing from the sheet. Defaults to <c>true</c>.</summary>
        public bool FailOnMissingColumns { get; set; } = true;

        /// <summary>Declared column validation rules.</summary>
        public IReadOnlyList<SchemaColumnRuleBuilder> Columns => _columns;

        public ExcelSchemaContract(string? sheetName = null, int headerRowIndex = 0)
        {
            if (headerRowIndex < 0) throw new ArgumentOutOfRangeException(nameof(headerRowIndex));
            SheetName = sheetName;
            HeaderRowIndex = headerRowIndex;
        }

        /// <summary>
        /// Declares validation rules for the column matching <paramref name="headerName"/> (case-insensitive).
        /// </summary>
        public SchemaColumnRuleBuilder Column(string headerName)
        {
            if (string.IsNullOrWhiteSpace(headerName))
                throw new ArgumentException("Column header name cannot be empty.", nameof(headerName));
            var builder = new SchemaColumnRuleBuilder(this, headerName.Trim());
            _columns.Add(builder);
            return builder;
        }
    }

    /// <summary>
    /// Fluent rule builder for a single column inside <see cref="ExcelSchemaContract"/>.
    /// </summary>
    public sealed class SchemaColumnRuleBuilder
    {
        private readonly ExcelSchemaContract _parent;

        public string HeaderName { get; }
        public bool IsRequired { get; private set; }
        public bool IsUnique { get; private set; }
        public SchemaColumnType DataType { get; private set; } = SchemaColumnType.Any;
        public string? RegexPattern { get; private set; }
        public Regex? CompiledRegex { get; private set; }
        public double? MinValue { get; private set; }
        public double? MaxValue { get; private set; }
        public int? MinLength { get; private set; }
        public int? MaxLength { get; private set; }
        public HashSet<string>? AllowedValuesSet { get; private set; }
        public string? ForeignKeySheet { get; private set; }
        public string? ForeignKeyColumn { get; private set; }
        public int ForeignKeyHeaderRowIndex { get; private set; }
        public Func<string, bool>? CustomPredicate { get; private set; }
        public string? CustomErrorMessage { get; private set; }

        internal SchemaColumnRuleBuilder(ExcelSchemaContract parent, string headerName)
        {
            _parent = parent;
            HeaderName = headerName;
        }

        public SchemaColumnRuleBuilder Required()
        {
            IsRequired = true;
            return this;
        }

        public SchemaColumnRuleBuilder Unique()
        {
            IsUnique = true;
            return this;
        }

        public SchemaColumnRuleBuilder Type(SchemaColumnType type)
        {
            DataType = type;
            return this;
        }

        public SchemaColumnRuleBuilder Integer() => Type(SchemaColumnType.Integer);
        public SchemaColumnRuleBuilder Decimal() => Type(SchemaColumnType.Decimal);
        public SchemaColumnRuleBuilder Boolean() => Type(SchemaColumnType.Boolean);
        public SchemaColumnRuleBuilder Date() => Type(SchemaColumnType.Date);

        public SchemaColumnRuleBuilder Regex(string pattern, RegexOptions options = RegexOptions.Compiled)
        {
            if (string.IsNullOrEmpty(pattern)) throw new ArgumentException("Regex pattern cannot be empty.", nameof(pattern));
            RegexPattern = pattern;
            CompiledRegex = new Regex(pattern, options, TimeSpan.FromSeconds(2));
            return this;
        }

        public SchemaColumnRuleBuilder Range(double min, double max)
        {
            if (min > max) throw new ArgumentException("Range min cannot exceed max.");
            MinValue = min;
            MaxValue = max;
            if (DataType == SchemaColumnType.Any) DataType = SchemaColumnType.Decimal;
            return this;
        }

        public SchemaColumnRuleBuilder Length(int? min = null, int? max = null)
        {
            MinLength = min;
            MaxLength = max;
            return this;
        }

        public SchemaColumnRuleBuilder AllowedValues(params string[] values)
        {
            AllowedValuesSet = new HashSet<string>(values ?? Array.Empty<string>(), StringComparer.OrdinalIgnoreCase);
            return this;
        }

        public SchemaColumnRuleBuilder ForeignKey(string referenceSheetName, string referenceColumnHeader, int referenceHeaderRowIndex = 0)
        {
            if (string.IsNullOrWhiteSpace(referenceSheetName)) throw new ArgumentException("Reference sheet name cannot be empty.", nameof(referenceSheetName));
            if (string.IsNullOrWhiteSpace(referenceColumnHeader)) throw new ArgumentException("Reference column header cannot be empty.", nameof(referenceColumnHeader));
            ForeignKeySheet = referenceSheetName.Trim();
            ForeignKeyColumn = referenceColumnHeader.Trim();
            ForeignKeyHeaderRowIndex = referenceHeaderRowIndex;
            return this;
        }

        public SchemaColumnRuleBuilder Custom(Func<string, bool> predicate, string errorMessage)
        {
            CustomPredicate = predicate ?? throw new ArgumentNullException(nameof(predicate));
            CustomErrorMessage = string.IsNullOrWhiteSpace(errorMessage) ? "Custom validation failed." : errorMessage;
            return this;
        }

        /// <summary>Starts defining rules for the next column on the same contract.</summary>
        public SchemaColumnRuleBuilder Column(string headerName) => _parent.Column(headerName);

        /// <summary>Returns the owning <see cref="ExcelSchemaContract"/>.</summary>
        public ExcelSchemaContract Build() => _parent;
    }

    /// <summary>
    /// Describes a single cell-level or header-level schema violation.
    /// </summary>
    public sealed class SchemaValidationError
    {
        public string SheetName { get; }
        public int RowIndex { get; }
        public int ColumnIndex { get; }
        public string CellAddress { get; }
        public string ColumnName { get; }
        public string Rule { get; }
        public string RawValue { get; }
        public string Message { get; }

        public SchemaValidationError(
            string sheetName,
            int rowIndex,
            int columnIndex,
            string cellAddress,
            string columnName,
            string rule,
            string rawValue,
            string message)
        {
            SheetName = sheetName;
            RowIndex = rowIndex;
            ColumnIndex = columnIndex;
            CellAddress = cellAddress;
            ColumnName = columnName;
            Rule = rule;
            RawValue = rawValue;
            Message = message;
        }

        public override string ToString() => $"[{SheetName}!{CellAddress}] ({ColumnName}/{Rule}): {Message}";
    }

    /// <summary>
    /// Aggregated result of validating a workbook against an <see cref="ExcelSchemaContract"/>.
    /// </summary>
    public sealed class SchemaValidationReport
    {
        public string SheetName { get; }
        public int RowsValidated { get; }
        public IReadOnlyList<SchemaValidationError> Errors { get; }
        public bool IsValid => Errors.Count == 0;

        public SchemaValidationReport(string sheetName, int rowsValidated, IReadOnlyList<SchemaValidationError> errors)
        {
            SheetName = sheetName;
            RowsValidated = rowsValidated;
            Errors = errors;
        }
    }
}
