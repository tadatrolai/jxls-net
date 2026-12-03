using System;
using System.Globalization;
using System.Text;
using Jxls.Util;

namespace Jxls.Common
{
    public class CellRef : IComparable<CellRef>, IEquatable<CellRef>
    {
        public static readonly CellRef None = new("NONE", -1, -1);

        public int Col { get; set; }
        public int Row { get; set; }
        public string? SheetName { get; set; }
        public bool IsColAbs { get; set; }
        public bool IsRowAbs { get; set; }
        public bool IgnoreSheetNameInFormat { get; set; }

        public CellRef(string? sheetName, int row, int col)
        {
            SheetName = sheetName;
            Row = row;
            Col = col;
        }

        public CellRef(int row, int col) : this(null, row, col) { }

        public CellRef(CellRef cellRef) : this(cellRef.SheetName, cellRef.Row, cellRef.Col)
        {
            IsColAbs = cellRef.IsColAbs;
            IsRowAbs = cellRef.IsRowAbs;
            IgnoreSheetNameInFormat = cellRef.IgnoreSheetNameInFormat;
        }

        public CellRef(string cellRef)
        {
            if (cellRef.EndsWith("#REF!", StringComparison.Ordinal))
            {
                throw new ArgumentException("Cell reference invalid: " + cellRef);
            }

            string?[] parts = CellRefUtil.SeparateRefParts(cellRef);
            SheetName = parts[0];
            string colRef = parts[1] ?? string.Empty;
            if (colRef.Length < 1)
            {
                throw new ArgumentException($"Invalid formula cell reference: '{cellRef}'");
            }
            IsColAbs = colRef[0] == '$';
            if (IsColAbs)
            {
                colRef = colRef.Substring(1);
            }
            Col = CellRefUtil.ConvertColStringToIndex(colRef);

            string rowRef = parts[2] ?? string.Empty;
            if (rowRef.Length < 1)
            {
                throw new ArgumentException($"Invalid formula cell reference: '{cellRef}'");
            }
            IsRowAbs = rowRef[0] == '$';
            if (IsRowAbs)
            {
                rowRef = rowRef.Substring(1);
            }
            Row = int.Parse(rowRef, CultureInfo.InvariantCulture) - 1;
        }

        public string CellName
        {
            get
            {
                var sb = new StringBuilder(32);
                if (SheetName != null && !IgnoreSheetNameInFormat)
                {
                    CellRefUtil.AppendFormat(sb, SheetName);
                    sb.Append(CellRefUtil.SheetNameDelimiter);
                }
                AppendCellReference(sb);
                return sb.ToString();
            }
        }

        public string? FormattedSheetName
        {
            get
            {
                if (SheetName == null) return null;
                var sb = new StringBuilder(32);
                CellRefUtil.AppendFormat(sb, SheetName);
                return sb.ToString();
            }
        }

        internal StringBuilder AppendCellReference(StringBuilder sb)
        {
            if (IsColAbs)
            {
                sb.Append(CellRefUtil.AbsoluteReferenceMarker);
            }
            sb.Append(CellRefUtil.ConvertNumToColString(Col));
            if (IsRowAbs)
            {
                sb.Append(CellRefUtil.AbsoluteReferenceMarker);
            }
            sb.Append(Row + 1);
            return sb;
        }

        public bool IsValid => Col >= 0 && Row >= 0;

        public string ToString(bool ignoreSheetName)
        {
            bool current = IgnoreSheetNameInFormat;
            IgnoreSheetNameInFormat = ignoreSheetName;
            string result = CellName;
            IgnoreSheetNameInFormat = current;
            return result;
        }

        public override string ToString() => CellName;

        public bool Equals(CellRef? other)
        {
            if (other is null) return false;
            if (ReferenceEquals(this, other)) return true;
            return Col == other.Col && Row == other.Row && string.Equals(SheetName, other.SheetName, StringComparison.Ordinal);
        }

        public override bool Equals(object? obj) => obj is CellRef other && Equals(other);

        public override int GetHashCode()
        {
            unchecked
            {
                int result = Col;
                result = 31 * result + Row;
                result = 31 * result + (SheetName != null ? StringComparer.Ordinal.GetHashCode(SheetName) : 0);
                return result;
            }
        }

        public int CompareTo(CellRef? that)
        {
            if (that is null) return 1;
            if (ReferenceEquals(this, that)) return 0;
            if (Col < that.Col) return -1;
            if (Col > that.Col) return 1;
            if (Row < that.Row) return -1;
            if (Row > that.Row) return 1;
            return 0;
        }
    }
}
