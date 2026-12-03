using System;
using System.Globalization;
using System.Text;
using System.Text.RegularExpressions;
using Jxls.Common;

namespace Jxls.Util
{
    public static class CellRefUtil
    {
        private const char Delimiter = '\'';
        private static readonly Regex CellRefPattern = new(@"^([A-Za-z]+)([0-9]+)$", RegexOptions.Compiled);
        public const char SheetNameDelimiter = '!';
        private const char CellDelimiter = ':';
        public const char AbsoluteReferenceMarker = '$';
        private const char SpecialNameDelimiter = '\'';

        public static string ConvertNumToColString(int col)
        {
            var colRef = string.Empty;
            int excelColNum = col + 1;
            int colRemain = excelColNum;
            while (colRemain > 0)
            {
                int thisPart = colRemain % 26;
                if (thisPart == 0)
                {
                    thisPart = 26;
                }
                colRemain = (colRemain - thisPart) / 26;
                char colChar = (char)(thisPart + 64);
                colRef = colChar + colRef;
            }
            return colRef;
        }

        public static void AppendFormat(StringBuilder outSb, string rawSheetName)
        {
            bool needsQuotes = NeedsDelimiting(rawSheetName);
            if (needsQuotes)
            {
                outSb.Append(Delimiter);
                AppendAndEscape(outSb, rawSheetName);
                outSb.Append(Delimiter);
            }
            else
            {
                outSb.Append(rawSheetName);
            }
        }

        internal static void AppendAndEscape(StringBuilder sb, string rawSheetName)
        {
            for (int i = 0; i < rawSheetName.Length; i++)
            {
                char ch = rawSheetName[i];
                if (ch == Delimiter)
                {
                    sb.Append(Delimiter);
                }
                sb.Append(ch);
            }
        }

        internal static bool NeedsDelimiting(string rawSheetName)
        {
            int len = rawSheetName.Length;
            if (len < 1)
            {
                throw new ArgumentException("rawSheetName must not be empty");
            }
            if (char.IsDigit(rawSheetName[0]))
            {
                return true;
            }
            for (int i = 0; i < len; i++)
            {
                if (IsSpecialChar(rawSheetName[i]))
                {
                    return true;
                }
            }
            if (char.IsLetter(rawSheetName[0]) && char.IsDigit(rawSheetName[len - 1])
                && NameLooksLikePlainCellReference(rawSheetName))
            {
                return true;
            }
            return NameLooksLikeBooleanLiteral(rawSheetName);
        }

        internal static bool NameLooksLikePlainCellReference(string rawSheetName)
        {
            var matcher = CellRefPattern.Match(rawSheetName);
            if (!matcher.Success)
            {
                return false;
            }
            string lettersPrefix = matcher.Groups[1].Value;
            string numbersSuffix = matcher.Groups[2].Value;
            return CellReferenceIsWithinRange(lettersPrefix, numbersSuffix);
        }

        private static bool CellReferenceIsWithinRange(string lettersPrefix, string numbersSuffix)
            => CellReferenceIsWithinRange(lettersPrefix, numbersSuffix, 0x0100, 0x10000);

        public static booleanResult CellReferenceIsWithinRangeHelper(string colStr, string rowStr, int lastColumnIndex, int lastRowIndex)
            => new booleanResult(CellReferenceIsWithinRange(colStr, rowStr, lastColumnIndex, lastRowIndex));

        public readonly struct booleanResult { public bool Value { get; } public booleanResult(bool v) => Value = v; }

        public static bool CellReferenceIsWithinRange(string colStr, string rowStr, int lastColumnIndex, int lastRowIndex)
        {
            if (!IsColumnWithinRange(colStr, lastColumnIndex))
            {
                return false;
            }
            return IsRowWithinRange(rowStr, lastRowIndex);
        }

        public static bool IsColumnWithinRange(string colStr, int lastColumnIndex)
        {
            string lastCol = ConvertNumToColString(lastColumnIndex);
            int lastColLength = lastCol.Length;
            int numberOfLetters = colStr.Length;
            if (numberOfLetters > lastColLength)
            {
                return false;
            }
            return !(numberOfLetters == lastColLength && string.Compare(colStr.ToUpperInvariant(), lastCol, StringComparison.Ordinal) > 0);
        }

        public static bool IsRowWithinRange(string rowStr, int lastRowIndex)
        {
            int rowNum = int.Parse(rowStr, CultureInfo.InvariantCulture);
            if (rowNum < 0)
            {
                throw new ArgumentException("Value of rowStr must be 0 or greater.\n" + rowNum);
            }
            if (rowNum == 0)
            {
                return false;
            }
            return rowNum <= lastRowIndex;
        }

        internal static bool NameLooksLikeBooleanLiteral(string rawSheetName)
        {
            return rawSheetName[0] switch
            {
                'T' or 't' => string.Equals("TRUE", rawSheetName, StringComparison.OrdinalIgnoreCase),
                'F' or 'f' => string.Equals("FALSE", rawSheetName, StringComparison.OrdinalIgnoreCase),
                _ => false
            };
        }

        internal static bool IsSpecialChar(char ch)
        {
            if (char.IsLetterOrDigit(ch))
            {
                return false;
            }
            switch (ch)
            {
                case '.':
                case '_':
                    return false;
                case '\n':
                case '\r':
                case '\t':
                    throw new JxlsException($"Illegal character (0x{((int)ch):x}) found in sheet name");
                default:
                    return true;
            }
        }

        public static int ConvertColStringToIndex(string refStr)
        {
            int pos = 0;
            int retval = 0;
            for (int k = refStr.Length - 1; k >= 0; k--)
            {
                char thechar = char.ToUpperInvariant(refStr[k]);
                if (thechar == AbsoluteReferenceMarker)
                {
                    if (k != 0)
                    {
                        throw new ArgumentException($"Bad col ref format '{refStr}'");
                    }
                    break;
                }
                int shift = (int)Math.Pow(26, pos);
                retval += (thechar - 'A' + 1) * shift;
                pos++;
            }
            return retval - 1;
        }

        public static string?[] SeparateRefParts(string reference)
        {
            int plingPos = reference.LastIndexOf(SheetNameDelimiter);
            string? sheetName = ParseSheetName(reference, plingPos);
            int start = plingPos + 1;
            int length = reference.Length;
            int loc = start;
            if (loc < length && reference[loc] == AbsoluteReferenceMarker)
            {
                loc++;
            }
            for (; loc < length; loc++)
            {
                char ch = reference[loc];
                if (char.IsDigit(ch) || ch == AbsoluteReferenceMarker)
                {
                    break;
                }
            }
            return new[]
            {
                sheetName,
                reference.Substring(start, loc - start),
                reference.Substring(loc)
            };
        }

        public static string? ParseSheetName(string reference, int indexOfSheetNameDelimiter)
        {
            if (indexOfSheetNameDelimiter < 0)
            {
                return null;
            }
            bool isQuoted = reference[0] == SpecialNameDelimiter;
            if (!isQuoted)
            {
                return reference.Substring(0, indexOfSheetNameDelimiter);
            }
            int lastQuotePos = indexOfSheetNameDelimiter - 1;
            if (reference[lastQuotePos] != SpecialNameDelimiter)
            {
                throw new JxlsException("Mismatched quotes: " + reference);
            }
            var sb = new StringBuilder(indexOfSheetNameDelimiter);
            for (int i = 1; i < lastQuotePos; i++)
            {
                char ch = reference[i];
                if (ch != SpecialNameDelimiter)
                {
                    sb.Append(ch);
                    continue;
                }
                if (i < lastQuotePos && reference[i + 1] == SpecialNameDelimiter)
                {
                    i++;
                    sb.Append(ch);
                    continue;
                }
                throw new JxlsException("Bad sheet name quote escaping: " + reference);
            }
            return sb.ToString();
        }

        public static string[] SeparateAreaRefs(string reference)
        {
            int len = reference.Length;
            int delimiterPos = -1;
            bool insideDelimitedName = false;
            for (int i = 0; i < len; i++)
            {
                switch (reference[i])
                {
                    case CellDelimiter:
                        if (!insideDelimitedName)
                        {
                            if (delimiterPos >= 0)
                            {
                                throw new ArgumentException($"More than one cell delimiter '{CellDelimiter}' appears in area reference '{reference}'");
                            }
                            delimiterPos = i;
                        }
                        continue;
                    case SpecialNameDelimiter:
                        break;
                    default:
                        continue;
                }

                if (!insideDelimitedName)
                {
                    insideDelimitedName = true;
                    continue;
                }

                if (i >= len - 1)
                {
                    throw new ArgumentException($"Area reference '{reference}' ends with special name delimiter '{SpecialNameDelimiter}'");
                }
                if (reference[i + 1] == SpecialNameDelimiter)
                {
                    i++;
                }
                else
                {
                    insideDelimitedName = false;
                }
            }

            if (delimiterPos < 0)
            {
                return new[] { reference };
            }

            string partA = reference.Substring(0, delimiterPos);
            string partB = reference.Substring(delimiterPos + 1);
            if (partB.IndexOf(SheetNameDelimiter) >= 0)
            {
                throw new JxlsException($"Unexpected {SheetNameDelimiter} in second cell reference of '{reference}'");
            }

            int plingPos = partA.LastIndexOf(SheetNameDelimiter);
            if (plingPos < 0)
            {
                return new[] { partA, partB };
            }

            string sheetName = partA.Substring(0, plingPos + 1);
            return new[] { partA, sheetName + partB };
        }

        public static bool IsPlainColumn(string refPart)
        {
            for (int i = refPart.Length - 1; i >= 0; i--)
            {
                char ch = refPart[i];
                if (ch == '$' && i == 0)
                {
                    continue;
                }
                if (ch < 'A' || ch > 'Z')
                {
                    return false;
                }
            }
            return true;
        }
    }
}
