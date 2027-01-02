using System;
using System.Collections.Generic;
using Jxls.Common;

namespace Jxls.Npoi.Barcodes.Encoders
{
    /// <summary>
    /// Pure-managed ISO/IEC 15420 1D retail barcode encoders for <c>EAN-13</c> and <c>UPC-A</c>
    /// with strict Modulo-10 check-digit validation and auto-computation.
    /// </summary>
    internal static class EanUpcEncoder
    {
        private static readonly string[] LPatterns =
        {
            "0001101", "0011001", "0010011", "0111101", "0100011",
            "0110001", "0101111", "0111011", "0110111", "0001011"
        };

        private static readonly string[] GPatterns =
        {
            "0100111", "0110011", "0011011", "0100001", "0011101",
            "0111001", "0000101", "0010001", "0001001", "0010111"
        };

        private static readonly string[] RPatterns =
        {
            "1110010", "1100110", "1101100", "1000010", "1011100",
            "1001110", "1010000", "1000100", "1001000", "1110100"
        };

        private static readonly string[] Ean13FirstDigitParity =
        {
            "LLLLLL", "LLGLGG", "LLGGLG", "LLGGGL", "LGLLGG",
            "LGGLLG", "LGGGLL", "LGLGLG", "LGLGGL", "LGGLGL"
        };

        public static bool[] EncodeEan13(string payload)
        {
            string digits = NormalizeDigits(payload, "EAN-13");
            if (digits.Length != 12 && digits.Length != 13)
            {
                throw new JxlsException($"EAN-13 requires 12 or 13 digits, got {digits.Length} ('{payload}').");
            }

            int expectedCheck = ComputeEan13CheckDigit(digits.Substring(0, 12));
            if (digits.Length == 13)
            {
                int actualCheck = digits[12] - '0';
                if (actualCheck != expectedCheck)
                {
                    throw new JxlsException($"Invalid EAN-13 check digit for '{digits}': expected {expectedCheck}, got {actualCheck}.");
                }
            }
            else
            {
                digits += (char)('0' + expectedCheck);
            }

            var modules = new List<bool>(95);
            AppendBits(modules, "101"); // Start guard

            int firstDigit = digits[0] - '0';
            string parity = Ean13FirstDigitParity[firstDigit];
            for (int i = 0; i < 6; i++)
            {
                int d = digits[i + 1] - '0';
                AppendBits(modules, parity[i] == 'L' ? LPatterns[d] : GPatterns[d]);
            }

            AppendBits(modules, "01010"); // Center guard

            for (int i = 7; i < 13; i++)
            {
                int d = digits[i] - '0';
                AppendBits(modules, RPatterns[d]);
            }

            AppendBits(modules, "101"); // End guard
            return modules.ToArray();
        }

        public static bool[] EncodeUpcA(string payload)
        {
            string digits = NormalizeDigits(payload, "UPC-A");
            if (digits.Length != 11 && digits.Length != 12)
            {
                throw new JxlsException($"UPC-A requires 11 or 12 digits, got {digits.Length} ('{payload}').");
            }

            int expectedCheck = ComputeUpcACheckDigit(digits.Substring(0, 11));
            if (digits.Length == 12)
            {
                int actualCheck = digits[11] - '0';
                if (actualCheck != expectedCheck)
                {
                    throw new JxlsException($"Invalid UPC-A check digit for '{digits}': expected {expectedCheck}, got {actualCheck}.");
                }
            }
            else
            {
                digits += (char)('0' + expectedCheck);
            }

            // UPC-A is structurally identical to EAN-13 with leading '0'
            return EncodeEan13("0" + digits);
        }

        public static int ComputeEan13CheckDigit(string twelveDigits)
        {
            int sum = 0;
            for (int i = 0; i < 12; i++)
            {
                int d = twelveDigits[i] - '0';
                sum += (i % 2 == 0) ? d : d * 3;
            }
            return (10 - (sum % 10)) % 10;
        }

        public static int ComputeUpcACheckDigit(string elevenDigits)
        {
            int sum = 0;
            for (int i = 0; i < 11; i++)
            {
                int d = elevenDigits[i] - '0';
                sum += (i % 2 == 0) ? d * 3 : d;
            }
            return (10 - (sum % 10)) % 10;
        }

        private static string NormalizeDigits(string payload, string formatName)
        {
            string trimmed = payload.Trim().Replace("-", "").Replace(" ", "");
            foreach (char ch in trimmed)
            {
                if (ch < '0' || ch > '9')
                {
                    throw new JxlsException($"{formatName} payload must contain only digits: '{payload}'.");
                }
            }
            return trimmed;
        }

        private static void AppendBits(List<bool> modules, string bits)
        {
            foreach (char b in bits)
            {
                modules.Add(b == '1');
            }
        }
    }
}
