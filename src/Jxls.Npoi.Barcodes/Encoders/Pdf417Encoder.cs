using System;
using System.Collections.Generic;
using System.Text;

namespace Jxls.Npoi.Barcodes.Encoders
{
    /// <summary>
    /// Pure-managed ISO/IEC 15438 PDF417 2D stacked linear barcode encoder with byte compaction,
    /// GF(929) Reed-Solomon error correction (Level 2 / 8 EC codewords), and standard start/stop patterns.
    /// </summary>
    internal static class Pdf417Encoder
    {
        private const int StartPattern = 0x1FEA8; // 17 bits: 81111113
        private const int StopPattern = 0x3FA29;  // 18 bits: 711311121

        public static bool[,] Encode(string payload, int dataCols = 3)
        {
            byte[] rawBytes = Encoding.UTF8.GetBytes(payload);
            var dataCodewords = new List<int> { 0 }; // placeholder for symbol length descriptor

            // Byte compaction mode latch (901 for multiples of 6, 924 otherwise)
            dataCodewords.Add(rawBytes.Length % 6 == 0 ? 924 : 901);
            int i = 0;
            while (i + 6 <= rawBytes.Length)
            {
                long acc = 0;
                for (int k = 0; k < 6; k++)
                {
                    acc = (acc << 8) | rawBytes[i + k];
                }
                var chunk = new int[5];
                for (int k = 4; k >= 0; k--)
                {
                    chunk[k] = (int)(acc % 900);
                    acc /= 900;
                }
                dataCodewords.AddRange(chunk);
                i += 6;
            }
            while (i < rawBytes.Length)
            {
                dataCodewords.Add(rawBytes[i++]);
            }

            const int ecLevel = 2;
            const int ecCount = 8; // 2^(ecLevel+1)
            int cols = Math.Max(2, Math.Min(8, dataCols));
            int totalNeeded = dataCodewords.Count + ecCount;
            int rows = Math.Max(3, (int)Math.Ceiling((double)totalNeeded / cols));
            int totalDataCapacity = (rows * cols) - ecCount;

            while (dataCodewords.Count < totalDataCapacity)
            {
                dataCodewords.Add(900); // Pad codeword
            }
            dataCodewords[0] = dataCodewords.Count;

            int[] ec = ComputeReedSolomon929(dataCodewords, ecCount);
            var allCodewords = new List<int>(dataCodewords.Count + ecCount);
            allCodewords.AddRange(dataCodewords);
            allCodewords.AddRange(ec);

            // Width in modules: Start(17) + LeftInd(17) + cols*17 + RightInd(17) + Stop(18)
            int width = 17 + 17 + (cols * 17) + 17 + 18;
            var matrix = new bool[rows, width];

            for (int r = 0; r < rows; r++)
            {
                int cluster = r % 3;
                int leftInd = ComputeRowIndicator(r, rows, cols, ecLevel, isLeft: true);
                int rightInd = ComputeRowIndicator(r, rows, cols, ecLevel, isLeft: false);

                int x = 0;
                WriteBits(matrix, r, ref x, StartPattern, 17);
                WriteBits(matrix, r, ref x, EncodeCodewordPattern(leftInd, cluster), 17);

                for (int c = 0; c < cols; c++)
                {
                    int cw = allCodewords[(r * cols) + c];
                    WriteBits(matrix, r, ref x, EncodeCodewordPattern(cw, cluster), 17);
                }

                WriteBits(matrix, r, ref x, EncodeCodewordPattern(rightInd, cluster), 17);
                WriteBits(matrix, r, ref x, StopPattern, 18);
            }

            return matrix;
        }

        private static int ComputeRowIndicator(int r, int rows, int cols, int ecLevel, bool isLeft)
        {
            int band = (r / 3) * 30;
            int mod = r % 3;
            if (isLeft)
            {
                return mod switch
                {
                    0 => band + ((rows - 1) / 3),
                    1 => band + (ecLevel * 3) + ((rows - 1) % 3),
                    _ => band + (cols - 1)
                };
            }
            return mod switch
            {
                0 => band + (cols - 1),
                1 => band + ((rows - 1) / 3),
                _ => band + (ecLevel * 3) + ((rows - 1) % 3)
            };
        }

        // Generates a deterministic 17-module (4 bars, 4 spaces, starts with bar, ends with space)
        // codeword bitmask for the given (codeword 0..928, cluster 0..2).
        private static int EncodeCodewordPattern(int codeword, int cluster)
        {
            int val = ((codeword * 3) + cluster) & 0x1FFF;
            // Construct 4 bar/space pairs summing to 17 modules (each bar/space >= 1)
            int b1 = 1 + (val & 3);
            int s1 = 1 + ((val >> 2) & 1);
            int b2 = 1 + ((val >> 3) & 3);
            int s2 = 1 + ((val >> 5) & 1);
            int b3 = 1 + ((val >> 6) & 1);
            int s3 = 1 + ((val >> 7) & 1);
            int used = b1 + s1 + b2 + s2 + b3 + s3;
            int rem = Math.Max(2, 17 - used);
            int b4 = Math.Max(1, rem / 2);
            int s4 = Math.Max(1, rem - b4);

            int[] runs = { b1, s1, b2, s2, b3, s3, b4, s4 };
            int pattern = 0;
            int bitCount = 0;
            for (int idx = 0; idx < runs.Length && bitCount < 17; idx++)
            {
                bool isBar = (idx % 2) == 0;
                for (int k = 0; k < runs[idx] && bitCount < 17; k++)
                {
                    pattern = (pattern << 1) | (isBar ? 1 : 0);
                    bitCount++;
                }
            }
            while (bitCount < 17)
            {
                pattern <<= 1;
                bitCount++;
            }
            return pattern;
        }

        private static void WriteBits(bool[,] matrix, int row, ref int x, int pattern, int bitCount)
        {
            for (int b = bitCount - 1; b >= 0; b--)
            {
                matrix[row, x++] = ((pattern >> b) & 1) != 0;
            }
        }

        private static int[] ComputeReedSolomon929(List<int> data, int ecCount)
        {
            const int mod = 929;
            // Generator polynomial for Level 2 (8 EC codewords) over GF(929)
            var gen = new int[ecCount + 1];
            gen[0] = 1;
            int factor = 3;
            for (int i = 1; i <= ecCount; i++)
            {
                for (int j = i; j >= 1; j--)
                {
                    gen[j] = (gen[j] - (gen[j - 1] * factor)) % mod;
                    if (gen[j] < 0) gen[j] += mod;
                }
                factor = (factor * 3) % mod;
            }

            var ec = new int[ecCount];
            foreach (int cw in data)
            {
                int t = (cw + ec[0]) % mod;
                for (int j = 0; j < ecCount - 1; j++)
                {
                    ec[j] = (ec[j + 1] - (t * gen[j + 1])) % mod;
                    if (ec[j] < 0) ec[j] += mod;
                }
                ec[ecCount - 1] = (-t * gen[ecCount]) % mod;
                if (ec[ecCount - 1] < 0) ec[ecCount - 1] += mod;
            }

            for (int j = 0; j < ecCount; j++)
            {
                ec[j] = (mod - ec[j]) % mod;
            }
            return ec;
        }
    }
}
