using System;
using System.Collections.Generic;
using System.Text;
using Jxls.Common;

namespace Jxls.Npoi.Barcodes.Encoders
{
    /// <summary>
    /// Pure-managed ISO/IEC 16022 ECC200 DataMatrix 2D barcode encoder supporting square symbols
    /// from 10x10 up to 36x36 with Reed-Solomon GF(256) error correction and standard L-finder/clock borders.
    /// </summary>
    internal static class DataMatrixEncoder
    {
        private readonly struct SymbolSize
        {
            public readonly int Size;
            public readonly int DataCodewords;
            public readonly int EcCodewords;

            public SymbolSize(int size, int dataCodewords, int ecCodewords)
            {
                Size = size;
                DataCodewords = dataCodewords;
                EcCodewords = ecCodewords;
            }
        }

        private static readonly SymbolSize[] SquareSizes =
        {
            new(10, 3, 5),
            new(12, 5, 7),
            new(14, 8, 10),
            new(16, 12, 12),
            new(18, 18, 14),
            new(20, 22, 18),
            new(22, 30, 20),
            new(24, 36, 24),
            new(26, 44, 28),
            new(32, 62, 36),
            new(36, 86, 42)
        };

        public static bool[,] Encode(string payload)
        {
            byte[] asciiBytes = Encoding.ASCII.GetBytes(payload);
            var codewords = new List<byte>(asciiBytes.Length + 8);

            // Standard ECC200 ASCII encodation (digit pairs compressed to 130 + pair)
            int i = 0;
            while (i < asciiBytes.Length)
            {
                if (i + 1 < asciiBytes.Length &&
                    asciiBytes[i] >= '0' && asciiBytes[i] <= '9' &&
                    asciiBytes[i + 1] >= '0' && asciiBytes[i + 1] <= '9')
                {
                    int pair = ((asciiBytes[i] - '0') * 10) + (asciiBytes[i + 1] - '0');
                    codewords.Add((byte)(130 + pair));
                    i += 2;
                }
                else
                {
                    byte b = asciiBytes[i++];
                    codewords.Add((byte)(b + 1));
                }
            }

            SymbolSize chosen = default;
            bool found = false;
            foreach (var sz in SquareSizes)
            {
                if (codewords.Count <= sz.DataCodewords)
                {
                    chosen = sz;
                    found = true;
                    break;
                }
            }
            if (!found)
            {
                throw new JxlsException($"DataMatrix payload too long ({codewords.Count} codewords; max supported is 86).");
            }

            // Pad to capacity using standard ECC200 129 + randomized 253-state pad
            if (codewords.Count < chosen.DataCodewords)
            {
                codewords.Add(129);
                while (codewords.Count < chosen.DataCodewords)
                {
                    int pos = codewords.Count + 1;
                    int r = ((149 * pos) % 253) + 1;
                    int pad = 129 + r;
                    codewords.Add((byte)(pad <= 254 ? pad : pad - 254));
                }
            }

            byte[] ec = ComputeReedSolomon(codewords.ToArray(), chosen.EcCodewords);
            var allCodewords = new byte[codewords.Count + ec.Length];
            codewords.CopyTo(allCodewords, 0);
            Array.Copy(ec, 0, allCodewords, codewords.Count, ec.Length);

            int dataDim = chosen.Size - 2;
            bool[,] dataGrid = PlaceModules(allCodewords, dataDim, dataDim);

            // Compose final matrix with L-finder (left & bottom solid) and alternating clock (top & right)
            int dim = chosen.Size;
            var matrix = new bool[dim, dim];
            for (int c = 0; c < dim; c++)
            {
                matrix[0, c] = (c % 2 == 0); // Top clock
                matrix[dim - 1, c] = true;   // Bottom solid L-finder
            }
            for (int r = 0; r < dim; r++)
            {
                matrix[r, 0] = true;                           // Left solid L-finder
                matrix[r, dim - 1] = ((dim - 1 - r) % 2 == 0); // Right clock
            }

            for (int r = 0; r < dataDim; r++)
            {
                for (int c = 0; c < dataDim; c++)
                {
                    matrix[r + 1, c + 1] = dataGrid[r, c];
                }
            }

            return matrix;
        }

        private static bool[,] PlaceModules(byte[] codewords, int numRows, int numCols)
        {
            var bits = new int[numRows, numCols];
            for (int r = 0; r < numRows; r++)
                for (int c = 0; c < numCols; c++)
                    bits[r, c] = -1;

            int pos = 0;
            int row = 4, col = 0;

            void Module(int r, int c, byte cw, int bit)
            {
                if (r < 0) { r += numRows; c += 4 - ((numRows + 4) % 8); }
                if (c < 0) { c += numCols; r += 4 - ((numCols + 4) % 8); }
                if (r >= 0 && r < numRows && c >= 0 && c < numCols)
                {
                    bits[r, c] = (cw >> (8 - bit)) & 1;
                }
            }

            void Utah(int r, int c, byte cw)
            {
                Module(r - 2, c - 2, cw, 1);
                Module(r - 2, c - 1, cw, 2);
                Module(r - 1, c - 2, cw, 3);
                Module(r - 1, c - 1, cw, 4);
                Module(r - 1, c, cw, 5);
                Module(r, c - 2, cw, 6);
                Module(r, c - 1, cw, 7);
                Module(r, c, cw, 8);
            }

            do
            {
                if (row == numRows && col == 0 && pos < codewords.Length)
                {
                    byte cw = codewords[pos++];
                    Module(numRows - 1, 0, cw, 1); Module(numRows - 1, 1, cw, 2); Module(numRows - 1, 2, cw, 3);
                    Module(0, numCols - 2, cw, 4); Module(0, numCols - 1, cw, 5);
                    Module(1, numCols - 1, cw, 6); Module(2, numCols - 1, cw, 7); Module(3, numCols - 1, cw, 8);
                }
                else if (row == numRows - 2 && col == 0 && (numCols % 4) != 0 && pos < codewords.Length)
                {
                    byte cw = codewords[pos++];
                    Module(numRows - 3, 0, cw, 1); Module(numRows - 2, 0, cw, 2); Module(numRows - 1, 0, cw, 3);
                    Module(0, numCols - 4, cw, 4); Module(0, numCols - 3, cw, 5); Module(0, numCols - 2, cw, 6);
                    Module(0, numCols - 1, cw, 7); Module(1, numCols - 1, cw, 8);
                }
                else if (row == numRows - 2 && col == 0 && (numCols % 8) == 4 && pos < codewords.Length)
                {
                    byte cw = codewords[pos++];
                    Module(numRows - 3, 0, cw, 1); Module(numRows - 2, 0, cw, 2); Module(numRows - 1, 0, cw, 3);
                    Module(0, numCols - 2, cw, 4); Module(0, numCols - 1, cw, 5);
                    Module(1, numCols - 1, cw, 6); Module(2, numCols - 1, cw, 7); Module(3, numCols - 1, cw, 8);
                }
                else if (row == numRows + 4 && col == 2 && (numCols % 8) == 0 && pos < codewords.Length)
                {
                    byte cw = codewords[pos++];
                    Module(numRows - 1, 0, cw, 1); Module(numRows - 1, numCols - 1, cw, 2);
                    Module(0, numCols - 3, cw, 3); Module(0, numCols - 2, cw, 4); Module(0, numCols - 1, cw, 5);
                    Module(1, numCols - 3, cw, 6); Module(1, numCols - 2, cw, 7); Module(1, numCols - 1, cw, 8);
                }

                do
                {
                    if (row < numRows && col >= 0 && bits[row, col] < 0 && pos < codewords.Length)
                    {
                        Utah(row, col, codewords[pos++]);
                    }
                    row -= 2;
                    col += 2;
                } while (row >= 0 && col < numCols);
                row += 1;
                col += 3;

                do
                {
                    if (row >= 0 && col < numCols && bits[row, col] < 0 && pos < codewords.Length)
                    {
                        Utah(row, col, codewords[pos++]);
                    }
                    row += 2;
                    col -= 2;
                } while (row < numRows && col >= 0);
                row += 3;
                col += 1;
            } while (row < numRows || col < numCols);

            // Fixed corner pattern if bottom-right is untouched
            if (bits[numRows - 1, numCols - 1] < 0)
            {
                bits[numRows - 1, numCols - 1] = 1;
                bits[numRows - 2, numCols - 2] = 1;
            }

            var grid = new bool[numRows, numCols];
            for (int r = 0; r < numRows; r++)
                for (int c = 0; c < numCols; c++)
                    grid[r, c] = bits[r, c] == 1;
            return grid;
        }

        private static byte[] ComputeReedSolomon(byte[] data, int ecCount)
        {
            // GF(256) with primitive polynomial 0x12D (301) for DataMatrix ECC200
            var exp = new int[512];
            var log = new int[256];
            int x = 1;
            for (int i = 0; i < 255; i++)
            {
                exp[i] = x;
                log[x] = i;
                x <<= 1;
                if ((x & 0x100) != 0) x ^= 0x12D;
            }
            for (int i = 255; i < 512; i++) exp[i] = exp[i - 255];

            int Mul(int a, int b) => (a == 0 || b == 0) ? 0 : exp[log[a] + log[b]];

            var gen = new int[ecCount + 1];
            gen[0] = 1;
            for (int i = 1; i <= ecCount; i++)
            {
                gen[i] = 1;
                for (int j = i - 1; j >= 1; j--)
                {
                    gen[j] = gen[j - 1] ^ Mul(gen[j], exp[i]);
                }
                gen[0] = Mul(gen[0], exp[i]);
            }

            var ec = new byte[ecCount];
            for (int i = 0; i < data.Length; i++)
            {
                int feedback = data[i] ^ ec[0];
                for (int j = 0; j < ecCount - 1; j++)
                {
                    ec[j] = (byte)(ec[j + 1] ^ Mul(feedback, gen[ecCount - 1 - j]));
                }
                ec[ecCount - 1] = (byte)Mul(feedback, gen[0]);
            }
            return ec;
        }
    }
}
