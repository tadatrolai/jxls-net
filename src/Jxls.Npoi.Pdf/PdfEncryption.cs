using System;
using System.Globalization;
using System.Security.Cryptography;
using System.Text;

namespace Jxls.Npoi.Pdf.Internal
{
    /// <summary>
    /// Pure-managed PDF Standard Security Handler (ISO 32000-1 §7.6.3, V=2, R=3, RC4-128).
    /// Encrypts PDF streams and strings using User/Owner passwords and permission flags with zero native dependencies.
    /// </summary>
    internal sealed class PdfEncryption
    {
        private static readonly byte[] PasswordPadding =
        {
            0x28, 0xBF, 0x4E, 0x5E, 0x4E, 0x75, 0x8A, 0x41,
            0x64, 0x00, 0x4E, 0x56, 0xFF, 0xFA, 0x01, 0x08,
            0x2E, 0x2E, 0x00, 0xB6, 0xD0, 0x68, 0x3E, 0x80,
            0x2F, 0x0C, 0xA9, 0xFE, 0x64, 0x53, 0x69, 0x7A
        };

        public byte[] FileId { get; }
        public byte[] OwnerEntry { get; }
        public byte[] UserEntry { get; }
        public int Permissions { get; }
        private readonly byte[] _fileKey;

        public PdfEncryption(
            string? userPassword,
            string? ownerPassword,
            bool allowPrint,
            bool allowCopy,
            bool allowModify,
            byte[] fileId)
        {
            FileId = fileId ?? throw new ArgumentNullException(nameof(fileId));

            // ISO 32000-1 Table 22 permission bits (bits 1-2 = 0, bits 7-8 = 1, bits 13-32 = 1)
            uint p = 0xFFFFF0C0u;
            if (allowPrint) p |= (1u << 2) | (1u << 11); // bit 3 (print) + bit 12 (high-res print)
            if (allowModify) p |= (1u << 3) | (1u << 5) | (1u << 8) | (1u << 10);
            if (allowCopy) p |= (1u << 4) | (1u << 9);
            Permissions = unchecked((int)p);

            string effectiveUser = userPassword ?? string.Empty;
            string effectiveOwner = string.IsNullOrEmpty(ownerPassword) ? effectiveUser : ownerPassword!;

            OwnerEntry = ComputeOwnerEntry(effectiveUser, effectiveOwner);
            _fileKey = ComputeFileKey(effectiveUser, OwnerEntry, Permissions, FileId);
            UserEntry = ComputeUserEntry(_fileKey, FileId);
        }

        public byte[] EncryptBytes(int objNum, int genNum, byte[] data)
        {
            if (data == null || data.Length == 0) return Array.Empty<byte>();
            byte[] objKey = DeriveObjectKey(objNum, genNum);
            return Rc4(objKey, data);
        }

        public string EncryptAsciiToHex(int objNum, int genNum, string text)
        {
            byte[] raw = Encoding.GetEncoding("ISO-8859-1").GetBytes(text);
            return ToHexString(EncryptBytes(objNum, genNum, raw));
        }

        public string EncryptMetaStringToHex(int objNum, int genNum, string text)
        {
            bool isAscii = true;
            foreach (char c in text)
            {
                if (c < 0x20 || c > 0x7E)
                {
                    isAscii = false;
                    break;
                }
            }

            byte[] raw;
            if (isAscii)
            {
                raw = Encoding.ASCII.GetBytes(text);
            }
            else
            {
                byte[] utf16 = Encoding.BigEndianUnicode.GetBytes(text);
                raw = new byte[utf16.Length + 2];
                raw[0] = 0xFE;
                raw[1] = 0xFF;
                Buffer.BlockCopy(utf16, 0, raw, 2, utf16.Length);
            }

            return ToHexString(EncryptBytes(objNum, genNum, raw));
        }

        public string BuildEncryptDictionary()
        {
            return $"<< /Filter /Standard /V 2 /R 3 /Length 128 /P {Permissions} /O {ToHexString(OwnerEntry)} /U {ToHexString(UserEntry)} >>";
        }

        public static string ToHexString(byte[] bytes)
        {
            var sb = new StringBuilder((bytes.Length * 2) + 2);
            sb.Append('<');
            for (int i = 0; i < bytes.Length; i++)
            {
                sb.Append(bytes[i].ToString("X2", CultureInfo.InvariantCulture));
            }
            sb.Append('>');
            return sb.ToString();
        }

        private byte[] DeriveObjectKey(int objNum, int genNum)
        {
            byte[] input = new byte[_fileKey.Length + 5];
            Buffer.BlockCopy(_fileKey, 0, input, 0, _fileKey.Length);
            int o = _fileKey.Length;
            input[o] = (byte)(objNum & 0xFF);
            input[o + 1] = (byte)((objNum >> 8) & 0xFF);
            input[o + 2] = (byte)((objNum >> 16) & 0xFF);
            input[o + 3] = (byte)(genNum & 0xFF);
            input[o + 4] = (byte)((genNum >> 8) & 0xFF);

            using var md5 = MD5.Create();
            byte[] hash = md5.ComputeHash(input);
            int keyLen = Math.Min(_fileKey.Length + 5, 16);
            byte[] key = new byte[keyLen];
            Buffer.BlockCopy(hash, 0, key, 0, keyLen);
            return key;
        }

        private static byte[] PadPassword(string password)
        {
            byte[] result = new byte[32];
            byte[] raw = Encoding.GetEncoding("ISO-8859-1").GetBytes(password ?? string.Empty);
            int copyLen = Math.Min(32, raw.Length);
            Buffer.BlockCopy(raw, 0, result, 0, copyLen);
            if (copyLen < 32)
            {
                Buffer.BlockCopy(PasswordPadding, 0, result, copyLen, 32 - copyLen);
            }
            return result;
        }

        private static byte[] ComputeOwnerEntry(string userPassword, string ownerPassword)
        {
            byte[] paddedOwner = PadPassword(ownerPassword);
            using var md5 = MD5.Create();
            byte[] hash = md5.ComputeHash(paddedOwner);
            // R=3: 50 additional MD5 rounds
            for (int i = 0; i < 50; i++)
            {
                hash = md5.ComputeHash(hash);
            }

            byte[] rc4Key = new byte[16];
            Buffer.BlockCopy(hash, 0, rc4Key, 0, 16);

            byte[] data = PadPassword(userPassword);
            data = Rc4(rc4Key, data);
            for (int i = 1; i <= 19; i++)
            {
                byte[] xorKey = new byte[16];
                for (int j = 0; j < 16; j++) xorKey[j] = (byte)(rc4Key[j] ^ i);
                data = Rc4(xorKey, data);
            }
            return data;
        }

        private static byte[] ComputeFileKey(string userPassword, byte[] ownerEntry, int permissions, byte[] fileId)
        {
            byte[] paddedUser = PadPassword(userPassword);
            byte[] pBytes =
            {
                (byte)(permissions & 0xFF),
                (byte)((permissions >> 8) & 0xFF),
                (byte)((permissions >> 16) & 0xFF),
                (byte)((permissions >> 24) & 0xFF)
            };

            byte[] buf = new byte[paddedUser.Length + ownerEntry.Length + 4 + fileId.Length];
            int pos = 0;
            Buffer.BlockCopy(paddedUser, 0, buf, pos, paddedUser.Length); pos += paddedUser.Length;
            Buffer.BlockCopy(ownerEntry, 0, buf, pos, ownerEntry.Length); pos += ownerEntry.Length;
            Buffer.BlockCopy(pBytes, 0, buf, pos, 4); pos += 4;
            Buffer.BlockCopy(fileId, 0, buf, pos, fileId.Length);

            using var md5 = MD5.Create();
            byte[] hash = md5.ComputeHash(buf);
            for (int i = 0; i < 50; i++)
            {
                byte[] trunc = new byte[16];
                Buffer.BlockCopy(hash, 0, trunc, 0, 16);
                hash = md5.ComputeHash(trunc);
            }

            byte[] key = new byte[16];
            Buffer.BlockCopy(hash, 0, key, 0, 16);
            return key;
        }

        private static byte[] ComputeUserEntry(byte[] fileKey, byte[] fileId)
        {
            byte[] buf = new byte[PasswordPadding.Length + fileId.Length];
            Buffer.BlockCopy(PasswordPadding, 0, buf, 0, PasswordPadding.Length);
            Buffer.BlockCopy(fileId, 0, buf, PasswordPadding.Length, fileId.Length);

            using var md5 = MD5.Create();
            byte[] data = md5.ComputeHash(buf);
            data = Rc4(fileKey, data);
            for (int i = 1; i <= 19; i++)
            {
                byte[] xorKey = new byte[fileKey.Length];
                for (int j = 0; j < fileKey.Length; j++) xorKey[j] = (byte)(fileKey[j] ^ i);
                data = Rc4(xorKey, data);
            }

            byte[] result = new byte[32];
            Buffer.BlockCopy(data, 0, result, 0, 16);
            // Remaining 16 bytes can be arbitrary padding
            Buffer.BlockCopy(PasswordPadding, 0, result, 16, 16);
            return result;
        }

        private static byte[] Rc4(byte[] key, byte[] input)
        {
            byte[] s = new byte[256];
            for (int i = 0; i < 256; i++) s[i] = (byte)i;

            int j = 0;
            for (int i = 0; i < 256; i++)
            {
                j = (j + s[i] + key[i % key.Length]) & 0xFF;
                byte tmp = s[i];
                s[i] = s[j];
                s[j] = tmp;
            }

            byte[] output = new byte[input.Length];
            int x = 0;
            int y = 0;
            for (int i = 0; i < input.Length; i++)
            {
                x = (x + 1) & 0xFF;
                y = (y + s[x]) & 0xFF;
                byte tmp = s[x];
                s[x] = s[y];
                s[y] = tmp;
                output[i] = (byte)(input[i] ^ s[(s[x] + s[y]) & 0xFF]);
            }
            return output;
        }
    }
}
