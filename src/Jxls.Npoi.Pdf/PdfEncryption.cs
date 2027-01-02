using System;
using System.Globalization;
using System.Security.Cryptography;
using System.Text;

namespace Jxls.Npoi.Pdf.Internal
{
    /// <summary>
    /// Pure-managed PDF Standard Security Handler supporting:
    /// <list type="bullet">
    ///   <item>RC4-128 (ISO 32000-1 §7.6.3, V=2, R=3)</item>
    ///   <item>AES-256 (ISO 32000-2 §7.6.4, V=5, R=6, Algorithm 2.A/2.B + AES-256-CBC)</item>
    /// </list>
    /// Zero native dependencies; works on both <c>netstandard2.0</c> and <c>net8.0</c>.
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

        public PdfEncryptionAlgorithm Algorithm { get; }
        public byte[] FileId { get; }
        public byte[] OwnerEntry { get; }
        public byte[] UserEntry { get; }
        public byte[]? OwnerEncryptedKey { get; }
        public byte[]? UserEncryptedKey { get; }
        public byte[]? PermsEntry { get; }
        public int Permissions { get; }
        private readonly byte[] _fileKey;

        public PdfEncryption(
            string? userPassword,
            string? ownerPassword,
            bool allowPrint,
            bool allowCopy,
            bool allowModify,
            byte[] fileId,
            PdfEncryptionAlgorithm algorithm = PdfEncryptionAlgorithm.Rc4_128)
        {
            FileId = fileId ?? throw new ArgumentNullException(nameof(fileId));
            Algorithm = algorithm;

            // ISO 32000-1 Table 22 permission bits (bits 1-2 = 0, bits 7-8 = 1, bits 13-32 = 1)
            uint p = 0xFFFFF0C0u;
            if (allowPrint) p |= (1u << 2) | (1u << 11); // bit 3 (print) + bit 12 (high-res print)
            if (allowModify) p |= (1u << 3) | (1u << 5) | (1u << 8) | (1u << 10);
            if (allowCopy) p |= (1u << 4) | (1u << 9);
            Permissions = unchecked((int)p);

            string effectiveUser = userPassword ?? string.Empty;
            string effectiveOwner = string.IsNullOrEmpty(ownerPassword) ? effectiveUser : ownerPassword!;

            if (algorithm == PdfEncryptionAlgorithm.Aes256)
            {
                // ISO 32000-2 §7.6.4 (V=5, R=6, AES-256)
                _fileKey = RandomBytes(32);

                byte[] uBytes = TruncateUtf8(effectiveUser, 127);
                byte[] oBytes = TruncateUtf8(effectiveOwner, 127);

                // Algorithm 8: Compute U (48 bytes) and UE (32 bytes)
                byte[] uValidationSalt = RandomBytes(8);
                byte[] uKeySalt = RandomBytes(8);
                byte[] uHash = ComputeR6Hash(uBytes, uValidationSalt, Array.Empty<byte>());
                UserEntry = Concat(uHash, uValidationSalt, uKeySalt);

                byte[] uWrapKey = ComputeR6Hash(uBytes, uKeySalt, Array.Empty<byte>());
                UserEncryptedKey = Aes256CbcNoPaddingEncrypt(uWrapKey, new byte[16], _fileKey);

                // Algorithm 9: Compute O (48 bytes) and OE (32 bytes)
                byte[] oValidationSalt = RandomBytes(8);
                byte[] oKeySalt = RandomBytes(8);
                byte[] oHash = ComputeR6Hash(oBytes, oValidationSalt, UserEntry);
                OwnerEntry = Concat(oHash, oValidationSalt, oKeySalt);

                byte[] oWrapKey = ComputeR6Hash(oBytes, oKeySalt, UserEntry);
                OwnerEncryptedKey = Aes256CbcNoPaddingEncrypt(oWrapKey, new byte[16], _fileKey);

                // Algorithm 10: Compute Perms (16 bytes, AES-256-ECB)
                byte[] permsPlain = new byte[16];
                permsPlain[0] = (byte)(Permissions & 0xFF);
                permsPlain[1] = (byte)((Permissions >> 8) & 0xFF);
                permsPlain[2] = (byte)((Permissions >> 16) & 0xFF);
                permsPlain[3] = (byte)((Permissions >> 24) & 0xFF);
                permsPlain[4] = 0xFF;
                permsPlain[5] = 0xFF;
                permsPlain[6] = 0xFF;
                permsPlain[7] = 0xFF;
                permsPlain[8] = (byte)'T'; // EncryptMetadata = true
                permsPlain[9] = (byte)'a';
                permsPlain[10] = (byte)'d';
                permsPlain[11] = (byte)'b';
                byte[] rand4 = RandomBytes(4);
                Buffer.BlockCopy(rand4, 0, permsPlain, 12, 4);
                PermsEntry = Aes256EcbNoPaddingEncrypt(_fileKey, permsPlain);
            }
            else
            {
                OwnerEntry = ComputeOwnerEntry(effectiveUser, effectiveOwner);
                _fileKey = ComputeFileKey(effectiveUser, OwnerEntry, Permissions, FileId);
                UserEntry = ComputeUserEntry(_fileKey, FileId);
            }
        }

        public byte[] EncryptBytes(int objNum, int genNum, byte[] data)
        {
            if (data == null || data.Length == 0) return Array.Empty<byte>();
            if (Algorithm == PdfEncryptionAlgorithm.Aes256)
            {
                // In V=5/R=6 (AESV3), the 32-byte file encryption key is used directly with a random 16-byte IV prepended.
                byte[] iv = RandomBytes(16);
                using var aes = Aes.Create();
                aes.KeySize = 256;
                aes.Mode = CipherMode.CBC;
                aes.Padding = PaddingMode.PKCS7;
                aes.Key = _fileKey;
                aes.IV = iv;
                using var enc = aes.CreateEncryptor();
                byte[] cipher = enc.TransformFinalBlock(data, 0, data.Length);
                byte[] result = new byte[16 + cipher.Length];
                Buffer.BlockCopy(iv, 0, result, 0, 16);
                Buffer.BlockCopy(cipher, 0, result, 16, cipher.Length);
                return result;
            }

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
            if (Algorithm == PdfEncryptionAlgorithm.Aes256)
            {
                return $"<< /Filter /Standard /V 5 /R 6 /Length 256 " +
                       $"/CF << /StdCF << /AuthEvent /DocOpen /CFM /AESV3 /Length 32 >> >> " +
                       $"/StmF /StdCF /StrF /StdCF /EncryptMetadata true " +
                       $"/P {Permissions} " +
                       $"/O {ToHexString(OwnerEntry)} /U {ToHexString(UserEntry)} " +
                       $"/OE {ToHexString(OwnerEncryptedKey!)} /UE {ToHexString(UserEncryptedKey!)} " +
                       $"/Perms {ToHexString(PermsEntry!)} >>";
            }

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

        // ISO 32000-2 Algorithm 2.B (Hardened password hash for R=6)
        private static byte[] ComputeR6Hash(byte[] password, byte[] salt, byte[] uBytes)
        {
            using var sha256 = SHA256.Create();
            using var sha384 = SHA384.Create();
            using var sha512 = SHA512.Create();

            byte[] k = sha256.ComputeHash(Concat(password, salt, uBytes));
            int round = 0;
            while (true)
            {
                byte[] k1Single = Concat(password, k, uBytes);
                byte[] k1 = new byte[k1Single.Length * 64];
                for (int i = 0; i < 64; i++)
                {
                    Buffer.BlockCopy(k1Single, 0, k1, i * k1Single.Length, k1Single.Length);
                }

                byte[] aesKey = new byte[16];
                byte[] aesIv = new byte[16];
                Buffer.BlockCopy(k, 0, aesKey, 0, 16);
                Buffer.BlockCopy(k, 16, aesIv, 0, 16);

                byte[] e = Aes128CbcNoPaddingEncrypt(aesKey, aesIv, k1);

                // Compute big-endian integer(e[0..15]) mod 3
                int mod3 = 0;
                for (int i = 0; i < 16; i++)
                {
                    mod3 = ((mod3 * 256) + e[i]) % 3;
                }

                k = mod3 switch
                {
                    0 => sha256.ComputeHash(e),
                    1 => sha384.ComputeHash(e),
                    _ => sha512.ComputeHash(e)
                };

                round++;
                if (round >= 64 && e[e.Length - 1] <= round - 32)
                {
                    break;
                }
            }

            byte[] result = new byte[32];
            Buffer.BlockCopy(k, 0, result, 0, 32);
            return result;
        }

        private static byte[] Aes128CbcNoPaddingEncrypt(byte[] key16, byte[] iv16, byte[] data)
        {
            using var aes = Aes.Create();
            aes.KeySize = 128;
            aes.Mode = CipherMode.CBC;
            aes.Padding = PaddingMode.None;
            aes.Key = key16;
            aes.IV = iv16;
            using var enc = aes.CreateEncryptor();
            return enc.TransformFinalBlock(data, 0, data.Length);
        }

        private static byte[] Aes256CbcNoPaddingEncrypt(byte[] key32, byte[] iv16, byte[] data)
        {
            using var aes = Aes.Create();
            aes.KeySize = 256;
            aes.Mode = CipherMode.CBC;
            aes.Padding = PaddingMode.None;
            aes.Key = key32;
            aes.IV = iv16;
            using var enc = aes.CreateEncryptor();
            return enc.TransformFinalBlock(data, 0, data.Length);
        }

        private static byte[] Aes256EcbNoPaddingEncrypt(byte[] key32, byte[] block16)
        {
            using var aes = Aes.Create();
            aes.KeySize = 256;
            aes.Mode = CipherMode.ECB;
            aes.Padding = PaddingMode.None;
            aes.Key = key32;
            using var enc = aes.CreateEncryptor();
            return enc.TransformFinalBlock(block16, 0, block16.Length);
        }

        private static byte[] RandomBytes(int length)
        {
            byte[] buf = new byte[length];
            using var rng = RandomNumberGenerator.Create();
            rng.GetBytes(buf);
            return buf;
        }

        private static byte[] TruncateUtf8(string s, int maxBytes)
        {
            byte[] raw = Encoding.UTF8.GetBytes(s ?? string.Empty);
            if (raw.Length <= maxBytes) return raw;
            byte[] trunc = new byte[maxBytes];
            Buffer.BlockCopy(raw, 0, trunc, 0, maxBytes);
            return trunc;
        }

        private static byte[] Concat(params byte[][] arrays)
        {
            int total = 0;
            for (int i = 0; i < arrays.Length; i++) total += arrays[i].Length;
            byte[] result = new byte[total];
            int pos = 0;
            for (int i = 0; i < arrays.Length; i++)
            {
                if (arrays[i].Length > 0)
                {
                    Buffer.BlockCopy(arrays[i], 0, result, pos, arrays[i].Length);
                    pos += arrays[i].Length;
                }
            }
            return result;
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
