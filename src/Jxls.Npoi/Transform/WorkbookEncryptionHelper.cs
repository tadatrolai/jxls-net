using System;
using System.IO;
using Jxls.Common;
using NPOI.OpenXml4Net.OPC;
using NPOI.POIFS.Crypt;
using NPOI.POIFS.FileSystem;
using NPOI.SS.UserModel;
using NPOI.XSSF.UserModel;

namespace Jxls.Transform.Npoi
{
    /// <summary>
    /// Helper for opening password-protected OOXML (<c>.xlsx</c>) templates and saving AES-encrypted
    /// (<c>Agile</c> / <c>Standard</c>) <c>.xlsx</c> workbooks using NPOI's pure-managed POIFS encryption primitives.
    /// </summary>
    public static class WorkbookEncryptionHelper
    {
        /// <summary>
        /// Opens an <see cref="IWorkbook"/> from <paramref name="stream"/>, decrypting it with <paramref name="password"/>
        /// when <paramref name="password"/> is provided and the stream is an encrypted OLE2/POIFS container.
        /// </summary>
        public static IWorkbook OpenWorkbook(Stream stream, string? password = null)
        {
            if (stream == null) throw new ArgumentNullException(nameof(stream));

            if (string.IsNullOrEmpty(password))
            {
                return WorkbookFactory.Create(stream);
            }

            // Buffer to a seekable stream if needed so we can inspect POIFS container safely
            Stream source = stream;
            MemoryStream? tempCopy = null;
            if (!stream.CanSeek)
            {
                tempCopy = new MemoryStream();
                stream.CopyTo(tempCopy);
                tempCopy.Position = 0;
                source = tempCopy;
            }

            try
            {
                long startPos = source.Position;
                if (IsOle2Header(source))
                {
                    source.Position = startPos;
                    var poifs = new POIFSFileSystem(source);
                    if (poifs.Root.HasEntry(Decryptor.DEFAULT_POIFS_ENTRY) || poifs.Root.HasEntry("EncryptionInfo"))
                    {
                        var info = new EncryptionInfo(poifs);
                        Decryptor decryptor = Decryptor.GetInstance(info);
                        if (!decryptor.VerifyPassword(password))
                        {
                            throw new JxlsException("Invalid template password or corrupted encrypted workbook.");
                        }

                        using Stream decryptedStream = decryptor.GetDataStream(poifs);
                        using var decryptedBuffer = new MemoryStream();
                        byte[] copyBuf = new byte[8192];
                        int bytesRead;
                        // NPOI's ChunkedCipherInputStream returns -1 on EOF (Java InputStream convention)
                        while ((bytesRead = decryptedStream.Read(copyBuf, 0, copyBuf.Length)) > 0)
                        {
                            decryptedBuffer.Write(copyBuf, 0, bytesRead);
                        }
                        decryptedBuffer.Position = 0;
                        return new XSSFWorkbook(decryptedBuffer);
                    }
                }

                source.Position = startPos;
                return WorkbookFactory.Create(source);
            }
            catch (JxlsException)
            {
                throw;
            }
            catch (Exception ex)
            {
                throw new JxlsException("Failed to open encrypted workbook. Verify the password and file format.", ex);
            }
            finally
            {
                tempCopy?.Dispose();
            }
        }

        /// <summary>
        /// Writes <paramref name="workbook"/> to <paramref name="outputStream"/> encrypted with <paramref name="password"/>
        /// using OOXML Agile (AES) or Standard encryption. Works with both <see cref="XSSFWorkbook"/> and <c>SXSSFWorkbook</c>.
        /// </summary>
        public static void WriteEncrypted(
            IWorkbook workbook,
            Stream outputStream,
            string password,
            bool useAgileEncryption = true)
        {
            if (workbook == null) throw new ArgumentNullException(nameof(workbook));
            if (outputStream == null) throw new ArgumentNullException(nameof(outputStream));
            if (string.IsNullOrEmpty(password)) throw new ArgumentException("Encryption password cannot be null or empty.", nameof(password));

            // 1. Serialize workbook to an in-memory OOXML package stream first
            using var plainBuffer = new MemoryStream();
            workbook.Write(plainBuffer, leaveOpen: true);
            plainBuffer.Position = 0;

            WriteEncryptedStream(plainBuffer, outputStream, password, useAgileEncryption);
        }

        /// <summary>
        /// Encrypts an already-serialized OOXML package stream into <paramref name="outputStream"/>.
        /// </summary>
        public static void WriteEncryptedStream(
            Stream plainPackageStream,
            Stream outputStream,
            string password,
            bool useAgileEncryption = true)
        {
            if (plainPackageStream == null) throw new ArgumentNullException(nameof(plainPackageStream));
            if (outputStream == null) throw new ArgumentNullException(nameof(outputStream));
            if (string.IsNullOrEmpty(password)) throw new ArgumentException("Encryption password cannot be null or empty.", nameof(password));

            // 2. Encrypt the OOXML package into a POIFSFileSystem container
            var poifs = new POIFSFileSystem();
            var mode = useAgileEncryption ? EncryptionMode.Agile : EncryptionMode.Standard;
            var info = new EncryptionInfo(mode);
            Encryptor encryptor = info.Encryptor;
            encryptor.ConfirmPassword(password);

            using (var opc = OPCPackage.Open(plainPackageStream))
            using (Stream encryptedDataStream = encryptor.GetDataStream(poifs))
            {
                opc.Save(encryptedDataStream);
            }

            poifs.WriteFileSystem(outputStream);
        }

        private static bool IsOle2Header(Stream stream)
        {
            if (stream.Length - stream.Position < 8)
            {
                return false;
            }

            byte[] header = new byte[8];
            int read = stream.Read(header, 0, 8);
            return read == 8 &&
                   header[0] == 0xD0 && header[1] == 0xCF &&
                   header[2] == 0x11 && header[3] == 0xE0 &&
                   header[4] == 0xA1 && header[5] == 0xB1 &&
                   header[6] == 0x1A && header[7] == 0xE1;
        }
    }
}
