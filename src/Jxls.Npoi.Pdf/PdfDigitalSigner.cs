using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.Security.Cryptography;
using System.Security.Cryptography.X509Certificates;
using System.Text;

namespace Jxls.Npoi.Pdf
{
    /// <summary>
    /// Pure-managed PAdES / PKCS#7 detached CMS digital signature builder (<c>/SubFilter /adbe.pkcs7.detached</c>)
    /// for PDF documents. Builds DER-encoded CMS <c>ContentInfo(SignedData)</c> with SHA-256 and RSA/ECDSA
    /// using standard .NET cryptography with zero native or extra NuGet dependencies.
    /// </summary>
    public static class PdfDigitalSigner
    {
        /// <summary>
        /// Reserved byte count for the DER PKCS#7 signature inside PDF <c>/Contents &lt;...&gt;</c>
        /// (8192 bytes = 16384 hex characters, ample for RSA-4096 + X.509 certificate).
        /// </summary>
        internal const int ReservedSignatureBytes = 8192;

        // Standard OIDs
        private static readonly byte[] OidSignedData = EncodeOid(1, 2, 840, 113549, 1, 7, 2);
        private static readonly byte[] OidData = EncodeOid(1, 2, 840, 113549, 1, 7, 1);
        private static readonly byte[] OidSha256 = EncodeOid(2, 16, 840, 1, 101, 3, 4, 2, 1);
        private static readonly byte[] OidRsaEncryption = EncodeOid(1, 2, 840, 113549, 1, 1, 1);
        private static readonly byte[] OidEcdsaWithSha256 = EncodeOid(1, 2, 840, 10045, 4, 3, 2);
        private static readonly byte[] OidContentType = EncodeOid(1, 2, 840, 113549, 1, 9, 3);
        private static readonly byte[] OidMessageDigest = EncodeOid(1, 2, 840, 113549, 1, 9, 4);
        private static readonly byte[] OidSigningTime = EncodeOid(1, 2, 840, 113549, 1, 9, 5);

        /// <summary>
        /// Computes a detached PKCS#7 / CMS <c>SignedData</c> DER structure over the concatenated
        /// PDF <c>/ByteRange</c> slices using <paramref name="certificate"/>.
        /// </summary>
        public static byte[] CreateDetachedPkcs7Signature(
            X509Certificate2 certificate,
            byte[] pdfBytes,
            int range1Offset,
            int range1Length,
            int range2Offset,
            int range2Length)
        {
            if (certificate == null) throw new ArgumentNullException(nameof(certificate));
            if (pdfBytes == null) throw new ArgumentNullException(nameof(pdfBytes));
            if (!certificate.HasPrivateKey)
            {
                throw new InvalidOperationException("Signing certificate must contain a private key.");
            }

            // 1. Compute SHA-256 digest over ByteRange1 || ByteRange2
            byte[] contentDigest;
            using (var sha = SHA256.Create())
            {
                sha.TransformBlock(pdfBytes, range1Offset, range1Length, null, 0);
                sha.TransformFinalBlock(pdfBytes, range2Offset, range2Length);
                contentDigest = sha.Hash!;
            }

            // 2. Build SignedAttributes (DER-sorted SET OF Attribute)
            byte[] attrContentType = DerSequence(OidContentType, DerSet(OidData));
            byte[] attrSigningTime = DerSequence(OidSigningTime, DerSet(DerUtcTime(DateTime.UtcNow)));
            byte[] attrMessageDigest = DerSequence(OidMessageDigest, DerSet(DerOctetString(contentDigest)));

            var attrs = new List<byte[]> { attrContentType, attrMessageDigest, attrSigningTime };
            attrs.Sort(CompareDerBytes);

            // For signing, CMS RFC 5652 §5.4 requires encoding SignedAttributes as EXPLICIT SET (tag 0x31)
            byte[] signedAttrsForHash = DerSet(attrs.ToArray());
            // Inside SignerInfo, SignedAttributes uses IMPLICIT [0] (tag 0xA0)
            byte[] signedAttrsImplicit0 = DerTag(0xA0, Concat(attrs.ToArray()));

            // 3. Sign the DER-encoded SignedAttributes using RSA-SHA256 or ECDSA-SHA256
            byte[] signatureBytes;
            byte[] sigAlgId;

            using var rsa = certificate.GetRSAPrivateKey();
            if (rsa != null)
            {
                signatureBytes = rsa.SignData(signedAttrsForHash, HashAlgorithmName.SHA256, RSASignaturePadding.Pkcs1);
                sigAlgId = DerSequence(OidRsaEncryption, DerNull());
            }
            else
            {
                using var ecdsa = certificate.GetECDsaPrivateKey();
                if (ecdsa == null)
                {
                    throw new NotSupportedException("Only RSA and ECDSA X.509 certificates are supported for PDF PAdES signing.");
                }
                signatureBytes = ecdsa.SignData(signedAttrsForHash, HashAlgorithmName.SHA256);
                sigAlgId = DerSequence(OidEcdsaWithSha256);
            }

            // 4. Build SignerInfo (RFC 5652 §5.3)
            byte[] issuerRawDer = certificate.IssuerName.RawData;
            byte[] serialBigEndian = GetSerialNumberBigEndian(certificate);
            byte[] issuerAndSerial = DerSequence(issuerRawDer, DerInteger(serialBigEndian));
            byte[] digestAlgId = DerSequence(OidSha256, DerNull());

            byte[] signerInfo = DerSequence(
                DerInteger(new byte[] { 1 }), // version = 1 (issuerAndSerialNumber)
                issuerAndSerial,
                digestAlgId,
                signedAttrsImplicit0,
                sigAlgId,
                DerOctetString(signatureBytes));

            // 5. Build SignedData (RFC 5652 §5.1)
            byte[] encapContentInfo = DerSequence(OidData); // detached: no eContent
            byte[] certDer = certificate.RawData;
            byte[] certificatesImplicit0 = DerTag(0xA0, certDer);

            byte[] signedData = DerSequence(
                DerInteger(new byte[] { 1 }), // version = 1
                DerSet(digestAlgId),          // digestAlgorithms
                encapContentInfo,             // encapContentInfo (detached)
                certificatesImplicit0,        // certificates [0] IMPLICIT
                DerSet(signerInfo));          // signerInfos

            // 6. Wrap in ContentInfo (RFC 5652 §3)
            return DerSequence(OidSignedData, DerTag(0xA0, signedData));
        }

        private static byte[] GetSerialNumberBigEndian(X509Certificate2 cert)
        {
            // X509Certificate2.GetSerialNumber() returns little-endian bytes
            byte[] le = cert.GetSerialNumber();
            byte[] be = new byte[le.Length];
            for (int i = 0; i < le.Length; i++)
            {
                be[i] = le[le.Length - 1 - i];
            }
            return be;
        }

        private static byte[] DerTag(byte tag, byte[] content)
        {
            using var ms = new MemoryStream(content.Length + 6);
            ms.WriteByte(tag);
            WriteDerLength(ms, content.Length);
            ms.Write(content, 0, content.Length);
            return ms.ToArray();
        }

        private static byte[] DerSequence(params byte[][] items) => DerTag(0x30, Concat(items));
        private static byte[] DerSet(params byte[][] items) => DerTag(0x31, Concat(items));
        private static byte[] DerOctetString(byte[] data) => DerTag(0x04, data);
        private static byte[] DerNull() => new byte[] { 0x05, 0x00 };

        private static byte[] DerUtcTime(DateTime utc)
        {
            string s = utc.ToUniversalTime().ToString("yyMMddHHmmss'Z'", CultureInfo.InvariantCulture);
            return DerTag(0x17, Encoding.ASCII.GetBytes(s));
        }

        private static byte[] DerInteger(byte[] bigEndianUnsigned)
        {
            int start = 0;
            while (start < bigEndianUnsigned.Length - 1 && bigEndianUnsigned[start] == 0)
            {
                start++;
            }
            int len = bigEndianUnsigned.Length - start;
            bool needLeadingZero = (bigEndianUnsigned[start] & 0x80) != 0;
            byte[] buf = new byte[len + (needLeadingZero ? 1 : 0)];
            Buffer.BlockCopy(bigEndianUnsigned, start, buf, needLeadingZero ? 1 : 0, len);
            return DerTag(0x02, buf);
        }

        private static byte[] EncodeOid(params int[] arcs)
        {
            using var ms = new MemoryStream();
            ms.WriteByte((byte)((arcs[0] * 40) + arcs[1]));
            for (int i = 2; i < arcs.Length; i++)
            {
                int v = arcs[i];
                var stack = new Stack<byte>();
                stack.Push((byte)(v & 0x7F));
                v >>= 7;
                while (v > 0)
                {
                    stack.Push((byte)((v & 0x7F) | 0x80));
                    v >>= 7;
                }
                while (stack.Count > 0)
                {
                    ms.WriteByte(stack.Pop());
                }
            }
            return DerTag(0x06, ms.ToArray());
        }

        private static void WriteDerLength(Stream ms, int length)
        {
            if (length < 0x80)
            {
                ms.WriteByte((byte)length);
                return;
            }
            var bytes = new List<byte>();
            int tmp = length;
            while (tmp > 0)
            {
                bytes.Add((byte)(tmp & 0xFF));
                tmp >>= 8;
            }
            bytes.Reverse();
            ms.WriteByte((byte)(0x80 | bytes.Count));
            foreach (byte b in bytes)
            {
                ms.WriteByte(b);
            }
        }

        private static byte[] Concat(params byte[][] arrays)
        {
            int total = 0;
            for (int i = 0; i < arrays.Length; i++) total += arrays[i].Length;
            byte[] result = new byte[total];
            int pos = 0;
            for (int i = 0; i < arrays.Length; i++)
            {
                Buffer.BlockCopy(arrays[i], 0, result, pos, arrays[i].Length);
                pos += arrays[i].Length;
            }
            return result;
        }

        private static int CompareDerBytes(byte[] a, byte[] b)
        {
            int min = Math.Min(a.Length, b.Length);
            for (int i = 0; i < min; i++)
            {
                int cmp = a[i].CompareTo(b[i]);
                if (cmp != 0) return cmp;
            }
            return a.Length.CompareTo(b.Length);
        }
    }
}
