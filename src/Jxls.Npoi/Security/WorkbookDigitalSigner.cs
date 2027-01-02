using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.IO.Compression;
using System.Linq;
using System.Security;
using System.Security.Cryptography;
using System.Security.Cryptography.X509Certificates;
using System.Text;
using System.Xml.Linq;

namespace Jxls.Npoi.Security
{
    /// <summary>
    /// Verification outcome returned by <see cref="WorkbookDigitalSigner.Verify(Stream)"/>.
    /// </summary>
    public sealed class WorkbookSignatureResult
    {
        public bool IsSigned { get; internal set; }
        public bool IsValid { get; internal set; }
        public string? SignerSubject { get; internal set; }
        public string? SignerThumbprint { get; internal set; }
        public DateTime? SignedAtUtc { get; internal set; }
        public int SignedPartCount { get; internal set; }
        public string? FailureReason { get; internal set; }
    }

    /// <summary>
    /// Pure-managed OOXML OPC XML-DSig (<c>/_xmlsignatures/sig1.xml</c>) digital signer and verifier
    /// for <c>.xlsx</c> workbooks using <see cref="X509Certificate2"/> (RSA-SHA256 / ECDSA-SHA256).
    /// Zero native or external cryptographic package dependencies across <c>netstandard2.0</c> and <c>net8.0</c>.
    /// </summary>
    public static class WorkbookDigitalSigner
    {
        private const string XmlDsigNs = "http://www.w3.org/2000/09/xmldsig#";
        private const string RelNs = "http://schemas.openxmlformats.org/package/2006/relationships";
        private const string ContentTypesNs = "http://schemas.openxmlformats.org/package/2006/content-types";
        private const string DigitalSigOriginRelType = "http://schemas.openxmlformats.org/package/2006/relationships/digital-signature/origin";
        private const string DigitalSigRelType = "http://schemas.openxmlformats.org/package/2006/relationships/digital-signature/signature";
        private const string OriginContentType = "application/vnd.openxmlformats-package.digital-signature-origin";
        private const string XmlSigContentType = "application/vnd.openxmlformats-package.digital-signature-xmlsignature+xml";
        private const string RsaSha256Alg = "http://www.w3.org/2001/04/xmldsig-more#rsa-sha256";
        private const string EcdsaSha256Alg = "http://www.w3.org/2001/04/xmldsig-more#ecdsa-sha256";
        private const string Sha256DigestAlg = "http://www.w3.org/2001/04/xmlenc#sha256";

        /// <summary>
        /// Signs an <c>.xlsx</c> package in <paramref name="xlsxInput"/> with <paramref name="certificate"/>
        /// and writes the signed package to <paramref name="signedOutput"/>.
        /// </summary>
        public static void Sign(Stream xlsxInput, Stream signedOutput, X509Certificate2 certificate)
        {
            if (xlsxInput == null) throw new ArgumentNullException(nameof(xlsxInput));
            if (signedOutput == null) throw new ArgumentNullException(nameof(signedOutput));
            if (certificate == null) throw new ArgumentNullException(nameof(certificate));
            if (!certificate.HasPrivateKey)
            {
                throw new ArgumentException("Certificate must contain a private key to sign a workbook.", nameof(certificate));
            }

            byte[] inputBytes;
            using (var ms = new MemoryStream())
            {
                xlsxInput.CopyTo(ms);
                inputBytes = ms.ToArray();
            }

            byte[] signedBytes = SignBytes(inputBytes, certificate);
            signedOutput.Write(signedBytes, 0, signedBytes.Length);
        }

        /// <summary>
        /// Signs an <c>.xlsx</c> byte array with <paramref name="certificate"/> and returns the signed <c>.xlsx</c> bytes.
        /// </summary>
        public static byte[] SignBytes(byte[] xlsxBytes, X509Certificate2 certificate)
        {
            if (xlsxBytes == null) throw new ArgumentNullException(nameof(xlsxBytes));
            if (certificate == null) throw new ArgumentNullException(nameof(certificate));
            if (!certificate.HasPrivateKey)
            {
                throw new ArgumentException("Certificate must contain a private key to sign a workbook.", nameof(certificate));
            }

            using var outMs = new MemoryStream();
            outMs.Write(xlsxBytes, 0, xlsxBytes.Length);
            outMs.Position = 0;

            using (var zip = new ZipArchive(outMs, ZipArchiveMode.Update, leaveOpen: true))
            {
                // Remove any previous signature parts
                var existingSigEntries = zip.Entries
                    .Where(e => e.FullName.StartsWith("_xmlsignatures/", StringComparison.OrdinalIgnoreCase))
                    .ToList();
                foreach (var old in existingSigEntries)
                {
                    old.Delete();
                }

                // Collect all package parts to digest (deterministic order)
                var partDigests = new List<(string Uri, string DigestBase64)>();
                using var sha256 = SHA256.Create();

                foreach (var entry in zip.Entries.OrderBy(e => e.FullName, StringComparer.Ordinal))
                {
                    if (ShouldSkipPartForDigest(entry.FullName))
                    {
                        continue;
                    }

                    byte[] partBytes = ReadEntryBytes(entry);
                    string digest = Convert.ToBase64String(sha256.ComputeHash(partBytes));
                    partDigests.Add(("/" + entry.FullName.Replace('\\', '/').TrimStart('/'), digest));
                }

                // Determine signature algorithm
                string sigAlg = ResolveSignatureAlgorithm(certificate);
                string signedInfoXml = BuildSignedInfoXml(sigAlg, partDigests);
                byte[] signedInfoBytes = Encoding.UTF8.GetBytes(signedInfoXml);
                byte[] sigBytes = ComputeSignature(certificate, signedInfoBytes);
                string sigValueBase64 = Convert.ToBase64String(sigBytes);
                string certBase64 = Convert.ToBase64String(certificate.RawData);
                string signedAtUtc = DateTime.UtcNow.ToString("yyyy-MM-ddTHH:mm:ssZ", CultureInfo.InvariantCulture);

                string signatureXml =
                    "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>" +
                    $"<Signature xmlns=\"{XmlDsigNs}\" Id=\"idPackageSignature\">" +
                    signedInfoXml +
                    $"<SignatureValue>{sigValueBase64}</SignatureValue>" +
                    $"<KeyInfo><X509Data><X509Certificate>{certBase64}</X509Certificate></X509Data></KeyInfo>" +
                    "<Object Id=\"idSignatureProperties\"><SignatureProperties>" +
                    "<SignatureProperty Id=\"idSignatureTime\" Target=\"#idPackageSignature\">" +
                    "<mdssi:SignatureTime xmlns:mdssi=\"http://schemas.openxmlformats.org/package/2006/digital-signature\">" +
                    "<mdssi:Format>YYYY-MM-DDThh:mm:ssTZD</mdssi:Format>" +
                    $"<mdssi:Value>{signedAtUtc}</mdssi:Value>" +
                    "</mdssi:SignatureTime></SignatureProperty>" +
                    "</SignatureProperties></Object></Signature>";

                // Write signature parts
                WriteEntryText(zip, "_xmlsignatures/sig1.xml", signatureXml);
                WriteEntryText(zip, "_xmlsignatures/origin.sigs", string.Empty);
                WriteEntryText(
                    zip,
                    "_xmlsignatures/_rels/origin.sigs.rels",
                    "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>" +
                    $"<Relationships xmlns=\"{RelNs}\">" +
                    $"<Relationship Id=\"rIdSig1\" Type=\"{DigitalSigRelType}\" Target=\"sig1.xml\"/>" +
                    "</Relationships>");

                // Update root _rels/.rels
                UpdateRootRels(zip);

                // Update [Content_Types].xml
                UpdateContentTypes(zip);
            }

            return outMs.ToArray();
        }

        /// <summary>
        /// Verifies the OOXML XML-DSig digital signature and every signed part's SHA-256 digest in <paramref name="xlsxStream"/>.
        /// </summary>
        public static WorkbookSignatureResult Verify(Stream xlsxStream)
        {
            if (xlsxStream == null) throw new ArgumentNullException(nameof(xlsxStream));

            var result = new WorkbookSignatureResult();
            try
            {
                using var zip = new ZipArchive(xlsxStream, ZipArchiveMode.Read, leaveOpen: true);
                var sigEntry = zip.GetEntry("_xmlsignatures/sig1.xml");
                if (sigEntry == null)
                {
                    result.IsSigned = false;
                    result.IsValid = false;
                    result.FailureReason = "Workbook does not contain an OOXML digital signature (_xmlsignatures/sig1.xml).";
                    return result;
                }

                result.IsSigned = true;
                string rawXml = ReadEntryText(sigEntry);

                // Extract exact <SignedInfo ...>...</SignedInfo> substring for cryptographic verification
                int siStart = rawXml.IndexOf("<SignedInfo", StringComparison.Ordinal);
                int siEnd = rawXml.IndexOf("</SignedInfo>", StringComparison.Ordinal);
                if (siStart < 0 || siEnd < 0 || siEnd < siStart)
                {
                    result.FailureReason = "Malformed signature: missing <SignedInfo> element.";
                    return result;
                }
                string signedInfoExact = rawXml.Substring(siStart, (siEnd - siStart) + "</SignedInfo>".Length);

                var doc = XDocument.Parse(rawXml);
                XNamespace ds = XmlDsigNs;
                var sigValueEl = doc.Descendants(ds + "SignatureValue").FirstOrDefault();
                var certEl = doc.Descendants(ds + "X509Certificate").FirstOrDefault();
                var sigMethodEl = doc.Descendants(ds + "SignatureMethod").FirstOrDefault();

                if (sigValueEl == null || certEl == null)
                {
                    result.FailureReason = "Malformed signature: missing SignatureValue or X509Certificate.";
                    return result;
                }

                byte[] sigBytes = Convert.FromBase64String(sigValueEl.Value.Trim());
                byte[] certBytes = Convert.FromBase64String(certEl.Value.Trim());
                using var cert = new X509Certificate2(certBytes);

                result.SignerSubject = cert.Subject;
                result.SignerThumbprint = cert.Thumbprint;

                var sigTimeEl = doc.Descendants().FirstOrDefault(e => e.Name.LocalName == "Value");
                if (sigTimeEl != null && DateTime.TryParse(sigTimeEl.Value.Trim(), CultureInfo.InvariantCulture,
                        DateTimeStyles.AdjustToUniversal | DateTimeStyles.AssumeUniversal, out var dt))
                {
                    result.SignedAtUtc = dt;
                }

                // 1. Verify cryptographic signature over SignedInfo
                string alg = sigMethodEl?.Attribute("Algorithm")?.Value ?? RsaSha256Alg;
                byte[] signedInfoBytes = Encoding.UTF8.GetBytes(signedInfoExact);
                if (!VerifySignature(cert, alg, signedInfoBytes, sigBytes))
                {
                    result.FailureReason = "Cryptographic signature verification failed.";
                    return result;
                }

                // 2. Verify SHA-256 digest of every referenced part
                var references = doc.Descendants(ds + "Reference").ToList();
                var signedPaths = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
                using var sha256 = SHA256.Create();

                foreach (var refEl in references)
                {
                    string? uri = refEl.Attribute("URI")?.Value;
                    string? expectedDigest = refEl.Element(ds + "DigestValue")?.Value?.Trim();
                    if (string.IsNullOrEmpty(uri) || string.IsNullOrEmpty(expectedDigest))
                    {
                        result.FailureReason = "Malformed <Reference> element in SignedInfo.";
                        return result;
                    }

                    string entryPath = uri!.TrimStart('/');
                    int qIdx = entryPath.IndexOf('?');
                    if (qIdx >= 0) entryPath = entryPath.Substring(0, qIdx);

                    var entry = zip.GetEntry(entryPath);
                    if (entry == null)
                    {
                        result.FailureReason = $"Signed part missing from package: {entryPath}";
                        return result;
                    }

                    string actualDigest = Convert.ToBase64String(sha256.ComputeHash(ReadEntryBytes(entry)));
                    if (!string.Equals(actualDigest, expectedDigest, StringComparison.Ordinal))
                    {
                        result.FailureReason = $"Tampering detected: SHA-256 digest mismatch on part '{entryPath}'.";
                        return result;
                    }

                    signedPaths.Add(entryPath);
                }

                // 3. Ensure no unsigned content parts were added after signing
                foreach (var entry in zip.Entries)
                {
                    if (ShouldSkipPartForDigest(entry.FullName)) continue;
                    if (!signedPaths.Contains(entry.FullName))
                    {
                        result.FailureReason = $"Tampering detected: unsigned part '{entry.FullName}' found in package.";
                        return result;
                    }
                }

                result.SignedPartCount = signedPaths.Count;
                result.IsValid = true;
                return result;
            }
            catch (Exception ex)
            {
                result.IsValid = false;
                result.FailureReason = $"Signature verification error: {ex.Message}";
                return result;
            }
        }

        private static bool ShouldSkipPartForDigest(string fullName)
        {
            return fullName.StartsWith("_xmlsignatures/", StringComparison.OrdinalIgnoreCase)
                || string.Equals(fullName, "[Content_Types].xml", StringComparison.OrdinalIgnoreCase)
                || string.Equals(fullName, "_rels/.rels", StringComparison.OrdinalIgnoreCase);
        }

        private static string BuildSignedInfoXml(string sigAlg, List<(string Uri, string DigestBase64)> partDigests)
        {
            var sb = new StringBuilder();
            sb.Append($"<SignedInfo xmlns=\"{XmlDsigNs}\">");
            sb.Append("<CanonicalizationMethod Algorithm=\"http://www.w3.org/TR/2001/REC-xml-c14n-20010315\"/>");
            sb.Append($"<SignatureMethod Algorithm=\"{sigAlg}\"/>");
            foreach (var (uri, digest) in partDigests)
            {
                sb.Append($"<Reference URI=\"{SecurityElement.Escape(uri)}\">");
                sb.Append($"<DigestMethod Algorithm=\"{Sha256DigestAlg}\"/>");
                sb.Append($"<DigestValue>{digest}</DigestValue>");
                sb.Append("</Reference>");
            }
            sb.Append("</SignedInfo>");
            return sb.ToString();
        }

        private static string ResolveSignatureAlgorithm(X509Certificate2 cert)
        {
            using (var rsa = cert.GetRSAPrivateKey())
            {
                if (rsa != null) return RsaSha256Alg;
            }
            using (var ecdsa = cert.GetECDsaPrivateKey())
            {
                if (ecdsa != null) return EcdsaSha256Alg;
            }
            throw new NotSupportedException("Only RSA and ECDSA X509 certificates are supported for workbook signing.");
        }

        private static byte[] ComputeSignature(X509Certificate2 cert, byte[] data)
        {
            using (var rsa = cert.GetRSAPrivateKey())
            {
                if (rsa != null)
                {
                    return rsa.SignData(data, HashAlgorithmName.SHA256, RSASignaturePadding.Pkcs1);
                }
            }
            using (var ecdsa = cert.GetECDsaPrivateKey())
            {
                if (ecdsa != null)
                {
                    return ecdsa.SignData(data, HashAlgorithmName.SHA256);
                }
            }
            throw new NotSupportedException("Certificate does not have a supported RSA or ECDSA private key.");
        }

        private static bool VerifySignature(X509Certificate2 cert, string alg, byte[] data, byte[] signature)
        {
            if (string.Equals(alg, EcdsaSha256Alg, StringComparison.Ordinal))
            {
                using var ecdsa = cert.GetECDsaPublicKey();
                return ecdsa != null && ecdsa.VerifyData(data, signature, HashAlgorithmName.SHA256);
            }

            using var rsa = cert.GetRSAPublicKey();
            return rsa != null && rsa.VerifyData(data, signature, HashAlgorithmName.SHA256, RSASignaturePadding.Pkcs1);
        }

        private static void UpdateRootRels(ZipArchive zip)
        {
            var relsEntry = zip.GetEntry("_rels/.rels");
            XNamespace ns = RelNs;
            XDocument doc;
            if (relsEntry != null)
            {
                string xml = ReadEntryText(relsEntry);
                doc = XDocument.Parse(xml);
                relsEntry.Delete();
            }
            else
            {
                doc = new XDocument(new XElement(ns + "Relationships"));
            }

            var root = doc.Root!;
            root.Elements(ns + "Relationship")
                .Where(e => string.Equals(e.Attribute("Type")?.Value, DigitalSigOriginRelType, StringComparison.OrdinalIgnoreCase))
                .Remove();

            root.Add(new XElement(
                ns + "Relationship",
                new XAttribute("Id", "rIdJxlsSigOrigin"),
                new XAttribute("Type", DigitalSigOriginRelType),
                new XAttribute("Target", "_xmlsignatures/origin.sigs")));

            WriteEntryText(zip, "_rels/.rels", doc.ToString(SaveOptions.DisableFormatting));
        }

        private static void UpdateContentTypes(ZipArchive zip)
        {
            var ctEntry = zip.GetEntry("[Content_Types].xml");
            if (ctEntry == null) return;

            XNamespace ns = ContentTypesNs;
            var doc = XDocument.Parse(ReadEntryText(ctEntry));
            ctEntry.Delete();

            var root = doc.Root!;
            void EnsureOverride(string partName, string contentType)
            {
                bool exists = root.Elements(ns + "Override")
                    .Any(e => string.Equals(e.Attribute("PartName")?.Value, partName, StringComparison.OrdinalIgnoreCase));
                if (!exists)
                {
                    root.Add(new XElement(
                        ns + "Override",
                        new XAttribute("PartName", partName),
                        new XAttribute("ContentType", contentType)));
                }
            }

            EnsureOverride("/_xmlsignatures/origin.sigs", OriginContentType);
            EnsureOverride("/_xmlsignatures/sig1.xml", XmlSigContentType);

            WriteEntryText(zip, "[Content_Types].xml", doc.ToString(SaveOptions.DisableFormatting));
        }

        private static byte[] ReadEntryBytes(ZipArchiveEntry entry)
        {
            using var s = entry.Open();
            using var ms = new MemoryStream();
            s.CopyTo(ms);
            return ms.ToArray();
        }

        private static string ReadEntryText(ZipArchiveEntry entry)
        {
            using var sr = new StreamReader(entry.Open(), Encoding.UTF8, detectEncodingFromByteOrderMarks: true);
            return sr.ReadToEnd().TrimStart('\uFEFF');
        }

        private static void WriteEntryText(ZipArchive zip, string path, string content)
        {
            var existing = zip.GetEntry(path);
            existing?.Delete();
            var entry = zip.CreateEntry(path, CompressionLevel.Optimal);
            using var s = entry.Open();
            byte[] bytes = Encoding.UTF8.GetBytes(content);
            s.Write(bytes, 0, bytes.Length);
        }
    }
}
