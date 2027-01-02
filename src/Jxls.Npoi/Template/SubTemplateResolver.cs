using System;
using System.Collections.Generic;
using System.IO;
using System.Security;

namespace Jxls.Npoi.Template
{
    /// <summary>
    /// Resolves reusable sub-template <c>.xlsx</c> streams referenced by <c>jx:include(template="...")</c>.
    /// </summary>
    public interface ISubTemplateResolver
    {
        /// <summary>
        /// Opens a readable stream for the named sub-template. Caller owns and disposes the returned stream.
        /// </summary>
        Stream Resolve(string templateName);
    }

    /// <summary>
    /// Default pure-managed <see cref="ISubTemplateResolver"/> supporting in-memory templates
    /// and an optional sandboxed <see cref="BaseDirectory"/> with strict path-traversal (CWE-22) protection.
    /// </summary>
    public sealed class SubTemplateResolver : ISubTemplateResolver
    {
        internal const string ContextKey = "__jxls_subTemplateResolver";

        private readonly Dictionary<string, Func<Stream>> _memoryTemplates = new(StringComparer.OrdinalIgnoreCase);

        /// <summary>
        /// Optional root directory from which relative sub-template file paths may be loaded.
        /// Paths resolving outside this directory are rejected with <see cref="SecurityException"/>.
        /// </summary>
        public string? BaseDirectory { get; set; }

        public SubTemplateResolver(string? baseDirectory = null)
        {
            BaseDirectory = string.IsNullOrWhiteSpace(baseDirectory) ? null : Path.GetFullPath(baseDirectory);
        }

        /// <summary>
        /// Registers an in-memory <c>.xlsx</c> sub-template by logical name (e.g. <c>"header.xlsx"</c>).
        /// </summary>
        public SubTemplateResolver Register(string templateName, byte[] xlsxBytes)
        {
            if (string.IsNullOrWhiteSpace(templateName)) throw new ArgumentException("Template name cannot be empty.", nameof(templateName));
            if (xlsxBytes == null) throw new ArgumentNullException(nameof(xlsxBytes));
            byte[] copy = new byte[xlsxBytes.Length];
            Buffer.BlockCopy(xlsxBytes, 0, copy, 0, xlsxBytes.Length);
            _memoryTemplates[templateName.Trim()] = () => new MemoryStream(copy, writable: false);
            return this;
        }

        /// <summary>
        /// Registers a custom stream factory for a logical sub-template name.
        /// </summary>
        public SubTemplateResolver Register(string templateName, Func<Stream> streamFactory)
        {
            if (string.IsNullOrWhiteSpace(templateName)) throw new ArgumentException("Template name cannot be empty.", nameof(templateName));
            if (streamFactory == null) throw new ArgumentNullException(nameof(streamFactory));
            _memoryTemplates[templateName.Trim()] = streamFactory;
            return this;
        }

        public Stream Resolve(string templateName)
        {
            if (string.IsNullOrWhiteSpace(templateName))
            {
                throw new ArgumentException("Sub-template name cannot be null or empty.", nameof(templateName));
            }

            string key = templateName.Trim();

            // Always block path traversal tokens even before checking registry
            if (ContainsPathTraversal(key))
            {
                throw new SecurityException($"Sub-template path '{templateName}' is rejected due to path traversal characters.");
            }

            if (_memoryTemplates.TryGetValue(key, out var factory))
            {
                return factory();
            }

            if (string.IsNullOrWhiteSpace(BaseDirectory))
            {
                throw new FileNotFoundException($"Sub-template '{templateName}' was not registered and no BaseDirectory is configured.", templateName);
            }

            string root = Path.GetFullPath(BaseDirectory);
            if (!root.EndsWith(Path.DirectorySeparatorChar.ToString(), StringComparison.Ordinal))
            {
                root += Path.DirectorySeparatorChar;
            }

            string candidate = Path.GetFullPath(Path.Combine(root, key));
            StringComparison pathCmp = OperatingSystemIsWindows() ? StringComparison.OrdinalIgnoreCase : StringComparison.Ordinal;
            if (!candidate.StartsWith(root, pathCmp))
            {
                throw new SecurityException($"Sub-template path '{templateName}' resolves outside BaseDirectory '{BaseDirectory}'.");
            }

            if (!File.Exists(candidate))
            {
                throw new FileNotFoundException($"Sub-template file '{candidate}' was not found.", candidate);
            }

            return File.OpenRead(candidate);
        }

        private static bool ContainsPathTraversal(string path)
        {
            if (Path.IsPathRooted(path)) return true;
            string normalized = path.Replace('\\', '/');
            if (normalized.StartsWith("/", StringComparison.Ordinal)) return true;
            foreach (string segment in normalized.Split('/'))
            {
                if (segment == "..") return true;
            }
            return false;
        }

        private static bool OperatingSystemIsWindows()
        {
            return Path.DirectorySeparatorChar == '\\';
        }
    }
}
