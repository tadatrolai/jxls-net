using System;
using System.Collections.Generic;
using System.IO;
using System.IO.Compression;
using System.Text.RegularExpressions;
using System.Xml;
using System.Xml.Linq;
using Jxls.Common;

namespace Jxls.Util
{
    public abstract class JxlsNationalLanguageSupport
    {
        private string _start = "R{";
        private string _end = "}";
        private string _defaultValueDelimiter = "=";
        private Regex? _pattern;

        public string Start
        {
            get => _start;
            set
            {
                _start = value;
                _pattern = null;
            }
        }

        public string End
        {
            get => _end;
            set
            {
                _end = value;
                _pattern = null;
            }
        }

        public string DefaultValueDelimiter
        {
            get => _defaultValueDelimiter;
            set => _defaultValueDelimiter = value;
        }

        public string Process(Stream input)
        {
            try
            {
                string outPath = Path.Combine(Path.GetTempPath(), $"JXLS-R-{Guid.NewGuid():N}.xlsx");
                using (var fs = File.Create(outPath))
                {
                    Process(input, fs);
                }
                return outPath;
            }
            catch (Exception e)
            {
                throw new JxlsException(e.Message, e);
            }
        }

        public void Process(Stream input, Stream output)
        {
            Init();
            using var zipIn = new ZipArchive(input, ZipArchiveMode.Read, leaveOpen: true);
            using var zipOut = new ZipArchive(output, ZipArchiveMode.Create, leaveOpen: true);
            foreach (var entry in zipIn.Entries)
            {
                ProcessZipEntry(entry, zipOut);
            }
        }

        protected void Init()
        {
            _pattern ??= new Regex(Regex.Escape(_start) + "(.*?)" + Regex.Escape(_end), RegexOptions.Compiled);
        }

        protected virtual void ProcessZipEntry(ZipArchiveEntry entry, ZipArchive zipOut)
        {
            var newEntry = zipOut.CreateEntry(entry.FullName);
            using var entryIn = entry.Open();
            using var entryOut = newEntry.Open();
            if (entry.FullName.EndsWith(".xml", StringComparison.OrdinalIgnoreCase))
            {
                var settings = new XmlReaderSettings
                {
                    DtdProcessing = DtdProcessing.Prohibit,
                    XmlResolver = null
                };
                using var reader = XmlReader.Create(entryIn, settings);
                var doc = XDocument.Load(reader, LoadOptions.PreserveWhitespace);
                if (doc.Root != null)
                {
                    ProcessElement(doc.Root);
                }
                doc.Save(entryOut, SaveOptions.DisableFormatting);
            }
            else
            {
                entryIn.CopyTo(entryOut);
            }
        }

        private void ProcessElement(XElement element)
        {
            foreach (var attr in element.Attributes())
            {
                string val = attr.Value;
                string newVal = TranslateAll(val);
                if (!string.Equals(val, newVal, StringComparison.Ordinal))
                {
                    attr.Value = newVal;
                }
            }

            foreach (var node in element.Nodes())
            {
                if (node is XText textNode)
                {
                    string val = textNode.Value;
                    string newVal = TranslateAll(val);
                    if (!string.Equals(val, newVal, StringComparison.Ordinal))
                    {
                        textNode.Value = newVal;
                    }
                }
                else if (node is XElement child)
                {
                    ProcessElement(child);
                }
            }
        }

        protected string TranslateAll(string text)
        {
            Init();
            return _pattern!.Replace(text, match =>
            {
                string name = match.Groups[1].Value;
                string fallback = name;
                int o = name.IndexOf(_defaultValueDelimiter, StringComparison.Ordinal);
                if (o > 0)
                {
                    fallback = name.Substring(o + _defaultValueDelimiter.Length);
                    name = name.Substring(0, o);
                }
                return Translate(name.Trim(), fallback);
            });
        }

        protected abstract string Translate(string name, string fallback);

        public void TranslateSet(ISet<string> sheetNames)
        {
            Init();
            var toReplace = new List<(string oldName, string newName)>();
            foreach (var oldName in sheetNames)
            {
                string newName = TranslateAll(oldName);
                if (!string.Equals(newName, oldName, StringComparison.Ordinal))
                {
                    toReplace.Add((oldName, newName));
                }
            }
            foreach (var (oldName, newName) in toReplace)
            {
                sheetNames.Remove(oldName);
                sheetNames.Add(newName);
            }
        }
    }
}
