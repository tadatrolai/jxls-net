using System;
using System.Collections.Generic;
using Jxls.Common;
using NPOI.XSSF.UserModel;

namespace Jxls.Transform.Npoi
{
    /// <summary>
    /// Standard OOXML Core, Extended, and Custom document properties for generated <c>.xlsx</c> workbooks.
    /// </summary>
    public sealed class JxlsDocumentProperties
    {
        public string? Title { get; set; }
        public string? Subject { get; set; }
        public string? Author { get; set; }
        public string? Keywords { get; set; }
        public string? Description { get; set; }
        public string? Category { get; set; }
        public string? Company { get; set; }
        public string? Manager { get; set; }
        public string? Application { get; set; }
        public Dictionary<string, string> CustomProperties { get; } = new(StringComparer.Ordinal);
    }

    /// <summary>
    /// Pre-write action that populates OOXML document metadata (Core, Extended, and Custom properties)
    /// on output <c>.xlsx</c> workbooks for enterprise document management and compliance.
    /// </summary>
    public class DocumentPropertiesPreWriteAction : IPreWriteAction
    {
        private readonly JxlsDocumentProperties _properties;

        public DocumentPropertiesPreWriteAction(JxlsDocumentProperties properties)
        {
            _properties = properties ?? throw new ArgumentNullException(nameof(properties));
        }

        public void PreWrite(ITransformer transformer, IPublicContext context)
        {
            if (transformer is not NpoiTransformer npoiTransformer)
            {
                return;
            }

            XSSFWorkbook? xwb = npoiTransformer.GetXSSFWorkbook();
            if (xwb == null)
            {
                return;
            }

            var props = xwb.GetProperties();
            var core = props.CoreProperties;
            if (_properties.Title != null) core.Title = _properties.Title;
            if (_properties.Subject != null) core.Subject = _properties.Subject;
            if (_properties.Author != null) core.Creator = _properties.Author;
            if (_properties.Keywords != null) core.Keywords = _properties.Keywords;
            if (_properties.Description != null) core.Description = _properties.Description;
            if (_properties.Category != null) core.Category = _properties.Category;

            var ext = props.ExtendedProperties.GetUnderlyingProperties();
            if (_properties.Company != null) ext.Company = _properties.Company;
            if (_properties.Manager != null) ext.Manager = _properties.Manager;
            if (_properties.Application != null) ext.Application = _properties.Application;

            if (_properties.CustomProperties.Count > 0)
            {
                var custom = props.CustomProperties;
                foreach (var kv in _properties.CustomProperties)
                {
                    if (!string.IsNullOrWhiteSpace(kv.Key))
                    {
                        custom.AddProperty(kv.Key, kv.Value ?? string.Empty);
                    }
                }
            }
        }
    }
}
