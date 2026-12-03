using System;
using System.Collections;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using Jxls.Area;
using Jxls.Builder;
using Jxls.Builder.Xls;
using Jxls.Command;
using Jxls.Command.Npoi;
using Jxls.Common;
using Jxls.Transform;
using Jxls.Transform.Npoi;

namespace Jxls.Template
{
    /// <summary>
    /// Helper class for grid export without needing a pre-made template file.
    /// </summary>
    public class SimpleExporter
    {
        public const string GridTemplateXls = "grid_template.xlsx";
        private byte[]? _templateBytes;

        public void RegisterGridTemplate(Stream inputStream)
        {
            if (inputStream == null) throw new ArgumentNullException(nameof(inputStream));
            _templateBytes = ImageCommand.ToByteArray(inputStream);
        }

        public void GridExport(IEnumerable headers, IEnumerable dataObjects, string objectProps, Stream outputStream)
        {
            var data = new Dictionary<string, object?>(StringComparer.Ordinal)
            {
                ["headers"] = headers,
                ["data"] = dataObjects
            };
            GridExport(data, objectProps, outputStream);
        }

        public void GridExport(IDictionary<string, object?> data, string objectProps, Stream outputStream)
        {
            GetBuilder(objectProps).BuildAndFill(data, new JxlsOutputStream(() => outputStream));
        }

        protected virtual JxlsNpoiTemplateFillerBuilder GetBuilder(string objectProps)
        {
            if (_templateBytes == null)
            {
                var assembly = typeof(SimpleExporter).Assembly;
                string? resourceName = assembly.GetManifestResourceNames()
                    .FirstOrDefault(n => n.EndsWith(GridTemplateXls, StringComparison.OrdinalIgnoreCase));
                if (resourceName == null)
                {
                    throw new JxlsException($"Failed to locate embedded template resource '{GridTemplateXls}'");
                }
                using Stream? resourceStream = assembly.GetManifestResourceStream(resourceName);
                if (resourceStream == null)
                {
                    throw new JxlsException($"Failed to open embedded template resource '{resourceName}'");
                }
                RegisterGridTemplate(resourceStream);
            }

            return JxlsNpoiTemplateFillerBuilder.NewInstance()
                .WithTemplate(new MemoryStream(_templateBytes!))
                .WithAreaBuilder(new SimpleExporterAreaBuilder(objectProps));
        }

        private sealed class SimpleExporterAreaBuilder : IAreaBuilder
        {
            private readonly string _objectProps;

            public SimpleExporterAreaBuilder(string objectProps)
            {
                _objectProps = objectProps;
            }

            public List<IArea> Build(ITransformer transformer, bool clearTemplateCells)
            {
                var areas = new XlsCommentAreaBuilder().Build(transformer, clearTemplateCells);
                if (areas.Count > 0 && areas[0].CommandDataList.Count > 0 &&
                    areas[0].CommandDataList[0].Command is GridCommand gridCommand)
                {
                    gridCommand.Props = _objectProps;
                }
                return areas;
            }
        }
    }
}
